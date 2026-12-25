// Per-statement known local literal values and followed module variable tracking.

import type { VbaToken } from '../lexer/tokenKinds';
import { splitTopLevelTokenGroups } from '../lexer/tokenHelpers';
import { resolveRuntimeFunction } from '../runtime/vbaRuntime';
import { resolveScalarPrimitiveType } from '../runtime/vbaScalarAliases';
import {
	type BodyNode,
	type IfBlockNode,
	type ProcedureNode,
	isLeafStatement,
} from '../parser/nodes';
import type { ConditionalActivityTracker } from '../conditional/conditionalCompilation';
import type { buildModuleSymbols } from '../symbols/buildModuleSymbols';
import { procedureSymbolFor } from './analysisContext';
import {
	identityAssignment,
	VARIANT_EMPTY,
	straightLineAssignments,
	type ReachingAssignments,
} from './straightLineValues';
import {
	bareAssignmentTarget,
	blockFooterLineSpan,
	blockHeaderLineSpan,
	firstExecutableTokenIndex,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
} from './walker';
import {
	type KnownLocalValue,
	isNumericType,
	normalizeType,
	perProcedureCache,
	unwrapOuterParens,
} from './typeInferencePrimitives';
import {
	DEFAULT_NUMBER,
	DEFAULT_STRING,
	calleeLeavesAlone,
	codeMayRun,
	literalValueLocals,
	moduleMemberNames,
	moduleVariableDefaults,
	plainLiteralText,
	unreachableStatementsIn,
	walkStartWithEffects,
} from './typeInferenceEffects';

/**
 * The locals of a procedure whose value is plain from the text (issues #118
 * and #119): a variable nothing ever assigns holds its default - 0 for a
 * number, "" for a String - and one whose every assignment is the same
 * literal holds that literal. Anything that could change it another way -
 * passing it whole to a call (ByRef), a For counter, `Input #`/`Get #`/
 * `Line Input #`, `Mid(x, ...) =`, ReDim, `Set` - drops it from the map, as
 * does any assignment whose value is not a plain literal. Variant and object
 * locals are left out: Empty and Nothing are not the values these rules ask
 * about.
 */
function knownLocalLiteralValues(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
): Map<string, KnownLocalValue> {
	// A Variant (or untyped) local has no kind until a literal gives it one;
	// literals of two kinds, or none, leave it unknown (issue #121: `v = 5`
	// then `v.Foo`).
	const candidates = new Map<string, { kind: 'number' | 'string' | undefined; literals: Set<string>; mutated: boolean; contentMutated: boolean }>();
	for (const [lower, kind] of literalValueLocals(proc, symbols)) {
		candidates.set(lower, { kind, literals: new Set(), mutated: false, contentMutated: false });
	}
	if (candidates.size === 0) {
		return moduleVariableDefaults(source, proc, symbols);
	}
	const bytes = byteVariables(proc, symbols);
	const wholes = wholeNumberVariables(proc, symbols);
	const mutate = (lower: string | undefined): void => {
		const entry = lower ? candidates.get(lower) : undefined;
		if (entry) {
			entry.mutated = true;
		}
	};
	const visit = (body: readonly BodyNode[]): void => {
		for (const node of body) {
			if (activity?.isInactive(node.span)) {
				continue;
			}
			if (node.kind === 'ForBlock') {
				mutate(node.controlVariable?.toLowerCase());
			}
			if ('body' in node && Array.isArray(node.body)) {
				// A header passes a name ByRef as a value does:
				// `If Take(1, d) = 0 Then`, `Loop While Take(d)`. An ElseIf
				// line is a statement of the If's flat body.
				for (const span of [blockHeaderLineSpan(source, node.span), blockFooterLineSpan(source, node.span)]) {
					mutateWholeArguments(statementTokens(source, span), 0, true);
				}
				visit(node.body as BodyNode[]);
				continue;
			}
			if (!isLeafStatement(node)) {
				continue;
			}
			for (const span of statementAndBranchSpans(node)) {
				const toks = statementTokens(source, span);
				const first = firstExecutableTokenIndex(toks);
				const head = tokenText(toks[first]);
				const bare = bareAssignmentTarget(source, span);
				// `d = d + 0` leaves d as it was (issue #350).
				if (bare && identityAssignment(bare.name, bare.valueTokens)) {
					continue;
				}
				if (bare) {
					const entry = candidates.get(bare.name.toLowerCase());
					if (entry) {
						const value = toks.slice(first + 2).filter((tok) => tok.kind !== 'comment');
						const kind = entry.kind ?? (unwrapOuterParens(value)[0]?.kind === 'stringLiteral' ? 'string' : 'number');
						const literal = plainLiteralText(value, kind, entry.kind !== undefined, bytes.has(bare.name.toLowerCase()), wholes.has(bare.name.toLowerCase()));
						if (literal === undefined || (entry.kind !== undefined && entry.kind !== kind)) {
							entry.mutated = true;
						} else {
							entry.kind = kind;
							entry.literals.add(literal);
						}
					}
					// The value may pass a name ByRef: `w = Take(d)` (issue #238).
					mutateWholeArguments(toks, first + 2, true);
					continue;
				}
				// A ReDim writes its arrays alone: `ReDim a(n)` reads n (issue #350).
				if (head === 'redim') {
					const start = tokenText(toks[first + 1]) === 'preserve' ? first + 2 : first + 1;
					for (const group of splitTopLevelTokenGroups(toks, start, ',', toks.length)) {
						mutate(tokenName(group.find((tok) => tok.kind !== 'comment'))?.toLowerCase());
					}
					continue;
				}
				if (head === 'set' || head === 'input' || head === 'get' || head === 'line' || head === 'erase') {
					for (const tok of toks) {
						mutate(tokenName(tok)?.toLowerCase());
					}
					continue;
				}
				// `Mid$` lexes as Mid and a `$` of its own (issue #327).
				const midOpen = toks[first + 1]?.rawText === '$' ? first + 2 : first + 1;
				if ((head === 'mid' || head === 'mid$') && toks[midOpen]?.rawText === '(') {
					// `Mid(x, start, len) = value` rewrites characters of x and
					// keeps its length; anything else named in it is read.
					const target = candidates.get(tokenName(toks[midOpen + 1])?.toLowerCase() ?? '');
					if (target) {
						target.contentMutated = true;
					}
					continue;
				}
				if (head === 'lset' || head === 'rset') {
					for (const tok of toks) {
						mutate(tokenName(tok)?.toLowerCase());
					}
					continue;
				}
				// A Case line reads values: `Case w` passes w to nothing, and
				// only a call in it can (issue #268).
				mutateWholeArguments(toks, head === 'case' ? first + 1 : 0, head === 'case');
			}
		}
	};
	// A whole name passed to any call may be ByRef: `Take d`, `Take(d)`,
	// `Call Take(d)`, `x = Take(d)`. Only a name standing alone in an
	// argument slot counts; `Take(d + 1)` copies.
	const mutateWholeArguments = (toks: readonly VbaToken[], from: number, inValue: boolean): void => {
		// In a value a call takes parentheses: `x = 10 Mod d` passes nothing.
		for (let i = from; i < toks.length; i++) {
			const name = tokenName(toks[i])?.toLowerCase();
			if (!name || !candidates.has(name)) {
				continue;
			}
			const prev = toks[i - 1];
			const next = toks[i + 1];
			// `SetN n:=n` passes n too, by name (issue #449).
			const opensSlot = prev?.rawText === '(' || prev?.rawText === ',' || prev?.rawText === ':=' || (!inValue && (prev === undefined || prev.kind === 'identifier' || prev.kind === 'keyword'));
			const closesSlot = next === undefined || next.rawText === ')' || next.rawText === ',' || next.rawText === ':' || next.kind === 'comment';
			if (opensSlot && closesSlot && !(prev?.kind === 'operator' && prev.rawText !== ':=') && !(next?.kind === 'operator') && !(inValue && libraryFunctionArgument(toks, i))) {
				mutate(name);
			}
		}
	};
	// A VBA library function assigns none of its arguments: `n = CLng(s)`.
	const libraryFunctionArgument = (toks: readonly VbaToken[], at: number): boolean => {
		let depth = 0;
		for (let j = at - 1; j > 0; j--) {
			if (toks[j].rawText === ')') {
				depth++;
			} else if (toks[j].rawText === '(' && depth-- === 0) {
				// `Left$(` lexes as Left and a `$` (issue #334).
				const at = toks[j - 1]?.rawText === '$' ? j - 2 : j - 1;
				const callee = tokenName(toks[at])?.toLowerCase();
				const qualified = toks[at - 1]?.rawText === '.';
				if (!callee || (qualified && tokenText(toks[at - 2]) !== 'vba') || (!qualified && moduleMemberNames(symbols).has(callee))) {
					return false;
				}
				// The library knows String only as String$.
				return (resolveRuntimeFunction(callee) ?? resolveRuntimeFunction(`${callee}$`))?.kind === 'function';
			}
		}
		return false;
	};
	visit(proc.body);
	const out = new Map<string, KnownLocalValue>();
	for (const [lower, entry] of candidates) {
		if (entry.mutated) {
			continue;
		}
		if (entry.kind === undefined) {
			// A Variant nothing assigns is Empty, which divides as 0: `5 / v`
			// raises 11 and `v / v` 6 (issue #219, measured in Excel 16.0).
			if (!entry.contentMutated) {
				out.set(lower, { kind: 'empty', value: 0, origin: 'default' });
			}
			continue;
		}
		const contentMutated = entry.contentMutated ? { contentMutated: true } : {};
		if (entry.literals.size === 0) {
			out.set(lower, { kind: entry.kind, value: entry.kind === 'number' ? 0 : '', origin: 'default', ...contentMutated });
		} else if (entry.literals.size === 1) {
			const [text] = entry.literals;
			out.set(lower, {
				kind: entry.kind,
				value: entry.kind === 'number' ? Number(text) : text,
				origin: 'literal',
				...contentMutated,
			});
		}
	}
	for (const [lower, value] of moduleVariableDefaults(source, proc, symbols)) {
		if (!out.has(lower)) {
			out.set(lower, value);
		}
	}
	return out;
}

/** The Static locals {@link literalValueLocals} leaves out, with the same kinds. */
function staticValueLocals(proc: ProcedureNode, symbols: ReturnType<typeof buildModuleSymbols>): Map<string, 'number' | 'string' | undefined> {
	const out = new Map<string, 'number' | 'string' | undefined>();
	for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
		if (child.kind !== 'localVariable' || child.isArray || child.visibility !== 'Static' || child.fixedLength !== undefined) {
			continue;
		}
		const type = normalizeType(child.asType);
		const kind = type === undefined || type === 'variant' ? undefined : isNumericType(type) || type === 'boolean' || type === 'date' ? 'number' : type === 'string' ? 'string' : 'other';
		if (kind !== 'other') {
			out.set(child.name.toLowerCase(), kind);
		}
	}
	return out;
}

/**
 * The values one statement sees: the procedure-wide values, with each local
 * a straight-line assignment reaches read from that assignment instead. A
 * name is worked out when it is first asked for, and the whole map only when
 * something walks it: every statement holds every local's reaching value,
 * so building each map in full cost statements times locals (issue #322).
 */
class StatementValues implements ReadonlyMap<string, KnownLocalValue> {
	private readonly known = new Map<string, KnownLocalValue | undefined>();
	private full: Map<string, KnownLocalValue> | undefined;

	constructor(
		private readonly whole: ReadonlyMap<string, KnownLocalValue>,
		private readonly assignments: ReachingAssignments,
		/** The value an assignment gives a name, undefined for none, 'whole' for the procedure-wide one. */
		private readonly derive: (lower: string, value: readonly VbaToken[]) => KnownLocalValue | undefined | 'whole',
		/** Whether a name no assignment reaches keeps its procedure-wide value. */
		private readonly keepsWhole: (lower: string) => boolean = () => true,
	) {}

	get(lower: string): KnownLocalValue | undefined {
		if (this.full) {
			return this.full.get(lower);
		}
		if (this.known.has(lower)) {
			return this.known.get(lower);
		}
		// A Variant's starting Empty is for the guards (issue #691): these
		// values keep reading what the procedure as a whole says of it.
		const raw = this.assignments.get(lower);
		const value = raw === VARIANT_EMPTY ? undefined : raw;
		const derived = value ? this.derive(lower, value) : this.keepsWhole(lower) ? 'whole' : undefined;
		const out = derived === 'whole' ? this.whole.get(lower) : derived;
		this.known.set(lower, out);
		return out;
	}

	has(lower: string): boolean {
		return this.get(lower) !== undefined;
	}

	get size(): number {
		return this.all().size;
	}

	forEach(visit: (value: KnownLocalValue, key: string, map: ReadonlyMap<string, KnownLocalValue>) => void, thisArg?: unknown): void {
		this.all().forEach((value, key) => visit.call(thisArg, value, key, this));
	}

	entries(): MapIterator<[string, KnownLocalValue]> {
		return this.all().entries();
	}

	keys(): MapIterator<string> {
		return this.all().keys();
	}

	values(): MapIterator<KnownLocalValue> {
		return this.all().values();
	}

	[Symbol.iterator](): MapIterator<[string, KnownLocalValue]> {
		return this.all()[Symbol.iterator]();
	}

	private all(): Map<string, KnownLocalValue> {
		if (!this.full) {
			const full = new Map(this.whole);
			for (const lower of this.whole.keys()) {
				if ((!this.assignments.has(lower) || this.assignments.get(lower) === VARIANT_EMPTY) && !this.keepsWhole(lower)) {
					full.delete(lower);
				}
			}
			for (const [lower, value] of this.assignments) {
				if (value === VARIANT_EMPTY) {
					continue;
				}
				const derived = this.derive(lower, value);
				if (derived === 'whole') {
					continue;
				}
				if (derived === undefined) {
					full.delete(lower);
				} else {
					full.set(lower, derived);
				}
			}
			this.full = full;
		}
		return this.full;
	}
}

/**
 * A view of a statement's values through `pick`, worked out per name on
 * first use: the rules that keep only a statement's strings or literals
 * look up the names the statement uses, and walking every local at every
 * statement cost statements times locals (issue #322).
 */
export function pickedValues<T>(values: ReadonlyMap<string, KnownLocalValue>, pick: (lower: string, value: KnownLocalValue) => T | undefined): ReadonlyMap<string, T> {
	return new PickedValues(values, pick);
}

class PickedValues<T> implements ReadonlyMap<string, T> {
	private readonly known = new Map<string, T | undefined>();
	private full: Map<string, T> | undefined;

	constructor(private readonly base: ReadonlyMap<string, KnownLocalValue>, private readonly pick: (lower: string, value: KnownLocalValue) => T | undefined) {}

	get(lower: string): T | undefined {
		if (this.known.has(lower)) {
			return this.known.get(lower);
		}
		const value = this.base.get(lower);
		const out = value === undefined ? undefined : this.pick(lower, value);
		this.known.set(lower, out);
		return out;
	}

	has(lower: string): boolean {
		return this.get(lower) !== undefined;
	}

	get size(): number {
		return this.all().size;
	}

	forEach(visit: (value: T, key: string, map: ReadonlyMap<string, T>) => void, thisArg?: unknown): void {
		this.all().forEach((value, key) => visit.call(thisArg, value, key, this));
	}

	entries(): MapIterator<[string, T]> {
		return this.all().entries();
	}

	keys(): MapIterator<string> {
		return this.all().keys();
	}

	values(): MapIterator<T> {
		return this.all().values();
	}

	[Symbol.iterator](): MapIterator<[string, T]> {
		return this.all()[Symbol.iterator]();
	}

	private all(): Map<string, T> {
		if (!this.full) {
			const full = new Map<string, T>();
			for (const [lower, value] of this.base) {
				const picked = this.pick(lower, value);
				if (picked !== undefined) {
					full.set(lower, picked);
				}
			}
			this.full = full;
		}
		return this.full;
	}
}

type LocalValuesAt = (stmt: BodyNode | undefined) => ReadonlyMap<string, KnownLocalValue>;

// Rules share one immutable view of a procedure's values. Symbols own the
// cache so a changed module/project context cannot reuse the old analysis.
const LOCAL_VALUES_AT = new WeakMap<ReturnType<typeof buildModuleSymbols>, WeakMap<ProcedureNode, {
	source: string;
	activity: ConditionalActivityTracker | undefined;
	valuesAt: LocalValuesAt;
}>>();

/**
 * {@link knownLocalLiteralValues} at each statement (issue #180). Where the
 * last assignment to reach a statement in a straight line is a literal, the
 * statement sees that literal, though other assignments in the procedure
 * disagree with it: `d = 0: x = 10 / d: d = 2` divides by 0. Elsewhere it
 * sees the procedure-wide value.
 */
export function knownLocalLiteralValuesAt(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
): LocalValuesAt {
	const cache = perProcedureCache(LOCAL_VALUES_AT, symbols);
	const cached = cache.get(proc);
	if (cached && cached.source === source && cached.activity === activity) {
		cached.source = source;
		return cached.valuesAt;
	}
	const valuesAt = buildKnownLocalLiteralValuesAt(source, proc, symbols, activity);
	cache.set(proc, { source, activity, valuesAt });
	return valuesAt;
}

function buildKnownLocalLiteralValuesAt(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
): LocalValuesAt {
	const whole = knownLocalLiteralValues(source, proc, symbols, activity);
	const startLocals = literalValueLocals(proc, symbols);
	// A Static local holds what the last call left as the procedure starts,
	// but what the straight line assigns it after that (issue #685): it has
	// no start of its own and no procedure-wide value.
	const locals = new Map([...startLocals, ...staticValueLocals(proc, symbols)]);
	const moduleVariables = followedModuleVariables(proc, symbols);
	const bytes = byteVariables(proc, symbols);
	const wholes = wholeNumberVariables(proc, symbols);
	let writes: ReadonlyMap<string, readonly BodyNode[]> | undefined;
	// The same start as unreachableStatementsIn, so the two share one walk.
	const reaching = locals.size === 0 && moduleVariables.size === 0
		? new Map()
		: straightLineAssignments(source, proc.body, activity, walkStartWithEffects(source, symbols, proc, startLocals, activity));
	// Statements in a run share one reaching map, so they share one result.
	const results = new Map<ReachingAssignments, ReadonlyMap<string, KnownLocalValue>>();
	// A block's opening line, given as a statement of its own, sees what
	// reaches the block: `x = "abc"` then `While x` (issue #424).
	let blocksByStart: Map<number, BodyNode> | undefined;
	const blockAt = (stmt: BodyNode): BodyNode | undefined => {
		blocksByStart ??= new Map([...reaching.keys()].filter((node: BodyNode) => !isLeafStatement(node)).map((node: BodyNode) => [node.span.start, node]));
		return blocksByStart.get(stmt.span.start);
	};
	// One assignment reaches many statements, its tokens shared by all of
	// them: what it gives a name is worked out once (issue #322).
	const derived = new WeakMap<readonly VbaToken[], Map<string, KnownLocalValue | undefined | 'whole'>>();
	const derive = (lower: string, value: readonly VbaToken[]): KnownLocalValue | undefined | 'whole' => {
		let byName = derived.get(value);
		if (!byName) {
			byName = new Map();
			derived.set(value, byName);
		}
		if (byName.has(lower)) {
			return byName.get(lower);
		}
		let out: KnownLocalValue | undefined | 'whole';
		if (!locals.has(lower)) {
			out = 'whole';
		} else {
			const kind = locals.get(lower) ?? (unwrapOuterParens([...value])[0]?.kind === 'stringLiteral' ? 'string' : 'number');
			const literal = plainLiteralText([...value], kind, locals.get(lower) !== undefined, bytes.has(lower), wholes.has(lower));
			const origin = value === DEFAULT_NUMBER || value === DEFAULT_STRING ? 'default' : 'literal';
			out = literal === undefined ? undefined : { kind, value: kind === 'number' ? Number(literal) : literal, origin };
		}
		byName.set(lower, out);
		return out;
	};
	const valuesAtStatement = (stmt: BodyNode | undefined): ReadonlyMap<string, KnownLocalValue> => {
		// No statement: a block header, which sees the procedure-wide values.
		const assignments = stmt ? reaching.get(stmt) ?? (stmt.kind === 'Statement' && isLeafStatement(stmt) ? reaching.get(blockAt(stmt)!) : undefined) : undefined;
		if (!assignments) {
			return whole;
		}
		let result = results.get(assignments);
		if (!result) {
			// A typed local starts the walk with its default, so one it no
			// longer holds may have kept that default on some path: with
			// `If b > 5000 Then a = 4` undecided, a is 0 or 4 after it, not
			// the 4 it holds wherever it is assigned (issue #565).
			result = new StatementValues(whole, assignments, derive, (lower) => locals.get(lower) === undefined || whole.get(lower)?.origin !== 'literal');
			results.set(assignments, result);
		}
		if (moduleVariables.size === 0) {
			return result;
		}
		// A module variable written in the straight line holds the value
		// while nothing between could run other code (issue #348).
		let withModule: Map<string, KnownLocalValue> | undefined;
		// The reaching state includes every module constant. Query only
		// followable variables, avoiding a full scan for each statement.
		for (const [lower, declaredKind] of moduleVariables) {
			const value = assignments.get(lower);
			if (!value || locals.has(lower)) {
				continue;
			}
			const kind = declaredKind ?? (unwrapOuterParens(value)[0]?.kind === 'stringLiteral' ? 'string' : 'number');
			const literal = plainLiteralText([...value], kind, declaredKind !== undefined, bytes.has(lower), wholes.has(lower));
			// The reaching write is the last one that runs before the
			// statement: a later one in a block would have ended the value.
			const dead = unreachableStatementsIn(source, proc, symbols, activity);
			const write = [...(writes ??= moduleVariableWrites(source, proc, activity)).get(lower) ?? []]
				.reverse().find((node) => node.span.end <= stmt!.span.start && !dead.has(node));
			// A call to a procedure of this module that leaves the variable
			// alone, and runs no code but the module's own, keeps its value
			// (issue #618).
			const leavesAlone = (name: string): boolean => calleeLeavesAlone(source, symbols, name, lower);
			if (literal === undefined || !write
				|| codeMayRun(statementTokens(source, { start: write.span.end, end: stmt!.span.end }), proc, symbols, leavesAlone)) {
				continue;
			}
			withModule ??= new Map(result);
			withModule.set(lower, { kind, value: kind === 'number' ? Number(literal) : literal, origin: 'literal' });
		}
		return withModule ?? result;
	};
	// Rules can ask for the same statement once per expression/operand. The
	// source, symbols and conditional activity are fixed for this reader.
	const statementValues = new WeakMap<BodyNode, ReadonlyMap<string, KnownLocalValue>>();
	return (stmt) => {
		if (!stmt) {
			return whole;
		}
		const cached = statementValues.get(stmt);
		if (cached) {
			return cached;
		}
		const values = valuesAtStatement(stmt);
		statementValues.set(stmt, values);
		return values;
	};
}

/**
 * The module variables a procedure may follow through its straight line,
 * with their kind as {@link literalValueLocals} gives a local's. A local or
 * parameter of the same name hides one.
 */
const MODULE_BYTE_VARIABLES = new WeakMap<object, ReadonlySet<string>>();

/** The locals and module variables a procedure sees that are declared As Byte, by lowercased name. */
function byteVariables(proc: ProcedureNode, symbols: ReturnType<typeof buildModuleSymbols>): { has(lower: string): boolean } {
	let module = MODULE_BYTE_VARIABLES.get(symbols);
	if (!module) {
		module = new Set((symbols.root.children ?? [])
			.filter((sym) => sym.kind === 'moduleVariable' && normalizeType(sym.asType) === 'byte')
			.map((sym) => sym.name.toLowerCase()));
		MODULE_BYTE_VARIABLES.set(symbols, module);
	}
	const locals = new Map((procedureSymbolFor(symbols, proc)?.children ?? []).map((child) => [child.name.toLowerCase(), child]));
	const moduleBytes = module;
	return {
		has: (lower) => {
			const local = locals.get(lower);
			return local ? local.kind === 'localVariable' && normalizeType(local.asType) === 'byte' : moduleBytes.has(lower);
		},
	};
}

const MODULE_WHOLE_VARIABLES = new WeakMap<object, ReadonlySet<string>>();

/** The whole-number types, which store a fraction rounded half to even: `a As Long = 4.4` holds 4. */
const WHOLE_NUMBER_TYPES: ReadonlySet<string> = new Set(['byte', 'integer', 'long', 'longlong', 'longptr']);

/** The locals and module variables a procedure sees that are declared a whole-number type (issue #685). */
function wholeNumberVariables(proc: ProcedureNode, symbols: ReturnType<typeof buildModuleSymbols>): { has(lower: string): boolean } {
	let module = MODULE_WHOLE_VARIABLES.get(symbols);
	if (!module) {
		module = new Set((symbols.root.children ?? [])
			.filter((sym) => sym.kind === 'moduleVariable' && WHOLE_NUMBER_TYPES.has(resolveScalarPrimitiveType(normalizeType(sym.asType) ?? '')))
			.map((sym) => sym.name.toLowerCase()));
		MODULE_WHOLE_VARIABLES.set(symbols, module);
	}
	const locals = new Map((procedureSymbolFor(symbols, proc)?.children ?? []).map((child) => [child.name.toLowerCase(), child]));
	const moduleWholes = module;
	return {
		has: (lower) => {
			const local = locals.get(lower);
			return local ? local.kind === 'localVariable' && WHOLE_NUMBER_TYPES.has(resolveScalarPrimitiveType(normalizeType(local.asType) ?? '')) : moduleWholes.has(lower);
		},
	};
}

const FOLLOWABLE_MODULE_VARIABLES = new WeakMap<ReturnType<typeof buildModuleSymbols>, ReadonlyMap<string, 'number' | 'string' | undefined>>();

function followedModuleVariables(
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
): ReadonlyMap<string, 'number' | 'string' | undefined> {
	const hidden = new Set([proc.name, ...proc.params.map((param) => param.name), ...(procedureSymbolFor(symbols, proc)?.children ?? []).map((child) => child.name)]
		.map((name) => name.toLowerCase()));
	let candidates = FOLLOWABLE_MODULE_VARIABLES.get(symbols);
	if (!candidates) {
		const module = new Map<string, 'number' | 'string' | undefined>();
		for (const child of symbols.root.children ?? []) {
			if (child.kind !== 'moduleVariable' || child.isArray || child.isAutoInstantiated || child.fixedLength !== undefined) {
				continue;
			}
			const type = normalizeType(child.asType);
			const kind = type === undefined || type === 'variant' ? undefined : isNumericType(type) ? 'number' : type === 'string' ? 'string' : 'other';
			if (kind !== 'other') {
				module.set(child.name.toLowerCase(), kind);
			}
		}
		candidates = module;
		FOLLOWABLE_MODULE_VARIABLES.set(symbols, candidates);
	}
	return new Map([...candidates].filter(([lower]) => !hidden.has(lower)));
}

/** The statements of a procedure that assign a name, `x = value`, in source order, by lowercased name. */
function moduleVariableWrites(
	source: string,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
): Map<string, BodyNode[]> {
	const out = new Map<string, BodyNode[]>();
	const visit = (body: readonly BodyNode[]): void => {
		for (const node of body) {
			if (activity?.isInactive(node.span)) {
				continue;
			}
			if (node.kind === 'IfBlock') {
				for (const branch of (node as IfBlockNode).branches) {
					visit(branch.body);
				}
				continue;
			}
			if ('body' in node && Array.isArray(node.body)) {
				visit(node.body as BodyNode[]);
				continue;
			}
			const bare = isLeafStatement(node) ? bareAssignmentTarget(source, node.span) : undefined;
			if (bare) {
				const lower = bare.name.toLowerCase();
				out.set(lower, [...(out.get(lower) ?? []), node]);
			}
		}
	};
	visit(proc.body);
	return out;
}
