// Procedure call effects, reachability, straight-line walks, and module-state defaults.

import { untouchedModuleVariablesIn, writtenNamesIn } from './moduleState';
import { shareImmutableReachingStart } from './reachingSnapshot';
import type { VbaToken } from '../lexer/tokenKinds';
import { matchParenFrom, splitTopLevelTokenGroups } from '../lexer/tokenHelpers';
import { parseModule } from '../parser/parseModule';
import {
	bankersRound,
	evaluateIntegerConstantExpression,
	parseVbaIntegerLiteral,
} from '../constants/integerConstantExpression';
import { resolveRuntimeConstant, resolveRuntimeFunction } from '../runtime/vbaRuntime';
import { type BodyNode, type ProcedureNode, type Span, isLeafStatement } from '../parser/nodes';
import type { ConditionalActivityTracker } from '../conditional/conditionalCompilation';
import type { buildModuleSymbols } from '../symbols/buildModuleSymbols';
import { type VbaSymbol, isProcedureKind } from '../symbols/symbolModel';
import { procedureSymbolFor } from './analysisContext';
import {
	EMPTY_COLLECTION,
	OBJECT_NOTHING,
	setCallEffects,
	VARIANT_EMPTY,
	setDeclaredFacts,
	straightLineAssignments,
	straightLineDeadBranches,
	straightLineExit,
	straightLineUnreachable,
	type CallEffects,
	type DeclaredFacts,
	type ReachingAssignments,
} from './straightLineValues';
import { collectModuleLiteralIntegerConstants } from './constExpr';
import {
	firstExecutableTokenIndex,
	rawExpressionTokens,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
} from './walker';
import {
	type KnownLocalValue,
	LayeredMap,
	defTypeOf,
	isKnownScalarType,
	isNumericType,
	normalizeType,
	perProcedureCache,
	stringLiteralValue,
	unwrapOuterParens,
} from './typeInferencePrimitives';

const MODULE_MEMBER_NAMES = new WeakMap<ReturnType<typeof buildModuleSymbols>, ReadonlySet<string>>();

/** The lowercased names the module declares at its top level, which shadow the VBA library's. */
export function moduleMemberNames(symbols: ReturnType<typeof buildModuleSymbols>): ReadonlySet<string> {
	let names = MODULE_MEMBER_NAMES.get(symbols);
	if (!names) {
		names = new Set((symbols.root.children ?? []).map((child) => child.name.toLowerCase()));
		MODULE_MEMBER_NAMES.set(symbols, names);
	}
	return names;
}

/**
 * The initial value of each module variable nothing writes, as a procedure
 * sees it (issue #241): 0 for a number, "" for a String, Empty for a
 * Variant. A local or parameter of the same name hides it.
 */
export function moduleVariableDefaults(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
): Map<string, KnownLocalValue> {
	const out = new Map<string, KnownLocalValue>();
	for (const [lower, variable] of untouchedModuleVariablesIn(source, symbols, proc)) {
		if (variable.isArray) {
			continue;
		}
		const type = normalizeType(variable.asType);
		if (type === undefined || type === 'variant') {
			out.set(lower, { kind: 'empty', value: 0, origin: 'default' });
		} else if (isNumericType(type)) {
			out.set(lower, { kind: 'number', value: 0, origin: 'default' });
		} else if (type === 'string') {
			out.set(lower, { kind: 'string', value: '', origin: 'default' });
		}
	}
	return out;
}

/**
 * The locals whose literal value the rules follow, with their kind: 'number'
 * or 'string' from the declared type, undefined for a Variant, which takes
 * its kind from the literal.
 */
export function literalValueLocals(
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
): Map<string, 'number' | 'string' | undefined> {
	const out = new Map<string, 'number' | 'string' | undefined>();
	for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
		if (child.kind !== 'localVariable' || child.isArray || child.visibility === 'Static') {
			continue;
		}
		const type = normalizeType(child.asType);
		const kind = type === undefined || type === 'variant' ? undefined : isNumericType(type) || type === 'boolean' || type === 'date' ? 'number' : type === 'string' ? 'string' : 'other';
		if (kind === 'other' || child.fixedLength !== undefined) {
			continue;
		}
		out.set(child.name.toLowerCase(), kind);
	}
	return out;
}

/** VBA functions that wait for the user or call by name, so other code may run meanwhile. */
const CODE_RUNNING_FUNCTIONS: ReadonlySet<string> = new Set(['callbyname', 'doevents', 'inputbox', 'msgbox']);

// Safe-name sets belong to one immutable symbol snapshot and procedure.
const PROCEDURE_CODE_SAFE_NAMES = new WeakMap<ReturnType<typeof buildModuleSymbols>, WeakMap<ProcedureNode, ReadonlySet<string>>>();
const MODULE_CODE_SAFE_NAMES = new WeakMap<ReturnType<typeof buildModuleSymbols>, ReadonlySet<string>>();

function procedureCodeSafeNames(proc: ProcedureNode, symbols: ReturnType<typeof buildModuleSymbols>): ReadonlySet<string> {
	const cache = perProcedureCache(PROCEDURE_CODE_SAFE_NAMES, symbols);
	const cached = cache.get(proc);
	if (cached) {
		return cached;
	}
	const safe = new Set<string>();
	for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
		safe.add(child.name.toLowerCase());
	}
	for (const param of proc.params) {
		if (!param.byVal) {
			safe.delete(param.name.toLowerCase());
		}
	}
	cache.set(proc, safe);
	return safe;
}

/**
 * Whether the tokens may run code other than the procedure's own, which
 * could write a module variable: a call to a procedure, a member of an
 * object (a class's property, or a host event), `New` of a class,
 * RaiseEvent, or a ByRef parameter, which may be the module variable itself.
 * The procedure's locals, its ByVal parameters, the module's variables and
 * Consts, and the VBA library's functions and constants run nothing.
 */
export function codeMayRun(toks: readonly VbaToken[], proc: ProcedureNode, symbols: ReturnType<typeof buildModuleSymbols>, leavesAlone?: (name: string) => boolean): boolean {
	return codeMayRunWith(toks, proc.name.toLowerCase(), procedureCodeSafeNames(proc, symbols), symbols, leavesAlone);
}

/**
 * Whether the tokens may run code other than the procedure's own, with no
 * callee read through: what can change a variable of another module.
 */
export function tokensMayRunCode(toks: readonly VbaToken[], proc: ProcedureNode, symbols: ReturnType<typeof buildModuleSymbols>): boolean {
	return codeMayRun(toks, proc, symbols);
}

function moduleCodeSafeNames(symbols: ReturnType<typeof buildModuleSymbols>): ReadonlySet<string> {
	const cached = MODULE_CODE_SAFE_NAMES.get(symbols);
	if (cached) {
		return cached;
	}
	const safe = new Set<string>();
	for (const child of symbols.root.children ?? []) {
		if (child.kind === 'moduleVariable' || child.kind === 'constant') {
			safe.add(child.name.toLowerCase());
		}
	}
	MODULE_CODE_SAFE_NAMES.set(symbols, safe);
	return safe;
}

/**
 * Whether these tokens may run code that changes what the rules follow:
 * `safe` names are this procedure's own, and a call `leavesAlone` clears is
 * one the rules have read through.
 */
function codeMayRunWith(
	toks: readonly VbaToken[],
	ownName: string,
	ownSafe: ReadonlySet<string>,
	symbols: ReturnType<typeof buildModuleSymbols>,
	leavesAlone?: (name: string) => boolean,
): boolean {
	// A statement used to rebuild this union by scanning the whole module.
	// Symbol snapshots are immutable; keep each scope once and test membership
	// without allocating a combined Set for every statement.
	const moduleSafe = moduleCodeSafeNames(symbols);
	for (let i = 0; i < toks.length; i++) {
		const tok = toks[i];
		if (tok.kind === 'comment') {
			continue;
		}
		const prev = toks[i - 1];
		const name = tokenName(tok)?.toLowerCase();
		if (prev?.rawText === '.' || prev?.rawText === '!') {
			// `Debug.Print` and `Err.Number` run nothing of the project's.
			const object = tokenText(toks[i - 2]);
			if ((object === 'debug' || object === 'err') && name !== 'raise') {
				continue;
			}
			return true;
		}
		if (!name) {
			continue;
		}
		if (name === 'raiseevent') {
			return true;
		}
		if (tokenText(prev) === 'new') {
			// `Dim c As New Collection` makes nothing until c is used.
			if (name !== 'collection' && tokenText(toks[i - 2]) !== 'as') {
				return true;
			}
			continue;
		}
		if (tok.kind === 'keyword' && !resolveRuntimeFunction(name)) {
			continue;
		}
		if (tokenText(prev) === 'as' || ownSafe.has(name) || moduleSafe.has(name) || resolveRuntimeConstant(name)) {
			continue;
		}
		// The procedure's own name is its result; with an argument list it is a call.
		if (name === ownName && toks[i + 1]?.rawText !== '(') {
			continue;
		}
		const fn = resolveRuntimeFunction(name) ?? resolveRuntimeFunction(`${name}$`);
		if (fn && !CODE_RUNNING_FUNCTIONS.has(name) && !moduleMemberNames(symbols).has(name)) {
			continue;
		}
		if (leavesAlone?.(name)) {
			continue;
		}
		return true;
	}
	return false;
}

/**
 * Whether a statement may run code that changes the module variable: a call
 * to a procedure of the module that writes it, or any code outside the
 * module's own (issue #618).
 */
export function statementMayChangeModuleVariable(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	span: Span,
	variable: string,
): boolean {
	return codeMayRun(statementTokens(source, span), proc, symbols, (name) => calleeLeavesAlone(source, symbols, name, variable));
}

const LEAVES_ALONE = new WeakMap<object, Map<string, boolean>>();

/**
 * Whether a call to the module's procedure `name` leaves the module variable
 * alone: neither it nor any procedure of the module it calls writes the
 * variable, and none runs code outside the module's own (issue #618,
 * measured in Excel 16.0). Kept per module and asked by name.
 */
export function calleeLeavesAlone(source: string, symbols: ReturnType<typeof buildModuleSymbols>, name: string, variable: string): boolean {
	let cache = LEAVES_ALONE.get(symbols);
	if (!cache) {
		cache = new Map();
		LEAVES_ALONE.set(symbols, cache);
	}
	const visiting = new Set<string>();
	const check = (callee: string): boolean => {
		const key = `${callee}|${variable}`;
		const known = cache!.get(key);
		if (known !== undefined) {
			return known;
		}
		if (visiting.has(callee)) {
			return true; // a cycle adds nothing the other procedures do not
		}
		const procedure = (symbols.root.children ?? []).filter((child) => isProcedureKind(child.kind) && child.name.toLowerCase() === callee);
		if (procedure.length === 0) {
			return false;
		}
		visiting.add(callee);
		let alone = true;
		for (const symbol of procedure) {
			const text = source.slice(symbol.fullSpan.start, symbol.fullSpan.end);
			const own = new Set((symbol.children ?? []).map((child) => child.name.toLowerCase()));
			// The callee's own lines, its header left out.
			const body = statementTokens(source, symbol.fullSpan).filter((tok) => tok.start >= symbol.nameSpan.end - symbol.fullSpan.start);
			if (writtenNamesIn(text).has(variable) || codeMayRunWith(body, callee, own, symbols, check)) {
				alone = false;
				break;
			}
		}
		visiting.delete(callee);
		cache!.set(key, alone);
		return alone;
	};
	return check(name);
}

/** Facts that can flow through a caller into its callers' module-value checks. */
export function calleeModuleVariableEffects(source: string, symbols: ReturnType<typeof buildModuleSymbols>, name: string): string {
	const effects: [string, boolean][] = [];
	for (const child of symbols.root.children ?? []) {
		if (child.kind !== 'moduleVariable' || child.isArray || child.isAutoInstantiated || child.fixedLength !== undefined) { continue; }
		const type = normalizeType(child.asType);
		if (type !== undefined && type !== 'variant' && type !== 'string' && !isNumericType(type)) { continue; }
		const lower = child.name.toLowerCase();
		effects.push([lower, calleeLeavesAlone(source, symbols, name.toLowerCase(), lower)]);
	}
	return JSON.stringify(effects);
}

/**
 * A typed local holds its declared default until something assigns it, the
 * statement that does included: `x = 1 / x` divides by 0 (issue #259).
 */
function declaredDefaults(locals: ReadonlyMap<string, 'number' | 'string' | undefined>): Map<string, readonly VbaToken[]> {
	const defaults = new Map<string, readonly VbaToken[]>();
	for (const [lower, kind] of locals) {
		if (kind !== undefined) {
			defaults.set(lower, kind === 'number' ? DEFAULT_NUMBER : DEFAULT_STRING);
		}
	}
	return defaults;
}


/**
 * Each Variant local, `As Variant` or with no type and no DefType for its
 * letter, holds Empty until assigned: `If Not IsEmpty(v) Then` never runs
 * its arm (issue #691).
 */
function variantStarts(symbols: ReturnType<typeof buildModuleSymbols>, proc: ProcedureNode): Map<string, readonly VbaToken[]> {
	const out = new Map<string, readonly VbaToken[]>();
	for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
		if (child.kind === 'localVariable' && !child.isArray && child.visibility !== 'Static'
			&& (normalizeType(child.asType) ?? defTypeOf(symbols, child.name)?.toLowerCase() ?? 'variant') === 'variant') {
			out.set(child.name.toLowerCase(), VARIANT_EMPTY);
		}
	}
	return out;
}

/**
 * The statements of a procedure that never run, because a guard whose
 * value the straight-line walk knows decides against them (issue #273).
 */
export function unreachableStatementsIn(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
): ReadonlySet<BodyNode> {
	// Seven rules share these facts within one symbol/analysis context.
	const cache = perProcedureCache(UNREACHABLE, symbols);
	const kept = cache.get(proc);
	if (kept && kept.source === source && kept.activity === activity) {
		kept.source = source;
		return kept.dead;
	}
	// Walked even with no value known: `GoTo Done` leaves whatever the locals hold.
	const dead = straightLineUnreachable(source, proc.body, activity, walkStartWithEffects(source, symbols, proc, literalValueLocals(proc, symbols), activity));
	cache.set(proc, { source, activity, dead });
	return dead;
}

/** The one-line If branches of a procedure that never run (issue #430). */
export function deadBranchSpansIn(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
): readonly Span[] {
	return straightLineDeadBranches(source, proc.body, activity, walkStartWithEffects(source, symbols, proc, literalValueLocals(proc, symbols), activity));
}

/**
 * The straight-line walk from what holds as the procedure starts: each
 * local's default, and `Dim c As New Collection` empty (issue #614). The
 * same walk the value rules share, so it costs nothing more.
 */
export function defaultedStraightLine(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
): ReadonlyMap<BodyNode, ReachingAssignments> {
	return straightLineAssignments(source, proc.body, activity, walkStart(symbols, proc, literalValueLocals(proc, symbols)));
}

const UNREACHABLE = new WeakMap<ReturnType<typeof buildModuleSymbols>, WeakMap<ProcedureNode, {
	source: string;
	activity: ConditionalActivityTracker | undefined;
	dead: ReadonlySet<BodyNode>;
}>>();

/**
 * What holds as a procedure starts: its Consts' values, and each local's
 * declared default. Several rules ask for each procedure, so it is kept, and
 * the walk's cache finds it by identity.
 */
function walkStart(
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	locals: ReadonlyMap<string, 'number' | 'string' | undefined>,
): ReachingAssignments {
	// The parsed procedure can be reused with a different active symbol set.
	const cache = perProcedureCache(WALK_STARTS, symbols);
	let start = cache.get(proc);
	if (!start) {
		start = shareImmutableReachingStart(conditionConstants(symbols, proc, new Map([...declaredDefaults(locals), ...variantStarts(symbols, proc), ...objectStarts(symbols, proc)])));
		cache.set(proc, start);
	}
	return start;
}

const WALK_STARTS = new WeakMap<ReturnType<typeof buildModuleSymbols>, WeakMap<ProcedureNode, ReachingAssignments>>();

/**
 * Whether a statement that may leave the procedure early still runs: a
 * path that leaves returns what it held then, which the end state does not
 * show. One the walk found never runs may stay.
 */
function mayLeaveEarly(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	dead: ReadonlySet<BodyNode>,
	deadSpans: readonly Span[],
): boolean {
	const neverRuns = (span: Span): boolean => deadSpans.some((deadSpan) => span.start >= deadSpan.start && span.end <= deadSpan.end);
	return body.some((node) => {
		if (activity?.isInactive(node.span) || dead.has(node)) {
			return false;
		}
		if (isLeafStatement(node)) {
			return statementAndBranchSpans(node).some((span) => {
				const toks = statementTokens(source, span);
				const head = tokenText(toks[firstExecutableTokenIndex(toks)]);
				return !neverRuns(span) && (RESULT_LEAVING_HEADS.has(head) || (head === 'err' && tokenText(toks[firstExecutableTokenIndex(toks) + 2]) === 'raise'));
			});
		}
		return 'body' in node && Array.isArray(node.body) && mayLeaveEarly(source, node.body as BodyNode[], activity, dead, deadSpans);
	});
}

/**
 * What the module's calls leave in the names they pass ByRef (issue #449,
 * measured in Excel 16.0): `ZeroN n`, where ZeroN's body runs through to
 * `n = 0`, leaves the caller's n 0. A parameter ByVal, an array, one the
 * callee may leave early or assign on one path only, and an argument in
 * parentheses of its own, which passes a copy, leave nothing known.
 */
function callEffectsFor(source: string, symbols: ReturnType<typeof buildModuleSymbols>, activity: ConditionalActivityTracker | undefined): CallEffects {
	const kept = CALL_EFFECT_READERS.get(symbols);
	if (kept && kept.source === source && kept.activity === activity) {
		kept.source = source;
		return kept.effects;
	}
	let procedures: Map<string, ProcedureNode | null> | undefined;
	const procedureNamed = (lower: string): ProcedureNode | undefined => {
		if (!procedures) {
			procedures = new Map();
			for (const member of parseModule(source).members) {
				if (member.kind === 'Procedure' && !activity?.isInactive(member.span) && (member.procKind === 'Sub' || member.procKind === 'Function')) {
					const key = member.name.toLowerCase();
					procedures.set(key, procedures.has(key) ? null : member);
				}
			}
		}
		return procedures.get(lower) ?? undefined;
	};
	const left = new Map<string, readonly VbaToken[] | undefined>();
	const leftIn = (proc: ProcedureNode, index: number): readonly VbaToken[] | undefined => {
		const key = `${proc.name.toLowerCase()}|${index}`;
		if (!left.has(key)) {
			const param = proc.params[index];
			let value: readonly VbaToken[] | undefined;
			if (param && !param.byVal && !param.paramArray && !param.isArray && !proc.modifiers.some((word) => word.toLowerCase() === 'static')) {
				// From a start of its own, which no effects ride: a callee
				// that calls itself is not followed into.
				const initial = new Map(walkStart(symbols, proc, literalValueLocals(proc, symbols)));
				initial.delete(param.name.toLowerCase());
				const { exit, dead, deadSpans } = straightLineExit(source, proc.body, activity, initial);
				const held = exit && !mayLeaveEarly(source, proc.body, activity, dead, deadSpans) ? exit.get(param.name.toLowerCase()) : undefined;
				value = held && held !== OBJECT_NOTHING && held !== EMPTY_COLLECTION && held.every((tok) => tokenName(tok) === undefined || ['true', 'false'].includes(tokenText(tok))) ? held : undefined;
			}
			left.set(key, value);
		}
		return left.get(key);
	};
	const effects: CallEffects = (toks) => {
		const out = new Map<string, readonly VbaToken[]>();
		const apply = (proc: ProcedureNode | undefined, args: readonly (readonly VbaToken[])[]): void => {
			if (!proc) {
				return;
			}
			for (const [index, arg] of args.entries()) {
				const parts = arg.filter((tok) => tok.kind !== 'comment');
				if (parts.some((tok) => tok.rawText === ':=')) {
					return;
				}
				const name = parts.length === 1 ? tokenName(parts[0])?.toLowerCase() : undefined;
				const value = name ? leftIn(proc, index) : undefined;
				if (name && value) {
					out.set(name, value);
				}
			}
		};
		const first = firstExecutableTokenIndex(toks);
		const head = tokenText(toks[first]);
		if (head === 'call' && tokenName(toks[first + 1]) && toks[first + 2]?.rawText === '(') {
			const close = matchParenFrom(toks, first + 2);
			apply(procedureNamed(tokenName(toks[first + 1])!.toLowerCase()), close > first + 3 ? splitTopLevelTokenGroups(toks, first + 3, ',', close) : []);
		} else if (tokenName(toks[first]) && toks[first + 1]?.rawText !== '=' && toks[first + 1]?.rawText !== '.' && toks[first + 1]?.rawText !== '(') {
			apply(procedureNamed(tokenName(toks[first])!.toLowerCase()), toks.length > first + 1 ? splitTopLevelTokenGroups(toks, first + 1, ',', toks.length) : []);
		}
		for (let i = first + 1; i + 1 < toks.length; i++) {
			const name = tokenName(toks[i])?.toLowerCase();
			if (!name || toks[i + 1].rawText !== '(' || toks[i - 1]?.rawText === '.' || (head === 'call' && i === first + 1)) {
				continue;
			}
			const proc = procedureNamed(name);
			if (proc?.procKind === 'Function') {
				const close = matchParenFrom(toks, i + 1);
				apply(proc, close > i + 2 ? splitTopLevelTokenGroups(toks, i + 2, ',', close) : []);
			}
		}
		return out;
	};
	CALL_EFFECT_READERS.set(symbols, { source, activity, effects });
	return effects;
}

const CALL_EFFECT_READERS = new WeakMap<object, { source: string; activity: ConditionalActivityTracker | undefined; effects: CallEffects }>();

/** A procedure's start, with the effects of the module's calls riding its walks. */
export function walkStartWithEffects(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	locals: ReadonlyMap<string, 'number' | 'string' | undefined>,
	activity: ConditionalActivityTracker | undefined,
): ReachingAssignments {
	const start = walkStart(symbols, proc, locals);
	setCallEffects(start, callEffectsFor(source, symbols, activity));
	setDeclaredFacts(start, declaredFactsFor(source, symbols, proc));
	return start;
}

/** A bare upper bound's lower bound: 1 under Option Base 1, else 0. */
const OPTION_BASE_ONE = /^[ \t]*Option[ \t]+Base[ \t]+1\b/im;

/**
 * What the declarations say of each local, for the guards (issue #691):
 * its declared type ("long", "long()" for an array), and a fixed
 * one-dimension array's bounds.
 */
const DECLARED_FACT_READERS = new WeakMap<ReturnType<typeof buildModuleSymbols>, WeakMap<ProcedureNode, { source: string; facts: DeclaredFacts }>>();

function declaredFactsFor(source: string, symbols: ReturnType<typeof buildModuleSymbols>, proc: ProcedureNode): DeclaredFacts {
	const cache = perProcedureCache(DECLARED_FACT_READERS, symbols);
	const kept = cache.get(proc);
	if (kept?.source === source) {
		kept.source = source;
		return kept.facts;
	}
	const types = new Map<string, string>();
	const bounds = new Map<string, readonly [number, number]>();
	let base: number | undefined;
	for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
		if (child.kind !== 'localVariable' || child.visibility === 'Static' || child.fixedLength !== undefined) {
			continue;
		}
		const lower = child.name.toLowerCase();
		const type = normalizeType(child.asType) ?? defTypeOf(symbols, child.name)?.toLowerCase() ?? 'variant';
		types.set(lower, child.isArray ? `${type}()` : type);
		const fixed = child.isArray ? /^\s*(?:(-?\d+)\s+To\s+)?(-?\d+)\s*$/i.exec(child.arrayBounds ?? '') : null;
		if (fixed) {
			const lowerBound = fixed[1] !== undefined ? Number(fixed[1]) : (base ??= OPTION_BASE_ONE.test(source) ? 1 : 0);
			bounds.set(lower, [lowerBound, Number(fixed[2])]);
		}
	}
	// The module's Consts and Enum members, which a local or parameter of the same name hides.
	let constants: ReadonlyMap<string, number | undefined> | undefined;
	const params = new Set(proc.params.map((param) => param.name.toLowerCase()));
	const facts: DeclaredFacts = {
		type: (lower) => types.get(lower),
		bounds: (lower) => bounds.get(lower),
		constant: (lower) => (types.has(lower) || params.has(lower) ? undefined
			: (constants ??= collectModuleLiteralIntegerConstants(parseModule(source), undefined)).get(lower)),
	};
	cache.set(proc, { source, facts });
	return facts;
}

/** Statement heads after which a Function may end before its last line. */
const RESULT_LEAVING_HEADS: ReadonlySet<string> = new Set(['exit', 'goto', 'gosub', 'return', 'resume', 'on', 'stop', 'error', 'end']);

/**
 * What a Function of the module returns for one call's arguments, as the
 * tokens of the value it last assigns its name (issue #562): `Sign1(-1)` runs
 * `If n > 0 Then Sign1 = 1 Else Sign1 = 0` with n = -1, so 0. An omitted
 * Optional takes its default. Undefined where the result depends on more
 * than the walk follows: a ParamArray, a Static Function, a statement that
 * may leave early and still runs, or a value the walk does not know.
 */
export function functionResultFor(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	args: ReadonlyArray<readonly VbaToken[] | undefined>,
	objectResult = false,
): readonly VbaToken[] | undefined {
	if (proc.procKind !== 'Function' || proc.modifiers.some((word) => word.toLowerCase() === 'static') || args.length > proc.params.length) {
		return undefined;
	}
	// Calls share results only within the same source, symbols and active branch.
	const key = `${objectResult}|${args.map((arg) => arg?.map((tok) => tok.rawText).join(' ') ?? '').join(',')}`;
	const cache = perProcedureCache(CALL_RESULTS, symbols);
	let kept = cache.get(proc);
	if (!kept || kept.source !== source || kept.activity !== activity) {
		kept = { source, activity, calls: new Map() };
		cache.set(proc, kept);
	}
	if (kept.calls.has(key)) {
		kept.source = source;
		return kept.calls.get(key);
	}
	const result = runFunctionFor(source, proc, symbols, activity, args, objectResult);
	kept.calls.set(key, result);
	return result;
}

const CALL_RESULTS = new WeakMap<ReturnType<typeof buildModuleSymbols>, WeakMap<ProcedureNode, {
	source: string;
	activity: ConditionalActivityTracker | undefined;
	calls: Map<string, readonly VbaToken[] | undefined>;
}>>();

function runFunctionFor(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	args: ReadonlyArray<readonly VbaToken[] | undefined>,
	objectResult: boolean,
): readonly VbaToken[] | undefined {
	// An object Function's result starts Nothing; the caller knows its type
	// is an object's.
	const type = normalizeType(proc.returnType ?? 'Variant');
	const resultDefault = objectResult ? OBJECT_NOTHING
		: type === 'string' ? DEFAULT_STRING : type !== undefined && (isNumericType(type) || type === 'boolean') ? DEFAULT_NUMBER : undefined;
	if (!resultDefault) {
		return undefined;
	}
	const initial = new Map(walkStart(symbols, proc, literalValueLocals(proc, symbols)));
	// A module variable nothing writes holds its default: `GetMod = m`.
	for (const [name, held] of moduleVariableDefaults(source, proc, symbols)) {
		if (!initial.has(name) && (held.kind === 'number' || held.kind === 'string')) {
			initial.set(name, held.kind === 'number' ? DEFAULT_NUMBER : DEFAULT_STRING);
		}
	}
	for (const [index, param] of proc.params.entries()) {
		const value = args[index] ?? (param.optional && param.defaultRaw !== undefined ? rawExpressionTokens(param.defaultRaw) : undefined);
		if (param.paramArray || !value) {
			return undefined;
		}
		initial.set(param.name.toLowerCase(), value);
	}
	const lower = proc.name.toLowerCase();
	initial.set(lower, resultDefault);
	const { exit, dead, deadSpans } = straightLineExit(source, proc.body, activity, initial);
	if (!exit) {
		return undefined;
	}
	const value = mayLeaveEarly(source, proc.body, activity, dead, deadSpans) ? undefined : exit.get(lower);
	if (!value || value === OBJECT_NOTHING || value === EMPTY_COLLECTION || !value.some((tok) => tokenName(tok) !== undefined)) {
		return value;
	}
	// `Twice = n * 2`: a name nothing reassigns holds what the call gave it,
	// so the value folds with it.
	const folded = evaluateIntegerConstantExpression(value.map((tok) => tok.rawText).join(' '), {
		get: (name) => {
			const held = exit.get(name.toLowerCase());
			return held && held === initial.get(name.toLowerCase()) && held.every((tok) => tokenName(tok) === undefined)
				? evaluateIntegerConstantExpression(held.map((tok) => tok.rawText).join(' '), { get: () => undefined })
				: undefined;
		},
	});
	return folded === undefined ? undefined : rawExpressionTokens(String(folded));
}

/**
 * What an object local holds as the procedure starts (issue #483): Nothing
 * for one never set, and an empty Collection for `Dim c As New Collection`.
 */
function objectStarts(symbols: ReturnType<typeof buildModuleSymbols>, proc: ProcedureNode): Map<string, readonly VbaToken[]> {
	const out = new Map<string, readonly VbaToken[]>();
	for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
		const type = normalizeType(child.asType);
		if (child.kind !== 'localVariable' || child.visibility === 'Static' || child.isArray || type === undefined || type === 'variant' || type === 'string' || isKnownScalarType(type)) {
			continue;
		}
		if (!child.isAutoInstantiated) {
			out.set(child.name.toLowerCase(), OBJECT_NOTHING);
		} else if (type === 'collection' || type === 'vba.collection') {
			out.set(child.name.toLowerCase(), EMPTY_COLLECTION);
		}
	}
	return out;
}

/**
 * The Consts a procedure sees whose value is one literal, as the walk reads
 * a value: `Const DEBUGGING = False` holds 0, so `If DEBUGGING Then` never
 * runs its arm (issue #406). A local or parameter of the same name hides a
 * module's.
 */
const MODULE_CONDITION_CONSTANTS = new WeakMap<ReturnType<typeof buildModuleSymbols>, ReadonlyMap<string, readonly VbaToken[]>>();

function conditionConstantValue(symbol: VbaSymbol): readonly VbaToken[] | undefined {
	if (symbol.kind !== 'constant' || symbol.defaultRaw === undefined) {
		return undefined;
	}
	const toks = rawExpressionTokens(symbol.defaultRaw).filter((tok) => tok.kind !== 'comment');
	const word = toks.length === 1 ? tokenText(toks[0]) : '';
	return word === 'true' ? CONSTANT_TRUE
		: word === 'false' ? DEFAULT_NUMBER
		: toks.length === 1 && (toks[0].kind === 'stringLiteral' || /^\d+$/.test(toks[0].rawText)) ? toks
		: undefined;
}

function conditionConstants(symbols: ReturnType<typeof buildModuleSymbols>, proc: ProcedureNode, defaults: ReadonlyMap<string, readonly VbaToken[]>): ReachingAssignments {
	let module = MODULE_CONDITION_CONSTANTS.get(symbols);
	if (!module) {
		const constants = new Map<string, readonly VbaToken[]>();
		for (const symbol of symbols.root.children ?? []) {
			const value = conditionConstantValue(symbol);
			if (value) {
				constants.set(symbol.name.toLowerCase(), value);
			}
		}
		module = constants;
		MODULE_CONDITION_CONSTANTS.set(symbols, module);
	}
	const own = new Map<string, readonly VbaToken[]>();
	const hidden = new Set<string>();
	for (const symbol of procedureSymbolFor(symbols, proc)?.children ?? []) {
		const value = conditionConstantValue(symbol);
		if (value) {
			own.set(symbol.name.toLowerCase(), value);
		} else {
			own.delete(symbol.name.toLowerCase());
			hidden.add(symbol.name.toLowerCase());
		}
	}
	for (const [name, value] of defaults) { own.set(name, value); }
	return new LayeredMap(module, own, hidden);
}

const CONSTANT_TRUE: readonly VbaToken[] = rawExpressionTokens('-1');

/** What a local of a number type and a String hold before anything assigns them. */
export const DEFAULT_NUMBER: readonly VbaToken[] = rawExpressionTokens('0');
export const DEFAULT_STRING: readonly VbaToken[] = rawExpressionTokens('""');

/** The literal a plain `x = literal` assigns, as text, or undefined for any other value. */
export function plainLiteralText(value: VbaToken[], kind: 'number' | 'string', typed = false, byte = false, whole = false): string | undefined {
	const text = plainLiteralTextAsWritten(value, kind, typed, byte);
	// A whole-number type keeps a fraction rounded half to even: `a As Long =
	// 4.4` holds 4, so `r(a)` on `Dim r(3)` raises 9 (issue #685).
	return whole && text !== undefined && kind === 'number' && !Number.isInteger(Number(text)) ? String(bankersRound(Number(text)) + 0) : text;
}

function plainLiteralTextAsWritten(value: VbaToken[], kind: 'number' | 'string', typed: boolean, byte: boolean): string | undefined {
	const toks = unwrapOuterParens(value);
	if (kind === 'string') {
		return toks.length === 1 && toks[0].kind === 'stringLiteral' ? stringLiteralValue(toks[0].rawText) : undefined;
	}
	// A typed number or Boolean stores True as -1 and False as 0 (issue
	// #491), and a Byte stores True as 255 (issue #556); a Variant keeps a
	// Boolean, which is no number here.
	const word = toks.length === 1 && toks[0].kind === 'keyword' ? tokenText(toks[0]) : '';
	if (typed && (word === 'true' || word === 'false')) {
		return word === 'false' ? '0' : byte ? '255' : '-1';
	}
	let sign = 1;
	let rest = toks;
	if (rest[0]?.rawText === '-' || rest[0]?.rawText === '+') {
		sign = rest[0].rawText === '-' ? -1 : 1;
		rest = rest.slice(1);
	}
	if (rest.length !== 1) {
		// Whole numbers and operators only: `x = 1 \ 3` stores 0 (issue #286).
		const folded = toks.length > 1 && toks.every((tok) => tok.kind === 'integerLiteral' || tok.kind === 'operator' || tokenText(tok) === 'mod')
			? evaluateIntegerConstantExpression(toks.map((tok) => tok.rawText).join(' '), { get: () => undefined })
			: undefined;
		return folded === undefined ? undefined : String(folded);
	}
	if (rest[0].kind === 'integerLiteral') {
		const parsed = parseVbaIntegerLiteral(rest[0].rawText);
		return parsed === undefined ? undefined : String(sign * parsed);
	}
	if (rest[0].kind === 'floatLiteral') {
		const parsed = Number(rest[0].rawText.replace(/[!#@]$/, ''));
		return Number.isFinite(parsed) ? String(sign * parsed) : undefined;
	}
	return undefined;
}
