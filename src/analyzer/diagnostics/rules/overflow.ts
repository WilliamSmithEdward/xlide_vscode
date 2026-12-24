// Rule family: overflow the analyzer can prove (issue #116).
//
// VBA types a whole-number literal as Integer when it fits and does Integer
// arithmetic on two Integers, so `60 * 60 * 24` overflows before the Long it
// is assigned to ever sees it. Every case here was measured in Excel 16.0
// (build 20326, 2026-09-26): each compiles and raises error 6 every time it
// runs, or - for a Const - is refused with "Overflow" while compiling.
//
//  - arithmetic-overflow: `secs = 60 * 60 * 24`, `32767 + 1` into a Long,
//    `50000 * 50000`, `2147483647 + 1`, `10 ^ 309`, `Exp(1000)`, Integer Consts
//    multiplied, `CInt(40000)`, `CByte(-1)`, `CLng(2147483647.5)`,
//    `CSng(1E+39)`, `Hex(1E+20)`, `Abs(CInt(-32768))`, `-i` with i = -32768,
//    and an assignment whose folded value the target type cannot hold after
//    rounding: `Byte = 255.5`, `Integer = 32767.5`, `Date = 3000000`.
//  - const-overflow: the same folding on a Const's value, a compile error.
//    Inside any argument or operand too (issue #232): `CStr(CInt(40000))`,
//    `IIf(True, 0, CInt(40000))`, `"x" & CInt(40000)`, `z(CInt(40000))`.
//    LongLong: `CLngLng(1E+19)`, `9223372036854775807^ + 1`; a LongPtr is
//    judged against LongLong's range, which it never exceeds.
//  - for-counter-overflow: `For i = 1 To 32767` with i an Integer, and
//    `For b = 0 To 255` with b a Byte: the increment after the last pass
//    overflows the counter. `To 32766` runs.
//
// The folder follows MS-VBAL 5.6.9.3: two Bytes make a Byte, Byte and
// Integer make Integer, Long makes Long, Single and Double make Double,
// Currency makes Currency, and a Date plus or minus a number is a Date;
// `/` and `^` make Double. A value the folder cannot type stays unknown and
// nothing is reported for it.

import { MAX_EXPRESSION_DEPTH } from '../../parser/expressionLimits';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { HostObjectModel } from '../../host/excelObjectModel';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ModuleNode, ProcedureNode, Span, VariableGroupNode } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { functionResultNamed, knownFunctionResults } from '../functionResults';
import { moduleTypes } from '../typeFields';
import { buildModuleTypeSignatures, knownLocalLiteralValuesAt, normalizeType, typeEnvironmentFor } from '../typeInference';
import {
	activeModuleMembers,
	blockHeaderStatements,
	forEachStatement,
	forEachVariableGroup,
	matchParenFrom,
	statementAndBranchSpans,
	rawExpressionTokens,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';
import {
	type ChainSegment,
	type Folded,
	type NameLookup,
	RANGES,
	type Typed,
	WITH_SHEET,
	chainSegments,
	inRange,
	isOverflow,
	literalTyped,
	namesSheet,
	numberInString,
	numericTypeOf,
	rangeText,
	showNumber,
	storedValue,
	wholeSheetCellLocals,
} from './overflowNumerics';
import { TypedFolder } from './overflowFolder';
import { checkAccumulatingLoops } from './overflowLoops';
import { type AssignmentTarget, checkConstDeclarations, checkProcedureBody, memberAssignmentTarget } from './overflowBody';

/**
 * The Consts a procedure can name, folded with their declared or natural
 * type: `Private Const HOURS As Integer = 24` is an Integer 24, and
 * `Const K = 40000` a Long. A Const the folder cannot fold is left out.
 */
/**
 * Folded values of the Consts in `candidates`, layered over `base`: a name
 * declared in both takes the candidate's value (a procedure's own Const wins
 * over the module's), and a candidate's value may refer to a base constant.
 * The module and project layer is folded once per pass and each procedure
 * adds only its own Consts on top; folding the whole project's constants
 * again for every procedure was 15% of a large module's analysis (issue #139).
 */
function constantLookup(
	base: ReadonlyMap<string, Typed>,
	candidates: readonly VbaSymbol[],
): ReadonlyMap<string, Typed> {
	const pending = new Map<string, VbaSymbol>();
	const enums: VbaSymbol[] = [];
	for (const symbol of candidates) {
		if (symbol.kind === 'constant' && symbol.defaultRaw !== undefined) {
			pending.set(symbol.name.toLowerCase(), symbol);
		} else if (symbol.kind === 'enum') {
			enums.push(symbol);
		}
	}
	if (pending.size === 0 && enums.length === 0) {
		return base;
	}
	const folded = new Map<string, Typed | undefined>();
	const resolving = new Set<string>();
	const enumValues = new Map<string, Typed>();
	let sawCycleOrDepthCap = false;
	const resolve = (lower: string): Typed | undefined => {
		const symbol = pending.get(lower);
		if (!symbol) {
			return enumValues.get(lower) ?? base.get(lower);
		}
		if (folded.has(lower)) {
			return folded.get(lower);
		}
		if (resolving.has(lower) || resolving.size >= MAX_EXPRESSION_DEPTH) {
			sawCycleOrDepthCap = true;
			return undefined;
		}
		resolving.add(lower);
		const prevCycleFlag = sawCycleOrDepthCap;
		sawCycleOrDepthCap = false;
		const toks = rawExpressionTokens(symbol.defaultRaw!);
		const value = new TypedFolder(toks, 0, resolve).fold();
		const hitLimit = sawCycleOrDepthCap;
		sawCycleOrDepthCap = prevCycleFlag || hitLimit;
		resolving.delete(lower);
		if (value === undefined || isOverflow(value)) {
			if (!hitLimit) {
				folded.set(lower, undefined);
			}
			return undefined;
		}
		const declared = numericTypeOf(symbol.asType);
		const kept = declared ? storedValue(value, declared) : undefined;
		// `Const T As Boolean = 1` is True.
		if (normalizeType(symbol.asType) === 'boolean') {
			const truth: Typed = { value: value.value === 0 ? 0 : -1, type: 'integer', constant: true, boolean: true };
			folded.set(lower, truth);
			return truth;
		}
		const typed: Typed = declared && kept
			? { value: kept.value, type: declared, ...(kept.exact !== undefined ? { exact: kept.exact } : {}), constant: true }
			: value;
		if (declared && kept && !inRange(kept.value, declared, kept.exact)) {
			if (!hitLimit) {
				folded.set(lower, undefined);
			}
			return undefined;
		}
		folded.set(lower, typed);
		return typed;
	};
	// An Enum member is a Long: its own value, or one more than the member
	// before it, the first 0 (issue #255). `E.eBig` names it too.
	for (const symbol of enums) {
		let next: number | undefined = 0;
		for (const member of symbol.children ?? []) {
			if (member.kind !== 'enumMember') {
				continue;
			}
			const value: Folded = member.defaultRaw === undefined
				? (next === undefined ? undefined : { value: next, type: 'long' })
				: new TypedFolder(rawExpressionTokens(member.defaultRaw), 0, resolve).fold();
			if (value === undefined || isOverflow(value) || !Number.isInteger(value.value) || !inRange(value.value, 'long')) {
				next = undefined;
				continue;
			}
			const typed: Typed = { value: value.value, type: 'long', constant: true };
			enumValues.set(member.name.toLowerCase(), typed);
			enumValues.set(`${symbol.name.toLowerCase()}.${member.name.toLowerCase()}`, typed);
			next = value.value + 1;
		}
	}
	const out = new Map<string, Typed>([...base, ...enumValues]);
	for (const lower of pending.keys()) {
		const typed = resolve(lower);
		// A candidate that did not fold still shadows the base name.
		if (typed) {
			out.set(lower, typed);
		} else {
			out.delete(lower);
		}
	}
	return out;
}

/**
 * The number a constant expression comes to, typed as VBA types it: literals,
 * and the Consts and Enum members of the project, the module and, given one,
 * the procedure, where a local or parameter hides a Const of its name.
 * Undefined where it does not fold or overflows on the way. An array bound
 * reads it, for a Double Const or `2147483647# + 1` (issue #1412).
 *
 * Text with no float literal, no `/` or `^` and no Const or Enum name is
 * whole-number arithmetic at most, or names a variable: it is not folded,
 * and the Consts are folded only for text that may need them. `ReDim a(n)`
 * costs a name check.
 */
export function constantNumberFolder(
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
): (text: string, member?: ProcedureNode) => number | undefined {
	let moduleSymbols: readonly VbaSymbol[] | undefined;
	const moduleSymbolsOf = (): readonly VbaSymbol[] => moduleSymbols ??= [...(projectVisibleSymbols ?? []), ...(symbols.root.children ?? [])];
	let moduleNames: ReadonlySet<string> | undefined;
	let moduleConstants: ReadonlyMap<string, Typed> | undefined;
	const procedures = new Map<ProcedureNode | undefined, { children: readonly VbaSymbol[]; names?: NameLookup }>();
	const scopeOf = (member: ProcedureNode | undefined) => {
		let scope = procedures.get(member);
		if (!scope) {
			scope = { children: member ? procedureSymbolFor(symbols, member)?.children ?? [] : [] };
			procedures.set(member, scope);
		}
		return scope;
	};
	const mayNeedFolding = (toks: readonly VbaToken[], children: readonly VbaSymbol[]): boolean => {
		moduleNames ??= constantNames(moduleSymbolsOf());
		return toks.some((tok) => tok.kind === 'floatLiteral' || tok.rawText === '/' || tok.rawText === '^'
			|| (tok.kind === 'identifier' && (moduleNames!.has(tok.rawText.toLowerCase())
				|| children.some((child) => (child.kind === 'constant' || child.kind === 'enum') && child.name.toLowerCase() === tok.rawText.toLowerCase()))));
	};
	return (text, member) => {
		const toks = rawExpressionTokens(text);
		const scope = scopeOf(member);
		if (!mayNeedFolding(toks, scope.children)) {
			return undefined;
		}
		if (!scope.names) {
			moduleConstants ??= constantLookup(new Map(), moduleSymbolsOf());
			const constants = constantLookup(moduleConstants, scope.children);
			const hidden = new Set(scope.children
				.filter((child) => child.kind === 'localVariable' || child.kind === 'parameter')
				.map((child) => child.name.toLowerCase()));
			scope.names = (lower) => hidden.has(lower) ? undefined : constants.get(lower);
		}
		const folded = new TypedFolder(toks, 0, scope.names).fold();
		return folded === undefined || isOverflow(folded) ? undefined : folded.value;
	};
}

/** The names of the Consts and Enums among `candidates`, an Enum's members too. */
function constantNames(candidates: readonly VbaSymbol[]): ReadonlySet<string> {
	const names = new Set<string>();
	for (const symbol of candidates) {
		if (symbol.kind === 'constant') {
			names.add(symbol.name.toLowerCase());
		} else if (symbol.kind === 'enum') {
			names.add(symbol.name.toLowerCase());
			for (const member of symbol.children ?? []) {
				names.add(member.name.toLowerCase());
			}
		}
	}
	return names;
}

/**
 * Host members whose value is fixed: Excel's `Rows.Count` is 1048576 and
 * `Columns.Count` 16384 on every worksheet since Excel 2007 (a Long each).
 * Absent model means Excel (issue #28).
 */
function hostConstantValues(hostModel: HostObjectModel | undefined): ReadonlyMap<string, Typed> {
	if (hostModel && hostModel.hostName !== undefined && hostModel.hostName !== 'Excel') {
		return new Map();
	}
	return new Map<string, Typed>([
		['rows.count', { value: 1048576, type: 'long' }],
		['columns.count', { value: 16384, type: 'long' }],
	]);
}

export function checkOverflow(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	hostModel: HostObjectModel | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	// Module-level Consts: a folded overflow is the compile error.
	const moduleConstants = constantLookup(
		new Map(),
		[...(projectVisibleSymbols ?? []), ...(symbols.root.children ?? [])],
	);
	checkConstDeclarations(source, mod.members.filter((m): m is VariableGroupNode => m.kind === 'VariableGroup'), moduleConstants, activity, push);
	const hostValues = hostConstantValues(hostModel);
	const types = moduleTypes(source, mod, activity);
	const results = knownFunctionResults(source, mod, activity);
	const deftypes = /^[ \t]*Def(Bool|Byte|Int|Lng|LngLng|LngPtr|Cur|Sng|Dbl|Dec|Date|Str|Obj|Var)[ \t]+[A-Za-z]/im.test(source);
	// Names the project declares, which hide a host global of that spelling.
	const moduleNames = new Set([...(projectVisibleSymbols ?? []), ...(symbols.root.children ?? [])].map((symbol) => symbol.name.toLowerCase()));
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		const children = procedureSymbolFor(symbols, member)?.children ?? [];
		// A local or parameter hides a module Const or Enum member of its name.
		const foldedConstants = constantLookup(moduleConstants, children);
		const hiddenConstants = new Set(children
			.filter(child => child.kind === 'localVariable' || child.kind === 'parameter')
			.map(child => child.name.toLowerCase()));
		// Readers only ask by name. Keep the folded module layer shared rather
		// than copying every constant just to remove a few hidden names.
		const constants = hiddenConstants.size === 0 ? foldedConstants : {
			get: (lower: string) => hiddenConstants.has(lower) ? undefined : foldedConstants.get(lower),
		};
		// A local declared with no type is a Variant, which holds a Double as
		// a Double: `Dim v: v = 3E9` then `v Mod 2` raises 6 (issue #323,
		// measured in Excel 16.0). A DefType statement types it otherwise.
		const untyped = deftypes ? [] : children.filter((child) => child.kind === 'localVariable' && !child.asType && !child.isArray && /\w$/.test(child.name));
		const env: ReadonlyMap<string, string> = untyped.length === 0
			? typeEnvironmentFor(symbols, member)
			: new Map([...typeEnvironmentFor(symbols, member), ...untyped.map((child): [string, string] => [child.name.toLowerCase(), 'Variant'])]);
		// What each local holds as the statement being checked is reached: a
		// value stored only in a branch that does not run is not there
		// (issue #565).
		const knownAt = knownLocalLiteralValuesAt(source, member, symbols, activity);
		let at: BodyNode | undefined;
		// Values a straight run of top-level statements has just stored:
		// `i = 32767` followed by `i = i + 1`.
		const justAssigned = new Map<string, Typed>();
		const names: NameLookup = (lower) => {
			const known = knownAt(at);
			// `"s`: the number a String local known to hold one spells, for a
			// conversion to read (issue #407).
			if (lower.startsWith('"')) {
				const held = known.get(lower.slice(1));
				const read = held?.kind === 'string' && !held.contentMutated && normalizeType(env.get(lower.slice(1))) === 'string' ? numberInString(held.value as string) : undefined;
				return read === 'overflow' ? undefined : read;
			}
			const constant = constants.get(lower);
			if (constant) {
				return constant;
			}
			const recent = justAssigned.get(lower);
			if (recent) {
				return recent;
			}
			const local = known.get(lower);
			const type = numericTypeOf(env.get(lower));
			if (local?.kind === 'number' && type) {
				return { value: local.value as number, type };
			}
			// A Boolean is an Integer in arithmetic, True -1: `n - b` with n the
			// largest Long and b True overflows (issue #331, measured in Excel 16.0).
			// Kept a Boolean, as True is, so a Byte takes it as 255 (issue #624).
			if (local?.kind === 'number' && normalizeType(env.get(lower)) === 'boolean') {
				return { value: local.value as number, type: 'integer', boolean: true };
			}
			if (!lower.includes('.')) {
				// `b = F()` with F a Function of the module returning 300 (issue #448).
				const result = functionResultNamed(lower.replace(/\(\)$/, ''), results, member, symbols);
				const resultType = result?.kind === 'number' ? numericTypeOf(result.type) : undefined;
				return result?.kind === 'number' && resultType ? { value: result.value, type: resultType } : undefined;
			}
			// `ws.Rows.Count` with ws As Worksheet is the sheet's (issue #411).
			const head = lower.slice(0, lower.indexOf('.'));
			if (env.has(head)) {
				return normalizeType(env.get(head)) === 'worksheet' ? hostValues.get(lower.slice(head.length + 1)) : undefined;
			}
			return hostValues.get(lower);
		};
		names.declares = (lower) => env.has(lower) || moduleNames.has(lower);
		const sheetCells = wholeSheetCellLocals(source, member, symbols, names, activity);
		names.wholeSheetCells = (lower) => sheetCells.has(lower);
		const groups: VariableGroupNode[] = [];
		forEachVariableGroup(member.body, (group) => { groups.push(group); }, activity);
		checkConstDeclarations(source, groups, constants, activity, push);
		// `t.i = t.i + 1`: a numeric member of a Type value as the target, and
		// `v(2) = 40000` an element of an array in any module (issues #253, #685).
		const memberTarget = (span: Span): AssignmentTarget | undefined => memberAssignmentTarget(source, span, symbols, member, types);
		checkProcedureBody(source, member, env, names, justAssigned, activity, push, memberTarget, (node) => {
			at = node;
		});
		at = undefined;
		checkByValArguments(source, member, symbols, names, activity, push);
		checkAccumulatingLoops(source, member, env, names, knownAt, activity, push);
	}
}

/**
 * An argument the folder can read, passed to a ByVal number parameter of a
 * procedure of the module that cannot hold it: `TakeI(Rows.Count)` with
 * `ByVal i As Integer` converts 1048576 and raises 6 (issue #411, measured
 * in Excel 16.0). A lone literal is argument-type-mismatch's.
 */
function checkByValArguments(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	names: NameLookup,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const signatures = buildModuleTypeSignatures(symbols);
	if (signatures.size === 0) {
		return;
	}
	const own = new Set([proc.name, ...proc.params.map((param) => param.name), ...(procedureSymbolFor(symbols, proc)?.children ?? []).map((child) => child.name)].map((name) => name.toLowerCase()));
	// The With each statement sits in, innermost: `TakeI(.Rows.Count)` inside
	// `With ActiveSheet` (issue #685).
	const withOf = new Map<BodyNode, { sheet: boolean; subject: readonly ChainSegment[] | undefined }>();
	const walk = (body: readonly BodyNode[], within: { sheet: boolean; subject: readonly ChainSegment[] | undefined } | undefined): void => {
		for (const node of body) {
			if (within) {
				withOf.set(node, within);
			}
			let inner = within;
			if (node.kind === 'WithBlock') {
				const header = blockHeaderStatements(source, node).before;
				const toks = header ? statementTokens(source, header.span) : [];
				const segments = tokenText(toks[0]) === 'with' && !toks[1]?.rawText.startsWith('.') ? chainSegments(toks.slice(1)) : undefined;
				inner = { sheet: segments !== undefined && segments.length > 0 && namesSheet(segments, names), subject: segments };
			}
			if (node.kind === 'IfBlock') {
				for (const branch of node.branches) {
					walk(branch.body, inner);
				}
			} else if ('body' in node && Array.isArray(node.body)) {
				walk(node.body as BodyNode[], inner);
			}
		}
	};
	walk(proc.body, undefined);
	const namesAt = (stmt: BodyNode): NameLookup => {
		const within = withOf.get(stmt);
		return !within ? names : Object.assign(
			(lower: string): Typed | undefined => (lower === WITH_SHEET ? (within.sheet ? { value: 0, type: 'long' as const } : undefined) : names(lower)),
			names.declares ? { declares: names.declares } : {},
			names.wholeSheetCells ? { wholeSheetCells: names.wholeSheetCells } : {},
			{ withSubject: () => within.subject },
		);
	};
	forEachStatement(proc.body, (stmt) => {
		const stmtNames = namesAt(stmt);
		for (const span of statementAndBranchSpans(stmt)) {
			const toks = statementTokens(source, span);
			for (let i = 0; i < toks.length; i++) {
				const lower = tokenName(toks[i])?.toLowerCase();
				const signature = lower && !own.has(lower) && toks[i - 1]?.rawText !== '.' ? signatures.get(lower) : undefined;
				if (!signature) {
					continue;
				}
				// `F(a, b)` in a value, `Call F(a, b)`, or the statement `F a, b`.
				const parenthesized = toks[i + 1]?.rawText === '(';
				const statementCall = i === 0 && !parenthesized && toks.length > 1 && toks[1].rawText !== '=';
				if (!parenthesized && !statementCall) {
					continue;
				}
				const close = parenthesized ? matchParenFrom(toks, i + 1) : toks.length;
				const args = close < 0 ? [] : splitTopLevelTokenGroups(toks, parenthesized ? i + 2 : i + 1, ',', close);
				args.forEach((arg, k) => {
					const param = signature.params[k];
					const value = arg.filter((tok) => tok.kind !== 'comment');
					// ByRef takes an expression, not a variable, as a temporary of
					// the parameter's type: `TakeIR(Rows.Count)` overflows too (issue
					// #685, measured in Excel 16.0). A variable is ByRef-mismatch's.
					const expression = !(value.length === 1 && tokenName(value[0]) !== undefined);
					const type = param && (param.byRef === false || expression) && !param.isArray && !param.paramArray ? numericTypeOf(param.type) : undefined;
					if (!type || value.length === 0 || value.some((tok) => tok.rawText === ':=') || literalTyped(value[value.length - 1]) && value.length <= 2) {
						return;
					}
					const folded = new TypedFolder(value, span.start, stmtNames).fold();
					if (!folded || isOverflow(folded)) {
						return;
					}
					const kept = storedValue(folded, type);
					if (!inRange(kept.value, type, kept.exact)) {
						push('arithmeticOverflow', t('vba.diag.overflow.argumentOfIsAndIsOutside', { name: param.name, name2: signature.name, arg: param.byRef === false ? 'ByVal' : 'ByRef', label: RANGES[type].label, list: value.map((tok) => tok.rawText).join(''), value: showNumber(kept.value), type: rangeText(type) }), {
							start: span.start + value[0].start,
							end: span.start + value[value.length - 1].end,
						});
					}
				});
			}
		}
	}, activity);
}
