// Rule family: division-by-zero expression checks and guard/divisor helpers.

import type { HostObjectModel } from '../../host/excelObjectModel';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { evaluateIntegerConstantExpression, type IntegerConstantLookup, resolveRawIntegerConstants } from '../../constants/integerConstantExpression';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, IfBranchNode, LeafStatementNode, ModuleNode, Span } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { type VbaSymbol } from '../../symbols/symbolModel';
import { type PushFn } from '../analysisContext';
import { collectModuleLiteralIntegerConstants, foldIntegerExpressionTokens } from '../constExpr';
import {
	defaultedStraightLine,
	knownLocalLiteralValuesAt,
	unreachableStatementsIn,
	type KnownLocalValue,
	procedureIntegerConstantLookup,
} from '../typeInference';
import { moduleOptionBase } from './arrays';
import { moduleTypes } from '../typeFields';
import { checkEachCounterPass, loopCountersAt } from '../loopCounters';
import { isKnownNumber, typeMemberStatesAt, type MemberState } from '../typeMemberState';
import {
	firstExecutableTokenIndex,
	matchParenFrom,
	rawExpressionTokens,
	statementTokens,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import { functionIntegerResult, knownFunctionResults } from '../functionResults';
import { EMPTY_COLLECTION, straightLineAssignments } from '../straightLineValues';
import { conditionValue } from '../conditionValue';

export function checkDivisionByZeroExpressions(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectIntegerConstants: ReadonlyMap<string, string | undefined> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	hostModel?: HostObjectModel,
): ProcedureStatementVisitor {
	const projectConstants = resolveRawIntegerConstants(projectIntegerConstants ?? new Map(), new Map());
	const moduleConstants = collectModuleLiteralIntegerConstants(mod, activity, projectConstants);
	const types = moduleTypes(source, mod, activity);
	return (member) => {
		const constants = procedureIntegerConstantLookup(
			member, moduleConstants, symbols, projectVisibleSymbols, activity, hostModel,
		);
		// A numeric member of a Type local is 0 until an assignment stores
		// another literal (issue #253): `1 / t.a` raises 11.
		const membersAt = types.size === 0 ? undefined : typeMemberStatesAt(source, symbols, member, types, activity, moduleOptionBase(mod, activity));
		let members: ReadonlyMap<string, MemberState> = new Map();
		// A local the procedure never assigns is 0, and one whose every
		// assignment is `d = 0` is 0 too (issue #119): `10 / d` raises 11.
		// So is one the last assignment before the division sets to 0, though
		// a later one changes it (issue #180).
		const valuesAt = knownLocalLiteralValuesAt(source, member, symbols, activity);
		let known: ReadonlyMap<string, KnownLocalValue> = new Map();
		// A Function of the module that returns 0: `10 / F()` (issue #448).
		const results = knownFunctionResults(source, mod, activity);
		// A loop counter on its first and last passes: `For i = 0 To 3` then
		// `1 / i` divides by 0 on the first (issue #263).
		const counters = loopCountersAt(source, member.body, activity);
		let passValues: ReadonlyMap<string, number> = new Map();
		let heldNow: (lower: string) => readonly VbaToken[] | undefined = () => undefined;
		let emptyCollectionNow: (lower: string) => boolean = () => false;
		let defaulted: ReturnType<typeof defaultedStraightLine> | undefined;
		const lookup: IntegerConstantLookup = {
			get: (name) => {
				const pass = passValues.get(name.toLowerCase());
				if (pass !== undefined) {
					return pass;
				}
				const constant = constants.get(name);
				if (constant !== undefined) {
					return constant;
				}
				const local = known.get(name.toLowerCase());
				if (local?.kind === 'empty') {
					return 0;
				}
				// "0" divides as 0 (issue #491, measured in Excel 16.0).
				if (local?.kind === 'string' && !local.contentMutated && /^\s*[+-]?(0+\.?0*|\.0+)\s*$/.test(local.value as string)) {
					return 0;
				}
				// A Variant the straight line just set to Empty or CDec(0).
				const held = heldNow(name.toLowerCase());
				if (held && ((held.length === 1 && tokenText(held[0]) === 'empty') || zeroConversionCallEnd(held, 0) === held.length - 1)) {
					return 0;
				}
				const field = members.get(name.toLowerCase());
				if (isKnownNumber(field) && Number.isInteger(field.number)) {
					return field.number;
				}
				// `c.Count` of a Collection nothing has added to (issue #614,
				// measured in Excel 16.0: `10 / c.Count` raises 11).
				if (/^[a-z_][a-z0-9_]*[.]count$/i.test(name) && emptyCollectionNow(name.slice(0, -'.count'.length).toLowerCase())) {
					return 0;
				}
				if (local?.kind === 'number' && Number.isInteger(local.value)) {
					return local.value as number;
				}
				return local ? undefined : functionIntegerResult(name, results, member, symbols);
			},
		};
		const guards = divisionGuardRanges(member.body, activity);
		// A statement a known guard keeps from running (issue #273).
		const unreachable = unreachableStatementsIn(source, member, symbols, activity);
		// `d = 0.4` then `10 Mod d` (issue #239).
		const fractionOf = (lower: string): number | undefined => {
			const local = known.get(lower);
			return local?.kind === 'number' && constants.get(lower) === undefined ? (local.value as number) : undefined;
		};
		// A dividend that is Null, or a Variant the straight line just set to
		// Null: Null divided by zero is Null and raises nothing (issue #282,
		// measured in Excel 16.0).
		let reaching: ReturnType<typeof straightLineAssignments> | undefined;
		const nullAt = (stmt: LeafStatementNode) => (tok: VbaToken | undefined): boolean => {
			if (tokenText(tok) === 'null') {
				return true;
			}
			const lower = tok ? tokenName(tok)?.toLowerCase() : undefined;
			const held = lower ? (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt)?.get(lower)?.filter((t) => t.kind !== 'comment') : undefined;
			return held?.length === 1 && tokenText(held[0]) === 'null';
		};
		// A number past the Long range, written or just stored: a literal, or a
		// CDec of one (issue #502).
		const pastLongAt = (stmt: LeafStatementNode) => (tok: VbaToken | undefined): boolean => {
			const outside = (value: VbaToken | undefined): boolean => {
				const text = value?.kind === 'stringLiteral' ? value.rawText.slice(1, -1) : value?.kind === 'integerLiteral' || value?.kind === 'floatLiteral' ? value.rawText.replace(/[!#@%&^]$/, '') : undefined;
				const number = text !== undefined && /^\s*[+-]?\d+(\.\d*)?([eE][+-]?\d+)?\s*$/.test(text) ? Number(text) : NaN;
				return Number.isFinite(number) && Math.abs(Math.round(number)) > 2147483647;
			};
			if (outside(tok)) {
				return true;
			}
			const lower = tok ? tokenName(tok)?.toLowerCase() : undefined;
			const held = lower ? (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt)?.get(lower)?.filter((t) => t.kind !== 'comment') : undefined;
			const conversion = held?.length === 4 && tokenText(held[0]) === 'cdec' && held[1].rawText === '(' && held[3].rawText === ')';
			return held !== undefined && ((held.length === 1 && outside(held[0])) || (conversion && outside(held[2])));
		};
		return (stmt) => {
			if (unreachable.has(stmt)) {
				return;
			}
			known = valuesAt(stmt);
			heldNow = (lower) => (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt)?.get(lower)?.filter((t) => t.kind !== 'comment');
			emptyCollectionNow = (lower) => (defaulted ??= defaultedStraightLine(source, member, symbols, activity)).get(stmt)?.get(lower) === EMPTY_COLLECTION;
			// A single-line If's branch sees the members less what its condition names.
			members = membersAt ? membersAt(stmt, stmt.span.end) : members;
			checkEachCounterPass(source, stmt.span, counters.get(stmt), () => undefined, (values, report) => {
				passValues = values;
				for (const hit of divisionByZeroDivisors(source, stmt.span, lookup, guards, fractionOf, nullAt(stmt), pastLongAt(stmt))) {
					report('divisionByZero', hit.message, hit.span);
				}
			}, push);
			passValues = new Map();
		};
	};
}

/** A name a branch has tested non-zero, and the span the test covers. */
interface DivisionGuard {
	name: string;
	start: number;
	end: number;
}

/**
 * Which names an If condition proves non-zero on its Then arm (`SCALE_BY <> 0`,
 * `n > 0`, `Not n = 0`, a bare `n`) and which it proves zero (`n = 0`, so the
 * Else arm has the non-zero case). A constant that fails the test never
 * reaches the division: `If SCALE_BY <> 0 Then x = 10 / SCALE_BY` with
 * SCALE_BY = 0 runs clean (issue #106, measured in Excel 16.0).
 */
function divisionGuardNames(condition: readonly VbaToken[]): { nonZero: Set<string>; zero: Set<string> } {
	const nonZero = new Set<string>();
	const zero = new Set<string>();
	const words = condition.map((tok) => tokenText(tok));
	const nameAt = (index: number): string | undefined => tokenName(condition[index])?.toLowerCase();
	const isZero = (index: number): boolean => condition[index]?.kind === 'integerLiteral' && /^0+$/.test(condition[index].rawText);
	// Conjuncts each hold on the Then arm; a disjunction proves nothing.
	if (words.includes('or')) {
		return { nonZero, zero };
	}
	let start = 0;
	for (let i = 0; i <= words.length; i++) {
		if (i < words.length && words[i] !== 'and') {
			continue;
		}
		const w = words.slice(start, i);
		const n = (k: number): string | undefined => nameAt(start + k);
		const z = (k: number): boolean => isZero(start + k);
		if (w.length === 1 && n(0)) {
			nonZero.add(n(0)!);
		} else if (w.length === 3 && n(0) && z(2) && (w[1] === '<>' || w[1] === '>' || w[1] === '<')) {
			nonZero.add(n(0)!);
		} else if (w.length === 3 && n(2) && z(0) && (w[1] === '<>' || w[1] === '>' || w[1] === '<')) {
			nonZero.add(n(2)!);
		} else if (w.length === 3 && n(0) && z(2) && w[1] === '=') {
			zero.add(n(0)!);
		} else if (w.length === 4 && w[0] === 'not' && n(1) && w[2] === '=' && z(3)) {
			nonZero.add(n(1)!);
		} else if (w.length === 6 && w[0] === 'not' && w[1] === '(' && n(2) && w[3] === '=' && z(4) && w[5] === ')') {
			nonZero.add(n(2)!);
		} else if (w.length === 2 && w[0] === 'not' && n(1)) {
			zero.add(n(1)!);
		}
		start = i + 1;
	}
	return { nonZero, zero };
}

/** The guards every block If in the body establishes for its arms. */
function divisionGuardRanges(
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
): DivisionGuard[] {
	const out: DivisionGuard[] = [];
	const visit = (nodes: readonly BodyNode[]): void => {
		for (const node of nodes) {
			if (activity?.isInactive(node.span)) {
				continue;
			}
			if (node.kind === 'IfBlock') {
				node.branches.forEach((branch: IfBranchNode, index: number) => {
					if (!branch.conditionRaw) {
						return;
					}
					const condition = rawExpressionTokens(branch.conditionRaw);
					const names = divisionGuardNames(condition);
					for (const name of names.nonZero) {
						out.push({ name, start: branch.span.start, end: branch.span.end });
					}
					const next = node.branches[index + 1];
					if (next?.branchKind === 'else') {
						for (const name of names.zero) {
							out.push({ name, start: next.span.start, end: next.span.end });
						}
					}
				});
			}
			if ('body' in node && Array.isArray(node.body)) {
				visit(node.body as BodyNode[]);
			}
		}
	};
	visit(body);
	return out;
}

function divisionByZeroDivisors(
	source: string,
	span: Span,
	constants: IntegerConstantLookup,
	guards: readonly DivisionGuard[],
	fractionOf?: (lower: string) => number | undefined,
	isNull: (tok: VbaToken | undefined) => boolean = () => false,
	pastLong: (tok: VbaToken | undefined) => boolean = () => false,
): Array<{ operator: string; span: Span; message: string }> {
	const toks = statementTokens(source, span);
	const hits: Array<{ operator: string; span: Span; message: string }> = [];
	// A single-line If guards its own arms.
	const first = firstExecutableTokenIndex(toks);
	let thenIndex = -1;
	let elseIndex = -1;
	let local = { nonZero: new Set<string>(), zero: new Set<string>() };
	if (tokenText(toks[first]) === 'if') {
		thenIndex = toks.findIndex((tok, index) => index > first && tokenText(tok) === 'then');
		if (thenIndex > 0) {
			local = divisionGuardNames(toks.slice(first + 1, thenIndex));
			elseIndex = toks.findIndex((tok, index) => index > thenIndex && tokenText(tok) === 'else');
		}
	}
	for (let i = 0; i < toks.length; i++) {
		const operator = divisionByZeroOperatorLabel(toks[i]);
		if (!operator) {
			continue;
		}
		const divisor = zeroDivisorToken(source, span, toks, i + 1, constants, operator)
			?? fractionalDivisorRoundingToZero(toks, i + 1, operator, fractionOf, constants);
		if (!divisor) {
			continue;
		}
		const divisorName = divisor.length === 1 ? tokenName(divisor[0])?.toLowerCase() : undefined;
		if (divisorName) {
			const inElse = elseIndex >= 0 && i > elseIndex;
			const inThen = thenIndex >= 0 && i > thenIndex && !inElse;
			if ((inThen && local.nonZero.has(divisorName)) || (inElse && local.zero.has(divisorName))) {
				continue;
			}
			const at = span.start + toks[i].start;
			if (guards.some((guard) => guard.name === divisorName && at >= guard.start && at < guard.end)) {
				continue;
			}
		}
		// `0 / 0` raises 6 (Overflow), not 11; `\` and `Mod` raise 11 for it
		// (issue #106, measured in Excel 16.0).
		const dividend = toks[i - 1];
		if (isNull(dividend) && toks[i - 2]?.rawText !== '.') {
			continue;
		}
		// `\` and Mod convert the dividend to a Long first: one past the Long
		// range overflows (6) before the division (issue #502).
		if (operator !== '/' && pastLong(dividend) && toks[i - 2]?.rawText !== '.') {
			continue;
		}
		const dividendZero = dividend !== undefined && (
			(dividend.kind === 'integerLiteral' && /^0+[%&^]?$/.test(dividend.rawText))
			|| (dividend.kind === 'floatLiteral' && Number(dividend.rawText.replace(/[!#@]$/, '')) === 0)
			|| (tokenName(dividend) !== undefined && constants.get(tokenName(dividend)!.toLowerCase()) === 0)
		);
		const message = operator === '/' && dividendZero
			? "Expression divides zero by zero with '/'. This will raise Run-time error '6': Overflow."
			: `Expression uses '${operator}' with a zero divisor. This will raise Run-time error '11': Division by zero.`;
		hits.push({ operator, span: absoluteTokenGroupSpan(span, divisor), message });
	}
	return hits;
}

/**
 * `\` and `Mod` round their operands to whole numbers first, with banker's
 * rounding, so a literal divisor below 0.5 - or exactly 0.5 - is zero to them:
 * `5 \ 0.4` and `5 Mod 0.5` raise 11 (issue #119, measured in Excel 16.0).
 * So is a local holding such a value here: `d = 0.4` then `10 Mod d`
 * (issue #239).
 */
function fractionalDivisorRoundingToZero(
	toks: readonly VbaToken[],
	start: number,
	operator: string,
	fractionOf?: (lower: string) => number | undefined,
	constants?: IntegerConstantLookup,
): VbaToken[] | undefined {
	if (operator === '/') {
		return undefined;
	}
	const name = tokenName(toks[start])?.toLowerCase();
	const held = name && fractionOf && isDivisorAtomBoundary(toks[start + 1]) ? fractionOf(name) : undefined;
	if (held !== undefined) {
		return held !== 0 && Math.abs(held) <= 0.5 ? [toks[start]] : undefined;
	}
	// `10 \ Val("0.4")`: a call the folder reads to a fraction (issue #703).
	if (name && toks[start + 1]?.rawText === '(' && toks[start - 1]?.rawText !== '.' && constants) {
		const end = matchParenFrom(toks, start + 1);
		const call = end > start ? toks.slice(start, end + 1) : [];
		const value = call.length > 0 && isDivisorAtomBoundary(toks[end + 1]) ? evaluateIntegerConstantExpression(call.map((tok) => tok.rawText).join(' '), constants) : undefined;
		return value !== undefined && value !== 0 && Math.abs(value) <= 0.5 ? call : undefined;
	}
	let index = start;
	const group: VbaToken[] = [];
	if (toks[index]?.kind === 'operator' && (toks[index].rawText === '-' || toks[index].rawText === '+')) {
		group.push(toks[index]);
		index++;
	}
	const literal = toks[index];
	if (literal?.kind !== 'floatLiteral' || !isDivisorAtomBoundary(toks[index + 1], operator)) {
		return undefined;
	}
	const value = Math.abs(Number(literal.rawText.replace(/[!#@]$/, '').replace(/[dD]/g, 'E')));
	if (!Number.isFinite(value) || value > 0.5) {
		return undefined;
	}
	group.push(literal);
	return group;
}

function divisionByZeroOperatorLabel(tok: VbaToken | undefined): string | undefined {
	const text = tokenText(tok);
	if (text === '/' || text === '\\') {
		return text;
	}
	return text === 'mod' ? 'Mod' : undefined;
}

function zeroDivisorToken(
	source: string,
	span: Span,
	toks: VbaToken[],
	start: number,
	constants: IntegerConstantLookup,
	operator: string,
): VbaToken[] | undefined {
	const first = toks[start];
	if (!first) {
		return undefined;
	}
	if (first.rawText === '(') {
		const close = matchParenFrom(toks, start);
		if (close < 0 || !isDivisorAtomBoundary(toks[close + 1], operator)) {
			return undefined;
		}
		return zeroDivisorExpression(source, span, toks, start + 1, close, constants);
	}
	if (
		first.kind === 'operator' &&
		(first.rawText === '+' || first.rawText === '-')
	) {
		const signed = zeroDivisorAtomTokenGroup(toks, start + 1, constants, operator);
		return signed ? [first, ...signed] : undefined;
	}
	return zeroDivisorAtomTokenGroup(toks, start, constants, operator);
}

function zeroDivisorExpression(
	source: string,
	span: Span,
	toks: VbaToken[],
	start: number,
	endExclusive: number,
	constants: IntegerConstantLookup,
): VbaToken[] | undefined {
	if (start >= endExclusive) {
		return undefined;
	}
	const folded = foldIntegerExpressionTokens(source, span, toks, start, endExclusive, constants);
	if (folded === 0) {
		return toks.slice(start, endExclusive);
	}
	// A comparison known False is 0: `5 / (n = 2)` with n = 1 (issue #491).
	const inner = toks.slice(start, endExclusive);
	let depth = 0;
	const compares = inner.some((tok) => {
		depth += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
		return depth === 0 && ['=', '<>', '<', '>', '<=', '>='].includes(tok.rawText);
	});
	if (compares && conditionValue(inner, { value: (lower) => constants.get(lower) }) === false) {
		return inner;
	}
	if (toks[start]?.rawText === '(') {
		const close = matchParenFrom(toks, start);
		if (close === endExclusive - 1) {
			return zeroDivisorExpression(source, span, toks, start + 1, close, constants);
		}
	}
	if (
		endExclusive === start + 2 &&
		toks[start]?.kind === 'operator' &&
		(toks[start].rawText === '+' || toks[start].rawText === '-') &&
		isZeroDivisorAtom(toks[start + 1], constants)
	) {
		return [toks[start], toks[start + 1]];
	}
	if (endExclusive === start + 1 && isZeroDivisorAtom(toks[start], constants)) {
		return [toks[start]];
	}
	if (zeroConversionCallEnd(toks, start, constants) === endExclusive - 1) {
		return toks.slice(start, endExclusive);
	}
	return undefined;
}

function zeroDivisorAtomTokenGroup(
	toks: readonly VbaToken[],
	start: number,
	constants: IntegerConstantLookup,
	operator: string,
): VbaToken[] | undefined {
	const first = toks[start];
	const firstName = first ? tokenName(first) : undefined;
	// Recognize VBA-qualified conversions before the member-access branch,
	// which rejects a following '(' (issue #898).
	const close = zeroConversionCallEnd(toks, start, constants);
	if (close !== undefined && isDivisorAtomBoundary(toks[close + 1], operator)) {
		return toks.slice(start, close + 1);
	}
	const member = toks[start + 2];
	const memberName = member ? tokenName(member) : undefined;
	if (firstName && toks[start + 1]?.rawText === '.' && memberName) {
		// Only treat `first.member` as the complete divisor when nothing extends
		// the member-access chain past it; otherwise `a.Zero.Foo` / `a.Zero(i)`
		// would mis-match on the inner `a.Zero == 0` lookup.
		if (!isDivisorAtomBoundary(toks[start + 3], operator)) {
			return undefined;
		}
		return constants.get(`${firstName}.${memberName}`.toLowerCase()) === 0
			? [first, toks[start + 1], member]
			: undefined;
	}
	// A bare atom only stands alone when it is not itself a member-access head or
	// a call target (a following '.' or '(' means more of the expression follows).
	if (isZeroDivisorAtom(first, constants) && isDivisorAtomBoundary(toks[start + 1], operator)) {
		return [first];
	}
	// `F()`, a Function of the module that returns 0 (issue #448).
	if (firstName && toks[start + 1]?.rawText === '(' && toks[start + 2]?.rawText === ')' && isDivisorAtomBoundary(toks[start + 3], operator)
		&& toks[start - 1]?.rawText !== '.' && constants.get(`${firstName}()`) === 0) {
		return toks.slice(start, start + 3);
	}
	// `Int(0.9)`, `Fix(-0.9)`, `Round(0.5)`: a number made whole, 0 (issue
	// #286). `Sign1(-1)`: a Function of the module that returns 0 for these
	// arguments (issue #562).
	if (firstName && toks[start + 1]?.rawText === '(' && toks[start - 1]?.rawText !== '.') {
		const end = matchParenFrom(toks, start + 1);
		const call = end > start ? toks.slice(start, end + 1) : [];
		if (call.length > 0 && isDivisorAtomBoundary(toks[end + 1], operator)
			&& evaluateIntegerConstantExpression(call.map((tok) => tok.rawText).join(' '), constants) === 0) {
			return call;
		}
	}
	return undefined;
}

/** Conversions to a whole-number type, which round their argument half to even. */
const WHOLE_CONVERSIONS: ReadonlySet<string> = new Set(['cbyte', 'cint', 'clng', 'clnglng', 'clngptr']);
const FRACTIONAL_CONVERSIONS: ReadonlySet<string> = new Set(['csng', 'cdbl', 'ccur', 'cdec']);

/**
 * Where a conversion of a literal that comes out 0 ends: `CLng(0)`,
 * `CDbl(0)`, `CLng(0.4)`, which rounds to 0 (issue #219, measured in Excel
 * 16.0; `10 / CDbl(0.4)` runs). A `VBA.` qualifier is allowed.
 */
function zeroConversionCallEnd(toks: readonly VbaToken[], start: number, constants?: IntegerConstantLookup): number | undefined {
	let index = start;
	if (tokenText(toks[index]) === 'vba' && toks[index + 1]?.rawText === '.') {
		index += 2;
	}
	const name = tokenText(toks[index]);
	const whole = WHOLE_CONVERSIONS.has(name);
	if ((!whole && !FRACTIONAL_CONVERSIONS.has(name)) || toks[index + 1]?.rawText !== '(' || toks[start - 1]?.rawText === '.') {
		return undefined;
	}
	const close = matchParenFrom(toks, index + 1);
	const inner = close < 0 ? [] : toks.slice(index + 2, close);
	const signed = inner.length === 2 && (inner[0].rawText === '-' || inner[0].rawText === '+');
	const literal = inner.length === 1 ? inner[0] : signed ? inner[1] : undefined;
	// `CByte(o)` with o a Boolean still False, `CLng(v)` with v Empty (issue #491).
	if (literal && constants && isZeroDivisorAtom(literal, constants)) {
		return close;
	}
	if (!literal || (literal.kind !== 'integerLiteral' && literal.kind !== 'floatLiteral')) {
		return undefined;
	}
	if (isZeroNumericLiteral(literal)) {
		return close;
	}
	const value = Math.abs(Number(literal.rawText.replace(/[!#@%&^]$/, '').replace(/[dD]/g, 'E')));
	return whole && Number.isFinite(value) && value <= 0.5 ? close : undefined;
}

/**
 * True when `tok` terminates a divisor atom: end-of-tokens, a closing paren, a
 * comma, or any operator that is NOT a member-access dot or call-opening paren.
 * Matching another '.' or '(' means the atom continues, so the group is not the
 * whole divisor.
 */
function isDivisorAtomBoundary(tok: VbaToken | undefined, operator?: string): boolean {
	if (!tok) {
		return true;
	}
	const raw = tok.rawText;
	if (raw === '.' || raw === '!' || raw === '(' || raw === '^') {
		return false;
	}
	if (operator === '\\' && (raw === '*' || raw === '/')) {
		return false;
	}
	if (operator === 'Mod' && (raw === '*' || raw === '/' || raw === '\\')) {
		return false;
	}
	return true;
}

function isZeroDivisorAtom(
	tok: VbaToken | undefined,
	constants: IntegerConstantLookup,
): boolean {
	// False is 0 as a number: `1 \ False` raises 11 (issue #458, measured in
	// Excel 16.0).
	if (isZeroNumericLiteral(tok) || (tok?.kind === 'keyword' && (tokenText(tok) === 'false' || tokenText(tok) === 'empty'))) {
		return true;
	}
	const name = tok ? tokenName(tok) : undefined;
	return name !== undefined && constants.get(name.toLowerCase()) === 0;
}

function isZeroNumericLiteral(tok: VbaToken | undefined): boolean {
	if (!tok || (tok.kind !== 'integerLiteral' && tok.kind !== 'floatLiteral')) {
		return false;
	}
	const normalized = tok.rawText
		.replace(/[!#@%&^]$/, '')
		.replace(/[dD]/g, 'E');
	const hex = /^&[hH]([0-9A-Fa-f]+)$/.exec(normalized);
	if (hex) {
		return Number.parseInt(hex[1], 16) === 0;
	}
	const octal = /^&[oO]([0-7]+)$/.exec(normalized);
	if (octal) {
		return Number.parseInt(octal[1], 8) === 0;
	}
	if (!/^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(normalized)) {
		return false;
	}
	return Number(normalized) === 0;
}

function absoluteTokenGroupSpan(base: Span, toks: readonly VbaToken[]): Span {
	return { start: base.start + toks[0].start, end: base.start + toks[toks.length - 1].end };
}
