// Condition facts, known expression values, and branch-arm evaluation for
// straight-line reaching-assignment analysis.

import type { VbaToken } from '../lexer/tokenKinds';
import type { BodyNode } from '../parser/nodes';
import { isLeafStatement } from '../parser/nodes';
import { bankersRound, evaluateIntegerConstantExpression, parseVbaIntegerLiteral } from '../constants/integerConstantExpression';
import { resolveScalarPrimitiveType } from '../runtime/vbaScalarAliases';
import { dateLiteralSerial } from '../constants/dateLiteral';
import { matchParenFrom, splitTopLevelTokenGroups } from '../lexer/tokenHelpers';
import { selectArms } from './blockHeaders';
import { conditionValue, ifConditionTokens, numberValue, type ConditionFacts } from './conditionValue';
import { moduleCompare, type ModuleCompare } from './knownStringCalls';
import {
	blockHeaderLineSpan,
	rawExpressionTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from './walker';
import {
	EMPTY_COLLECTION,
	literalOf,
	OBJECT_NOTHING,
	VARIANT_EMPTY,
	walkEnv,
	type DeclaredFacts,
	type ReachingAssignments,
} from './straightLineValuesState';

/**
 * An expression of whole numbers and names that hold them here, as the
 * tokens of its value, or undefined: `b + 1` with b at 5 is `6`. Kept to
 * the Long range.
 */
export function knownSum(value: readonly VbaToken[], before: ReachingAssignments): readonly VbaToken[] | undefined {
	const result = evaluateIntegerConstantExpression(value.map((tok) => tok.rawText).join(' '), {
		get: (lower) => {
			const held = literalOf(before.get(lower));
			return typeof held === 'number' ? held : undefined;
		},
	});
	return result !== undefined && Number.isInteger(result) && result >= -2147483648 && result <= 2147483647 ? rawExpressionTokens(String(result)) : undefined;
}

/**
 * A built-in call the walk can work out, as the tokens of its whole-number
 * result: `n = Len(s)` with s at "abcde" is `5` (issue #685). Not into a
 * String, which would hold the number's text.
 */
export function knownCall(source: string, value: readonly VbaToken[], before: ReachingAssignments, target: string): readonly VbaToken[] | undefined {
	if (!value.some((tok, i) => tokenName(tok) !== undefined && value[i + 1]?.rawText === '(') || walkEnv.declared?.type(target) === 'string') {
		return undefined;
	}
	const result = numberValue(value, factsFrom(before, source));
	return result !== undefined && Number.isInteger(result) && result >= -2147483648 && result <= 2147483647 ? rawExpressionTokens(String(result)) : undefined;
}

/** The numbers and strings the reaching assignments give their names, for a condition. */
export function factsFrom(current: ReachingAssignments, source: string): ConditionFacts {
	const declared = walkEnv.declared;
	return {
		value: (lower) => heldValue(current, lower, declared),
		isNothing: (lower) => (current.get(lower) === OBJECT_NOTHING ? true : current.get(lower) === EMPTY_COLLECTION ? false : undefined),
		range: (lower) => datePartRange(current.get(lower)),
		compare: moduleCompare(source),
		isNull: (lower) => {
			if (current.get(lower) === VARIANT_EMPTY) {
				return false;
			}
			const value = current.get(lower)?.filter((tok) => tok.kind !== 'comment');
			return value?.length === 1 && tokenText(value[0]) === 'null' ? true : undefined;
		},
		typeOf: (lower) => declared?.type(lower),
		bounds: (lower) => declared?.bounds(lower),
		isEmpty: (lower) => {
			const t = declared?.type(lower);
			if (t !== undefined && t !== 'variant') {
				return false;
			}
			return current.get(lower) === VARIANT_EMPTY ? true : heldValue(current, lower, declared) !== undefined ? false : undefined;
		},
		count: (lower) => (current.get(lower) === EMPTY_COLLECTION ? 0 : undefined),
	};
}

/** The declared types a fraction is kept whole in, half to even: `n As Long = 2.5` holds 2. */
const WHOLE_TYPES: ReadonlySet<string> = new Set(['byte', 'integer', 'long', 'longlong', 'longptr']);

/**
 * The number or string a name holds where the walk knows it (issue #691):
 * a literal, as its declared type stores it, a date as its serial, or a
 * Const or Enum member of the module, `m = mA` and the bare `mB`. A
 * fraction or a date into a type the walk does not know is not followed.
 */
function heldValue(current: ReachingAssignments, lower: string, declared: DeclaredFacts | undefined): number | string | undefined {
	const toks = current.get(lower);
	const rawType = declared?.type(lower);
	const type = rawType ? resolveScalarPrimitiveType(rawType) : undefined;
	const literal = literalOf(toks);
	if (literal !== undefined) {
		if (type === 'boolean' && typeof literal === 'number') {
			return literal === 0 ? 0 : -1;
		}
		// A numeric variable assigned a string literal (e.g. `Dim i As Integer: i = "5"`)
		// stores a coerced number, not a String; keeping the raw string would make
		// `i = "05"` evaluate as `"5" = "05"` -> False.
		if (typeof literal === 'string' && type !== undefined && (WHOLE_TYPES.has(type) || type === 'single' || type === 'double' || type === 'currency' || type === 'date' || type === 'boolean')) {
			return undefined;
		}
		return literal;
	}
	if (!toks) {
		return declared?.constant(lower);
	}
	const value = toks.filter((tok) => tok.kind !== 'comment');
	if (value.length !== 1) {
		return undefined;
	}
	const tok = value[0];
	if (tok.kind === 'identifier') {
		return toks === VARIANT_EMPTY ? undefined : declared?.constant(tokenName(tok)?.toLowerCase() ?? '');
	}
	const number = tok.kind === 'floatLiteral' ? Number(tok.rawText.replace(/[!#@]$/, '').replace(/[dD]/, 'e'))
		: tok.kind === 'dateLiteral' ? dateLiteralSerial(tok.rawText) : undefined;
	if (number === undefined || !Number.isFinite(number) || type === undefined) {
		return undefined;
	}
	if (type === 'boolean') {
		return number === 0 ? 0 : -1;
	}
	if (WHOLE_TYPES.has(type)) {
		return bankersRound(number) + 0;
	}
	// A Single compares with a literal in ways this does not follow
	// (`f = 0.1` is True for f As Single = 0.1, measured), so only a value
	// a Single holds exactly is used; a Currency only one of four places.
	if (type === 'single') {
		return Math.fround(number) === number ? number : undefined;
	}
	if (type === 'currency') {
		return Number.isInteger(number * 10000) ? number : undefined;
	}
	return type === 'double' || type === 'date' || type === 'variant' ? number : undefined;
}

/** What VBA's date-part functions return: Second(Now) is 0 to 59. */
const DATE_PART_RANGES: Readonly<Record<string, readonly [number, number]>> = {
	second: [0, 59], minute: [0, 59], hour: [0, 23], day: [1, 31], month: [1, 12], weekday: [1, 7],
};

/**
 * The range a value lies in where it is a date part plus or minus whole
 * numbers: `Second(Now) + 1000` is 1000 to 1059 (issue #565, measured in
 * Excel 16.0: `If b > 5000` is then False on every run).
 */
function datePartRange(value: readonly VbaToken[] | undefined): readonly [number, number] | undefined {
	const toks = (value ?? []).filter((tok) => tok.kind !== 'comment');
	let range: [number, number] | undefined;
	let sign = 1;
	for (let i = 0; i < toks.length;) {
		const word = tokenText(toks[i]);
		let part: readonly [number, number] | undefined;
		if (toks[i].kind === 'integerLiteral') {
			const n = parseVbaIntegerLiteral(toks[i].rawText);
			if (n === undefined) {
				return undefined;
			}
			part = [n, n];
			i++;
		} else if (DATE_PART_RANGES[word] && toks[i + 1]?.rawText === '(' && toks[i - 1]?.rawText !== '.') {
			const close = matchParenFrom(toks, i + 1);
			if (close < 0) {
				return undefined;
			}
			part = DATE_PART_RANGES[word];
			i = close + 1;
		} else {
			return undefined;
		}
		const next: [number, number] = sign > 0 ? [part[0], part[1]] : [-part[1], -part[0]];
		range = range ? [range[0] + next[0], range[1] + next[1]] : next;
		if (i >= toks.length) {
			break;
		}
		if (toks[i].rawText !== '+' && toks[i].rawText !== '-') {
			return undefined;
		}
		sign = toks[i].rawText === '+' ? 1 : -1;
		i++;
	}
	// A lone number is a literal, which the value holds exactly.
	return range && toks.some((tok) => DATE_PART_RANGES[tokenText(tok)]) ? range : undefined;
}

/**
 * The arm of an If or a Select that runs when the walk knows its outcome:
 * every arm, and the one taken (undefined when none is). Undefined when
 * the outcome is not known.
 */
export function knownArm(source: string, node: BodyNode, entry: ReachingAssignments): { arms: readonly (readonly BodyNode[])[]; taken: readonly BodyNode[] | undefined } | undefined {
	const facts = factsFrom(entry, source);
	if (node.kind === 'IfBlock') {
		const arms = node.branches.map((branch) => branch.body);
		for (const branch of node.branches) {
			if (branch.branchKind === 'else') {
				return { arms, taken: branch.body };
			}
			const condition = ifConditionTokens(statementTokensAfterLeadingLabel(source, branch.headerSpan));
			const known = condition ? conditionValue(condition, facts) : undefined;
			if (known === undefined) {
				return undefined;
			}
			if (known) {
				return { arms, taken: branch.body };
			}
		}
		return { arms, taken: undefined };
	}
	if (node.kind !== 'SelectBlock') {
		return undefined;
	}
	// `Select Case d` with d known: the first Case whose values match.
	const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
	const selector = header.length === 3 && tokenText(header[1]) === 'case' ? literalOf(header.slice(2)) ?? factsFrom(entry, source).value(tokenName(header[2])?.toLowerCase() ?? '') : undefined;
	if (selector === undefined) {
		return undefined;
	}
	// A string selector matches by the module's Option Compare (issue #686).
	const compare = moduleCompare(source);
	const arms = selectArms(source, node.body as BodyNode[]);
	for (const arm of arms) {
		const caseLine = arm.find((stmt) => isLeafStatement(stmt) && tokenText(statementTokensAfterLeadingLabel(source, stmt.span)[0]) === 'case');
		if (!caseLine) {
			continue;
		}
		const matched = caseMatches(statementTokensAfterLeadingLabel(source, caseLine.span), selector, compare);
		if (matched === undefined) {
			return undefined;
		}
		if (matched) {
			return { arms, taken: arm };
		}
	}
	return { arms, taken: undefined };
}

/**
 * Whether a `Case` line's values take the selector: literals, `Is op v`,
 * `a To b`, Else. A string compares by the module's Option Compare
 * (issue #686), as conditionValue decides it.
 */
function caseMatches(toks: readonly VbaToken[], selector: number | string, compare: ModuleCompare): boolean | undefined {
	if (tokenText(toks[1]) === 'else') {
		return true;
	}
	const literal = (value: number | string): string => (typeof value === 'number' ? String(value) : `"${value.replace(/"/g, '""')}"`);
	const decide = (text: string): boolean | undefined => conditionValue(rawExpressionTokens(text), { value: () => undefined, compare });
	let anyUnknown = false;
	for (const item of splitTopLevelTokenGroups(toks.slice(1), 0, ',')) {
		let matched: boolean | undefined;
		const to = item.findIndex((tok) => tokenText(tok) === 'to');
		if (tokenText(item[0]) === 'is' && item[1]?.kind === 'operator') {
			const value = literalOf(item.slice(2));
			matched = value === undefined || typeof value !== typeof selector ? undefined : decide(`${literal(selector)} ${item[1].rawText} ${literal(value)}`);
		} else if (to > 0) {
			const low = literalOf(item.slice(0, to));
			const high = literalOf(item.slice(to + 1));
			matched = low === undefined || high === undefined || typeof low !== typeof selector || typeof high !== typeof selector ? undefined
				: decide(`${literal(selector)} >= ${literal(low)} And ${literal(selector)} <= ${literal(high)}`);
		} else {
			const value = literalOf(item);
			matched = value === undefined || typeof value !== typeof selector ? undefined : decide(`${literal(selector)} = ${literal(value)}`);
		}
		if (matched === true) {
			return true;
		}
		if (matched === undefined) {
			anyUnknown = true;
		}
	}
	return anyUnknown ? undefined : false;
}
