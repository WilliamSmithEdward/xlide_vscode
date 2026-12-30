// Shared token, ReDim-parsing, and bound-expression helpers for array diagnostics.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import {
	bankersRound,
	evaluateIntegerConstantExpression,
	parseVbaIntegerLiteral,
	resolveRawIntegerConstants,
	type IntegerConstantLookup,
} from '../../constants/integerConstantExpression';
import { tokenize } from '../../lexer/tokenize';
import { t } from '../../i18n';
import type { VbaToken } from '../../lexer/tokenKinds';
import { parseFixedLengthStringType } from '../../parser/fixedLengthString';
import type {
	ModuleNode,
	Span
} from '../../parser/nodes';
import { collectModuleLiteralIntegerConstants } from '../constExpr';
import {
	absoluteSpan,
	activeModuleMembers,
	matchParenFrom,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText
} from '../walker';
import { consumeDeclarationTypeName } from './declarationsPlacement';


export interface RedimDimension {
	key?: string;
	lowerKey?: string;
	/** Whether the bound writes a lower, `1 To n`; without one it takes the Option Base. */
	lowerWritten?: boolean;
	lowerValue?: number;
	upperValue?: number;
	span: Span;
}

export interface RedimTarget {
	name: string;
	span: Span;
	preserve: boolean;
	dimensions: RedimDimension[];
	/** The element type an `As` after the bounds names, with its token. */
	asType?: { name: string; span: Span };
}

/**
 * One ReDim target, its comments left out: the target without its As
 * clause, the name before its bounds, and whether the bounds are missing.
 * An empty target is left to other checks.
 */
export function redimTargetBounds(content: readonly VbaToken[]): { target: VbaToken[]; name: VbaToken[]; missing: boolean } {
	// The As clause starts at an `As` outside parentheses that is no member's name.
	let depth = 0;
	let end = content.length;
	for (let i = 0; i < content.length; i++) {
		const raw = content[i].rawText;
		depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
		if (depth === 0 && isKeywordAt(content, i, 'as')) {
			end = i;
			break;
		}
	}
	const target = content.slice(0, end);
	// A target with no parentheses has no bounds. One whose parentheses do not
	// balance, `ReDim a(1` while typing, is the unbalanced-parentheses check's,
	// and one that goes on after them, `ReDim a(1) = 2`, is left alone.
	const open = target.at(-1)?.rawText === ')' ? matchingOpenParen(target, target.length - 1) : -1;
	if (target.some((tok) => tok.rawText === '(' || tok.rawText === ')') && (open <= 0 || !parenthesesBalance(target))) {
		return { target, name: target, missing: false };
	}
	const name = open > 0 ? target.slice(0, open) : target;
	// What comes before the bounds is a name or a member: `ReDim a b` is left alone.
	if (!isNameChain(name)) {
		return { target, name, missing: false };
	}
	const bounds = open > 0 ? splitTopLevelTokenGroups(target.slice(open + 1, -1), ',') : [];
	const missing = !(open > 0 && bounds.every((dimension) => dimension.length > 0 && !hasEmptyToSide(dimension)));
	return { target, name, missing };
}

/** `To 3` or `1 To`: a dimension's To with nothing on one side. A member named To, `o.To`, is no To. */
function hasEmptyToSide(dimension: readonly VbaToken[]): boolean {
	let depth = 0;
	return dimension.some((tok, i) => {
		depth += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
		return depth === 0 && isKeywordAt(dimension, i, 'to') && (i === 0 || i === dimension.length - 1);
	});
}

/**
 * `a`, `a$`, `t.x`, `.x`, `o!x` or `u(1).x`: names joined by `.` or `!`, each
 * but the last may take a subscript, a type character after the last.
 */
function isNameChain(toks: readonly VbaToken[]): boolean {
	let i = toks[0]?.rawText === '.' ? 1 : 0;
	for (;;) {
		if (!tokenName(toks[i])) {
			return false;
		}
		if (toks[i + 1]?.rawText === '(') {
			const close = matchParenFrom(toks, i + 1);
			if (close < 0 || (toks[close + 1]?.rawText !== '.' && toks[close + 1]?.rawText !== '!') || !toks[close + 2]) {
				return false;
			}
			i = close + 2;
			continue;
		}
		const next = toks[i + 1];
		if (next && (next.rawText === '.' || next.rawText === '!') && toks[i + 2]) {
			i += 2;
			continue;
		}
		const suffix = next && next.start === toks[i].end && /^[%&^@!#$]$/.test(next.rawText) ? 1 : 0;
		return i + 1 + suffix === toks.length;
	}
}

/** Every `)` closes a `(` before it, and every `(` is closed. */
function parenthesesBalance(toks: readonly VbaToken[]): boolean {
	let depth = 0;
	for (const tok of toks) {
		depth += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
		if (depth < 0) {
			return false;
		}
	}
	return depth === 0;
}

/** The index of the `(` that the `)` at `close` closes, or -1. */
function matchingOpenParen(toks: readonly VbaToken[], close: number): number {
	let depth = 0;
	for (let i = close; i >= 0; i--) {
		if (toks[i].rawText === ')') {
			depth++;
		} else if (toks[i].rawText === '(' && --depth === 0) {
			return i;
		}
	}
	return -1;
}

export function redimTargets(source: string, span: Span): Array<{ name: string; span: Span }> {
	return redimStatementTargets(source, span).map((target) => ({
		name: target.name,
		span: target.span,
	}));
}

export function redimStatementTargets(source: string, span: Span): RedimTarget[] {
	return redimTargetsFromTokens(span, statementTokensAfterLeadingLabel(source, span));
}

function redimTargetsFromTokens(span: Span, toks: readonly VbaToken[]): RedimTarget[] {
	if (tokenText(toks[0]) !== 'redim') {
		return [];
	}
	const preserve = tokenText(toks[1]) === 'preserve';
	const start = preserve ? 2 : 1;
	const out: RedimTarget[] = [];
	for (const group of splitTopLevelTokenGroups(toks.slice(start), ',')) {
		const target = redimTargetFromGroup(span, group, preserve);
		if (target) {
			out.push(target);
		}
	}
	return out;
}

/**
 * ReDim allocations embedded in a single-line `If cond Then ReDim a(...)` (and
 * its `Else ReDim b(...)` arm). The parser keeps single-line If statements as
 * one leaf, so redimStatementTargets - which requires `redim` as the first
 * token - never sees them, and the generic index-access scan would otherwise
 * flag the ReDim's own target as an unallocated access.
 */
export function singleLineIfRedimTargets(source: string, span: Span): RedimTarget[] {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'if') {
		return [];
	}
	const out: RedimTarget[] = [];
	for (let i = 1; i < toks.length - 1; i++) {
		const word = tokenText(toks[i]);
		if ((word !== 'then' && word !== 'else') || tokenText(toks[i + 1]) !== 'redim') {
			continue;
		}
		let end = toks.length;
		for (let j = i + 2; j < toks.length; j++) {
			if (tokenText(toks[j]) === 'else') {
				end = j;
				break;
			}
		}
		out.push(...redimTargetsFromTokens(span, toks.slice(i + 1, end)));
	}
	return out;
}

function redimTargetFromGroup(
	base: Span,
	group: readonly VbaToken[],
	preserve: boolean,
): RedimTarget | undefined {
	const content = group.filter((tok) => tok.kind !== 'comment');
	const nameTok = content[0];
	const name = tokenName(nameTok);
	if (!name || !nameTok) {
		return undefined;
	}
	// A qualified ReDim target (`ReDim x.arr(...)` or `ReDim x!arr(...)`) resizes
	// a member array, not the base variable. The scalar/fixed-array shape checks
	// only apply to a simple local/module variable, and the member's declared
	// shape is not resolvable here, so skip qualified targets rather than mistake
	// the container for the array being resized.
	if (content[1]?.rawText === '.' || content[1]?.rawText === '!') {
		return undefined;
	}
	const dimensions: RedimDimension[] = [];
	let asType: RedimTarget['asType'];
	if (content[1]?.rawText === '(') {
		const close = matchParenFrom(content, 1);
		if (close > 1 && tokenText(content[close + 1]) === 'as') {
			let typeStart = close + 2;
			if (tokenText(content[typeStart]) === 'new') {
				typeStart++;
			}
			if (!parseFixedLengthStringType(content, typeStart)) {
				const typeEnd = consumeDeclarationTypeName(content, typeStart);
				if (typeEnd > typeStart) {
					const nameTokens = content.slice(typeStart, typeEnd);
					asType = {
						name: nameTokens.map((tok) => tok.rawText).join(''),
						span: tokenGroupSpan(base, nameTokens),
					};
				}
			}
		}
		if (close > 1) {
			for (const part of splitTopLevelTokenGroups(content.slice(2, close), ',')) {
				const dimTokens = part.filter((tok) => tok.kind !== 'comment');
				if (dimTokens.length === 0) {
					continue;
				}
				const bound = comparableArrayBoundKey(dimTokens);
				dimensions.push({
					key: bound.key,
					lowerKey: bound.lowerKey,
					lowerWritten: dimTokens.some((tok) => tokenText(tok) === 'to'),
					lowerValue: bound.lowerValue,
					upperValue: bound.upperValue,
					span: tokenGroupSpan(base, dimTokens),
				});
			}
		}
	}
	return {
		name,
		span: absoluteSpan(base, nameTok),
		preserve,
		dimensions,
		...(asType ? { asType } : {}),
	};
}

function comparableArrayBoundKey(
	toks: readonly VbaToken[],
): { key?: string; lowerKey?: string; lowerValue?: number; upperValue?: number } {
	const toIndex = toks.findIndex((tok) => tokenText(tok) === 'to');
	if (toIndex > 0) {
		const lower = comparableArrayBoundExpression(toks.slice(0, toIndex));
		const upper = comparableArrayBoundExpression(toks.slice(toIndex + 1));
		return {
			key: lower.key && upper.key ? `${lower.key}to${upper.key}` : undefined,
			lowerKey: lower.key,
			lowerValue: lower.value,
			upperValue: upper.value,
		};
	}
	const upper = comparableArrayBoundExpression(toks);
	return { key: upper.key, upperValue: upper.value };
}

function comparableArrayBoundExpression(toks: readonly VbaToken[]): { key?: string; value?: number } {
	return {
		key: comparableArrayBoundExpressionKey(toks),
		value: comparableArrayBoundExpressionValue(toks),
	};
}

function comparableArrayBoundExpressionKey(toks: readonly VbaToken[]): string | undefined {
	const parts: string[] = [];
	for (const tok of toks) {
		const word = tokenText(tok);
		if (
			tok.kind === 'integerLiteral' ||
			tok.rawText === '+' ||
			tok.rawText === '-' ||
			word === 'to'
		) {
			parts.push(word || tok.rawText.toLowerCase());
			continue;
		}
		return undefined;
	}
	return parts.length > 0 ? parts.join('') : undefined;
}

/**
 * Folds a `lower To upper` array bound that is built only from signed integer
 * literals (`-3`, `1 + 2`). This is intentionally a literal-only subset of
 * {@link evaluateIntegerConstantExpression}: variable/Const bounds are
 * deliberately left unevaluated so the rule stays quiet on them (see rule docs)
 * rather than reusing the full constant evaluator.
 */
export function comparableArrayBoundExpressionValue(toks: readonly VbaToken[]): number | undefined {
	let value = 0;
	let sign = 1;
	let expectingValue = true;
	let sawValue = false;
	for (const tok of toks) {
		if (expectingValue) {
			if (tok.rawText === '+' || tok.rawText === '-') {
				sign *= tok.rawText === '-' ? -1 : 1;
				continue;
			}
			if (tok.kind !== 'integerLiteral') {
				return undefined;
			}
			const parsed = parseVbaIntegerLiteral(tok.rawText);
			if (parsed === undefined) {
				return undefined;
			}
			const next = value + sign * parsed;
			if (!Number.isSafeInteger(next)) {
				return undefined;
			}
			value = next;
			sign = 1;
			expectingValue = false;
			sawValue = true;
			continue;
		}
		if (tok.rawText === '+' || tok.rawText === '-') {
			sign = tok.rawText === '-' ? -1 : 1;
			expectingValue = true;
			continue;
		}
		return undefined;
	}
	return sawValue && !expectingValue ? value : undefined;
}

/** VBA allows at most 60 array dimensions. */
export const MAX_ARRAY_DIMENSIONS = 60;

/** How a declaration's bounds are read: whole-number Consts first, then VBA's typed folding. */
export interface BoundScope {
	lookup: () => IntegerConstantLookup;
	fold: (text: string) => number | undefined;
}

/** The module's integer constants and Enum members, over the project's Public ones. */
export function moduleIntegerConstants(
	mod: ModuleNode,
	projectIntegerConstants: ReadonlyMap<string, string | undefined> | undefined,
	activity: ConditionalActivityTracker | undefined,
): Map<string, number | undefined> {
	const projectConstants = resolveRawIntegerConstants(projectIntegerConstants ?? new Map(), new Map());
	return collectModuleLiteralIntegerConstants(mod, activity, projectConstants);
}

/**
 * A dimension's bounds when the lower is above the upper, folded through
 * constants. With no `To`, the lower bound is Option Base. A bound that is a
 * lone float literal is rounded half to even, as VBA rounds it: `1.5 To 1` is
 * refused and `2.5 To 2` is not (issue #209). Undefined when either bound is
 * unknown or the bounds are fine.
 */
/** One dimension's bounds where they are known: the lower one only when it is written. */
interface DimensionBounds {
	lower?: number;
	upper?: number;
	explicitLower: boolean;
	/** A bound holds a type-suffixed literal its type cannot hold, a compile error of its own. */
	malformedLiteral: boolean;
	/** Each written bound's text, for a reading past whole numbers. */
	lowerText?: string;
	upperText?: string;
}

function dimensionBounds(source: string, span: Span, lookup: IntegerConstantLookup): DimensionBounds {
	const text = source.slice(span.start, span.end);
	const toks = tokenize(text).filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline');
	let depth = 0;
	let to = -1;
	for (let i = 0; i < toks.length && to < 0; i++) {
		const raw = toks[i].rawText;
		depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
		if (depth === 0 && tokenText(toks[i]) === 'to') {
			to = i;
		}
	}
	const sideText = (part: readonly VbaToken[]): string => text.slice(part[0].start, part[part.length - 1].end);
	const side = (part: readonly VbaToken[]): number | undefined => {
		if (part.length === 0) {
			return undefined;
		}
		// A decimal, signed too: `ReDim d(-0.6)` rounds to -1 (issue #286).
		const negative = part.length === 2 && part[0].rawText === '-';
		const decimal = part[negative ? 1 : 0];
		if (part.length === (negative ? 2 : 1) && decimal.kind === 'floatLiteral') {
			const value = Number(decimal.rawText.replace(/[!#@]$/, '').replace(/[dD]/, 'e'));
			return Number.isFinite(value) ? bankersRound(negative ? -value : value) + 0 : undefined;
		}
		return evaluateIntegerConstantExpression(sideText(part), lookup);
	};
	const upperPart = to < 0 ? toks : toks.slice(to + 1);
	const lowerPart = to < 0 ? [] : toks.slice(0, to);
	return {
		upper: side(upperPart),
		lower: side(lowerPart),
		explicitLower: to >= 0,
		malformedLiteral: toks.some(suffixedLiteralOutOfRange),
		upperText: upperPart.length > 0 ? sideText(upperPart) : undefined,
		lowerText: lowerPart.length > 0 ? sideText(lowerPart) : undefined,
	};
}

export function impossibleBounds(
	source: string,
	span: Span,
	lookup: IntegerConstantLookup,
	optionBase: number,
): { lowerText: string; upper: number } | undefined {
	const { upper, lower: written, explicitLower } = dimensionBounds(source, span, lookup);
	const lower = explicitLower ? written : optionBase;
	if (upper === undefined || lower === undefined || lower <= upper) {
		return undefined;
	}
	return { lowerText: explicitLower ? String(lower) : t('vba.phrase.arraysTokens.optionBaseLower', { lower }), upper };
}

const LONG_MIN = -2147483648;
const LONG_MAX = 2147483647;
const SUFFIX_RANGES: Readonly<Record<string, readonly [number, number]>> = {
	'%': [-32768, 32767],
	'&': [LONG_MIN, LONG_MAX],
};

/** `2147483648&`: an Integer or Long literal its type cannot hold, which the VBE refuses to parse. */
function suffixedLiteralOutOfRange(tok: VbaToken): boolean {
	const range = tok.kind === 'integerLiteral' ? SUFFIX_RANGES[tok.rawText.slice(-1)] : undefined;
	if (!range || /^&[hHoO]/.test(tok.rawText)) {
		return false;
	}
	const value = Number(tok.rawText.slice(0, -1));
	return Number.isFinite(value) && (value < range[0] || value > range[1]);
}

/**
 * A bound a Long cannot hold once it is rounded half to even, as VBA makes
 * a bound whole: `ReDim a(2147483648#)` raises 6 and `Dim a(2147483648#)` is
 * refused with "Overflow" (issue #1412, measured in Excel, Word, PowerPoint
 * and Access 16.0). 2147483647.5 rounds to 2147483648 and is past the range;
 * -2147483648.5 rounds to -2147483648 and is not. A bound whole-number
 * folding cannot read, a Double Const or `2147483647# + 1`, is read by
 * `fold`. A Long- or Integer-suffixed literal out of range is a compile
 * error first, suffixed-literal-overflow's.
 */
export function boundOutsideLong(
	source: string,
	span: Span,
	lookup: IntegerConstantLookup,
	fold: (text: string) => number | undefined,
): number | undefined {
	const bounds = dimensionBounds(source, span, lookup);
	if (bounds.malformedLiteral) {
		return undefined;
	}
	const read = (value: number | undefined, text: string | undefined): number | undefined => {
		if (value !== undefined || text === undefined) {
			return value;
		}
		const folded = fold(text);
		return folded === undefined ? undefined : bankersRound(folded) + 0;
	};
	return [read(bounds.lower, bounds.lowerText), read(bounds.upper, bounds.upperText)]
		.find((value) => value !== undefined && (value < LONG_MIN || value > LONG_MAX));
}

export function tokenGroupSpan(base: Span, toks: readonly VbaToken[]): Span {
	const first = toks[0];
	const last = toks[toks.length - 1];
	return {
		start: base.start + (first?.start ?? 0),
		end: base.start + (last?.end ?? 0),
	};
}

export function splitTopLevelTokenGroups(
	toks: readonly VbaToken[],
	separator: string,
): VbaToken[][] {
	const groups: VbaToken[][] = [];
	let current: VbaToken[] = [];
	let depth = 0;
	for (const tok of toks) {
		if (tok.rawText === '(') {
			depth++;
		} else if (tok.rawText === ')') {
			depth = Math.max(0, depth - 1);
		}
		if (depth === 0 && tok.rawText === separator) {
			groups.push(current);
			current = [];
			continue;
		}
		current.push(tok);
	}
	groups.push(current);
	return groups;
}

/** `word` at `toks[i]` as a keyword: a member's name, `o.To` or `o!As`, is none. */
export function isKeywordAt(toks: readonly VbaToken[], i: number, word: string): boolean {
	return tokenText(toks[i]) === word && toks[i - 1]?.rawText !== '.' && toks[i - 1]?.rawText !== '!';
}

/** The text at `span` for a message, a line continuation read as a space. */
export function oneLineText(source: string, span: Span): string {
	return source.slice(span.start, span.end).replace(/[ \t]+_[ \t]*\r?\n[ \t]*/g, ' ');
}

/** The module's `Option Base`, 0 when absent. */
export function moduleOptionBase(mod: ModuleNode, activity: ConditionalActivityTracker | undefined): number {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Option') {
			const match = /^base\s+([01])\b/i.exec(member.optionText.trim());
			if (match) {
				return Number(match[1]);
			}
		}
	}
	return 0;
}

/** One dimension of an array whose bounds the code fixes. */
export interface ArrayDimensionBound {
	lower: number;
	upper: number;
	/** False when the lower bound came from Option Base rather than the text. */
	explicitLower: boolean;
}

/**
 * Parses the literal bounds of a fixed-size array declaration, one entry per
 * dimension. Undefined unless every dimension's upper bound (and any explicit
 * lower bound) folds to a literal integer. A dimension with no `To` takes
 * Option Base as its lower bound (issue #120: `Option Base 1` then `Dim a(3)`
 * refuses `a(0)`).
 */
export function parseFixedArrayBoundsForDecl(
	source: string,
	decl: { span: Span },
	optionBase: number,
): ArrayDimensionBound[] | undefined {
	const toks = statementTokens(source, decl.span);
	const open = toks.findIndex((tok) => tok.rawText === '(');
	if (open < 0) {
		return undefined;
	}
	const close = matchParenFrom(toks, open);
	if (close < 0) {
		return undefined;
	}
	return literalDimensions(toks.slice(open + 1, close), optionBase);
}

/** The bounds a parenthesised bounds list states, `2, 1 To 3`, when every one is a literal. */
export function literalDimensions(inner: readonly VbaToken[], optionBase: number): ArrayDimensionBound[] | undefined {
	const dims = splitTopLevelTokenGroups(inner, ',')
		.map((part) => part.filter((tok) => tok.kind !== 'comment'))
		.filter((dimTokens) => dimTokens.length > 0);
	if (dims.length === 0) {
		return undefined;
	}
	const out: ArrayDimensionBound[] = [];
	for (const dim of dims) {
		const bound = comparableArrayBoundKey(dim);
		if (bound.upperValue === undefined) {
			return undefined; // a Const or variable bound is not statically known
		}
		const hasTo = dim.some((tok) => tokenText(tok) === 'to');
		if (hasTo && bound.lowerValue === undefined) {
			return undefined;
		}
		out.push({
			lower: bound.lowerValue ?? optionBase,
			upper: bound.upperValue,
			explicitLower: bound.lowerValue !== undefined,
		});
	}
	return out;
}
