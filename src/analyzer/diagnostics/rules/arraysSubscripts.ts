// Array rules: fixed-array, known-shape, and returned-array subscript bounds checking.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import {
	bankersRound,
	evaluateIntegerConstantExpression,
	parseVbaIntegerLiteral,
	type IntegerConstantLookup
} from '../../constants/integerConstantExpression';
import type { HostObjectModel } from '../../host/excelObjectModel';
import { t } from '../../i18n';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	BodyNode,
	LeafStatementNode,
	ModuleNode,
	ProcedureNode,
	Span
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import {
	procedureSymbolFor,
	type PushFn,
} from '../analysisContext';
import { moduleCompare } from '../knownStringCalls';
import { counterText,loopCountersAt,numericCounterPasses,type CounterValue,type CountersAt } from '../loopCounters';
import { untouchedModuleVariablesIn } from '../moduleState';
import { isBareOrVbaQualifiedIntrinsicCall } from '../rules/shared';
import { numericStringReadings } from '../stringConversion';
import {
	knownLocalLiteralValuesAt,
	procedureIntegerConstantLookup,
	runtimeCallableSourceShadowed,
	sourceNameScopeFor,
	stringLiteralValue,
	unreachableStatementsIn,
	withKnownLocals
} from '../typeInference';
import {
	activeModuleMembers,
	bareAssignmentTarget,
	forEachStatement,
	forEachStatementWithHeaders,
	matchParenFrom,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText
} from '../walker';

import {
	arrayValueShape,
	knownArrayShapesAt,
	localFixedArrayDeclarationsForBody,
	redimShapesAt,
	stringValuesAt,
	type ArrayDimensionBound,
	type FixedArrayBound,
	type StringValueOf,
	type SubscriptHit
} from './arraysShapes';
import {
	comparableArrayBoundExpressionValue,
	moduleIntegerConstants,
	moduleOptionBase,
	redimStatementTargets,
	splitTopLevelTokenGroups
} from './arraysTokens';

/** Names that are ReDim targets anywhere in the body (defensive exclusion). */
function redimTargetNamesInBody(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
): Set<string> {
	const out = new Set<string>();
	forEachStatement(body as BodyNode[], (stmt) => {
		for (const target of redimStatementTargets(source, stmt.span)) {
			out.add(target.name.toLowerCase());
		}
	}, activity);
	return out;
}

/** Whether `value` is outside `dim`, with the words for the message when it is. */
/** The whole numbers a conversion of a string literal gives under each decimal point: CInt("3.5") is 4 or 35. */
const WHOLE_STRING_CONVERSIONS: Readonly<Record<string, readonly [number, number]>> = {
	cint: [-32768, 32767],
	clng: [-2147483648, 2147483647],
	cbyte: [0, 255],
};

function wholeConversionReadings(slot: readonly VbaToken[]): [number, number] | undefined {
	const toks = slot.filter((tok) => tok.kind !== 'comment');
	const at = tokenText(toks[0]) === 'vba' && toks[1]?.rawText === '.' ? 2 : 0;
	const range = WHOLE_STRING_CONVERSIONS[tokenText(toks[at])];
	if (!range || toks.length !== at + 4 || toks[at + 1].rawText !== '(' || toks[at + 2].kind !== 'stringLiteral' || toks[at + 3].rawText !== ')') {
		return undefined;
	}
	const readings = numericStringReadings(stringLiteralValue(toks[at + 2].rawText))?.map((value) => bankersRound(value));
	return readings && readings.every((value) => value >= range[0] && value <= range[1]) ? [readings[0], readings[1]] : undefined;
}

function subscriptDetail(value: number, dim: ArrayDimensionBound, index: number, dims: number): string | undefined {
	if (value >= dim.lower && value <= dim.upper) {
		return undefined;
	}
	const multiDim = dims > 1;
	const dimension = index + 1;
	if (dim.upper < dim.lower) {
		return multiDim
			? t('vba.phrase.arraysSubscripts.emptyArrayInDim', { dimension, upper: dim.upper })
			: t('vba.phrase.arraysSubscripts.emptyArray', { upper: dim.upper });
	}
	if (value > dim.upper) {
		return multiDim
			? t('vba.phrase.arraysSubscripts.aboveUpperBoundInDim', { upper: dim.upper, dimension })
			: t('vba.phrase.arraysSubscripts.aboveUpperBound', { upper: dim.upper });
	}
	if (dim.explicitLower) {
		return multiDim
			? t('vba.phrase.arraysSubscripts.belowLowerBoundInDim', { lower: dim.lower, dimension })
			: t('vba.phrase.arraysSubscripts.belowLowerBound', { lower: dim.lower });
	}
	return multiDim
		? t('vba.phrase.arraysSubscripts.belowOptionBaseInDim', { lower: dim.lower, dimension })
		: t('vba.phrase.arraysSubscripts.belowOptionBase', { lower: dim.lower });
}

/**
 * Literal-subscript accesses of a tracked array that fall outside its bounds,
 * and a loop counter's subscript on its first or last pass (issue #200): a
 * number, or UBound or LBound of the array it indexes, which a bound like
 * `UBound(a) + 1` passes whatever the array holds.
 */
function fixedArraySubscriptViolations(
	source: string,
	span: Span,
	fixed: ReadonlyMap<string, FixedArrayBound>,
	excluded: Pick<ReadonlySet<string>, 'has'>,
	counters: CountersAt | undefined,
	lookup?: IntegerConstantLookup,
	entryLookup?: (loop: BodyNode) => IntegerConstantLookup,
): SubscriptHit[] {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const out: SubscriptHit[] = [];
	for (let i = 0; i < toks.length - 1; i++) {
		if (
			toks[i + 1].rawText !== '(' ||
			toks[i - 1]?.rawText === '.' ||
			toks[i - 1]?.rawText === '!'
		) {
			continue;
		}
		const name = tokenName(toks[i]);
		const lower = name?.toLowerCase();
		if (!name || !lower) {
			continue;
		}
		const decl = fixed.has(lower) && !excluded.has(lower) ? fixed.get(lower) : undefined;
		if (!decl && (!counters || counters.size === 0)) {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		// Empty `arr()` passes the whole array ByRef rather than indexing an element.
		if (close <= i + 2) {
			continue;
		}
		const argToks = toks.slice(i + 2, close).filter((tok) => tok.kind !== 'comment');
		const slots = splitTopLevelTokenGroups(argToks, ',');
		if (slots.some((slot) => slot.length === 0)) {
			continue;
		}
		if (!decl) {
			// UBound(x) or LBound(x) in the loop's bounds says x is an array.
			const hit = symbolicCounterSubscript(span, name, lower, slots, counters);
			if (hit) {
				out.push(hit);
			}
			continue;
		}
		if (slots.length !== decl.dims.length) {
			out.push(dimensionCountViolation(span, toks[i], toks[close], decl, slots.length));
			continue;
		}
		// One report per access: the first dimension that is out of range.
		let hit: SubscriptHit | undefined;
		for (let index = 0; index < slots.length && !hit; index++) {
			hit = subscriptViolation(span, decl, fixed, slots[index], index, counters, lookup, entryLookup);
		}
		hit ??= elementSubscriptViolation(span, toks, decl, slots, close, lookup);
		if (hit) {
			out.push(hit);
		}
	}
	return out;
}

/**
 * `g(1)` on `Dim g(2, 2)`: a subscript count other than the array's
 * dimensions (issue #248, measured in Excel 16.0). The compiler knows a
 * Dim's dimensions and refuses the line; bounds a ReDim or a value set are
 * found when it runs, error 9.
 */
export function dimensionCountViolation(span: Span, first: VbaToken, last: VbaToken, shape: FixedArrayBound, given: number): SubscriptHit {
	const at = { start: span.start + first.start, end: span.start + last.end };
	const dimsCount = shape.dims.length;
	const counts = dimsCount === 1
		? (given === 1
			? t('vba.phrase.arraysSubscripts.dimCountOneSubOne', { dimsCount, given })
			: t('vba.phrase.arraysSubscripts.dimCountOneSubMany', { dimsCount, given }))
		: (given === 1
			? t('vba.phrase.arraysSubscripts.dimCountManySubOne', { dimsCount, given })
			: t('vba.phrase.arraysSubscripts.dimCountManySubMany', { dimsCount, given }));
	return shape.origin === 'Dim'
		? { span: at, rule: 'wrongNumberOfDimensions', message: t('vba.diag.arrays.arrayThisIsAVbeCompile', { name: shape.name, counts }) }
		: { span: at, message: t('vba.diag.arrays.arrayThisWillRaiseRunTime', { name: shape.name, origin: shape.origin, counts }) };
}

const NO_SHAPES: ReadonlyMap<string, FixedArrayBound> = new Map();

/**
 * The subscripts in the parentheses at `open` against an array whose
 * bounds are known, and on through the arrays its elements hold where
 * Array(...) of Array(...) built it (issue #248, measured in Excel 16.0):
 * `v(0)(5)`, `c(1)(5)`.
 */
export function shapeSubscriptViolation(
	span: Span,
	toks: readonly VbaToken[],
	shape: FixedArrayBound,
	open: number,
	lookup?: IntegerConstantLookup,
): SubscriptHit | undefined {
	const close = matchParenFrom(toks, open);
	if (close <= open + 1) {
		return undefined;
	}
	const slots = splitTopLevelTokenGroups(toks.slice(open + 1, close).filter((tok) => tok.kind !== 'comment'), ',');
	if (slots.some((slot) => slot.length === 0)) {
		return undefined;
	}
	if (slots.length !== shape.dims.length) {
		return dimensionCountViolation(span, toks[open], toks[close], shape, slots.length);
	}
	for (let index = 0; index < slots.length; index++) {
		const hit = subscriptViolation(span, shape, NO_SHAPES, slots[index], index, undefined, lookup);
		if (hit) {
			return hit;
		}
	}
	return elementSubscriptViolation(span, toks, shape, slots, close, lookup);
}

/** `v(0)(5)`: the next parentheses, against the array element `v(0)` holds. */
function elementSubscriptViolation(
	span: Span,
	toks: readonly VbaToken[],
	shape: FixedArrayBound,
	slots: readonly (readonly VbaToken[])[],
	close: number,
	lookup?: IntegerConstantLookup,
): SubscriptHit | undefined {
	if (!shape.elements || slots.length !== 1 || toks[close + 1]?.rawText !== '(') {
		return undefined;
	}
	const value = comparableArrayBoundExpressionValue(slots[0])
		?? (lookup ? evaluateIntegerConstantExpression(slots[0].map((tok) => tok.rawText).join(' '), lookup) : undefined);
	const element = value === undefined ? undefined : shape.elements[value - shape.dims[0].lower];
	return element ? shapeSubscriptViolation(span, toks, { ...element, name: `${shape.name}(${value})` }, close + 1, lookup) : undefined;
}

const RETURN_SHAPES = new WeakMap<ModuleNode, {
	source: string;
	activity: ConditionalActivityTracker | undefined;
	optionBase: number;
	result: ReadonlyMap<string, { shape: FixedArrayBound; returnedBy: string }>;
}>();

const EMPTY_RETURN_SHAPES: ReadonlyMap<string, FixedArrayBound> = new Map();

/** Words that may leave a Function before its one return assignment runs. */
const RETURN_SKIPPING_WORDS: ReadonlySet<string> = new Set(['exit', 'goto', 'gosub', 'return', 'resume', 'on', 'raise', 'error', 'stop']);

/**
 * The bounds of the array each Function of the module returns, where they
 * are known from its body (issue #240, measured in Excel 16.0): one top-level
 * `F = r` with r a fixed local array, or `F = Array(1, 2)`, the only
 * statement that names F, in a body nothing can leave early. So `F()(5)`
 * reads past the end.
 */
function functionReturnShapes(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	optionBase: number,
): ReadonlyMap<string, FixedArrayBound> {
	// Parse nodes survive analysis passes; facts also depend on the active branch.
	const materialize = (raw: ReadonlyMap<string, { shape: FixedArrayBound; returnedBy: string }>): ReadonlyMap<string, FixedArrayBound> => {
		if (raw.size === 0) {
			return EMPTY_RETURN_SHAPES;
		}
		const localized = new Map<string, FixedArrayBound>();
		for (const [lower, entry] of raw) {
			localized.set(lower, {
				...entry.shape,
				name: `${entry.returnedBy}()`,
				origin: t('vba.phrase.arraysSubscripts.returnedBy', { name: entry.returnedBy }),
			});
		}
		return localized;
	};
	const cached = RETURN_SHAPES.get(mod);
	if (cached && cached.source === source && cached.activity === activity && cached.optionBase === optionBase) {
		cached.source = source;
		return materialize(cached.result);
	}
	const out = new Map<string, { shape: FixedArrayBound; returnedBy: string }>();
	RETURN_SHAPES.set(mod, { source, activity, optionBase, result: out });
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure' || member.procKind !== 'Function') {
			continue;
		}
		const lower = member.name.toLowerCase();
		const body = statementTokens(source, member.span);
		const named = body.filter((tok) => tokenName(tok)?.toLowerCase() === lower).length;
		if (named !== 2 || body.some((tok, i) => RETURN_SKIPPING_WORDS.has(tokenText(tok)) || (tokenText(tok) === 'end' && !['function', 'if', 'select', 'with'].includes(tokenText(body[i + 1]))))) {
			continue; // the header, and one assignment
		}
		const assignment = member.body.find((node): node is LeafStatementNode => isLeafStatement(node)
			&& !(node.kind === 'Statement' && node.singleLineIfBranches)
			&& bareAssignmentTarget(source, node.span)?.name.toLowerCase() === lower);
		const target = assignment ? bareAssignmentTarget(source, assignment.span) : undefined;
		if (!target) {
			continue;
		}
		const value = target.valueTokens.filter((tok) => tok.kind !== 'comment');
		const local = value.length === 1 ? tokenName(value[0])?.toLowerCase() : undefined;
		const shape = local
			? localFixedArrayDeclarationsForBody(source, member.body, activity, optionBase).get(local)
			: arrayValueShape(value, member.name, optionBase);
		if (shape) {
			out.set(lower, { shape, returnedBy: member.name });
		}
	}
	return materialize(out);
}

/** `F()(5)` and `F(1)(5)`: a subscript on the array a Function returns. */
function returnedArraySubscriptViolations(
	source: string,
	span: Span,
	returned: ReadonlyMap<string, FixedArrayBound>,
	lookup: IntegerConstantLookup,
	parameterless: ReadonlySet<string> = new Set(),
): Array<{ span: Span; message: string }> {
	if (returned.size === 0) {
		return [];
	}
	const toks = statementTokensAfterLeadingLabel(source, span);
	const out: Array<{ span: Span; message: string }> = [];
	for (let i = 0; i < toks.length - 1; i++) {
		const shape = returned.get(tokenName(toks[i])?.toLowerCase() ?? '');
		if (!shape || toks[i + 1].rawText !== '(' || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		const call = matchParenFrom(toks, i + 1);
		// A Function of no parameters takes `Arr(5)` as a subscript on what it
		// returns (issue #685, measured in Excel 16.0).
		const direct = parameterless.has(tokenName(toks[i])!.toLowerCase()) && call > i + 1 && toks[call + 1]?.rawText !== '(';
		if (call < 0 || (!direct && toks[call + 1]?.rawText !== '(')) {
			continue;
		}
		const open = direct ? i + 1 : call + 1;
		const close = matchParenFrom(toks, open);
		const slots = close < 0 ? [] : splitTopLevelTokenGroups(toks.slice(open + 1, close).filter((tok) => tok.kind !== 'comment'), ',');
		if (slots.length === 0 || slots.some((slot) => slot.length === 0)) {
			continue;
		}
		if (slots.length !== shape.dims.length) {
			out.push({
				span: { start: span.start + toks[open + 1].start, end: span.start + toks[close - 1].end },
				message: t('vba.diag.arrays.returnsAnArrayOfDimensionS', { name: shape.name, count: shape.dims.length, slotsCount: slots.length }),
			});
			continue;
		}
		for (let index = 0; index < slots.length; index++) {
			const hit = subscriptViolation(span, shape, returned, slots[index], index, undefined, lookup);
			if (hit) {
				out.push(hit);
				break;
			}
		}
	}
	return out;
}

/** A module's fixed arrays, by lowercased name. */
function moduleFixedArrayDeclarations(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	optionBase: number,
): Map<string, FixedArrayBound> {
	const groups = activeModuleMembers(mod, activity).filter((member) => member.kind === 'VariableGroup') as BodyNode[];
	return localFixedArrayDeclarationsForBody(source, groups, activity, optionBase);
}

/** The names a procedure's own locals and parameters take, which hide module variables. */
function hiddenIn(symbols: ReturnType<typeof buildModuleSymbols>, proc: ProcedureNode): Set<string> {
	const out = new Set((procedureSymbolFor(symbols, proc)?.children ?? []).map((child) => child.name.toLowerCase()));
	for (const param of proc.params) {
		out.add(param.name.toLowerCase());
	}
	return out;
}

/**
 * `a(0)`, `UBound(a)` and `LBound(a)` on a module's dynamic array that
 * nothing ReDims: it has no elements, and each raises 9 (issue #241,
 * measured in Excel 16.0).
 */
function unallocatedModuleArrayUses(
	source: string,
	span: Span,
	arrays: ReadonlyMap<string, VbaSymbol>,
): Array<{ span: Span; message: string }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const out: Array<{ span: Span; message: string }> = [];
	for (let i = 0; i < toks.length; i++) {
		const variable = arrays.get(tokenName(toks[i])?.toLowerCase() ?? '');
		if (!variable || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		const bound = toks[i - 1]?.rawText === '(' && ['ubound', 'lbound'].includes(tokenText(toks[i - 2])) && toks[i - 3]?.rawText !== '.'
			&& (toks[i + 1]?.rawText === ')' || toks[i + 1]?.rawText === ',');
		if (!bound && toks[i + 1]?.rawText !== '(') {
			continue;
		}
		const scope = variable.visibility === 'Public' || variable.visibility === 'Global'
			? t('vba.phrase.arraysSubscripts.scopeProject')
			: t('vba.phrase.arraysSubscripts.scopeModule');
		const what = bound
			? t('vba.phrase.arraysSubscripts.readsBoundsOf', { fn: toks[i - 2].rawText, name: toks[i].rawText })
			: t('vba.phrase.arraysSubscripts.isIndexed', { name: toks[i].rawText });
		out.push({
			span: { start: span.start + toks[i].start, end: span.start + toks[i].end },
			message: t('vba.diag.arrays.aDynamicArrayNothingInEver', { what, scope }),
		});
	}
	return out;
}

/** A signed decimal literal, `2.6` or `-0.6`, and the whole number VBA rounds it to. */
function roundedDecimalLiteral(slot: readonly VbaToken[]): { text: string; whole: number } | undefined {
	const toks = slot.filter((tok) => tok.kind !== 'comment');
	const negative = toks.length === 2 && toks[0].rawText === '-';
	const literal = toks[negative ? 1 : 0];
	if (toks.length !== (negative ? 2 : 1) || literal?.kind !== 'floatLiteral') {
		return undefined;
	}
	const read = Number(literal.rawText.replace(/[!#@]$/, ''));
	if (!Number.isFinite(read)) {
		return undefined;
	}
	const value = negative ? -read : read;
	return { text: toks.map((tok) => tok.rawText).join(''), whole: bankersRound(value) + 0 };
}

export function subscriptViolation(
	span: Span,
	decl: FixedArrayBound,
	fixed: ReadonlyMap<string, FixedArrayBound>,
	slot: readonly VbaToken[],
	index: number,
	counters: CountersAt | undefined,
	lookup?: IntegerConstantLookup,
	/** The values as a loop starts, which its For bounds read (issue #685). */
	entryLookup?: (loop: BodyNode) => IntegerConstantLookup,
): { span: Span; message: string } | undefined {
	const dim = decl.dims[index];
	const slotSpan = { start: span.start + slot[0].start, end: span.start + slot[slot.length - 1].end };
	const from = decl.origin === 'Dim' ? '' : ` (${decl.origin})`;
	const error = t('vba.vbeError.runtimeError9Sentence');
	const value = comparableArrayBoundExpressionValue(slot);
	if (value !== undefined) {
		const detail = subscriptDetail(value, dim, index, decl.dims.length);
		return detail
			? { span: slotSpan, message: t('vba.diag.arrays.subscriptForArray', { value, name: decl.name, from, detail, error }) }
			: undefined;
	}
	// `a(2.6)` rounds half to even, to 3 (issue #286, measured in Excel 16.0).
	const decimal = roundedDecimalLiteral(slot);
	if (decimal !== undefined) {
		const detail = subscriptDetail(decimal.whole, dim, index, decl.dims.length);
		return detail
			? { span: slotSpan, message: t('vba.diag.arrays.subscriptRoundsToWhichForArray', { decimal: decimal.text, whole: decimal.whole, name: decl.name, from, detail, error }) }
			: undefined;
	}
	// `a(i)`, and `a(i + 1)` or `a(i - 1)` a whole number off it (issue #263).
	const offsetLiteral = slot.length === 3 && (slot[1].rawText === '+' || slot[1].rawText === '-') && slot[2].kind === 'integerLiteral'
		? parseVbaIntegerLiteral(slot[2].rawText)
		: undefined;
	const offset = offsetLiteral === undefined ? 0 : slot[1].rawText === '-' ? -offsetLiteral : offsetLiteral;
	const counter = slot.length === 1 || offsetLiteral !== undefined ? counters?.get(tokenName(slot[0])?.toLowerCase() ?? '') : undefined;
	if (!counter) {
		// A Const, or a local with one known value here (issue #238).
		const text = slot.map((tok) => tok.rawText).join(' ');
		const known = lookup ? evaluateIntegerConstantExpression(text, lookup) : undefined;
		const detail = known === undefined ? undefined : subscriptDetail(known, dim, index, decl.dims.length);
		if (detail) {
			return { span: slotSpan, message: t('vba.diag.arrays.subscriptIsHereWhichForArray', { text, known, name: decl.name, from, detail, error }) };
		}
		// `a(CInt("3.5"))`: 4 where "." is the decimal point, 35 where it
		// groups thousands, and out of bounds either way (issue #703).
		const readings = known === undefined ? wholeConversionReadings(slot) : undefined;
		const details = readings?.map((value) => subscriptDetail(value, dim, index, decl.dims.length));
		if (readings && details?.every((one) => one !== undefined)) {
			const why = details[0] === details[1] ? details[0] : t('vba.phrase.arraysSubscripts.outsideBounds');
			return { span: slotSpan, message: t('vba.diag.arrays.subscriptIsWhereIsTheDecimal', { text, arg: readings[0], arg2: readings[1], name: decl.name, from, why, error }) };
		}
		return undefined;
	}
	// `a(i)` inside `For i = 0 To 3`: the counter's first and last passes.
	const atomValue = (atom: { kind: string; name: string; dimension: number }): number | undefined => {
		// `For i = s To 2` with s a local known to hold 1 (issue #346), read
		// as the loop starts, the body may write s after (issue #685).
		if (atom.kind === 'local') {
			const at = entryLookup?.(counter.loopNode) ?? (counter.loop === 'Do' ? lookup : undefined);
			return at ? evaluateIntegerConstantExpression(atom.name, at) : undefined;
		}
		const shape = fixed.get(atom.name)?.dims[atom.dimension - 1];
		return atom.kind === 'ubound' ? shape?.upper : atom.kind === 'lbound' ? shape?.lower : undefined;
	};
	for (const pass of numericCounterPasses(counter, atomValue)) {
		const detail = subscriptDetail(pass.value + offset, dim, index, decl.dims.length);
		if (detail) {
			const reached = pass.pass === 'first'
				? t('vba.phrase.arraysSubscripts.counterFirstPass', { name: slot[0].rawText, value: pass.value })
				: t('vba.phrase.arraysSubscripts.counterLastPass', { name: slot[0].rawText, value: pass.value });
			const subscript = offset === 0 ? '' : `, ${t('vba.phrase.arraysSubscripts.soExpressionIs', { expr: slot.map((tok) => tok.rawText).join(' '), value: pass.value + offset })}`;
			return { span: slotSpan, message: t('vba.diag.arrays.whichForArray', { reached, subscript, name: decl.name, from, detail, error }) };
		}
	}
	return offset === 0 ? symbolicCounterSubscript(span, decl.name, decl.name.toLowerCase(), [slot], counters, index) : undefined;
}

/**
 * `a(i)` where the counter runs past UBound(a) or below LBound(a) of the
 * same dimension: `For i = 1 To UBound(a) + 1`.
 */
function symbolicCounterSubscript(
	span: Span,
	name: string,
	lower: string,
	slots: readonly (readonly VbaToken[])[],
	counters: CountersAt | undefined,
	onlyIndex?: number,
): { span: Span; message: string } | undefined {
	for (let index = 0; index < slots.length; index++) {
		if (onlyIndex !== undefined && index !== 0) {
			break;
		}
		const slot = slots[index];
		const dimension = (onlyIndex ?? index) + 1;
		const counter = slot.length === 1 ? counters?.get(tokenName(slot[0])?.toLowerCase() ?? '') : undefined;
		if (!counter) {
			continue;
		}
		const passes: Array<['first' | 'last', CounterValue | undefined]> = [['first', counter.first], ['last', counter.last]];
		for (const [pass, value] of passes) {
			const atom = value?.atom;
			if (!value || !atom || atom.name !== lower || atom.dimension !== dimension) {
				continue;
			}
			const past = atom.kind === 'ubound' && value.offset > 0
				? t('vba.phrase.arraysSubscripts.aboveItsUpperBound')
				: atom.kind === 'lbound' && value.offset < 0 ? t('vba.phrase.arraysSubscripts.belowItsLowerBound') : undefined;
			if (past) {
				const reached = pass === 'first'
					? t('vba.phrase.arraysSubscripts.isOnFirstPass', { value: counterText(value) })
					: t('vba.phrase.arraysSubscripts.reachesOnLastPass', { value: counterText(value) });
				return {
					span: { start: span.start + slot[0].start, end: span.start + slot[slot.length - 1].end },
					message: t('vba.diag.arrays.counterWhichForArrayIsThis', { token: slot[0].rawText, reached, name, past }),
				};
			}
		}
	}
	return undefined;
}

/**
 * `UBound(a, 2)` / `LBound(a, 2)` on an array with fewer dimensions raises 9
 * (issue #120, measured in Excel 16.0).
 */
function boundIntrinsicDimensionViolations(
	source: string,
	span: Span,
	fixed: ReadonlyMap<string, FixedArrayBound>,
	excluded: Pick<ReadonlySet<string>, 'has'>,
): Array<{ span: Span; message: string }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const out: Array<{ span: Span; message: string }> = [];
	for (let i = 0; i + 1 < toks.length; i++) {
		const callee = tokenText(toks[i]);
		if ((callee !== 'ubound' && callee !== 'lbound') || toks[i + 1].rawText !== '(' || !isBareOrVbaQualifiedIntrinsicCall(toks, i)) {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		if (close < 0) {
			continue;
		}
		const args = splitTopLevelTokenGroups(toks.slice(i + 2, close).filter((tok) => tok.kind !== 'comment'), ',');
		if (args.length !== 2 || args[0].length !== 1) {
			continue;
		}
		const lower = tokenName(args[0][0])?.toLowerCase();
		const decl = lower ? fixed.get(lower) : undefined;
		if (!decl || !lower || excluded.has(lower)) {
			continue;
		}
		const dimension = comparableArrayBoundExpressionValue(args[1]);
		if (dimension === undefined || (dimension >= 1 && dimension <= decl.dims.length)) {
			continue;
		}
		const count = decl.dims.length === 1
			? t('vba.phrase.arraysSubscripts.dimensionOne', { count: decl.dims.length })
			: t('vba.phrase.arraysSubscripts.dimensionMany', { count: decl.dims.length });
		out.push({
			span: { start: span.start + args[1][0].start, end: span.start + args[1][args[1].length - 1].end },
			message: t('vba.diag.arrays.asksForDimensionOfWhichHas', { token: toks[i].rawText, dimension, name: decl.name, count }),
		});
	}
	return out;
}

/**
 * `Split("abc", ",")(1)`: indexing the result of Split on literals, whose one
 * element sits at 0 (issue #120), and of Filter (issue #260), and on a
 * String local known to hold its text (issue #559).
 */
function inlineSplitIndexViolations(source: string, span: Span, shadowed: (name: string) => boolean, strings?: StringValueOf): Array<{ span: Span; message: string }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const out: Array<{ span: Span; message: string }> = [];
	for (let i = 0; i + 1 < toks.length; i++) {
		const callee = tokenText(toks[i]);
		// A project procedure named Split takes the call (issue #280).
		if ((callee !== 'split' && callee !== 'filter') || toks[i + 1].rawText !== '(' || !isBareOrVbaQualifiedIntrinsicCall(toks, i) || (toks[i - 1]?.rawText !== '.' && shadowed(toks[i].rawText))) {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		if (close < 0 || toks[close + 1]?.rawText !== '(') {
			continue;
		}
		const indexClose = matchParenFrom(toks, close + 1);
		if (indexClose < 0) {
			continue;
		}
		const shape = arrayValueShape(toks.slice(i, close + 1), 'Split(...)', 0, strings, moduleCompare(source));
		const indexToks = toks.slice(close + 2, indexClose).filter((tok) => tok.kind !== 'comment');
		const value = comparableArrayBoundExpressionValue(indexToks);
		if (!shape || value === undefined) {
			continue;
		}
		const detail = subscriptDetail(value, shape.dims[0], 0, 1);
		if (detail) {
			out.push({
				span: { start: span.start + indexToks[0].start, end: span.start + indexToks[indexToks.length - 1].end },
				message: t('vba.diag.arrays.subscriptForTheArrayReturnsHere', { value, arg: callee === 'split' ? 'Split' : 'Filter', detail }),
			});
		}
	}
	return out;
}

/**
 * Rule: a constant subscript proven outside a LOCAL fixed-size array's declared
 * bounds raises Run-time error '9' (oracle-verified `runtime006_*`). No-FP scope:
 * only local, single-dimension fixed arrays with a literal upper bound, accessed
 * with a literal (or folded signed-integer) subscript, are checked. Dynamic /
 * ReDim'd arrays, variable/Const subscripts, multi-dimension arrays, parameters,
 * and the Option-Base-dependent lower region of single-bound `Dim a(n)` decls
 * stay quiet. Flags subscripts above the upper bound, below an explicit literal
 * lower bound, or negative.
 */
export function checkFixedArraySubscriptBounds(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	projectIntegerConstants?: ReadonlyMap<string, string | undefined>,
	projectVisibleSymbols?: readonly VbaSymbol[],
	hostModel?: HostObjectModel,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	const optionBase = moduleOptionBase(mod, activity);
	const moduleConstants = moduleIntegerConstants(mod, projectIntegerConstants, activity);
	let moduleFixed: Map<string, FixedArrayBound> | undefined;
	let moduleReturned: ReadonlyMap<string, FixedArrayBound> | undefined;
	let moduleParameterless: readonly string[] | undefined;
	const members = activeModuleMembers(mod, activity);
	for (const member of members) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		// A module's fixed arrays keep their bounds, and its dynamic arrays
		// that nothing ReDims have none (issue #241).
		const moduleVariables = untouchedModuleVariablesIn(source, symbols, member);
		// Local/parameter names hide every module array using the same scope.
		let hidden: Set<string> | undefined;
		const declared = new Map([
			...[...(moduleFixed ??= moduleFixedArrayDeclarations(source, mod, activity, optionBase))].filter(([lower]) => !(hidden ??= hiddenIn(symbols, member)).has(lower)),
			...localFixedArrayDeclarationsForBody(source, member.body, activity, optionBase),
		]);
		const unallocated = new Map([...moduleVariables].filter(([, variable]) => variable.isArray && variable.arrayBounds === undefined));
		const shapesAt = knownArrayShapesAt(source, symbols, member, activity, optionBase);
		const returned = moduleReturned ??= functionReturnShapes(source, mod, activity, optionBase);
		// Only known array-returning functions can reach the subscript check.
		// Collect their parameterless names once, then apply this scope's hides.
		moduleParameterless ??= returned.size === 0 ? [] : members
			.filter((one): one is ProcedureNode => one.kind === 'Procedure' && one.procKind === 'Function' && one.params.length === 0)
			.map(one => one.name.toLowerCase()).filter(lower => returned.has(lower));
		const parameterless = new Set(moduleParameterless.filter(lower => !(hidden ??= hiddenIn(symbols, member)).has(lower)));
		const redimmed = redimShapesAt(source, symbols, member, activity, optionBase);
		const merged = new Map<ReadonlyMap<string, FixedArrayBound>, Map<ReadonlyMap<string, FixedArrayBound> | undefined, ReadonlyMap<string, FixedArrayBound>>>();
		const fixedAt = (stmt: LeafStatementNode): ReadonlyMap<string, FixedArrayBound> => {
			const shapes = shapesAt(stmt);
			const reshaped = redimmed.get(stmt);
			const byReshape = merged.get(shapes) ?? new Map();
			merged.set(shapes, byReshape);
			let fixed = byReshape.get(reshaped);
			if (!fixed) {
				const next = new Map(declared);
				for (const [lower, shape] of [...shapes, ...(reshaped ?? [])]) {
					if (!declared.has(lower)) {
						next.set(lower, shape);
					}
				}
				fixed = next;
				byReshape.set(reshaped, fixed);
			}
			return fixed;
		};
		const redimTargets = redimTargetNamesInBody(source, member.body, activity);
		const exclusions = new Map<ReadonlyMap<string, FixedArrayBound>, Pick<ReadonlySet<string>, 'has'>>();
		const excludedAt = (stmt: LeafStatementNode): Pick<ReadonlySet<string>, 'has'> => {
			const reshaped = redimmed.get(stmt);
			if (!reshaped) { return redimTargets; }
			let excluded = exclusions.get(reshaped);
			if (!excluded) {
				excluded = { has: (lower: string) => redimTargets.has(lower) && !reshaped.has(lower) };
				exclusions.set(reshaped, excluded);
			}
			return excluded;
		};
		const counters = loopCountersAt(source, member.body, activity);
		// A subscript through a Const or a local with one known value (issue #238).
		const constants = procedureIntegerConstantLookup(member, moduleConstants, symbols, projectVisibleSymbols, activity, hostModel);
		const valuesAt = knownLocalLiteralValuesAt(source, member, symbols, activity);
		// `Split(s, ",")(3)` with s a String local known to hold "q,r" (issue #559).
		const stringsAt = stringValuesAt(source, symbols, member, activity);
		// Code that never runs, after `GoTo Done` or in a loop of no pass,
		// raises nothing, whatever state it builds (issue #406).
		const unreachable = unreachableStatementsIn(source, member, symbols, activity);
		let sourceNames: ReturnType<typeof sourceNameScopeFor> | undefined;
		// Headers too: `For i = 1 To a(5)`, `Select Case a(5)` (issue #233).
		forEachStatementWithHeaders(source, member.body, (stmt) => {
			if (unreachable.has(stmt)) {
				return;
			}
			for (const hit of inlineSplitIndexViolations(source, stmt.span, (name) => runtimeCallableSourceShadowed(name, sourceNames ??= sourceNameScopeFor(symbols, member, projectVisibleSymbols)), stringsAt(stmt))) {
				push('arraySubscriptOutOfBounds', hit.message, hit.span);
			}
			for (const hit of unallocated.size === 0 ? [] : unallocatedModuleArrayUses(source, stmt.span, unallocated)) {
				push('arraySubscriptOutOfBounds', hit.message, hit.span);
			}
			for (const hit of returned.size === 0 ? [] : returnedArraySubscriptViolations(source, stmt.span, returned, withKnownLocals(constants, valuesAt(stmt)), parameterless)) {
				push('arraySubscriptOutOfBounds', hit.message, hit.span);
			}
			const fixed = fixedAt(stmt);
			const stmtCounters = counters.get(stmt);
			if (fixed.size === 0 && !stmtCounters) {
				return;
			}
			const excluded = excludedAt(stmt);
			for (const hit of fixedArraySubscriptViolations(source, stmt.span, fixed, excluded, stmtCounters, withKnownLocals(constants, valuesAt(stmt)), (loop) => withKnownLocals(constants, valuesAt(loop as LeafStatementNode)))) {
				push(hit.rule ?? 'arraySubscriptOutOfBounds', hit.message, hit.span);
			}
			for (const hit of boundIntrinsicDimensionViolations(source, stmt.span, fixed, excluded)) {
				push('arraySubscriptOutOfBounds', hit.message, hit.span);
			}
		}, activity);
	}
}
