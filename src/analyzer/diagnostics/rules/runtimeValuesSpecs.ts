// Runtime function argument-value specs, call extraction, and bounds evaluation.

import {
	evaluateIntegerConstantExpression,
	type IntegerConstantLookup,
	parseVbaIntegerLiteral,
} from '../../constants/integerConstantExpression';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { Span } from '../../parser/nodes';
import {
	type CallableTypeSignature,
	emptyArgSplit,
	splitArgSlots,
} from '../callExtraction';
import { dateLiteralSerial } from '../../constants/dateLiteral';
import { foldKnownStringCalls, type KnownStringCallContext } from '../knownStringCalls';
import { bankersRound, isBareOrVbaQualifiedIntrinsicCall } from '../rules/shared';
import {
	inferExpressionType,
	namedArgumentSlot,
	normalizeType,
	runtimeCallableSourceShadowed,
	type SourceNameScope,
	stringLiteralValue,
	unwrapOuterParens,
} from '../typeInference';
import {
	matchParenFrom,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { isDeclarationLikeStatement } from './runtimeValuesStatements';
import {
	argumentRelationHit,
	dateAddPastMaximum,
	dateSerialPastMaximum,
	RELATION_FUNCTIONS,
	type LocalDeclaration,
	type RuntimeArgumentValueHit,
} from './runtimeValuesRelations';
import { t } from '../../i18n';

interface RuntimeArgumentValueSpec {
	canonicalName: string;
	parameterName: string;
	argumentIndex: number;
	minimum?: number;
	maximum?: number;
	/** The value must be strictly above this: Log(0) raises, Log(0.5) runs. */
	exclusiveMinimum?: number;
	/** Single values inside the range that still raise: InStrRev's Start of 0. */
	disallowed?: readonly number[];
	/** A Double parameter, compared as passed: Sqr(-0.4) raises. Others round first. */
	fractional?: boolean;
	/** Whether a whole number is accepted, where no range says it: StrConv's Conversion. */
	accepts?: (value: number) => boolean;
	/** An empty string literal raises: Asc(""), String(3, ""). */
	emptyStringRaises?: boolean;
	/** A string literal must be one of these (case-insensitive): DateAdd's interval. */
	allowedStrings?: readonly string[];
	minimumSlotCount?: number;
	allowNamed?: boolean;
	/** Which `$`-suffixed spelling, if any, the function also has. */
	stringSuffix?: boolean;
	/**
	 * The parameter's type, where no signature gives it: a value outside it
	 * raises error 6, Overflow, before any bound is read (issue #218):
	 * TimeSerial(32768, 0, 0), ChrB(256), String(1E+10, "a"). Without it, a
	 * value past the Long range is left to argument-type-mismatch.
	 */
	overflowType?: 'Byte' | 'Integer' | 'Long';
	/** The bounds raise error 6 rather than 5: Error(65536) (issue #218). */
	boundsOverflow?: boolean;
	/**
	 * InStr returns before it reads Start or Compare when either string is
	 * empty: `InStr(0, "abc", "")` is 0 (issue #481, measured in Excel 16.0).
	 * A Start past the Long range still overflows.
	 */
	skippedByEmptyString?: boolean;
}

const OVERFLOW_RANGES: Readonly<Record<'Byte' | 'Integer' | 'Long', { min: number; max: number }>> = {
	Byte: { min: 0, max: 255 },
	Integer: { min: -32768, max: 32767 },
	Long: { min: -2147483648, max: 2147483647 },
};

/** The built-ins that return Null for a Null argument before checking the rest (issue #364). */
const NULL_RETURNING: ReadonlySet<string> = new Set(['mid', 'left', 'right', 'instr', 'strcomp']);

/**
 * The first-argument types whose Round raises 5 past 22 digits (issue #402,
 * measured in Excel 16.0): Round(3#, 23), Round("3", 23) and
 * Round(#1/2/2000#, 23) raise; an Integer, Long, Byte, Boolean, Currency or
 * Decimal runs at any count, Round(3, 256) and Round(CCur(3.5), 256).
 */
const ROUND_DIGIT_LIMITED: ReadonlySet<string> = new Set(['double', 'single', 'string', 'date']);

/** The type a number literal's suffix gives it; none leaves an integer literal whole and a float a Double. */
const LITERAL_SUFFIX_TYPES: Readonly<Record<string, string>> = { '#': 'double', '!': 'single', '@': 'currency', '%': 'integer', '&': 'long', '^': 'longlong' };

/**
 * The VBA type of a value, lowercase, or undefined where the forms below do
 * not settle it: a literal (by its suffix), a declared local (a Variant by
 * what a straight line just put in it), a call (by its return type), and a
 * `/` of such operands, which gives a Double. A Currency or Decimal operand
 * of `/` is left unsettled.
 */
const MAX_STATIC_VALUE_TYPE_DEPTH = 64;

export function staticValueType(
	toks: VbaToken[],
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames: SourceNameScope,
	source: string,
	held: (lower: string) => VbaToken[] | undefined,
	depth = 0,
	exprDepth = 0,
): string | undefined {
	if (exprDepth >= MAX_STATIC_VALUE_TYPE_DEPTH) {
		return undefined;
	}
	const value = unwrapOuterParens(toks);
	const signed = value.length === 2 && (value[0].rawText === '-' || value[0].rawText === '+') ? value[1] : undefined;
	const single = value.length === 1 ? value[0] : signed;
	if (single) {
		if (single.kind === 'stringLiteral') {
			return 'string';
		}
		if (single.kind === 'dateLiteral') {
			return 'date';
		}
		if (single.kind === 'integerLiteral' || single.kind === 'floatLiteral') {
			return LITERAL_SUFFIX_TYPES[single.rawText.slice(-1)] ?? (single.kind === 'integerLiteral' ? 'integer' : 'double');
		}
		const text = tokenText(single);
		if (text === 'true' || text === 'false') {
			return 'boolean';
		}
		const lower = signed ? undefined : tokenName(single)?.toLowerCase();
		const declared = lower ? normalizeType(env.get(lower)) : undefined;
		if (declared === 'variant' && depth === 0) {
			const assigned = held(lower!);
			return assigned?.length ? staticValueType(assigned, env, moduleSignatures, sourceNames, source, held, 1, exprDepth + 1) : undefined;
		}
		return declared;
	}
	if (value.length >= 3 && tokenName(value[0]) && value[1].rawText === '(' && matchParenFrom(value, 1) === value.length - 1) {
		return normalizeType(inferExpressionType(value, 0, env, moduleSignatures, sourceNames, source)?.type);
	}
	// Operands split at each top-level `/`; any other top-level operator leaves it unsettled.
	const operands: VbaToken[][] = [[]];
	let parens = 0;
	for (const tok of value) {
		parens += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
		if (parens === 0 && tok.rawText === '/') {
			operands.push([]);
		} else {
			operands[operands.length - 1].push(tok);
		}
	}
	if (operands.length < 2) {
		return undefined;
	}
	const settled = operands.every((operand) => {
		const type = operand.length ? staticValueType(operand, env, moduleSignatures, sourceNames, source, held, depth, exprDepth + 1) : undefined;
		return type !== undefined && !['currency', 'decimal', 'variant', 'string', 'date'].includes(type);
	});
	return settled ? 'double' : undefined;
}

export function runtimeArgumentValueHits(
	source: string,
	span: Span,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	env: ReadonlyMap<string, string>,
	constants: IntegerConstantLookup,
	stringCalls: KnownStringCallContext,
	sourceNames: SourceNameScope,
	host: string | undefined,
	declarationOf?: (lower: string) => LocalDeclaration | undefined,
	isNullSlot: (slot: readonly VbaToken[]) => boolean = () => false,
	valueType: (slot: readonly VbaToken[] | undefined) => string | undefined = () => undefined,
	standIn: (slot: readonly VbaToken[]) => readonly VbaToken[] = (slot) => slot,
): RuntimeArgumentValueHit[] {
	const toks = statementTokens(source, span);
	if (isDeclarationLikeStatement(toks)) {
		return [];
	}
	const hits: RuntimeArgumentValueHit[] = [];
	for (let i = 0; i < toks.length - 1; i++) {
		const found = runtimeArgumentValueCallAt(toks, i, span, moduleSignatures, env, sourceNames, host);
		if (!found) {
			continue;
		}
		// A local known to hold a number is read as that number (issue #332).
		const call = { ...found, slots: found.slots.map((slot) => [...standIn(slot)]) };
		// `Mid(Null, 0)`, `InStr(0, Null, "a")`: a Null argument makes the call
		// return Null before the others are checked (issue #364, measured in
		// Excel 16.0).
		// String checks its Character for Null first: String(-1, Null) is Null
		// (issue #409, measured in Excel 16.0).
		// A Null Start is no position: InStr(v, "abc", "a") with v Null raises
		// 94, where a Null string hands Null back (issue #332, measured).
		if (call.specs[0]?.canonicalName === 'InStr' && call.slots.length >= 3 && isNullSlot(call.slots[0])) {
			const start = call.slots[0].filter((tok) => tok.kind !== 'comment');
			hits.push({
				displayName: call.displayName,
				parameterName: 'Start',
				value: 'Null',
				message: t('vba.diag.runtimeValues.instrSStartIsNullHere'),
				span: { start: span.start + start[0].start, end: span.start + start[start.length - 1].end },
			});
			continue;
		}
		const nullCharacter = call.specs[0]?.canonicalName === 'String' && !call.displayName.endsWith('$') && call.slots[1] !== undefined && isNullSlot(call.slots[1]);
		if (nullCharacter || (NULL_RETURNING.has(call.specs[0]?.canonicalName.toLowerCase() ?? '') && call.slots.some((slot) => isNullSlot(slot)))) {
			continue;
		}
		for (const spec of call.specs) {
			const slot = runtimeArgumentValueSlot(call.slots, spec);
			const literal = slot
				? integerArgumentOutsideBounds(source, slot, span.start, spec, constants, stringCalls)
				: undefined;
			if (!literal) {
				continue;
			}
			if (spec.skippedByEmptyString && literal.error !== 6 && call.slots.slice(1, 3).some((text) => knownEmptyString(text, stringCalls.knownStrings))) {
				continue;
			}
			// Round's digit limit follows the value's type, not its fraction:
			// Round(3#, 23) raises 5 and Round(3, 23) runs (issue #402). A count
			// below 0 always raises.
			if (spec.canonicalName === 'Round' && typeof literal.value === 'number' && literal.value > 0 && !ROUND_DIGIT_LIMITED.has(valueType(call.slots[0]) ?? '')) {
				continue;
			}
			hits.push({
				displayName: call.displayName,
				parameterName: spec.parameterName,
				value: literal.value,
				span: literal.span,
				...(literal.error === 6 ? { error: 6 as const } : {}),
			});
		}
		const overflow = dateAddPastMaximum(source, span, call, constants, stringCalls)
			?? dateSerialPastMaximum(source, span, call, constants)
			?? argumentRelationHit(source, span, call, constants, declarationOf);
		if (overflow) {
			hits.push(overflow);
		}
	}
	return hits;
}

function runtimeArgumentValueCallAt(
	toks: readonly VbaToken[],
	index: number,
	span: Span,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	env: ReadonlyMap<string, string>,
	sourceNames: SourceNameScope,
	host: string | undefined,
): {
	displayName: string;
	specs: readonly RuntimeArgumentValueSpec[];
	slots: VbaToken[][];
} | undefined {
	const name = tokenName(toks[index]);
	if (!name) {
		return undefined;
	}
	// Only a bare `Left(...)` or a genuine `VBA.Left(...)` is the intrinsic. The
	// shared helper also rejects `obj.vba.Left(...)` via the third-token ('.')
	// check that this ad-hoc logic previously omitted.
	if (!isBareOrVbaQualifiedIntrinsicCall(toks, index)) {
		return undefined;
	}
	// A bare call can be shadowed by a source symbol; a `VBA.`-qualified one
	// cannot, so only the bare form participates in the shadow gate below.
	const qualifier = index >= 2 && toks[index - 1].rawText === '.'
		? tokenName(toks[index - 2])
		: undefined;

	let parenIndex = index + 1;
	let suffix = '';
	if (isRuntimeStringFunctionSuffix(toks[parenIndex])) {
		suffix = toks[parenIndex].rawText;
		parenIndex++;
	}
	if (toks[parenIndex]?.rawText !== '(') {
		return undefined;
	}

	const specs = runtimeArgumentValueSpecs(name, host);
	const canonicalName = specs[0]?.canonicalName ?? RELATION_FUNCTIONS.get(name.toLowerCase());
	if (!canonicalName) {
		return undefined;
	}
	if (suffix && !specs[0]?.stringSuffix) {
		return undefined;
	}
	// `Error (70000)` opening a statement is the Error statement, judged by
	// runtimeStatementValueHits; only the function reads a message.
	if (canonicalName === 'Error' && index === 0) {
		return undefined;
	}
	const lower = canonicalName.toLowerCase();
	// A project InStr does not take the call from VBA's (issue #280).
	if (!qualifier && lower !== 'instr' && (
		moduleSignatures.has(lower) ||
		env.has(lower) ||
		runtimeCallableSourceShadowed(name, sourceNames)
	)) {
		return undefined;
	}

	const close = matchParenFrom(toks, parenIndex);
	if (close < 0) {
		return undefined;
	}
	const inner = toks.slice(parenIndex + 1, close);
	const split = inner.length === 0 ? emptyArgSplit() : splitArgSlots(inner, span.start);
	return {
		displayName: `${canonicalName}${suffix}`,
		specs,
		slots: split.slots,
	};
}

/**
 * The arguments of a VBA library call that take a whole number with bounds,
 * Mid's Start or Space's Number: each a Long or Integer parameter (issue
 * #298). Empty for a call this table does not know.
 */
export function wholeNumberArguments(name: string, slots: readonly VbaToken[][], host: string | undefined): VbaToken[][] {
	return runtimeArgumentValueSpecs(name, host)
		.filter((spec) => spec.minimum !== undefined)
		.map((spec) => runtimeArgumentValueSlot(slots as VbaToken[][], spec))
		.filter((slot): slot is VbaToken[] => slot !== undefined && slot.length > 0);
}

/**
 * The bounds each runtime function's arguments must keep to compile-and-run
 * clean. The first nine were VBE-oracle-backed from the start; the rest were
 * measured one call at a time in Excel 16.0 (build 20326, 2026-09-26, issue
 * #118): every listed value raises error 5 every time, and the nearest value
 * that runs - Mid("abc", 10), Round(1.5, 0), Weekday(Date, 7), Environ(1) -
 * stays quiet.
 *
 * Issue #218 added, each measured in Excel 16.0 (build 20326, 2026-09-30):
 *
 *  - Compare, for all six functions that take one, is 0, 1, or a locale ID
 *    from 3 up that Windows knows (1033 and 66567 run, 16383 and 65536
 *    raise). Only a negative value, and 2 for InStr, StrComp and Filter
 *    outside Access, are refused everywhere; no upper bound holds.
 *  - A string is at most 1073741823 characters: Left, Right and Mid's Length
 *    and String and Space's Number past it raise 5, and so does Mid's Start
 *    past 1073741824.
 *  - CVErr takes 0 to 65535; LeftB, RightB, MidB, AscB and InStrB keep Left's,
 *    Mid's, Asc's and InStr's lower bounds.
 *  - Overflow, error 6: TimeSerial and DateSerial take Integers, ChrB a Byte,
 *    String's Number and InStr's Start a Long, and Error at most 65535.
 */
function runtimeArgumentValueSpecs(name: string, host: string | undefined): readonly RuntimeArgumentValueSpec[] {
	// 2 is vbDatabaseCompare, which only Access accepts in these three.
	const databaseCompare = host === 'access' ? [] : [2];
	switch (name.toLowerCase()) {
		case 'left':
			return [{ canonicalName: 'Left', parameterName: 'Length', argumentIndex: 1, minimum: 0, maximum: MAX_STRING_LENGTH, stringSuffix: true }];
		case 'right':
			return [{ canonicalName: 'Right', parameterName: 'Length', argumentIndex: 1, minimum: 0, maximum: MAX_STRING_LENGTH, stringSuffix: true }];
		case 'string':
			return [
				{ canonicalName: 'String', parameterName: 'Number', argumentIndex: 0, minimum: 0, maximum: MAX_STRING_LENGTH, overflowType: 'Long', stringSuffix: true },
				{ canonicalName: 'String', parameterName: 'Character', argumentIndex: 1, emptyStringRaises: true, stringSuffix: true },
			];
		case 'space':
			return [{ canonicalName: 'Space', parameterName: 'Number', argumentIndex: 0, minimum: 0, maximum: MAX_STRING_LENGTH, stringSuffix: true }];
		case 'mid':
			return [
				{ canonicalName: 'Mid', parameterName: 'Start', argumentIndex: 1, minimum: 1, maximum: MAX_STRING_LENGTH + 1, stringSuffix: true },
				{ canonicalName: 'Mid', parameterName: 'Length', argumentIndex: 2, minimum: 0, maximum: MAX_STRING_LENGTH, stringSuffix: true },
			];
		case 'leftb':
			return [{ canonicalName: 'LeftB', parameterName: 'Length', argumentIndex: 1, minimum: 0, stringSuffix: true }];
		case 'rightb':
			return [{ canonicalName: 'RightB', parameterName: 'Length', argumentIndex: 1, minimum: 0, stringSuffix: true }];
		case 'midb':
			return [
				{ canonicalName: 'MidB', parameterName: 'Start', argumentIndex: 1, minimum: 1, stringSuffix: true },
				{ canonicalName: 'MidB', parameterName: 'Length', argumentIndex: 2, minimum: 0, stringSuffix: true },
			];
		case 'ascb':
			return [{ canonicalName: 'AscB', parameterName: 'String', argumentIndex: 0, emptyStringRaises: true }];
		case 'instrb':
			return [{ canonicalName: 'InStrB', parameterName: 'Start', argumentIndex: 0, minimum: 1, overflowType: 'Long', minimumSlotCount: 3, allowNamed: false }];
		case 'chrb':
			return [{ canonicalName: 'ChrB', parameterName: 'CharCode', argumentIndex: 0, overflowType: 'Byte', stringSuffix: true }];
		case 'cverr':
			return [{ canonicalName: 'CVErr', parameterName: 'ErrorNumber', argumentIndex: 0, minimum: 0, maximum: 65535 }];
		case 'error':
			return [{ canonicalName: 'Error', parameterName: 'ErrorNumber', argumentIndex: 0, maximum: 65535, boundsOverflow: true, stringSuffix: true }];
		case 'timeserial':
			return ['Hour', 'Minute', 'Second'].map((parameterName, argumentIndex) => (
				{ canonicalName: 'TimeSerial', parameterName, argumentIndex, overflowType: 'Integer' as const }
			));
		case 'filter':
			return [{ canonicalName: 'Filter', parameterName: 'Compare', argumentIndex: 3, minimum: 0, disallowed: databaseCompare }];
		case 'replace':
			return [
				{ canonicalName: 'Replace', parameterName: 'Start', argumentIndex: 3, minimum: 1 },
				{ canonicalName: 'Replace', parameterName: 'Count', argumentIndex: 4, minimum: -1 },
				// Replace takes a Compare of 2 even outside Access; -1 raises (issue #189).
				{ canonicalName: 'Replace', parameterName: 'Compare', argumentIndex: 5, minimum: 0 },
			];
		case 'instr':
			return [
				{
					canonicalName: 'InStr',
					parameterName: 'Start',
					argumentIndex: 0,
					minimum: 1,
					overflowType: 'Long',
					minimumSlotCount: 3,
					allowNamed: false,
					skippedByEmptyString: true,
				},
				{
					canonicalName: 'InStr',
					parameterName: 'Compare',
					argumentIndex: 3,
					minimum: 0,
					disallowed: databaseCompare,
					minimumSlotCount: 4,
					allowNamed: false,
					skippedByEmptyString: true,
				},
			];
		case 'instrrev':
			return [
				{ canonicalName: 'InStrRev', parameterName: 'Start', argumentIndex: 2, minimum: -1, disallowed: [0] },
				{ canonicalName: 'InStrRev', parameterName: 'Compare', argumentIndex: 3, minimum: 0 },
			];
		case 'chr':
			return [{ canonicalName: 'Chr', parameterName: 'CharCode', argumentIndex: 0, minimum: 0, maximum: 255, stringSuffix: true }];
		case 'chrw':
			return [{ canonicalName: 'ChrW', parameterName: 'CharCode', argumentIndex: 0, minimum: -32768, maximum: 65535, stringSuffix: true }];
		case 'asc':
			return [{ canonicalName: 'Asc', parameterName: 'String', argumentIndex: 0, emptyStringRaises: true }];
		case 'ascw':
			return [{ canonicalName: 'AscW', parameterName: 'String', argumentIndex: 0, emptyStringRaises: true }];
		case 'sqr':
			return [{ canonicalName: 'Sqr', parameterName: 'Number', argumentIndex: 0, minimum: 0, fractional: true }];
		case 'log':
			return [{ canonicalName: 'Log', parameterName: 'Number', argumentIndex: 0, exclusiveMinimum: 0, fractional: true }];
		case 'monthname':
			return [{ canonicalName: 'MonthName', parameterName: 'Month', argumentIndex: 0, minimum: 1, maximum: 12 }];
		case 'weekdayname':
			return [
				{ canonicalName: 'WeekdayName', parameterName: 'Weekday', argumentIndex: 0, minimum: 1, maximum: 7 },
				{ canonicalName: 'WeekdayName', parameterName: 'FirstDayOfWeek', argumentIndex: 2, minimum: 0, maximum: 7 },
			];
		case 'weekday':
			return [{ canonicalName: 'Weekday', parameterName: 'FirstDayOfWeek', argumentIndex: 1, minimum: 0, maximum: 7 }];
		case 'round':
			return [{ canonicalName: 'Round', parameterName: 'NumDigitsAfterDecimal', argumentIndex: 1, minimum: 0, maximum: 22 }];
		case 'dateserial':
			// No bound on the Year alone: dateSerialPastMaximum judges the
			// whole date the month and day carry it to (issue #189).
			return ['Year', 'Month', 'Day'].map((parameterName, argumentIndex) => (
				{ canonicalName: 'DateSerial', parameterName, argumentIndex, overflowType: 'Integer' as const }
			));
		case 'strcomp':
			return [{ canonicalName: 'StrComp', parameterName: 'Compare', argumentIndex: 2, minimum: 0, disallowed: databaseCompare }];
		case 'split':
			return [
				{ canonicalName: 'Split', parameterName: 'Limit', argumentIndex: 2, minimum: -1 },
				{ canonicalName: 'Split', parameterName: 'Compare', argumentIndex: 3, minimum: 0 },
			];
		case 'strconv':
			return [{ canonicalName: 'StrConv', parameterName: 'Conversion', argumentIndex: 1, accepts: strConvConversionAnyLocale }];
		// A Tristate takes vbUseDefault, vbTrue or vbFalse: -2 to 0 (issue
		// #476, measured in Excel 16.0).
		case 'formatnumber':
		case 'formatcurrency':
		case 'formatpercent': {
			const lower = name.toLowerCase();
			const canonicalName = lower === 'formatnumber' ? 'FormatNumber' : lower === 'formatcurrency' ? 'FormatCurrency' : 'FormatPercent';
			return [
				{ canonicalName, parameterName: 'NumDigitsAfterDecimal', argumentIndex: 1, minimum: -1 },
				...['IncludeLeadingDigit', 'UseParensForNegativeNumbers', 'GroupDigits'].map((parameterName, k) => (
					{ canonicalName, parameterName, argumentIndex: 2 + k, minimum: -2, maximum: 0 }
				)),
			];
		}
		// A rate of -1 divides by zero inside: error 5 (issue #476, measured in
		// Excel 16.0). Pmt and FV take it.
		case 'npv':
			return [{ canonicalName: 'NPV', parameterName: 'Rate', argumentIndex: 0, disallowed: [-1], fractional: true }];
		case 'irr':
			return [{ canonicalName: 'IRR', parameterName: 'Guess', argumentIndex: 1, disallowed: [-1], fractional: true }];
		case 'mirr':
			return [
				{ canonicalName: 'MIRR', parameterName: 'FinanceRate', argumentIndex: 1, disallowed: [-1], fractional: true },
				{ canonicalName: 'MIRR', parameterName: 'ReinvestRate', argumentIndex: 2, disallowed: [-1], fractional: true },
			];
		// Environ takes a variable's number from 1 to 255, past which it raises
		// 5 and past an Integer 6, or a name, of which "" raises 5 (issue #700,
		// measured in Excel 16.0).
		case 'environ':
			return [
				{ canonicalName: 'Environ', parameterName: 'Expression', argumentIndex: 0, minimum: 1, maximum: 255, overflowType: 'Integer', stringSuffix: true },
				{ canonicalName: 'Environ', parameterName: 'Expression', argumentIndex: 0, emptyStringRaises: true, stringSuffix: true },
			];
		// Shell of "" and Dir with an attribute of 64 or more raise 5; GetSetting
		// of an empty AppName or Section too (issue #700, measured in Excel 16.0).
		case 'shell':
			return [{ canonicalName: 'Shell', parameterName: 'PathName', argumentIndex: 0, emptyStringRaises: true }];
		case 'dir':
			return [{ canonicalName: 'Dir', parameterName: 'Attributes', argumentIndex: 1, minimum: 0, maximum: 63, stringSuffix: true }];
		case 'getsetting':
			return [
				{ canonicalName: 'GetSetting', parameterName: 'AppName', argumentIndex: 0, emptyStringRaises: true },
				{ canonicalName: 'GetSetting', parameterName: 'Section', argumentIndex: 1, emptyStringRaises: true },
			];
		case 'dateadd':
			return [{ canonicalName: 'DateAdd', parameterName: 'Interval', argumentIndex: 0, allowedStrings: DATE_INTERVALS }];
		// A first day of the week runs from 0 to 7 and a first week of the year
		// from 0 to 3; DateDiff reads only the first (issue #262, measured in
		// Excel 16.0: DateDiff with a FirstWeekOfYear of 4 runs).
		case 'datediff':
			return [
				{ canonicalName: 'DateDiff', parameterName: 'Interval', argumentIndex: 0, allowedStrings: DATE_INTERVALS },
				{ canonicalName: 'DateDiff', parameterName: 'FirstDayOfWeek', argumentIndex: 3, minimum: 0, maximum: 7 },
			];
		case 'datepart':
			return [
				{ canonicalName: 'DatePart', parameterName: 'Interval', argumentIndex: 0, allowedStrings: DATE_INTERVALS },
				{ canonicalName: 'DatePart', parameterName: 'FirstDayOfWeek', argumentIndex: 2, minimum: 0, maximum: 7 },
				{ canonicalName: 'DatePart', parameterName: 'FirstWeekOfYear', argumentIndex: 3, minimum: 0, maximum: 3 },
			];
		case 'format':
			return [
				{ canonicalName: 'Format', parameterName: 'FirstDayOfWeek', argumentIndex: 2, minimum: 0, maximum: 7, stringSuffix: true },
				{ canonicalName: 'Format', parameterName: 'FirstWeekOfYear', argumentIndex: 3, minimum: 0, maximum: 3, stringSuffix: true },
			];
		case 'formatdatetime':
			return [{ canonicalName: 'FormatDateTime', parameterName: 'NamedFormat', argumentIndex: 1, minimum: 0, maximum: 4 }];
		default:
			return [];
	}
}

/**
 * Whether some locale accepts a StrConv Conversion (issue #184, measured in
 * Excel 16.0 with the LCIDs of English, Japanese and Chinese). vbWide 4,
 * vbNarrow 8, vbKatakana 16 and vbHiragana 32 run only under an East Asian
 * locale, so they are never judged here. What no locale accepts: vbUnicode 64
 * or vbFromUnicode 128 with any other value, vbWide with vbNarrow, vbKatakana
 * with vbHiragana, and any value past 255 or below 0.
 */
function strConvConversionAnyLocale(value: number): boolean {
	if (value < 0 || value > 255) {
		return false;
	}
	if ((value & 192) !== 0 && value !== 64 && value !== 128) {
		return false;
	}
	return (value & 12) !== 12 && (value & 48) !== 48;
}

/** The longest string VBA builds: Left("abc", 1073741823) runs, 1073741824 raises 5. */
const MAX_STRING_LENGTH = 1073741823;

/** The interval strings DateAdd, DateDiff and DatePart accept. */
const DATE_INTERVALS: readonly string[] = ['yyyy', 'q', 'm', 'y', 'd', 'w', 'ww', 'h', 'n', 's'];

/** Whether an argument is "", vbNullString, or a String local known to hold "". */
function knownEmptyString(slot: readonly VbaToken[], knownStrings: ReadonlyMap<string, string>): boolean {
	const toks = unwrapOuterParens(slot.filter((t) => t.kind !== 'comment' && t.kind !== 'newline'));
	if (toks.length !== 1) {
		return false;
	}
	if (toks[0].kind === 'stringLiteral') {
		return stringLiteralValue(toks[0].rawText) === '';
	}
	const lower = tokenName(toks[0])?.toLowerCase();
	return lower === 'vbnullstring' || (lower !== undefined && knownStrings.get(lower) === '');
}

function runtimeArgumentValueSlot(
	slots: readonly VbaToken[][],
	spec: RuntimeArgumentValueSpec,
): VbaToken[] | undefined {
	if (spec.minimumSlotCount !== undefined && slots.length < spec.minimumSlotCount) {
		return undefined;
	}
	let positionalIndex = 0;
	for (const slot of slots) {
		const named = namedArgumentSlot(slot);
		if (named) {
			if (spec.allowNamed === false) {
				continue;
			}
			if (named.name.toLowerCase() === spec.parameterName.toLowerCase()) {
				return named.value;
			}
			continue;
		}
		if (positionalIndex === spec.argumentIndex) {
			return slot;
		}
		positionalIndex++;
	}
	return undefined;
}

function integerArgumentOutsideBounds(
	source: string,
	slot: readonly VbaToken[],
	sliceStart: number,
	spec: RuntimeArgumentValueSpec,
	constants: IntegerConstantLookup,
	stringCalls: KnownStringCallContext,
): { value: number | string; span: Span; error?: 6 } | undefined {
	const { knownStrings } = stringCalls;
	const toks = unwrapOuterParens(
		slot.filter((t) => t.kind !== 'comment' && t.kind !== 'newline'),
	);
	if (toks.length === 0) {
		return undefined;
	}
	// String-valued bounds: an empty literal where the function needs a
	// character (Asc(""), String(3, "")), or a literal outside the words the
	// function accepts (DateAdd("x", ...)). A String local the procedure never
	// assigns is "" too (Asc(s)).
	if (spec.emptyStringRaises || spec.allowedStrings) {
		if (toks.length !== 1) {
			return undefined;
		}
		const knownName = tokenName(toks[0])?.toLowerCase();
		// Asc(Empty) is Asc("") (issue #332, measured in Excel 16.0); vbNullString is "".
		const known = knownName === 'empty' && spec.canonicalName === 'Asc'
			? ''
			: knownName === 'vbnullstring'
				? ''
				: knownName !== undefined ? knownStrings.get(knownName) : undefined;
		if (toks[0].kind !== 'stringLiteral' && known === undefined) {
			return undefined;
		}
		const text = toks[0].kind === 'stringLiteral' ? stringLiteralValue(toks[0].rawText) : known!;
		const raises = spec.emptyStringRaises
			? text.length === 0
			: !spec.allowedStrings!.some((allowed) => allowed.toLowerCase() === text.toLowerCase());
		if (!raises) {
			return undefined;
		}
		const value = toks[0].kind === 'stringLiteral'
			? toks[0].rawText
			: knownName === 'empty'
				? `Empty, which it reads as ""`
				: `"${text}" (${toks[0].rawText} is never given another value)`;
		return { value, span: { start: sliceStart + toks[0].start, end: sliceStart + toks[0].end } };
	}
	let sign = 1;
	let literal = toks[0];
	let start = literal?.start;
	let literalValue: number | undefined;
	const signedLiteral = toks.length === 2 && (toks[0].rawText === '-' || toks[0].rawText === '+');
	if (signedLiteral) {
		sign = toks[0].rawText === '-' ? -1 : 1;
		literal = toks[1];
		start = toks[0].start;
	}
	if (literal?.kind === 'integerLiteral' && start !== undefined && (toks.length === 1 || signedLiteral)) {
		const rawValue = parseVbaIntegerLiteral(literal.rawText);
		if (rawValue !== undefined) {
			literalValue = sign * rawValue;
		}
	} else if (literal?.kind === 'floatLiteral' && start !== undefined && (toks.length === 1 || signedLiteral)) {
		// Sqr(-4.5) and Log(0.0) raise like their whole-number neighbours.
		const rawValue = Number(literal.rawText.replace(/[!#@]$/, ''));
		if (Number.isFinite(rawValue)) {
			literalValue = sign * rawValue;
		}
	}
	// True passes -1, False and Empty 0: Left("abc", True) and Mid("abc",
	// False) raise 5 (issue #434, measured in Excel 16.0).
	const word = toks.length === 1 ? tokenText(toks[0]) : '';
	if (literalValue === undefined && (word === 'true' || word === 'false' || word === 'empty')) {
		literalValue = word === 'true' ? -1 : 0;
	}
	// A Date passes its serial: Chr(#1/2/2000#) is Chr(36527), which raises
	// 5 (issue #332, measured in Excel 16.0).
	if (literalValue === undefined && toks.length === 1 && toks[0].kind === 'dateLiteral') {
		literalValue = dateLiteralSerial(toks[0].rawText);
	}
	if (literalValue !== undefined) {
		const verdict = argumentValueVerdict(literalValue, spec);
		if (verdict === 'runs') {
			return undefined;
		}
		return {
			value: shownArgumentValue(literalValue, spec),
			span: { start: sliceStart + start!, end: sliceStart + literal.end },
			...(verdict === 6 ? { error: 6 as const } : {}),
		};
	}

	// `InStr(s, " ") - 1` with s known is `0 - 1` (issue #201).
	const expressionValue = evaluateIntegerConstantExpression(
		foldKnownStringCalls(toks, stringCalls)
			?? source.slice(sliceStart + toks[0].start, sliceStart + toks[toks.length - 1].end),
		constants,
	);
	// A local past the Long range overflows as it converts: Chr(a) with a
	// Double of 1E+300 (issue #336). argument-type-mismatch sees only its type.
	const local = toks.length === 1 && tokenName(toks[0]) !== undefined;
	const pastLong = local && !spec.fractional && expressionValue !== undefined
		&& (expressionValue < OVERFLOW_RANGES.Long.min || expressionValue > OVERFLOW_RANGES.Long.max);
	const verdict = expressionValue === undefined ? 'runs' : pastLong ? 6 : argumentValueVerdict(expressionValue, spec);
	if (verdict === 'runs') {
		return undefined;
	}
	return {
		value: shownArgumentValue(expressionValue!, spec),
		span: { start: sliceStart + toks[0].start, end: sliceStart + toks[toks.length - 1].end },
		...(verdict === 6 ? { error: 6 as const } : {}),
	};
}

/**
 * What passing `rawValue` does: runs, raises 5, or overflows (6). A
 * whole-number parameter whose type no spec states is judged only inside the
 * Long range, since past it the conversion overflows first and the typed
 * signature's argument-type-mismatch says so.
 */
function argumentValueVerdict(rawValue: number, spec: RuntimeArgumentValueSpec): 'runs' | 5 | 6 {
	if (!spec.fractional) {
		const value = passedArgumentValue(rawValue, spec);
		const range = OVERFLOW_RANGES[spec.overflowType ?? 'Long'];
		if (value < range.min || value > range.max) {
			return spec.overflowType ? 6 : 'runs';
		}
	}
	if (integerArgumentValueInBounds(rawValue, spec)) {
		return 'runs';
	}
	return spec.boundsOverflow ? 6 : 5;
}

/**
 * The value VBA passes: a whole-number parameter takes the argument rounded
 * half to even, so Space(-0.5) is Space(0) and runs, and Mid(s, 0.5) is
 * Mid(s, 0) and raises (issue #189, measured in Excel 16.0).
 */
function passedArgumentValue(value: number, spec: RuntimeArgumentValueSpec): number {
	return spec.fractional ? value : bankersRound(value);
}

/** The argument as the message states it, with the rounded value VBA uses. */
function shownArgumentValue(value: number, spec: RuntimeArgumentValueSpec): number | string {
	const passed = passedArgumentValue(value, spec);
	// 1E+300 as VBA prints it, not 1e+300.
	const shown = Math.abs(value) >= 1e15 ? value.toExponential().replace('e', 'E') : value;
	return passed === value ? shown : `${shown}, which VBA rounds to ${passed}`;
}

function integerArgumentValueInBounds(
	rawValue: number,
	spec: RuntimeArgumentValueSpec,
): boolean {
	const value = passedArgumentValue(rawValue, spec);
	if (spec.minimum !== undefined && value < spec.minimum) {
		return false;
	}
	if (spec.exclusiveMinimum !== undefined && value <= spec.exclusiveMinimum) {
		return false;
	}
	if (spec.maximum !== undefined && value > spec.maximum) {
		return false;
	}
	if (spec.disallowed?.includes(value)) {
		return false;
	}
	if (spec.accepts && Number.isInteger(value) && !spec.accepts(value)) {
		return false;
	}
	return true;
}

function isRuntimeStringFunctionSuffix(tok: VbaToken | undefined): boolean {
	return tok?.rawText === '$';
}
