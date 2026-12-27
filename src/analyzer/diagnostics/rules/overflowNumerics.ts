// Rule family: overflow numeric types, ranges, literals, conversions, and sheet-size helpers.

import { DATE_EPOCH_MS, DAY_MS, dateLiteralSerial } from '../../constants/dateLiteral';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { ProcedureNode, Span } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { procedureSymbolFor } from '../analysisContext';
import { bankersRound } from './shared';
import { indefiniteArticle as article } from '../vbaRuleTables';
import { numericStringVerdict, valPrefixValue } from '../stringConversion';
import { normalizeType, stringLiteralValue } from '../typeInference';
import {
	bareAssignmentTarget,
	forEachStatement,
	matchParenFrom,
	statementAndBranchSpans,
	setAssignmentTarget,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { trackedLocalsNamedWhole } from '../dataflow';
import { t } from '../../i18n';

export type NumericType = 'byte' | 'integer' | 'long' | 'longlong' | 'single' | 'double' | 'currency' | 'date';

export interface Typed {
	value: number;
	type: NumericType;
	/** A LongLong's exact value: a double cannot tell 2^63 - 1 from 2^63. */
	exact?: bigint;
	/**
	 * Made of literals and Consts only, so the VBE folds it while compiling:
	 * negating the Long minimum there wraps to itself (issue #235).
	 */
	constant?: boolean;
	/**
	 * A Boolean, which folds as the Integer -1 or 0 but goes into a Byte as
	 * 255 or 0: `b = True` and `CByte(True)` store 255 (issue #326).
	 */
	boolean?: boolean;
	/**
	 * A Date past the Date range that `number + Date` or `number - Date`
	 * made without raising (issue #330): the expression, as the message
	 * names it. Most uses of it raise (issue #405).
	 */
	pastDate?: string;
	/**
	 * Held in a Variant, whose arithmetic widens the type instead of
	 * overflowing: 32767 + 1 is the Long 32768 (issue #480, measured in
	 * Excel 16.0).
	 */
	variant?: boolean;
	/** A Currency value in ten-thousandths, exactly (issue #494). */
	scaled?: bigint;
	/** A whole Decimal's exact value, from CDec (issue #502): the type says Double. */
	decimal?: bigint;
}

export interface Overflow {
	overflow: true;
	span: Span;
	detail: string;
}

export type Folded = Typed | Overflow | undefined;

export const RANGES: Readonly<Record<NumericType, { min: number; max: number; label: string }>> = {
	byte: { min: 0, max: 255, label: 'Byte' },
	integer: { min: -32768, max: 32767, label: 'Integer' },
	long: { min: -2147483648, max: 2147483647, label: 'Long' },
	// As doubles these are -2^63 and 2^63; inRange compares a LongLong exactly.
	// eslint-disable-next-line no-loss-of-precision
	longlong: { min: -9223372036854775808, max: 9223372036854775807, label: 'LongLong' },
	single: { min: -3.4028235e38, max: 3.4028235e38, label: 'Single' },
	double: { min: -1.7976931348623157e308, max: 1.7976931348623157e308, label: 'Double' },
	// eslint-disable-next-line no-loss-of-precision
	currency: { min: -922337203685477.5807, max: 922337203685477.5807, label: 'Currency' },
	date: { min: -657434, max: 2958465, label: 'Date' },
};

const RANK: Readonly<Record<NumericType, number>> = {
	byte: 0, integer: 1, long: 2, longlong: 3, single: 4, double: 5, currency: 6, date: 7,
};

/**
 * The result type of `a op b` for + - * \ Mod (MS-VBAL 5.6.9.3), as Excel
 * 16.0 computes it (issue #203): two Bytes make a Byte, so 200 + 100
 * overflows; a Date plus or minus a number, or two Dates added, make a Date,
 * so #12/31/9999# + 1 overflows; two Dates subtracted make a Double.
 */
export function arithmeticResultType(a: NumericType, b: NumericType, op: string): NumericType {
	if ((a === 'long' || a === 'longlong' || b === 'long' || b === 'longlong') && (a === 'single' || b === 'single')) {
		return 'double';
	}
	// A Date with a Currency is a Date for + and -, and a Double for *: c + t
	// is VarType 7, t * c VarType 5 (issue #409, measured in Excel 16.0).
	if ((a === 'date' || b === 'date') && (op === '+' || op === '-' || op === '*')) {
		return op === '*' || (a === 'date' && b === 'date' && op === '-') ? 'double' : 'date';
	}
	if (a === 'currency' || b === 'currency') {
		return (a === 'double' || b === 'double' || a === 'single' || b === 'single') ? 'double' : 'currency';
	}
	if (a === 'date' || b === 'date') {
		return op === '+' || (op === '-' && !(a === 'date' && b === 'date')) ? 'date' : 'double';
	}
	return RANK[a] >= RANK[b] ? a : b;
}

export function isOverflow(folded: Folded): folded is Overflow {
	return folded !== undefined && 'overflow' in folded;
}

/** 2^63: one past the largest LongLong. */
export const LONGLONG_LIMIT = 2n ** 63n;

export function inRange(value: number, type: NumericType, exact?: bigint): boolean {
	if (type === 'longlong') {
		return exact !== undefined
			? exact >= -LONGLONG_LIMIT && exact < LONGLONG_LIMIT
			: Number.isFinite(value) && value >= -(2 ** 63) && value < 2 ** 63;
	}
	const range = RANGES[type];
	// A Date's range is of days: any time of 12/31/9999 is in it.
	const checked = type === 'date' ? Math.trunc(value) : value;
	return Number.isFinite(value) && checked >= range.min && checked <= range.max;
}


/** A literal's natural type and value: 3 is Integer, 40000 is Long, 3000000000 is Double. */
export function literalTyped(tok: VbaToken): Typed | undefined {
	const typed = literalValue(tok);
	return typed ? { ...typed, constant: true } : undefined;
}

export function literalValue(tok: VbaToken): Typed | undefined {
	// A Boolean in arithmetic is an Integer: True is -1 and False 0, so
	// `1 / False` divides by zero (issue #235).
	if (tok.kind === 'keyword') {
		const word = tokenText(tok);
		return word === 'true' ? { value: -1, type: 'integer', boolean: true } : word === 'false' ? { value: 0, type: 'integer', boolean: true } : undefined;
	}
	if (tok.kind === 'integerLiteral') {
		const raw = tok.rawText;
		const suffix = /[%&^]$/.exec(raw)?.[0];
		if (suffix === '^') {
			const exact = longLongLiteral(raw);
			return exact === undefined ? undefined : { value: Number(exact), type: 'longlong', exact };
		}
		const value = parseVbaIntegerLiteral(raw);
		if (value === undefined) {
			return undefined;
		}
		if (suffix === '%') {
			return inRange(value, 'integer') ? { value, type: 'integer' } : undefined;
		}
		if (suffix === '&') {
			return { value, type: 'long' };
		}
		// A hex or octal literal arrives already signed by its width
		// (parseVbaIntegerLiteral, issue #141): &H8000 is -32768 and an
		// Integer, &H80000000 is -2147483648 and a Long.
		if (inRange(value, 'integer')) {
			return { value, type: 'integer' };
		}
		if (inRange(value, 'long')) {
			return { value, type: 'long' };
		}
		return { value, type: 'double' };
	}
	if (tok.kind === 'floatLiteral') {
		const raw = tok.rawText.replace(/[dD]/g, 'E');
		const suffix = /[!#@]$/.exec(raw)?.[0];
		const value = Number(raw.replace(/[!#@]$/, ''));
		if (!Number.isFinite(value)) {
			return undefined;
		}
		const scaled = suffix === '@' ? currencyScaled(raw.replace(/@$/, '')) : undefined;
		return { value, type: suffix === '!' ? 'single' : suffix === '@' ? 'currency' : 'double', ...(scaled !== undefined ? { scaled } : {}) };
	}
	if (tok.kind === 'dateLiteral') {
		const serial = dateLiteralSerial(tok.rawText);
		return serial === undefined ? undefined : { value: serial, type: 'date' };
	}
	return undefined;
}

/**
 * A `^` literal's exact value: `9223372036854775807^`, `&H7FFFFFFFFFFFFFFF^`
 * (a hex or octal literal keeps the sign of its width). A decimal past the
 * range is a syntax error that suffixed-literal-overflow reports.
 */
function longLongLiteral(raw: string): bigint | undefined {
	const body = raw.slice(0, -1);
	let value: bigint;
	if (/^\d+$/.test(body)) {
		value = BigInt(body);
		return value < LONGLONG_LIMIT ? value : undefined;
	}
	const radix = /^&([Hh])([0-9A-Fa-f]+)$|^&[Oo]?([0-7]+)$/.exec(body);
	if (!radix) {
		return undefined;
	}
	value = radix[2] !== undefined ? BigInt(`0x${radix[2]}`) : BigInt(`0o${radix[3]}`);
	return value < 2n ** 64n ? BigInt.asIntN(64, value) : undefined;
}

/**
 * The number a conversion reads from a string (issue #184), for the spellings
 * every locale reads alike: whole digits with an optional exponent, and &H
 * and &O literals, which keep the sign of their width as a literal does
 * ("&H8000" is -32768). A decimal point or a thousands separator is read by
 * the locale and is not judged.
 */
export function numberInString(text: string): Typed | 'overflow' | undefined {
	const trimmed = text.trim();
	if (/^[-+]?\d+(?:[eE][-+]?\d+)?$/.test(trimmed)) {
		const value = Number(trimmed);
		return Number.isFinite(value) ? { value, type: 'double' } : 'overflow';
	}
	const radix = /^([-+]?)(&[Hh][0-9A-Fa-f]+|&[Oo]?[0-7]+)$/.exec(trimmed);
	const value = radix ? parseVbaIntegerLiteral(radix[2]) : undefined;
	if (value === undefined) {
		// A parenthesized or trailing sign, `"(5)"` and `"5-"`, is -5 in
		// every locale (issue #703, measured in Excel 16.0).
		const verdict = numericStringVerdict(trimmed);
		return verdict.kind === 'number' && verdict.value !== undefined ? { value: verdict.value, type: 'double' } : undefined;
	}
	return { value: radix![1] === '-' ? -value : value, type: 'double' };
}

/** What `Val` reads from a string, the same in every locale (issue #703). */
export function valOfString(text: string): Typed | 'overflow' | undefined {
	const value = valPrefixValue(text);
	if (value === undefined) {
		return undefined;
	}
	return Number.isFinite(value) ? { value, type: 'double' } : 'overflow';
}

/**
 * What a name means to the folder: a typed value, or nothing. `declares`,
 * where given, says the procedure or module declares the name, so a host
 * global of that spelling is hidden.
 */
export type NameLookup = ((lower: string) => Typed | undefined) & {
	declares?: (lower: string) => boolean;
	/** A local that holds a whole sheet's Cells: `Set r = Cells` (issue #278). */
	wholeSheetCells?: (lower: string) => boolean;
	/** The innermost With's subject as a chain: `With ActiveSheet.Range("A1:A5")` (issue #685). */
	withSubject?: () => readonly ChainSegment[] | undefined;
};

/** The operators that read both sides as numbers: arithmetic and comparison. */
export const BINARY_ON_NUMBERS: ReadonlySet<string> = new Set(['+', '-', '*', '/', '\\', '^', 'mod', '=', '<>', '<', '>', '<=', '>=',
	// The logical operators convert a String to a number too: `"" And 255`
	// is a Type mismatch (issue #494, measured in Excel 16.0).
	'and', 'or', 'xor', 'eqv', 'imp']);

/** The operators a String beside a number converts under in a Const (issue #494). */
export const ARITHMETIC_BESIDE: ReadonlySet<string> = new Set(['+', '-', '*', '/']);

/** Logical precedence; equal precedence splits at the last operator. */
export const LOGICAL_PRECEDENCE: ReadonlyMap<string, number> = new Map([
	['imp', 0], ['eqv', 1], ['xor', 2], ['or', 3], ['and', 4],
]);

/** A `Null` operand of a logical operator, told apart by identity (issue #685). */
export const NULL_OPERAND: Typed = { value: 0, type: 'long' };

/** What TypedFolder.logical answers for an expression with no logical operator. */
export const NOT_LOGICAL = Symbol('not logical');

/** A whole number spelled in digits, as a conversion's string or literal argument shows it. */
export function spelledWhole(shown: string): bigint | undefined {
	const digits = /^"?\s*([-+]?)(\d+)\s*"?$/.exec(shown);
	return digits ? (digits[1] === '-' ? -BigInt(digits[2]) : BigInt(digits[2])) : undefined;
}

export const WHOLE_TYPES: ReadonlySet<NumericType> = new Set(['byte', 'integer', 'long', 'longlong']);

/** A Currency or whole-number operand in ten-thousandths, exactly, when it has that. */
export function scaledOf(typed: Typed): bigint | undefined {
	if (typed.scaled !== undefined) {
		return typed.scaled;
	}
	return WHOLE_TYPES.has(typed.type) && Number.isSafeInteger(typed.value) ? BigInt(typed.value) * 10000n : undefined;
}

/** A Currency literal's digits in ten-thousandths: `922337203685477.5807@`. */
export function currencyScaled(text: string): bigint | undefined {
	const match = /^(\d*)(?:\.(\d{0,4}))?$/.exec(text);
	if (!match || (match[1] === '' && !match[2])) {
		return undefined;
	}
	return BigInt(match[1] || '0') * 10000n + BigInt((match[2] ?? '').padEnd(4, '0'));
}

/** A whole-number operand's exact value, when it has one. */
export function exactOf(typed: Typed): bigint | undefined {
	if (typed.exact !== undefined) {
		return typed.exact;
	}
	return WHOLE_TYPES.has(typed.type) && Number.isSafeInteger(typed.value) ? BigInt(typed.value) : undefined;
}

/**
 * `+ - * \ Mod` with a LongLong operand. With another whole number the
 * result is a LongLong, folded exactly; with a Single or Double it is a
 * Double. With a Currency or a Date the result type is not modelled, and
 * nothing is judged.
 */
export function combineLongLong(left: Typed, right: Typed, op: string, span: Span): Folded {
	const other = left.type === 'longlong' ? right.type : left.type;
	if (other === 'single' || other === 'double') {
		if (op === '\\' || op === 'mod') {
			return undefined;
		}
		const value = op === '+' ? left.value + right.value : op === '-' ? left.value - right.value : left.value * right.value;
		return inRange(value, 'double') ? { value, type: 'double' } : { overflow: true, span, detail: t('vba.phrase.overflowNumerics.exprOutsideDoubleRange', { left: describe(left), op, right: describe(right) }) };
	}
	const a = exactOf(left);
	const b = exactOf(right);
	if (a === undefined || b === undefined) {
		return undefined;
	}
	let exact: bigint;
	if (op === '\\' || op === 'mod') {
		if (b === 0n) {
			return undefined; // division by zero is another rule's
		}
		exact = op === 'mod' ? a % b : a / b;
	} else {
		exact = op === '+' ? a + b : op === '-' ? a - b : a * b;
	}
	if (!inRange(0, 'longlong', exact)) {
		return { overflow: true, span, detail: t('vba.phrase.overflowFolder.exprOutsideTypeRange', { left: describe(left), op: op === 'mod' ? 'Mod' : op, right: describe(right), value: String(exact), type: 'LongLong' }) };
	}
	return { value: Number(exact), type: 'longlong', exact };
}

/**
 * `Not x`, the bitwise complement in x's type (issue #235, measured in Excel
 * 16.0): an Integer or a Long stays itself, `Not 32767` is -32768 and
 * `Not 0` is -1; a Single, Double, Currency or Date is rounded to a Long
 * first, so `Not 32768!` is -32769. A Byte stays a Byte.
 */
export function notOf(operand: Typed, span: Span): Folded {
	// Not of a Boolean is a Boolean: `b = Not False` stores 255 in a Byte.
	const constant = { ...(operand.constant ? { constant: true } : {}), ...(operand.boolean ? { boolean: true } : {}) };
	if (operand.type === 'byte') {
		return { value: 255 - operand.value, type: 'byte', ...constant };
	}
	if (operand.type === 'integer' || operand.type === 'long') {
		return { value: -operand.value - 1, type: operand.type, ...constant };
	}
	if (operand.type === 'longlong') {
		const exact = exactOf(operand);
		return exact === undefined ? undefined : { value: Number(-exact - 1n), type: 'longlong', exact: -exact - 1n, ...constant };
	}
	const whole = bankersRound(operand.value);
	if (!inRange(whole, 'long')) {
		return { overflow: true, span, detail: t('vba.phrase.overflowNumerics.notRoundsOutsideLong', { value: showNumber(operand.value), rounded: showNumber(whole) }) };
	}
	return { value: -whole - 1, type: 'long', ...constant };
}

export function describe(typed: Typed): string {
	if (typed.scaled !== undefined) {
		const sign = typed.scaled < 0n ? '-' : '';
		const digits = (typed.scaled < 0n ? -typed.scaled : typed.scaled).toString().padStart(5, '0');
		const fraction = digits.slice(-4).replace(/0+$/, '');
		return `${sign}${digits.slice(0, -4)}${fraction ? `.${fraction}` : ''} (Currency)`;
	}
	if (typed.decimal !== undefined) {
		return `${typed.decimal} (Decimal)`;
	}
	if (typed.type === 'date') {
		// Before serial 0 the fraction counts forward from the day's start
		// too: -1.25 is 12/29/1899 6:00:00 AM.
		const day = Math.trunc(typed.value);
		const seconds = Math.round(Math.abs(typed.value - day) * 86400);
		const at = new Date(DATE_EPOCH_MS + day * DAY_MS);
		const date = `${at.getUTCMonth() + 1}/${at.getUTCDate()}/${at.getUTCFullYear()}`;
		if (seconds === 0) {
			return `#${date}# (Date)`;
		}
		const hour = Math.floor(seconds / 3600);
		const clock = `${hour % 12 === 0 ? 12 : hour % 12}:${String(Math.floor(seconds / 60) % 60).padStart(2, '0')}:${String(seconds % 60).padStart(2, '0')}`;
		return `#${date} ${clock} ${hour < 12 ? 'AM' : 'PM'}# (Date)`;
	}
	return `${typed.exact !== undefined ? String(typed.exact) : showNumber(typed.value)} (${RANGES[typed.type].label})`;
}

/** A type's range as the message shows it; a LongLong's ends print exactly. */
export function rangeText(type: NumericType): string {
	return type === 'longlong'
		? t('vba.phrase.overflowNumerics.rangeMinToMax', { min: '-9223372036854775808', max: '9223372036854775807' })
		: t('vba.phrase.overflowNumerics.rangeMinToMax', { min: RANGES[type].min, max: RANGES[type].max });
}

/** A folded value converted to a target type, rounded as VBA stores it. */
export function storedValue(folded: Typed, target: NumericType, wrapDateToByte = true): { value: number; exact?: bigint } {
	if (target === 'single' || target === 'double' || target === 'currency' || target === 'date') {
		return { value: folded.value };
	}
	if (folded.boolean && target === 'byte') {
		return { value: folded.value === 0 ? 0 : 255 };
	}
	const value = bankersRound(folded.value);
	// A Date goes into a Byte through an Integer, keeping the low byte: -1
	// stores 255 and 1000 stores 232; past the Integer range it overflows.
	// CByte of one does not wrap (issue #624, measured in Excel 16.0).
	if (wrapDateToByte && folded.type === 'date' && target === 'byte' && value >= -32768 && value <= 32767) {
		return { value: ((value % 256) + 256) % 256 };
	}
	return target === 'longlong' && folded.exact !== undefined ? { value, exact: folded.exact } : { value };
}

/** A value as VBA would print it: whole numbers plain, huge or fractional ones in E notation. */
export function showNumber(value: number): string {
	if (!Number.isFinite(value)) {
		return value > 0
			? t('vba.phrase.overflowNumerics.valuePastDoubleMax')
			: t('vba.phrase.overflowNumerics.valuePastDoubleMin');
	}
	if (Number.isInteger(value) && Math.abs(value) < 1e15) {
		return String(value);
	}
	if (Math.abs(value) >= 1e15 || (Math.abs(value) < 1e-4 && value !== 0)) {
		return value.toExponential(4).replace(/\.?0+e/, 'E').replace(/e\+?/, 'E+').replace('E+-', 'E-');
	}
	return String(value);
}

export { article };

/** The VBA functions whose result the folder works out (issue #407). */
export const RESULT_FUNCTIONS: ReadonlySet<string> = new Set(['sgn', 'choose', 'iif', 'len', 'asc', 'ascw']);

/** The type a Variant's arithmetic widens to when a result does not fit (issue #480). */
export const VARIANT_WIDENING: ReadonlyMap<NumericType, NumericType> = new Map([
	['byte', 'integer'], ['integer', 'long'], ['long', 'double'], ['single', 'double'],
]);

export const CONVERSIONS: ReadonlyMap<string, NumericType | 'abs' | 'int' | 'fix' | 'exp' | 'hex' | 'oct' | 'decimal' | 'longptr'> = new Map([
	['cbyte', 'byte'], ['cint', 'integer'], ['clng', 'long'], ['csng', 'single'], ['cdbl', 'double'],
	['ccur', 'currency'], ['cdate', 'date'], ['abs', 'abs'], ['int', 'int'], ['fix', 'fix'], ['exp', 'exp'],
	['hex', 'hex'], ['oct', 'oct'], ['cdec', 'decimal'], ['clnglng', 'longlong'], ['clngptr', 'longptr'],
]);

/** 2^96, one past the largest Decimal. */
export const DECIMAL_LIMIT = 79228162514264337593543950336n;

/**
 * Whether a Decimal holds the value. A double cannot tell 2^96 - 1 from 2^96,
 * so a whole number spelled in digits is compared exactly.
 */
export function decimalFits(value: number, shown: string): boolean {
	const digits = /^"?\s*([-+]?)(\d+)\s*"?$/.exec(shown);
	if (digits) {
		return BigInt(digits[2]) < DECIMAL_LIMIT;
	}
	// eslint-disable-next-line no-loss-of-precision
	return Math.abs(value) < 7.9228162514264337e28;
}

export const CONVERSION_NAMES: Readonly<Record<string, string>> = {
	cbyte: 'CByte', cint: 'CInt', clng: 'CLng', csng: 'CSng', cdbl: 'CDbl', ccur: 'CCur', cdate: 'CDate',
	clnglng: 'CLngLng', clngptr: 'CLngPtr',
};

export function numericTypeOf(asType: string | undefined): NumericType | undefined {
	const normalized = normalizeType(asType);
	if (!normalized) {
		return undefined;
	}
	if (normalized in RANGES) {
		return normalized as NumericType;
	}
	// A LongPtr is a Long or a LongLong by platform: past LongLong's range it
	// overflows on both, and inside it is not judged.
	return normalized === 'longptr' ? 'longlong' : undefined;
}

const SHEET_ROWS = 1048576;
const SHEET_COLUMNS = 16384;

/** The lookup's name for the subject of the With a statement sits in, when that names a sheet. */
export const WITH_SHEET = '#with';

/** The segments of a member chain written whole: `ActiveSheet`, `Worksheets(1)`, `ThisWorkbook.Worksheets(2)`. */
export function chainSegments(toks: readonly VbaToken[]): ChainSegment[] | undefined {
	const segments: ChainSegment[] = [];
	let i = 0;
	while (i < toks.length) {
		const name = tokenName(toks[i]);
		if (!name) {
			return undefined;
		}
		let end = i;
		let args: VbaToken[][] | undefined;
		if (toks[i + 1]?.rawText === '(') {
			const close = matchParenFrom(toks, i + 1);
			if (close < 0) {
				return undefined;
			}
			args = splitTopLevelTokenGroups(toks, i + 2, ',', close);
			end = close;
		}
		segments.push({ name: name.toLowerCase(), ...(args ? { args } : {}) });
		if (end + 1 === toks.length) {
			return segments;
		}
		if (toks[end + 1].rawText !== '.') {
			return undefined;
		}
		i = end + 2;
	}
	return undefined;
}

export interface ChainSegment { name: string; args?: VbaToken[][] }

/**
 * Whether a member chain names a whole worksheet (issue #411): nothing (the
 * active sheet), ActiveSheet, Application, Worksheets(n) from Application,
 * ThisWorkbook, ActiveWorkbook or Workbooks(n), or a local As Worksheet.
 */
export function namesSheet(receiver: readonly ChainSegment[], names: NameLookup): boolean {
	const [first, second] = receiver;
	if (receiver.length === 0) {
		return true;
	}
	if (receiver.length === 1) {
		return (!first.args && (first.name === 'activesheet' || first.name === 'application' || (first.name === WITH_SHEET && names(WITH_SHEET) !== undefined)))
			|| (first.name === 'worksheets' && first.args?.length === 1)
			|| (!first.args && names(`${first.name}.rows.count`) !== undefined);
	}
	if (receiver.length === 2 && second.name === 'worksheets' && second.args?.length === 1) {
		return (!first.args && ['thisworkbook', 'activeworkbook', 'application'].includes(first.name)) || (first.name === 'workbooks' && first.args?.length === 1);
	}
	return receiver.length === 2 && !first.args && first.name === 'application' && !second.args && second.name === 'activesheet';
}

/**
 * The procedure's Range, Object or Variant locals that one Set gives a
 * whole sheet's Cells, `Set r = Cells` or `Set r = ActiveSheet.Cells`, and
 * that nothing else assigns or passes whole (issue #278, measured in Excel
 * 16.0: `r.Count` raises 6).
 */
export function wholeSheetCellLocals(
	source: string,
	member: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	names: NameLookup,
	activity: ConditionalActivityTracker | undefined,
): ReadonlySet<string> {
	const candidates = new Set((procedureSymbolFor(symbols, member)?.children ?? [])
		.filter((child) => child.kind === 'localVariable' && !child.isArray && child.visibility !== 'Static' && ['range', 'object', 'variant'].includes(normalizeType(child.asType) ?? 'variant'))
		.map((child) => child.name.toLowerCase()));
	if (candidates.size === 0) {
		return candidates;
	}
	const sets = new Map<string, VbaToken[][]>();
	const ruled = new Set<string>();
	forEachStatement(member.body, (stmt) => {
		for (const span of statementAndBranchSpans(stmt)) {
			const toks = statementTokens(source, span);
			const target = setAssignmentTarget(source, span)?.name.toLowerCase();
			if (target && candidates.has(target)) {
				sets.set(target, [...(sets.get(target) ?? []), toks.slice(toks.findIndex((tok) => tok.rawText === '=') + 1)]);
				continue;
			}
			const bare = bareAssignmentTarget(source, span)?.name.toLowerCase();
			if (bare) {
				ruled.add(bare);
			}
			for (const lower of trackedLocalsNamedWhole(toks, 0, (name) => candidates.has(name), new Set()).keys()) {
				ruled.add(lower);
			}
		}
	}, activity);
	const out = new Set<string>();
	for (const [lower, values] of sets) {
		const chain = values.length === 1 && !ruled.has(lower) ? chainOf(values[0]) : undefined;
		const last = chain?.[chain.length - 1];
		if (chain && last?.name === 'cells' && !last.args && namesSheet(chain.slice(0, -1), names)) {
			out.add(lower);
		}
	}
	return out;
}

/** `a.b(1).c` as member segments, or undefined for anything else. */
function chainOf(toks: readonly VbaToken[]): ChainSegment[] | undefined {
	const out: ChainSegment[] = [];
	for (let i = 0; i < toks.length;) {
		const name = tokenName(toks[i])?.toLowerCase();
		if (!name) {
			return undefined;
		}
		let end = i;
		let args: VbaToken[][] | undefined;
		if (toks[i + 1]?.rawText === '(') {
			const close = matchParenFrom(toks, i + 1);
			if (close < 0) {
				return undefined;
			}
			args = splitTopLevelTokenGroups(toks, i + 2, ',', close);
			end = close;
		}
		out.push({ name, ...(args ? { args } : {}) });
		if (end + 1 === toks.length) {
			return out;
		}
		if (toks[end + 1].rawText !== '.') {
			return undefined;
		}
		i = end + 2;
	}
	return undefined;
}

/** The cells `Range("A1:B2")` names, from a literal A1 address: a cell, a block, whole columns or whole rows. */
function literalRange(segment: ChainSegment | undefined): { row: number; column: number; rows: number; columns: number } | undefined {
	const arg = segment?.name === 'range' && segment.args?.length === 1 ? segment.args[0].filter((tok) => tok.kind !== 'comment') : undefined;
	if (!arg || arg.length !== 1 || arg[0].kind !== 'stringLiteral') {
		return undefined;
	}
	const text = stringLiteralValue(arg[0].rawText).replace(/\$/g, '').toUpperCase();
	const column = (letters: string): number => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
	const cells = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/.exec(text);
	if (cells) {
		const [r1, c1] = [Number(cells[2]), column(cells[1])];
		const [r2, c2] = cells[3] ? [Number(cells[4]), column(cells[3])] : [r1, c1];
		const valid = [r1, r2].every((r) => r >= 1 && r <= SHEET_ROWS) && [c1, c2].every((c) => c >= 1 && c <= SHEET_COLUMNS);
		return valid ? { row: Math.min(r1, r2), column: Math.min(c1, c2), rows: Math.abs(r2 - r1) + 1, columns: Math.abs(c2 - c1) + 1 } : undefined;
	}
	const wholeColumns = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(text);
	if (wholeColumns) {
		const [c1, c2] = [column(wholeColumns[1]), column(wholeColumns[2])];
		return c1 <= SHEET_COLUMNS && c2 <= SHEET_COLUMNS ? { row: 1, column: Math.min(c1, c2), rows: SHEET_ROWS, columns: Math.abs(c2 - c1) + 1 } : undefined;
	}
	const wholeRows = /^(\d+):(\d+)$/.exec(text);
	if (wholeRows) {
		const [r1, r2] = [Number(wholeRows[1]), Number(wholeRows[2])];
		return [r1, r2].every((r) => r >= 1 && r <= SHEET_ROWS) ? { row: Math.min(r1, r2), column: 1, rows: Math.abs(r2 - r1) + 1, columns: SHEET_COLUMNS } : undefined;
	}
	return undefined;
}

/**
 * The size a member chain reads, where Excel fixes it (issue #411):
 * `ws.Rows.Count`, `Cells(Rows.Count, 1).Row`, `Range("A1:A40000").Rows.Count`.
 */
export function sheetSizeOf(chain: readonly ChainSegment[], fold: (expr: VbaToken[]) => number | undefined, names: NameLookup): number | undefined {
	if (names('rows.count') === undefined) {
		return undefined; // not Excel, or a name of the procedure's hides it
	}
	// `cells.Count` with a variable of the code's own named cells.
	if (['cells', 'range', 'rows', 'columns'].includes(chain[0].name) && names.declares?.(chain[0].name)) {
		return undefined;
	}
	// `Set r = Cells`, then `r.Count` reads the sheet's Cells (issue #278).
	const segments = !chain[0].args && names.wholeSheetCells?.(chain[0].name) ? [{ name: 'cells' }, ...chain.slice(1)] : chain;
	const n = segments.length;
	const last = segments[n - 1];
	const before = segments[n - 2];
	if (last.args) {
		return undefined;
	}
	if (last.name === 'count' && (before.name === 'rows' || before.name === 'columns') && !before.args) {
		const receiver = segments.slice(0, n - 2);
		const block = receiver.length >= 1 ? literalRange(receiver[receiver.length - 1]) : undefined;
		if (block && namesSheet(receiver.slice(0, -1), names)) {
			return before.name === 'rows' ? block.rows : block.columns;
		}
		return namesSheet(receiver, names) ? (before.name === 'rows' ? SHEET_ROWS : SHEET_COLUMNS) : undefined;
	}
	const receiver = segments.slice(0, n - 2);
	// `Cells.Count` on the whole sheet, `Cells.Cells.Count` too (issue #278).
	if (last.name === 'count' && before.name === 'cells' && !before.args) {
		const sheet = receiver[receiver.length - 1]?.name === 'cells' && !receiver[receiver.length - 1].args ? receiver.slice(0, -1) : receiver;
		return namesSheet(sheet, names) ? SHEET_ROWS * SHEET_COLUMNS : undefined;
	}
	if (!namesSheet(receiver, names)) {
		return undefined;
	}
	const block = literalRange(before);
	if (block) {
		return last.name === 'count' ? block.rows * block.columns : last.name === 'row' ? block.row : last.name === 'column' ? block.column : undefined;
	}
	if (before.name === 'cells' && before.args?.length === 2 && (last.name === 'row' || last.name === 'column')) {
		return fold(before.args[last.name === 'row' ? 0 : 1]);
	}
	return undefined;
}
