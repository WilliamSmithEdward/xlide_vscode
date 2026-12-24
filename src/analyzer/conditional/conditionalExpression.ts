import { tokenize } from '../lexer/tokenize';
import { MAX_EXPRESSION_DEPTH } from '../parser/expressionLimits';
import type { VbaToken } from '../lexer/tokenKinds';
import { relationalOperatorAt, tokenWord } from '../lexer/tokenHelpers';
import { bankersRound, parseVbaIntegerLiteral } from '../constants/integerConstantExpression';
import { dateLiteralSerial } from '../constants/dateLiteral';
import {
	isInvalidBooleanString,
	isInvalidDateString,
	isInvalidNumericString,
	numericStringReadings,
	numericStringVerdict,
} from '../diagnostics/stringConversion';

/**
 * The values a directive expression has beside the plain ones: Empty, Null,
 * Nothing and a Date, which is its serial (issue #208).
 */
type ConditionalSpecialValue =
	| { readonly kind: 'empty' }
	| { readonly kind: 'null' }
	| { readonly kind: 'nothing' }
	| { readonly kind: 'date'; readonly serial: number };

export type ConditionalValue = boolean | number | string | ConditionalSpecialValue;

/** What a string was needed as: True or False, a number, or a date. */
export type StringConversion = 'boolean' | 'number' | 'date';

/** A string an expression could not convert, and what it was needed as. */
interface StringMismatch {
	value: string;
	as: StringConversion;
}

/**
 * An expression's value, and the string it could not convert, if any: one an
 * operator needed (`operatorMismatch`), or, read as a condition, the value
 * itself (`mismatch`, which includes the first).
 */
export interface ConditionalReading {
	value: ConditionalValue | undefined;
	mismatch?: StringMismatch;
	operatorMismatch?: StringMismatch;
	/** The expression is well formed and read a name with no value. */
	unknownName?: true;
	/**
	 * The value is the literal Nothing, or `Not` was applied to one: not a
	 * constant set to Nothing, which the VBE reads as a condition.
	 */
	nothing?: true;
}

/**
 * A directive's expression as tokens. It is lexed after a throwaway `x=`, so a
 * `#` that opens it is a date literal and not the directive marker a `#` at
 * the start of a statement is: `#If #1/2/2000# > #1/1/2000# Then` (issue #208).
 */
export function directiveExpressionTokens(expression: string): VbaToken[] {
	return tokenize(`x=${expression}`)
		.slice(2)
		.filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
}

const EMPTY: ConditionalSpecialValue = { kind: 'empty' };
const NULL: ConditionalSpecialValue = { kind: 'null' };
const NOTHING: ConditionalSpecialValue = { kind: 'nothing' };

function isSpecial(value: ConditionalValue, kind: ConditionalSpecialValue['kind']): boolean {
	return typeof value === 'object' && value.kind === kind;
}

export function isNull(value: ConditionalValue): boolean {
	return isSpecial(value, 'null');
}

/**
 * Whether a condition holds. Undefined for Null, which the VBE refuses as a
 * condition ("Invalid use of Null"), for Nothing ("Invalid use of object"),
 * and for a string VBA cannot read as a Boolean ("Type mismatch").
 */
export function truthy(value: ConditionalValue): boolean | undefined {
	if (typeof value === 'boolean') {
		return value;
	}
	if (typeof value === 'number') {
		return value !== 0;
	}
	if (typeof value === 'string') {
		return stringTruthy(value);
	}
	switch (value.kind) {
		case 'empty': return false;
		case 'date': return value.serial !== 0;
		default: return undefined;
	}
}

/**
 * A string as the VBE reads it for a condition: as VBA converts a string to a
 * Boolean (issue #188), measured in a directive in Excel 16.0 (#If "0",
 * "0.0", "False" and #Const S = "0" then #If S are False; "1", "2.5",
 * "True", "true", "&H10" and "1e3" are True; "", "abc" and " True " are a
 * Type mismatch). "True" and "False" in any case, with nothing around them,
 * are those values; a number is True unless it is zero. A plain number whose
 * value depends on the locale ("2.5", "1,000") is zero in one reading
 * exactly when it is in the other, so it is decided too. Undefined for a
 * string no locale converts, and for any other number without a value here
 * (a hex string past a Long, a currency symbol, an exponent beside a
 * separator), which may not convert at all.
 */
function stringTruthy(value: string): boolean | undefined {
	if (/^true$/i.test(value)) {
		return true;
	}
	if (/^false$/i.test(value)) {
		return false;
	}
	const trimmed = value.replace(/^[ \t]+|[ \t]+$/g, '');
	if (RADIX_STRING.test(trimmed)) {
		const radix = radixStringValue(trimmed);
		return radix === undefined ? undefined : radix !== 0;
	}
	const verdict = numericStringVerdict(value);
	if (verdict.kind === 'invalid') {
		return undefined;
	}
	if (verdict.value !== undefined) {
		return verdict.value !== 0;
	}
	const readings = numericStringReadings(value);
	return readings === undefined ? undefined : readings[0] !== 0;
}

/**
 * Evaluates a #If or #Const expression as the VBE does (issues #192 and #208,
 * measured in Excel 16.0). The operators and their order are VBA's own,
 * loosest first: Imp, Eqv, Xor, Or, And, Not, the comparisons with Like and
 * Is, &, + and -, Mod, \, * and /, unary minus, ^. Not, And, Or, Xor, Eqv and
 * Imp are bitwise on numbers, as in code: `Not 1` is -2, which is True, and
 * `1 And 2` is 0. Two Booleans give a Boolean. Strings compare without regard
 * to case, and so does Like: `"A" = "a"` and `"ABC" Like "a*"` are True. Hex
 * and octal literals keep their width: &HFFFF is -1.
 *
 * Empty is 0 beside a number and "" beside a string. Null propagates through
 * arithmetic and comparisons, is "" to &, and follows VBA's three-valued
 * logic: `Null Or True` is True and `Null And False` is False. A date literal
 * is its serial, so `#12:00:00 AM#` is False. `Nothing Is Nothing` is True.
 */
export class ConditionalExpressionParser {
	private index = 0;
	private parenthesisDepth = 0;
	/**
	 * The first string an operator needed as a number or a Boolean and could
	 * not convert, a compile error ("Type mismatch", measured in Excel 16.0).
	 */
	mismatch: { value: string; as: StringConversion } | undefined;
	/** A string came from the host's constants, whose reading was not measured. */
	private hostString = false;
	/**
	 * A value was missing where the expression needs one, a `(` or a string
	 * was not closed, or a keyword stood for a value. Only the mismatch and
	 * the literal Nothing depend on it.
	 */
	private broken = false;
	/** An identifier with no value was read. */
	private readUnknownName = false;
	/** `Not` was applied to a literal Nothing. */
	private notOfNothing = false;
	/** A constant holding Nothing was read. */
	private readNothingConstant = false;
	/** How many literal `Nothing` tokens were read. */
	private literalNothingReads = 0;

	constructor(
		private readonly tokens: readonly VbaToken[],
		private readonly constants: Pick<ReadonlyMap<string, ConditionalValue>, 'get'>,
		/**
		 * Whether a name no constant defines evaluates as the VBE evaluates
		 * it, to 0. Not to Empty: `UNDEFINED & "x" = "x"` is False where
		 * `Empty & "x" = "x"` is True (issue #208). True only when the caller
		 * supplied the project's own conditional constants, so an absent name
		 * is provably undefined rather than unknown (issue #102); a module's
		 * `#Const` lines are folded into the same table before any `#If`
		 * reads them.
		 */
		private readonly undefinedIsZero: boolean,
		/**
		 * Names whose value is a string the host supplied, not a module
		 * `#Const`: how the VBE reads such an argument was not measured.
		 */
		private readonly hostStrings?: ReadonlySet<string>,
	) {}

	parse(): ConditionalValue | undefined {
		const value = this.parseLogical(0);
		return this.index >= this.tokens.length ? value : undefined;
	}

	/**
	 * The value, and the string the expression could not convert, if any. An
	 * expression the parser cannot read, missing a value or a `)` or with
	 * tokens left over, reports no mismatch, no literal Nothing, and no name
	 * with no value.
	 */
	read(): ConditionalReading {
		const value = this.parseLogical(0);
		if (this.index < this.tokens.length) {
			return { value: undefined };
		}
		if (this.broken) {
			// The value is as `parse` gives it; only what it was refused for is withheld.
			return { value };
		}
		const unknownName = this.readUnknownName ? { unknownName: true as const } : {};
		const nothing = this.notOfNothing
			|| (value !== undefined && isSpecial(value, 'nothing') && !this.readNothingConstant)
			? { nothing: true as const } : {};
		if (this.hostString) {
			// A host string's reading was not measured: the mismatch is withheld.
			return { value, ...unknownName, ...nothing };
		}
		const operatorMismatch = this.mismatch;
		const mismatch = operatorMismatch
			?? (typeof value === 'string' && isInvalidBooleanString(value)
				? { value, as: 'boolean' as const } : undefined);
		return { value, ...(mismatch === undefined ? {} : { mismatch }),
			...(operatorMismatch === undefined ? {} : { operatorMismatch }), ...unknownName, ...nothing };
	}

	/** Imp, Eqv, Xor, Or, And, loosest first; each level is left-associative. */
	private parseLogical(level: number): ConditionalValue | undefined {
		if (level === LOGICAL_LEVELS.length) {
			return this.parseNot();
		}
		let left = this.parseLogical(level + 1);
		while (this.matchWord(LOGICAL_LEVELS[level])) {
			const right = this.parseLogical(level + 1);
			this.requireConvertible(left, 'boolean');
			this.requireConvertible(right, 'boolean');
			left = left === undefined || right === undefined ? undefined : logical(LOGICAL_LEVELS[level], left, right);
		}
		return left;
	}

	/** `Not` binds looser than a comparison: `Not 1 = 2` is `Not (1 = 2)`. */
	private parseNot(): ConditionalValue | undefined {
		let count = 0;
		while (this.matchWord('not')) {
			count++;
		}
		const literalNothingReads = this.literalNothingReads;
		let value = this.parseComparison();
		if (count > 0) {
			this.requireConvertible(value, 'boolean');
			// `Not O` after `#Const O = Nothing` is not known to be refused.
			if (value !== undefined && isSpecial(value, 'nothing') && this.literalNothingReads > literalNothingReads) {
				this.notOfNothing = true;
			}
		}
		while (count-- > 0) {
			if (typeof value === 'boolean') {
				value = !value;
			} else if (value !== undefined && isNull(value)) {
				value = NULL;
			} else {
				const number = value === undefined ? undefined : wholeNumber(value);
				value = number === undefined ? undefined : ~number;
			}
		}
		return value;
	}

	private parseComparison(): ConditionalValue | undefined {
		let leftStart = this.index;
		let left = this.parseConcat();
		let leftEnd = this.index;
		for (;;) {
			const relational = relationalOperatorAt(this.tokens, this.index);
			const word = relational ? undefined : tokenWord(this.peek());
			if (!relational && word !== 'like' && word !== 'is') {
				return left;
			}
			this.index += relational ? relational.length : 1;
			const rightStart = this.index;
			const right = this.parseConcat();
			let variantOrder = false;
			if (relational) {
				const forLeft = this.literalConversion(rightStart, this.index);
				const forRight = this.literalConversion(leftStart, leftEnd);
				const leftIsStringLit = leftEnd === leftStart + 1 && this.tokens[leftStart]?.kind === 'stringLiteral';
				const rightIsStringLit = this.index === rightStart + 1 && this.tokens[rightStart]?.kind === 'stringLiteral';
				variantOrder = !forLeft && !forRight && !leftIsStringLit && !rightIsStringLit;
				if (forLeft) {
					this.requireConvertible(left, forLeft);
				}
				if (forRight) {
					this.requireConvertible(right, forRight);
				}
			}
			leftStart = this.index;
			leftEnd = this.index;
			if (left === undefined || right === undefined) {
				left = undefined;
			} else if (relational) {
				left = compare(relational.operator, left, right, variantOrder);
			} else {
				left = word === 'like' ? like(left, right) : is(left, right);
			}
		}
	}

	private parseConcat(): ConditionalValue | undefined {
		let left = this.parseAdditive();
		while (this.peek()?.rawText === '&') {
			this.index++;
			const right = this.parseAdditive();
			left = left === undefined || right === undefined ? undefined : concat(left, right);
		}
		return left;
	}

	private parseAdditive(): ConditionalValue | undefined {
		let leftStart = this.index;
		let left = this.parseMod();
		let leftEnd = this.index;
		while (this.peek()?.rawText === '+' || this.peek()?.rawText === '-') {
			const op = this.tokens[this.index++].rawText;
			const rightStart = this.index;
			const right = this.parseMod();
			// `-` reads a number (`UNDEFINED_X - "abc"` is a Type mismatch),
			// or a date beside a date literal; `+` joins two strings, and
			// beside a literal converts as `literalConversion` says
			// (`#1/1/2020# + "abc"` is a Type mismatch).
			const besideRight = this.literalConversion(rightStart, this.index);
			const besideLeft = this.literalConversion(leftStart, leftEnd);
			const forLeft = besideRight === 'date' || op !== '-' ? besideRight : 'number';
			const forRight = besideLeft === 'date' || op !== '-' ? besideLeft : 'number';
			if (forLeft) {
				this.requireConvertible(left, forLeft);
			}
			if (forRight) {
				this.requireConvertible(right, forRight);
			}
			if (left === undefined || right === undefined) {
				left = undefined;
			} else if (op === '+' && typeof left === 'string' && typeof right === 'string') {
				left = left + right;
			} else {
				left = arithmetic(op, left, right);
			}
			// What follows reads the whole sum so far, which is no literal.
			leftStart = this.index;
			leftEnd = this.index;
		}
		return left;
	}

	private parseMod(): ConditionalValue | undefined {
		let left = this.parseIntegerDivision();
		while (this.matchWord('mod')) {
			const right = this.parseIntegerDivision();
			this.requireConvertible(left, 'number');
			this.requireConvertible(right, 'number');
			left = left === undefined || right === undefined ? undefined : arithmetic('mod', left, right);
		}
		return left;
	}

	private parseIntegerDivision(): ConditionalValue | undefined {
		let left = this.parseProduct();
		while (this.peek()?.rawText === '\\') {
			this.index++;
			const right = this.parseProduct();
			this.requireConvertible(left, 'number');
			this.requireConvertible(right, 'number');
			left = left === undefined || right === undefined ? undefined : arithmetic('\\', left, right);
		}
		return left;
	}

	private parseProduct(): ConditionalValue | undefined {
		let left = this.parseNegation();
		while (this.peek()?.rawText === '*' || this.peek()?.rawText === '/') {
			const op = this.tokens[this.index++].rawText;
			const right = this.parseNegation();
			this.requireConvertible(left, 'number');
			this.requireConvertible(right, 'number');
			left = left === undefined || right === undefined ? undefined : arithmetic(op, left, right);
		}
		return left;
	}

	/** Unary minus binds looser than ^: `-2 ^ 2` is -4. */
	private parseNegation(): ConditionalValue | undefined {
		const start = this.index;
		while (this.peek()?.rawText === '-' || this.peek()?.rawText === '+') {
			this.index++;
		}
		const end = this.index;
		let value = this.parsePower();
		if (end > start) {
			this.requireConvertible(value, 'number');
		}
		for (let i = end - 1; i >= start; i--) {
			value = signed(this.tokens[i].rawText, value);
		}
		return value;
	}

	private parsePower(): ConditionalValue | undefined {
		let left = this.parsePrimary();
		while (this.peek()?.rawText === '^') {
			this.index++;
			const right = this.parseNegationOperand();
			this.requireConvertible(left, 'number');
			this.requireConvertible(right, 'number');
			left = left === undefined || right === undefined ? undefined : arithmetic('^', left, right);
		}
		return left;
	}

	/** An exponent may carry its own sign: `2 ^ -1`. */
	private parseNegationOperand(): ConditionalValue | undefined {
		const op = this.peek()?.rawText;
		if (op === '-' || op === '+') {
			this.index++;
			const value = this.parsePrimary();
			this.requireConvertible(value, 'number');
			return signed(op, value);
		}
		return this.parsePrimary();
	}

	private parsePrimary(): ConditionalValue | undefined {
		const token = this.peek();
		if (!token || token.rawText === ')' || token.kind === 'operator') {
			this.broken = true;
			return undefined;
		}
		if (token.rawText === '(') {
			if (this.parenthesisDepth >= MAX_EXPRESSION_DEPTH) {
				// Leave an over-nested directive unknown rather than exhaust the stack.
				this.index = this.tokens.length;
				return undefined;
			}
			this.index++;
			this.parenthesisDepth++;
			const value = this.parseLogical(0);
			this.parenthesisDepth--;
			if (this.peek()?.rawText !== ')') {
				this.broken = true;
				return undefined;
			}
			this.index++;
			return value;
		}
		this.index++;
		if (token.kind === 'integerLiteral') {
			return parseVbaIntegerLiteral(token.rawText);
		}
		if (token.kind === 'floatLiteral') {
			const number = Number(token.rawText.replace(/[!#@]$/, '').replace(/[dD]/, 'e'));
			return Number.isFinite(number) ? number : undefined;
		}
		if (token.kind === 'stringLiteral') {
			if (!/^"(?:[^"]|"")*"$/.test(token.rawText)) {
				// A string left open: the line cannot be read as written.
				this.broken = true;
			}
			return token.rawText.slice(1, -1).replace(/""/g, '"');
		}
		if (token.kind === 'dateLiteral') {
			const serial = dateLiteralSerial(token.rawText);
			return serial === undefined ? undefined : { kind: 'date', serial };
		}
		const word = tokenWord(token);
		switch (word) {
			case 'true': return true;
			case 'false': return false;
			case 'empty': return EMPTY;
			case 'null': return NULL;
			case 'nothing': this.literalNothingReads++; return NOTHING;
			default: break;
		}
		if (token.kind !== 'identifier') {
			// A keyword where a value belongs (`"abc" - Not`).
			this.broken = true;
		}
		const value = this.constants.get(word);
		if (value !== undefined && isSpecial(value, 'nothing')) {
			this.readNothingConstant = true;
		}
		if (typeof value === 'string' && this.hostStrings?.has(word)) {
			this.hostString = true;
		}
		if (value === undefined && this.undefinedIsZero && token.kind === 'identifier') {
			return 0;
		}
		if (value === undefined && token.kind === 'identifier') {
			this.readUnknownName = true;
		}
		return value;
	}

	/**
	 * Notes a string an operator converts that no locale reads as a number,
	 * or, for the logical operators, as a Boolean ("True" Or 0 runs, #191),
	 * or, beside a Date, as a date (`"1/1/2020" = #1/1/2020#` is True).
	 */
	private requireConvertible(value: ConditionalValue | undefined, as: StringConversion): void {
		if (this.mismatch === undefined && typeof value === 'string' && (as === 'number'
			? isInvalidNumericString(value)
			: as === 'boolean' ? isInvalidBooleanString(value) : isInvalidDateString(value))) {
			this.mismatch = { value, as };
		}
	}

	/**
	 * What a string beside the operand written at `start`..`end` is converted
	 * to by `+` or a comparison: one written as a literal (a sign allowed)
	 * decides it, a number as a number, True or False as a Boolean, a date
	 * as a date (Excel 16.0: `1 = "True"` and `"abc" = True` are a Type
	 * mismatch, `"True" = True` is True). Beside a name the string compares
	 * as with a Variant and is not converted (`UNDEFINED_X = "abc"` and
	 * `UNDEFINED_X = ""` compile), nor beside anything else.
	 */
	private literalConversion(start: number, end: number): StringConversion | undefined {
		// A literal in brackets keeps its type: `(1) = "abc"`.
		while (end - start >= 3 && this.tokens[start].rawText === '(' && this.tokens[end - 1].rawText === ')'
			&& this.closingBracket(start) === end - 1) {
			start++;
			end--;
		}
		let at = start;
		while (at < end - 1 && (this.tokens[at].rawText === '-' || this.tokens[at].rawText === '+')) {
			at++;
		}
		if (at !== end - 1) {
			return undefined;
		}
		const token = this.tokens[at];
		if (token.kind === 'integerLiteral' || token.kind === 'floatLiteral') {
			return 'number';
		}
		if (token.kind === 'dateLiteral') {
			return 'date';
		}
		const word = tokenWord(token);
		return word === 'true' || word === 'false' ? 'boolean' : undefined;
	}

	/** The index of the `)` that closes the `(` at `open`. */
	private closingBracket(open: number): number {
		let depth = 0;
		for (let i = open; i < this.tokens.length; i++) {
			const text = this.tokens[i].rawText;
			depth += text === '(' ? 1 : text === ')' ? -1 : 0;
			if (depth === 0) {
				return i;
			}
		}
		return -1;
	}

	private matchWord(word: string): boolean {
		if (tokenWord(this.peek()) !== word) {
			return false;
		}
		this.index++;
		return true;
	}

	private peek(): VbaToken | undefined {
		return this.tokens[this.index];
	}
}

const LOGICAL_LEVELS = ['imp', 'eqv', 'xor', 'or', 'and'] as const;

/** The number a value converts to: True is -1, Empty 0, a Date its serial, a numeric string its number. */
function numberOf(value: ConditionalValue): number | undefined {
	if (typeof value === 'boolean') {
		return value ? -1 : 0;
	}
	if (typeof value === 'number') {
		return value;
	}
	if (typeof value === 'object') {
		return value.kind === 'empty' ? 0 : value.kind === 'date' ? value.serial : undefined;
	}
	// A hex or octal string as VBA reads it (#188): "&H10" is 16, so
	// "&H10" And 1 is 0 (measured in a directive in Excel 16.0). Any other
	// string is read as before, with "." as the decimal point.
	const trimmed = value.trim();
	if (RADIX_STRING.test(trimmed)) {
		return radixStringValue(trimmed);
	}
	const parsed = trimmed.length === 0 ? Number.NaN : Number(trimmed);
	return Number.isFinite(parsed) ? parsed : undefined;
}

/** A hex or octal string: "&H10", "&O17" or "&17". */
const RADIX_STRING = /^&[Hh][0-9A-Fa-f]+$|^&[Oo]?[0-7]+$/;

/**
 * A hex or octal string's value as #188 reads it, or undefined for one past
 * a Long, whose conversion was not measured in a directive.
 */
function radixStringValue(trimmed: string): number | undefined {
	const hex = /^&[Hh]([0-9A-Fa-f]+)$/.exec(trimmed);
	const digits = hex ? hex[1] : trimmed.replace(/^&[Oo]?/, '');
	if (Number.parseInt(digits, hex ? 16 : 8) > 0xFFFFFFFF) {
		return undefined;
	}
	const verdict = numericStringVerdict(trimmed);
	return verdict.kind === 'number' ? verdict.value : undefined;
}

/** A value as the whole number a bitwise operator reads. */
function wholeNumber(value: ConditionalValue): number | undefined {
	const number = numberOf(value);
	return number === undefined ? undefined : bankersRound(number);
}

/**
 * A value as the text & and Like read. Empty and Null are "". A Date's text
 * is the locale's, and a number's is left alone where JavaScript would spell
 * it otherwise than VBA (1E+20, 0.1 + 0.2), so neither is guessed.
 */
function text(value: ConditionalValue): string | undefined {
	if (typeof value === 'boolean') {
		return value ? 'True' : 'False';
	}
	if (typeof value === 'number') {
		return Number.isSafeInteger(value) ? String(value) : undefined;
	}
	if (typeof value === 'string') {
		return value;
	}
	return value.kind === 'empty' || value.kind === 'null' ? '' : undefined;
}

/** `&`: Null is "" beside anything but another Null. */
function concat(left: ConditionalValue, right: ConditionalValue): ConditionalValue | undefined {
	if (isNull(left) && isNull(right)) {
		return NULL;
	}
	const a = text(left);
	const b = text(right);
	return a === undefined || b === undefined ? undefined : a + b;
}

function signed(op: string, value: ConditionalValue | undefined): ConditionalValue | undefined {
	if (value === undefined || isNull(value)) {
		return value;
	}
	const number = numberOf(value);
	return number === undefined ? undefined : op === '-' ? -number : number;
}

/**
 * The bitwise and Boolean operators, with Null as VBA treats it: unknown, so
 * `Null And False` is False and `Null Or True` is True, and anything that
 * depends on the Null is Null.
 */
function logical(op: typeof LOGICAL_LEVELS[number], left: ConditionalValue, right: ConditionalValue): ConditionalValue | undefined {
	if (isNull(left) || isNull(right)) {
		return logicalWithNull(op, left, right);
	}
	if (typeof left === 'boolean' && typeof right === 'boolean') {
		switch (op) {
			case 'and': return left && right;
			case 'or': return left || right;
			case 'xor': return left !== right;
			case 'eqv': return left === right;
			default: return !left || right;
		}
	}
	const a = wholeNumber(left);
	const b = wholeNumber(right);
	if (a === undefined || b === undefined) {
		return undefined;
	}
	switch (op) {
		case 'and': return a & b;
		case 'or': return a | b;
		case 'xor': return a ^ b;
		case 'eqv': return ~(a ^ b);
		default: return ~a | b;
	}
}

function logicalWithNull(op: typeof LOGICAL_LEVELS[number], left: ConditionalValue, right: ConditionalValue): ConditionalValue | undefined {
	const known = isNull(left) ? right : left;
	if (isNull(known)) {
		return NULL;
	}
	// Which value of the known side decides the result alone: every bit clear
	// for And, every bit set for Or. Imp is decided by a False left side or a
	// True right side.
	const bits = typeof known === 'boolean' ? (known ? -1 : 0) : wholeNumber(known);
	if (bits === undefined) {
		return undefined;
	}
	const decided = (result: number): ConditionalValue => (typeof known === 'boolean' ? result !== 0 : result);
	switch (op) {
		case 'and': return bits === 0 ? decided(0) : NULL;
		case 'or': return bits === -1 ? decided(-1) : NULL;
		case 'imp':
			if (known === left) {
				return bits === 0 ? decided(-1) : NULL;
			}
			return bits === -1 ? decided(-1) : NULL;
		default: return NULL;
	}
}

function arithmetic(op: string, left: ConditionalValue, right: ConditionalValue): ConditionalValue | undefined {
	if (isNull(left) || isNull(right)) {
		return NULL;
	}
	const a = numberOf(left);
	const b = numberOf(right);
	if (a === undefined || b === undefined) {
		return undefined;
	}
	const result = numericResult(op, a, b);
	// A Date plus or minus a number is a Date; two Dates subtracted are days.
	const leftDate = isSpecial(left, 'date');
	const rightDate = isSpecial(right, 'date');
	if (result !== undefined && (op === '+' || op === '-') && leftDate !== rightDate && (leftDate || op === '+')) {
		return { kind: 'date', serial: result };
	}
	return result;
}

function numericResult(op: string, a: number, b: number): number | undefined {
	switch (op) {
		case '+': return a + b;
		case '-': return a - b;
		case '*': return a * b;
		case '/': return b === 0 ? undefined : a / b;
		case '\\': {
			const divisor = bankersRound(b);
			return divisor === 0 ? undefined : Math.trunc(bankersRound(a) / divisor);
		}
		case 'mod': {
			const divisor = bankersRound(b);
			return divisor === 0 ? undefined : bankersRound(a) % divisor;
		}
		default: {
			const result = Math.pow(a, b);
			return Number.isFinite(result) ? result : undefined;
		}
	}
}

/**
 * A comparison: two strings compare as text, without regard to case, and so
 * does a string against Empty, which is ""; anything else compares as
 * numbers. Null against anything is Null.
 */
function compare(op: string, left: ConditionalValue, right: ConditionalValue, variantOrder = false): ConditionalValue | undefined {
	if (isNull(left) || isNull(right)) {
		return NULL;
	}
	const asText = (value: ConditionalValue): string | undefined =>
		typeof value === 'string' ? value : isSpecial(value, 'empty') ? '' : undefined;
	let order: number;
	const textLeft = asText(left);
	const textRight = asText(right);
	if (textLeft !== undefined && textRight !== undefined && (typeof left === 'string' || typeof right === 'string')) {
		const a = textLeft.toLowerCase();
		const b = textRight.toLowerCase();
		order = a < b ? -1 : a > b ? 1 : 0;
	} else if (variantOrder && (typeof left === 'string') !== (typeof right === 'string') && !isSpecial(left, 'empty') && !isSpecial(right, 'empty')) {
		// MS-VBAL 5.6.9.5: Variant-to-Variant comparison orders every numeric
		// Variant strictly less than every String Variant (#Const N = 1 < #Const S = "1").
		order = typeof left === 'string' ? 1 : -1;
	} else {
		const a = numberOf(left);
		const b = numberOf(right);
		if (a === undefined || b === undefined) {
			return undefined;
		}
		order = a < b ? -1 : a > b ? 1 : 0;
	}
	switch (op) {
		case '=': return order === 0;
		case '<>': return order !== 0;
		case '<': return order < 0;
		case '>': return order > 0;
		case '<=': return order <= 0;
		default: return order >= 0;
	}
}

/** `Like`, without regard to case: `"ABC" Like "a*"` and `"a" Like "[A-C]"` are True. */
function like(left: ConditionalValue, right: ConditionalValue): ConditionalValue | undefined {
	if (isNull(left) || isNull(right)) {
		return NULL;
	}
	const subject = text(left);
	const pattern = text(right);
	if (subject === undefined || pattern === undefined) {
		return undefined;
	}
	return matchConditionalLike(subject, pattern);
}

/**
 * Matches a VBA `#If ... Like ...` pattern in O(|subject| * |pattern|) time
 * without NFA regex backtracking: `?` one character, `*` any run, `#` a digit,
 * and `[...]` a character list (`!` negates, `a-z` spans, `[]` matches empty,
 * `[!]` matches literal `!`). Case-insensitive per MS-VBAL 5.6.9.6.
 */
function matchConditionalLike(subject: string, pattern: string): boolean | undefined {
	type Tok = { kind: 'star' } | { kind: 'any' } | { kind: 'digit' } | { kind: 'lit'; ch: string } | { kind: 'class'; negate: boolean; ranges: Array<[string, string]>; chars: string };
	const tokens: Tok[] = [];
	for (let i = 0; i < pattern.length; i++) {
		const ch = pattern[i];
		if (ch === '?') {
			tokens.push({ kind: 'any' });
		} else if (ch === '*') {
			if (tokens[tokens.length - 1]?.kind !== 'star') {
				tokens.push({ kind: 'star' });
			}
		} else if (ch === '#') {
			tokens.push({ kind: 'digit' });
		} else if (ch === '[') {
			const close = pattern.indexOf(']', i + 1);
			if (close < 0) {
				return undefined;
			}
			let list = pattern.slice(i + 1, close);
			const negate = list.startsWith('!');
			if (negate) {
				list = list.slice(1);
			}
			if (list.length === 0) {
				// MS-VBAL 5.6.9.6: `[]` matches zero characters, `[!]` matches a literal `!`.
				if (negate) {
					tokens.push({ kind: 'lit', ch: '!' });
				}
			} else {
				const ranges: Array<[string, string]> = [];
				let chars = '';
				for (let j = 0; j < list.length; j++) {
					if (j + 2 < list.length && list[j + 1] === '-') {
						if (list[j] > list[j + 2]) {
							return undefined;
						}
						ranges.push([list[j].toLowerCase(), list[j + 2].toLowerCase()]);
						j += 2;
					} else {
						chars += list[j].toLowerCase();
					}
				}
				tokens.push({ kind: 'class', negate, ranges, chars });
			}
			i = close;
		} else {
			tokens.push({ kind: 'lit', ch: ch.toLowerCase() });
		}
	}
	const matchesTok = (tok: Tok, rawCh: string): boolean => {
		if (tok.kind === 'any') { return true; }
		if (tok.kind === 'digit') { return rawCh >= '0' && rawCh <= '9'; }
		const c = rawCh.toLowerCase();
		if (tok.kind === 'lit') { return c === tok.ch; }
		if (tok.kind === 'class') {
			let hit = tok.chars.includes(c);
			if (!hit) {
				for (const [lo, hi] of tok.ranges) {
					if (c >= lo && c <= hi) { hit = true; break; }
				}
			}
			return tok.negate ? !hit : hit;
		}
		return false;
	};
	const chars = [...subject];
	const n = chars.length;
	let dp = new Uint8Array(n + 1);
	dp[0] = 1;
	for (const tok of tokens) {
		const next = new Uint8Array(n + 1);
		if (tok.kind === 'star') {
			let seen = 0;
			for (let j = 0; j <= n; j++) {
				if (dp[j]) { seen = 1; }
				next[j] = seen;
			}
		} else {
			for (let j = 0; j < n; j++) {
				if (dp[j] && matchesTok(tok, chars[j])) {
					next[j + 1] = 1;
				}
			}
		}
		dp = next;
	}
	return dp[n] === 1;
}

/** `Is` compares object references, and the only one a directive can name is Nothing. */
function is(left: ConditionalValue, right: ConditionalValue): ConditionalValue | undefined {
	return isSpecial(left, 'nothing') && isSpecial(right, 'nothing') ? true : undefined;
}
