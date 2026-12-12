// Literal tokens the VBE refuses while compiling (MS-VBAL 3.3.2 number
// tokens, 3.3.3 date tokens). Each form below was measured in Excel 16.0
// (build 20326): the refused ones are "Syntax error" (issues #125 and #133),
// and the accepted ones at the edges compile.
//
// Type-suffixed integers (suffix_integer_pct_* oracle cases, and #133):
//   32768%, -32768%, &H10000%, 1E3%, 1.5%          refused   (% is Integer)
//   32767%, &H8000%, &HFFFF%, &O100000%             accepted  (hex wraps to 16 bits)
//   2147483648&, -2147483648&, &H100000000&         refused   (& is Long)
//   2147483647&, &HFFFFFFFF&                        accepted  (hex wraps to 32 bits)
//   9223372036854775808^                            refused   (^ is LongLong)
//   9223372036854775807^                            accepted
//   &H100000000, &O40000000000 (unsuffixed)         refused   (32 bits at most, issue #369)
//   &HFF#, &HFF!                                    refused   (no float suffix on hex)
// Type-suffixed floats:
//   3.5E+38!                                        refused   (! is Single)
//   3.402823E+38!                                   accepted
//   922337203685477.5808@, 922337203685478@         refused   (@ is Currency)
//   922337203685477.5807@                           accepted
//   1.8E+308#, 1E+309 (unsuffixed)                  refused   (Double)
//   1.79769313486231E+308#, 1E+308, 99999999999999999999   accepted
// Radix prefix with no digits: &H                   refused
// Date literals:
//   #1/1/10000#, #2/30/2000#, #1/0/2000#            refused   (year, day)
//   #25:00#, #1/1/2000 24:00:00#, ##                refused   (time, empty)
//   #12/31/9999#, #1/1/100#, #13/1/2000#, #13:00 PM#  accepted (13/1 reads as 13 January)
//
// The `&` suffix is ambiguous with concatenation: `s = 3000000000&"x"` is
// accepted as `3000000000 & "x"` (oracle suffix_long_amp_glued_concat_accepted),
// so a &-suffixed literal is judged only when nothing that could start an
// operand follows it.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { PushFn } from '../analysisContext';
import { dateLiteralMonth, tokenizeCached } from '../../lexer/tokenize';
import type { VbaToken } from '../../lexer/tokenKinds';

const INTEGER_MAX = 32767;
const LONG_MAX = 2147483647;
const LONGLONG_MAX = 9223372036854775807n;
const SINGLE_MAX = 3.4028235e38;
const CURRENCY_MAX = 922337203685477.5807;

export function checkSuffixedLiteralOverflow(
	source: string,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const tokens = tokenizeCached(source);
	for (let index = 0; index < tokens.length; index++) {
		const tok = tokens[index];
		const span = { start: tok.start, end: tok.end };
		if (tok.kind === 'floatLiteral') {
			if (activity?.isInactive(span)) {
				continue;
			}
			checkFloat(tok, tokens[index + 1], push);
			continue;
		}
		if (tok.kind === 'dateLiteral') {
			if (activity?.isInactive(span)) {
				continue;
			}
			const problem = dateLiteralProblem(tok.rawText);
			if (problem) {
				push('dateLiteralInvalid', `The date literal ${tok.rawText} ${problem}. VBE rejects this at compile time as a Syntax error.`, span);
			}
			continue;
		}
		if (tok.rawText === '#' && startsDateLiteral(tokens, index) && !activity?.isInactive(span)) {
			// `#2000#` and `#1/1/-5#` are no date literal, so the lexer read the
			// '#' alone and a Double after it. After `=`, an operator or `(`,
			// a '#' starts no file number (issue #190).
			let end = index + 1;
			while (end < tokens.length && tokens[end].kind !== 'newline' && !tokens[end].rawText.endsWith('#')) {
				end++;
			}
			const last = end < tokens.length && tokens[end].kind !== 'newline' ? tokens[end] : tok;
			const text = source.slice(tok.start, last.end);
			push('dateLiteralInvalid', `${text} is no date literal: a date needs a month and a day, or a time. VBE rejects this at compile time as a Syntax error.`, { start: tok.start, end: last.end });
			continue;
		}
		if (tok.kind !== 'integerLiteral' || activity?.isInactive(span)) {
			continue;
		}
		checkInteger(tok, tokens[index + 1], push);
	}
}

function checkInteger(tok: VbaToken, next: VbaToken | undefined, push: PushFn): void {
	const raw = tok.rawText;
	const span = { start: tok.start, end: tok.end };
	const reject = (message: string): void => {
		push('suffixedLiteralOverflow', `${message} VBE rejects this at compile time as a Syntax error.`, span);
	};
	const radix = /^&([hHoO]?)([0-9A-Fa-f]*)([%&^]?)$/.exec(raw);
	if (radix) {
		const [, letter, digits, suffix] = radix;
		if (digits.length === 0) {
			reject(`'${raw}' names a radix with no digits after it.`);
			return;
		}
		// `&HFF#` and `&HFF!`: only a decimal number takes a Double or Single
		// suffix (issue #369, measured in Excel 16.0).
		if (next && next.start === tok.end && (next.rawText === '#' || next.rawText === '!')) {
			push('suffixedLiteralOverflow', `The literal '${raw}${next.rawText}' gives a hex or octal number a ${next.rawText === '#' ? 'Double' : 'Single'} suffix, which only a decimal number takes. VBE rejects this at compile time as a Syntax error.`, { start: tok.start, end: next.end });
			return;
		}
		const base = letter.toLowerCase() === 'h' ? 16 : 8;
		let value: bigint;
		try {
			value = base === 16 ? BigInt(`0x${digits}`) : BigInt(`0o${digits}`);
		} catch {
			return;
		}
		// A hex or octal literal wraps: 16 bits with %, 32 with &, 64 with ^,
		// and without a suffix 16 then 32 bits as the digits need.
		if (suffix === '%' && value > 0xFFFFn) {
			reject(`The literal '${raw}' does not fit the Integer its '%' suffix asks for: at most four hex digits (&HFFFF).`);
		} else if (suffix === '&' && value > 0xFFFFFFFFn) {
			reject(`The literal '${raw}' does not fit the Long its '&' suffix asks for: at most eight hex digits (&HFFFFFFFF).`);
		} else if (suffix === '^' && value > 0xFFFFFFFFFFFFFFFFn) {
			reject(`The literal '${raw}' does not fit the LongLong its '^' suffix asks for.`);
		} else if (suffix === '' && value > 0xFFFFFFFFn) {
			// &H100000000 and &O40000000000 are refused, 64-bit Office too
			// (issue #369, measured in Excel 16.0).
			reject(`The literal '${raw}' is wider than 32 bits, the most a hex or octal literal holds without the '^' suffix.`);
		}
		return;
	}
	const decimal = /^(\d+)([%&^]?)$/.exec(raw);
	if (!decimal) {
		return;
	}
	const [, digits, suffix] = decimal;
	// The sign belongs to the token's value: -32768% is refused as well as
	// 32768% (oracle suffix_integer_pct_neg_compile), so only the magnitude counts.
	const value = BigInt(digits);
	if (suffix === '%' && value > BigInt(INTEGER_MAX)) {
		reject(`The literal '${raw}' is outside the Integer range -32768 to 32767 of its '%' type suffix.`);
	} else if (suffix === '&' && value > BigInt(LONG_MAX)) {
		// `3000000000&"x"`, `3000000000&(1 + 2)`, `3000000000&-1` read as
		// concatenation; only a `&` nothing follows, or a non-operand-starting
		// operator/punctuation follows, is the Long suffix.
		const startsConcatOperand = next !== undefined && (
			next.rawText === '('
			|| next.rawText === '-'
			|| next.rawText === '+'
		);
		if (!startsConcatOperand && (next === undefined || next.kind === 'newline' || next.kind === 'colon' || next.kind === 'comment' || next.kind === 'operator' || next.kind === 'punctuation')) {
			reject(`The literal '${raw}' is outside the Long range -2147483648 to 2147483647 of its '&' type suffix.`);
		}
	} else if (suffix === '^' && value > LONGLONG_MAX) {
		reject(`The literal '${raw}' is outside the LongLong range of its '^' type suffix (at most 9223372036854775807).`);
	}
}

function checkFloat(tok: VbaToken, next: VbaToken | undefined, push: PushFn): void {
	const raw = tok.rawText;
	const span = { start: tok.start, end: tok.end };
	const suffix = /[!#@]$/.exec(raw)?.[0] ?? '';
	const value = Number(raw.replace(/[dD]/g, 'E').replace(/[!#@]$/, ''));
	if (!Number.isFinite(value)) {
		push('floatLiteralOverflow', `The literal '${raw}' is outside the Double range (about 1.8E+308). VBE rejects this at compile time as a Syntax error.`, span);
		return;
	}
	if (suffix === '!' && Math.abs(value) > SINGLE_MAX) {
		push('floatLiteralOverflow', `The literal '${raw}' is outside the Single range (about 3.402823E+38) of its '!' type suffix. VBE rejects this at compile time as a Syntax error.`, span);
		return;
	}
	if (suffix === '@' && currencyOverflows(raw)) {
		push('floatLiteralOverflow', `The literal '${raw}' is outside the Currency range (at most 922337203685477.5807) of its '@' type suffix. VBE rejects this at compile time as a Syntax error.`, span);
		return;
	}
	// `1.5%` and `1E3%`: the Integer suffix on a number that is not an integer token.
	if (next && next.kind === 'unknown' && next.rawText === '%' && next.start === tok.end) {
		push(
			'suffixedLiteralOverflow',
			`The literal '${raw}%' puts the '%' Integer type suffix on a fractional or exponent literal, which has no Integer form. VBE rejects this at compile time as a Syntax error.`,
			{ start: tok.start, end: next.end },
		);
	}
}

/**
 * Whether a Currency literal exceeds 922337203685477.5807 in magnitude,
 * compared in scaled integers: at 9.2E+14 a Double's spacing is 0.125, so
 * .5807 and .5808 would read as the same number as floats.
 */
function currencyOverflows(raw: string): boolean {
	const plain = /^(\d+)(?:\.(\d*))?@$/.exec(raw);
	if (!plain) {
		const value = Number(raw.replace(/[dD]/g, 'E').replace(/@$/, ''));
		return Number.isFinite(value) && Math.abs(value) > CURRENCY_MAX;
	}
	const fraction = (plain[2] ?? '').padEnd(4, '0');
	if (fraction.length > 4) {
		return false; // more than four decimals: rounding the VBE applies is not modelled
	}
	return BigInt(plain[1]) * 10000n + BigInt(fraction) > 9223372036854775807n;
}

/** Whether the '#' at `index` stands where only a value can: after `=`, an operator or `(`. */
function startsDateLiteral(tokens: readonly VbaToken[], index: number): boolean {
	const before = tokens[index - 1];
	return before !== undefined && (before.rawText === '(' || (before.kind === 'operator' && before.rawText !== '#' && before.rawText !== ':='));
}

/**
 * What is wrong with a `#...#` date literal, or undefined when it is one
 * the VBE accepts or one this check does not judge (named months and other
 * regional forms are left alone).
 */
function dateLiteralProblem(raw: string): string | undefined {
	const body = raw.slice(1, -1).trim();
	if (body.length === 0) {
		return 'is empty';
	}
	// The time comes last: h:m[:s] with ':' or '.' between, or h and AM/PM.
	// `#1.2.2000#` is such a time, and 2000 is no second.
	const time = /(?:^|\s)(\d+)\s*[:.]\s*(\d+)(?:\s*[:.]\s*(\d+))?\s*(?:[ap]m?)?$|(?:^|\s)(\d+)\s*[ap]m?$/i.exec(body);
	if (time) {
		const hour = Number(time[1] ?? time[4]);
		const minute = time[2] === undefined ? 0 : Number(time[2]);
		const second = time[3] === undefined ? 0 : Number(time[3]);
		if (hour > 23) {
			return `names hour ${hour}; hours run 0 to 23`;
		}
		if (minute > 59) {
			return `names minute ${minute}; minutes run 0 to 59`;
		}
		if (second > 59) {
			return `names second ${second}; seconds run 0 to 59`;
		}
	}
	const datePart = (time ? body.slice(0, time.index) : body).trim();
	return datePart.length === 0 ? undefined : datePartProblem(datePart);
}

/**
 * The date of a date literal: two or three parts, numbers or a month name,
 * between '/', '-', ',' or blanks (issue #190, each measured in Excel 16.0).
 * Numbers read month/day/year, and #13/1/2000# as 13 January. A first number
 * of three digits or more is a year: #2000/12/1# is December 1 and
 * #2000/13/1# is refused. With a month name the numbers are day and year:
 * `#Jan 1, 2000#`, `#1 Sept 2000#`.
 */
function datePartProblem(text: string): string | undefined {
	const parts = text.split(/\s*[/,-]\s*|\s+/).filter((part) => part.length > 0);
	if (parts.length < 2 || parts.length > 3) {
		return undefined;
	}
	const named = parts.findIndex((part) => !/^\d+$/.test(part));
	let month: number;
	let day: number;
	let yearText: string | undefined;
	if (named >= 0) {
		const fromName = dateLiteralMonth(parts[named]);
		const numbers = parts.filter((_, index) => index !== named);
		if (fromName === undefined || numbers.some((part) => !/^\d+$/.test(part))) {
			return undefined;
		}
		month = fromName;
		if (numbers.length === 2 && numbers[0].length >= 3 && numbers[1].length <= 2) {
			yearText = numbers[0];
			day = Number(numbers[1]);
		} else {
			day = Number(numbers[0]);
			yearText = numbers[1];
		}
		if (numbers.length === 1 && day > 31) {
			return undefined; // `#Jan 2000#` is a month and a year
		}
	} else if (parts[0].length >= 3) {
		if (parts.length !== 3) {
			return undefined;
		}
		[yearText] = parts;
		month = Number(parts[1]);
		day = Number(parts[2]);
		if (month > 12) {
			return `names month ${month}, which no calendar has`;
		}
	} else {
		month = Number(parts[0]);
		day = Number(parts[1]);
		yearText = parts[2];
		if (month > 12) {
			// The VBE reads #13/1/2000# as 13 January when the first number
			// cannot be a month and the second can.
			if (day <= 12) {
				[month, day] = [day, month];
			} else {
				return `names month ${month}, which no calendar has`;
			}
		}
	}
	const year = yearText === undefined ? undefined : Number(yearText);
	if (year !== undefined && year > 9999) {
		return 'names a year past 9999';
	}
	if (month < 1) {
		return 'names month 0';
	}
	// With no year, February may have 29 days.
	const fullYear = year === undefined ? 2000 : yearText!.length <= 2 ? (year < 30 ? 2000 + year : 1900 + year) : year;
	const daysInMonth = new Date(Date.UTC(fullYear, month, 0)).getUTCDate();
	if (day < 1 || day > daysInMonth) {
		return `names day ${day} in a month of ${daysInMonth} days`;
	}
	return undefined;
}
