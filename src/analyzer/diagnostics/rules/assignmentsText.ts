// Rule family: statically spelled text folding for assignment string-coercion checks.

import { matchParenFrom, splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import { MAX_EXPRESSION_DEPTH } from '../../parser/expressionLimits';
import {
	type KnownLocalValue,
	normalizeType,
	runtimeCallableSourceShadowed,
	type SourceNameScope,
	stringLiteralValue,
	unwrapOuterParens,
} from '../typeInference';
import { tokenName, tokenText } from '../walker';
import { t } from '../../i18n';

/**
 * The text a String expression spells out, or undefined. `standIn` marks a
 * Date written as text, a Date literal or local or CStr of one, whose text
 * the locale decides: it is never a number or a Boolean, so the text stands
 * in for it only to say that (issue #405, measured in Excel 16.0).
 */
interface SpelledText {
	text: string;
	standIn: boolean;
	/**
	 * What the text is, where the host or the locale decides the words: a
	 * month name, a type name, a cell address. Such a word is never a
	 * number, a Boolean or a date, and the text stands in for it (issue
	 * #457, measured in Excel 16.0).
	 */
	named?: string;
}

/** `Range("c1").Address` as Excel gives it with no arguments: "$C$1", or "$A$1:$B$2". */
function literalRangeAddress(part: readonly VbaToken[]): string | undefined {
	const toks = part.filter((tok) => tok.kind !== 'comment');
	if (toks.length !== 6 || tokenText(toks[0]) !== 'range' || toks[1].rawText !== '(' || toks[2].kind !== 'stringLiteral' || toks[3].rawText !== ')'
		|| toks[4].rawText !== '.' || tokenText(toks[5]) !== 'address') {
		return undefined;
	}
	const cells = stringLiteralValue(toks[2].rawText).toUpperCase().split(':');
	if (cells.length > 2 || !cells.every((cell) => /^[A-Z]{1,3}[1-9]\d*$/.test(cell))) {
		return undefined;
	}
	return cells.map((cell) => cell.replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2')).join(':');
}

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const STRCONV_CASES: Readonly<Record<string, number>> = { vbuppercase: 1, vblowercase: 2, vbpropercase: 3 };

/**
 * A call or property whose String result is fixed, or is a word no locale
 * reads as a number, a Boolean or a date (issue #457, each measured in
 * Excel 16.0 into a Long, a Double, a Boolean and a Date): Chr, Hex, Oct,
 * Space, String and StrConv over literals; MonthName, WeekdayName, Format of
 * a Date literal as a month or day name, and TypeName; a Range's Address;
 * Application.Name and PathSeparator. `Hex(9)` is "9", which converts.
 */
function fixedTextPart(part: readonly VbaToken[], known: (lower: string) => KnownLocalValue | undefined, env: ReadonlyMap<string, string>, sourceNames: SourceNameScope, nesting: number): SpelledText | undefined {
	const exact = (text: string): SpelledText => ({ text, standIn: false });
	const named = (text: string, what: string): SpelledText => ({ text, standIn: false, named: what });
	const first = tokenText(part[0]);
	if (part.length === 3 && first === 'application' && part[1].rawText === '.') {
		const member = tokenText(part[2]);
		return member === 'name'
			? named('Microsoft Excel', t('vba.phrase.assignmentsText.applicationName'))
			: member === 'pathseparator'
				? named('\\', t('vba.phrase.assignmentsText.pathSeparator'))
				: undefined;
	}
	// `Range("A1").Address`, `Cells(1, 2).Address(False, False)`. The text
	// stands in with no digit: a string with one may be a number somewhere.
	if ((first === 'range' || first === 'cells') && part[1]?.rawText === '(') {
		const close = matchParenFrom(part, 1);
		const tail = part.slice(close + 1);
		const address = tail.length >= 2 && tail[0].rawText === '.' && tokenText(tail[1]) === 'address'
			&& (tail.length === 2 || (tail[2].rawText === '(' && matchParenFrom(tail, 2) === tail.length - 1));
		return close > 0 && address ? named('address', t('vba.phrase.assignmentsText.cellAddress')) : undefined;
	}
	const open = part[1]?.rawText === '$' ? 2 : 1;
	const fn = tokenName(part[0])?.toLowerCase();
	// `Split(Range("C1").Address, "$")(1)`, the column letter "C" (issue #457).
	if (fn === 'split' && part[open]?.rawText === '(' && !runtimeCallableSourceShadowed(fn, sourceNames)) {
		const close = matchParenFrom(part, open);
		const index = part.slice(close + 1);
		const [text, separator, ...rest] = splitTopLevelTokenGroups(part, open + 1, ',', close);
		const address = text ? literalRangeAddress(text) : undefined;
		const at = index.length === 3 && index[0].rawText === '(' && index[1].kind === 'integerLiteral' && index[2].rawText === ')' ? Number(index[1].rawText) : undefined;
		if (address && separator?.length === 1 && separator[0].kind === 'stringLiteral' && rest.length === 0 && at !== undefined) {
			const sep = stringLiteralValue(separator[0].rawText);
			const element = sep ? address.split(sep)[at] : undefined;
			return element === undefined ? undefined : exact(element);
		}
		return undefined;
	}
	if (!fn || runtimeCallableSourceShadowed(fn, sourceNames) || part[open]?.rawText !== '(' || matchParenFrom(part, open) !== part.length - 1) {
		return undefined;
	}
	const args = splitTopLevelTokenGroups(part, open + 1, ',', part.length - 1);
	const whole = (k: number): number | undefined => {
		const arg = args[k];
		return arg?.length === 1 && arg[0].kind === 'integerLiteral' && /^\d+$/.test(arg[0].rawText) ? Number(arg[0].rawText) : undefined;
	};
	const n = whole(0);
	switch (fn) {
		case 'typename':
			return args.length === 1 ? named('Integer', t('vba.phrase.assignmentsText.typeName')) : undefined;
		case 'monthname':
			return n !== undefined && n >= 1 && n <= 12 && args.length <= 2 ? named(MONTH_NAMES[n - 1], t('vba.phrase.assignmentsText.monthName')) : undefined;
		case 'weekdayname':
			return n !== undefined && n >= 1 && n <= 7 && args.length <= 3 ? named(DAY_NAMES[n - 1], t('vba.phrase.assignmentsText.dayName')) : undefined;
		case 'format': {
			const pattern = args.length === 2 && args[1].length === 1 && args[1][0].kind === 'stringLiteral' ? stringLiteralValue(args[1][0].rawText).toLowerCase() : undefined;
			const date = args[0]?.length === 1 && args[0][0].kind === 'dateLiteral';
			return date && (pattern === 'mmm' || pattern === 'mmmm') ? named('January', t('vba.phrase.assignmentsText.monthName'))
				: date && (pattern === 'ddd' || pattern === 'dddd') ? named('Sunday', t('vba.phrase.assignmentsText.dayName')) : undefined;
		}
		case 'chr':
			return args.length === 1 && n !== undefined && n >= 32 && n <= 126 ? exact(String.fromCharCode(n)) : undefined;
		case 'hex':
		case 'oct':
			return args.length === 1 && n !== undefined && n <= 2147483647 ? exact(n.toString(fn === 'hex' ? 16 : 8).toUpperCase()) : undefined;
		case 'space':
			return args.length === 1 && n !== undefined && n <= 1000 ? exact(' '.repeat(n)) : undefined;
		case 'string': {
			const fill = args[1]?.length === 1 && args[1][0].kind === 'stringLiteral' ? stringLiteralValue(args[1][0].rawText) : '';
			return args.length === 2 && n !== undefined && n <= 1000 && fill !== '' ? exact(fill[0].repeat(n)) : undefined;
		}
		case 'strconv': {
			const subject = args.length === 2 ? spelledText(args[0], known, env, sourceNames, false, nesting + 1) : undefined;
			const kind = args[1]?.length === 1 ? (whole(1) ?? STRCONV_CASES[tokenText(args[1][0])]) : undefined;
			if (!subject || subject.standIn || subject.named !== undefined) {
				return undefined;
			}
			const lower = subject.text.toLowerCase();
			return kind === 1 ? exact(subject.text.toUpperCase()) : kind === 2 ? exact(lower)
				: kind === 3 ? exact(lower.replace(/(^|[^a-z0-9])([a-z])/g, (_, before: string, letter: string) => before + letter.toUpperCase())) : undefined;
		}
	}
	return undefined;
}

/** The text functions folded over known text: `Left("abc", 1)` is "a". */

const TEXT_FUNCTIONS: ReadonlySet<string> = new Set(['cstr', 'left', 'right', 'mid', 'ucase', 'lcase', 'trim', 'ltrim', 'rtrim']);

/**
 * `"a" & "b"`, `Left("abc", 1)`, `o & 5` with o a Boolean known to be True:
 * each part of a `&` chain a literal, a known local, or a text function over
 * those. A whole number is written in digits and a Boolean as True or False.
 */
export function spelledText(
	toks: readonly VbaToken[],
	known: (lower: string) => KnownLocalValue | undefined,
	env: ReadonlyMap<string, string>,
	sourceNames: SourceNameScope,
	whole = false,
	nesting = 0,
): SpelledText | undefined {
	// Recover conservatively on unfinished or deeply nested editor input, as
	// the expression parser and other recursive folders do. Siblings share
	// the current depth; only descending into a call argument consumes it.
	if (nesting >= MAX_EXPRESSION_DEPTH) {
		return undefined;
	}
	let text = '';
	let standIn = false;
	const parts = splitTopLevelTokenGroups(toks, 0, '&');
	// A number on its own is no text: only `&` makes one of it. `d = -657435`
	// is a Long, which Overflow judges (issue #329). Inside `CStr(40000)` it
	// is the text the function makes (issue #624).
	const lone = whole && parts.length === 1 ? unwrapOuterParens(parts[0]) : [];
	if (lone.length > 0 && lone.length <= 2 && lone[lone.length - 1].kind === 'integerLiteral' && (lone.length === 1 || lone[0].rawText === '-')) {
		return undefined;
	}
	for (const part of parts) {
		const spelled = spelledPart(unwrapOuterParens(part), known, env, sourceNames, nesting);
		if (!spelled) {
			return undefined;
		}
		// A month name or address stands in only for itself: beside other
		// text, as in `"1 " & MonthName(1)`, it may make a date.
		if (spelled.named !== undefined) {
			return parts.length === 1 ? spelled : undefined;
		}
		text += spelled.text;
		standIn ||= spelled.standIn;
	}
	return { text, standIn };
}

function spelledPart(
	part: VbaToken[],
	known: (lower: string) => KnownLocalValue | undefined,
	env: ReadonlyMap<string, string>,
	sourceNames: SourceNameScope,
	nesting: number,
): SpelledText | undefined {
	const exact = (text: string): SpelledText => ({ text, standIn: false });
	if (part.length === 2 && part[0].rawText === '-' && /^\d+[%&]?$/.test(part[1].rawText)) {
		return exact(`-${Number(part[1].rawText.replace(/[%&]$/, ''))}`);
	}
	if (part.length === 1) {
		const tok = part[0];
		if (tok.kind === 'stringLiteral') {
			return exact(stringLiteralValue(tok.rawText));
		}
		if (tok.kind === 'integerLiteral' && /^\d+[%&]?$/.test(tok.rawText)) {
			return exact(String(Number(tok.rawText.replace(/[%&]$/, ''))));
		}
		if (tok.kind === 'dateLiteral') {
			return { text: tok.rawText, standIn: true };
		}
		const word = tokenText(tok);
		if (word === 'true' || word === 'false') {
			return exact(word === 'true' ? 'True' : 'False');
		}
		const lower = tokenName(tok)?.toLowerCase();
		if (!lower) {
			return undefined;
		}
		const type = normalizeType(env.get(lower));
		if (type === 'date') {
			return { text: `[${tok.rawText}]`, standIn: true };
		}
		const value = known(lower);
		if (value?.kind === 'string' && !value.contentMutated) {
			return exact(value.value as string);
		}
		if (value?.kind === 'number' && type === 'boolean') {
			return exact(value.value === 0 ? 'False' : 'True');
		}
		if (value?.kind === 'number' && (type === 'byte' || type === 'integer' || type === 'long') && Number.isInteger(value.value)) {
			return exact(String(value.value));
		}
		return undefined;
	}
	const fixed = fixedTextPart(part, known, env, sourceNames, nesting);
	if (fixed) {
		return fixed;
	}
	// `Left$` lexes as Left and a `$`.
	const open = part[1]?.rawText === '$' ? 2 : 1;
	const fn = tokenName(part[0])?.toLowerCase();
	if (!fn || !TEXT_FUNCTIONS.has(fn) || runtimeCallableSourceShadowed(fn, sourceNames) || part[open]?.rawText !== '(' || matchParenFrom(part, open) !== part.length - 1) {
		return undefined;
	}
	const args = splitTopLevelTokenGroups(part, open + 1, ',', part.length - 1);
	const subject = spelledText(args[0], known, env, sourceNames, false, nesting + 1);
	// Only CStr passes a Date written as text on: Left of it depends on the locale.
	if (!subject || ((subject.standIn || subject.named !== undefined) && fn !== 'cstr')) {
		return undefined;
	}
	const count = (k: number): number | undefined => {
		const arg = args[k];
		return arg?.length === 1 && /^\d+$/.test(arg[0].rawText) ? Number(arg[0].rawText) : undefined;
	};
	const s = subject.text;
	switch (fn) {
		case 'cstr':
			return args.length === 1 ? subject : undefined;
		case 'ucase':
			return args.length === 1 ? exact(s.toUpperCase()) : undefined;
		case 'lcase':
			return args.length === 1 ? exact(s.toLowerCase()) : undefined;
		case 'trim':
			return args.length === 1 ? exact(s.replace(/^ +| +$/g, '')) : undefined;
		case 'ltrim':
			return args.length === 1 ? exact(s.replace(/^ +/, '')) : undefined;
		case 'rtrim':
			return args.length === 1 ? exact(s.replace(/ +$/, '')) : undefined;
		case 'left':
		case 'right': {
			const n = args.length === 2 ? count(1) : undefined;
			return n === undefined ? undefined : exact(fn === 'left' ? s.slice(0, n) : s.slice(Math.max(0, s.length - n)));
		}
		case 'mid': {
			const start = count(1);
			const length = args.length === 3 ? count(2) : args.length === 2 ? s.length : undefined;
			return start === undefined || start < 1 || length === undefined ? undefined : exact(s.substr(start - 1, length));
		}
	}
	return undefined;
}
