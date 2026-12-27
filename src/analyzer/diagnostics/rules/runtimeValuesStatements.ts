// Statement- and operator-level runtime argument value checks (Mid/MidB, Err.Raise,
// Error, On GoTo/GoSub, exponentiation `^`, Like pattern validation, SaveSetting/DeleteSetting).

import {
	evaluateIntegerConstantExpression,
	type IntegerConstantLookup,
	parseVbaIntegerLiteral,
} from '../../constants/integerConstantExpression';
import type { VbaToken } from '../../lexer/tokenKinds';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { Span } from '../../parser/nodes';
import { splitArgSlots } from '../callExtraction';
import {
	runtimeCallableSourceShadowed,
	type SourceNameScope,
	stringLiteralValue,
} from '../typeInference';
import {
	matchParenFrom,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';

/**
 * Statement and operator forms that raise for a value the code states (issue
 * #118, each measured in Excel 16.0):
 *
 *  - `Err.Raise 0` and `Err.Raise 65536`, `Error 0`: error 5. A number is
 *    valid from 1 to 65535.
 *  - `(-8) ^ (1 / 3)` and `0 ^ -1`: error 5. A negative base takes only a
 *    whole exponent; zero takes only a non-negative one.
 *  - `"b" Like "[z-a]"` and `"b" Like "[a-"`: error 93, Invalid pattern
 *    string. A reversed range or an unterminated character list.
 */
export function runtimeStatementValueHits(
	source: string,
	span: Span,
	constants: IntegerConstantLookup,
	knownStringLengths: ReadonlyMap<string, number>,
	knownStrings: ReadonlyMap<string, string>,
	sourceNames: SourceNameScope,
	fixedLengthOf?: (slot: readonly VbaToken[]) => number | undefined,
): Array<{ message: string; span: Span }> {
	const toks = statementTokens(source, span);
	if (isDeclarationLikeStatement(toks)) {
		return [];
	}
	const out: Array<{ message: string; span: Span }> = [];
	const at = (tok: VbaToken): Span => ({ start: span.start + tok.start, end: span.start + tok.end });
	const first = toks[0];
	// `On n GoTo L1, L2` and `On n GoSub`: an index outside 0 to 255 raises 5,
	// and text that is no number raises 13 (issue #499, measured in Excel
	// 16.0). 0, or one past the last label, falls through to the next line.
	const jump = toks.findIndex((tok, i) => i > 1 && (tokenText(tok) === 'goto' || tokenText(tok) === 'gosub'));
	if (tokenText(first) === 'on' && tokenText(toks[1]) !== 'error' && tokenText(toks[1]) !== 'local' && jump > 1) {
		const index = toks.slice(1, jump).filter((tok) => tok.kind !== 'comment');
		const value = integerGroupValue(source, span, index, constants);
		const name = index.length === 1 ? tokenName(index[0])?.toLowerCase() : undefined;
		const text = index.length === 1 && index[0].kind === 'stringLiteral' ? stringLiteralValue(index[0].rawText) : name !== undefined ? knownStrings.get(name) : undefined;
		const indexSpan = { start: span.start + index[0].start, end: span.start + index[index.length - 1].end };
		const shown = toks.slice(1, jump).map((tok) => tok.rawText).join(' ');
		if (value !== undefined && (value < 0 || value > 255)) {
			out.push({ message: t('vba.diag.runtimeValues.onTakesAnIndexFrom0', { arg: tokenText(toks[jump]) === 'goto' ? 'GoTo' : 'GoSub', shown, value }), span: indexSpan });
		} else if (value === undefined && text !== undefined && !/\d/.test(text)) {
			out.push({ message: t('vba.diag.runtimeValues.onTakesANumberForIts', { arg: tokenText(toks[jump]) === 'goto' ? 'GoTo' : 'GoSub', shown, text }), span: indexSpan });
		}
	}
	// `Mid(s, 5, 1) = "x"` with s holding "abc": the statement form starts
	// past the end of the string, error 5 (issue #118). Only the length
	// matters, which an earlier Mid statement cannot have changed. A
	// fixed-length string's length is its declaration's, assigned or not
	// (issue #248). `Mid$` lexes as Mid and a `$` of its own.
	const midOpen = toks[1]?.rawText === '$' ? 2 : 1;
	// MidB counts bytes, two to a character: `MidB(s, 9, 1) = "x"` on "abc"
	// starts past its six (issue #327, measured in Excel 16.0).
	const bytes = tokenText(first) === 'midb';
	if ((tokenText(first) === 'mid' || bytes) && toks[midOpen]?.rawText === '(') {
		const close = matchParenFrom(toks, midOpen);
		if (close > 0 && toks[close + 1]?.rawText === '=') {
			const split = splitArgSlots(toks.slice(midOpen + 1, close), span.start);
			const target = split.slots[0]?.length === 1 ? tokenName(split.slots[0][0])?.toLowerCase() : undefined;
			const fixed = split.slots[0]?.length ? fixedLengthOf?.(split.slots[0]) : undefined;
			const characters = fixed ?? (target !== undefined ? knownStringLengths.get(target) : undefined);
			const length = characters !== undefined && bytes ? characters * 2 : characters;
			const startSlot = split.slots[1];
			const start = startSlot ? integerGroupValue(source, span, startSlot, constants) : undefined;
			if (length !== undefined && start !== undefined && start > length) {
				const form = bytes ? 'MidB' : 'Mid';
				const unit = bytes ? t('vba.phrase.runtimeValuesStatements.unitBytes') : t('vba.phrase.runtimeValuesStatements.unitCharacters');
				out.push({
					message: fixed === undefined ? t('vba.diag.runtimeValues.statementStartIsPastTheEnd', { form, start, token: split.slots[0][0].rawText, length, unit }) : t('vba.diag.runtimeValues.statementStartIsPastTheEnd2', { form, start, list: split.slots[0].map((tok) => tok.rawText).join(''), length, unit }),
					span: split.spans[1] ?? at(toks[0]),
				});
			}
		}
	}
	// `Err.Raise n` and `Error n`.
	let numberIndex = -1;
	let form = '';
	if (tokenText(first) === 'err' && toks[1]?.rawText === '.' && tokenText(toks[2]) === 'raise') {
		numberIndex = 3;
		form = 'Err.Raise';
	} else if (tokenText(first) === 'error' && toks[1] !== undefined && !runtimeCallableSourceShadowed('Error', sourceNames)) {
		numberIndex = 1;
		form = 'Error';
	}
	if (numberIndex > 0) {
		const group = numberArgumentGroup(toks, numberIndex);
		const value = group ? integerGroupValue(source, span, group, constants) : undefined;
		// Err.Raise takes 1 to 65535 or any negative Long: `vbObjectError +
		// 513` and an HRESULT such as &H80004002 are how a class raises its
		// own errors (issue #142, measured). The Error statement takes only
		// 1 to 65535.
		const invalid = form === 'Err.Raise'
			? value !== undefined && (value === 0 || value > 65535 || value < -2147483648)
			: value !== undefined && (value < 1 || value > 65535);
		if (invalid) {
			const valid = form === 'Err.Raise' ? t('vba.phrase.runtimeValuesStatements.validErrRaiseNumbers') : t('vba.phrase.runtimeValuesStatements.validErrorNumbers');
			out.push({
				message: t('vba.diag.runtimeValues.isNotAnErrorNumberValid', { form, value, valid }),
				span: { start: span.start + group![0].start, end: span.start + group![group!.length - 1].end },
			});
		}
	}
	for (let i = 1; i < toks.length - 1; i++) {
		const tok = toks[i];
		if (tok.kind === 'operator' && tok.rawText === '^') {
			// A local known to hold a number, and True or False, count too:
			// `z ^ -1` with z never assigned, `0 ^ True` (issue #331, measured
			// in Excel 16.0).
			const named = (operand: VbaToken | undefined, beside: VbaToken | undefined): number | undefined => {
				const word = tokenText(operand);
				if (word === 'true' || word === 'false') {
					return word === 'true' ? -1 : 0;
				}
				const name = operand && beside?.rawText !== '(' && beside?.rawText !== '.' ? tokenName(operand) : undefined;
				return name ? constants.get(name.toLowerCase()) : undefined;
			};
			// `^` is left-associative in VBA (`10 ^ 0 ^ -1` means `(10 ^ 0) ^ -1`),
			// so when preceded by `^`, `toks[i - 1]` is the right operand of the
			// earlier `^`, not the base of this one.
			if (toks[i - 2]?.rawText === '^') {
				continue;
			}
			const before = toks[i - 2]?.rawText === '.' ? undefined : named(toks[i - 1], undefined);
			const base = numericOperandBefore(toks, i) ?? before;
			const exponent = numericOperandAfter(toks, i) ?? named(toks[i + 1], toks[i + 2]);
			if (base !== undefined && exponent !== undefined) {
				if (base < 0 && !Number.isInteger(exponent)) {
					out.push({ message: t('vba.diag.runtimeValues.aNegativeNumberRaisedToThe', { exponent }), span: at(tok) });
				} else if (base === 0 && exponent < 0) {
					out.push({ message: t('vba.diag.runtimeValues.zeroRaisedToTheNegativePower', { exponent }), span: at(tok) });
				}
			}
			continue;
		}
		if (tokenText(tok) === 'like' && toks[i + 1]?.kind === 'stringLiteral') {
			const pattern = stringLiteralValue(toks[i + 1].rawText);
			const compareText = /^[ \t]*Option[ \t]+Compare[ \t]+Text\b/im.test(source);
			const problem = invalidLikePattern(pattern, compareText);
			// The matcher meets a bad list only with a character left to
			// compare, so the string matched decides it (issue #193).
			const subject = likeSubject(toks, i, knownStrings);
			if (problem && subject !== undefined && likeReachesBadList(subject, pattern, compareText)) {
				out.push({ message: t('vba.diag.runtimeValues.theLikePatternAndMatchingReaches', { token: toks[i + 1].rawText, problem, arg: JSON.stringify(subject) }), span: at(toks[i + 1]) });
			}
		}
	}
	// SaveSetting with an empty AppName, Section or Key, and DeleteSetting
	// with an empty AppName, raise 5 (issue #700, measured in Excel 16.0).
	const settings = tokenText(first);
	const settingNames = settings === 'savesetting' ? ['AppName', 'Section', 'Key'] : settings === 'deletesetting' ? ['AppName'] : [];
	if (settingNames.length > 0 && !runtimeCallableSourceShadowed(settings === 'savesetting' ? 'SaveSetting' : 'DeleteSetting', sourceNames)) {
		const open = toks[1]?.rawText === '(' ? 1 : -1;
		const args = splitTopLevelTokenGroups(toks, open < 0 ? 1 : 2, ',', open < 0 ? toks.length : matchParenFrom(toks, open));
		settingNames.forEach((name, k) => {
			const arg = args[k]?.filter((tok) => tok.kind !== 'comment');
			if (arg?.length === 1 && (arg[0].rawText === '""' || tokenText(arg[0]) === 'vbnullstring')) {
				out.push({ message: t('vba.diag.runtimeValues.argumentOfIsThisWillRaise', { name, arg: settings === 'savesetting' ? 'SaveSetting' : 'DeleteSetting', token: arg[0].rawText }), span: at(arg[0]) });
			}
		});
	}
	return out;
}

/** The tokens of the first argument after `index`, up to a top-level comma or the end. */
function numberArgumentGroup(toks: readonly VbaToken[], index: number): VbaToken[] | undefined {
	const group: VbaToken[] = [];
	let depth = 0;
	for (let k = index; k < toks.length; k++) {
		const raw = toks[k].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth--;
		} else if (raw === ',' && depth === 0) {
			break;
		}
		if (toks[k].kind !== 'comment') {
			group.push(toks[k]);
		}
	}
	return group.length > 0 ? group : undefined;
}

/**
 * The integer a token group evaluates to. An empty group, the missing
 * argument of `Mid(s, ) = "z"` or `DateSerial(2026, , 1)`, has no value: read
 * unguarded it threw, and the rule's visitor stopped for the rest of the
 * module (issue #1564).
 */
export function integerGroupValue(
	source: string,
	span: Span,
	group: readonly VbaToken[],
	constants: IntegerConstantLookup,
): number | undefined {
	if (group.length === 0) {
		return undefined;
	}
	return evaluateIntegerConstantExpression(
		source.slice(span.start + group[0].start, span.start + group[group.length - 1].end),
		constants,
	);
}

/** A numeric literal (optionally signed and parenthesized) right before `index`. */
function numericOperandBefore(toks: readonly VbaToken[], index: number): number | undefined {
	const end = index - 1;
	if (toks[end]?.rawText === ')') {
		let depth = 0;
		let start = end;
		for (; start >= 0; start--) {
			if (toks[start].rawText === ')') { depth++; }
			if (toks[start].rawText === '(') { depth--; if (depth === 0) { break; } }
		}
		if (start < 0) { return undefined; }
		const beforeOpen = toks[start - 1];
		if (beforeOpen && (
			beforeOpen.kind === 'identifier'
			|| beforeOpen.kind === 'bracketedIdentifier'
			|| beforeOpen.rawText === ')'
			|| beforeOpen.rawText === ']'
			|| '$%&!#@^'.includes(beforeOpen.rawText)
			|| (beforeOpen.kind === 'keyword' && !GROUPING_PREFIX_KEYWORDS.has(tokenText(beforeOpen)))
		)) {
			return undefined;
		}
		return numericLiteralGroupValue(toks.slice(start + 1, end));
	}
	return numericLiteralGroupValue([toks[end]]);
}

const GROUPING_PREFIX_KEYWORDS: ReadonlySet<string> = new Set([
	'if', 'elseif', 'then', 'else', 'while', 'until', 'case', 'to', 'step',
	'and', 'or', 'xor', 'eqv', 'imp', 'not', 'mod', 'is', 'like', 'return',
	'print', 'debug',
]);

/** A numeric literal (optionally signed and parenthesized) right after `index`. */
function numericOperandAfter(toks: readonly VbaToken[], index: number): number | undefined {
	let start = index + 1;
	if (toks[start]?.rawText === '(') {
		const close = matchParenFrom(toks, start);
		if (close < 0) { return undefined; }
		return numericLiteralGroupValue(toks.slice(start + 1, close));
	}
	const group: VbaToken[] = [];
	if (toks[start]?.rawText === '-' || toks[start]?.rawText === '+') {
		group.push(toks[start]);
		start++;
	}
	if (toks[start]) { group.push(toks[start]); }
	return numericLiteralGroupValue(group);
}

/** The value of `[sign] literal`, or of `a / b` with literal operands. */
export function numericLiteralGroupValue(group: readonly VbaToken[]): number | undefined {
	const toks = group.filter((tok) => tok.kind !== 'comment');
	const literal = (tok: VbaToken | undefined): number | undefined => {
		if (!tok) { return undefined; }
		if (tok.kind === 'integerLiteral') { return parseVbaIntegerLiteral(tok.rawText); }
		if (tok.kind === 'floatLiteral') {
			const value = Number(tok.rawText.replace(/[!#@]$/, ''));
			return Number.isFinite(value) ? value : undefined;
		}
		return undefined;
	};
	let sign = 1;
	let rest = toks;
	if (rest[0]?.rawText === '-' || rest[0]?.rawText === '+') {
		sign = rest[0].rawText === '-' ? -1 : 1;
		rest = rest.slice(1);
	}
	if (rest.length === 1) {
		const value = literal(rest[0]);
		return value === undefined ? undefined : sign * value;
	}
	if (rest.length === 3 && rest[1].rawText === '/') {
		const a = literal(rest[0]);
		const b = literal(rest[2]);
		return a === undefined || b === undefined || b === 0 ? undefined : sign * (a / b);
	}
	return undefined;
}

/**
 * The string Like matches at `likeIndex`: a string literal, or a local the
 * procedure makes plain, standing alone on its left.
 */
function likeSubject(toks: readonly VbaToken[], likeIndex: number, knownStrings: ReadonlyMap<string, string>): string | undefined {
	const operand = toks[likeIndex - 1];
	const before = toks[likeIndex - 2];
	const alone = before === undefined || before.rawText === '(' || before.rawText === ',' || before.rawText === '='
		|| ['if', 'elseif', 'while', 'until', 'and', 'or', 'not', 'then'].includes(tokenText(before));
	if (!operand || !alone) {
		return undefined;
	}
	if (operand.kind === 'stringLiteral') {
		return stringLiteralValue(operand.rawText);
	}
	const name = tokenName(operand)?.toLowerCase();
	return name ? knownStrings.get(name) : undefined;
}

/**
 * Whether matching `subject` against `pattern` reaches a malformed character
 * list with a character left to compare, which is when Like raises 93
 * (issue #193, measured in Excel 16.0): "xy" Like "?[" raises, "x" Like "?["
 * is False, and so is "zb" Like "a[z-a]", which fails at the "a". A `*`
 * with a character left reaches a bad list anywhere after it: "b" Like
 * "*[" raises (issue #336). A comparison Option Compare Text could
 * decide otherwise proves nothing.
 */
function likeReachesBadList(subject: string, pattern: string, compareText = false): boolean {
	let p = 0;
	for (let i = 0; i < pattern.length; i++) {
		const ch = pattern[i];
		let matches: (c: string) => boolean | undefined;
		if (ch === '[') {
			const close = pattern.indexOf(']', i + 1);
			const body = close < 0 ? undefined : pattern.slice(i + 1, close);
			if (body === undefined || invalidLikePattern(`[${body}]`, compareText)) {
				return p < subject.length;
			}
			const negated = body.startsWith('!');
			const list = negated ? body.slice(1) : body;
			matches = (c) => {
				const exact = charListHas(list, c);
				const folded = charListHas(list.toLowerCase(), c.toLowerCase()) || charListHas(list.toUpperCase(), c.toUpperCase());
				if (exact !== folded) {
					return undefined;
				}
				return negated ? !exact : exact;
			};
			i = close;
		} else if (ch === '*') {
			// A `*` with a character left reaches a bad list anywhere after
			// it: "b" Like "*[" and "b" Like "*[a][" raise (issue #336).
			return p < subject.length && invalidLikePattern(pattern.slice(i + 1), compareText) !== undefined;
		} else if (ch === '?') {
			matches = () => true;
		} else if (ch === '#') {
			matches = (c) => c >= '0' && c <= '9';
		} else {
			matches = (c) => (c === ch ? true : c.toLowerCase() === ch.toLowerCase() ? undefined : false);
		}
		if (p >= subject.length) {
			return false;
		}
		const verdict = matches(subject[p]);
		if (verdict !== true) {
			return false;
		}
		p++;
	}
	return false;
}

/** Whether a character list's body, ranges included, holds `c`. */
function charListHas(list: string, c: string): boolean {
	for (let k = 0; k < list.length; k++) {
		if (list[k + 1] === '-' && k + 2 < list.length) {
			if (c >= list[k] && c <= list[k + 2]) {
				return true;
			}
			k += 2;
		} else if (list[k] === c) {
			return true;
		}
	}
	return false;
}

/** Why a Like pattern raises error 93, or undefined when it is well formed. */
function invalidLikePattern(pattern: string, compareText = false): string | undefined {
	for (let i = 0; i < pattern.length; i++) {
		if (pattern[i] !== '[') {
			continue;
		}
		const close = pattern.indexOf(']', i + 1);
		if (close < 0) {
			return t('vba.phrase.runtimeValuesStatements.likeUnclosedCharList');
		}
		let body = pattern.slice(i + 1, close);
		if (body.startsWith('!')) {
			body = body.slice(1);
		}
		for (let k = 1; k + 1 < body.length; k++) {
			if (body[k] === '-') {
				const lo = body[k - 1];
				const hi = body[k + 1];
				const reversed = compareText
					? lo.toLowerCase() > hi.toLowerCase()
					: lo > hi;
				if (reversed) {
					return t('vba.phrase.runtimeValuesStatements.likeReversedRange', { lo, hi });
				}
				k += 2;
			}
		}
		i = close;
	}
	return undefined;
}

export function isDeclarationLikeStatement(toks: readonly VbaToken[]): boolean {
	const first = tokenText(toks[0]);
	switch (first) {
		case 'dim':
		case 'static':
		case 'const':
		case 'private':
		case 'public':
		case 'friend':
		case 'declare':
		case 'sub':
		case 'function':
		case 'property':
		case 'type':
		case 'enum':
			return true;
		default:
			return false;
	}
}
