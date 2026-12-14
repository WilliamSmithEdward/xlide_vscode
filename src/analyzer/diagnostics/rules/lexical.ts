// Rule family: lexical source-shape rules (audit #0).
//
// Extracted verbatim from analyzeModule.ts: unterminated string literals and
// invalid line continuations.

import { tokenizeCached } from '../../lexer/tokenize';
import type { PushFn } from '../analysisContext';

/** Counts double-quote characters; an odd count means the string is unterminated. */
function countQuotes(text: string): number {
	let n = 0;
	for (const ch of text) {
		if (ch === '"') {
			n++;
		}
	}
	return n;
}

/** A blank, an underscore and nothing but blanks after it: what the VBE reads as a line continuation. */
const CONTINUATION_AT_END = /[ \t]_[ \t]*$/;

/**
 * Rule: a string left open at the end of its line, when that line ends like
 * a line continuation. The VBE closes any other open string at the end of
 * its line, so `Main = "abc` compiles and gives "abc" (issue #681, measured
 * in Excel 16.0); one that swallowed a needed `)` is unbalanced-parens. But
 * `Main = "abc _` is a Syntax error, and so is `"abc _ `, while `"abc_`,
 * `"abc __` and `"a _b` compile.
 */
export function checkUnterminatedStrings(source: string, push: PushFn): void {
	const toks = tokenizeCached(source);
	let previous: (typeof toks)[number] | undefined;
	for (const tok of toks) {
		if (tok.kind === 'stringLiteral' && countQuotes(tok.rawText) % 2 === 1) {
			// One that opens a statement stands alone once closed, `"` or `"abc`
			// on a line of its own, after `:` or a label, or after Then: no
			// statement (issue #740, measured in Excel 16.0).
			const opensStatement = previous === undefined || previous.kind === 'newline' || previous.rawText === ':'
				|| (previous.kind === 'keyword' && ['then', 'else'].includes(previous.rawText.toLowerCase()));
			if (CONTINUATION_AT_END.test(tok.rawText)) {
				push(
					'unterminatedString',
					"Unterminated string literal: its line ends with ' _', which the VBE reads as a line continuation. This is a VBE compile error: Syntax error.",
					{ start: tok.start, end: tok.end },
				);
			} else if (opensStatement) {
				push(
					'unterminatedString',
					'Unterminated string literal: closed at the end of its line, it stands alone where a statement goes. This is a VBE compile error: Syntax error.',
					{ start: tok.start, end: tok.end },
				);
			}
		}
		if (tok.kind !== 'comment') {
			previous = tok;
		}
	}
}

/**
 * Rule: VBA line-continuation trivia is strictly `1*WSC "_" line-terminator`.
 * A likely continuation underscore with trailing text/comment, or without the
 * required whitespace before it, is a settled compile-time syntax error.
 */
export function checkInvalidLineContinuations(source: string, push: PushFn): void {
	let lineStart = 0;
	let inContinuedComment = false;
	while (lineStart < source.length) {
		let lineEnd = lineStart;
		while (lineEnd < source.length && source[lineEnd] !== '\r' && source[lineEnd] !== '\n') {
			lineEnd++;
		}
		if (inContinuedComment) {
			inContinuedComment = lineEndsWithContinuation(source, lineStart, lineEnd);
		} else {
			const commentStart = physicalLineCommentStart(source, lineStart, lineEnd);
			checkInvalidLineContinuationOnLine(source, lineStart, lineEnd, commentStart, push);
			inContinuedComment = commentStart !== undefined && lineEndsWithContinuation(source, commentStart, lineEnd);
		}
		if (lineEnd >= source.length) {
			break;
		}
		lineStart = source[lineEnd] === '\r' && source[lineEnd + 1] === '\n'
			? lineEnd + 2
			: lineEnd + 1;
	}
}

function lineEndsWithContinuation(source: string, start: number, lineEnd: number): boolean {
	const last = lastNonWscOffset(source, start, lineEnd);
	return last !== undefined && source[last] === '_' && last > start && isVbaWsc(source[last - 1]);
}

function checkInvalidLineContinuationOnLine(
	source: string,
	lineStart: number,
	lineEnd: number,
	foundCommentStart: number | undefined,
	push: PushFn,
): void {
	const commentStart = foundCommentStart ?? lineEnd;
	const codeLast = lastNonWscOffset(source, lineStart, commentStart);
	if (codeLast === undefined) {
		return;
	}
	const visibleLineEnd = lastNonWscOffset(source, lineStart, lineEnd);
	const spanEnd = visibleLineEnd === undefined ? lineEnd : visibleLineEnd + 1;

	for (const underscore of underscoresOutsideStrings(source, lineStart, commentStart)) {
		const prev = source[underscore - 1];
		const next = source[underscore + 1];
		const prevIsWsc = underscore > lineStart && isVbaWsc(prev);
		const nextStartsIdentifier = next !== undefined && isIdentifierPartChar(next);
		const hasTrailingText = firstNonWscOffset(source, underscore + 1, lineEnd) !== undefined;

		if (prevIsWsc && hasTrailingText && !nextStartsIdentifier) {
			push(
				'invalidLineContinuation',
				"Line continuation '_' must be the final non-whitespace character on the physical line.",
				{ start: underscore, end: Math.max(underscore + 1, spanEnd) },
			);
			return;
		}

		if (
			underscore === codeLast &&
			lineEnd < source.length &&
			!prevIsWsc &&
			!isIdentifierPartChar(prev)
		) {
			push(
				'invalidLineContinuation',
				"Line continuation '_' must be preceded by whitespace.",
				{ start: underscore, end: underscore + 1 },
			);
			return;
		}
	}
}

function physicalLineCommentStart(
	source: string,
	lineStart: number,
	lineEnd: number,
): number | undefined {
	let inString = false;
	let statementStart = true;
	for (let i = lineStart; i < lineEnd; i++) {
		const ch = source[i];
		if (inString) {
			if (ch === '"') {
				if (source[i + 1] === '"') {
					i++;
				} else {
					inString = false;
				}
			}
			continue;
		}
		if (ch === '"') {
			inString = true;
			statementStart = false;
			continue;
		}
		if (ch === "'") {
			return i;
		}
		if (isVbaWsc(ch)) {
			continue;
		}
		if (ch === ':') {
			statementStart = true;
			continue;
		}
		if (statementStart && ch >= '0' && ch <= '9') {
			// A leading line number (`10 Rem ...`) still leaves `Rem` at statement start.
			while (i + 1 < lineEnd && source[i + 1] >= '0' && source[i + 1] <= '9') {
				i++;
			}
			continue;
		}
		if (statementStart && startsRemComment(source, i, lineEnd)) {
			return i;
		}
		if (
			(ch === 'e' || ch === 'E')
			&& (i === lineStart || !isIdentifierPartChar(source[i - 1]))
			&& source.slice(i, i + 4).toLowerCase() === 'else'
			&& (i + 4 >= lineEnd || !isIdentifierPartChar(source[i + 4]))
		) {
			statementStart = true;
			i += 3;
			continue;
		}
		statementStart = false;
	}
	return undefined;
}

function underscoresOutsideStrings(
	source: string,
	start: number,
	end: number,
): number[] {
	const offsets: number[] = [];
	let inString = false;
	let inBracket = false;
	for (let i = start; i < end; i++) {
		const ch = source[i];
		if (inString) {
			if (ch === '"') {
				if (source[i + 1] === '"') {
					i++;
				} else {
					inString = false;
				}
			}
			continue;
		}
		if (inBracket) {
			if (ch === ']') {
				inBracket = false;
			}
			continue;
		}
		if (ch === '"') {
			inString = true;
			continue;
		}
		if (ch === '[') {
			inBracket = true;
			continue;
		}
		if (ch === '_') {
			offsets.push(i);
		}
	}
	return offsets;
}

function startsRemComment(source: string, offset: number, end: number): boolean {
	return offset + 3 <= end &&
		source.slice(offset, offset + 3).toLowerCase() === 'rem' &&
		!isIdentifierPartChar(source[offset + 3]);
}

function firstNonWscOffset(
	source: string,
	start: number,
	end: number,
): number | undefined {
	for (let i = start; i < end; i++) {
		if (!isVbaWsc(source[i])) {
			return i;
		}
	}
	return undefined;
}

function lastNonWscOffset(
	source: string,
	start: number,
	end: number,
): number | undefined {
	for (let i = end - 1; i >= start; i--) {
		if (!isVbaWsc(source[i])) {
			return i;
		}
	}
	return undefined;
}

function isVbaWsc(ch: string | undefined): boolean {
	return ch === '\t' || ch === '\u0019' || ch === ' ' || ch === '\u3000';
}

function isIdentifierPartChar(ch: string | undefined): boolean {
	return ch !== undefined && /[\p{L}\p{N}_]/u.test(ch);
}
