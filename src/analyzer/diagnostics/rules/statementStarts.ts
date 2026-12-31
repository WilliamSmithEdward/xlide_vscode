// Invalid statement-start detection for procedure bodies and module-level lines
// (issue #1949, measured across Excel, Word, PowerPoint, and Access 16.0).
//
// In VBA a statement inside a procedure cannot start with a closed string,
// float, or date literal, a value-only keyword (True, False, Null, Nothing,
// Empty), a leading operator other than With-block '!', a word operator
// (And/Or/Xor/Eqv/Imp/Mod/Like/Is/Not), or a leading comma. An integer literal
// is valid ONLY as a physical-line-start line number (decimal, hex, octal, or
// integer-suffixed) or as the sole implicit-GoTo target of a single-line If
// branch (e.g. `If True Then 10 Else 20`).

import { isDecimalLineNumber, relationalOperatorAt, startsPhysicalLine } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { Span } from '../../parser/nodes';
import { absoluteSpan, statementTokens, statementTokensAfterLeadingLabel, tokenText } from '../walker';
import { isNonUnaryBinaryOperator } from './expressions';

const VALUE_ONLY_KEYWORDS: ReadonlySet<string> = new Set([
	'true', 'false', 'null', 'nothing', 'empty',
]);

const INVALID_START_KEYWORDS: ReadonlySet<string> = new Set([
	...VALUE_ONLY_KEYWORDS,
	'and', 'or', 'xor', 'eqv', 'imp', 'mod', 'like', 'is', 'not',
]);

function hasOddQuoteCount(text: string): boolean {
	let quotes = 0;
	for (const ch of text) {
		if (ch === '"') {
			quotes++;
		}
	}
	return quotes % 2 === 1;
}

function isPrecededByLineContinuation(source: string, offset: number): boolean {
	return offset > 0 && /[ \t]_[ \t]*\r?\n$/.test(source.slice(Math.max(0, offset - 64), offset));
}

/**
 * Returns the offending leading token when a procedure-body statement (or
 * single-line If branch) opens with a token that cannot start a VBA statement,
 * skipping shapes already owned by dedicated rules (unterminated-string,
 * invalid-assignment-target, invalid-line-number, reserved-label,
 * invalid-expression-syntax, stray-character, unbalanced-parens, and leading `(`).
 */
export function invalidStatementStart(
	source: string,
	span: Span,
	opts: { isIfBranch: boolean },
): { token: VbaToken; span: Span } | undefined {
	const all = statementTokens(source, span);
	if (all.length === 0) {
		return undefined;
	}
	let idx = 0;
	let afterLineNumber = false;
	let afterElse = false;
	if (!opts.isIfBranch) {
		if (all[0].kind === 'integerLiteral' && startsPhysicalLine(source, span.start)) {
			// `1 = 2` is owned by invalid-assignment-target.
			if (all[1]?.rawText === '=') {
				return undefined;
			}
			// Bare line number at physical line start (`10`, `&HFF`, `&O7`, `123&`, `123%`).
			if (all.length === 1) {
				return undefined;
			}
			idx = 1;
			afterLineNumber = true;
		} else if (all[0].kind === 'keyword' && tokenText(all[0]) === 'else' && all.length > 1) {
			idx = 1;
			afterElse = true;
		} else if (
			all.length > 2
			&& (all[0].kind === 'identifier' || all[0].kind === 'keyword')
			&& all[1].rawText === ':'
		) {
			idx = 2;
		}
	}
	const toks = idx > 0 ? all.slice(idx) : all;
	const head = toks[0];
	if (!head) {
		return undefined;
	}
	const hit = () => ({ token: head, span: absoluteSpan(span, head) });

	switch (head.kind) {
		case 'stringLiteral':
			if (!opts.isIfBranch && idx === 0 && toks[1]?.rawText === '=') {
				return undefined;
			}
			if (idx === 0 && hasOddQuoteCount(head.rawText)) {
				return undefined;
			}
			return hit();

		case 'floatLiteral':
			if (!opts.isIfBranch && idx === 0 && toks[1]?.rawText === '=') {
				return undefined;
			}
			return hit();

		case 'dateLiteral':
			return hit();

		case 'integerLiteral':
			if (opts.isIfBranch || afterElse) {
				// `If True Then 10 Else 20` / `If True Then &HFF`: implicit GoTo.
				return toks.length === 1 ? undefined : hit();
			}
			if (idx === 0 && toks[1]?.rawText === '=') {
				return undefined;
			}
			// Decimal line number not at physical line start (`Beep: 123`, `Lbl: 123`)
			// is already reported by checkLineNumberRange.
			if (idx === 0 && isDecimalLineNumber(head)) {
				return undefined;
			}
			return hit();

		case 'operator': {
			if (head.rawText === '!' || head.rawText === '?') {
				return undefined;
			}
			// `-10 Beep` is already reported by checkLineNumberRange.
			if (
				head.rawText === '-' && idx === 0 && !opts.isIfBranch
				&& toks[1]?.kind === 'integerLiteral' && /^\d+$/.test(toks[1].rawText)
				&& (toks[2]?.kind === 'identifier' || toks[2]?.kind === 'keyword')
			) {
				return undefined;
			}
			if (isNonUnaryBinaryOperator(head)) {
				const opLen = relationalOperatorAt(toks, 0)?.length ?? 1;
				if (opLen === toks.length || isNonUnaryBinaryOperator(toks[opLen])) {
					return undefined;
				}
				if ((opts.isIfBranch || afterElse) && (head.rawText !== ':=' || toks.length === 1)) {
					return undefined;
				}
			}
			return hit();
		}

		case 'punctuation':
			if (head.rawText === ',') {
				return hit();
			}
			if (head.rawText === '(' && (afterElse || (afterLineNumber && !isDecimalLineNumber(all[0])))) {
				return hit();
			}
			return undefined;

		case 'keyword': {
			const word = tokenText(head);
			if (!INVALID_START_KEYWORDS.has(word)) {
				return undefined;
			}
			// `True:` / `True: Beep` at physical line start is owned by checkReservedLabels.
			if (
				!opts.isIfBranch && idx === 0 && toks.length === 1
				&& startsPhysicalLine(source, span.start)
				&& !isPrecededByLineContinuation(source, span.start)
				&& /^[ \t]*:(?!=)/.test(source.slice(span.end, span.end + 16))
			) {
				return undefined;
			}
			if (word === 'not' && toks.length === 1) {
				return undefined;
			}
			if (isNonUnaryBinaryOperator(head)) {
				if (toks.length === 1 || isNonUnaryBinaryOperator(toks[1])) {
					return undefined;
				}
				if (opts.isIfBranch || afterElse) {
					return undefined;
				}
			}
			return hit();
		}

		default:
			return undefined;
	}
}

/**
 * Classifies a module-level statement whose leading token cannot start any VBA
 * statement (so the VBE reports "Expected: line number or label or statement or
 * end of statement" above procedures and "Syntax error" after a procedure,
 * rather than "Invalid outside procedure"). Integer literals (`10`, `&HFF`) are
 * deliberately excluded because the VBE reports them as "Invalid outside
 * procedure".
 */
export function moduleLevelInvalidStatementStart(
	source: string,
	span: Span,
): { kind: 'invalid'; token: VbaToken; span: Span } | { kind: 'alreadyOwned' } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const first = toks[0];
	if (!first) {
		return undefined;
	}
	const invalid = () => ({ kind: 'invalid' as const, token: first, span: absoluteSpan(span, first) });

	switch (first.kind) {
		case 'stringLiteral':
			return hasOddQuoteCount(first.rawText) ? { kind: 'alreadyOwned' } : invalid();
		case 'floatLiteral':
		case 'dateLiteral':
			return invalid();
		case 'punctuation':
			if (first.rawText === '(' || first.rawText === ',') {
				return invalid();
			}
			if (first.rawText === ';' || first.rawText === ')') {
				return { kind: 'alreadyOwned' };
			}
			return undefined;
		case 'operator':
			return first.rawText === '!' ? undefined : invalid();
		case 'keyword':
			return INVALID_START_KEYWORDS.has(tokenText(first)) ? invalid() : undefined;
		default:
			return undefined;
	}
}
