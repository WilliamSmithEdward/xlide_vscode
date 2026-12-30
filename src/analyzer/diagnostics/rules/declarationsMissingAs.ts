// Missing or non-type-name `As` clauses on declarations, parameters, Type fields,
// procedure/Declare return types, and ReDim targets (issue #1947).

import { t } from '../../i18n';
import type { VbaToken } from '../../lexer/tokenKinds';
import { parseFixedLengthStringType } from '../../parser/fixedLengthString';
import type { DeclareNode, ProcedureNode, Span } from '../../parser/nodes';
import {
	blockHeaderLineSpan,
	matchParenFrom,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenText,
} from '../walker';
import { splitTopLevelTokenGroups } from './arraysTokens';
import { consumeDeclarationTypeName, isDeclarationTypeNameToken } from './declarationsPlacement';

export interface MissingAsTypeHit {
	span: Span;
	message: string;
}

function findTopLevelAsIndex(toks: readonly VbaToken[], start = 0): number {
	let depth = 0;
	for (let i = start; i < toks.length; i++) {
		const raw = toks[i].rawText;
		if (raw === '(') {
			depth++;
			continue;
		}
		if (raw === ')' && depth > 0) {
			depth--;
			continue;
		}
		if (depth !== 0) {
			continue;
		}
		if (raw === '=' || toks[i].kind === 'colon') {
			return -1;
		}
		if (tokenText(toks[i]) === 'as' && toks[i - 1]?.rawText !== '.' && toks[i - 1]?.rawText !== '!') {
			return i;
		}
	}
	return -1;
}

export function incompleteQualifiedTypeAt(
	toks: readonly VbaToken[],
	typeStart: number,
	offset: number,
	error: string,
): MissingAsTypeHit | undefined {
	if (!isDeclarationTypeNameToken(toks[typeStart])) {
		return undefined;
	}
	for (let i = typeStart + 1; toks[i]?.rawText === '.'; i += 2) {
		const next = toks[i + 1];
		if (!next || next.kind === 'colon') {
			return {
				span: { start: offset + toks[i].start, end: offset + toks[i].end },
				message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
					why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: toks[i].rawText }),
					error,
				}),
			};
		}
		if (!isDeclarationTypeNameToken(next)) {
			return {
				span: { start: offset + next.start, end: offset + next.end },
				message: t('vba.diag.declarations.unexpectedAfterThisIsAVbe', {
					junk: next.rawText,
					name: toks[i].rawText,
					why: t('vba.phrase.declarationsTypes.asNeedsTypeName'),
					arg: error,
				}),
			};
		}
	}
	return undefined;
}

function missingAsTypeAt(
	toks: readonly VbaToken[],
	asIndex: number,
	offset: number,
	allowNew: boolean,
	options: { skipTrailingDot?: boolean; trailingDotError?: string } = {},
): MissingAsTypeHit | undefined {
	const asTok = toks[asIndex];
	if (!asTok || tokenText(asTok) !== 'as') {
		return undefined;
	}
	const afterAs = toks[asIndex + 1];
	if (!afterAs || afterAs.kind === 'colon') {
		return {
			span: { start: offset + asTok.start, end: offset + asTok.end },
			message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: asTok.rawText }),
				error: allowNew
					? t('vba.phrase.declarationsTypes.expectedNewOrTypeName')
					: t('vba.vbeError.expectedTypeName'),
			}),
		};
	}
	const trailingDotError = options.trailingDotError ?? t('vba.phrase.malformedLines.expectedIdentifier');
	if (tokenText(afterAs) === 'new') {
		const afterNew = toks[asIndex + 2];
		if (!afterNew || afterNew.kind === 'colon') {
			return {
				span: { start: offset + afterAs.start, end: offset + afterAs.end },
				message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
					why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: afterAs.rawText }),
					error: t('vba.vbeError.expectedTypeName'),
				}),
			};
		}
		if (!isDeclarationTypeNameToken(afterNew)) {
			return {
				span: { start: offset + afterNew.start, end: offset + afterNew.end },
				message: t('vba.diag.declarations.unexpectedAfterThisIsAVbe', {
					junk: afterNew.rawText,
					name: afterAs.rawText,
					why: t('vba.phrase.declarationsTypes.asNeedsTypeName'),
					arg: afterNew.rawText === '('
						? t('vba.vbeError.syntaxError')
						: t('vba.vbeError.expectedTypeName'),
				}),
			};
		}
		return options.skipTrailingDot
			? undefined
			: incompleteQualifiedTypeAt(toks, asIndex + 2, offset, trailingDotError);
	}
	if (!isDeclarationTypeNameToken(afterAs)) {
		return {
			span: { start: offset + afterAs.start, end: offset + afterAs.end },
			message: t('vba.diag.declarations.unexpectedAfterThisIsAVbe', {
				junk: afterAs.rawText,
				name: asTok.rawText,
				why: t('vba.phrase.declarationsTypes.asNeedsTypeName'),
				arg: afterAs.rawText === '('
					? t('vba.vbeError.syntaxError')
					: allowNew
						? t('vba.phrase.declarationsTypes.expectedNewOrTypeName')
						: t('vba.vbeError.expectedTypeName'),
			}),
		};
	}
	return options.skipTrailingDot
		? undefined
		: incompleteQualifiedTypeAt(toks, asIndex + 1, offset, trailingDotError);
}

function unexpectedTokenAfterReturnTypeAt(
	toks: readonly VbaToken[],
	asIndex: number,
	offset: number,
	skipFixedLengthString: boolean,
): MissingAsTypeHit | undefined {
	const typeStart = asIndex + 1;
	let afterType = consumeDeclarationTypeName(toks as VbaToken[], typeStart);
	if (afterType === typeStart) {
		return undefined;
	}
	// Array return types (`Function F() As Long()`, `Property Get P() As Long()`,
	// `Declare Function D Lib "k" () As Long()`) compile in all four hosts.
	if (toks[afterType]?.rawText === '(' && toks[afterType + 1]?.rawText === ')') {
		afterType += 2;
	}
	// `Function F() As String * 3` is reported by fixedLengthStringResult.
	if (skipFixedLengthString && tokenText(toks[typeStart]) === 'string' && toks[afterType]?.rawText === '*') {
		return undefined;
	}
	const trailing = toks[afterType];
	if (!trailing || trailing.kind === 'colon') {
		return undefined;
	}
	return {
		span: { start: offset + trailing.start, end: offset + trailing.end },
		message: t('vba.diag.declarations.unexpectedTokenAfterACompleteDeclaration', { hit: trailing.rawText }),
	};
}

export function missingAsTypeInSpan(
	source: string,
	span: Span,
	allowNew: boolean,
): MissingAsTypeHit | undefined {
	const toks = statementTokens(source, span);
	const asIndex = findTopLevelAsIndex(toks);
	return asIndex < 0 ? undefined : missingAsTypeAt(toks, asIndex, span.start, allowNew);
}

export function missingProcedureReturnAsType(
	source: string,
	member: ProcedureNode,
): MissingAsTypeHit | undefined {
	if ((member.procKind !== 'Function' && member.procKind !== 'PropertyGet') || !member.nameSpan) {
		return undefined;
	}
	const header = blockHeaderLineSpan(source, member.span);
	const toks = statementTokens(source, header);
	let i = toks.findIndex((tok) => header.start + tok.start === member.nameSpan!.start);
	if (i < 0) {
		return undefined;
	}
	i += 1;
	if (toks[i] && member.typeSuffixSpan && header.start + toks[i].start === member.typeSuffixSpan.start) {
		i += 1;
	}
	if (toks[i]?.rawText === '(') {
		const close = matchParenFrom(toks, i);
		if (close < 0) {
			return undefined;
		}
		i = close + 1;
	}
	if (tokenText(toks[i]) !== 'as') {
		return undefined;
	}
	return missingAsTypeAt(toks, i, header.start, false)
		?? unexpectedTokenAfterReturnTypeAt(toks, i, header.start, true);
}

export function missingDeclareReturnAsType(
	source: string,
	member: DeclareNode,
): MissingAsTypeHit | undefined {
	if (!member.isFunction || !member.nameSpan) {
		return undefined;
	}
	const toks = statementTokens(source, member.span);
	const nameIdx = toks.findIndex((tok) => member.span.start + tok.start === member.nameSpan!.start);
	if (nameIdx < 0) {
		return undefined;
	}
	const lparen = toks.findIndex((tok, idx) => idx > nameIdx && tok.rawText === '(');
	if (lparen >= 0) {
		const close = matchParenFrom(toks, lparen);
		if (close < 0) {
			return undefined;
		}
		if (tokenText(toks[close + 1]) !== 'as') {
			return undefined;
		}
		return missingAsTypeAt(toks, close + 1, member.span.start, false)
			?? unexpectedTokenAfterReturnTypeAt(toks, close + 1, member.span.start, false);
	}
	const asIndex = findTopLevelAsIndex(toks, nameIdx + 1);
	if (asIndex < 0) {
		return undefined;
	}
	return missingAsTypeAt(toks, asIndex, member.span.start, false)
		?? unexpectedTokenAfterReturnTypeAt(toks, asIndex, member.span.start, false);
}

export function missingRedimAsTypes(source: string, span: Span): MissingAsTypeHit[] {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'redim') {
		return [];
	}
	const start = tokenText(toks[1]) === 'preserve' ? 2 : 1;
	const hits: MissingAsTypeHit[] = [];
	for (const group of splitTopLevelTokenGroups(toks.slice(start), ',')) {
		const asIndex = findTopLevelAsIndex(group);
		if (asIndex < 0) {
			continue;
		}
		// Leave trailing dot in `ReDim x(1) As VBA.` to incompleteMemberAccess so it is reported once.
		const hit = missingAsTypeAt(group, asIndex, span.start, true, { skipTrailingDot: true });
		if (hit) {
			hits.push(hit);
			continue;
		}
		let typeStart = asIndex + 1;
		if (tokenText(group[typeStart]) === 'new') {
			typeStart++;
		}
		let afterType = consumeDeclarationTypeName(group, typeStart);
		if (afterType === typeStart) {
			continue;
		}
		const fixed = parseFixedLengthStringType(group, typeStart);
		if (fixed && fixed.endIndex > afterType) {
			afterType = fixed.endIndex;
		}
		const trailing = group[afterType];
		if (trailing && trailing.kind !== 'colon') {
			hits.push({
				span: { start: span.start + trailing.start, end: span.start + trailing.end },
				message: t('vba.diag.declarations.unexpectedTokenAfterACompleteDeclaration', { hit: trailing.rawText }),
			});
		}
	}
	return hits;
}
