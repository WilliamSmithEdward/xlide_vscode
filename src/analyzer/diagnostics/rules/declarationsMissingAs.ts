// Missing or non-type-name `As` clauses on declarations, parameters, Type fields,
// procedure/Declare return types, and ReDim targets (issue #1947).

import { t } from '../../i18n';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { DeclareNode, ProcedureNode, Span } from '../../parser/nodes';
import {
	blockHeaderLineSpan,
	matchParenFrom,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenText,
} from '../walker';
import { splitTopLevelTokenGroups } from './arraysTokens';
import { isDeclarationTypeNameToken } from './declarationsPlacement';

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

function missingAsTypeAt(
	toks: readonly VbaToken[],
	asIndex: number,
	offset: number,
	allowNew: boolean,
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
		return undefined;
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
	return undefined;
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
	return tokenText(toks[i]) === 'as' ? missingAsTypeAt(toks, i, header.start, false) : undefined;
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
		return tokenText(toks[close + 1]) === 'as'
			? missingAsTypeAt(toks, close + 1, member.span.start, false)
			: undefined;
	}
	const asIndex = findTopLevelAsIndex(toks, nameIdx + 1);
	return asIndex < 0 ? undefined : missingAsTypeAt(toks, asIndex, member.span.start, false);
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
		const hit = missingAsTypeAt(group, asIndex, span.start, true);
		if (hit) {
			hits.push(hit);
		}
	}
	return hits;
}
