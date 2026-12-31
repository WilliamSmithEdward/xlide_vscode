// Missing or non-type-name `As` clauses on declarations, parameters, Type fields,
// procedure/Declare return types, and ReDim targets (issue #1947).

import { t } from '../../i18n';
import { VBA_PARAMETER_MODIFIERS } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import { parseFixedLengthStringType } from '../../parser/fixedLengthString';
import type { DeclareNode, EnumNode, EventNode, ProcedureNode, Span, TypeNode, VariableGroupNode } from '../../parser/nodes';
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

export function unexpectedAfterHeaderHit(tok: VbaToken, offset: number): MissingAsTypeHit {
	return {
		span: { start: offset + tok.start, end: offset + tok.end },
		message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
			why: t('vba.phrase.declarationsTypes.unexpectedAfterHeader', { token: tok.rawText }),
			error: t('vba.vbeError.expectedEndOfStatement'),
		}),
	};
}

function emptyCommaSlotHit(
	toks: readonly VbaToken[],
	from: number,
	to: number,
	offset: number,
	error: string,
): MissingAsTypeHit | undefined {
	let depth = 0;
	let slotHasToken = false;
	let lastComma: VbaToken | undefined;
	for (let i = from; i < to; i++) {
		const tok = toks[i];
		if (depth === 0 && tok.kind === 'colon') {
			break;
		}
		if (tok.rawText === '(') {
			depth++;
			slotHasToken = true;
			continue;
		}
		if (tok.rawText === ')' && depth > 0) {
			depth--;
			slotHasToken = true;
			continue;
		}
		if (depth === 0 && tok.rawText === ',') {
			if (!slotHasToken) {
				return {
					span: { start: offset + tok.start, end: offset + tok.end },
					message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
						why: t('vba.phrase.expressionsSyntax.hasNothingBeforeIt', { token: tok.rawText }),
						error,
					}),
				};
			}
			slotHasToken = false;
			lastComma = tok;
			continue;
		}
		slotHasToken = true;
	}
	if (lastComma && !slotHasToken) {
		return {
			span: { start: offset + lastComma.start, end: offset + lastComma.end },
			message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: lastComma.rawText }),
				error,
			}),
		};
	}
	return undefined;
}

const DECLARATION_LEAD_WORDS: ReadonlySet<string> = new Set([
	'dim', 'private', 'public', 'global', 'static', 'const', 'withevents',
]);

export function emptyOrDanglingCommaDeclarationHit(
	source: string,
	group: VariableGroupNode,
	error: string,
): MissingAsTypeHit | undefined {
	const toks = statementTokens(source, group.span);
	let i = 0;
	while (i < toks.length && DECLARATION_LEAD_WORDS.has(tokenText(toks[i]))) {
		i++;
	}
	if (i === 0) {
		return undefined;
	}
	if (i >= toks.length || toks[i].kind === 'colon') {
		const head = toks[i - 1];
		return {
			span: { start: group.span.start + head.start, end: group.span.start + head.end },
			message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: head.rawText }),
				error,
			}),
		};
	}
	return emptyCommaSlotHit(toks, i, toks.length, group.span.start, error);
}

export function malformedDimBoundsHit(
	source: string,
	span: Span,
	error: string,
): MissingAsTypeHit | undefined {
	const toks = statementTokens(source, span);
	let i = tokenText(toks[0]) === 'withevents' ? 1 : 0;
	const name = toks[i];
	if (!name || !isDeclarationTypeNameToken(name)) {
		return undefined;
	}
	i++;
	if (toks[i] && toks[i].start === name.end && /^[$%&!#@^]$/.test(toks[i].rawText)) {
		i++;
	}
	if (toks[i]?.rawText !== '(') {
		return undefined;
	}
	const close = matchParenFrom(toks, i);
	if (close < 0 || close === i + 1) {
		return undefined;
	}
	const emptyComma = emptyCommaSlotHit(toks, i + 1, close, span.start, error);
	if (emptyComma) {
		return emptyComma;
	}
	for (const bound of splitTopLevelTokenGroups(toks.slice(i + 1, close), ',')) {
		if (bound[0]?.kind === 'keyword' && tokenText(bound[0]) === 'to') {
			return {
				span: { start: span.start + bound[0].start, end: span.start + bound[0].end },
				message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
					why: t('vba.phrase.expressionsSyntax.hasNothingBeforeIt', { token: bound[0].rawText }),
					error,
				}),
			};
		}
	}
	return undefined;
}

export function malformedParameterListHit(
	source: string,
	headerSpan: Span,
	nameSpan: Span | undefined,
	typeSuffixSpan: Span | undefined,
	searchOpenFromName = false,
): MissingAsTypeHit | undefined {
	if (!nameSpan) {
		return undefined;
	}
	const toks = statementTokens(source, headerSpan);
	const nameIdx = toks.findIndex((tok) => headerSpan.start + tok.start === nameSpan.start);
	if (nameIdx < 0) {
		return undefined;
	}
	let open = -1;
	if (searchOpenFromName) {
		open = toks.findIndex((tok, idx) => idx > nameIdx && tok.rawText === '(');
	} else {
		let next = nameIdx + 1;
		if (toks[next] && typeSuffixSpan && headerSpan.start + toks[next].start === typeSuffixSpan.start) {
			next++;
		}
		if (toks[next]?.rawText === '(') {
			open = next;
		}
	}
	if (open < 0) {
		return undefined;
	}
	const close = matchParenFrom(toks, open);
	if (close < 0 || close === open + 1) {
		return undefined;
	}
	const error = t('vba.phrase.malformedLines.expectedIdentifier');
	const emptyComma = emptyCommaSlotHit(toks, open + 1, close, headerSpan.start, error);
	if (emptyComma) {
		return emptyComma;
	}
	for (const slot of splitTopLevelTokenGroups(toks.slice(open + 1, close), ',')) {
		let k = 0;
		while (k < slot.length && VBA_PARAMETER_MODIFIERS.has(tokenText(slot[k]))) {
			k++;
		}
		if (k === 0) {
			continue;
		}
		const after = slot[k];
		if (!after || after.rawText === '=' || tokenText(after) === 'as') {
			const lastMod = slot[k - 1];
			// `Sub A(ParamArray)` is already owned by invalid-paramarray-use.
			if (tokenText(lastMod) === 'paramarray') {
				continue;
			}
			return {
				span: { start: headerSpan.start + lastMod.start, end: headerSpan.start + lastMod.end },
				message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
					why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: lastMod.rawText }),
					error,
				}),
			};
		}
	}
	return undefined;
}

export function unexpectedBlockHeaderToken(
	source: string,
	member: TypeNode | EnumNode,
): MissingAsTypeHit | undefined {
	if (!member.nameSpan) {
		return undefined;
	}
	const header = blockHeaderLineSpan(source, member.span);
	const toks = statementTokens(source, header);
	const nameIdx = toks.findIndex((tok) => header.start + tok.start === member.nameSpan!.start);
	if (nameIdx < 0) {
		return undefined;
	}
	const next = toks[nameIdx + 1];
	if (!next || next.kind === 'colon' || next.start === toks[nameIdx].end) {
		return undefined;
	}
	return unexpectedAfterHeaderHit(next, header.start);
}

export function unexpectedEventHeaderToken(
	source: string,
	member: EventNode,
): MissingAsTypeHit | undefined {
	if (!member.nameSpan) {
		return undefined;
	}
	const toks = statementTokens(source, member.span);
	const nameIdx = toks.findIndex((tok) => member.span.start + tok.start === member.nameSpan!.start);
	if (nameIdx < 0) {
		return undefined;
	}
	let after = nameIdx + 1;
	if (toks[after]?.rawText === '(') {
		const close = matchParenFrom(toks, after);
		if (close < 0) {
			return undefined;
		}
		after = close + 1;
	} else if (toks[after] && toks[after].start === toks[nameIdx].end) {
		return undefined;
	}
	const trailing = toks[after];
	return trailing && trailing.kind !== 'colon'
		? unexpectedAfterHeaderHit(trailing, member.span.start)
		: undefined;
}

export function missingProcedureReturnAsType(
	source: string,
	member: ProcedureNode,
): MissingAsTypeHit | undefined {
	if (!member.nameSpan) {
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
	let hadParens = false;
	if (toks[i]?.rawText === '(') {
		const close = matchParenFrom(toks, i);
		if (close < 0) {
			return undefined;
		}
		hadParens = true;
		i = close + 1;
	}
	if (tokenText(toks[i]) === 'as') {
		if (member.procKind !== 'Function' && member.procKind !== 'PropertyGet') {
			return undefined;
		}
		return missingAsTypeAt(toks, i, header.start, false)
			?? unexpectedTokenAfterReturnTypeAt(toks, i, header.start, true);
	}
	if (hadParens && toks[i] && toks[i].kind !== 'colon') {
		return unexpectedAfterHeaderHit(toks[i], header.start);
	}
	return undefined;
}

export function missingDeclareReturnAsType(
	source: string,
	member: DeclareNode,
): MissingAsTypeHit | undefined {
	if (!member.nameSpan) {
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
		if (tokenText(toks[close + 1]) === 'as') {
			if (!member.isFunction) {
				return undefined;
			}
			return missingAsTypeAt(toks, close + 1, member.span.start, false)
				?? unexpectedTokenAfterReturnTypeAt(toks, close + 1, member.span.start, false);
		}
		const trailing = toks[close + 1];
		return trailing && trailing.kind !== 'colon'
			? unexpectedAfterHeaderHit(trailing, member.span.start)
			: undefined;
	}
	if (!member.isFunction) {
		return undefined;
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
	const syntaxError = t('vba.vbeError.syntaxError');
	if (start >= toks.length || toks[start].kind === 'colon') {
		const head = toks[start - 1];
		return [{
			span: { start: span.start + head.start, end: span.start + head.end },
			message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: head.rawText }),
				error: syntaxError,
			}),
		}];
	}
	const hits: MissingAsTypeHit[] = [];
	const emptyComma = emptyCommaSlotHit(toks, start, toks.length, span.start, syntaxError);
	if (emptyComma) {
		hits.push(emptyComma);
	}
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
