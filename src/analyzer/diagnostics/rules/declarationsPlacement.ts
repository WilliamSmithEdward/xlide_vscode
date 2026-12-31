// Declaration-site rules: procedure headers, identifier starts, and module-level placement.

import {
	collectConditionalDirectives,
	type ConditionalActivityTracker,
} from '../../conditional/conditionalCompilation';
import { t } from '../../i18n';
import { VBA_PROCEDURE_MODIFIERS } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	BodyNode,
	LeafStatementNode,
	ModuleMember,
	ModuleNode,
	ProcedureNode,
	Span,
	VariableGroupNode
} from '../../parser/nodes';
import { isTypeDeclarationSuffix } from '../../parser/typeDeclarationSuffix';
import {
	type PushFn
} from '../analysisContext';
import {
	defDecHead,
	defDecMessage,
	DEFTYPE_KEYWORDS,
	leadingDeclarationModifierCount,
	moduleDeclarationStatementInProcedure,
	scanConditionalCompilationBranchOrder
} from '../rules/shared';
import {
	absoluteSpan,
	activeModuleMembers,
	blockHeaderLineSpan,
	firstTokenSpan,
	forEachStatement,
	forEachVariableGroup,
	isInactiveNode,
	statementTokens,
	statementTokensAfterLeadingLabel,
	stripHeaderBrackets,
	tokenName,
	tokenText
} from '../walker';
import { moduleLevelInvalidStatementStart } from './statementStarts';

/** Access/storage modifiers that may lead a procedure declaration. */
export const PROC_MODIFIERS: ReadonlySet<string> = VBA_PROCEDURE_MODIFIERS;

/**
 * Rule: a procedure header must be `[(modifiers)] Sub|Function|Property Get/Let/Set
 * Name [(params)] [As Type]`. Once the name is read, the only legal next token is
 * `(` (the parameter list) or, for a `Function`/`Property Get`, `As` (the return
 * type). Any other token - most commonly a second word, as in `Sub My Sub`, where
 * the name was meant to contain a space - is the VBE "Expected: (" compile error.
 * Property `Let`/`Set` and `Sub` have no return value, so an `As` right after the
 * name is rejected for them too.
 */
export function checkProcedureHeader(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const headerStart = member.span.start;
		const nl = source.indexOf('\n', headerStart);
		const headerEnd = nl === -1 ? member.span.end : nl;
		const toks = statementTokens(source, { start: headerStart, end: headerEnd });

		let i = 0;
		while (i < toks.length && PROC_MODIFIERS.has(toks[i].rawText.toLowerCase())) {
			i++;
		}
		// `Static Public Sub` compiles, `Static Global Sub` is "Expected:
		// identifier" at Global (measured in Excel 16.0). The block matcher
		// still reads the header, so its End Sub does not report as well.
		if (toks[0]?.rawText.toLowerCase() === 'static' && toks[1]?.rawText.toLowerCase() === 'global') {
			push('invalidProcedureHeader', t('vba.diag.declarations.globalCannotFollowStaticInA'), {
				start: headerStart + toks[1].start,
				end: headerStart + toks[1].end,
			});
			continue;
		}
		const kw = toks[i]?.rawText.toLowerCase();
		let allowAs = false;
		if (kw === 'function') {
			allowAs = true;
			i++;
		} else if (kw === 'sub') {
			i++;
		} else if (kw === 'property') {
			i++;
			if (toks[i]?.rawText.toLowerCase() === 'get') {
				allowAs = true;
			}
			i++; // skip the accessor (Get/Let/Set)
		} else {
			continue; // not a recognised procedure header
		}

		const nameTok = toks[i];
		if (!nameTok) {
			continue; // malformed in a way the structural analyzer already reports
		}
		if (isDigitStartedToken(nameTok)) {
			continue; // invalid-identifier-start owns the precise declaration-name range
		}
		let nextIndex = i + 1;
		if (
			allowAs &&
			toks[nextIndex] &&
			nameTok.end === toks[nextIndex].start &&
			isTypeDeclarationSuffix(toks[nextIndex].rawText)
		) {
			nextIndex++;
		}
		const next = toks[nextIndex];
		if (!next) {
			continue; // `Sub Foo` with no parameter list is legal
		}
		const r = next.rawText;
		if (r === '(' || r === ':' || (allowAs && r.toLowerCase() === 'as')) {
			continue;
		}
		push(
			'invalidProcedureHeader',
			t('vba.diag.declarations.unexpectedAfterProcedureNameAProcedure', { r, arg: stripHeaderBrackets(nameTok.rawText) }),
			{ start: headerStart + next.start, end: headerStart + next.end },
		);
	}
}

type InvalidIdentifierKind =
	| 'variable'
	| 'userType'
	| 'typeField'
	| 'enum'
	| 'enumMember'
	| 'declareProcedure'
	| 'conditionalCompilerConstant'
	| 'procedure'
	| 'parameter';

function invalidIdentifierKindLabel(kind: InvalidIdentifierKind): string {
	switch (kind) {
		case 'variable':
			return t('vba.phrase.declarationsPlacement.kindVariable');
		case 'userType':
			return t('vba.phrase.declarationsPlacement.kindUserDefinedType');
		case 'typeField':
			return t('vba.phrase.declarationsPlacement.kindTypeField');
		case 'enum':
			return t('vba.phrase.declarationsPlacement.kindEnum');
		case 'enumMember':
			return t('vba.phrase.declarationsPlacement.kindEnumMember');
		case 'declareProcedure':
			return t('vba.phrase.declarationsPlacement.kindDeclareProcedure');
		case 'conditionalCompilerConstant':
			return t('vba.phrase.declarationsPlacement.kindConditionalCompilerConstant');
		case 'procedure':
			return t('vba.phrase.declarationsPlacement.kindProcedure');
		case 'parameter':
			return t('vba.phrase.declarationsPlacement.kindParameter');
	}
}

/** Strips the surrounding `[ ]` from a bracketed identifier, if present. */
export function checkInvalidIdentifierStarts(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const report = (kind: InvalidIdentifierKind, hit: InvalidIdentifierStartHit | undefined): void => {
		if (!hit) {
			return;
		}
		const kindLabel = invalidIdentifierKindLabel(kind);
		if (hit.reason === 'digit') {
			push(
				'invalidIdentifierStart',
				t('vba.diag.declarations.invalidNameIdentifiersCannotStartWith', { kind: kindLabel, name: hit.name }),
				hit.span,
			);
		} else if (hit.reason === 'underscore') {
			push(
				'invalidIdentifierStart',
				t('vba.diag.declarations.invalidNameIdentifiersCannotStartWith2', { kind: kindLabel, name: hit.name }),
				hit.span,
			);
		} else {
			push(
				'invalidIdentifierCharacter',
				t('vba.diag.declarations.invalidNameIsNotAllowedIn', { kind: kindLabel, name: hit.name, arg: hit.reason === 'hyphen' ? '-' : '.' }),
				hit.span,
			);
		}
	};

	const inspectVariableGroup = (group: VariableGroupNode): void => {
		for (const decl of group.declarations) {
			report('variable', invalidDeclarationIdentifierStart(source, decl.span));
		}
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspectVariableGroup(member);
			continue;
		}
		if (member.kind === 'Type') {
			report('userType', invalidTypeOrEnumIdentifierStart(source, member.span, 'type'));
			for (const field of member.fields) {
				report('typeField', invalidDeclarationIdentifierStart(source, field.span));
			}
			continue;
		}
		if (member.kind === 'Enum') {
			report('enum', invalidTypeOrEnumIdentifierStart(source, member.span, 'enum'));
			for (const enumMember of member.members) {
				report('enumMember', invalidDeclarationIdentifierStart(source, enumMember.span));
			}
			continue;
		}
		if (member.kind === 'Declare') {
			report('declareProcedure', invalidDeclareIdentifierStart(source, member.span));
			continue;
		}
		if (member.kind === 'ConditionalDirective') {
			report('conditionalCompilerConstant', invalidConstDirectiveIdentifierStart(source, member.span));
			continue;
		}
		if (member.kind !== 'Procedure') {
			continue;
		}
		report('procedure', invalidProcedureIdentifierStart(source, member));
		for (const param of member.params) {
			report('parameter', invalidParameterIdentifierStart(source, param.span));
		}
		forEachVariableGroup(member.body, inspectVariableGroup, activity);
	}
}

interface InvalidIdentifierStartHit {
	name: string;
	span: Span;
	reason: 'digit' | 'underscore' | 'hyphen' | 'dot';
}

function invalidDeclarationIdentifierStart(
	source: string,
	span: Span,
): InvalidIdentifierStartHit | undefined {
	const toks = statementTokens(source, span);
	return invalidIdentifierStartAt(source, span, toks, 0);
}

function invalidParameterIdentifierStart(
	source: string,
	span: Span,
): InvalidIdentifierStartHit | undefined {
	const toks = statementTokens(source, span);
	let i = 0;
	while (isParameterModifier(toks[i])) {
		i++;
	}
	return invalidIdentifierStartAt(source, span, toks, i);
}

function invalidProcedureIdentifierStart(
	source: string,
	proc: ProcedureNode,
): InvalidIdentifierStartHit | undefined {
	const header = firstLineSpan(source, proc.span);
	const toks = statementTokens(source, header);
	let i = 0;
	while (i < toks.length && PROC_MODIFIERS.has(tokenText(toks[i]))) {
		i++;
	}
	const head = tokenText(toks[i]);
	if (head === 'property') {
		i += 2;
	} else if (head === 'sub' || head === 'function') {
		i++;
	}
	return invalidIdentifierStartAt(source, header, toks, i);
}

function invalidTypeOrEnumIdentifierStart(
	source: string,
	span: Span,
	keyword: 'type' | 'enum',
): InvalidIdentifierStartHit | undefined {
	const header = firstLineSpan(source, span);
	const toks = statementTokens(source, header);
	let i = 0;
	if (tokenText(toks[i]) === 'public' || tokenText(toks[i]) === 'private') {
		i++;
	}
	if (tokenText(toks[i]) === keyword) {
		i++;
	}
	return invalidIdentifierStartAt(source, header, toks, i);
}

function invalidDeclareIdentifierStart(
	source: string,
	span: Span,
): InvalidIdentifierStartHit | undefined {
	const toks = statementTokens(source, span);
	const kindIndex = toks.findIndex(
		(tok) => tokenText(tok) === 'sub' || tokenText(tok) === 'function',
	);
	return invalidIdentifierStartAt(source, span, toks, kindIndex + 1);
}

function invalidConstDirectiveIdentifierStart(
	source: string,
	span: Span,
): InvalidIdentifierStartHit | undefined {
	const toks = statementTokens(source, span);
	return tokenText(toks[1]) === 'const'
		? invalidIdentifierStartAt(source, span, toks, 2)
		: undefined;
}

function invalidIdentifierStartAt(
	source: string,
	base: Span,
	toks: readonly VbaToken[],
	index: number,
): InvalidIdentifierStartHit | undefined {
	const tok = toks[index];
	if (!tok || tok.kind === 'bracketedIdentifier') {
		return undefined; // [bracketed] names may contain anything
	}
	// Embedded invalid character: a name token directly followed by '-' or '.'
	// (e.g. `user-name`, `bad.name`). The parser keeps the first token as the name
	// and leaves the rest, so the malformation is only visible in the token stream.
	const next = toks[index + 1];
	if (tok.kind === 'identifier' && (next?.rawText === '-' || next?.rawText === '.')) {
		const start = base.start + tok.start;
		const after = toks[index + 2];
		const end = base.start + (after ? after.end : next.end);
		return {
			name: source.slice(start, end),
			span: { start, end },
			reason: next.rawText === '-' ? 'hyphen' : 'dot',
		};
	}
	// Invalid start character: a digit or a leading underscore.
	let reason: InvalidIdentifierStartHit['reason'] | undefined;
	if (isDigitStartedToken(tok)) {
		reason = 'digit';
	} else if (tok.rawText.startsWith('_')) {
		reason = 'underscore';
	}
	if (!reason) {
		return undefined;
	}
	const start = base.start + tok.start;
	const end = invalidIdentifierTextEnd(source, start, base.end);
	return { name: source.slice(start, end), span: { start, end }, reason };
}

function isDigitStartedToken(tok: VbaToken): boolean {
	return (tok.kind === 'integerLiteral' || tok.kind === 'floatLiteral') && /^\d/.test(tok.rawText);
}

function invalidIdentifierTextEnd(source: string, start: number, limit: number): number {
	let end = start;
	while (end < limit && isInvalidIdentifierTextChar(source[end])) {
		end++;
	}
	return end;
}

function isInvalidIdentifierTextChar(ch: string | undefined): boolean {
	return ch !== undefined && /[A-Za-z0-9_]/.test(ch);
}

function isParameterModifier(tok: VbaToken | undefined): boolean {
	switch (tokenText(tok)) {
		case 'optional':
		case 'byval':
		case 'byref':
		case 'paramarray':
			return true;
		default:
			return false;
	}
}

export function checkModuleDeclarationsInProcedureBodies(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const inspectStatement = (stmt: LeafStatementNode): void => {
		// DefDec in a one-line If's branch: `If v Then DefDec A-Z`.
		for (const span of stmt.kind === 'Statement' ? stmt.singleLineIfBranches ?? [] : []) {
			const branch = defDecHead(source, span);
			if (branch) {
				push('malformedStatement', defDecMessage(false), absoluteSpan(span, branch.token));
			}
		}
		const defDec = defDecHead(source, stmt.span);
		if (defDec) {
			// A `DefDec:` label is the reserved-label check's.
			if (!defDec.label) {
				push('malformedStatement', defDecMessage(false), absoluteSpan(stmt.span, defDec.token));
			}
			return;
		}
		const hit = moduleDeclarationStatementInProcedure(source, stmt.span);
		if (!hit) {
			return;
		}
		push(
			'moduleDeclarationInProcedure',
			t('vba.diag.declarations.mustAppearInTheModuleDeclarations', { label: hit.label }),
			hit.span,
		);
	};
	const inspectProcedureBody = (procedure: ProcedureNode): void => {
		let sawConditionalDirective = false;
		for (const node of procedure.body) {
			if (node.kind === 'ConditionalDirective') {
				sawConditionalDirective = true;
				continue;
			}
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (node.kind === 'Statement') {
				if (
					sawConditionalDirective &&
					isAlternativeProcedureHeaderStatement(source, node.span, procedure)
				) {
					continue;
				}
				inspectStatement(node);
				continue;
			}
			if ('body' in node && Array.isArray((node as { body?: unknown }).body)) {
				forEachStatement((node as { body: BodyNode[] }).body, inspectStatement, activity);
			}
		}
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			inspectProcedureBody(member);
		}
	}
}

/**
 * Rule: module declarations belong in the declaration section before the first
 * procedure. Multiple procedures may follow each other, but once an active
 * procedure appears, later active module declarations are misplaced.
 */
export function checkModuleDeclarationsAfterProcedures(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	// Procedures that precede the declaration under test AND could be compiled
	// beside it. A procedure in one arm of a `#If` chain and a declaration in
	// another arm never reach the compiler together, so the declaration is not
	// "after" it in any build (issues/58).
	const proceduresAbove: Span[] = [];
	const malformedConditionalBlocks = scanConditionalCompilationBranchOrder(mod).malformedBlockSpans;
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			proceduresAbove.push(member.span);
			continue;
		}
		const compiledTogether = proceduresAbove.some(
			(prior) => !activity?.mutuallyExclusive(prior, member.span),
		);
		if (!compiledTogether) {
			continue;
		}
		const hit = moduleDeclarationAfterProcedureHit(source, member);
		if (!hit) {
			continue;
		}
		if (malformedConditionalBlocks.some((span) => containsSpan(span, member.span))) {
			continue;
		}
		push(
			'moduleDeclarationAfterProcedure',
			moduleDeclarationAfterProcedureMessage(hit.label, mod, member, activity),
			hit.span,
		);
	}
}

/**
 * Rule: executable statements belong inside procedures. The module body accepts
 * declarations plus a small set of statement-shaped declaration forms (`Def*`
 * and object-module `Implements`, which has its own placement rule).
 */
export function checkModuleLevelStatementsOutsideProcedures(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const active = new Set<ModuleMember>(activeModuleMembers(mod, activity));
	let procedureEnd: Span | undefined;
	const proceduresAbove: Span[] = [];
	for (const member of mod.members) {
		if (member.kind === 'Procedure') {
			procedureEnd = { start: Math.max(member.span.start, member.span.end - 1), end: member.span.end };
			if (active.has(member)) {
				proceduresAbove.push(member.span);
			}
		}
		if (member.kind !== 'Statement' || !active.has(member)) {
			continue;
		}
		// `End Function` in both arms of an #If: the procedure ended at the
		// first one, in another arm, and this one closes it in the build that
		// compiles this arm (issue #1315, measured in Excel 16.0).
		if (procedureEnd && activity?.mutuallyExclusive(procedureEnd, member.span)
			&& /^\s*End\s+(?:Sub|Function|Property)\b/i.test(source.slice(member.span.start, member.span.end))) {
			continue;
		}
		// The reserved-label check reads procedure bodies only, so a module-level
		// `DefDec:` is reported here too, with the same message as the statement.
		const defDec = defDecHead(source, member.span);
		if (defDec) {
			// Above every procedure compiled beside it: one in another #If arm doesn't count.
			const above = !proceduresAbove.some((span) => !activity?.mutuallyExclusive(span, member.span));
			push('malformedStatement', defDecMessage(above), absoluteSpan(member.span, defDec.token));
			continue;
		}
		const badStart = moduleLevelInvalidStatementStart(source, member.span);
		if (badStart) {
			if (badStart.kind === 'invalid') {
				const above = !proceduresAbove.some((span) => !activity?.mutuallyExclusive(span, member.span));
				const error = above ? t('vba.vbeError.expectedLineNumberOrLabel') : t('vba.vbeError.syntaxError');
				push(
					'malformedStatement',
					t('vba.diag.parentheses.thisIsAVbeCompileError', {
						message: t('vba.phrase.malformedLines.statementCannotStartWith', { token: badStart.token.rawText }),
						error,
					}),
					badStart.span,
				);
			}
			continue;
		}
		const hit = moduleLevelStatementOutsideProcedureHit(source, member.span);
		if (!hit) {
			continue;
		}
		push(
			'statementOutsideProcedure',
			t('vba.diag.declarations.isInvalidOutsideASubFunction', { label: hit.label }),
			hit.span,
		);
	}
}

function moduleLevelStatementOutsideProcedureHit(
	source: string,
	span: Span,
): { label: string; span: Span } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const first = toks[0];
	if (!first) {
		return undefined;
	}
	const head = tokenText(first);
	if (DEFTYPE_KEYWORDS.has(head) || head === 'implements') {
		return undefined;
	}
	return {
		label: t('vba.phrase.declarationsPlacement.keywordStatement', { keyword: first.canonicalText ?? first.rawText }),
		span: absoluteSpan(span, first),
	};
}

function moduleDeclarationAfterProcedureMessage(
	label: string,
	mod: ModuleNode,
	member: ModuleMember,
	activity: ConditionalActivityTracker | undefined,
): string {
	if (!isInsideModuleConditionalCompilationBlock(mod, member.span)) {
		return t('vba.phrase.declarationsPlacement.declBelongBeforeProcedures', { label });
	}
	const branchStatus = activity?.activityForSpan(member.span);
	if (branchStatus === 'active') {
		return t('vba.phrase.declarationsPlacement.declInActiveConditionalBelongBeforeProcedures', { label });
	}
	return t('vba.phrase.declarationsPlacement.declInConditionalBelongBeforeProcedures', { label });
}

function isInsideModuleConditionalCompilationBlock(
	mod: ModuleNode,
	span: Span,
): boolean {
	let depth = 0;
	for (const { directive, container } of collectConditionalDirectives(mod)) {
		if (container.kind !== 'module') {
			continue;
		}
		if (directive.span.start >= span.start) {
			break;
		}
		switch (directive.directiveKind) {
			case 'If':
				depth++;
				break;
			case 'EndIf':
				depth = Math.max(0, depth - 1);
				break;
			case 'Const':
			case 'ElseIf':
			case 'Else':
			case 'Unknown':
				break;
		}
	}
	return depth > 0;
}

function moduleDeclarationAfterProcedureHit(
	source: string,
	member: ModuleMember,
): { label: string; span: Span } | undefined {
	switch (member.kind) {
		case 'Declare':
			return {
				label: t('vba.phrase.declarationsPlacement.declareStatements'),
				span: keywordSpan(source, member.span, 'declare'),
			};
		case 'Event':
			return {
				label: t('vba.phrase.declarationsPlacement.eventDeclarations'),
				span: keywordSpan(source, member.span, 'event'),
			};
		case 'VariableGroup':
			return {
				label: member.isConst
					? t('vba.phrase.declarationsPlacement.constDeclarations')
					: t('vba.phrase.declarationsPlacement.moduleVariableDeclarations'),
				span: member.isConst
					? keywordSpan(source, member.span, 'const')
					: firstTokenSpan(source, member.span),
			};
		case 'Type':
			return {
				label: t('vba.phrase.declarationsPlacement.typeDeclarations'),
				span: keywordSpan(source, member.span, 'type'),
			};
		case 'Enum':
			return {
				label: t('vba.phrase.declarationsPlacement.enumDeclarations'),
				span: keywordSpan(source, member.span, 'enum'),
			};
		case 'Statement':
			return deftypeModuleDeclarationHit(source, member.span);
		default:
			return undefined;
	}
}

function deftypeModuleDeclarationHit(
	source: string,
	span: Span,
): { label: string; span: Span } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const first = toks[0];
	// DefDec is no Def statement; checkModuleLevelStatementsOutsideProcedures reports it.
	if (!first || !DEFTYPE_KEYWORDS.has(tokenText(first)) || tokenText(first) === 'defdec') {
		return undefined;
	}
	return {
		label: t('vba.phrase.declarationsPlacement.deftypeStatements', { keyword: first.canonicalText ?? first.rawText }),
		span: absoluteSpan(span, first),
	};
}

function isAlternativeProcedureHeaderStatement(
	source: string,
	span: Span,
	procedure: ProcedureNode,
): boolean {
	const toks = statementTokensAfterLeadingLabel(source, span);
	let i = leadingDeclarationModifierCount(toks);
	const head = tokenText(toks[i]);
	let kind: ProcedureNode['procKind'] | undefined;
	if (head === 'property') {
		const accessor = tokenText(toks[i + 1]);
		kind =
			accessor === 'get'
				? 'PropertyGet'
				: accessor === 'let'
					? 'PropertyLet'
					: accessor === 'set'
						? 'PropertySet'
						: undefined;
		i += 2;
	} else if (head === 'function') {
		kind = 'Function';
		i += 1;
	} else if (head === 'sub') {
		kind = 'Sub';
		i += 1;
	}
	const name = tokenName(toks[i]);
	return !!kind &&
		kind === procedure.procKind &&
		!!name &&
		name.toLowerCase() === procedure.name.toLowerCase();
}

export function firstLineSpan(source: string, span: Span): Span {
	return blockHeaderLineSpan(source, span);
}

export function containsSpan(container: Span, inner: Span): boolean {
	return inner.start >= container.start && inner.end <= container.end;
}

export function keywordSpan(source: string, span: Span, ...keywords: string[]): Span {
	const expected = new Set(keywords);
	const tok = statementTokensAfterLeadingLabel(source, span)
		.find((token) => expected.has(tokenText(token)));
	return tok ? absoluteSpan(span, tok) : firstTokenSpan(source, span);
}

export function consumeDeclarationTypeName(toks: VbaToken[], start: number): number {
	if (!isDeclarationTypeNameToken(toks[start])) {
		return start;
	}
	let i = start + 1;
	for (;;) {
		if (toks[i]?.rawText !== '.') {
			return i;
		}
		if (!isDeclarationTypeNameToken(toks[i + 1])) {
			return start;
		}
		i += 2;
	}
}

export function isDeclarationTypeNameToken(tok: VbaToken | undefined): boolean {
	if (!tok) {
		return false;
	}
	return (
		tok.kind === 'identifier' ||
		tok.kind === 'keyword' ||
		tok.kind === 'bracketedIdentifier'
	);
}
