import type { Span } from '../parser/nodes';
import { VBA_VALUE_TYPES as VALUE_TYPE_NAMES } from '../runtime/vbaScalarAliases';
import { tokenize } from '../lexer/tokenize';
import {
	explicitCallStatementArgumentListWithoutParens,
	explicitCallStatementBareRuntimeRewrite,
	standaloneEmptyParenthesizedCallStatement,
} from '../call/callContext';
import { resolveTypeName } from '../completion/typeCompletion';
import { detectEol, leadingWhitespace } from '../../vbaSourceScan';
import { ANALYSIS_SUPPRESSION_DIRECTIVE_CODE, statementLineStart } from '../diagnostics/analysisSuppressions';
import { diagnosticSuppressionScopesForCode, formatDiagnosticRuleLabel } from '../diagnostics/ruleMetadata';
import type { VbaDiagnosticData } from '../diagnostics/analyzeModule';
import { t } from '../i18n';
import {
	createLazyModuleParser,
	declareLoopVariableData,
	declareUndeclaredVariableData,
	repositionDeclareVariableEdit,
	type DeclareVariablePosition,
	type DeclareVariableQuickFixData,
} from './declareVariableQuickFix';

export interface VbaDiagnosticCodeActionInput {
	code: string;
	message?: string;
	span: Span;
	expectedClose?: string;
	insertLine?: number;
	expectedCloseReplacementSpan?: Span;
	expectedCloseReplacementText?: string;
	includeSuppressionAction?: boolean;
	declareVariablePosition?: DeclareVariablePosition;
	data?: VbaDiagnosticData;
}

export interface VbaTextEdit {
	span: Span;
	newText: string;
}

export interface VbaDiagnosticCodeAction {
	title: string;
	kind: 'quickfix';
	isPreferred?: boolean;
	edits: readonly VbaTextEdit[];
}

export function normalizeDiagnosticCode(code: unknown): string | undefined {
	if (typeof code === 'string') {
		return code;
	}
	if (typeof code === 'number') {
		return String(code);
	}
	if (code && typeof code === 'object' && 'value' in code) {
		const value = (code as { value?: unknown }).value;
		if (typeof value === 'string') {
			return value;
		}
		if (typeof value === 'number') {
			return String(value);
		}
	}
	return undefined;
}

export function resolveDiagnosticCodeActions(
	source: string,
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const actions = ruleSpecificDiagnosticCodeActions(source, diagnostic);
	if (diagnostic.includeSuppressionAction) {
		const suppression = suppressionAction(source, diagnostic);
		if (suppression) {
			actions.push(suppression);
		}
	}
	return actions;
}

function ruleSpecificDiagnosticCodeActions(
	source: string,
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	switch (diagnostic.code) {
		case 'call-requires-parens':
			return callRequiresParensActions(source, diagnostic.span);
		case 'call-statement-forbids-parens':
			return callStatementForbidsParensActions(source, diagnostic.span);
		case 'expression-call-requires-parens':
			return expressionCallRequiresParensActions(source, diagnostic.span);
		case 'invalid-explicit-call-target':
			return invalidExplicitCallTargetActions(source, diagnostic.span);
		case 'missing-block-closer':
		case 'mismatched-end-keyword':
			return missingBlockCloserActions(source, diagnostic);
		case 'dim-initializer':
			return dimInitializerActions(source, diagnostic.span);
		case 'option-after-declaration':
			return optionAfterDeclarationActions(source, diagnostic.span);
		case 'option-explicit-missing':
			return optionExplicitMissingActions(source);
		case 'set-required':
			return setRequiredActions(source, diagnostic.span);
		case 'set-requires-object':
			return setRequiresObjectActions(source, diagnostic.span);
		case 'argument-count':
			return missingRequiredArgumentPlaceholderActions(diagnostic);
		case 'unknown-call':
			return createProcedureStubActions(diagnostic);
		case 'undeclared-variable':
			return declareVariableActions(source, diagnostic);
		case 'unused-variable':
			return removeDeclarationActions(diagnostic);
		case 'unused-procedure':
			return unusedProcedureActions(diagnostic);
		case 'unreachable-code':
			return removeUnreachableCodeActions(diagnostic);
		case 'unused-label':
			return removeLabelActions(diagnostic);
		case 'empty-string-literal':
			return replaceEmptyStringLiteralActions(diagnostic);
		case 'doc-param-missing':
		case 'doc-param-unknown':
		case 'doc-returns-missing':
		case 'doc-returns-unexpected':
		case 'doc-tag-duplicate':
			return docCommentFixActions(diagnostic);
		case 'pasted-attribute':
			return pastedAttributeActions(diagnostic);
		default:
			return [];
	}
}

function pastedAttributeActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const data = diagnostic.data?.pastedAttribute;
	if (!data) {
		return [];
	}
	const actions: VbaDiagnosticCodeAction[] = [{
		title: t('vba.fix.removePastedAttributeLine'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [data.removeLineEdit],
	}];
	if (data.removeAllEdits && data.removeAllEdits.length > 1) {
		actions.push({
			title: t('vba.fix.removeAllPastedAttributeLines'),
			kind: 'quickfix',
			isPreferred: false,
			edits: data.removeAllEdits,
		});
	}
	return actions;
}

/** The analyzer works out a doc comment's fixes; each one is an action. */
function docCommentFixActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	return (diagnostic.data?.docCommentFixes ?? []).map((fix) => ({
		title: fix.title,
		kind: 'quickfix',
		isPreferred: fix.isPreferred ?? false,
		edits: fix.edits,
	}));
}

function removeDeclarationActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const data = diagnostic.data?.removeDeclaration;
	if (!data) {
		return [];
	}
	return [{
		title: t('vba.fix.removeUnusedDeclaration', { variableName: data.variableName }),
		kind: 'quickfix',
		isPreferred: true,
		edits: [data.edit],
	}];
}

function removeUnreachableCodeActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const data = diagnostic.data?.removeUnreachableCode;
	if (!data) {
		return [];
	}
	return [{
		title: t('vba.fix.removeUnreachableCode'),
		kind: 'quickfix',
		isPreferred: false,
		edits: [data.edit],
	}];
}

function removeLabelActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const data = diagnostic.data?.removeLabel;
	if (!data) {
		return [];
	}
	return [{
		title: t('vba.fix.removeUnusedLabel', { labelName: data.labelName }),
		kind: 'quickfix',
		isPreferred: true,
		edits: [data.edit],
	}];
}

function replaceEmptyStringLiteralActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	return [{
		title: t('vba.fix.replaceEmptyStringWithVbNullString'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [{ span: diagnostic.span, newText: 'vbNullString' }],
	}];
}

function unusedProcedureActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const actions: VbaDiagnosticCodeAction[] = [];
	const mark = diagnostic.data?.markEntryPoint;
	if (mark) {
		actions.push({
			title: t('vba.fix.markEntryPoint', { procedureName: mark.procedureName }),
			kind: 'quickfix',
			isPreferred: false,
			edits: [mark.edit],
		});
	}
	const remove = diagnostic.data?.removeProcedure;
	if (remove) {
		actions.push({
			title: t('vba.fix.removeUnusedProcedure', { procedureName: remove.procedureName }),
			kind: 'quickfix',
			isPreferred: false,
			edits: [remove.edit],
		});
	}
	return actions;
}

function missingRequiredArgumentPlaceholderActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const data = diagnostic.data?.missingRequiredArgumentPlaceholder;
	if (!data) {
		return [];
	}
	return [{
		title: t('vba.fix.insertMissingArgumentPlaceholder', { parameterName: data.parameterName }),
		kind: 'quickfix',
		isPreferred: false,
		edits: [data.edit],
	}];
}

function createProcedureStubActions(
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const data = diagnostic.data?.createProcedureStub;
	if (!data) {
		return [];
	}
	return [{
		title: t('vba.fix.createPrivateSub', { procedureName: data.procedureName }),
		kind: 'quickfix',
		isPreferred: false,
		edits: [data.edit],
	}];
}

/**
 * The `Dim` for a name Option Explicit says is missing.
 *
 * The neighbouring `unknown-call` has offered to write the missing procedure
 * for a long time; the most common finding in any Option Explicit project had
 * nothing on the lightbulb but the generic suppression
 * (github.com/WilliamSmithEdward/xlide_vscode/issues/59).
 */
function declareVariableActions(
	source: string,
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const position: DeclareVariablePosition = diagnostic.declareVariablePosition ?? 'top';
	const getParsed = createLazyModuleParser(source);
	let data: DeclareVariableQuickFixData | undefined;
	if (diagnostic.data?.declareVariable) {
		data = repositionDeclareVariableEdit(
			source,
			diagnostic.span,
			diagnostic.data.declareVariable,
			getParsed,
			position,
		);
	} else if (!isLibraryUsedWithoutDotMessage(source, diagnostic)) {
		data =
			declareLoopVariableData(source, diagnostic.span, getParsed, position) ??
			declareUndeclaredVariableData(source, diagnostic.span, getParsed, position);
	}
	if (!data) {
		return [];
	}
	return [{
		title: t('vba.fix.declareVariableInProcedure', { variableName: data.variableName, declaredType: data.declaredType }),
		kind: 'quickfix',
		isPreferred: true,
		edits: [data.edit],
	}];
}

function isLibraryUsedWithoutDotMessage(
	source: string,
	diagnostic: VbaDiagnosticCodeActionInput,
): boolean {
	if (!diagnostic.message) {
		return false;
	}
	const raw = source.slice(diagnostic.span.start, diagnostic.span.end).trim();
	if (!raw) {
		return false;
	}
	const name = raw.startsWith('[') && raw.endsWith(']') ? raw.slice(1, -1) : raw;
	return diagnostic.message === t('vba.diag.libraryUsedWithoutDot', { name });
}

/**
 * The suppression fix for one finding, chosen by what the RULE can be
 * suppressed by.
 *
 * A rule whose only scope is `module` is evaluated for the whole module and
 * anchors its finding at the module top, so no line ever carries it: inserting
 * `disable-next-line` above line 1 moves the finding onto the directive itself,
 * the comment suppresses nothing, and applying the fix again just stacks
 * another one (issue #52). Those rules get the file directive, which is the
 * only one that reaches them.
 */
function suppressionAction(
	source: string,
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction | undefined {
	if (!diagnostic.code || diagnostic.code === ANALYSIS_SUPPRESSION_DIRECTIVE_CODE) {
		return undefined;
	}
	const scopes = diagnosticSuppressionScopesForCode(diagnostic.code);
	// `block` and `member` are the positional scopes: a rule carrying either
	// reports somewhere a directive can sit above.
	if (scopes.includes('block') || scopes.includes('member')) {
		return suppressNextLineAction(source, diagnostic);
	}
	return suppressFileAction(source, diagnostic.code);
}

/**
 * `disable-file`, placed after the module's `Attribute` header and before
 * everything else - the same offset `Add Option Explicit` inserts at, and the
 * placement the directive itself requires: before the first non-comment,
 * non-attribute source line.
 */
function suppressFileAction(source: string, code: string): VbaDiagnosticCodeAction {
	const insertAt = optionExplicitInsertOffset(source);
	const eol = detectEol(source);
	return {
		title: t('vba.fix.suppressInFile', { code: formatDiagnosticRuleLabel(code) }),
		kind: 'quickfix',
		isPreferred: false,
		edits: [{
			span: { start: insertAt, end: insertAt },
			newText: `' @xlide-analysis-disable-file ${code}${eol}`,
		}],
	};
}

function suppressNextLineAction(
	source: string,
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction | undefined {
	if (!diagnostic.code) {
		return undefined;
	}
	// Above the statement, not the finding's own line: a finding on a line
	// continued with ` _` would put the comment inside the statement.
	const line = physicalLineSpan(source, statementLineStart(source, diagnostic.span.start));
	const indent = leadingWhitespace(source.slice(line.start, line.end));
	const eol = detectEol(source);
	return {
		title: t('vba.fix.suppressOnNextLine', { code: formatDiagnosticRuleLabel(diagnostic.code) }),
		kind: 'quickfix',
		isPreferred: false,
		edits: [{
			span: { start: line.start, end: line.start },
			newText: `${indent}' @xlide-analysis-disable-next-line ${diagnostic.code}${eol}`,
		}],
	};
}

function callRequiresParensActions(
	source: string,
	span: Span,
): VbaDiagnosticCodeAction[] {
	const line = statementSpanAt(source, span.start);
	const args = line && explicitCallStatementArgumentListWithoutParens(source, line);
	if (!args || args.firstArgumentSpan.start !== span.start) {
		return [];
	}
	return [{
		title: t('vba.fix.addCallParens'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [
			{
				span: { start: args.calleeEndOffset, end: args.argumentSpan.start },
				newText: '(',
			},
			{
				span: { start: args.argumentSpan.end, end: args.argumentSpan.end },
				newText: ')',
			},
		],
	}];
}

function expressionCallRequiresParensActions(
	source: string,
	span: Span,
): VbaDiagnosticCodeAction[] {
	const line = statementSpanAt(source, span.start);
	if (!line) {
		return [];
	}
	const toks = tokenize(source.slice(line.start, line.end)).filter((tok) => tok.kind !== 'newline');
	const calleeIdx = tokenIndexAtAbsoluteStart(toks, line, span.start);
	if (calleeIdx < 1 || toks[calleeIdx - 1].rawText !== '=') {
		return [];
	}
	const arg = toks[calleeIdx + 1];
	if (!arg || arg.kind === 'comment') {
		return [];
	}
	const calleeEnd = line.start + toks[calleeIdx].end;
	const argStart = line.start + arg.start;
	if (!/^[ \t]+$/.test(source.slice(calleeEnd, argStart))) {
		return [];
	}
	const argEnd = callArgumentListEnd(source, line, toks, calleeIdx + 1);
	if (argEnd === undefined || argEnd <= argStart) {
		return [];
	}
	return [{
		title: t('vba.fix.addFunctionCallParens'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [
			{ span: { start: calleeEnd, end: argStart }, newText: '(' },
			{ span: { start: argEnd, end: argEnd }, newText: ')' },
		],
	}];
}

function callStatementForbidsParensActions(
	source: string,
	span: Span,
): VbaDiagnosticCodeAction[] {
	const call = standaloneEmptyParenthesizedCallStatement(source, span);
	if (!call) {
		return [];
	}
	return [{
		title: t('vba.fix.removeEmptyParens'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [{ span: call.emptyParensSpan, newText: '' }],
	}];
}

function invalidExplicitCallTargetActions(
	source: string,
	span: Span,
): VbaDiagnosticCodeAction[] {
	const line = physicalLineSpan(source, span.start);
	const rewrite = explicitCallStatementBareRuntimeRewrite(source, line);
	if (!rewrite || rewrite.targetSpan.start !== span.start || rewrite.targetSpan.end !== span.end) {
		return [];
	}

	const edits: VbaTextEdit[] = [{
		span: rewrite.callPrefixSpan,
		newText: '',
	}];
	if (rewrite.emptyParensSpan) {
		edits.push({
			span: rewrite.emptyParensSpan,
			newText: '',
		});
	}

	return [{
		title: t('vba.fix.useBareRuntimeCallSyntax'),
		kind: 'quickfix',
		isPreferred: true,
		edits,
	}];
}

function missingBlockCloserActions(
	source: string,
	diagnostic: VbaDiagnosticCodeActionInput,
): VbaDiagnosticCodeAction[] {
	const expectedClose = diagnostic.expectedClose;
	if (!expectedClose || !SAFE_BLOCK_CLOSERS.has(expectedClose)) {
		return [];
	}
	if (
		diagnostic.expectedCloseReplacementSpan &&
		diagnostic.expectedCloseReplacementText === expectedClose &&
		SAFE_BLOCK_CLOSERS.has(diagnostic.expectedCloseReplacementText)
	) {
		const current = source.slice(
			diagnostic.expectedCloseReplacementSpan.start,
			diagnostic.expectedCloseReplacementSpan.end,
		);
		return [{
			title: t('vba.fix.replaceBlockCloser', { current, expectedClose }),
			kind: 'quickfix',
			isPreferred: true,
			edits: [{
				span: diagnostic.expectedCloseReplacementSpan,
				newText: expectedClose,
			}],
		}];
	}

	const openerLine = physicalLineSpan(source, diagnostic.span.start);
	const indent = leadingWhitespace(source.slice(openerLine.start, openerLine.end));
	const eol = detectEol(source);
	const insert = missingCloserInsert(source, diagnostic.insertLine, `${indent}${expectedClose}`, eol);
	if (!insert) {
		return [];
	}

	return [{
		title: t('vba.fix.insertBlockCloser', { expectedClose }),
		kind: 'quickfix',
		isPreferred: true,
		edits: [insert],
	}];
}

/**
 * Where the statement holding `offset` starts on its physical line: after
 * the last `:`, `Then` or `Else` before it, or after a line number, else at
 * the line's first token (issue #1722). `If True Then c = New Collection`
 * and `10 c = New Collection` are assignments that do not start their line,
 * and a word put at the line's start there is a Syntax error in the VBE.
 */
function statementStartBefore(source: string, offset: number): number | undefined {
	const line = logicalLineSpan(source, offset);
	const toks = tokenize(source.slice(line.start, line.end)).filter((tok) => tok.kind !== 'newline');
	let first = 0;
	for (let i = 0; i < toks.length && line.start + toks[i].start < offset; i++) {
		const word = toks[i].rawText.toLowerCase();
		if (toks[i].kind === 'colon' || (toks[i].kind === 'keyword' && (word === 'then' || word === 'else'))
			|| (i === 0 && toks[i].kind === 'integerLiteral')) {
			first = i + 1;
		}
	}
	const tok = toks[first];
	return tok && tok.kind !== 'comment' && line.start + tok.start <= offset ? line.start + tok.start : undefined;
}

/**
 * The statement holding `offset`, from where it starts to the `:` or the
 * one-line If's `Else` that ends it, else to the end of its logical line
 * (issue #1726). A trailing comment stays inside, for the caller to step
 * over. `If True Then Call Helper 1, 2` holds the Call as one statement.
 */
function statementSpanAt(source: string, offset: number): Span | undefined {
	const start = statementStartBefore(source, offset);
	if (start === undefined) {
		return undefined;
	}
	const line = logicalLineSpan(source, offset);
	let end = line.end;
	let depth = 0;
	for (const tok of tokenize(source.slice(start, line.end))) {
		if (tok.kind === 'comment') {
			break;
		}
		depth += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
		if (depth === 0 && (tok.kind === 'colon' || (tok.kind === 'keyword' && tok.rawText.toLowerCase() === 'else'))) {
			end = start + tok.start;
			break;
		}
	}
	while (end > start && (source[end - 1] === ' ' || source[end - 1] === '\t')) {
		end--;
	}
	return { start, end };
}

function setRequiredActions(
	source: string,
	span: Span,
): VbaDiagnosticCodeAction[] {
	const statementStart = statementStartBefore(source, span.start);
	if (statementStart === undefined) {
		return [];
	}
	const letPrefix = /^Let[ \t]+/i.exec(source.slice(statementStart, span.start));
	const edit = letPrefix
		? {
			span: { start: statementStart, end: statementStart + letPrefix[0].length },
			newText: 'Set ',
		}
		: {
			span: { start: statementStart, end: statementStart },
			newText: 'Set ',
		};
	return [{
		title: letPrefix ? t('vba.fix.replaceLetWithSet') : t('vba.fix.addSetToObjectAssignment'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [edit],
	}];
}

function setRequiresObjectActions(
	source: string,
	span: Span,
): VbaDiagnosticCodeAction[] {
	const statementStart = statementStartBefore(source, span.start);
	if (statementStart === undefined) {
		return [];
	}
	const setPrefix = /^Set[ \t]+/i.exec(source.slice(statementStart, span.start));
	if (!setPrefix) {
		return [];
	}
	return [{
		title: t('vba.fix.removeSetFromScalarAssignment'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [{
			span: { start: statementStart, end: statementStart + setPrefix[0].length },
			newText: '',
		}],
	}];
}

function optionExplicitMissingActions(source: string): VbaDiagnosticCodeAction[] {
	if (/\bOption\s+Explicit\b/i.test(source)) {
		return [];
	}
	const insertAt = optionExplicitInsertOffset(source);
	const eol = detectEol(source);
	// A declarations section reads with a blank line under it, so the insert
	// leaves one (issue #75). Not when the line it lands above is already
	// blank, which is where an exported module's attribute header puts it, and
	// not at the end of the source, where the blank line would just be padding.
	const separator = beginsBlankLine(source, insertAt) ? '' : eol;
	return [{
		title: t('vba.fix.addOptionExplicit'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [{
			span: { start: insertAt, end: insertAt },
			newText: `Option Explicit${eol}${separator}`,
		}],
	}];
}

/** True when the line starting at `offset` is blank, or there is none. */
function beginsBlankLine(source: string, offset: number): boolean {
	return offset >= source.length || readPhysicalLine(source, offset).text.trim() === '';
}

function optionAfterDeclarationActions(
	source: string,
	span: Span,
): VbaDiagnosticCodeAction[] {
	const line = physicalLineSpan(source, span.start);
	const physicalLine = readPhysicalLine(source, line.start);
	const optionText = physicalLine.text.trim();
	if (!/^Option\b/i.test(optionText)) {
		return [];
	}

	const insertAt = optionExplicitInsertOffset(source);
	if (line.start <= insertAt || insertAt >= physicalLine.next) {
		return [];
	}

	const eol = detectEol(source);
	return [{
		title: t('vba.fix.moveOptionBeforeDeclarations'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [
			{
				span: { start: line.start, end: physicalLine.next },
				newText: '',
			},
			{
				span: { start: insertAt, end: insertAt },
				newText: `${optionText}${eol}`,
			},
		],
	}];
}

function dimInitializerActions(
	source: string,
	span: Span,
): VbaDiagnosticCodeAction[] {
	const line = physicalLineSpan(source, span.start);
	if (!isInsideProcedureBefore(source, line.start)) {
		return [];
	}

	const lineText = source.slice(line.start, line.end);
	const toks = tokenize(lineText);
	if (toks.length < 4 || toks[0].rawText.toLowerCase() !== 'dim') {
		return [];
	}
	if (toks.some((tok) => tok.kind === 'comment')) {
		return [];
	}

	const eqIdx = toks.findIndex((tok) => line.start + tok.start === span.start && tok.rawText === '=');
	if (eqIdx < 2) {
		return [];
	}
	if (hasUnsafeDeclarationDelimiter(toks, eqIdx)) {
		return [];
	}

	const name = declarationAssignmentTarget(toks[1]);
	const rhs = source.slice(line.start + toks[eqIdx].end, line.end).trim();
	if (!name || !rhs) {
		return [];
	}

	let replaceStart = span.start;
	while (replaceStart > line.start && (source[replaceStart - 1] === ' ' || source[replaceStart - 1] === '\t')) {
		replaceStart--;
	}

	const eol = detectEol(source);
	const indent = leadingWhitespace(lineText);
	return [{
		title: t('vba.fix.splitDeclarationInitializer'),
		kind: 'quickfix',
		isPreferred: true,
		edits: [{
			span: { start: replaceStart, end: line.end },
			newText: `${eol}${indent}${objectInitializer(toks.slice(2, eqIdx), rhs) ? 'Set ' : ''}${name} = ${rhs}`,
		}],
	}];
}


/**
 * Whether a declaration's initializer assigns an object, so the assignment
 * the fix writes needs Set (issue #1725): `Dim c As Collection = New
 * Collection` split without it is "Argument not optional" in the VBE. True
 * for `New ...` and `Nothing`, and for a declared type that is Object,
 * VBA's Collection or a class of the host's model. A type this cannot tell
 * from an Enum or a Type, one of another module, gets no Set unless the
 * initializer says so, and set-required then judges the line as before.
 */
function objectInitializer(typeToks: ReturnType<typeof tokenize>, rhs: string): boolean {
	if (/^(?:New[ \t]|Nothing[ \t]*$)/i.test(rhs)) {
		return true;
	}
	if (typeToks[0]?.rawText.toLowerCase() !== 'as') {
		return false;
	}
	const typeName = typeToks.slice(1).map((tok) => tok.rawText).join('');
	const lower = typeName.toLowerCase();
	if (!typeName || VALUE_TYPE_NAMES.has(lower)) {
		return false;
	}
	if (lower === 'object' || lower === 'collection' || lower === 'vba.collection') {
		return true;
	}
	return resolveTypeName(typeName)?.kind === 'host';
}

function callArgumentListEnd(
	source: string,
	line: Span,
	toks: ReturnType<typeof tokenize>,
	argIdx: number,
): number | undefined {
	let end = line.end;
	for (let i = argIdx; i < toks.length; i++) {
		if (toks[i].kind === 'comment') {
			end = line.start + toks[i].start;
			break;
		}
		if (toks[i].rawText === ':') {
			return undefined;
		}
	}
	while (end > line.start && (source[end - 1] === ' ' || source[end - 1] === '\t')) {
		end--;
	}
	return end;
}

const SAFE_BLOCK_CLOSERS = new Set([
	'End Sub',
	'End Function',
	'End Property',
	'End If',
	'End With',
	'End Select',
	'End Type',
	'End Enum',
	'Next',
	'Loop',
	'Wend',
	'#End If',
]);

function tokenIndexAtAbsoluteStart(
	toks: ReturnType<typeof tokenize>,
	line: Span,
	start: number,
): number {
	return toks.findIndex((tok) => line.start + tok.start === start);
}

function optionExplicitInsertOffset(source: string): number {
	let offset = source.charCodeAt(0) === 0xfeff ? 1 : 0;
	let beginDepth = 0;
	while (offset < source.length) {
		const line = readPhysicalLine(source, offset);
		const trimmed = line.text.trim();
		if (beginDepth > 0) {
			if (/^Begin\b/i.test(trimmed)) {
				beginDepth++;
			} else if (/^End$/i.test(trimmed)) {
				beginDepth--;
			}
			offset = line.next;
			continue;
		}
		if (/^VERSION\s+\d/i.test(trimmed) || /^Attribute\s+\w+\s*=/i.test(trimmed)) {
			offset = line.next;
			continue;
		}
		if (/^Begin\b/i.test(trimmed)) {
			beginDepth = 1;
			offset = line.next;
			continue;
		}
		break;
	}
	return offset;
}

function physicalLineSpan(source: string, offset: number): Span {
	let start = Math.max(0, Math.min(offset, source.length));
	while (start > 0 && source[start - 1] !== '\n' && source[start - 1] !== '\r') {
		start--;
	}
	let end = Math.max(0, Math.min(offset, source.length));
	while (end < source.length && source[end] !== '\n' && source[end] !== '\r') {
		end++;
	}
	return { start, end };
}

/**
 * The logical line holding `offset`: its physical line and every line a
 * ` _` joins to it, before and after (issue #1723). An argument list that
 * continues on the next line ends there, not at the ` _`.
 */
function logicalLineSpan(source: string, offset: number): Span {
	const continues = (line: Span) => /[ \t]_[ \t]*$/.test(source.slice(line.start, line.end));
	// The offset just before the line break that ends at `at`, or just after the one that starts there.
	const beforeBreak = (at: number) => (source[at - 1] === '\n' && source[at - 2] === '\r' ? at - 2 : at - 1);
	const afterBreak = (at: number) => (source[at] === '\r' && source[at + 1] === '\n' ? at + 2 : at + 1);
	let line = physicalLineSpan(source, offset);
	let start = line.start;
	while (start > 0) {
		const before = physicalLineSpan(source, beforeBreak(start));
		if (before.start >= start || !continues(before)) {
			break;
		}
		start = before.start;
	}
	let end = line.end;
	while (continues(line) && afterBreak(end) <= source.length) {
		line = physicalLineSpan(source, afterBreak(end));
		if (line.end <= end) {
			break;
		}
		end = line.end;
	}
	return { start, end };
}

function missingCloserInsert(
	source: string,
	insertLine: number | undefined,
	closeLine: string,
	eol: string,
): VbaTextEdit | undefined {
	const lineStart = lineStartOffset(source, insertLine);
	if (lineStart === undefined || lineStart === source.length) {
		const prefix = source.length > 0 && !source.endsWith('\n') && !source.endsWith('\r') ? eol : '';
		return {
			span: { start: source.length, end: source.length },
			newText: `${prefix}${closeLine}${eol}`,
		};
	}
	return {
		span: { start: lineStart, end: lineStart },
		newText: `${closeLine}${eol}`,
	};
}

function lineStartOffset(source: string, line: number | undefined): number | undefined {
	if (line === undefined || line < 0) {
		return undefined;
	}
	let offset = 0;
	for (let current = 0; current < line; current++) {
		if (offset >= source.length) {
			return undefined;
		}
		const next = readPhysicalLine(source, offset).next;
		if (next <= offset) {
			return undefined;
		}
		offset = next;
	}
	return offset <= source.length ? offset : undefined;
}

function declarationAssignmentTarget(tok: ReturnType<typeof tokenize>[number] | undefined): string | undefined {
	if (!tok || (tok.kind !== 'identifier' && tok.kind !== 'bracketedIdentifier')) {
		return undefined;
	}
	return tok.rawText;
}

function hasUnsafeDeclarationDelimiter(toks: ReturnType<typeof tokenize>, eqIdx: number): boolean {
	let parenDepth = 0;
	for (let i = 0; i < toks.length; i++) {
		const text = toks[i].rawText;
		if (text === '(') {
			parenDepth++;
		} else if (text === ')') {
			parenDepth = Math.max(0, parenDepth - 1);
		} else if (text === ':' || (text === ',' && (i < eqIdx || parenDepth === 0))) {
			return true;
		}
	}
	return false;
}

function isInsideProcedureBefore(source: string, offset: number): boolean {
	// Only the last procedure boundary before this physical line decides the
	// existing context heuristic. Search backward instead of rewalking the prefix.
	let current = offset;
	while (current > 0) {
		let end = current;
		while (end > 0) {
			const code = source.charCodeAt(end - 1);
			if (code !== 10 && code !== 13) { break; }
			end--;
		}
		let start = end;
		while (start > 0) {
			const code = source.charCodeAt(start - 1);
			if (code === 10 || code === 13) { break; }
			start--;
		}
		const text = source.slice(start, end).trim();
		if (/^(?:Public|Private|Friend|Static)?\s*(?:Sub|Function|Property\s+(?:Get|Let|Set))\b/i.test(text)) {
			return true;
		}
		if (/^End\s+(?:Sub|Function|Property)\b/i.test(text)) {
			return false;
		}
		current = start;
	}
	return false;
}

function readPhysicalLine(
	source: string,
	offset: number,
): { text: string; next: number } {
	let end = offset;
	while (end < source.length && source[end] !== '\n' && source[end] !== '\r') {
		end++;
	}
	let next = end;
	if (source[next] === '\r') {
		next += source[next + 1] === '\n' ? 2 : 1;
	} else if (source[next] === '\n') {
		next++;
	}
	return {
		text: source.slice(offset, end),
		next,
	};
}

