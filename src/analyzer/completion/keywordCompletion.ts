// Keyword and block-snippet completion resolver.
//
// Provides canonical VBA keyword/snippet completions in statement contexts
// without replacing symbol completion. Narrow grammar contexts such as
// `Option `, `End `, and `On Error ` are exclusive because arbitrary identifiers
// are invalid there; broad statement starts are additive.

import { CLOSE_PHRASE } from '../../vbaStructuralDiagnostics';
import { t } from '../i18n';
import { VbaToken } from '../lexer/tokenKinds';
import { completionLineCursorContext } from './cursorContext';
import {
	isConditionalCompilationExpressionContext,
	isExpressionInfixContext,
	isSetAssignmentValueContext,
	isTypeOfNeedsIsContext,
	isValueLiteralCompletionContext,
	statementPrefixBeforeCursor,
} from './specialValues';
import {
	openSmartBlockClosersBefore,
	VBA_BLOCK_INDENT_UNIT,
	type VbaSmartBlockLayout,
} from '../../vbaSmartEnter';
import {
	vbaSmartBlockSnippetsFor,
	type VbaSmartBlockSnippetSpec,
} from '../../vbaSmartBlockSnippets';

type KeywordCompletionKind = 'keyword' | 'snippet';

export interface KeywordCompletion {
	label: string;
	kind: KeywordCompletionKind;
	detail: string;
	insertText: string;
	filterText?: string;
	documentation?: string;
	sortText?: string;
}

export interface KeywordCompletionResult {
	items: KeywordCompletion[];
	/** True when the grammar position should not show ordinary symbols. */
	exclusive: boolean;
}

export interface KeywordCompletionOptions {
	blockLayout?: VbaSmartBlockLayout;
}

interface CompletionContext {
	partial: string;
	prefix: VbaToken[];
	atStatementStart: boolean;
	statementStart: number;
}

interface KeywordSpec {
	label: string;
	insertText?: string;
	filterText?: string;
	matchText?: readonly string[];
	detail: string | (() => string);
	documentation?: string | (() => string);
	sortText?: string;
	kind?: KeywordCompletionKind;
}

const I = VBA_BLOCK_INDENT_UNIT;

const STATEMENT_SNIPPETS: readonly KeywordSpec[] = [
	snippet('Option Explicit', 'Option Explicit', () => t('vba.completion.keyword.optionStatement')),
	snippet('Dim', 'Dim ${1:name} As ${2:Variant}', () => t('vba.completion.keyword.variableDeclaration')),
	snippet('Set', 'Set ${1:object} = ${2:value}', () => t('vba.completion.keyword.objectAssignment')),
	snippet('Let', 'Let ${1:variable} = ${2:value}', () => t('vba.completion.keyword.explicitValueAssignment')),
	snippet('LSet', 'LSet ${1:target} = ${2:value}', () => t('vba.completion.keyword.leftAlignStringAssignment')),
	snippet('RSet', 'RSet ${1:target} = ${2:value}', () => t('vba.completion.keyword.rightAlignStringAssignment')),
	snippet('ReDim', 'ReDim ${1:array}(${2:upperBound})', () => t('vba.completion.keyword.dynamicArrayAllocation')),
	snippet(
		'ReDim Preserve',
		'ReDim Preserve ${1:array}(${2:upperBound})',
		() => t('vba.completion.keyword.resizeDynamicArrayPreserve'),
		undefined,
		['redimpreserve'],
	),
	snippet('Exit Sub', 'Exit Sub', () => t('vba.completion.keyword.procedureExit')),
	snippet('Exit Function', 'Exit Function', () => t('vba.completion.keyword.functionExit')),
	snippet('Exit Property', 'Exit Property', () => t('vba.completion.keyword.propertyExit')),
	snippet('Exit For', 'Exit For', () => t('vba.completion.keyword.forLoopExit')),
	snippet('Exit Do', 'Exit Do', () => t('vba.completion.keyword.doLoopExit')),
	snippet('Call', 'Call ${1:ProcedureName}($0)', () => t('vba.completion.keyword.explicitProcedureCall')),
	snippet('GoTo', 'GoTo ${1:label}', () => t('vba.completion.keyword.branchToLabel')),
	snippet('GoSub', 'GoSub ${1:label}', () => t('vba.completion.keyword.branchToSubroutineLabel')),
	snippet('Resume', 'Resume ${1:label}', () => t('vba.completion.keyword.resumeAtLabel')),
	snippet('Resume Next', 'Resume Next', () => t('vba.completion.keyword.resumeNext')),
	snippet('Erase', 'Erase ${1:array}', () => t('vba.completion.keyword.eraseArray')),
	keyword('Stop', () => t('vba.completion.keyword.breakExecution')),
	snippet('On Error Resume Next', 'On Error Resume Next', () => t('vba.completion.keyword.errorHandlingStatement')),
	snippet('On Error GoTo 0', 'On Error GoTo 0', () => t('vba.completion.keyword.errorHandlingStatement')),
	snippet(
		'On Error GoTo Handler',
		blockText(
			'On Error GoTo ${1:ErrHandler}',
			I + '$0',
			I + 'Exit ${2|Sub,Function,Property|}',
			'${1:ErrHandler}:',
			I + 'MsgBox "Error " & Err.Number & ": " & Err.Description',
		),
		() => t('vba.completion.keyword.errorHandlerBlock'),
		undefined,
		['onerror'],
	),
	snippet('Debug.Print', 'Debug.Print ${1:value}$0', () => t('vba.completion.keyword.debugPrintStatement'), undefined, ['dp']),
	snippet(
		'errhandler',
		blockText(
			'On Error GoTo ErrHandler',
			'',
			"${1:' Body}",
			'',
			'CleanExit:',
			I + 'Exit ${2|Sub,Function,Property|}',
			'',
			'ErrHandler:',
			I + 'Debug.Print "Error " & Err.Number & ": " & Err.Description',
			I + 'Resume CleanExit',
			'$0',
		),
		() => t('vba.completion.keyword.errHandlerScaffold'),
	),
	snippet(
		'perfguard',
		blockText(
			'Dim prevUpdating As Boolean: prevUpdating = Application.ScreenUpdating',
			'Dim prevEvents As Boolean: prevEvents = Application.EnableEvents',
			'Dim prevCalc As XlCalculation: prevCalc = Application.Calculation',
			'On Error GoTo CleanExit',
			'Application.ScreenUpdating = False',
			'Application.EnableEvents = False',
			'Application.Calculation = xlCalculationManual',
			'',
			"${1:' Fast work here}",
			'',
			'CleanExit:',
			I + 'Application.Calculation = prevCalc',
			I + 'Application.EnableEvents = prevEvents',
			I + 'Application.ScreenUpdating = prevUpdating',
			'$0',
		),
		() => t('vba.completion.keyword.perfGuard'),
	),
	snippet(
		'propgetlet',
		blockText(
			'Private m${1:Name} As ${2:String}',
			'',
			'Public Property Get ${1:Name}() As ${2:String}',
			I + '${1:Name} = m${1:Name}',
			'End Property',
			'',
			'Public Property Let ${1:Name}(ByVal value As ${2:String})',
			I + 'm${1:Name} = value',
			'End Property$0',
		),
		() => t('vba.completion.keyword.propGetLet'),
	),
	snippet(
		'propgetset',
		blockText(
			'Private m${1:Item} As ${2:Object}',
			'',
			'Public Property Get ${1:Item}() As ${2:Object}',
			I + 'Set ${1:Item} = m${1:Item}',
			'End Property',
			'',
			'Public Property Set ${1:Item}(ByVal value As ${2:Object})',
			I + 'Set m${1:Item} = value',
			'End Property$0',
		),
		() => t('vba.completion.keyword.propGetSet'),
	),
	snippet(
		'dict',
		blockText(
			'Dim ${1:dict} As Object',
			'Set ${1:dict} = CreateObject("Scripting.Dictionary")',
			'Dim ${2:key} As Variant',
			'For Each ${2:key} In ${1:dict}.Keys',
			I + '${3:Debug.Print ${2:key}, ${1:dict}(${2:key})}',
			'Next ${2:key}$0',
		),
		() => t('vba.completion.keyword.dictLoop'),
	),
	snippet(
		'fso',
		blockText(
			'Dim ${1:fso} As Object',
			'Set ${1:fso} = CreateObject("Scripting.FileSystemObject")',
			'If ${1:fso}.FileExists(${2:filePath}) Then',
			I + '$0',
			'End If',
		),
		() => t('vba.completion.keyword.fsoScaffold'),
	),
	snippet(
		'adodb',
		blockText(
			'Dim conn As Object: Set conn = CreateObject("ADODB.Connection")',
			'Dim rs As Object: Set rs = CreateObject("ADODB.Recordset")',
			'conn.Open ${1:connString}',
			'rs.Open ${2:sql}, conn',
			'Do While Not rs.EOF',
			I + "${3:' Process rs.Fields(0).Value}",
			I + 'rs.MoveNext',
			'Loop',
			'rs.Close: conn.Close$0',
		),
		() => t('vba.completion.keyword.adodbQuery'),
	),
	snippet(
		'lastrow',
		blockText(
			'Dim ${1:lastRow} As Long',
			'${1:lastRow} = ${2:ws}.Cells(${2:ws}.Rows.Count, ${3:"A"}).End(xlUp).Row$0',
		),
		() => t('vba.completion.keyword.lastRow'),
	),
	snippet(
		'region',
		blockText("'@Region ${1:RegionName}", '$0', "'@End Region"),
		() => t('vba.completion.keyword.regionBlock'),
	),
];

const SINGLE_LINE_STATEMENT_LABELS: ReadonlySet<string> = new Set([
	'Set',
	'Let',
	'LSet',
	'RSet',
	'ReDim',
	'ReDim Preserve',
	'Exit Sub',
	'Exit Function',
	'Exit Property',
	'Exit For',
	'Exit Do',
	'Call',
	'GoTo',
	'GoSub',
	'Resume',
	'Resume Next',
	'Erase',
	'Stop',
	'On Error Resume Next',
	'On Error GoTo 0',
	'Debug.Print',
]);

const SINGLE_LINE_STATEMENT_SNIPPETS: readonly KeywordSpec[] =
	STATEMENT_SNIPPETS.filter((spec) => SINGLE_LINE_STATEMENT_LABELS.has(spec.label));

const MODIFIER_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Const', () => t('vba.completion.keyword.constantDeclaration')),
	keyword('Dim', () => t('vba.completion.keyword.variableDeclaration')),
	keyword('WithEvents', () => t('vba.completion.keyword.withEventsDeclaration')),
	snippet(
		'Declare PtrSafe Sub',
		'Declare PtrSafe Sub ${1:ProcedureName} Lib "${2:library}" (ByVal ${3:argument} As ${4:LongPtr})',
		() => t('vba.completion.keyword.declarePtrSafeSub'),
		undefined,
		['declareptrsafesub', 'ptrsafesub'],
	),
	snippet(
		'Declare PtrSafe Function',
		'Declare PtrSafe Function ${1:ProcedureName} Lib "${2:library}" (ByVal ${3:argument} As ${4:LongPtr}) As ${5:LongPtr}',
		() => t('vba.completion.keyword.declarePtrSafeFunction'),
		undefined,
		['declareptrsafefunction', 'ptrsafefunction'],
	),
	snippet(
		'Declare Sub',
		'Declare Sub ${1:ProcedureName} Lib "${2:library}" (ByVal ${3:argument} As ${4:Long})',
		() => t('vba.completion.keyword.declareSub'),
		undefined,
		['declaresub'],
	),
	snippet(
		'Declare Function',
		'Declare Function ${1:ProcedureName} Lib "${2:library}" (ByVal ${3:argument} As ${4:Long}) As ${5:Long}',
		() => t('vba.completion.keyword.declareFunction'),
		undefined,
		['declarefunction'],
	),
];

const OPTION_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Explicit', 'Option Explicit'),
	snippet('Base 0', 'Base 0', 'Option Base 0'),
	snippet('Base 1', 'Base 1', 'Option Base 1'),
	snippet('Compare Binary', 'Compare Binary', 'Option Compare Binary'),
	snippet('Compare Text', 'Compare Text', 'Option Compare Text'),
];

const OPTION_COMPARE_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Binary', 'Option Compare Binary'),
	keyword('Text', 'Option Compare Text'),
];

const ON_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Error', () => t('vba.completion.keyword.onErrorStatement')),
];

const ON_BRANCH_SNIPPETS: readonly KeywordSpec[] = [
	keyword('GoTo', () => t('vba.completion.keyword.onExpressionGoTo')),
	keyword('GoSub', () => t('vba.completion.keyword.onExpressionGoSub')),
];

const ON_ERROR_SNIPPETS: readonly KeywordSpec[] = [
	snippet('GoTo 0', 'GoTo 0', () => t('vba.completion.keyword.disableErrorHandler')),
	snippet('GoTo -1', 'GoTo -1', () => t('vba.completion.keyword.clearErrorState')),
	snippet('GoTo label', 'GoTo ${1:label}', () => t('vba.completion.keyword.branchToErrorHandlerLabel')),
	snippet('Resume Next', 'Resume Next', () => t('vba.completion.keyword.continueAfterError')),
];

const AS_SNIPPETS: readonly KeywordSpec[] = [
	keyword('As', () => t('vba.completion.keyword.declarationTypeClause')),
];

const PARAMETER_MODIFIER_SNIPPETS: readonly KeywordSpec[] = [
	keyword('ByVal', () => t('vba.completion.keyword.passByVal')),
	keyword('ByRef', () => t('vba.completion.keyword.passByRef')),
	keyword('Optional', () => t('vba.completion.keyword.optionalParameter')),
	keyword('ParamArray', () => t('vba.completion.keyword.paramArrayList')),
];

const PARAMETER_PASSING_SNIPPETS: readonly KeywordSpec[] = [
	keyword('ByVal', () => t('vba.completion.keyword.passByVal')),
	keyword('ByRef', () => t('vba.completion.keyword.passByRef')),
];

const THEN_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Then', () => t('vba.completion.keyword.ifConditionTerminator')),
];

const FOR_TO_SNIPPETS: readonly KeywordSpec[] = [
	keyword('To', () => t('vba.completion.keyword.forLoopUpperBound')),
];

const FOR_STEP_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Step', () => t('vba.completion.keyword.forLoopIncrement')),
];

const REDIM_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Preserve', () => t('vba.completion.keyword.preserveDynamicArrayValues')),
];

const SET_ASSIGNMENT_SNIPPETS: readonly KeywordSpec[] = [
	snippet('New', 'New ${1:ClassName}', () => t('vba.completion.keyword.objectCreationExpression')),
];

const TYPEOF_IS_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Is', () => t('vba.completion.keyword.isOperator')),
];

const CONDITIONAL_PREFIX_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Not', () => t('vba.completion.keyword.logicalNot')),
];

const EXPRESSION_PREFIX_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Not', () => t('vba.completion.keyword.logicalNot')),
	keyword('TypeOf', () => t('vba.completion.keyword.typeOfOperator')),
	keyword('AddressOf', () => t('vba.completion.keyword.addressOfOperator')),
	snippet('New', 'New ${1:ClassName}', () => t('vba.completion.keyword.objectCreationExpression')),
];

const CONDITIONAL_INFIX_SNIPPETS: readonly KeywordSpec[] = [
	keyword('And', () => t('vba.completion.keyword.logicalAnd')),
	keyword('Or', () => t('vba.completion.keyword.logicalOr')),
	keyword('Xor', () => t('vba.completion.keyword.logicalXor')),
	keyword('Eqv', () => t('vba.completion.keyword.logicalEqv')),
	keyword('Imp', () => t('vba.completion.keyword.logicalImp')),
	keyword('Mod', () => t('vba.completion.keyword.modOperator')),
	keyword('Like', () => t('vba.completion.keyword.likeOperator')),
];

const EXPRESSION_INFIX_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Is', () => t('vba.completion.keyword.isOperator')),
	...CONDITIONAL_INFIX_SNIPPETS,
];

const RESUME_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Next', 'Resume Next'),
];

const EXIT_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Sub', 'Exit Sub'),
	keyword('Function', 'Exit Function'),
	keyword('Property', 'Exit Property'),
	keyword('For', 'Exit For'),
	keyword('Do', 'Exit Do'),
];

const DO_SNIPPETS: readonly KeywordSpec[] = [
	snippet('While', 'While ${1:condition}', () => t('vba.completion.keyword.doWhileCondition')),
	snippet('Until', 'Until ${1:condition}', () => t('vba.completion.keyword.doUntilCondition')),
];

const LOOP_SNIPPETS: readonly KeywordSpec[] = [
	snippet('While', 'While ${1:condition}', () => t('vba.completion.keyword.loopWhileCondition')),
	snippet('Until', 'Until ${1:condition}', () => t('vba.completion.keyword.loopUntilCondition')),
];

const SELECT_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Case', 'Select Case'),
];

const CASE_SNIPPETS: readonly KeywordSpec[] = [
	keyword('Else', 'Case Else'),
	snippet('Is', 'Is ${1:operator} ${2:value}', () => t('vba.completion.keyword.caseIsComparison')),
];

const FOR_EACH_ITEM_SNIPPETS: readonly KeywordSpec[] = [
	keyword('In', () => t('vba.completion.keyword.forEachInCollection')),
];

const IF_BRANCH_SNIPPETS: readonly KeywordSpec[] = [
	snippet('ElseIf', 'ElseIf ${1:condition} Then', () => t('vba.completion.keyword.elseIfBranch')),
	keyword('Else', () => t('vba.completion.keyword.elseBranch')),
];

const SELECT_BRANCH_SNIPPETS: readonly KeywordSpec[] = [
	snippet('Case', 'Case ${1:value}', () => t('vba.completion.keyword.selectCaseBranch')),
	snippet('Case Is', 'Case Is ${1:operator} ${2:value}', () => t('vba.completion.keyword.selectCaseComparisonBranch')),
	keyword('Case Else', () => t('vba.completion.keyword.selectCaseFallbackBranch')),
];

const DO_CLOSE_SNIPPETS: readonly KeywordSpec[] = [
	snippet('Loop Until', 'Loop Until ${1:condition}', () => t('vba.completion.keyword.closeDoUntil')),
	snippet('Loop While', 'Loop While ${1:condition}', () => t('vba.completion.keyword.closeDoWhile')),
];

const DIRECTIVE_END_SNIPPETS: readonly KeywordSpec[] = [
	keyword('If', '#End If'),
];

const DIRECTIVE_SNIPPETS: readonly KeywordSpec[] = [
	snippet('#Const', '#Const ${1:name} = ${2:value}', () => t('vba.completion.keyword.conditionalConst')),
	snippet(
		'#If VBA7 Then',
		blockText('#If VBA7 Then', I + '$0', '#End If'),
		() => t('vba.completion.keyword.vba7Block'),
		undefined,
		['vba7', 'ifvba7'],
	),
	snippet(
		'#If Win64 Then',
		blockText('#If Win64 Then', I + '$0', '#End If'),
		() => t('vba.completion.keyword.win64Block'),
		undefined,
		['win64', 'ifwin64'],
	),
	// Microsoft PtrSafe guidance recommends #If VBA7 for compatibility with VBA6
	// and PtrSafe + LongPtr for pointer/handle-sized values in VBA7.
	snippet(
		'#If VBA7 Declare Sub',
		blockText(
			'#If VBA7 Then',
			'Public Declare PtrSafe Sub ${1:ProcedureName} Lib "${2:library}" (ByVal ${3:argument} As ${4:LongPtr})',
			'#Else',
			'Public Declare Sub ${1/(.*)/$1/} Lib "${2/(.*)/$1/}" (ByVal ${3/(.*)/$1/} As ${5:Long})',
			'#End If',
		),
		() => t('vba.completion.keyword.vba7DeclareSub'),
		undefined,
		['vba7declare', 'vba7declaresub', 'ptrsafedeclare'],
	),
	snippet(
		'#If VBA7 Declare Function',
		blockText(
			'#If VBA7 Then',
			'Public Declare PtrSafe Function ${1:ProcedureName} Lib "${2:library}" (ByVal ${3:argument} As ${4:LongPtr}) As ${5:LongPtr}',
			'#Else',
			'Public Declare Function ${1/(.*)/$1/} Lib "${2/(.*)/$1/}" (ByVal ${3/(.*)/$1/} As ${6:Long}) As ${7:Long}',
			'#End If',
		),
		() => t('vba.completion.keyword.vba7DeclareFunction'),
		undefined,
		['vba7declarefunction', 'ptrsafefunctiondeclare'],
	),
	keyword('#ElseIf', () => t('vba.completion.keyword.conditionalBranch')),
	keyword('#Else', () => t('vba.completion.keyword.conditionalBranch')),
	keyword('#End If', () => t('vba.completion.keyword.endConditionalBlock')),
];

export function resolveKeywordCompletions(
	source: string,
	offset: number,
	options: KeywordCompletionOptions = {},
): KeywordCompletionResult {
	const ctx = completionContext(source, offset);
	if (!ctx) {
		return { items: [], exclusive: false };
	}
	const blockLayout = options.blockLayout;

	const first = word(ctx.prefix[0]);
	const second = word(ctx.prefix[1]);
	const statementPrefix = statementPrefixBeforeCursor(ctx.prefix, ctx.prefix.length - 1, ctx.statementStart);
	const inSingleLineIfBranch = first === 'if' && statementPrefix.length < ctx.prefix.length;
	const activePrefix = inSingleLineIfBranch ? statementPrefix : ctx.prefix;
	const activeFirst = word(activePrefix[0]);
	const activeSecond = word(activePrefix[1]);
	if (!inSingleLineIfBranch && first === 'option') {
		if (second === 'compare') {
			return complete(OPTION_COMPARE_SNIPPETS, ctx.partial, true);
		}
		return complete(OPTION_SNIPPETS, ctx.partial, true);
	}
	if (!inSingleLineIfBranch && first === 'end') {
		return complete(endCompletions(source, ctx.statementStart), ctx.partial, true);
	}
	if (activeFirst === 'on') {
		if (activeSecond === 'error') {
			return complete(ON_ERROR_SNIPPETS, ctx.partial, true);
		}
		if (activePrefix.length === 1) {
			return complete(ON_SNIPPETS, ctx.partial, true);
		}
		if (isOnExpressionBranchContext(activePrefix)) {
			return completeNarrow(ON_BRANCH_SNIPPETS, ctx.partial);
		}
		return { items: [], exclusive: false };
	}
	if (isTypeOfNeedsIsContext(statementPrefix, canEndExpression)) {
		const isResult = completeNarrow(TYPEOF_IS_SNIPPETS, ctx.partial);
		if (isResult.items.length > 0) {
			return isResult;
		}
	}
	if (isThenContext(ctx)) {
		const thenResult = completeNarrow(THEN_SNIPPETS, ctx.partial);
		if (thenResult.items.length > 0) {
			return thenResult;
		}
	}
	if (activeFirst === 'resume' && activePrefix.length === 1) {
		return complete(RESUME_SNIPPETS, ctx.partial, false);
	}
	if (activeFirst === 'exit' && activePrefix.length === 1) {
		return complete(EXIT_SNIPPETS, ctx.partial, true);
	}
	if (!inSingleLineIfBranch && first === 'do' && ctx.prefix.length === 1) {
		return complete(DO_SNIPPETS, ctx.partial, true);
	}
	if (!inSingleLineIfBranch && first === 'loop' && ctx.prefix.length === 1) {
		return complete(LOOP_SNIPPETS, ctx.partial, true);
	}
	if (!inSingleLineIfBranch && first === 'select' && ctx.prefix.length === 1) {
		return complete(SELECT_SNIPPETS, ctx.partial, true);
	}
	if (!inSingleLineIfBranch && first === 'case' && ctx.prefix.length === 1) {
		return complete(CASE_SNIPPETS, ctx.partial, false);
	}
	if (!inSingleLineIfBranch && first === 'for' && second === 'each' && ctx.prefix.length === 3) {
		return complete(FOR_EACH_ITEM_SNIPPETS, ctx.partial, true);
	}
	const forCountingCompletion = !inSingleLineIfBranch ? forCountingCompletionKind(ctx) : undefined;
	if (forCountingCompletion === 'to') {
		const toResult = completeNarrow(FOR_TO_SNIPPETS, ctx.partial);
		if (toResult.items.length > 0) {
			return toResult;
		}
	}
	if (forCountingCompletion === 'step') {
		const stepResult = completeNarrow(FOR_STEP_SNIPPETS, ctx.partial);
		if (stepResult.items.length > 0) {
			return stepResult;
		}
	}
	if (activeFirst === 'redim' && activePrefix.length === 1) {
		return complete(REDIM_SNIPPETS, ctx.partial, false);
	}
	const parameterModifierSnippets = parameterModifierSnippetsForContext(ctx);
	if (parameterModifierSnippets) {
		return complete(parameterModifierSnippets, ctx.partial, false);
	}
	if (isDeclarationAsContext(ctx) || isParameterAsContext(ctx) || isReturnAsContext(ctx)) {
		return complete(AS_SNIPPETS, ctx.partial, false);
	}
	if (isSetAssignmentValueContext(statementPrefix)) {
		return complete(SET_ASSIGNMENT_SNIPPETS, ctx.partial, false);
	}
	if (inSingleLineIfBranch && statementPrefix.length === 0 && ctx.partial.length > 0) {
		return complete(SINGLE_LINE_STATEMENT_SNIPPETS, ctx.partial, false);
	}
	if (first === '#') {
		if (second === 'end') {
			return complete(DIRECTIVE_END_SNIPPETS, ctx.partial, true);
		}
		if (ctx.prefix.length === 1) {
			return complete(directiveSnippets(blockLayout), ctx.partial, true);
		}
	}
	if (ctx.prefix.length === 1 && isAccessModifier(first)) {
		return complete(modifierSnippets(blockLayout), ctx.partial, true);
	}
	if (ctx.partial.length > 0 && statementPrefix.length > 0) {
		const inConditional = isConditionalCompilationExpressionContext(statementPrefix);
		if (isValueLiteralCompletionContext(ctx.prefix, ctx.prefix.length - 1, statementPrefix)) {
			const prefixResult = complete(
				inConditional ? CONDITIONAL_PREFIX_SNIPPETS : EXPRESSION_PREFIX_SNIPPETS,
				ctx.partial,
				false,
			);
			if (prefixResult.items.length > 0) {
				return prefixResult;
			}
		} else if (isExpressionInfixContext(statementPrefix, inConditional, canEndExpression)) {
			const infixResult = complete(
				inConditional ? CONDITIONAL_INFIX_SNIPPETS : EXPRESSION_INFIX_SNIPPETS,
				ctx.partial,
				false,
			);
			if (infixResult.items.length > 0) {
				return infixResult;
			}
		}
	}
	if (ctx.atStatementStart) {
		// Ordinary symbol prefixes cannot match any context-sensitive block row.
		// Avoid scanning a large module (twice) for rows we would discard.
		const closers = blockRowsMayMatch(ctx.partial) ? openBlockClosers(source, ctx.statementStart) : [];
		const close = closingCompletion(closers);
		const branchSnippets = branchSnippetsBefore(closers);
		const snippets = statementSnippets(blockLayout);
		return complete(close ? [close, ...branchSnippets, ...snippets] : [...branchSnippets, ...snippets], ctx.partial, false);
	}
	return { items: [], exclusive: false };
}

/**
 * A keyword snippet as the editor inserts it, which keeps its whitespace as
 * given: each tab the template indents with becomes one level of the editor's
 * indentation, and each line but empty ones takes the current line's indent.
 */
/**
 * Indents interior empty padding lines inside a multi-line completion snippet
 * so they match the surrounding block's indentation (#537).
 *
 * Sibling procedure/property headers and top-level label sections (such as
 * `ErrHandler:` / `CleanExit:`) separate at the shallower sibling indent;
 * interior padding lines inside a block use the deeper enclosing block indent.
 */
export function indentSnippetBlankLines(insertText: string): string {
	if (!insertText.includes('\n')) {
		return insertText;
	}
	const eol = insertText.includes('\r\n') ? '\r\n' : '\n';
	const lines = insertText.split(eol);
	if (lines.length < 3) {
		return insertText;
	}

	const indentOf = (line: string): string => /^[ \t]*/.exec(line)?.[0] ?? '';
	let changed = false;

	for (let i = 1; i < lines.length - 1; i++) {
		if (lines[i] !== '') {
			continue;
		}

		let prevIndent = '';
		for (let p = i - 1; p >= 0; p--) {
			if (lines[p].trim().length > 0) {
				prevIndent = indentOf(lines[p]);
				break;
			}
		}

		let nextIndent = '';
		let nextNonEmpty = '';
		for (let n = i + 1; n < lines.length; n++) {
			const trimmed = lines[n].trim();
			if (trimmed.length > 0) {
				nextIndent = indentOf(lines[n]);
				nextNonEmpty = trimmed;
				break;
			}
		}

		const isSectionBoundary =
			nextIndent.length < prevIndent.length &&
			(/^(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\b/i.test(
				nextNonEmpty,
			) ||
				/^[\p{L}_][\p{L}\p{N}\p{M}_]*:\s*$/u.test(nextNonEmpty));

		const target = isSectionBoundary
			? nextIndent
			: prevIndent.length >= nextIndent.length
				? prevIndent
				: nextIndent;
		if (target.length > 0) {
			lines[i] = target;
			changed = true;
		}
	}

	return changed ? lines.join(eol) : insertText;
}

export function materializeKeywordSnippet(
	insertText: string,
	baseIndent: string,
	indentUnit: string = I,
): string {
	const converted = indentUnit === I
		? insertText
		: insertText.replace(/^\t+/gm, (tabs) => indentUnit.repeat(tabs.length));
	const indented = indentSnippetBlankLines(converted);
	if (!baseIndent) {
		return indented;
	}
	return indented.replace(/\n(?!$)/g, `\n${baseIndent}`);
}

function completionContext(source: string, offset: number): CompletionContext | undefined {
	const cursor = completionLineCursorContext(source, offset);
	if (cursor.inComment || cursor.inString) {
		return undefined;
	}

	const statementStart = cursor.statementStart;
	const statementTokens = cursor.tokens
		.filter((token) => token.start >= statementStart && token.kind !== 'comment' && token.kind !== 'newline' && token.kind !== 'colon');
	let partial = '';
	if (cursor.partialToken && statementTokens[statementTokens.length - 1] === cursor.partialToken) {
		partial = cursor.partialToken.rawText;
		statementTokens.pop();
	}

	const prefix = statementTokens;
	const atStatementStart = prefix.length === 0;
	return { partial, prefix, atStatementStart, statementStart };
}

function statementSnippets(layout: VbaSmartBlockLayout | undefined): readonly KeywordSpec[] {
	return [
		...vbaSmartBlockSnippetsFor('statement', layout).map(keywordSpecFromSmartBlock),
		...STATEMENT_SNIPPETS,
	];
}

function modifierSnippets(layout: VbaSmartBlockLayout | undefined): readonly KeywordSpec[] {
	return [
		...vbaSmartBlockSnippetsFor('modifier', layout).map(keywordSpecFromSmartBlock),
		...MODIFIER_SNIPPETS,
	];
}

function directiveSnippets(layout: VbaSmartBlockLayout | undefined): readonly KeywordSpec[] {
	return [
		...vbaSmartBlockSnippetsFor('directive', layout).map(keywordSpecFromSmartBlock),
		...DIRECTIVE_SNIPPETS,
	];
}

function complete(
	specs: readonly KeywordSpec[],
	partial: string,
	exclusive: boolean,
): KeywordCompletionResult {
	const lower = partial.toLowerCase();
	const explicitAliasMatches = specs.filter((spec) => exactAliasMatch(spec, lower));
	const candidates = explicitAliasMatches.length > 0
		? explicitAliasMatches
		: specs.filter((spec) => matchesPartial(spec, lower));
	const items = candidates
		.map((spec, index) => ({
			label: spec.label,
			kind: spec.kind ?? 'keyword',
			detail: typeof spec.detail === 'function' ? spec.detail() : spec.detail,
			insertText: spec.insertText ?? spec.label,
			filterText: spec.filterText ?? spec.label,
			documentation: typeof spec.documentation === 'function' ? spec.documentation() : spec.documentation,
			sortText: spec.sortText ?? `${index.toString().padStart(3, '0')}:${spec.label}`,
		}));
	return { items, exclusive };
}

function completeNarrow(
	specs: readonly KeywordSpec[],
	partial: string,
): KeywordCompletionResult {
	const result = complete(specs, partial, true);
	return result.items.length > 0
		? result
		: { items: [], exclusive: false };
}

function exactAliasMatch(spec: KeywordSpec, lowerPartial: string): boolean {
	return (spec.matchText ?? []).some((alias) => alias.toLowerCase() === lowerPartial);
}

function matchesPartial(spec: KeywordSpec, lowerPartial: string): boolean {
	if (!lowerPartial) {
		return true;
	}
	const compactPartial = compactKeywordText(lowerPartial);
	const candidates = [
		spec.label,
		spec.filterText,
		spec.insertText,
		...(spec.matchText ?? []),
	].filter((candidate): candidate is string => Boolean(candidate));
	return candidates.some((candidate) => {
		const lower = candidate.toLowerCase();
		return lower.startsWith(lowerPartial) || compactKeywordText(lower).startsWith(compactPartial);
	});
}

function compactKeywordText(text: string): string {
	return text.replace(/\s+/g, '');
}

function isThenContext(ctx: CompletionContext): boolean {
	const first = word(ctx.prefix[0]);
	const second = word(ctx.prefix[1]);
	if ((first === 'if' || first === 'elseif') && ctx.prefix.length > 1) {
		return !containsWord(ctx.prefix, 'then') && canEndExpression(ctx.prefix[ctx.prefix.length - 1]);
	}
	if (first === '#' && (second === 'if' || second === 'elseif') && ctx.prefix.length > 2) {
		return !containsWord(ctx.prefix, 'then') && canEndExpression(ctx.prefix[ctx.prefix.length - 1]);
	}
	return false;
}

function isOnExpressionBranchContext(prefix: readonly VbaToken[]): boolean {
	if (word(prefix[0]) !== 'on') {
		return false;
	}
	if (containsWord(prefix, 'goto') || containsWord(prefix, 'gosub')) {
		return false;
	}
	return prefix.length > 1 && canEndExpression(prefix[prefix.length - 1]);
}

function forCountingCompletionKind(ctx: CompletionContext): 'to' | 'step' | undefined {
	if (word(ctx.prefix[0]) !== 'for' || word(ctx.prefix[1]) === 'each') {
		return undefined;
	}
	const eqIndex = ctx.prefix.findIndex((token) => token.rawText === '=');
	if (eqIndex < 2) {
		return undefined;
	}
	const toIndex = findWordIndex(ctx.prefix, 'to', eqIndex + 1);
	if (toIndex < 0) {
		return hasExpressionAfter(ctx.prefix, eqIndex) ? 'to' : undefined;
	}
	if (findWordIndex(ctx.prefix, 'step', toIndex + 1) >= 0) {
		return undefined;
	}
	return hasExpressionAfter(ctx.prefix, toIndex) ? 'step' : undefined;
}

function hasExpressionAfter(tokens: readonly VbaToken[], index: number): boolean {
	return tokens.length > index + 1 && canEndExpression(tokens[tokens.length - 1]);
}

function isDeclarationAsContext(ctx: CompletionContext): boolean {
	const nameStart = declarationNameStart(ctx.prefix);
	if (nameStart === undefined) {
		return false;
	}
	return declarationSegmentNeedsAs(ctx.prefix, nameStart);
}

function declarationNameStart(tokens: readonly VbaToken[]): number | undefined {
	let i = 0;
	while (isDeclarationPrefixModifier(word(tokens[i]))) {
		i += 1;
	}
	const head = word(tokens[i]);
	if (head === 'dim' || head === 'const' || head === 'static') {
		return i + 1;
	}
	if (i > 0 && isNameLike(tokens[i])) {
		return i;
	}
	return undefined;
}

function declarationSegmentNeedsAs(tokens: readonly VbaToken[], nameStart: number): boolean {
	const comma = lastRawIndex(tokens, ',', nameStart);
	const segmentStart = comma >= 0 ? comma + 1 : nameStart;
	const segment = tokens.slice(segmentStart);
	if (segment.length === 0 || containsWord(segment, 'as')) {
		return false;
	}
	return segment.some(isNameLike) && canEndDeclarator(segment[segment.length - 1]);
}

function parameterModifierSnippetsForContext(ctx: CompletionContext): readonly KeywordSpec[] | undefined {
	const segment = currentParameterSegment(ctx.prefix);
	if (!segment || containsWord(segment, 'as')) {
		return undefined;
	}
	const words = segment.map(word).filter(Boolean);
	if (words.length === 0) {
		return PARAMETER_MODIFIER_SNIPPETS;
	}
	if (words.length === 1 && words[0] === 'optional') {
		return PARAMETER_PASSING_SNIPPETS;
	}
	return undefined;
}

function isParameterAsContext(ctx: CompletionContext): boolean {
	const segment = currentParameterSegment(ctx.prefix);
	if (!segment || segment.length === 0 || containsWord(segment, 'as')) {
		return false;
	}
	const nameTokens = segment.filter((token) => !isParameterModifier(word(token)));
	return nameTokens.some(isNameLike) && canEndDeclarator(segment[segment.length - 1]);
}

function currentParameterSegment(tokens: readonly VbaToken[]): readonly VbaToken[] | undefined {
	const open = lastUnclosedParenIndex(tokens);
	if (open < 0 || !hasProcedureHeaderBefore(tokens, open)) {
		return undefined;
	}
	const comma = lastRawIndex(tokens, ',', open + 1);
	const start = comma >= 0 ? comma + 1 : open + 1;
	return tokens.slice(start);
}

function isReturnAsContext(ctx: CompletionContext): boolean {
	const close = lastRawIndex(ctx.prefix, ')');
	if (close < 0 || close !== ctx.prefix.length - 1) {
		return false;
	}
	const beforeClose = ctx.prefix.slice(0, close);
	if (!hasReturnableProcedureHeader(beforeClose)) {
		return false;
	}
	return !containsWord(ctx.prefix.slice(close + 1), 'as');
}

function hasProcedureHeaderBefore(tokens: readonly VbaToken[], openIndex: number): boolean {
	const beforeOpen = tokens.slice(0, openIndex);
	return (
		containsWord(beforeOpen, 'sub') ||
		containsWord(beforeOpen, 'function') ||
		containsWord(beforeOpen, 'property') ||
		containsWord(beforeOpen, 'declare')
	);
}

function hasReturnableProcedureHeader(tokens: readonly VbaToken[]): boolean {
	if (containsWord(tokens, 'function')) {
		return true;
	}
	const propertyIndex = findWordIndex(tokens, 'property');
	return propertyIndex >= 0 && word(tokens[propertyIndex + 1]) === 'get';
}

function lastUnclosedParenIndex(tokens: readonly VbaToken[]): number {
	const stack: number[] = [];
	for (let i = 0; i < tokens.length; i += 1) {
		const raw = tokens[i].rawText;
		if (raw === '(') {
			stack.push(i);
		} else if (raw === ')') {
			stack.pop();
		}
	}
	return stack[stack.length - 1] ?? -1;
}

function lastRawIndex(tokens: readonly VbaToken[], rawText: string, start = 0): number {
	for (let i = tokens.length - 1; i >= start; i -= 1) {
		if (tokens[i].rawText === rawText) {
			return i;
		}
	}
	return -1;
}

function findWordIndex(tokens: readonly VbaToken[], target: string, start = 0): number {
	for (let i = start; i < tokens.length; i += 1) {
		if (word(tokens[i]) === target) {
			return i;
		}
	}
	return -1;
}

function containsWord(tokens: readonly VbaToken[], target: string): boolean {
	return findWordIndex(tokens, target) >= 0;
}

function canEndExpression(token: VbaToken | undefined): boolean {
	if (!token) {
		return false;
	}
	return (
		isNameLike(token) ||
		isExpressionEndingKeyword(word(token)) ||
		token.kind === 'integerLiteral' ||
		token.kind === 'floatLiteral' ||
		token.kind === 'dateLiteral' ||
		token.kind === 'stringLiteral' ||
		token.rawText === ')'
	);
}

function isExpressionEndingKeyword(wordText: string): boolean {
	return (
		wordText === 'empty' ||
		wordText === 'false' ||
		wordText === 'me' ||
		wordText === 'nothing' ||
		wordText === 'null' ||
		wordText === 'true'
	);
}

function canEndDeclarator(token: VbaToken | undefined): boolean {
	return canEndExpression(token);
}

function isDeclarationPrefixModifier(wordText: string): boolean {
	return wordText === 'private' || wordText === 'public' || wordText === 'friend' || wordText === 'global';
}

function isParameterModifier(wordText: string): boolean {
	return (
		wordText === 'byval' ||
		wordText === 'byref' ||
		wordText === 'optional' ||
		wordText === 'paramarray'
	);
}

function isNameLike(token: VbaToken | undefined): boolean {
	return Boolean(token && (
		token.kind === 'identifier' ||
		token.kind === 'bracketedIdentifier'
	));
}

function endCompletions(source: string, statementStart: number): KeywordSpec[] {
	const stack = openBlockClosers(source, statementStart);
	const top = stack[stack.length - 1];
	if (top?.startsWith('End ')) {
		return [keyword(top.slice(4), top, '0:0')];
	}
	if (top) {
		return [];
	}
	return [
		keyword('If', 'End If'),
		keyword('Sub', 'End Sub'),
		keyword('Function', 'End Function'),
		keyword('Property', 'End Property'),
		keyword('Select', 'End Select'),
		keyword('With', 'End With'),
		keyword('Type', 'End Type'),
		keyword('Enum', 'End Enum'),
	];
}

function blockRowsMayMatch(partial: string): boolean {
	const lower = partial.toLowerCase();
	const compact = compactKeywordText(lower);
	// Next can include an arbitrary iterator name. Allow longer prefixes too,
	// so compact spellings such as Nextitem still reach the actual matcher.
	return Object.values(CLOSE_PHRASE).some(closer => {
		const candidate = compactKeywordText(closer.toLowerCase());
		return candidate.startsWith(compact) || compact.startsWith(candidate);
	}) || [...IF_BRANCH_SNIPPETS, ...SELECT_BRANCH_SNIPPETS, ...DO_CLOSE_SNIPPETS]
		.some(spec => matchesPartial(spec, lower));
}

function branchSnippetsBefore(stack: readonly string[]): readonly KeywordSpec[] {
	const top = stack[stack.length - 1];
	if (top === 'End If') {
		return IF_BRANCH_SNIPPETS;
	}
	if (top === 'End Select') {
		return SELECT_BRANCH_SNIPPETS;
	}
	if (top === 'Loop') {
		return DO_CLOSE_SNIPPETS;
	}
	return [];
}

function closingCompletion(closers: readonly string[]): KeywordSpec | undefined {
	const closer = closers[closers.length - 1];
	return closer ? keyword(closer, () => t('vba.completion.keyword.closeBlock', { closer }), '000:close') : undefined;
}

// Editing the current partial statement does not change its enclosing blocks.
// Bound the retained prefixes; a change before the statement selects a new key.
const blockCloserCache: { prefix: string; closers: string[] }[] = [];

function openBlockClosers(source: string, statementStart: number): string[] {
	const prefix = source.slice(0, statementStart);
	const index = blockCloserCache.findIndex(entry => entry.prefix === prefix);
	if (index >= 0) {
		const [entry] = blockCloserCache.splice(index, 1);
		entry.prefix = prefix;
		blockCloserCache.unshift(entry);
		return entry.closers;
	}
	const closers = openSmartBlockClosersBefore(prefix, prefix.length);
	blockCloserCache.unshift({ prefix, closers });
	if (blockCloserCache.length > 4) { blockCloserCache.pop(); }
	return closers;
}

function word(token: VbaToken | undefined): string {
	return token ? (token.canonicalText ?? token.rawText).toLowerCase() : '';
}

function isAccessModifier(wordText: string): boolean {
	return (
		wordText === 'private' ||
		wordText === 'public' ||
		wordText === 'friend' ||
		wordText === 'global' ||
		wordText === 'static'
	);
}

function keyword(label: string, detail: string | (() => string), sortText?: string): KeywordSpec {
	return { label, insertText: label, detail, sortText, kind: 'keyword' };
}

function keywordSpecFromSmartBlock(spec: VbaSmartBlockSnippetSpec): KeywordSpec {
	return snippet(
		spec.label,
		spec.insertText,
		spec.detail,
		undefined,
		spec.matchText,
	);
}

function blockText(...lines: string[]): string {
	return lines.join('\n');
}

function snippet(
	label: string,
	insertText: string,
	detail: string | (() => string),
	sortText?: string,
	matchText?: readonly string[],
): KeywordSpec {
	return {
		label,
		insertText,
		filterText: label,
		matchText,
		detail,
		sortText,
		kind: 'snippet',
	};
}
