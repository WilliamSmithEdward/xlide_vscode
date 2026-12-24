// First half of the diagnostics rule registry (lexical, duplicate, declaration,
// statement-form, expression, and array rules in historical invocation order).

import { ownObjectMemberNames, type PushFn, type RulePassContext } from './analysisContext';
import type { DiagnosticRuleEntry } from './registryTypes';
import {
	checkInvalidLineContinuations,
	checkUnterminatedStrings,
} from './rules/lexical';
import {
	checkAmbiguousBareProcedureCalls,
	checkAmbiguousEnumMemberReferences,
	checkDuplicateDeclarations,
	checkDuplicateEnumMembers,
	checkDuplicateModuleMembers,
	checkDuplicateProcedures,
	checkDuplicateTypeFields,
	checkEnumMemberNameClash,
	checkVariableProcedureNameClash,
} from './rules/duplicates';
import {
	checkDimInitializer,
	checkDuplicateOptions,
	checkEmptyType,
	checkIdentifierTooLong,
	checkInvalidIdentifierStarts,
	checkModuleDeclarationsAfterProcedures,
	checkModuleDeclarationsInProcedureBodies,
	checkModuleLevelStatementsOutsideProcedures,
	checkModuleName,
	checkNonConstantConstValues,
	checkNonConstantEnumMemberValues,
	checkNonConstantParameterDefaults,
	checkOptionPlacement,
	checkOptionStatementForm,
	checkParameterDefaultValues,
	checkParameterOrder,
	checkProcedureHeader,
	checkPropertyAccessorSignatures,
	checkPropertySetterValueParameters,
	checkReservedDeclarationNames,
	checkTooManyParameters,
	checkUdtParameterConstraints,
} from './rules/declarations';
import { checkConstAssignment } from './rules/assignments';
import {
	checkBuiltinsReadBare,
	checkOptionExplicit,
	checkUndeclaredVariables,
} from './rules/undeclared';
import {
	checkArrayDeclarationBounds,
	checkIndexedNextCounters,
	checkInvalidRedimTargets,
	checkRedimImpossibleBounds,
	checkRedimPreserveDimensions,
	checkRedimTypeChange,
	checkUnallocatedDynamicArrayAccess,
} from './rules/arrays';
import { checkHandlerFlow } from './rules/handlerFlow';
import { checkFileStatements } from './rules/fileStatements';
import { checkEmptyFilePaths } from './rules/filePaths';
import { checkOverflow } from './rules/overflow';
import { checkHostArguments } from './rules/hostArguments';
import { checkCollectionState } from './rules/collectionState';
import { checkDictionaryState } from './rules/dictionaryState';
import { checkDocumentNames } from './rules/documentNames';
import { checkExcelSessionState } from './rules/excelSessionState';
import { checkErrorValues } from './rules/errorValues';
import { checkAccessData } from './rules/accessData';
import { checkLateBoundObjects } from './rules/lateBoundObjects';
import { checkByNameCalls } from './rules/byNameCalls';
import { checkVariantValueMisuse } from './rules/variantValues';
import { checkRuntimeMemberNotFound } from './rules/lateBoundMembers';
import { checkFormContents } from './rules/formContents';
import { checkClassInstanceValues } from './rules/classInstanceValues';
import { checkConditionValues } from './rules/conditionValues';
import { checkLockedArrays } from './rules/lockedArrays';
import { checkDeletedObjects } from './rules/deletedObjects';
import { checkDeletedSettings } from './rules/deletedSettings';
import { checkObjectDefaultValues } from './rules/objectValues';
import { checkEventHandlerSignatures } from './rules/eventHandlerSignatures';
import { checkDeclarationForms } from './rules/declarationForms';
import { checkLineContinuationLimits } from './rules/lineContinuations';
import { checkImplementsMembers } from './rules/implementsMembers';
import { checkStatementForms } from './rules/statementForms';
import { checkVbaLibraryMembers } from './rules/vbaLibraryMembers';
import { checkStrayCharacters } from './rules/strayTokens';
import { checkDirectiveForms } from './rules/directiveForms';
import { checkMalformedLines } from './rules/malformedLines';
import { checkParentheses } from './rules/parentheses';
import {
	checkDivisionByZeroExpressions,
	checkInvalidExpressionSyntax,
	checkStringArithmeticOperands,
	checkUnbalancedParens,
} from './rules/expressions';
import { checkLocalDeclarationOrder } from './rules/localDeclarationOrder';
import { checkPastedAttributes } from './rules/pastedAttribute';
import { checkRefusedDeclarations } from './rules/refusedDeclarations';
import { checkStatementTypes } from './rules/statementTypes';

/**
 * `push` for a rule that reads the raw text rather than the parse: the VBE
 * does not lex an inactive `#If` branch, so an unclosed string or a
 * continuation into a blank line there compiles (issue #234, measured in
 * Excel 16.0).
 */
function activeOnly(ctx: RulePassContext, push: PushFn): PushFn {
	const activity = ctx.activity;
	return activity ? (code, message, span, ...rest) => {
		if (!activity.isInactive(span)) {
			push(code, message, span, ...rest);
		}
	} : push;
}

export const REGISTRY_STRUCTURE_RULES: readonly DiagnosticRuleEntry[] = [
	{
		name: 'unterminatedStrings',
		run: (ctx, push) => checkUnterminatedStrings(ctx.source, activeOnly(ctx, push)),
	},
	{
		name: 'invalidLineContinuations',
		run: (ctx, push) => checkInvalidLineContinuations(ctx.source, activeOnly(ctx, push)),
	},
	{
		name: 'duplicateProcedures',
		run: (ctx, push) => checkDuplicateProcedures(ctx.symbols.root.children ?? [], ctx.activity, push),
	},
	{
		name: 'duplicateDeclarations',
		run: (ctx, push) => checkDuplicateDeclarations(ctx.symbols.root.children ?? [], ctx.activity, push),
	},
	{
		name: 'variableProcedureNameClash',
		run: (ctx, push) => checkVariableProcedureNameClash(ctx.symbols.root.children ?? [], ctx.activity, push),
	},
	{
		name: 'enumMemberNameClash',
		run: (ctx, push) => checkEnumMemberNameClash(ctx.symbols.root.children ?? [], ctx.activity, push),
	},
	{
		name: 'duplicateModuleMembers',
		run: (ctx, push) => checkDuplicateModuleMembers(ctx.symbols.root.children ?? [], ctx.activity, push),
	},
	{
		name: 'duplicateEnumMembers',
		run: (ctx, push) => checkDuplicateEnumMembers(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'duplicateTypeFields',
		run: (ctx, push) => checkDuplicateTypeFields(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'emptyType',
		run: (ctx, push) => checkEmptyType(ctx.mod, ctx.activity, push),
	},
	{
		name: 'refusedDeclarations',
		run: (ctx, push) => checkRefusedDeclarations(ctx.source, ctx.mod, ctx.moduleKind, ctx.activity, push),
	},
	{
		name: 'redimTypeChange',
		procedureStatements: (ctx, push) => checkRedimTypeChange(ctx.source, ctx.mod, ctx.activity, push, ctx.symbols, ctx.opts.projectTypes, ctx.memberCtx.model),
	},
	{
		name: 'tooManyParameters',
		run: (ctx, push) => checkTooManyParameters(ctx.mod, ctx.moduleKind, ctx.activity, push),
	},
	{
		name: 'identifierTooLong',
		run: (ctx, push) => checkIdentifierTooLong(ctx.mod, ctx.activity, push),
	},
	{
		name: 'udtParameterConstraints',
		run: (ctx, push) => checkUdtParameterConstraints(ctx.mod, ctx.activity, push),
	},
	{
		name: 'ambiguousBareProcedureCalls',
		procedureStatements: (ctx, push) => checkAmbiguousBareProcedureCalls(
			ctx.source,
			ctx.symbols,
			ctx.moduleName,
			ctx.opts.projectProcedures,
			ctx.opts.projectVisibleSymbols,
			push,
		),
	},
	{
		name: 'ambiguousEnumMemberReferences',
		run: (ctx, push) => checkAmbiguousEnumMemberReferences(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.activity,
			ctx.moduleName,
			ctx.opts.knownProcedures,
			ctx.opts.projectProcedures,
			ctx.opts.projectClassMembers,
			ctx.opts.projectVisibleSymbols,
			ctx.opts.hostModel,
			push,
		),
	},
	{
		name: 'constAssignment',
		procedureStatements: (ctx, push) => checkConstAssignment(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			push,
		),
	},
	{
		name: 'optionExplicit',
		run: (ctx, push) => checkOptionExplicit(ctx.mod, ctx.activity, push),
	},
	{
		name: 'localDeclarationOrder',
		run: (ctx, push) => checkLocalDeclarationOrder(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			ctx.opts.hostModel,
			ctx.activity,
			push,
		),
	},
	{
		name: 'undeclaredVariables',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkUndeclaredVariables(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.activity,
			ctx.opts.knownIdentifiers,
			ctx.opts.projectProcedures,
			ctx.opts.projectClassMembers,
			ctx.opts.projectVisibleSymbols,
			ctx.opts.implicitMembers,
			ctx.opts.moduleKind,
			ctx.opts.hostModel,
			ctx.opts.designerClass,
			ctx.opts.referencedHosts,
			push,
			ownObjectMemberNames(ctx.opts),
			ctx.opts.walkProcedureFilter,
			{
				referencedLibraries: ctx.opts.referencedLibraries,
				referencedProjects: ctx.opts.referencedProjects,
				referencedProjectSurfaces: ctx.opts.referencedProjectSurfaces,
				projectName: ctx.opts.projectName,
			},
		),
	},
	{
		name: 'builtinsReadBare',
		run: (ctx, push) => checkBuiltinsReadBare(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.activity,
			ctx.opts.projectVisibleSymbols,
			ctx.opts.moduleKind,
			ctx.opts.hostModel,
			ctx.opts.designerClass,
			ctx.opts.implicitMembers,
			push,
			ownObjectMemberNames(ctx.opts),
		),
	},
	{
		name: 'conditionValues',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkConditionValues(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'lockedArrays',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkLockedArrays(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'deletedObjects',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkDeletedObjects(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'deletedSettings',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkDeletedSettings(ctx.source, ctx.mod, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'handlerFlow',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkHandlerFlow(ctx.source, ctx.mod, ctx.activity, push, ctx.moduleKind === 'class' ? ctx.opts.moduleName : undefined, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'fileStatements',
		run: (ctx, push) => checkFileStatements(ctx.source, ctx.mod, ctx.activity, push, ctx.opts.projectOpenedFileNumbers, ctx.opts.projectProcedures?.keys()),
	},
	{
		name: 'emptyFilePaths',
		procedureStatements: (ctx, push) => checkEmptyFilePaths(ctx.source, ctx.symbols, ctx.activity, ctx.opts.projectVisibleSymbols, push),
	},
	{
		name: 'overflow',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkOverflow(
			ctx.source, ctx.mod, ctx.symbols, ctx.opts.projectVisibleSymbols, ctx.opts.hostModel, ctx.activity, push,
			ctx.opts.walkProcedureFilter,
		),
	},
	{
		name: 'hostArguments',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkHostArguments(ctx.source, ctx.symbols, ctx.memberCtx, ctx.activity, push),
	},
	{
		name: 'collectionState',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkCollectionState(ctx.source, ctx.mod, ctx.activity, push, ctx.symbols, ctx.opts.projectIntegerConstants, ctx.opts.projectVisibleSymbols, ctx.opts.hostModel, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'byNameCalls',
		run: (ctx, push) => checkByNameCalls(ctx.source, ctx.mod, ctx.symbols, ctx.memberCtx, ctx.opts.projectRunnableProcedures, ctx.activity, push),
	},
	{
		name: 'dictionaryState',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkDictionaryState(ctx.source, ctx.mod, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'documentNames',
		run: (ctx, push) => checkDocumentNames(
			ctx.source,
			ctx.mod,
			ctx.opts.hostModel?.hostName,
			new Set([
				...(ctx.symbols.root.children ?? []).filter((symbol) => ['sub', 'function', 'declare', 'propertyGet', 'propertyLet', 'propertySet'].includes(symbol.kind)).map((symbol) => symbol.name.toLowerCase()),
				...[...(ctx.opts.projectProcedures?.keys() ?? [])].map((name) => name.toLowerCase()),
			]),
			ctx.activity,
			push,
			ctx.memberCtx,
		),
	},
	{
		name: 'excelSessionState',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkExcelSessionState(
			ctx.source,
			ctx.mod,
			new Set([
				...(ctx.symbols.root.children ?? []).filter((symbol) => ['sub', 'function', 'declare', 'propertyGet', 'propertyLet', 'propertySet'].includes(symbol.kind)).map((symbol) => symbol.name.toLowerCase()),
				...[...(ctx.opts.projectProcedures?.keys() ?? [])].map((name) => name.toLowerCase()),
			]),
			ctx.memberCtx,
			ctx.activity,
			push,
			ctx.opts.walkProcedureFilter,
		),
	},
	{
		name: 'errorValues',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkErrorValues(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'accessData',
		run: (ctx, push) => checkAccessData(ctx.source, ctx.mod, ctx.symbols, ctx.opts.hostModel?.hostName, ctx.activity, push),
	},
	{
		name: 'lateBoundObjectState',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkLateBoundObjects(
			ctx.source, ctx.mod, ctx.activity, push, ctx.opts.walkProcedureFilter,
			ctx.opts.projectProcedures?.keys(),
		),
	},
	{
		name: 'variantValueMisuse',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkVariantValueMisuse(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.projectVisibleSymbols, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'objectDefaultValue',
		procedureStatements: (ctx, push) => checkObjectDefaultValues(ctx.source, ctx.symbols, ctx.memberCtx, push, ctx.activity),
	},
	{
		name: 'runtimeMemberNotFound',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkRuntimeMemberNotFound(ctx.source, ctx.mod, ctx.symbols, ctx.memberCtx, ctx.activity, push, ctx.opts.walkProcedureFilter, ctx.opts.projectProcedures?.keys()),
	},
	{
		name: 'formContents',
		run: (ctx, push) => checkFormContents(ctx.source, ctx.mod, ctx.opts.implicitMembers, ctx.activity, push),
	},
	{
		name: 'classInstanceValues',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkClassInstanceValues(ctx.source, ctx.mod, ctx.symbols, ctx.memberCtx, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'declarationForms',
		run: (ctx, push) => checkDeclarationForms(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'lineContinuationLimits',
		run: (ctx, push) => checkLineContinuationLimits(ctx.source, ctx.mod, activeOnly(ctx, push)),
	},
	{
		name: 'eventHandlerSignatures',
		run: (ctx, push) => checkEventHandlerSignatures(ctx.mod, ctx.moduleKind, ctx.opts, ctx.memberCtx, ctx.activity, push, ctx.symbols.defTypes),
	},
	{
		name: 'implementsMembers',
		run: (ctx, push) => checkImplementsMembers(
			ctx.source, ctx.mod, ctx.symbols, ctx.moduleKind, ctx.opts.projectClassMembers, ctx.activity, push,
			{ surfaces: ctx.memberCtx.referencedProjectSurfaces, order: ctx.memberCtx.referencedLookupOrder },
		),
	},
	{
		name: 'statementForms',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkStatementForms(ctx.source, ctx.mod, ctx.symbols, ctx.opts.projectProcedures, ctx.activity, push, ctx.memberCtx, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'vbaLibraryMembers',
		run: (ctx, push) => checkVbaLibraryMembers(ctx.source, ctx.mod, ctx.symbols, ctx.opts.projectVisibleSymbols, ctx.activity, push, ctx.opts.hostModel?.hostName, ctx.opts.hostModel),
	},
	{
		name: 'statementTypes',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkStatementTypes(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			ctx.opts.projectTypes,
			ctx.activity,
			push,
			ctx.opts.walkProcedureFilter,
		),
	},
	{
		name: 'strayCharacters',
		run: (ctx, push) => checkStrayCharacters(ctx.source, ctx.activity, push),
	},
	{
		name: 'malformedLines',
		run: (ctx, push) => checkMalformedLines(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'parentheses',
		run: (ctx, push) => checkParentheses(ctx.source, ctx.mod, ctx.symbols, ctx.memberCtx, ctx.activity, push),
	},
	{
		name: 'directiveForms',
		run: (ctx, push) => checkDirectiveForms(ctx.source, ctx.mod, ctx.opts.conditionalCompilation, push, ctx.activity),
	},
	{
		name: 'optionPlacement',
		run: (ctx, push) => checkOptionPlacement(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'duplicateOption',
		run: (ctx, push) => checkDuplicateOptions(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'optionStatementForm',
		run: (ctx, push) => checkOptionStatementForm(ctx.source, ctx.mod, ctx.opts, ctx.activity, push),
	},
	{
		name: 'procedureHeader',
		run: (ctx, push) => checkProcedureHeader(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'invalidIdentifierStarts',
		run: (ctx, push) => checkInvalidIdentifierStarts(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'moduleDeclarationsInProcedureBodies',
		run: (ctx, push) => checkModuleDeclarationsInProcedureBodies(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'pastedAttribute',
		run: (ctx, push) => checkPastedAttributes(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'moduleDeclarationsAfterProcedures',
		run: (ctx, push) => checkModuleDeclarationsAfterProcedures(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'moduleLevelStatementsOutsideProcedures',
		run: (ctx, push) => checkModuleLevelStatementsOutsideProcedures(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'reservedDeclarationNames',
		run: (ctx, push) => checkReservedDeclarationNames(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'moduleName',
		run: (ctx, push) => checkModuleName(ctx.source, ctx.opts.moduleName, push, ctx.opts.hostModel?.hostName),
	},
	{
		name: 'propertySetterValueParameters',
		run: (ctx, push) => checkPropertySetterValueParameters(ctx.source, ctx.mod, ctx.activity, push, ctx.opts),
	},
	{
		name: 'propertyAccessorSignatures',
		run: (ctx, push) => checkPropertyAccessorSignatures(ctx.source, ctx.mod, ctx.activity, push, ctx.symbols),
	},
	{
		name: 'parameterOrder',
		run: (ctx, push) => checkParameterOrder(ctx.source, ctx.mod, ctx.activity, push, ctx.symbols),
	},
	{
		name: 'parameterDefaultValues',
		run: (ctx, push) => checkParameterDefaultValues(ctx.source, ctx.mod, ctx.activity, ctx.memberCtx, push),
	},
	{
		name: 'parameterDefaultNotConstant',
		run: (ctx, push) => checkNonConstantParameterDefaults(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'constValueNotConstant',
		run: (ctx, push) => checkNonConstantConstValues(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'enumMemberNotConstant',
		run: (ctx, push) => checkNonConstantEnumMemberValues(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'unbalancedParens',
		run: (ctx, push) => checkUnbalancedParens(ctx.source, push, ctx.activity),
	},
	{
		name: 'invalidExpressionSyntax',
		procedureStatements: (ctx, push) => checkInvalidExpressionSyntax(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			push,
			ctx.activity,
		),
	},
	{
		name: 'stringArithmeticOperands',
		procedureStatements: (ctx, push) => checkStringArithmeticOperands(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.activity,
			push,
		),
	},
	{
		name: 'divisionByZeroExpressions',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkDivisionByZeroExpressions(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectIntegerConstants,
			ctx.opts.projectVisibleSymbols,
			ctx.activity,
			push,
			ctx.opts.hostModel,
		),
	},
	{
		name: 'dimInitializer',
		run: (ctx, push) => checkDimInitializer(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'invalidRedimTargets',
		procedureStatements: (ctx, push) => checkInvalidRedimTargets(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			ctx.activity,
			push,
		),
	},
	{
		name: 'redimImpossibleBounds',
		procedureStatements: (ctx, push) => checkRedimImpossibleBounds(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectIntegerConstants,
			ctx.opts.projectVisibleSymbols,
			ctx.activity,
			push,
			ctx.opts.hostModel,
		),
	},
	{
		name: 'indexedNextCounters',
		run: (ctx, push) => checkIndexedNextCounters(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push),
	},
	{
		name: 'arrayDeclarationImpossibleBounds',
		run: (ctx, push) => checkArrayDeclarationBounds(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectIntegerConstants,
			ctx.opts.projectVisibleSymbols,
			ctx.activity,
			push,
			ctx.opts.hostModel,
		),
	},
	{
		name: 'redimPreserveDimensions',
		run: (ctx, push) => checkRedimPreserveDimensions(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'unallocatedDynamicArrayAccess',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkUnallocatedDynamicArrayAccess(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
];
