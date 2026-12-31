// Second half of the diagnostics rule registry (control-flow, member, call,
// type-compatibility, dead-code, and style rules in historical invocation order).

import { bareObjectNames, ownObjectMemberNames } from './analysisContext';
import type { DiagnosticRuleEntry } from './registryTypes';
import {
	checkFixedLengthStringBounds,
	checkInvalidAsTypeNames,
	checkTypeDeclarationCharacterAsClause,
	checkUnexpectedDeclarationTokens,
	libraryTypeKind,
	projectTypeNames,
} from './rules/declarations';
import { checkArgumentCount } from './rules/callArity';
import { checkOmittedArgumentReads } from './rules/omittedArguments';
import { checkArgumentTypes } from './rules/argumentTypes';
import { checkArgumentShape } from './rules/argumentShape';
import {
	checkRuntimeArgumentValues,
	checkRuntimeConversionValues,
} from './rules/runtimeValues';
import {
	checkAssignmentTypes,
	checkMidStatementLiteralTarget,
	checkMissingReturnAssignments,
	checkSetAssignments,
} from './rules/assignments';
import {
	checkObjectVariableNotSet,
	checkScalarMemberAccess,
} from './rules/objectState';
import {
	checkIsOperandsInConditions,
	checkIsOperatorOperands,
	checkTypeOfIsCompatibility,
	checkTypeOfMissingOperand,
} from './rules/typeOfIs';
import { checkBinaryOperandScalar } from './rules/binaryOperandScalar';
import { checkSuffixedLiteralOverflow } from './rules/numericLiterals';
import {
	checkMemberNotFound,
	checkNonCallableCallStatement,
	checkUnknownCallStatement,
	hasUnreadProjectReference,
} from './rules/undeclared';
import { checkReferencedProjectNames } from './rules/referencedProjects';
import {
	checkArrayBoundIntrinsicArguments,
	checkEraseTargets,
	checkFixedArraySubscriptBounds,
} from './rules/arrays';
import { checkTypeFieldArrays } from './rules/typeFieldArrays';
import { checkTypeMembers } from './rules/typeMembers';
import { checkDeclareStatements, checkUnusableDeclareCalls } from './rules/declares';
import { checkBaseClassMemberClash } from './rules/baseClassMembers';
import { checkLateBoundFriendMember } from './rules/lateBinding';
import { checkInvalidPropertyUse } from './rules/propertyUse';
import { checkCollectionLoopCounters } from './rules/collectionState';
import { checkModuleMemberForms } from './rules/moduleMembers';
import { checkParamArrayUse } from './rules/paramArrayUse';
import { callableTypeSignaturesFor } from './typeInference';
import { checkLongLongNarrowing } from './rules/longLongNarrowing';
import { checkAddressOfUse } from './rules/addressOfUse';
import { checkMissingLibraryReference, checkMissingScriptingReference } from './rules/missingReference';
import { getExcelObjectModel } from '../host/excelObjectModel';
import {
	checkDeclarePtrSafeForWin64,
	checkEventDeclarationModuleKind,
	checkEventHandlerModuleScope,
	checkFriendDeclarations,
	checkImplementsStatementPlacement,
	checkMeOutsideObjectModule,
	checkObjectModulePublicMembers,
	checkRaiseEventArguments,
	checkRaiseEventTargets,
	checkWithEventsDeclarations,
} from './rules/moduleKind';
import {
	checkCallParens,
	checkExpressionCallParens,
} from './rules/expressions';
import {
	checkDuplicateCaseElse,
	checkDuplicateLabels,
	checkElseBranchOrder,
	checkElseWithoutIf,
	checkExitStatements,
	checkForEachLoopTypes,
	checkLineNumberRange,
	checkMalformedStatements,
	checkReservedLabels,
	checkStatementContext,
	checkUndefinedLabels,
} from './rules/controlFlow';
import { checkDeclarationOrder } from './rules/declarationOrder';
import {
	checkUnreachableCode,
	checkUnusedDeclarations,
	checkUnusedLabels,
	checkUnusedPrivateProcedures,
} from './rules/deadCode';
import { checkUnusedParameters } from './rules/unusedParameters';
import { checkDocComments } from './rules/docComments';
import { checkEmptyStringLiterals } from './rules/emptyStringLiteral';

export const REGISTRY_SEMANTIC_RULES: readonly DiagnosticRuleEntry[] = [
	{
		name: 'collectionLoopCounters',
		run: (ctx, push) => checkCollectionLoopCounters(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'arraySubscriptOutOfBounds',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkFixedArraySubscriptBounds(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.projectIntegerConstants, ctx.opts.projectVisibleSymbols, ctx.opts.hostModel, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'declareStatements',
		run: (ctx, push) => checkDeclareStatements(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'unusableDeclareCalls',
		run: (ctx, push) => checkUnusableDeclareCalls(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push),
	},
	{
		name: 'typeFieldArrays',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkTypeFieldArrays(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.projectIntegerConstants, ctx.opts.projectVisibleSymbols, ctx.opts.hostModel, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'typeMembers',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkTypeMembers(ctx.source, ctx.mod, ctx.symbols, ctx.memberCtx, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'midStatementLiteralTarget',
		run: (ctx, push) =>
			checkMidStatementLiteralTarget(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push),
	},
	{
		name: 'eraseTargets',
		procedureStatements: (ctx, push) => checkEraseTargets(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			push,
		),
	},
	{
		name: 'typeDeclarationCharacterAsClause',
		run: (ctx, push) => checkTypeDeclarationCharacterAsClause(ctx.mod, ctx.activity, push),
	},
	{
		name: 'unexpectedDeclarationTokens',
		run: (ctx, push) => checkUnexpectedDeclarationTokens(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'fixedLengthStringBounds',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkFixedLengthStringBounds(ctx.source, ctx.mod, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'objectModulePublicMembers',
		run: (ctx, push) => checkObjectModulePublicMembers(ctx.source, ctx.mod, ctx.moduleKind, ctx.activity, push),
	},
	{
		name: 'eventDeclarationModuleKind',
		run: (ctx, push) => checkEventDeclarationModuleKind(ctx.source, ctx.mod, ctx.moduleKind, ctx.activity, push),
	},
	{
		name: 'meOutsideObjectModule',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkMeOutsideObjectModule(ctx.moduleKind, ctx.source, push),
	},
	{
		name: 'withEventsDeclarations',
		run: (ctx, push) => checkWithEventsDeclarations(ctx.source, ctx.mod, ctx.moduleKind, ctx.activity, push, ctx.memberCtx.projectClassMembers),
	},
	{
		name: 'friendDeclarations',
		run: (ctx, push) => checkFriendDeclarations(ctx.source, ctx.mod, ctx.moduleKind, ctx.activity, push),
	},
	{
		name: 'implementsStatementPlacement',
		run: (ctx, push) => checkImplementsStatementPlacement(ctx.source, ctx.mod, ctx.moduleKind, ctx.activity, push),
	},
	{
		name: 'raiseEventTargets',
		run: (ctx, push) => checkRaiseEventTargets(ctx.source, ctx.mod, ctx.activity, push, ctx.moduleKind),
	},
	{
		name: 'invalidPropertyUse',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkInvalidPropertyUse(ctx.source, ctx.memberCtx, push),
	},
	{
		name: 'raiseEventArguments',
		run: (ctx, push) => checkRaiseEventArguments(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push),
	},
	{
		name: 'longLongNarrowing',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkLongLongNarrowing(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.conditionalCompilation,
			ctx.opts.host,
			ctx.opts.projectProcedures,
			ctx.opts.projectVisibleSymbols,
			ctx.activity,
			push,
			ctx.opts.walkProcedureFilter,
		),
	},
	{
		name: 'addressOfUse',
		run: (ctx, push) => checkAddressOfUse(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectProcedures,
			ctx.opts.projectClassMembers,
			ctx.opts.conditionalCompilation,
			ctx.opts.host,
			ctx.activity,
			push,
		),
	},
	{
		name: 'declarePtrSafeForWin64',
		run: (ctx, push) => checkDeclarePtrSafeForWin64(
			ctx.source,
			ctx.mod,
			ctx.opts.conditionalCompilation,
			ctx.opts.host,
			ctx.activity,
			push,
		),
	},
	{
		name: 'eventHandlerModuleScope',
		run: (ctx, push) => checkEventHandlerModuleScope(
			ctx.source,
			ctx.mod,
			ctx.moduleName,
			ctx.moduleKind,
			ctx.opts.documentType,
			ctx.activity,
			push,
		),
	},
	{
		name: 'invalidAsTypeNames',
		run: (ctx, push) => checkInvalidAsTypeNames(ctx.source, ctx.mod, ctx.activity, ctx.opts, push),
	},
	{
		name: 'baseClassMemberClash',
		run: (ctx, push) => checkBaseClassMemberClash(ctx.mod, ctx.activity, ctx.opts, push),
	},
	{
		name: 'callParens',
		procedureStatements: (ctx, push) => checkCallParens(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectProcedures,
			ctx.opts.projectVisibleSymbols,
			ctx.memberCtx,
			push,
		),
	},
	{
		name: 'expressionCallParens',
		procedureStatements: (ctx, push) => checkExpressionCallParens(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectProcedures,
			ctx.opts.projectVisibleSymbols,
			push,
			ctx.activity,
		),
	},
	{
		name: 'setAssignments',
		procedureStatements: (ctx, push) => checkSetAssignments(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			ctx.memberCtx,
			push,
			ctx.activity,
		),
	},
	{
		name: 'exitStatements',
		procedureStatements: (ctx, push) => checkExitStatements(ctx.source, push),
	},
	{
		name: 'duplicateLabels',
		run: (ctx, push) => checkDuplicateLabels(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'declarationOrder',
		run: (ctx, push) => checkDeclarationOrder(
			ctx.source,
			ctx.mod,
			ctx.opts.moduleName,
			ctx.opts.projectIntegerConstants,
			ctx.opts.projectClassMembers,
			ctx.activity,
			push,
		),
	},
	{
		name: 'lineNumberRange',
		run: (ctx, push) => checkLineNumberRange(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'undefinedLabels',
		run: (ctx, push) => checkUndefinedLabels(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'reservedLabels',
		run: (ctx, push) => checkReservedLabels(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'elseBranchOrder',
		run: (ctx, push) => checkElseBranchOrder(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'statementContext',
		run: (ctx, push) => checkStatementContext(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'duplicateCaseElse',
		run: (ctx, push) => checkDuplicateCaseElse(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'malformedStatements',
		run: (ctx, push) => checkMalformedStatements(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'elseWithoutIf',
		run: (ctx, push) => checkElseWithoutIf(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'forEachLoopTypes',
		run: (ctx, push) => checkForEachLoopTypes(ctx.mod, ctx.symbols, ctx.opts, ctx.activity, push),
	},
	{
		name: 'arrayBoundIntrinsicArguments',
		procedureStatements: (ctx, push) => checkArrayBoundIntrinsicArguments(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			push,
		),
	},
	{
		name: 'scalarMemberAccess',
		procedureStatements: (ctx, push) => checkScalarMemberAccess(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			push,
			ctx.memberCtx,
		),
	},
	{
		name: 'objectVariableNotSet',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkObjectVariableNotSet(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.memberCtx,
			ctx.activity,
			push,
			ctx.opts.walkProcedureFilter,
		),
	},
	{
		name: 'missingScriptingReference',
		run: (ctx, push) => checkMissingScriptingReference(
			ctx.source, ctx.opts.referencedLibraries,
			new Set([...(ctx.memberCtx.projectClassMembers ?? []).map((type) => type.name), ...(ctx.symbols.root.children ?? []).map((symbol) => symbol.name)].map((name) => name.toLowerCase())),
			push,
			ctx.activity,
		),
	},
	{
		name: 'missingLibraryReference',
		// The resolved model, not opts.hostModel: a bare Excel project
		// passes undefined so the downstream default rides, and the rule
		// would then know of no library at all and stay silent.
		run: (ctx, push) => checkMissingLibraryReference(
			ctx.source, ctx.opts.hostModel ?? getExcelObjectModel(), push,
			new Set([ctx.opts.moduleName ?? '', ...(ctx.memberCtx.projectClassMembers ?? []).map((type) => type.name)].map((name) => name.toLowerCase())),
			{symbols: ctx.symbols, projectVisibleSymbols: ctx.opts.projectVisibleSymbols},
			{
				referencedLibraries: ctx.opts.referencedLibraries,
				projectName: ctx.opts.projectName,
				referencedProjectSurfaces: ctx.opts.referencedProjectSurfaces,
				projectModuleNames: ctx.opts.projectModuleNames,
			},
			(name) => libraryTypeKind(name, ctx.opts) !== undefined || projectTypeNames(ctx.mod, ctx.activity, ctx.opts).has(name.toLowerCase()),
			ctx.activity,
		),
	},
	{
		name: 'memberNotFound',
		// `If Sheet1.NoSuchMember Then`, `Do While`, `Select Case` and a For
		// bound are the same compile error (issue #1419, measured in Excel
		// and Word).
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkMemberNotFound(ctx.source, ctx.memberCtx, push),
	},
	{
		name: 'referencedProjectNames',
		// `If ProbeLibrary.Widget Is Nothing Then` fails as a statement does.
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkReferencedProjectNames(
			ctx.source,
			ctx.opts.referencedProjectSurfaces,
			ctx.symbols.root.children ?? [],
			ctx.opts.projectVisibleSymbols,
			ctx.opts.projectModuleNames,
			{ libraries: ctx.opts.referencedLibraries, hostName: ctx.opts.hostModel?.hostName ?? ctx.opts.host ?? 'Excel' },
			ctx.opts.hostModel,
			push,
		),
	},
	{
		name: 'moduleMemberForms',
		procedureStatements: (ctx, push) => checkModuleMemberForms(
			ctx.source,
			ctx.symbols,
			ctx.memberCtx,
			ctx.opts.projectVisibleSymbols,
			/^[ \t]*Option[ \t]+Explicit\b/im.test(ctx.source),
			push,
		),
	},
	{
		name: 'invalidParamArrayUse',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkParamArrayUse(ctx.source, callableTypeSignaturesFor(ctx.symbols, ctx.opts.projectProcedures), push, ctx.symbols, ctx.memberCtx),
	},
	{
		name: 'nonCallableCallStatement',
		procedureStatements: (ctx, push) => checkNonCallableCallStatement(
			ctx.source,
			ctx.symbols,
			ctx.opts.knownProcedures,
			ctx.opts.projectVisibleSymbols,
			push,
		),
	},
	{
		name: 'argumentCount',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkArgumentCount(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectProcedures,
			ctx.opts.projectVisibleSymbols,
			ctx.memberCtx,
			push,
			bareObjectNames(ctx.opts),
		),
	},
	{
		name: 'omittedArgumentReads',
		procedureStatements: (ctx, push) => checkOmittedArgumentReads(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.activity,
			ctx.opts.projectVisibleSymbols,
			push,
		),
	},
	{
		name: 'argumentTypes',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkArgumentTypes(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectProcedures,
			ctx.opts.projectVisibleSymbols,
			ctx.memberCtx,
			push,
			ctx.activity,
		),
	},
	{
		name: 'runtimeArgumentValues',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkRuntimeArgumentValues(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectProcedures,
			ctx.opts.projectIntegerConstants,
			ctx.opts.projectVisibleSymbols,
			ctx.activity,
			push,
			ctx.opts.hostModel,
		),
	},
	{
		name: 'runtimeConversionValues',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkRuntimeConversionValues(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			push,
			ctx.activity,
		),
	},
	{
		name: 'assignmentTypes',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkAssignmentTypes(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectVisibleSymbols,
			ctx.memberCtx,
			ctx.activity,
			push,
			ctx.opts.walkProcedureFilter,
		),
	},
	{
		name: 'typeOfIsAlwaysFalse',
		procedureExpressions: (ctx, push) => checkTypeOfIsCompatibility(
			ctx.symbols,
			ctx.memberCtx,
			push,
		),
	},
	{
		name: 'typeofMissingOperand',
		run: (ctx, push) => checkTypeOfMissingOperand(ctx.source, ctx.activity, push),
	},
	{
		name: 'isOperatorNonObject',
		procedureExpressions: (ctx, push) => checkIsOperatorOperands(ctx.symbols, push, ctx.opts.projectProcedures, ctx.opts.projectVisibleSymbols, bareObjectNames(ctx.opts)),
	},
	{
		name: 'isOperandsInConditions',
		run: (ctx, push) => checkIsOperandsInConditions(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.projectProcedures, ctx.opts.projectVisibleSymbols, bareObjectNames(ctx.opts)),
	},
	{
		name: 'nonScalarBinaryOperand',
		procedureExpressions: (ctx, push) => checkBinaryOperandScalar(ctx.symbols, push),
	},
	{
		name: 'argumentShapeMismatch',
		blockHeaders: true,
		procedureStatements: (ctx, push) => checkArgumentShape(
			ctx.source,
			ctx.symbols,
			ctx.opts.projectProcedures,
			ctx.opts.projectVisibleSymbols,
			ctx.memberCtx,
			push,
			ctx.mod,
			ctx.activity,
		),
	},
	{
		name: 'suffixedLiteralOverflow',
		run: (ctx, push) => checkSuffixedLiteralOverflow(ctx.source, ctx.activity, push),
	},
	{
		name: 'missingReturnAssignments',
		run: (ctx, push) => checkMissingReturnAssignments(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.opts.projectProcedures,
			ctx.activity,
			ctx.opts.moduleName,
			ctx.opts.implementedInterfaces,
			push,
		),
	},
	{
		// Cross-module rule: only runs when the caller supplied the project's
		// visible procedure names (see AnalyzeModuleOptions.knownProcedures).
		name: 'unknownCallStatement',
		procedureStatements: (ctx, push) => {
			const knownProcedures = ctx.opts.knownProcedures;
			if (!knownProcedures) {
				return () => undefined;
			}
			return checkUnknownCallStatement(
				ctx.source,
				ctx.symbols,
				knownProcedures,
				ctx.opts.projectVisibleSymbols,
				ctx.opts.hostModel,
				ctx.opts.designerClass,
				push,
				ctx.opts.projectClassMembers,
				ownObjectMemberNames(ctx.opts),
				hasUnreadProjectReference(ctx.opts),
				ctx.opts.implicitMembers,
				ctx.opts.moduleKind,
				ctx.opts.host,
			);
		},
	},
	{
		// Cross-module rule: needs the project's class-member surfaces to know
		// which member names are Friend-only (see AnalyzeModuleOptions).
		name: 'lateBoundFriendMember',
		procedureStatements: (ctx, push) => {
			const projectClassMembers = ctx.opts.projectClassMembers;
			if (!projectClassMembers) {
				return () => undefined;
			}
			return checkLateBoundFriendMember(
				ctx.source,
				ctx.symbols,
				ctx.opts.projectVisibleSymbols,
				projectClassMembers,
				ctx.opts.hostModel,
				push,
			);
		},
	},
	{
		name: 'unusedDeclarations',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkUnusedDeclarations(ctx.source, ctx.mod, ctx.symbols, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'unusedParameters',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkUnusedParameters(
			ctx.source,
			ctx.mod,
			ctx.opts.moduleName,
			ctx.moduleKind,
			ctx.activity,
			ctx.opts.implementedInterfaces,
			ctx.opts.designerClass,
			ctx.opts.implicitMembers,
			push,
			ctx.opts.walkProcedureFilter,
		),
	},
	{
		// A Private procedure is reachable from its own module only, so the
		// module's text decides; the project's string literals are consulted
		// for a name reached through Application.Run, OnTime and their kin.
		name: 'unusedPrivateProcedures',
		run: (ctx, push) => checkUnusedPrivateProcedures(
			ctx.source,
			ctx.mod,
			ctx.symbols,
			ctx.moduleKind,
			ctx.activity,
			ctx.opts.projectStringLiteralWords,
			push,
		),
	},
	{
		name: 'unreachableCode',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkUnreachableCode(ctx.source, ctx.mod, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'unusedLabels',
		incrementalProcedureBodies: true,
		run: (ctx, push) => checkUnusedLabels(ctx.source, ctx.mod, ctx.activity, push, ctx.opts.walkProcedureFilter),
	},
	{
		name: 'emptyStringLiterals',
		run: (ctx, push) => checkEmptyStringLiterals(ctx.source, ctx.mod, ctx.activity, push),
	},
	{
		name: 'docComments',
		run: (ctx, push) => checkDocComments(ctx.source, ctx.mod, ctx.activity, push),
	},
];
