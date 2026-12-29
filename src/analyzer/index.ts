// Public surface of the ground-up VBA language analyzer.
//
// This module intentionally has no dependency on the `vscode` module so the
// whole analyzer can be unit-tested under vitest (Node environment) and reused
// from any host. See docs/xlide_vba_language_service_roadmap.md.

export * from './lexer/tokenKinds';
export { tokenize, tokenizeCached } from './lexer/tokenize';
export {
	canonicalKeyword,
	isReservedIdentifier,
	VBA_KEYWORDS,
} from './lexer/keywordTable';
export * from './parser/nodes';
export { classifyReferenceKinds, type ReferenceKind } from './references/referenceKinds';
export { parseModule } from './parser/parseModule';
export { splitLogicalStatements } from './parser/parserState';
export {
	collectConditionalDirectives,
	conditionalActivityAtOffset,
	conditionalCompilerConstants,
	parseProjectConditionalConstants,
	createConditionalActivityTracker,
	evaluateConditionalExpression,
	indexConditionalCompilation,
	ConditionalActivityTracker,
	ConditionalCompilationEnvironment,
} from './conditional/conditionalCompilation';
export {
	getExcelObjectModel,
	HostConstant,
	HostMember,
	HostMemberKind,
	HostObjectModel,
	HostType,
} from './host/excelObjectModel';
export {
	getHostConstants,
	getHostGlobalMembers,
	getHostGlobals,
	getHostMembers,
	getHostType,
	hostDisplayName,
	resolveHostAlias,
	resolveHostConstant,
	resolveHostGlobal,
	resolveHostGlobalMember,
	resolveHostMember,
	resolveHostMemberSignature,
	resolveMemberReturnType,
} from './host/hostModel';
export {
	MemberCompletion,
	MemberCompletionContext,
	precededByMemberAccessDot,
	resolveMemberCompletionNamed,
	resolveMemberCompletions,
	hasMemberCompletions,
	memberCompletionStatus,
	resolveMemberDefinitionsAt,
} from './completion/memberAccess';
export {
	CanonicalCaseContext,
	CanonicalCaseEdit,
	canonicalCaseBoundaryKind,
	resolveCanonicalCaseEdit,
	resolveCanonicalCaseEdits,
} from './completion/canonicalCasing';
export {
	CompletionCursorContext,
	completionCursorContext,
	identifierSpanEndingAt,
	spaceTriggerMayComplete,
} from './completion/cursorContext';
export {
	isCreatableTypeCompletion,
	ProjectTypeName,
	resolveTypeCompletions,
	TypeCompletion,
	TypeCompletionContext,
	TypeCompletionKind,
} from './completion/typeCompletion';
export {
	bareCallStatementTarget,
	explicitCallStatementBareRuntimeRewrite,
	explicitCallStatementArgumentListWithoutParens,
	explicitCallStatementArgumentWithoutParens,
	explicitCallStatementTarget,
	findActiveCallSite,
	standaloneEmptyParenthesizedCallStatement,
	VbaCallSite,
} from './call/callContext';
export {
	IdentifierCompletion,
	IdentifierCompletionContext,
	callableCompletionShouldInsertParens,
	resolveIdentifierCompletions,
} from './completion/identifierCompletion';
export {
	KeywordCompletion,
	indentSnippetBlankLines,
	materializeKeywordSnippet,
	resolveKeywordCompletions,
} from './completion/keywordCompletion';
export {
	collectProcedureLabelReferences,
	collectProcedureLabels,
	resolveProcedureLabelCompletions,
	resolveProcedureLabelDefinitionAt,
	VbaProcedureLabelCompletion,
} from './flow/procedureLabels';
export {
	EventHandlerCompletion,
	EventHandlerCompletionContext,
	EventHandlerDocumentType,
	eventHandlerDocumentTypeForContext,
	eventHandlerProcedureForName,
	resolveEventHandlerCompletions,
} from './completion/eventHandlers';
export {
	collectHostGlobalTokens,
	collectHostMemberMethodTokens,
	collectImplicitMemberMethodTokens,
	collectTypeNameReferences,
	HostMemberTokenContext,
	ImplicitMemberTokenContext,
	ResolvedTypeReference,
	resolveTypeReferenceAt,
	resolveTypeSemanticTokens,
	TypeNameReferenceKind,
	TypeSemanticToken,
	TypeSemanticTokenType,
	typeReferenceLookupName,
} from './semantic/typeSemanticTokens';
export {
	HoverContext,
	resolveHover,
	hoverMayResolveAt,
} from './hover/resolveHover';
export {
	resolveExpressionType,
	type ExpressionTypeContext,
	type ExpressionTypeInfo,
} from './expression/resolveExpressionType';
export {
	resolveRuntimeConstant,
	resolveRuntimeFunction,
	resolveRuntimeObject,
	resolveRuntimeObjectType,
	runtimeAllowsExplicitCall,
	VBA_RUNTIME_CONSTANTS,
	VBA_RUNTIME_FUNCTIONS,
	VBA_RUNTIME_OBJECTS,
	VbaRuntimeConstant,
	VbaRuntimeFunction,
	VbaRuntimeObject,
} from './runtime/vbaRuntime';
export {
	resolveArgumentValueCompletion,
	type ArgumentValueCompletion,
} from './completion/argumentValueCompletion';
export {
	resolveMacroNameCompletions,
	type MacroNameCandidate,
} from './completion/macroNames';
export {
	resolveSignatureHelp,
	SignatureHelpContext,
} from './signature/signatureHelp';
export {
	hasDocContent,
	renderDocMarkdown,
	renderParamDocMarkdown,
	renderSignatureDocMarkdown,
	VbaDoc,
	VbaDocParam,
	VbaDocSource,
} from './docs/docModel';
export { docParamNameSpans, extractLeadingDoc, extractModuleHeaderDoc, parseDocBody } from './docs/docComment';
export { ExternalDocEntry, parseMetadataFile } from './docs/externalDoc';
export { DocRegistry } from './docs/docRegistry';
export {
	isProcedureKind,
	ModuleSymbolKind,
	ModuleSymbols,
	qualifiedProcedureKey,
	isAccessDesignerClass,
	SymbolVisibility,
	VbaSymbol,
	VbaSymbolKind,
	VbaProcedureParam,
	VbaProcedureSignature,
	VbaProjectClassMemberDefinition,
	VbaProjectClassMember,
	VbaProjectClassMembers,
	VbaProjectTypeKind,
	VbaProjectTypeName,
	VbaSymbolAttribute,
} from './symbols/symbolModel';
export { buildModuleSymbols, BuildModuleSymbolsOptions } from './symbols/buildModuleSymbols';
export {
	BareIdentifierContext,
	BareIdentifierResolution,
} from './symbols/nameResolution';
export {
	ProjectIndex,
	ReferenceScope,
	// The shape a host feeds ProjectIndex.setModule. Exported because a host
	// outside this repo - the VBE add-in - writes against it, and the facts a
	// CodeModule's text cannot carry (implicitMembers, predeclaredId) are
	// supplied through it (issue #50).
	ModuleInput,
	ProjectIndexOptions,
} from './symbols/projectIndex';
export {
	analyzeModule,
	withResolvedHostModel,
	AnalysisFailure,
	AnalyzeModuleOptions,
	incompleteExpressionEditSpan,
	VbaDiagnostic,
	VbaDiagnosticData,
} from './diagnostics/analyzeModule';
export {
	analyzeModuleRulesIncremental,
	type ModuleRulesIncrementalState,
} from './diagnostics/incrementalRules';
export {
	normalizeDiagnosticCode,
	resolveDiagnosticCodeActions,
	VbaTextEdit,
} from './codeActions/diagnosticCodeActions';
export {
	createLazyModuleParser,
	declareLoopVariableData,
	declareUndeclaredVariableData,
	repositionDeclareVariableEdit,
	type DeclareVariablePosition,
	type DeclareVariableQuickFixData,
} from './codeActions/declareVariableQuickFix';
export {
	formatVbaModule,
	tokenStreamDifference,
	type VbaFormatOptions,
	type VbaFormatResult,
} from './format/formatModule';
export {
	alignAsKeywordsInSource,
	displayWidth,
} from './format/alignAsKeywords';
// The refactorings beyond rename (issue #69). Pure over module source: each
// one returns edits or refuses with a reason.
export {
	applyVbaTextEdits,
	type VbaRefactorModuleEdits,
	type VbaRefactorRefusal,
	type VbaRefactorResult,
	type VbaRefactorSuccess,
} from './refactor/refactorTypes';
export { encapsulateField, type EncapsulateFieldInput } from './refactor/encapsulateField';
export { extractMethod, type ExtractMethodInput } from './refactor/extractMethod';
export { extractVariable, type ExtractVariableInput } from './refactor/extractVariable';
export { implementInterface, type ImplementInterfaceInput } from './refactor/implementInterface';
export { inlineVariable, type InlineVariableInput } from './refactor/inlineVariable';
export { introduceParameter, type IntroduceParameterInput } from './refactor/introduceParameter';
export { moveToModule, type MoveToModuleInput } from './refactor/moveToModule';
export {
	DIAGNOSTIC_RULES,
	STRUCTURAL_DIAGNOSTIC_RULES,
	diagnosticMetadataForCode,
	formatDiagnosticRuleLabel,
	diagnosticSuppressionScopesForCode,
	diagnosticSourceForCode,
	allowedDiagnosticSeverityOverridesForCode,
	DiagnosticCategory,
	DiagnosticEvidenceKind,
	DiagnosticRuleMetadata,
	DiagnosticRuleName,
	DiagnosticSeverity,
	DiagnosticSeverityOverride,
	DiagnosticSuppressionScope,
	isXlideDiagnosticSource,
	normalizeDiagnosticSeverityOverride,
	normalizeDiagnosticSeverityOverrides,
} from './diagnostics/ruleMetadata';
export {
	filterDiagnosticsWithSuppressions,
	ANALYSIS_SUPPRESSION_DIRECTIVE_CODE,
	scanAnalysisSuppressions,
	ScanAnalysisSuppressionsContext,
} from './diagnostics/analysisSuppressions';
export {
	vbaFoldingRanges,
	extractVbaRegions,
	isVbaRegionStart,
	isVbaRegionEnd,
	type VbaFoldingRange,
	type VbaRegion,
} from './folding/foldingRanges';
export {
	t,
	setAnalyzerMessages,
	resetAnalyzerMessages,
	getAnalyzerMessages,
	getCanonicalAnalyzerMessages,
	extractPlaceholders,
	validateLocaleCatalog,
	type AnalyzerMessageParams,
	type LocaleCatalogValidationIssue,
} from './i18n';
