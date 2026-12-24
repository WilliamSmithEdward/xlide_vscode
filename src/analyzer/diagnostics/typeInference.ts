// Expression type inference and callable signature tables for diagnostics.
//
// Public barrel re-exporting the cohesive sibling modules under
// `src/analyzer/diagnostics/typeInference*.ts`.

export {
	resolveExactMemberCompletion,
	defTypeOf,
	unwrapOuterParens,
	spanForTokens,
	normalizeType,
	isNumericType,
	isKnownScalarType,
	isProvablyNonNumericString,
	stringLiteralValue,
	sameModuleTypeNames,
	isNonCallableSymbol,
} from './typeInferencePrimitives';
export type {
	KnownLocalValue,
} from './typeInferencePrimitives';
export {
	effectiveDeclaredValueType,
	typeEnvironmentFor,
	declarationShapeEnvironmentFor,
	constantStringValue,
	stringConstantsInScope,
	declaredTypeForSourceBinding,
	declaredValueTypeForSourceBinding,
	declaredValueTypeForQualifiedSourceBinding,
	sourceBindingTypeResolvers,
	typeFieldDeclaredType,
	declaredShapeForSourceBinding,
	sourceNameScopeFor,
	sourceIdentifierBinding,
	sourceIdentifierBound,
	procedureIntegerConstantLookup,
	withKnownLocals,
	scopedIntegerConstantLookup,
	bareCallableSourceShadowed,
	runtimeCallableSourceShadowed,
	returnAssignmentTypeFor,
} from './typeInferenceEnvironments';
export type {
	DeclaredValueShape,
	SourceDeclaredType,
	SourceDeclaredTypeResolver,
	SourceQualifiedDeclaredTypeResolver,
	SourceDeclaredShape,
	SourceNameScope,
} from './typeInferenceEnvironments';
export {
	buildModuleTypeSignatures,
	sameModuleCallableSignatures,
	callableTypeSignaturesFor,
	uniqueProjectTypeSignatures,
	isByRefProcedureParam,
	callableSignatureForCall,
	namedArgumentSlot,
	callableSignatureFor,
	runtimeAritySignature,
	parseRuntimeDisplaySignature,
	runtimeSignatureParameterText,
	splitSignatureTopLevel,
} from './typeInferenceSignatures';
export {
	incompatibilityReason,
	numericLiteralBounds,
	isKnownObjectAssignmentType,
	createObjectAssignmentTypeResolver,
	resolveKnownObjectAssignmentType,
	createObjectDefaultQueries,
	getterMayReturnObject,
	objectLetAssignmentVerdict,
	daoWholeValueError,
	objectHoldingDefault,
	readOnlyHostDefault,
	argumentlessHostDefault,
	objectValueNeedsIndex,
	SCALAR_OBJECT_ASSIGNMENT_REASON,
	objectAssignmentIncompatibilityReason,
	createProjectInterfaceSharingLookup,
	implementsObjectType,
	createObjectTypeImplementationLookup,
} from './typeInferenceCompatibility';
export type {
	KnownObjectAssignmentType,
} from './typeInferenceCompatibility';
export {
	inferExpressionType,
	inferMemberExpressionType,
	nonnumericStringArithmeticOperand,
} from './typeInferenceExpressions';
export {
	expressionCalls,
	memberExpressionCalls,
	memberStatementCalls,
	isMemberStatementChainThrough,
	validateArgumentTypes,
	validateArgumentTypesForSignature,
	sheetsFromCollectionProperty,
	VALUE_HELD,
	byRefVariableTypeMismatch,
	sameByRefType,
	inferArgumentType,
} from './typeInferenceCalls';
export {
	tokensMayRunCode,
	statementMayChangeModuleVariable,
	calleeModuleVariableEffects,
	unreachableStatementsIn,
	deadBranchSpansIn,
	defaultedStraightLine,
	functionResultFor,
} from './typeInferenceEffects';
export {
	pickedValues,
	knownLocalLiteralValuesAt,
} from './typeInferenceLocalValues';
