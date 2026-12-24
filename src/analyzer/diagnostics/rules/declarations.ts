// Rule family: declaration-site rules (audit #0).
//
// Public barrel re-exporting procedure headers, identifier spelling,
// module-level declaration placement, reserved names, property accessor
// signatures, parameter order/defaults, Dim initializers, As-clause and
// fixed-length-string declarations, and Option placement.

export {
	checkInvalidIdentifierStarts,
	checkModuleDeclarationsAfterProcedures,
	checkModuleDeclarationsInProcedureBodies,
	checkModuleLevelStatementsOutsideProcedures,
	checkProcedureHeader,
} from './declarationsPlacement';

export {
	checkIdentifierTooLong,
	checkModuleName,
	checkPropertyAccessorSignatures,
	checkPropertySetterValueParameters,
	checkReservedDeclarationNames,
	checkTooManyParameters,
	checkUdtParameterConstraints,
} from './declarationsMembers';

export {
	checkDimInitializer,
	checkFixedLengthStringBounds,
	checkInvalidAsTypeNames,
	checkTypeDeclarationCharacterAsClause,
	checkUnexpectedDeclarationTokens,
	libraryTypeKind,
	projectTypeNames,
} from './declarationsTypes';

export {
	checkDuplicateOptions,
	checkEmptyType,
	checkNonConstantConstValues,
	checkNonConstantEnumMemberValues,
	checkNonConstantParameterDefaults,
	checkOptionPlacement,
	checkOptionStatementForm,
	checkParameterDefaultValues,
	checkParameterOrder,
} from './declarationsValues';
