// Canonical English (`en`) diagnostic phrases for declarations, AddressOf,
// directives, expressions, control flow, and numeric rules.

export const CANONICAL_VBA_PHRASES_PART3_MESSAGES: Readonly<Record<string, string>> = {
	// addressOfUse.ts
	'vba.phrase.addressOfUse.expectedSubFunctionOrProperty': 'Expected Sub, Function, or Property',
	'vba.phrase.addressOfUse.debugPrintTakesNoAddressOf': "Debug.Print takes no 'AddressOf {text}'.",
	'vba.phrase.addressOfUse.onlyAsArgument': "AddressOf can stand only as an argument, and 'AddressOf {text}' is not one.",
	'vba.phrase.addressOfUse.mustBeWholeArgument': "'AddressOf {text}' must be the whole argument, and an operator follows it.",
	'vba.phrase.addressOfUse.cannotStandInParentheses': "'AddressOf {text}' cannot stand in parentheses of its own.",
	'vba.phrase.addressOfUse.calleeTakesNoAddressOf': "{callee} takes no 'AddressOf {text}'.",
	'vba.phrase.addressOfUse.namesNoStandardModuleProcedure': "'{text}' names no procedure of a standard module, and AddressOf takes only those.",
	'vba.phrase.addressOfUse.isVariable': "'{name}' is a variable, and AddressOf takes a Sub, Function or Property.",
	'vba.phrase.addressOfUse.isDeclare': "'{name}' is a Declare, whose address AddressOf cannot take.",
	'vba.phrase.addressOfUse.isNonStandardModuleProcedure': "'{name}' is a procedure of a non-standard module, and AddressOf takes only standard-module procedures.",
	'vba.phrase.addressOfUse.isVbaFunction': "'{name}' is a VBA function, and AddressOf takes only the project's procedures.",
	'vba.phrase.addressOfUse.namesNoProjectProcedure': "'{name}' names no procedure of the project.",
	'vba.phrase.addressOfUse.longPtrIn64Bit': "'AddressOf {text}' is a LongPtr in 64-bit VBA, and the ByVal {paramType} '{paramName}' of '{signatureName}' takes no LongPtr.",
	'vba.phrase.addressOfUse.takesProcedureName': "AddressOf takes a standard-module procedure name, and '{token}' is none.",

	// argumentShape.ts
	'vba.phrase.argumentShape.literalNotArray': '{text} is a literal, not an array',
	'vba.phrase.argumentShape.expressionNotArray': "'{text}' is an expression, not an array",
	'vba.phrase.argumentShape.functionResultNotArray': "'{name}(...)' is a function's result, not an array variable",
	'vba.phrase.argumentShape.arrayElementNotArray': "'{text}' is one element of the array '{name}', not the array",
	'vba.phrase.argumentShape.arrayOfType': "'{name}' is an array of {type}",
	'vba.phrase.argumentShape.declaredAsType': "'{name}' is declared As {type}",
	'vba.phrase.argumentShape.isLiteral': '{text} is a literal',
	'vba.phrase.argumentShape.memberDeclaredAsType': "'{text}' is a member declared As {type}",
	'vba.phrase.argumentShape.parenthesizedArray': "'({text})' is in parentheses, which pass a value rather than an array variable",
	'vba.phrase.argumentShape.arrayToScalar': "Argument '{name}' is declared as an array, but parameter '{paramName}' of '{callee}' expects a scalar {paramType}. This is a VBE compile error: {error}.",
	'vba.phrase.argumentShape.udtToScalar': "Argument '{name}' is declared As {asType} (a user-defined Type), but parameter '{paramName}' of '{callee}' expects a scalar {paramType}. This is a VBE compile error: {error}.",
	'vba.phrase.argumentShape.scalarToArray': "Argument '{name}' is a scalar, but parameter '{paramName}' of '{callee}' is declared as an array. This is a VBE compile error: Type mismatch: array or user-defined type expected.",

	// binaryOperandScalar.ts
	'vba.phrase.binaryOperandScalar.declaredAsArray': "'{name}' is declared As an array",
	'vba.phrase.binaryOperandScalar.declaredAsUdt': "'{name}' is declared As {declared} (a user-defined Type)",

	// conditionValues.ts
	'vba.phrase.conditionValues.theCondition': 'the condition',
	'vba.phrase.conditionValues.theBooleanOperator': 'the Boolean operator',

	// controlFlowBranches.ts
	'vba.phrase.controlFlowBranches.openModeMustFollowFor': "An 'Open' statement's mode '{mode}' must follow 'For'.",
	'vba.phrase.controlFlowBranches.openRequiresAsFilenumber': "An 'Open' statement requires an 'As #filenumber' clause.",

	// controlFlowLabels.ts
	'vba.phrase.controlFlowLabels.propertyProcedure': 'Property procedure',

	// controlFlowLoops.ts
	'vba.phrase.controlFlowLoops.isArrayVariable': 'it is an array variable',
	'vba.phrase.controlFlowLoops.declaredAsUdt': "it is declared As user-defined Type '{asType}'",
	'vba.phrase.controlFlowLoops.declaredAsEnum': "it is declared As Enum '{asType}'",
	'vba.phrase.controlFlowLoops.declaredAsType': 'it is declared As {asType}',

	// declarationsMembers.ts
	'vba.phrase.declarationsMembers.kindVariable': 'variable',
	'vba.phrase.declarationsMembers.kindUserDefinedType': 'user-defined type',
	'vba.phrase.declarationsMembers.kindTypeField': 'type field',
	'vba.phrase.declarationsMembers.kindEnum': 'enum',
	'vba.phrase.declarationsMembers.kindEnumMember': 'enum member',
	'vba.phrase.declarationsMembers.kindDeclareProcedure': 'Declare procedure',
	'vba.phrase.declarationsMembers.kindProcedure': 'procedure',
	'vba.phrase.declarationsMembers.kindParameter': 'parameter',
	'vba.phrase.declarationsMembers.expectedIndexParameterSingle': 'Expected 1 index parameter, but found {actual}.',
	'vba.phrase.declarationsMembers.expectedIndexParameterPlural': 'Expected {expected} index parameters, but found {actual}.',
	'vba.phrase.declarationsMembers.indexParamArrayShapeMismatch': 'Index parameter {index} array shape must match.',
	'vba.phrase.declarationsMembers.indexParamPassingModeMismatch': 'Index parameter {index} passing mode must match.',
	'vba.phrase.declarationsMembers.indexParamNameMismatch': "Index parameter {index} must keep its name: expected '{expected}', found '{actual}'.",
	'vba.phrase.declarationsMembers.indexParamTypeMismatch': 'Index parameter {index} type must match: expected {expected}, found {actual}.',
	'vba.phrase.declarationsMembers.classProcedureSubject': 'In a class module, a procedure',
	'vba.phrase.declarationsMembers.classEventSubject': 'In a class module, an Event',
	'vba.phrase.declarationsMembers.classDeclareSubject': 'In a class module, a Declare',
	'vba.phrase.declarationsMembers.procedureSubject': 'A procedure',
	'vba.phrase.declarationsMembers.eventSubject': 'An Event',
	'vba.phrase.declarationsMembers.declareSubject': 'A Declare',

	// declarationsPlacement.ts
	'vba.phrase.declarationsPlacement.kindVariable': 'variable',
	'vba.phrase.declarationsPlacement.kindUserDefinedType': 'user-defined type',
	'vba.phrase.declarationsPlacement.kindTypeField': 'type field',
	'vba.phrase.declarationsPlacement.kindEnum': 'enum',
	'vba.phrase.declarationsPlacement.kindEnumMember': 'enum member',
	'vba.phrase.declarationsPlacement.kindDeclareProcedure': 'Declare procedure',
	'vba.phrase.declarationsPlacement.kindConditionalCompilerConstant': 'conditional compiler constant',
	'vba.phrase.declarationsPlacement.kindProcedure': 'procedure',
	'vba.phrase.declarationsPlacement.kindParameter': 'parameter',
	'vba.phrase.declarationsPlacement.keywordStatement': '{keyword} statement',
	'vba.phrase.declarationsPlacement.declBelongBeforeProcedures': '{label} belong in the module declarations section, before procedures.',
	'vba.phrase.declarationsPlacement.declInActiveConditionalBelongBeforeProcedures': '{label} in the active conditional-compilation branch belong in the module declarations section, before procedures.',
	'vba.phrase.declarationsPlacement.declInConditionalBelongBeforeProcedures': '{label} in a conditional-compilation branch belong in the module declarations section, before procedures.',
	'vba.phrase.declarationsPlacement.declareStatements': 'Declare statements',
	'vba.phrase.declarationsPlacement.eventDeclarations': 'Event declarations',
	'vba.phrase.declarationsPlacement.constDeclarations': 'Const declarations',
	'vba.phrase.declarationsPlacement.moduleVariableDeclarations': 'Module variable declarations',
	'vba.phrase.declarationsPlacement.typeDeclarations': 'Type declarations',
	'vba.phrase.declarationsPlacement.enumDeclarations': 'Enum declarations',
	'vba.phrase.declarationsPlacement.deftypeStatements': '{keyword} statements',

	// declarationsTypes.ts
	'vba.phrase.declarationsTypes.expectedExpression': 'Expected: expression',
	'vba.phrase.declarationsTypes.expectedNewOrTypeName': 'Expected: New or type name',
	'vba.phrase.declarationsTypes.asNeedsTypeName': 'As needs a type name',
	'vba.phrase.declarationsTypes.constTakesOneValue': 'a Const takes one value',
	'vba.phrase.declarationsTypes.declarationTakesAsOrNothing': 'a declaration takes As and a type there, or nothing',
	'vba.phrase.declarationsTypes.unexpectedAfterHeader': "Unexpected '{token}' after the header.",
	'vba.phrase.declarationsTypes.implementsNeedsInterface': "Implements takes an interface name, and '{token}' is none.",
	'vba.phrase.declarationsTypes.newKindPrimitive': 'a VBA primitive type',
	'vba.phrase.declarationsTypes.newKindExternal': 'an external interface type',
	'vba.phrase.declarationsTypes.newKindHost': 'a host object-model type',
	'vba.phrase.declarationsTypes.newKindDocument': 'a document module type',
	'vba.phrase.declarationsTypes.newKindEnum': 'an Enum type',
	'vba.phrase.declarationsTypes.newKindUserType': 'a user-defined Type',
	'vba.phrase.declarationsTypes.newKindAmbiguous': 'an ambiguous project type',
	'vba.phrase.declarationsTypes.newKindModule': 'a module qualifier',
	'vba.phrase.declarationsTypes.newKindCreatable': 'a creatable project type',

	// declarationsValues.ts
	'vba.phrase.declarationsValues.invalidDataTypeForConstant': 'Invalid data type for constant',
	'vba.phrase.declarationsValues.runtimeVbaFunction': "'{name}', a VBA function evaluated as the code runs,",
	'vba.phrase.declarationsValues.theCall': "the call '{name}(...)'",
	'vba.phrase.declarationsValues.optionalArrayDefaultScalar': 'Optional array parameter defaults cannot be scalar values.',

	// declares.ts
	'vba.phrase.declares.libMustFollowName': "Lib and the library's name come straight after the name",
	'vba.phrase.declares.expectedLib': 'Expected: Lib',
	'vba.phrase.declares.clauseTakesStringLiteral': "{clause} takes a string literal, and '{token}' is none",
	'vba.phrase.declares.expectedStringConstant': 'Expected: string constant',
	'vba.phrase.declares.subNoAsClause': 'a Sub returns nothing, so it takes no As clause',
	'vba.phrase.declares.typeSuffixGivesReturnType': "the type character '{suffix}' already gives the return type",
	'vba.phrase.declares.asAnyNotReturnType': 'As Any is for a parameter, not a return type',
	'vba.phrase.declares.functionNoFixedLengthString': 'a Declare Function cannot return a fixed-length String',
	'vba.phrase.declares.cdeclRefused': "is declared CDecl, which Office on Windows refuses: every call to it raises Run-time error '49': Bad DLL calling convention",
	'vba.phrase.declares.emptyLib': "names no library, Lib \"{lib}\": every call to it raises Run-time error '48': File not found",
	'vba.phrase.declares.emptyAlias': "names no entry point, Alias \"{alias}\": every call to it raises Run-time error '453': Can't find DLL entry point",
	'vba.phrase.declares.zeroOrdinalAlias': "names entry point {alias}, an ordinal no library has: every call to it raises Run-time error '452': Can't find DLL entry point 0",

	// directiveForms.ts
	'vba.phrase.directiveForms.colonEffectIf': 'opens no #If block, so the #Else, #ElseIf or #End If after it has no #If',
	'vba.phrase.directiveForms.colonEffectElse': 'starts no new arm: it belongs to the arm above it',
	'vba.phrase.directiveForms.colonEffectEnd': 'closes no #If block',
	'vba.phrase.directiveForms.colonEffectConst': 'defines no constant',
	'vba.phrase.directiveForms.constValue': '#Const value',
	'vba.phrase.directiveForms.directiveCondition': '#{directiveKind} condition',
	'vba.phrase.directiveForms.asBoolean': 'True or False',
	'vba.phrase.directiveForms.asNumber': 'a number',
	'vba.phrase.directiveForms.asDate': 'a date',

	// docComments.ts
	'vba.phrase.docComments.fixRemoveRepeatedTag': 'Remove the repeated <{tag}>',
	'vba.phrase.docComments.fixNameParam': "Name the <param> '{name}'",
	'vba.phrase.docComments.fixRemoveParam': 'Remove the <param>',
	'vba.phrase.docComments.fixRenameParam': "Rename the <param> to '{name}'",
	'vba.phrase.docComments.fixRemoveParamFor': "Remove the <param> for '{name}'",
	'vba.phrase.docComments.fixRemoveReturns': 'Remove the <returns>',
	'vba.phrase.docComments.fixAddAllMissingParams': 'Add the {count} missing <param> tags',
	'vba.phrase.docComments.fixAddParam': "Add a <param> for '{name}'",
	'vba.phrase.docComments.fixAddReturns': 'Add a <returns>',

	// expressionsArithmetic.ts
	'vba.phrase.expressionsArithmetic.holdsValue': "'{name}', which holds {value}",
	'vba.phrase.expressionsArithmetic.stringLiteral': 'string literal {token}',
	'vba.phrase.expressionsArithmetic.constantIsValue': "constant '{name}', which is {value}",
	'vba.phrase.expressionsArithmetic.aDate': 'a Date',
	'vba.phrase.expressionsArithmetic.aBoolean': 'a Boolean',
	'vba.phrase.expressionsArithmetic.keywordConvertsToBoolean': "'{keyword}' converts {what} to Boolean",
	'vba.phrase.expressionsArithmetic.forConvertsStart': 'For converts {what} to a number for its start',
	'vba.phrase.expressionsArithmetic.forConvertsEnd': 'For converts {what} to a number for its end',
	'vba.phrase.expressionsArithmetic.forConvertsStep': 'For converts {what} to a number for its step',
	'vba.phrase.expressionsArithmetic.caseComparesUnreadable': 'Case compares {what} with {as}, which cannot read it',
	'vba.phrase.expressionsArithmetic.caseComparesNumber': 'Case compares {what} with a number',

	// expressionsDivision.ts
	'vba.phrase.expressionsDivision.zeroDividedByZero': "Expression divides zero by zero with '/'. This will raise Run-time error '6': Overflow.",
	'vba.phrase.expressionsDivision.zeroDivisor': "Expression uses '{operator}' with a zero divisor. This will raise Run-time error '11': Division by zero.",

	// expressionsSyntax.ts
	'vba.phrase.expressionsSyntax.runtimeCallForbidsParens': "Standalone '{name}()' cannot use empty parentheses in statement context; use '{name}' as a statement or use it in an expression.",
	'vba.phrase.expressionsSyntax.procedureCallForbidsParens': 'Standalone zero-argument procedure calls cannot use empty parentheses unless they are prefixed with Call or used in an expression.',
	'vba.phrase.expressionsSyntax.invalidOperatorSequence': "Invalid operator sequence '{text}'; this will fail to compile as a syntax error.",
	'vba.phrase.expressionsSyntax.assignmentCommaStartsNothing': "An assignment takes one value; the ',' after it starts nothing.",
	'vba.phrase.expressionsSyntax.typeOfLiteral': '{token} is a literal',
	'vba.phrase.expressionsSyntax.typeOfSignStartsValue': "'{token}' starts a value",
	'vba.phrase.expressionsSyntax.typeOfVbaKeywordFunction': "{name} is one of VBA's own functions, which the VBE reads as a keyword here",
	'vba.phrase.expressionsSyntax.typeOfParenthesizedOperand': "TypeOf takes its operand without parentheses: 'TypeOf o Is Collection'.",
	'vba.phrase.expressionsSyntax.typeOfTestsObject': 'TypeOf tests an object, and {what}.',
	'vba.phrase.expressionsSyntax.typeOfTestsClass': 'TypeOf tests for a class, and {target} is a value type.',
	'vba.phrase.expressionsSyntax.typeOfNeedsIs': "TypeOf requires 'Is <class>' after its operand: 'TypeOf o Is Collection'.",
	'vba.phrase.expressionsSyntax.typeOfIsNeedsTypeName': "TypeOf ... Is takes a class or interface name, and '{token}' is none.",
	'vba.phrase.expressionsSyntax.newNeedsClassName': "New takes a class name, and '{token}' is none.",
	'vba.phrase.expressionsSyntax.commaInValueParens': "Parentheses around a value expression cannot contain ','.",
	'vba.phrase.expressionsSyntax.hasNoCondition': "'{token}' has no condition.",
	'vba.phrase.expressionsSyntax.hasNothingAfterIt': "'{token}' has nothing after it.",
	'vba.phrase.expressionsSyntax.selectCaseNothingToTest': "'Select Case' has nothing to test.",
	'vba.phrase.expressionsSyntax.hasNothingBeforeIt': "'{token}' has nothing before it.",

	// handlerFlow.ts
	'vba.phrase.handlerFlow.callsItself': 'calls itself',
	'vba.phrase.handlerFlow.whichCallsSep': ', which calls ',
	'vba.phrase.handlerFlow.callsChain': 'calls {chain},',

	// localDeclarationOrder.ts
	'vba.phrase.localDeclarationOrder.declaration': 'declaration',
	'vba.phrase.localDeclarationOrder.becameImplicitVariable': 'became an implicit variable',
	'vba.phrase.localDeclarationOrder.namedModuleDeclaration': "named the module's declaration",

	// longLongNarrowing.ts
	'vba.phrase.longLongNarrowing.targetAType': "'{name}', a {type},",
	'vba.phrase.longLongNarrowing.targetAnType': "'{name}', an {type},",
	'vba.phrase.longLongNarrowing.arrayBound': 'an array bound',
	'vba.phrase.longLongNarrowing.arrayIndex': 'an array index',
	'vba.phrase.longLongNarrowing.paramOfProcedure': "the {type} '{paramName}' of '{signatureName}'",
	'vba.phrase.longLongNarrowing.byValParamOfProcedure': "the ByVal {type} '{paramName}' of '{signatureName}'",
	'vba.phrase.longLongNarrowing.wholeNumberArgument': "{name}'s whole-number argument",
	'vba.phrase.longLongNarrowing.longCounter': "the Long counter '{name}'",

	// moduleKind.ts
	'vba.phrase.moduleKind.publicKind': 'Public {kind}',
	'vba.phrase.moduleKind.globalKind': 'Global {kind}',
	'vba.phrase.moduleKind.noType': 'no type',
	'vba.phrase.moduleKind.workbookDocumentModule': 'workbook document module',
	'vba.phrase.moduleKind.worksheetDocumentModule': 'worksheet document module',
	'vba.phrase.moduleKind.chartDocumentModule': 'chart document module',
	'vba.phrase.moduleKind.documentDocumentModule': 'document document module',
	'vba.phrase.moduleKind.userFormDocumentModule': 'UserForm document module',
	'vba.phrase.moduleKind.unknownDocumentModule': 'unknown document module',
	'vba.phrase.moduleKind.standardModule': 'standard module',
	'vba.phrase.moduleKind.classModule': 'class module',
	'vba.phrase.moduleKind.userformModule': 'userform module',

	// moduleMembers.ts
	'vba.phrase.moduleMembers.subHasNoValueToAssign': "'{name}' is a Sub, which has no value to assign. This is a VBE compile error: Expected Function or variable.",
	'vba.phrase.moduleMembers.functionCallNotAssignable': "'{name}' is a Function returning {asType}, and a call cannot be assigned to. This is a VBE compile error: Function call on left-hand side of assignment must return Variant or Object.",
	'vba.phrase.moduleMembers.kindModuleVariable': 'a module variable',
	'vba.phrase.moduleMembers.kindConstant': 'a constant',
	'vba.phrase.moduleMembers.kindEnumMember': 'an Enum member',

	// numericLiterals.ts
	'vba.phrase.numericLiterals.dateIsEmpty': 'is empty',
	'vba.phrase.numericLiterals.dateInvalidHour': 'names hour {hour}; hours run 0 to 23',
	'vba.phrase.numericLiterals.dateInvalidMinute': 'names minute {minute}; minutes run 0 to 59',
	'vba.phrase.numericLiterals.dateInvalidSecond': 'names second {second}; seconds run 0 to 59',
	'vba.phrase.numericLiterals.dateInvalidMonth': 'names month {month}, which no calendar has',
	'vba.phrase.numericLiterals.dateYearPast9999': 'names a year past 9999',
	'vba.phrase.numericLiterals.dateMonthZero': 'names month 0',
	'vba.phrase.numericLiterals.dateInvalidDay': 'names day {day} in a month of {daysInMonth} days',

	// paramArrayUse.ts
	'vba.phrase.paramArrayUse.lateBoundMember': "a member of late-bound '{receiver}', which may take it ByRef",
	'vba.phrase.paramArrayUse.memberTakesByRef': "'{receiver}.{member}', which takes it ByRef",
};
