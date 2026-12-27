// Canonical English (`en`) diagnostic phrases for arrays, assignments,
// by-name calls, error/object/variant values, and object-state rules.

export const CANONICAL_VBA_PHRASES_PART1_MESSAGES: Readonly<Record<string, string>> = {
	// byNameCalls.ts
	'vba.phrase.byNameCalls.callType': 'call type {value}',
	'vba.phrase.byNameCalls.tooManyArgsOne': "passes {given} argument to {shown}, which takes {max}. This will raise Run-time error '450': Wrong number of arguments or invalid property assignment.",
	'vba.phrase.byNameCalls.tooManyArgsMany': "passes {given} arguments to {shown}, which takes {max}. This will raise Run-time error '450': Wrong number of arguments or invalid property assignment.",
	'vba.phrase.byNameCalls.tooFewArgsOne': "passes {given} argument to {shown}, which needs {required}. This will raise Run-time error '449': Argument not optional.",
	'vba.phrase.byNameCalls.tooFewArgsMany': "passes {given} arguments to {shown}, which needs {required}. This will raise Run-time error '449': Argument not optional.",
	'vba.phrase.byNameCalls.nameWithModule': 'Name it with its module: "{owner}.{name}".',

	// typeFieldArrays.ts
	'vba.phrase.typeFieldArrays.noElements': 'has no elements here: it is a dynamic array field that nothing has ReDimmed, or that Erase emptied. {error}',
	'vba.phrase.typeFieldArrays.dimensionOne': '{count} dimension',
	'vba.phrase.typeFieldArrays.dimensionMany': '{count} dimensions',

	// arraysAllocation.ts
	'vba.phrase.arraysAllocation.forEachUnallocated': "Dynamic array '{name}' is not allocated when For Each asks it for its elements. This will raise Run-time error '92': For loop not initialized.",

	// arraysRedim.ts
	'vba.phrase.arraysRedim.preserveLowerBoundOptionBase': 'The lower bound of dimension {dimension} changes under Preserve, from {lower} to {now}: a bound written without one takes the Option Base.',
	'vba.phrase.arraysRedim.preserveDimensionCountOne': 'Previous ReDim has {previousCount} dimension, but this ReDim Preserve has {currentCount}.',
	'vba.phrase.arraysRedim.preserveDimensionCountMany': 'Previous ReDim has {previousCount} dimensions, but this ReDim Preserve has {currentCount}.',
	'vba.phrase.arraysRedim.preserveBeforeFinalDimension': 'Dimension {dimension} changes before the final dimension.',
	'vba.phrase.arraysRedim.preserveFinalLowerBound': 'The lower bound of dimension {dimension} changes under Preserve.',

	// arraysSubscripts.ts
	'vba.phrase.arraysSubscripts.emptyArray': 'has no element to reach: the array is empty (UBound {upper})',
	'vba.phrase.arraysSubscripts.emptyArrayInDim': 'has no element to reach in dimension {dimension}: the array is empty (UBound {upper})',
	'vba.phrase.arraysSubscripts.aboveUpperBound': 'is above the upper bound {upper}',
	'vba.phrase.arraysSubscripts.aboveUpperBoundInDim': 'is above the upper bound {upper} in dimension {dimension}',
	'vba.phrase.arraysSubscripts.belowLowerBound': 'is below the lower bound {lower}',
	'vba.phrase.arraysSubscripts.belowLowerBoundInDim': 'is below the lower bound {lower} in dimension {dimension}',
	'vba.phrase.arraysSubscripts.belowOptionBase': 'is below the lower bound {lower} (Option Base {lower})',
	'vba.phrase.arraysSubscripts.belowOptionBaseInDim': 'is below the lower bound {lower} in dimension {dimension} (Option Base {lower})',
	'vba.phrase.arraysSubscripts.dimCountOneSubOne': 'has {dimsCount} dimension, and {given} subscript is given here',
	'vba.phrase.arraysSubscripts.dimCountOneSubMany': 'has {dimsCount} dimension, and {given} subscripts are given here',
	'vba.phrase.arraysSubscripts.dimCountManySubOne': 'has {dimsCount} dimensions, and {given} subscript is given here',
	'vba.phrase.arraysSubscripts.dimCountManySubMany': 'has {dimsCount} dimensions, and {given} subscripts are given here',
	'vba.phrase.arraysSubscripts.returnedBy': 'returned by {name}',
	'vba.phrase.arraysSubscripts.scopeProject': 'the project',
	'vba.phrase.arraysSubscripts.scopeModule': 'this module',
	'vba.phrase.arraysSubscripts.readsBoundsOf': "{fn} reads the bounds of '{name}'",
	'vba.phrase.arraysSubscripts.isIndexed': "'{name}' is indexed",
	'vba.phrase.arraysSubscripts.outsideBounds': 'is outside its bounds',
	'vba.phrase.arraysSubscripts.counterFirstPass': "Counter '{name}' is {value} on its first pass",
	'vba.phrase.arraysSubscripts.counterLastPass': "Counter '{name}' reaches {value} on its last pass",
	'vba.phrase.arraysSubscripts.soExpressionIs': 'so {expr} is {value}',
	'vba.phrase.arraysSubscripts.aboveItsUpperBound': 'above its upper bound',
	'vba.phrase.arraysSubscripts.belowItsLowerBound': 'below its lower bound',
	'vba.phrase.arraysSubscripts.isOnFirstPass': 'is {value} on its first pass',
	'vba.phrase.arraysSubscripts.reachesOnLastPass': 'reaches {value} on its last pass',
	'vba.phrase.arraysSubscripts.dimensionOne': '{count} dimension',
	'vba.phrase.arraysSubscripts.dimensionMany': '{count} dimensions',

	// arraysTokens.ts
	'vba.phrase.arraysTokens.optionBaseLower': '{lower} (Option Base {lower})',

	// lockedArrays.ts
	'vba.phrase.lockedArrays.lockForEach': 'the For Each over it',
	'vba.phrase.lockedArrays.lockWithElement': 'the With on its element',
	'vba.phrase.lockedArrays.eraseCannotFree': 'Erase cannot free it',
	'vba.phrase.lockedArrays.redimCannotResize': 'ReDim cannot resize it',
	'vba.phrase.lockedArrays.assignmentCannotReplace': 'an assignment cannot replace it',

	// assignmentsArrays.ts
	'vba.phrase.assignmentsArrays.anArrayElement': 'an array element',
	'vba.phrase.assignmentsArrays.strReturnsNull': '{shown} gives its Null argument back',
	'vba.phrase.assignmentsArrays.chooseIndexOutOfRange': '{shown} names no choice: its index {index} is not 1 to {choices}',
	'vba.phrase.assignmentsArrays.switchNoTrueCondition': '{shown} has no condition that is True',
	'vba.phrase.assignmentsArrays.iifNullBranch': '{shown} takes the branch that is Null',
	'vba.phrase.assignmentsArrays.thisValue': 'this value',
	'vba.phrase.assignmentsArrays.returnsArrayOrEmpty': '{name}(...), which returns Array(...) or Empty,',
	'vba.phrase.assignmentsArrays.anArrayOf': 'an array of {type}',
	'vba.phrase.assignmentsArrays.fixedSizeArrayNoWholeAssign': 'a fixed-size array takes no assignment whole',
	'vba.phrase.assignmentsArrays.namedIsArrayOf': "'{name}' is an array of {type}",
	'vba.phrase.assignmentsArrays.returnsArrayOf': '{label} returns an array of {type}',
	'vba.phrase.assignmentsArrays.holdsElements': '{text} holds {elementType} elements',
	'vba.phrase.assignmentsArrays.isScalarNotArray': '{shown} is a {type}, not an array',

	// assignmentsMembers.ts
	'vba.phrase.assignmentsMembers.assignmentToConstantNotPermitted': 'Assignment to constant not permitted',
	'vba.phrase.assignmentsMembers.usePropertyToChange': 'Use {property} to change it.',

	// assignmentsStatements.ts
	'vba.phrase.assignmentsStatements.holdsClassHere': "'{name}', which holds a {className} here",
	'vba.phrase.assignmentsStatements.activeSheetLabel': 'ActiveSheet, a Worksheet or a Chart',
	'vba.phrase.assignmentsStatements.activeSheetNever': 'ActiveSheet holds a sheet, never a {expected}.',
	'vba.phrase.assignmentsStatements.returnsSheetsObject': "'{text}', which returns a Sheets object",
	'vba.phrase.assignmentsStatements.worksheetsChartsReturnSheets': "Excel's Worksheets and Charts properties return a Sheets object, never a {collection} one.",
	'vba.phrase.assignmentsStatements.stringLiteral': 'string literal',
	'vba.phrase.assignmentsStatements.number': 'number',

	// assignmentsTargets.ts
	'vba.phrase.assignmentsTargets.subHasNoValue': "'{name}' is a Sub, which has no value to assign. This is a VBE compile error: Expected Function or variable.",
	'vba.phrase.assignmentsTargets.functionCallCannotAssign': "'{name}' is a Function returning {asType}, and a call cannot be assigned to. This is a VBE compile error: Function call on left-hand side of assignment must return Variant or Object.",

	// assignmentsText.ts
	'vba.phrase.assignmentsText.applicationName': 'the application name',
	'vba.phrase.assignmentsText.pathSeparator': 'the path separator',
	'vba.phrase.assignmentsText.cellAddress': 'a cell address',
	'vba.phrase.assignmentsText.typeName': 'a type name',
	'vba.phrase.assignmentsText.monthName': 'a month name',
	'vba.phrase.assignmentsText.dayName': 'a day name',

	// assignmentsTypes.ts
	'vba.phrase.assignmentsTypes.holdsArrayFrom': "'{name}', which holds an array from {origin}",
	'vba.phrase.assignmentsTypes.neverAssignedEmpty': "'{name}', which is never assigned and so is Empty",
	'vba.phrase.assignmentsTypes.exprReturnsValue': "'{expr}', which returns {value}",
	'vba.phrase.assignmentsTypes.exprHoldsValue': "'{expr}', which holds {value}",
	'vba.phrase.assignmentsTypes.fixedStringNeverAssigned': "'{name}', a String * {length} never assigned, which holds {length} Chr(0)",
	'vba.phrase.assignmentsTypes.exprHoldsDateAsText': "'{expr}', which holds a Date written as text",
	'vba.phrase.assignmentsTypes.stillNothingError91': "It is still Nothing here, so this will raise Run-time error '91': Object variable or With block variable not set.",
	'vba.phrase.assignmentsTypes.error438Or91WhileNothing': "This will raise Run-time error '438': Object doesn't support this property or method, or '91' while it is Nothing.",
	'vba.phrase.assignmentsTypes.returnsNull': 'returns Null',
	'vba.phrase.assignmentsTypes.holdsNullHere': 'holds Null here',
	'vba.phrase.assignmentsTypes.thisStringLiteral': 'This string literal',
	'vba.phrase.assignmentsTypes.thisString': 'This string',

	// errorValues.ts
	'vba.phrase.errorValues.useOperandOf': 'an operand of {operator}',
	'vba.phrase.errorValues.useOperandOfNot': 'the operand of Not',
	'vba.phrase.errorValues.useOperandOfMinus': 'the operand of -',
	'vba.phrase.errorValues.useDoCondition': 'the Do condition',
	'vba.phrase.errorValues.useLoopCondition': 'the Loop condition',
	'vba.phrase.errorValues.useForBound': 'a bound of the For',
	'vba.phrase.errorValues.useArgumentOf': 'an argument of {name}',
	'vba.phrase.errorValues.useFirstArgumentOf': 'the first argument of {name}',
	'vba.phrase.errorValues.useWorksheetFunctionSumArg': 'an argument of WorksheetFunction.Sum',
	'vba.phrase.errorValues.useJoinArrayElement': 'an element of the array Join is given',
	'vba.phrase.errorValues.useIndexOf': "an index of '{name}'",
	'vba.phrase.errorValues.useByValParam': "the argument of {callee}'s ByVal {param}",
	'vba.phrase.errorValues.useIfCondition': 'the If condition',
	'vba.phrase.errorValues.useSelectCaseSubject': 'the Select Case subject, compared with each Case',
	'vba.phrase.errorValues.useLetInto': "Let into '{name}', a {type}",
	'vba.phrase.errorValues.runtimeError1004Sum': "This will raise Run-time error '1004': Unable to get the Sum property of the WorksheetFunction class.",
	'vba.phrase.errorValues.cbyteOverflowNote': 'whose 2042 or so does not fit a Byte',
	'vba.phrase.errorValues.localHoldsWhatError': "'{name}' holds what {source}, an error value,",
	'vba.phrase.errorValues.isAnErrorValue': '{expr} is an error value',
	'vba.phrase.errorValues.givesAnErrorValue': '{expr} gives an error value',
	'vba.phrase.errorValues.holdsCellErrorValue': '{expr} holds the error value of {formula}',
	'vba.phrase.errorValues.localHoldsErrorFrom': "'{name}' holds an error value from {source} here",
	'vba.phrase.errorValues.localHoldsErrorFromUnquoted': '{name} holds an error value from {source} here',
	'vba.phrase.errorValues.arrayLiteralElement': 'an element {expr} of an array',

	// objectValues.ts
	'vba.phrase.objectValues.or91WhileNothing': "or '91' while it is Nothing",
	'vba.phrase.objectValues.theApplication': 'the Application',
	'vba.phrase.objectValues.applicationNameValue': 'its Name, "Microsoft Excel"',
	'vba.phrase.objectValues.aDocument': 'a Document',
	'vba.phrase.objectValues.documentNameValue': 'its Name, a file name',
	'vba.phrase.objectValues.verbHolds': 'holds',
	'vba.phrase.objectValues.verbIs': 'is',
	'vba.phrase.objectValues.runtimeError450Sentence': "This will raise Run-time error '450': Wrong number of arguments or invalid property assignment.",
	'vba.phrase.objectValues.runtimeError449Sentence': "This will raise Run-time error '449': Argument not optional.",
	'vba.phrase.objectValues.runtimeError438Or91NoComment': "This will raise Run-time error '438': Object doesn't support this property or method, or '91' while it holds no comment.",
	'vba.phrase.objectValues.heldCollection': 'a Collection, whose default member Item needs an index',
	'vba.phrase.objectValues.heldSheets': 'a Sheets collection, whose default member Item needs an index',
	'vba.phrase.objectValues.heldDictionary': 'a Dictionary, whose default member Item needs a key',
	'vba.phrase.objectValues.heldNames': 'a Names collection, whose default member Item needs its argument',
	'vba.phrase.objectValues.heldWorksheetOrChart': 'a Worksheet or a Chart, neither of which has a default member',
	'vba.phrase.objectValues.heldNoDefaultA': 'a {type}, which has no default member',
	'vba.phrase.objectValues.heldNoDefaultAn': 'an {type}, which has no default member',
	'vba.phrase.objectValues.heldNeedsIndexA': 'a {type}, whose default member Item needs an index',
	'vba.phrase.objectValues.heldNeedsIndexAn': 'an {type}, whose default member Item needs an index',
	'vba.phrase.objectValues.chainWorksheetOrChartWhichHas': 'a Worksheet or a Chart, neither of which has',
	'vba.phrase.objectValues.chainTypeWhichHasA': 'a {type}, which has',
	'vba.phrase.objectValues.chainTypeWhichHasAn': 'an {type}, which has',
	'vba.phrase.objectValues.or91NoCellComment': "or '91' where the cell has no comment",
	'vba.phrase.objectValues.aSheetsCollection': 'a Sheets collection',
	'vba.phrase.objectValues.aType': 'a {type}',
	'vba.phrase.objectValues.anType': 'an {type}',
	'vba.phrase.objectValues.defaultMemberNeedsArg': "whose default member {name} takes an argument this read does not give. This will raise Run-time error '449': Argument not optional.",

	// variantValues.ts
	'vba.phrase.variantValues.theString': 'the string "{value}"',
	'vba.phrase.variantValues.theNumber': 'the number {value}',
	'vba.phrase.variantValues.oneCellValue': "one cell's value, which is no array",
	'vba.phrase.variantValues.errorValueFromCVErr': 'an error value from CVErr',
	'vba.phrase.variantValues.emptyAfterForEach': 'Empty, as the For Each above left it',
	'vba.phrase.variantValues.anArrayFrom': 'an array from {origin}',
	'vba.phrase.variantValues.nothingEmpty': 'nothing (it is never assigned, so it is Empty)',

	// classInstanceValues.ts
	'vba.phrase.classInstanceValues.functionReturnsNothingElse': 'the Function {member} returns nothing else',
	'vba.phrase.classInstanceValues.nothingInClassSetsMember': 'nothing in {className} sets {member}',
	'vba.phrase.classInstanceValues.verbAssign': 'assign',
	'vba.phrase.classInstanceValues.verbRead': 'read',

	// objectState.ts
	'vba.phrase.objectState.scopeProject': 'the project',
	'vba.phrase.objectState.scopeModule': 'this module',

	// objectStateFacts.ts
	'vba.phrase.objectStateFacts.nothingBeforeWithMember': "Object variable '{name}' is Nothing before With member access. This will raise Run-time error '91': Object variable or With block variable not set.",
	'vba.phrase.objectStateFacts.setsResultToNothing': 'sets its result to Nothing',
	'vba.phrase.objectStateFacts.neverSetsResultNothing': 'never sets its result, so it returns Nothing',

	// objectStateStatement.ts
	'vba.phrase.objectStateStatement.theResult': "The result '{name}'",
	'vba.phrase.objectStateStatement.objectVariable': "Object variable '{name}'",
	'vba.phrase.objectStateStatement.readsCondition': 'the condition reads',
	'vba.phrase.objectStateStatement.readsSelectCase': 'Select Case reads',
	'vba.phrase.objectStateStatement.readsIif': 'IIf reads',
	'vba.phrase.objectStateStatement.readsNot': "'Not' reads",
	'vba.phrase.objectStateStatement.readsBooleanOp': "'the Boolean operator' reads",
	'vba.phrase.objectStateStatement.theCondition': 'the condition',
	'vba.phrase.objectStateStatement.defaultMemberIndexed': 'default member is indexed',
	'vba.phrase.objectStateStatement.valueIsRead': 'value is read',
	'vba.phrase.objectStateStatement.defaultMemberReadOperand': 'default member is read as an operand',

	// objectStateWalk.ts
	'vba.phrase.objectStateWalk.forEachObjectNothing': "Object variable '{name}' is Nothing when For Each asks it for its elements. This will raise Run-time error '424': Object required.",
	'vba.phrase.objectStateWalk.elementNothingBeforeWithMember': "Element {name} of '{arrayName}' is Nothing before With member access. This will raise Run-time error '91': Object variable or With block variable not set.",
};
