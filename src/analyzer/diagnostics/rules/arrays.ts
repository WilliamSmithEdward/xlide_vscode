// Rule family: array declaration and allocation rules (audit #0).
//
// Public barrel re-exporting ReDim target/bounds validation, unallocated
// dynamic-array access, Erase targets, LBound/UBound argument checks, array
// shape tracking, and fixed-array subscript bounds checks.

export {
	moduleOptionBase,
	redimTargetBounds,
} from './arraysTokens';

export {
	checkArrayBoundIntrinsicArguments,
	checkArrayDeclarationBounds,
	checkIndexedNextCounters,
	checkInvalidRedimTargets,
	checkRedimImpossibleBounds,
	checkRedimPreserveDimensions,
	checkRedimTypeChange,
} from './arraysRedim';

export {
	checkEraseTargets,
	checkUnallocatedDynamicArrayAccess,
} from './arraysAllocation';

export {
	arrayValueShape,
	elementOperandEndingAt,
	elementOperandStartingAt,
	elementsWrittenIn,
	knownArrayShapes,
	knownArrayShapesAt,
	literalDimensions,
	localFixedArrays,
	parseFixedArrayBoundsForDecl,
	rangeValueBlock,
	redimShapesAt,
	singleCellValue,
	type ArrayDimensionBound,
	type ElementOperand,
	type FixedArrayBound,
	type StringValueOf,
	type SubscriptHit,
} from './arraysShapes';

export {
	checkFixedArraySubscriptBounds,
	dimensionCountViolation,
	shapeSubscriptViolation,
	subscriptViolation,
} from './arraysSubscripts';
