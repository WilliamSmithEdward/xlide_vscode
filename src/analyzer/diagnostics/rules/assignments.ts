// Rule family: assignment target, type, Set, Mid, and missing-return rules.
//
// Public barrel re-exporting assignment diagnostics and target-analysis helpers.

export {
	checkConstAssignment,
	memberAssignmentTarget,
	scalarFunctionCallTarget,
} from './assignmentsTargets';

export {
	checkAssignmentTypes,
} from './assignmentsTypes';

export {
	lateBoundReceiver,
} from './assignmentsMembers';

export {
	checkMidStatementLiteralTarget,
	checkMissingReturnAssignments,
	checkSetAssignments,
} from './assignmentsStatements';
