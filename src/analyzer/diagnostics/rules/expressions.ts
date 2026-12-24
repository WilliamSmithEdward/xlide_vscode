// Rule family: expression syntax, parentheses, division by zero, and string arithmetic.
//
// Public barrel re-exporting expression-level diagnostics and shared helpers.

export {
	checkCallParens,
	checkInvalidExpressionSyntax,
	checkUnbalancedParens,
	incompleteExpression,
	incompleteMemberAccess,
	isNonUnaryBinaryOperator,
	juxtaposedValueIndex,
} from './expressionsSyntax';

export {
	checkDivisionByZeroExpressions,
} from './expressionsDivision';

export {
	checkStringArithmeticOperands,
} from './expressionsArithmetic';

export {
	checkExpressionCallParens,
	isParenlessArgumentStart,
} from './expressionsCallParens';
