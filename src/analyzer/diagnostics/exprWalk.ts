// Shared expression-tree traversal for diagnostics that consume the §5.6
// expression AST (MS-VBAL 5.6).
//
// Several rules walk a procedure body to visit specific expression nodes -
// `TypeOf ... Is`, binary `Is`, scalar-requiring binary operators, and (as the
// binder cashes in more families) others. They all need the SAME two-level walk:
// find every root expression in the body (assignment sides, call callee and
// arguments, `If`/`ElseIf` conditions, `For` start, end and `Step` values, and
// nested block bodies), then recurse each expression into all of its
// sub-expressions. Re-implementing that walk per
// rule triplicated a traversal that must stay consistent: a new `BodyNode` or
// `ExprNode` kind would otherwise have to be added in every copy or rules would
// silently miss nodes. This module owns the one walk; rules filter by `exprKind`.

import type { BodyNode, ExprNode, ModuleNode, ProcedureNode } from '../parser/nodes';
import type { ConditionalActivityTracker } from '../conditional/conditionalCompilation';
import { activeModuleMembers, isInactiveNode } from './walker';
import { statementOperandRoots } from './statementOperands';

/**
 * A rule's per-procedure expression visitor: the factory does the rule's
 * per-member setup (type env, shape env, and so on) and returns a callback invoked for
 * every expression node in that member's body.
 */
export type ProcedureExpressionVisitor = (member: ProcedureNode) => (expr: ExprNode) => void;

/**
 * Runs ONE shared expression walk per active procedure, dispatching every
 * expression node to each registered rule visitor - so N expression-consuming
 * rules cost one tree traversal per body instead of N. Each visitor reports
 * through its own buffer, so registry-order output is preserved.
 */
export function walkProcedureExpressions(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	factories: readonly ProcedureExpressionVisitor[],
	hooks?: {
		beforeMember?: (member: ProcedureNode) => void;
		skipBody?: (member: ProcedureNode) => boolean;
	},
): void {
	if (factories.length === 0) {
		return;
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		hooks?.beforeMember?.(member);
		// Skipped before its visitors are built, as in walkProcedureStatements.
		if (hooks?.skipBody?.(member)) {
			continue;
		}
		const visitors = factories.map((factory) => factory(member));
		forEachExpressionInBody(member.body, activity, (expr) => {
			for (const visit of visitors) {
				visit(expr);
			}
		});
	}
}

/**
 * Visits every expression node - each root expression and all of its
 * sub-expressions - reachable in a procedure body, skipping inactive
 * conditional-compilation regions. Rules narrow to the nodes they care about by
 * testing `expr.exprKind` inside `visit`.
 */
export function forEachExpressionInBody(
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	visit: (expr: ExprNode) => void,
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		switch (node.kind) {
			case 'Assignment':
				forEachSubExpression(node.lhs, visit);
				forEachSubExpression(node.rhs, visit);
				break;
			case 'Call':
				forEachSubExpression(node.callee, visit);
				for (const arg of node.args) {
					if (arg.value) {
						forEachSubExpression(arg.value, visit);
					}
				}
				break;
			case 'Statement':
				// Case items, Print # and Debug.Print items, file and record
				// numbers, single-line If arms (statementOperands.ts).
				for (const root of statementOperandRoots(node)) {
					forEachSubExpression(root, visit);
				}
				break;
			case 'IfBlock':
				for (const branch of node.branches) {
					if (branch.condition && !activity?.isInactive(branch.headerSpan)) {
						forEachSubExpression(branch.condition, visit);
					}
				}
				// Arm statements live in the flat body; recurse it for nested exprs.
				forEachExpressionInBody(node.body, activity, visit);
				break;
			case 'ForBlock':
				for (const bound of node.boundExpressions ?? []) {
					forEachSubExpression(bound, visit);
				}
				forEachExpressionInBody(node.body, activity, visit);
				break;
			default:
				if ('body' in node && Array.isArray(node.body)) {
					forEachExpressionInBody(node.body, activity, visit);
				}
		}
	}
}

/** Visits `expr` and every nested sub-expression (pre-order, iterative to avoid stack overflow on long chains). */
export function forEachSubExpression(expr: ExprNode, visit: (expr: ExprNode) => void): void {
	const stack: ExprNode[] = [expr];
	while (stack.length > 0) {
		const current = stack.pop()!;
		visit(current);
		switch (current.exprKind) {
			case 'BinaryExpr':
				stack.push(current.right, current.left);
				break;
			case 'UnaryExpr':
				stack.push(current.operand);
				break;
			case 'ParenExpr':
				stack.push(current.inner);
				break;
			case 'IndexExpr':
				for (let i = current.args.length - 1; i >= 0; i--) {
					const value = current.args[i].value;
					if (value) {
						stack.push(value);
					}
				}
				stack.push(current.callee);
				break;
			case 'MemberAccessExpr':
				if (current.object) {
					stack.push(current.object);
				}
				break;
			case 'TypeOfIsExpr':
				stack.push(current.operand);
				break;
			default:
				break; // LiteralExpr / IdentifierExpr / NewExpr / AddressOfExpr: leaves
		}
	}
}
