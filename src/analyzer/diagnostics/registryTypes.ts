// Shared types for the diagnostics rule registry.

import type { PushFn, RulePassContext } from './analysisContext';
import type { ProcedureStatementVisitor } from './walker';
import type { ProcedureExpressionVisitor } from './exprWalk';

/**
 * One registered rule: a stable name plus exactly one execution form.
 *
 * - `run` rules own their full traversal (module-level rules, rules with
 *   cross-member state, and rules whose internal walk order is part of their
 *   output order).
 * - `procedureStatements` rules are per-statement: the factory does the
 *   rule's per-pass setup and returns a visitor for the ONE shared
 *   procedure-statement walk (audit #0), instead of each rule walking the
 *   AST itself.
 * - `procedureExpressions` rules are per-expression: the factory returns a
 *   per-member visitor for the ONE shared expression-tree walk, so the operand
 *   rules cost a single traversal per body between them rather than one each.
 *
 * Every rule reports through its own buffered `push`, and runRules flushes
 * the buffers in registry order, so all forms preserve the engine's
 * historical rule-major diagnostic order.
 */
export interface DiagnosticRuleEntry {
	name: string;
	/** Eager rule keeps full module facts but can restrict its procedure body checks. */
	incrementalProcedureBodies?: boolean;
	run?(ctx: RulePassContext, push: PushFn): void;
	procedureStatements?(ctx: RulePassContext, push: PushFn): ProcedureStatementVisitor;
	/**
	 * The statement visitor also takes each block's header line as a
	 * statement: a For's bounds, a Select Case subject, a Do, Loop or While
	 * condition, a With subject (issue #233). For rules that judge an
	 * expression wherever it stands, and read no statement form.
	 */
	blockHeaders?: boolean;
	procedureExpressions?(ctx: RulePassContext, push: PushFn): ProcedureExpressionVisitor;
}
