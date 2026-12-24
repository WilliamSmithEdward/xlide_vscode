// Rule family: expression call-parentheses checks and call-form helpers.

import { standaloneEmptyParenthesizedCallStatement, standaloneMultiArgParenthesizedCallStatement } from '../../call/callContext';
import type { MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { resolveRuntimeFunction } from '../../runtime/vbaRuntime';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { qualifiedProcedureKey, type VbaProcedureSignature, type VbaSymbol } from '../../symbols/symbolModel';
import { type PushFn } from '../analysisContext';
import { callableAcceptsZeroArguments, type CallableTypeSignature } from '../callExtraction';
import {
	bareCallableSourceShadowed,
	callableSignatureFor,
	resolveExactMemberCompletion,
	runtimeCallableSourceShadowed,
	type SourceNameScope,
	sourceNameScopeFor,
} from '../typeInference';
import {
	isInactiveNode,
	firstExecutableTokenIndex,
	statementTokens,
	tokenName,
	tokenText,
	topLevelOperatorIndex,
	type ProcedureStatementVisitor,
} from '../walker';
import { blockHeaderStatements } from '../blockHeaders';
import { t } from '../../i18n';

/**
 * Rule: when a Function is used inside an expression, its argument list must be
 * parenthesized (`x = Foo(1, 2)`). The parenless form (`Foo 1, 2`) is only a
 * call-statement form and becomes a VBE syntax error after `=`.
 */
export function checkExpressionCallParens(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	push: PushFn,
	activity?: ConditionalActivityTracker,
): ProcedureStatementVisitor {
	const functions = expressionCallableFunctionNames(symbols, projectProcedures);
	return (member) => {
		const sourceNames = sourceNameScopeFor(symbols, member, projectVisibleSymbols);
		const check = (span: Span) => {
			const hit = parenlessExpressionCall(source, span, functions, sourceNames);
			if (hit) {
				push(
					'expressionCallRequiresParens',
					t('vba.diag.expressions.functionCallArgumentsInAnExpression', { name: hit.name }),
					hit.span,
				);
			}
		};
		// A block's own line tests a condition too, and the statement walk
		// does not reach it: `If Twice 3 > 2 Then`, `Do While Twice 3 > 2`,
		// `Loop Until Twice 3` (issue #1726). An ElseIf line is a statement
		// of the walk already.
		const blockLines = (body: readonly BodyNode[]) => {
			for (const node of body) {
				if (isLeafStatement(node) || !('body' in node) || isInactiveNode(activity, node)) {
					continue;
				}
				if (node.kind === 'IfBlock' && node.branches[0]) {
					check(node.branches[0].headerSpan);
				}
				const { before, after } = blockHeaderStatements(source, node);
				for (const line of [before, after]) {
					if (line) {
						check(line.span);
					}
				}
				blockLines(node.body);
			}
		};
		blockLines(member.body);
		return (stmt) => {
			// A one-line If's condition, then each statement it carries (issue #1726).
			for (const span of [stmt.span, ...(stmt.kind === 'Statement' ? stmt.singleLineIfBranches ?? [] : [])]) {
				check(span);
			}
		};
	};
}

interface ExpressionCallableFunctions {
	bare: Set<string>;
	qualified: Set<string>;
}

function expressionCallableFunctionNames(
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
): ExpressionCallableFunctions {
	const bare = new Set<string>();
	const qualified = new Set<string>();
	for (const member of symbols.root.children ?? []) {
		if (member.kind === 'function' || member.kind === 'propertyGet') {
			bare.add(member.name.toLowerCase());
		}
	}
	for (const [key, candidates] of projectProcedures ?? []) {
		if (candidates.length !== 1 || candidates[0].kind !== 'function') {
			continue;
		}
		if (key.includes('.')) {
			qualified.add(key);
		} else if (!bare.has(key)) {
			bare.add(key);
		}
	}
	return { bare, qualified };
}

function parenlessExpressionCall(
	source: string,
	span: Span,
	functions: ExpressionCallableFunctions,
	sourceNames?: SourceNameScope,
): { name: string; span: Span } | undefined {
	const toks = statementTokens(source, span);
	if (toks.length === 0) {
		return undefined;
	}
	let eq: number;
	let end = toks.length;
	const condition = conditionTokenRange(toks);
	if (condition) {
		eq = condition.from - 1;
		end = condition.to;
	} else {
		if (isNonAssignmentStatementLeader(tokenText(toks[firstExecutableTokenIndex(toks)]))) {
			return undefined;
		}
		eq = topLevelOperatorIndex(toks, '=');
		if (eq < 0) {
			return undefined;
		}
	}

	for (let i = eq + 1; i < end - 1; i++) {
		const tok = toks[i];
		const name = tokenName(tok);
		if (!name || !isExpressionCallableAt(toks, i, name, functions, sourceNames)) {
			continue;
		}
		if (i > eq + 1 && toks[i - 1].rawText === '.') {
			const qualifier = tokenName(toks[i - 2]);
			if (!qualifier || !functions.qualified.has(qualifiedProcedureKey(qualifier, name))) {
				continue; // object member calls need receiver typing before we can be precise
			}
		}
		const next = toks[i + 1];
		if (!isParenlessArgumentStart(next)) {
			continue;
		}
		const gap = source.slice(span.start + tok.end, span.start + next.start);
		if (!/\s/.test(gap)) {
			continue;
		}
		return {
			name,
			span: { start: span.start + tok.start, end: span.start + tok.end },
		};
	}
	return undefined;
}

/**
 * The tokens of the condition a statement tests, which is an expression as
 * an assignment's value is: after If or ElseIf up to Then, after While, and
 * after Do or Loop with While or Until (issue #1726). `If Twice 3 > 2 Then`
 * is a Syntax error in the VBE as `n = Twice 3` is.
 */
function conditionTokenRange(toks: readonly VbaToken[]): { from: number; to: number } | undefined {
	const first = firstExecutableTokenIndex(toks);
	const lead = tokenText(toks[first]);
	if (lead === 'if' || lead === 'elseif') {
		const then = toks.findIndex((tok, i) => i > first && tok.kind === 'keyword' && tokenText(tok) === 'then');
		return { from: first + 1, to: then < 0 ? toks.length : then };
	}
	if (lead === 'while') {
		return { from: first + 1, to: toks.length };
	}
	const next = tokenText(toks[first + 1]);
	if ((lead === 'do' || lead === 'loop') && (next === 'while' || next === 'until')) {
		return { from: first + 2, to: toks.length };
	}
	return undefined;
}

function isExpressionCallableAt(
	toks: readonly VbaToken[],
	index: number,
	name: string,
	functions: ExpressionCallableFunctions,
	sourceNames?: SourceNameScope,
): boolean {
	if (index > 1 && toks[index - 1].rawText === '.') {
		const qualifier = tokenName(toks[index - 2]);
		return qualifier
			? functions.qualified.has(qualifiedProcedureKey(qualifier, name))
			: false;
	}
	if (index > 0 && (toks[index - 1].rawText === '.' || toks[index - 1].rawText === '!')) {
		return false;
	}
	if (bareCallableSourceShadowed(name, sourceNames)) {
		return false;
	}
	if (functions.bare.has(name.toLowerCase())) {
		return true;
	}
	if (runtimeCallableSourceShadowed(name, sourceNames)) {
		return false;
	}
	return resolveRuntimeFunction(name)?.kind === 'function';
}

export function isParenlessArgumentStart(tok: VbaToken | undefined): boolean {
	if (!tok) {
		return false;
	}
	switch (tok.kind) {
		case 'identifier':
		case 'bracketedIdentifier':
		case 'integerLiteral':
		case 'floatLiteral':
		case 'stringLiteral':
		case 'dateLiteral':
			return true;
		case 'keyword':
			return !isInfixExpressionKeyword(tok.rawText);
		default:
			return false;
	}
}

function isInfixExpressionKeyword(text: string): boolean {
	switch (text.toLowerCase()) {
		case 'and':
		case 'or':
		case 'xor':
		case 'eqv':
		case 'imp':
		case 'is':
		case 'like':
		case 'mod':
			return true;
		default:
			return false;
	}
}

export function isNonAssignmentStatementLeader(word: string): boolean {
	switch (word) {
		case 'if':
		case 'elseif':
		case 'for':
		case 'do':
		case 'loop':
		case 'while':
		case 'select':
		case 'case':
			return true;
		default:
			return false;
	}
}

export function implicitParenthesizedBareCallableCall(
	source: string,
	span: Span,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
): { name: string; span: Span } | undefined {
	const call = standaloneEmptyParenthesizedCallStatement(source, span);
	if (!call || call.isMember) {
		return undefined;
	}
	const signature = callableSignatureFor(call.name, moduleSignatures, sourceNames);
	if (!signature || !callableAcceptsZeroArguments(signature)) {
		return undefined;
	}
	return {
		name: call.name,
		span: call.span,
	};
}

// A standalone `mySub2("a", "b", "C")` wraps a multi-argument list in
// parentheses without `Call`: the VBE "Expected: =" compile error. Scoped to a
// callee that resolves to a known procedure so unknown names (which could be
// array indexing or external references) stay silent:
//   - bare names bind to same-module/unique-exported project Sub/Function/Declare;
//   - `Module.Proc(...)` binds to an exported standard-module procedure through
//     its deterministic qualified key (the same resolution the argument-count
//     rule uses).
// Object member/property calls (`obj.Method(a, b)`) are deliberately deferred:
// a non-empty single-argument member form is legal (`ActiveSheet.Range("A1")`)
// and multi-argument member/default-member forms are unproven. The
// single-argument ByVal-grouping form is excluded by the >= 2 argument guard in
// the shared helper.
export function implicitParenthesizedMultiArgCall(
	source: string,
	span: Span,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
): { name: string; span: Span } | undefined {
	const call = standaloneMultiArgParenthesizedCallStatement(source, span);
	if (!call) {
		return undefined;
	}
	if (call.isMember) {
		// `(1, 2)` is no expression, so the statement is a Syntax error
		// whatever the receiver is: `c.Calc (1, 2)` on a class, `.Calc (1, 2)`
		// in a With, `ActiveSheet.Range ("A1", "B2")` (issue #224, measured).
		return {
			name: call.qualifier ? `${call.qualifier}.${call.name}` : call.name,
			span: call.span,
		};
	}
	if (!callableSignatureFor(call.name, moduleSignatures, sourceNames)) {
		return undefined;
	}
	return {
		name: call.name,
		span: call.span,
	};
}

export function implicitParenthesizedMemberCall(
	source: string,
	span: Span,
	memberCtx: MemberCompletionContext,
): { name: string; span: Span } | undefined {
	const call = standaloneEmptyParenthesizedCallStatement(source, span);
	if (!call || !call.isMember) {
		return undefined;
	}
	if (
		call.startsWithLeadingDot &&
		!resolveExactMemberCompletion(source, call.name, call.calleeEndOffset, memberCtx)
	) {
		return undefined;
	}
	return { name: call.name, span: call.span };
}
