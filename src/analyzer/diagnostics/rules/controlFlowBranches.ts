// Control-flow rules for Else/ElseIf ordering, Case Else, and malformed leaf statements.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import {
	type BodyNode,
	isLeafStatement,
	type ModuleNode,
	type SelectBlockNode,
	type Span,
} from '../../parser/nodes';
import type { PushFn } from '../analysisContext';
import { reportRepeatedKeys, scanConditionalCompilationBranchOrder } from '../rules/shared';
import {
	absoluteSpan,
	activeModuleMembers,
	forEachStatement,
	isInactiveNode,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenText,
} from '../walker';
import { t } from '../../i18n';

export function checkElseBranchOrder(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	checkConditionalCompilationElseBranchOrder(source, mod, push);
	checkIfBlockElseBranchOrder(source, mod, activity, push);
}

function checkConditionalCompilationElseBranchOrder(
	source: string,
	mod: ModuleNode,
	push: PushFn,
): void {
	for (const issue of scanConditionalCompilationBranchOrder(mod).issues) {
		if (issue.kind === 'elseifAfterElse') {
			push(
				'elseBranchOrder',
				t('vba.diag.controlFlow.elseifCannotAppearAfterElseIn'),
				conditionalDirectiveKeywordSpan(source, issue.directive),
			);
		} else {
			push(
				'elseBranchOrder',
				t('vba.diag.controlFlow.onlyOneElseBranchIsAllowed'),
				conditionalDirectiveKeywordSpan(source, issue.directive),
			);
		}
	}
}

function checkIfBlockElseBranchOrder(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			checkIfBlockElseBranchOrderInBody(source, member.body, activity, push);
		}
	}
}

function checkIfBlockElseBranchOrderInBody(
	source: string,
	body: BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (node.kind === 'IfBlock') {
			checkSingleIfBlockElseBranchOrder(source, node, activity, push);
		}
		if ('body' in node && Array.isArray(node.body)) {
			checkIfBlockElseBranchOrderInBody(source, node.body, activity, push);
		}
	}
}

function checkSingleIfBlockElseBranchOrder(
	source: string,
	node: { body: BodyNode[] },
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	// `Else` clauses above the one under test that could be compiled beside it.
	// An `Else` supplied by one arm of a `#If` chain and an `ElseIf` from
	// another arm never appear in the same build, and each arm on its own is
	// ordered correctly (issues/58).
	const elsesAbove: Span[] = [];
	for (const child of node.body) {
		if (isInactiveNode(activity, child)) {
			continue;
		}
		if (child.kind !== 'Statement') {
			continue;
		}
		const toks = statementTokensAfterLeadingLabel(source, child.span);
		const first = toks[0];
		const word = first ? tokenText(first) : undefined;
		if (word !== 'elseif' && word !== 'else') {
			continue;
		}
		if (child.singleLineIfTail) {
			continue; // after a one-line If's colon: never a clause of this block
		}
		const after = elsesAbove.some(
			(prior) => !activity?.mutuallyExclusive(prior, child.span),
		);
		if (word === 'elseif') {
			if (after) {
				push(
					'elseBranchOrder',
					t('vba.diag.controlFlow.elseifCannotAppearAfterElseIn2'),
					absoluteSpan(child.span, first),
				);
			}
			continue;
		}
		if (after) {
			push(
				'elseBranchOrder',
				t('vba.diag.controlFlow.onlyOneElseBranchIsAllowed2'),
				absoluteSpan(child.span, first),
			);
		}
		elsesAbove.push(child.span);
	}
}

function conditionalDirectiveKeywordSpan(
	source: string,
	directive: { span: Span },
): Span {
	const tokens = statementTokens(source, directive.span);
	const marker = tokens[0];
	const keyword = tokens[1];
	if (marker?.kind === 'directive' && keyword) {
		return {
			start: directive.span.start + marker.start,
			end: directive.span.start + keyword.end,
		};
	}
	return directive.span;
}

/**
 * Rule: a `Select Case` block may contain at most one `Case Else`. VBE rejects a
 * second `Case Else` (it reports the later one as "Case without Select Case").
 * MS-VBAL 5.4.2.10; oracle-verified `duplicate_case_else_compile`. Only the
 * block's own direct `Case Else` clauses are counted (nested Selects are handled
 * independently), and inactive-branch clauses are skipped (no false positive).
 */
export function checkDuplicateCaseElse(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachSelectBlock(member.body, activity, (select) => {
			// Every `Case Else` shares one key, so they all compete. Only the
			// arms of one `#If` chain are alternatives; an undecidable branch
			// still counts, which is what a genuine repeat inside one arm needs.
			reportRepeatedKeys(select.body, activity, {
				keyOf: (node) => (isLeafStatement(node) && !activity?.isInactive(node.span)
					&& caseElseTokens(source, node.span) ? 'case else' : undefined),
				spanOf: (node) => node.span,
				report: (repeat) => {
					const hit = caseElseTokens(source, repeat.span)!;
					push(
						'duplicateCaseElse',
						t('vba.diag.controlFlow.aSelectCaseBlockCanHave'),
						{
							start: absoluteSpan(repeat.span, hit.caseTok).start,
							end: absoluteSpan(repeat.span, hit.elseTok).end,
						},
					);
				},
			});
		});
	}
}

/** The `Case` and `Else` tokens of a `Case Else` clause, or undefined. */
function caseElseTokens(
	source: string,
	span: Span,
): { caseTok: VbaToken; elseTok: VbaToken } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const caseTok = toks[0];
	const elseTok = toks[1];
	if (!caseTok || !elseTok || tokenText(caseTok) !== 'case' || tokenText(elseTok) !== 'else') {
		return undefined;
	}
	return { caseTok, elseTok };
}

/** Visits every active `SelectBlock` in a body, descending into nested blocks. */
function forEachSelectBlock(
	body: BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	visit: (select: SelectBlockNode) => void,
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (node.kind === 'SelectBlock') {
			visit(node);
		}
		if ('body' in node && Array.isArray((node as { body?: unknown }).body)) {
			forEachSelectBlock((node as { body: BodyNode[] }).body, activity, visit);
		}
	}
}

/**
 * Rule: an `Else` or `ElseIf` clause may only appear inside an `If` block. A
 * stray one (an `Else`/`ElseIf` with no opening `If ... Then` block) is a compile
 * error - VBE reports "Else without If". Oracle-verified
 * (`corpus_ctrl_if_004_compile`). The block-balance pass already covers a stray
 * `End If`, but `Else`/`ElseIf` are not block closers, so they need this check.
 * Legit clauses - which the parser places directly inside an `IfBlock` body - are
 * never flagged (no false positive).
 */
export function checkElseWithoutIf(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const visit = (body: BodyNode[], insideIfBlock: boolean): void => {
		// One-line Ifs on the current logical line still without an Else. Each
		// may take one `Else` after a colon (MS-VBAL 5.4.2.9), innermost first.
		let openIfs = 0;
		for (const node of body) {
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (isLeafStatement(node)) {
				const toks = statementTokensAfterLeadingLabel(source, node.span);
				const first = toks[0];
				const word = first ? tokenText(first) : '';
				const elseTail = node.singleLineIfTail && word === 'else' && openIfs > 0;
				openIfs = Math.max(0, (node.singleLineIfTail ? openIfs : 0) + ifsMinusElses(toks));
				if (elseTail) {
					continue; // `If a Then b = 1: Else c = 2`
				}
				if (insideIfBlock && !node.singleLineIfTail) {
					continue; // a legit Else/ElseIf header inside its If block
				}
				if (word === 'else' || word === 'elseif') {
					push(
						'elseWithoutIf',
						t('vba.diag.controlFlow.canOnlyAppearInsideAnIf', { token: first!.rawText }),
						absoluteSpan(node.span, first!),
					);
				}
				continue;
			}
			if ('body' in node && Array.isArray((node as { body?: unknown }).body)) {
				visit((node as { body: BodyNode[] }).body, node.kind === 'IfBlock');
			}
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			visit(member.body, false);
		}
	}
}

/**
 * `If` keyword tokens minus `Else` ones: the one-line Ifs a statement leaves
 * open. `End If` and member names (`obj.If`, `rs!Else`) are neither.
 */
function ifsMinusElses(toks: readonly VbaToken[]): number {
	let open = 0;
	for (let i = 0; i < toks.length; i++) {
		const prev = toks[i - 1];
		if (prev && (prev.rawText === '.' || prev.rawText === '!')) {
			continue;
		}
		const word = toks[i].kind === 'keyword' ? tokenText(toks[i]) : '';
		if (word === 'if' && tokenText(prev) !== 'end') {
			open += 1;
		} else if (word === 'else') {
			open -= 1;
		}
	}
	return open;
}

/**
 * Rule family on malformed leaf statements, both oracle-verified:
 *  - `invalid-assignment-target`: a statement of the form `<literal> = ...`
 *    (e.g. `1 = x`) - you cannot assign to a literal ("Syntax error";
 *    `corpus_bad_005_compile`). A line number is never directly followed by `=`,
 *    so this does not collide with line-numbered statements.
 *  - `open-missing-for`: an `Open` statement whose mode word stands without
 *    `For` ("Expected: For"; `corpus_edges_005_malformed_open_compile`) or that
 *    has no `As` clause. `For mode` itself is optional (issue #97).
 */
export function checkMalformedStatements(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachStatement(
			member.body,
			(stmt) => {
				const toks = statementTokens(source, stmt.span);
				const first = toks[0];
				const second = toks[1];
				if (!first) {
					return;
				}
				if (
					second?.rawText === '=' &&
					(first.kind === 'integerLiteral' ||
						first.kind === 'floatLiteral' ||
						first.kind === 'stringLiteral')
				) {
					push(
						'invalidAssignmentTarget',
						t('vba.diag.controlFlow.cannotAssignToALiteralValue'),
						absoluteSpan(stmt.span, first),
					);
				}
				if (tokenText(first) === 'open') {
					const problem = malformedOpenStatement(toks);
					if (problem) {
						push('openMissingForMode', problem, absoluteSpan(stmt.span, first));
					}
				}
			},
			activity,
		);
	}
}

/** The words the mode clause of an Open statement is made of. */
const OPEN_MODE_WORDS: ReadonlySet<string> = new Set(['input', 'output', 'append', 'binary', 'random']);

/**
 * Why an `Open` statement will not compile, or undefined when it will.
 *
 * `For mode` is OPTIONAL: `Open path As #f` opens the file for Random access,
 * and `Open path Access Read As #f` compiles too (issue #97; both run in
 * Excel 16.0). What the VBE refuses is a mode word standing without its `For`
 * ("Expected: For", oracle case corpus_edges_005_malformed_open_compile) and a
 * statement with no `As` clause at all ("Syntax error": `Open path` and
 * `Open path Len = 4`, measured 2026-09-26).
 */
function malformedOpenStatement(toks: readonly VbaToken[]): string | undefined {
	let asIndex = -1;
	for (let i = 1; i < toks.length; i++) {
		const word = tokenText(toks[i]);
		if (word === 'as') {
			asIndex = i;
			continue;
		}
		if (i > 1 && OPEN_MODE_WORDS.has(word) && tokenText(toks[i - 1]) !== 'for') {
			// Output, Append, Random and Binary are contextual words a variable
			// may be named, so a mode word is one only where the grammar puts
			// it: after the path expression and before what follows the mode
			// (`Open path Output #1`, `Open path Output As #1`).
			const prev = toks[i - 1];
			const next = tokenText(toks[i + 1]);
			const endsOperand = prev.kind !== 'operator' && prev.rawText !== '(' && prev.rawText !== ',' && prev.rawText !== '.' && prev.rawText !== '!';
			const startsClause = next === '' || next === 'as' || next === 'access' || next === 'lock'
				|| next === 'shared' || next === '#';
			if (endsOperand && startsClause) {
				return t('vba.phrase.controlFlowBranches.openModeMustFollowFor', { mode: toks[i].rawText });
			}
		}
	}
	if (asIndex < 0) {
		return t('vba.phrase.controlFlowBranches.openRequiresAsFilenumber');
	}
	const afterAs = toks[asIndex + 1];
	const missingAfterAs = !afterAs || afterAs.kind === 'colon' || tokenText(afterAs) === 'len'
		|| (afterAs.rawText === '#' && (!toks[asIndex + 2] || toks[asIndex + 2].kind === 'colon' || tokenText(toks[asIndex + 2]) === 'len'));
	return missingAfterAs ? t('vba.phrase.controlFlowBranches.openRequiresAsFilenumber') : undefined;
}
