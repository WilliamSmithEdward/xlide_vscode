// Loop trip-count and final-counter-value helpers for straight-line
// reaching-assignment analysis.

import type { ConditionalActivityTracker } from '../conditional/conditionalCompilation';
import type { VbaToken } from '../lexer/tokenKinds';
import type { BodyNode } from '../parser/nodes';
import { isLeafStatement } from '../parser/nodes';
import { jumpTargetLabelDeclaration } from '../flow/procedureLabels';
import { isLoopBlock } from './blockHeaders';
import { conditionValue } from './conditionValue';
import {
	bareAssignmentTarget,
	blockFooterLineSpan,
	blockHeaderLineSpan,
	isInactiveNode,
	statementAndBranchSpans,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from './walker';
import {
	EMPTY_COLLECTION,
	LEAVING_HEADS,
	literalOf,
	mentionedNames,
	signedInteger,
	WRITING_HEADS,
	type ReachingAssignments,
} from './straightLineValuesState';
import { factsFrom } from './straightLineValuesFacts';
import { passedWhole, writtenNames } from './straightLineValuesEffects';

/** The most passes the walk runs a Do loop's counter through before giving up. */
const DO_COUNTER_PASSES = 4_096;

/**
 * What a Do or While loop's counter holds after the loop ends (issue #479,
 * measured in Excel 16.0): `i = 1: Do While i <= 5: ...: i = i + 1: Loop`
 * leaves i at 6. The body steps the counter by one top-level `i = i + k` or
 * `i = i - k` and writes it nowhere else, nothing in it may leave the loop,
 * and the condition reads only the counter and names the body leaves alone.
 */
export function doCounterFinalValue(
	source: string,
	node: BodyNode,
	entry: ReachingAssignments,
	activity: ConditionalActivityTracker | undefined,
): { name: string; value: number } | undefined {
	if ((node.kind !== 'DoBlock' && node.kind !== 'WhileBlock') || !('body' in node)) {
		return undefined;
	}
	const body = (node.body as BodyNode[]).filter((stmt) => !isInactiveNode(activity, stmt));
	// The condition: on the header, or on the footer of a Do.
	const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
	const footer = node.kind === 'DoBlock' ? statementTokensAfterLeadingLabel(source, blockFooterLineSpan(source, node.span)) : [];
	const headWord = tokenText(header[node.kind === 'DoBlock' ? 1 : 0]);
	const footWord = tokenText(footer[1]);
	const atHead = headWord === 'while' || headWord === 'until';
	const atFoot = footWord === 'while' || footWord === 'until';
	if (atHead === atFoot) {
		return undefined;
	}
	const condition = atHead ? header.slice(node.kind === 'DoBlock' ? 2 : 1) : footer.slice(2);
	const until = (atHead ? headWord : footWord) === 'until';
	// The one step: `i = i + k` or `i = i - k`, with k a whole number.
	let counter: string | undefined;
	let step: number | undefined;
	let stepAt: BodyNode | undefined;
	for (const stmt of body) {
		const bare = isLeafStatement(stmt) && !(stmt.kind === 'Statement' && stmt.singleLineIfBranches) ? bareAssignmentTarget(source, stmt.span) : undefined;
		const value = bare?.valueTokens.filter((tok) => tok.kind !== 'comment') ?? [];
		const lower = bare?.name.toLowerCase();
		const k = value.length === 3 && tokenName(value[0])?.toLowerCase() === lower && (value[1].rawText === '+' || value[1].rawText === '-') ? signedInteger([value[2]]) : undefined;
		if (lower && k !== undefined && literalOf(entry.get(lower)) !== undefined && conditionNames(condition).has(lower)) {
			if (counter !== undefined) {
				return undefined;
			}
			counter = lower;
			step = value[1].rawText === '+' ? k : -k;
			stepAt = stmt;
		}
	}
	const start = counter !== undefined ? literalOf(entry.get(counter)) : undefined;
	if (counter === undefined || step === undefined || step === 0 || typeof start !== 'number') {
		return undefined;
	}
	// Nothing else may write the counter or a name the condition reads, or leave.
	const rest = body.filter((stmt) => stmt !== stepAt);
	for (const lower of conditionNames(condition)) {
		if (loopBodyMayLeaveOrWrite(source, rest, lower, activity)) {
			return undefined;
		}
	}
	const facts = factsFrom(entry, source);
	let value = start;
	for (let pass = 0; pass <= DO_COUNTER_PASSES; pass++) {
		const known = (current: number): boolean | undefined =>
			conditionValue(condition, { value: (lower) => (lower === counter ? current : facts.value(lower)), compare: facts.compare });
		if (atHead) {
			const holds = known(value);
			if (holds === undefined) {
				return undefined;
			}
			if (holds === until) {
				return { name: counter, value };
			}
			value += step;
		} else {
			value += step;
			const holds = known(value);
			if (holds === undefined) {
				return undefined;
			}
			if (holds === until) {
				return { name: counter, value };
			}
		}
	}
	return undefined;
}

/** The names a condition reads, lowercased. */
function conditionNames(condition: readonly VbaToken[]): Set<string> {
	return mentionedNames(condition);
}

/**
 * What a For counter holds after a loop of literal bounds runs to its end
 * (issue #263, measured in Excel 16.0): one step past its last pass, or the
 * start when no pass runs. `For i = 0 To 3 ... Next` leaves i at 4, so
 * `a(i)` on a Dim a(3) raises 9. A body that may leave the loop, or that
 * writes the counter, keeps it unknown.
 */
export function forCounterFinalValue(
	source: string,
	node: BodyNode,
	activity: ConditionalActivityTracker | undefined,
): { name: string; value: number } | undefined {
	if (node.kind !== 'ForBlock' || node.each || !node.controlVariable) {
		return undefined;
	}
	const toks = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
	const eq = toks.findIndex((tok) => tok.rawText === '=');
	const to = toks.findIndex((tok) => tokenText(tok) === 'to');
	const stepAt = toks.findIndex((tok) => tokenText(tok) === 'step');
	const start = eq > 0 && to > eq ? signedInteger(toks.slice(eq + 1, to)) : undefined;
	const limit = to > 0 ? signedInteger(toks.slice(to + 1, stepAt > 0 ? stepAt : toks.length)) : undefined;
	const step = stepAt > 0 ? signedInteger(toks.slice(stepAt + 1)) : 1;
	if (start === undefined || limit === undefined || step === undefined || step === 0) {
		return undefined;
	}
	const lower = node.controlVariable.toLowerCase();
	if (loopBodyMayLeaveOrWrite(source, node.body as BodyNode[], lower, activity)) {
		return undefined;
	}
	const passes = step > 0 ? (start <= limit ? Math.floor((limit - start) / step) + 1 : 0) : (start >= limit ? Math.floor((start - limit) / -step) + 1 : 0);
	return { name: lower, value: start + passes * step };
}

/**
 * Whether a loop runs no pass, from the state it is entered with: a For whose
 * bounds and step are known and pass each other, a `Do While` or `While`
 * whose condition is known False, a `Do Until` whose condition is known True,
 * and a For Each over `Array()`. Undefined when it may run.
 */
export function loopRunsNoPass(source: string, node: BodyNode, entry: ReachingAssignments): { counter?: { name: string; value: number } } | undefined {
	if (!isLoopBlock(node)) {
		return undefined;
	}
	const toks = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
	const facts = factsFrom(entry, source);
	if (node.kind === 'ForBlock' && node.each) {
		const inAt = toks.findIndex((tok) => tokenText(tok) === 'in');
		const group = toks.slice(inAt + 1);
		const isEmptyArray = (value: readonly VbaToken[]): boolean =>
			value.length === 3 && tokenText(value[0]) === 'array' && value[1].rawText === '(' && value[2].rawText === ')';
		// A local holding `Array()`, or a Collection nothing has added to
		// (issue #483, measured in Excel 16.0).
		const held = group.length === 1 ? entry.get(tokenName(group[0])?.toLowerCase() ?? '') : undefined;
		const empty = inAt > 0 && (isEmptyArray(group) || held === EMPTY_COLLECTION || (held !== undefined && isEmptyArray(held.filter((tok) => tok.kind !== 'comment'))));
		return empty ? {} : undefined;
	}
	if (node.kind === 'ForBlock') {
		const eq = toks.findIndex((tok) => tok.rawText === '=');
		const to = toks.findIndex((tok) => tokenText(tok) === 'to');
		const stepAt = toks.findIndex((tok) => tokenText(tok) === 'step');
		const known = (part: readonly VbaToken[]): number | undefined => {
			const literal = signedInteger(part);
			const value = literal ?? (part.length === 1 ? facts.value(tokenName(part[0])?.toLowerCase() ?? '') : undefined);
			return typeof value === 'number' ? value : undefined;
		};
		const start = eq > 0 && to > eq ? known(toks.slice(eq + 1, to)) : undefined;
		const limit = to > 0 ? known(toks.slice(to + 1, stepAt > 0 ? stepAt : toks.length)) : undefined;
		const step = stepAt > 0 ? known(toks.slice(stepAt + 1)) : 1;
		if (start === undefined || limit === undefined || step === undefined || step === 0 || !node.controlVariable) {
			return undefined;
		}
		return (step > 0 ? start > limit : start < limit) ? { counter: { name: node.controlVariable.toLowerCase(), value: start } } : undefined;
	}
	// `Do While c`, `Do Until c` and `While c`; a condition after `Loop` lets one pass run.
	const head = tokenText(toks[node.kind === 'DoBlock' ? 1 : 0]);
	if (head !== 'while' && head !== 'until') {
		return undefined;
	}
	const condition = toks.slice(node.kind === 'DoBlock' ? 2 : 1);
	const value = condition.length > 0 ? conditionValue(condition, facts) : undefined;
	return value === (head === 'until') ? {} : undefined;
}

/** Whether a loop body may leave it early, jump, or write the counter. */
function loopBodyMayLeaveOrWrite(source: string, body: readonly BodyNode[], lower: string, activity: ConditionalActivityTracker | undefined): boolean {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (!isLeafStatement(node)) {
			if (node.kind === 'ForBlock' && node.controlVariable?.toLowerCase() === lower) {
				return true;
			}
			const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
			if ([...passedWhole(source, header, node.span.start)].includes(lower)) {
				return true;
			}
			if ('body' in node && Array.isArray(node.body) && loopBodyMayLeaveOrWrite(source, node.body as BodyNode[], lower, activity)) {
				return true;
			}
			continue;
		}
		if (jumpTargetLabelDeclaration(source, node.span)) {
			return true;
		}
		for (const span of statementAndBranchSpans(node)) {
			const toks = statementTokensAfterLeadingLabel(source, span);
			const head = tokenText(toks[0]);
			if (LEAVING_HEADS.has(head) || (head === 'end' && toks.length === 1)) {
				return true;
			}
			if (WRITING_HEADS.has(head) && writtenNames(toks).has(lower)) {
				return true;
			}
			if (bareAssignmentTarget(source, span)?.name.toLowerCase() === lower || [...passedWhole(source, toks, span.start)].includes(lower)) {
				return true;
			}
		}
	}
	return false;
}
