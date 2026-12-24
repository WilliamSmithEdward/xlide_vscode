// The assignment each statement of a procedure sees for a local (issue #180).
//
// The value rules (division-by-zero, string-arithmetic-coercion,
// variant-value-misuse, array-subscript-out-of-bounds, runtime-argument-value)
// read a local's value from the procedure as a whole: a local every
// assignment gives the same literal. A second assignment anywhere turned them
// off, even one after the line that fails: `d = 0: x = 10 / d: d = 2`. This
// walk follows each statement list in order and records, for every leaf
// statement, the last `x = value` that reaches it with nothing between able
// to change x. The rules read that first and fall back to the procedure-wide
// value.
//
// What ends a value: another assignment (the new one replaces it), passing
// the name whole to a call (ByRef), a statement that writes it another way
// (Set, ReDim, Erase, Input #, Get #, Line Input #, LSet, RSet, Mid =), and
// any block that touches the name, since a loop or a branch may or may not
// have run it. A label ends every value, because a GoTo may arrive there from
// anywhere, and so does a GoSub, which may run any statement of the
// procedure. A block keeps the values it never touches, inside and after it.

import type { ConditionalActivityTracker } from '../conditional/conditionalCompilation';
import type { VbaToken } from '../lexer/tokenKinds';
import type { BodyNode, IfBlockNode, LeafStatementNode, Span } from '../parser/nodes';
import { isLeafStatement } from '../parser/nodes';
import { statementLabelDeclaration, statementLabelReferences } from '../flow/procedureLabels';
import { isLoopBlock } from './blockHeaders';
import { conditionValue, ifConditionTokens } from './conditionValue';
import { leavesTheList } from './dataflow';
import { withReachingValue } from './reachingSnapshot';
import {
	blockHeaderLineSpan,
	isInactiveNode,
	rawExpressionTokens,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from './walker';
import {
	CALL_EFFECTS,
	DECLARED_FACTS,
	EMPTY_COLLECTION,
	NONE,
	OBJECT_NOTHING,
	UNREACHED,
	walkEnv,
	without,
	withoutMentionedObjects,
	type CallEffects,
	type DeclaredFacts,
	type ReachingAssignments,
	type WalkOut,
} from './straightLineValuesState';
import { factsFrom, knownArm } from './straightLineValuesFacts';
import {
	afterStatement,
	localArrayNames,
	localCollectionNames,
	loopTouched,
	moduleProcedureNames,
	passedWhole,
	touchedBy,
} from './straightLineValuesEffects';
import { doCounterFinalValue, forCounterFinalValue, loopRunsNoPass } from './straightLineValuesLoops';

export {
	elementKey,
	EMPTY_COLLECTION,
	identityAssignment,
	knownIndex,
	OBJECT_NOTHING,
	setCallEffects,
	setDeclaredFacts,
	VARIANT_EMPTY,
	type CallEffects,
	type DeclaredFacts,
	type ReachingAssignments,
} from './straightLineValuesState';

/**
 * For each statement of the body that some straight-line assignment
 * reaches, the reaching assignments; for a block, those that reach its
 * header. A statement not in the map has none. `initial` is what holds as
 * the procedure starts: each local's declared default, so `x = 1 / x` reads
 * the 0 x starts with (issue #259).
 */
export function straightLineAssignments(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	initial: ReachingAssignments = NONE,
): ReadonlyMap<BodyNode, ReachingAssignments> {
	return cachedWalk(source, body, activity, initial).result;
}

/**
 * The spans of the one-line If branches that never run, because the walk
 * knows the condition (issue #430): the Else of `If x = 2 Then ... Else ...`
 * with x still 2. The If itself runs, so it is not in the unreachable set.
 */
export function straightLineDeadBranches(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	initial: ReachingAssignments = NONE,
): readonly Span[] {
	return cachedWalk(source, body, activity, initial).deadSpans;
}

/**
 * What holds as the body runs off its end, from `initial`, with the
 * statements and one-line If branches the walk found never run. The end
 * state is undefined when no path reaches it (issue #562).
 */
export function straightLineExit(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	initial: ReachingAssignments,
): { exit: ReachingAssignments | undefined; dead: ReadonlySet<BodyNode>; deadSpans: readonly Span[] } {
	const walk = cachedWalk(source, body, activity, initial);
	return { exit: walk.exit, dead: walk.dead, deadSpans: walk.deadSpans };
}

/**
 * The statements of the body that never run, because a guard whose value the
 * walk knows decides against them (issue #273): `n = 0: If n > 0 Then ...`,
 * the arms after `Case 0` with the selector 0, and everything after
 * `If d = 0 Then Exit Function` with d still 0. A label ends it, since a
 * GoTo may arrive there. A block's own statements are in it when the whole
 * block never runs.
 */
export function straightLineUnreachable(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	initial: ReachingAssignments = NONE,
): ReadonlySet<BodyNode> {
	return cachedWalk(source, body, activity, initial).dead;
}

function cachedWalk(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	initial: ReachingAssignments,
): CachedWalk {
	// Rules share the same retained start within one bound analysis. Weak keys
	// prevent calls with different arguments from retaining every prior walk.
	let bucket = WALKS.get(body);
	if (bucket && (bucket.firstWalk.source !== source || bucket.firstWalk.activity !== activity)) {
		bucket = undefined;
	}
	const byStart = bucket?.byStart ?? new WeakMap<ReachingAssignments, CachedWalk>();
	const callEffects = CALL_EFFECTS.get(initial);
	const declaredFacts = DECLARED_FACTS.get(initial);
	if (bucket && bucket.firstWalk.callEffects === callEffects && bucket.firstWalk.declaredFacts === declaredFacts
		&& equalStarts(bucket.firstStart, initial)) {
		bucket.firstStart = initial;
		byStart.set(initial, bucket.firstWalk);
		return bucket.firstWalk;
	}
	const cached = byStart.get(initial);
	if (cached && cached.source === source && cached.activity === activity
		&& cached.callEffects === callEffects && cached.declaredFacts === declaredFacts) {
		return cached;
	}
	const out = new Map<BodyNode, ReachingAssignments>();
	const dead = new Set<BodyNode>();
	// Under On Error Resume Next, Err.Raise goes on to the next line.
	const text = body.length > 0 ? source.slice(body[0].span.start, body[body.length - 1].span.end) : '';
	const deadSpans: Span[] = [];
	// The walk is synchronous, so its arrays can sit beside it for passedWhole.
	const outerArrays = walkEnv.arrays;
	const outerProcedures = walkEnv.procedures;
	const outerElements = walkEnv.elements;
	const outerEffects = walkEnv.callEffects;
	const outerDeclared = walkEnv.declared;
	const outerCollections = walkEnv.collections;
	walkEnv.collections = localCollectionNames(body, activity);
	walkEnv.arrays = localArrayNames(body, activity);
	walkEnv.callEffects = callEffects;
	walkEnv.declared = declaredFacts;
	walkEnv.procedures = moduleProcedureNames(source);
	walkEnv.elements = /\)\s*=\s*null\b/i.test(text);
	let exit: ReachingAssignments;
	try {
		exit = walkList(source, body, initial, activity, {
			out,
			dead,
			deadSpans,
			raiseLeaves: !/\bon\s+error\s+resume\s+next\b/i.test(text),
			referenced: referencedLabels(source, body, activity),
		});
	} finally {
		walkEnv.arrays = outerArrays;
		walkEnv.procedures = outerProcedures;
		walkEnv.elements = outerElements;
		walkEnv.callEffects = outerEffects;
		walkEnv.declared = outerDeclared;
		walkEnv.collections = outerCollections;
	}
	const walk: CachedWalk = { source, activity, callEffects, declaredFacts, result: out, dead, deadSpans, exit: exit === UNREACHED ? undefined : exit };
	byStart.set(initial, walk);
	WALKS.set(body, { byStart, firstStart: initial, firstWalk: walk });
	return walk;
}

function equalStarts(left: ReachingAssignments, right: ReachingAssignments): boolean {
	if (left.size !== right.size) {
		return false;
	}
	for (const [name, value] of right) {
		const other = left.get(name);
		if (!other || (other !== value && startValueKey(other) !== startValueKey(value))) {
			return false;
		}
	}
	return true;
}

/** Immutable constant/default token arrays are shared by many procedure starts. */
function startValueKey(value: readonly VbaToken[]): string {
	let key = START_VALUE_KEYS.get(value);
	if (key === undefined) {
		key = value.map(tok => tok.rawText).join(' ');
		START_VALUE_KEYS.set(value, key);
	}
	return key;
}

interface CachedWalk {
	callEffects: CallEffects | undefined;
	declaredFacts: DeclaredFacts | undefined;
	source: string;
	activity: ConditionalActivityTracker | undefined;
	result: ReadonlyMap<BodyNode, ReachingAssignments>;
	dead: ReadonlySet<BodyNode>;
	deadSpans: readonly Span[];
	/** What holds as the body runs off its end; undefined when no path does. */
	exit: ReachingAssignments | undefined;
}

const WALKS = new WeakMap<readonly BodyNode[], { byStart: WeakMap<ReachingAssignments, CachedWalk>; firstStart: ReachingAssignments; firstWalk: CachedWalk }>();
const START_VALUE_KEYS = new WeakMap<readonly VbaToken[], string>();

/**
 * Walks one statement list from `entry` and returns what holds after it. The
 * map is replaced, never changed in place, so every statement can keep the
 * one it saw.
 */
function walkList(
	source: string,
	list: readonly BodyNode[],
	entry: ReachingAssignments,
	activity: ConditionalActivityTracker | undefined,
	walk: WalkOut,
	caseResets = false,
): ReachingAssignments {
	let current = entry;
	// What holds at each forward `GoTo L` of this list, plain or the whole
	// branch of a one-line If, by the label's key (issue #614).
	const jumps = new Map<string, ReachingAssignments[]>();
	const jumpCounts = new Map<string, number>();
	for (let i = 0; i < list.length; i++) {
		const node = list[i];
		if (isInactiveNode(activity, node) || node.kind === 'VariableGroup' || node.kind === 'ConditionalDirective') {
			continue;
		}
		// A label a jump may reach starts over; one nothing names, as when
		// `On Error GoTo EH` is commented out, leaves dead code dead (issue
		// #421), and live code as it was: `a = 1` then `L1:` keeps a 1
		// (issue #665, measured in Excel 16.0). One only forward GoTos of
		// this list reach holds what every way in agrees on (issue #614).
		const label = isLeafStatement(node) ? statementLabelDeclaration(source, node.span) : undefined;
		if (label && walk.referenced.has(label.key)) {
			const ways = jumps.get(label.key) ?? [];
			// Every GoTo to it seen, those that never jump included (issue #673).
			if ((jumpCounts.get(label.key) ?? 0) > 0 && jumpCounts.get(label.key) === walk.referenced.get(label.key)) {
				const states = current === UNREACHED ? ways : [current, ...ways];
				current = states.length === 0 ? UNREACHED : agreed(states);
			} else {
				current = NONE;
			}
		}
		if (current !== UNREACHED && isLeafStatement(node)) {
			const target = forwardGoTo(source, node, list[i + 1]);
			if (target !== undefined) {
				// `If False Then GoTo L` never jumps, and adds no way into L
				// (issue #673, measured in Excel 16.0).
				const condition = node.kind === 'Statement' && node.singleLineIfBranches ? ifConditionTokens(statementTokensAfterLeadingLabel(source, node.span)) : undefined;
				const mayJump = condition ? conditionValue(condition, factsFrom(current, source)) : true;
				jumpCounts.set(target, (jumpCounts.get(target) ?? 0) + 1);
				if (mayJump !== false) {
					const condLine = node.kind === 'Statement' && node.singleLineIfBranches
						? statementTokensAfterLeadingLabel(source, node.span)
						: undefined;
					const thenAt = condLine ? condLine.findIndex((tok) => tokenText(tok) === 'then') : -1;
					const jumpState = condLine && thenAt > 0
						? without(current, passedWhole(source, condLine.slice(0, thenAt + 1), node.span.start))
						: current;
					jumps.set(target, [...(jumps.get(target) ?? []), jumpState]);
				}
			}
		}
		if (current === UNREACHED) {
			// After a guard that always leaves: nothing here runs (issue #273).
			markUnreachable(node, walk.dead);
			continue;
		}
		if (!isLeafStatement(node)) {
			// What holds as the block starts: a For reads its bounds here
			// (issue #200).
			record(walk.out, node, current);
			current = walkBlock(source, node, current, activity, walk);
			continue;
		}
		if (caseResets && tokenText(statementTokensAfterLeadingLabel(source, node.span)[0]) === 'case') {
			// A Select's arms are exclusive: each starts where the block did.
			current = entry;
		}
		if (node.kind === 'Statement' && node.singleLineIfBranches) {
			const group: LeafStatementNode[] = [node];
			while (i + 1 < list.length && isLeafStatement(list[i + 1]) && (list[i + 1] as LeafStatementNode).singleLineIfTail) {
				group.push(list[++i] as LeafStatementNode);
			}
			current = walkSingleLineIf(source, group, current, walk);
			continue;
		}
		record(walk.out, node, current);
		current = afterStatement(source, node.span, current);
		if (leavesTheList(source, node.span, walk.raiseLeaves)) {
			current = UNREACHED;
		}
	}
	return current;
}

/**
 * A single-line If and the statements after its colons run only with their
 * branch. With the condition known (issue #273), a false one runs nothing,
 * and a true one runs its branch in order, which may leave. Otherwise they
 * see what held before the If, less whatever the If itself changes, and so
 * does what follows.
 */
function walkSingleLineIf(
	source: string,
	group: readonly LeafStatementNode[],
	current: ReachingAssignments,
	walk: WalkOut,
): ReachingAssignments {
	const [ifStmt] = group;
	const branches = ifStmt.kind === 'Statement' ? ifStmt.singleLineIfBranches ?? [] : [];
	const condition = branches.length === 1 ? ifConditionTokens(statementTokensAfterLeadingLabel(source, ifStmt.span)) : undefined;
	const known = condition ? conditionValue(condition, factsFrom(current, source)) : undefined;
	if (known === false) {
		for (const stmt of group) {
			walk.dead.add(stmt);
		}
		return current;
	}
	if (known === true) {
		let state = current;
		for (const [k, stmt] of group.entries()) {
			record(walk.out, stmt, state);
			const span = k === 0 ? branches[0] : stmt.span;
			state = afterStatement(source, span, state);
			if (leavesTheList(source, span, walk.raiseLeaves)) {
				return UNREACHED;
			}
		}
		return state;
	}
	// `If x = 2 Then y = 0 Else y = Sqr(-1)` with x known: the If runs, and
	// the branch its condition decides against does not (issue #430).
	if (branches.length === 2) {
		const decided = conditionValue(ifConditionTokens(statementTokensAfterLeadingLabel(source, ifStmt.span)) ?? [], factsFrom(current, source));
		if (decided !== undefined) {
			const elseStart = branches[1].start;
			walk.deadSpans.push(branches[decided ? 1 : 0]);
			for (const tail of group.slice(1)) {
				if ((tail.span.start >= elseStart) === decided) {
					walk.deadSpans.push(tail.span);
				}
			}
			// One statement an arm, and no If nested in them: the arm that
			// runs is the If's whole effect, `If n > 0 Then F = 1 Else F = 0`
			// with n known leaving F known (issue #562).
			// The Then arm's span runs through the Else that ends it.
			const armToks = statementTokens(source, branches[decided ? 0 : 1]);
			const elseTok = decided ? armToks.find((tok) => tokenText(tok) === 'else') : undefined;
			const taken = elseTok ? { start: branches[0].start, end: branches[0].start + elseTok.start } : branches[decided ? 0 : 1];
			const nested = statementTokensAfterLeadingLabel(source, ifStmt.span).some((tok, k) => k > 0 && tokenText(tok) === 'if');
			if (group.length === 1 && !nested) {
				record(walk.out, ifStmt, current);
				return leavesTheList(source, taken, walk.raiseLeaves) ? UNREACHED : afterStatement(source, taken, current);
			}
		}
	}
	const touched = touchedBy(source, group);
	const after = withoutMentionedObjects(touched === 'all' ? NONE : without(current, touched), source, { start: group[0].span.start, end: group[group.length - 1].span.end });
	for (const stmt of group) {
		record(walk.out, stmt, after);
	}
	return after;
}

function walkBlock(
	source: string,
	node: BodyNode,
	entry: ReachingAssignments,
	activity: ConditionalActivityTracker | undefined,
	walk: WalkOut,
): ReachingAssignments {
	if (!('body' in node) || !Array.isArray(node.body)) {
		return entry;
	}
	// An If or a Select whose outcome is known runs one arm (issue #273).
	const chosen = knownArm(source, node, entry);
	if (chosen) {
		for (const arm of chosen.arms) {
			if (arm !== chosen.taken) {
				for (const stmt of arm) {
					markUnreachable(stmt, walk.dead);
				}
			}
		}
		return chosen.taken ? walkList(source, chosen.taken, entry, activity, walk) : entry;
	}
	// A loop known to run no pass runs none of its body (issue #406): `For i
	// = 1 To 0`, `While d <> 0` with d still 0, `For Each x In Array()`. A
	// For counter is left at its start.
	const none = loopRunsNoPass(source, node, entry);
	if (none) {
		for (const stmt of node.body as BodyNode[]) {
			markUnreachable(stmt, walk.dead);
		}
		if (none.counter === undefined) {
			return entry;
		}
		return withReachingValue(entry, none.counter.name, rawExpressionTokens(String(none.counter.value)));
	}
	// `With k`, k a Collection: `.Add a` inside reads a (issue #665).
	const outerWith = walkEnv.withCollection;
	if (node.kind === 'WithBlock') {
		const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
		walkEnv.withCollection = header.length === 2 && walkEnv.collections.has(tokenName(header[1])?.toLowerCase() ?? '');
	}
	try {
		return walkBlockBody(source, node, entry, activity, walk);
	} finally {
		walkEnv.withCollection = outerWith;
	}
}

/** The rest of walkBlock, with a With block's subject set. */
function walkBlockBody(
	source: string,
	node: BodyNode,
	entry: ReachingAssignments,
	activity: ConditionalActivityTracker | undefined,
	walk: WalkOut,
): ReachingAssignments {
	const touched = loopTouched(source, node, entry, activity, walk);
	const after = withoutMentionedObjects(touched === 'all' ? NONE : without(entry, touched), source, node.span);
	// An If arm, a Case or a With body runs once, from the state the block is
	// entered with; a loop's body may run again with what it changed (issue
	// #259: `If True Then x = 1 / x` reads the 0 x starts with).
	const inside = isLoopBlock(node) || touched === 'all' ? after : entry;
	if (node.kind === 'IfBlock') {
		for (const branch of (node as IfBlockNode).branches) {
			walkList(source, branch.body, inside, activity, walk);
		}
	} else {
		walkList(source, (node as { body: BodyNode[] }).body, inside, activity, walk, node.kind === 'SelectBlock');
	}
	const final = touched === 'all' ? undefined : forCounterFinalValue(source, node, activity) ?? doCounterFinalValue(source, node, entry, activity);
	if (final !== undefined) {
		return withReachingValue(after, final.name, rawExpressionTokens(String(final.value)));
	}
	return after;
}

/** The keys of every label a statement of the body jumps to or resumes at. */
function referencedLabels(source: string, body: readonly BodyNode[], activity: ConditionalActivityTracker | undefined): Map<string, number> {
	const out = new Map<string, number>();
	const visit = (list: readonly BodyNode[]): void => {
		for (const node of list) {
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (isLeafStatement(node)) {
				for (const ref of statementLabelReferences(source, node.span)) {
					out.set(ref.key, (out.get(ref.key) ?? 0) + 1);
				}
			} else if ('body' in node && Array.isArray(node.body)) {
				visit(node.body as BodyNode[]);
			}
		}
	};
	visit(body);
	return out;
}

/**
 * The label key a statement jumps to when it is `GoTo L`, or a one-line If
 * whose only branch is `GoTo L`. Undefined for anything else.
 */
function forwardGoTo(source: string, node: LeafStatementNode, next: BodyNode | undefined): string | undefined {
	const refs = statementLabelReferences(source, node.span);
	if (refs.length !== 1) {
		return undefined;
	}
	const branches = node.kind === 'Statement' ? node.singleLineIfBranches : undefined;
	if (branches) {
		const then = branches.length === 1 ? statementTokensAfterLeadingLabel(source, branches[0]) : [];
		const tail = next && isLeafStatement(next) && next.singleLineIfTail;
		return !tail && then.length === 2 && tokenText(then[0]) === 'goto' ? refs[0].key : undefined;
	}
	const toks = statementTokensAfterLeadingLabel(source, node.span);
	return toks.length === 2 && tokenText(toks[0]) === 'goto' ? refs[0].key : undefined;
}

/** What every one of the states holds alike. */
function agreed(states: readonly ReachingAssignments[]): ReachingAssignments {
	if (states.length === 0) {
		return NONE;
	}
	const text = (value: readonly VbaToken[]): string => value.map((tok) => tok.rawText).join(' ');
	const out = new Map<string, readonly VbaToken[]>();
	for (const [key, value] of states[0]) {
		if (states.every((state) => {
			const other = state.get(key);
			return other === value || (other !== undefined && value !== OBJECT_NOTHING && value !== EMPTY_COLLECTION && other !== OBJECT_NOTHING && other !== EMPTY_COLLECTION && text(other) === text(value));
		})) {
			out.set(key, value);
		}
	}
	return out;
}

/** Marks a statement, and every statement inside it, as never running. */
function markUnreachable(node: BodyNode, dead: Set<BodyNode>): void {
	dead.add(node);
	if (node.kind === 'IfBlock') {
		for (const branch of node.branches) {
			for (const stmt of branch.body) {
				markUnreachable(stmt, dead);
			}
		}
		return;
	}
	if ('body' in node && Array.isArray(node.body)) {
		for (const stmt of node.body as BodyNode[]) {
			markUnreachable(stmt, dead);
		}
	}
}

function record(out: Map<BodyNode, ReachingAssignments>, stmt: BodyNode, current: ReachingAssignments): void {
	if (current.size > 0) {
		out.set(stmt, current);
	}
}
