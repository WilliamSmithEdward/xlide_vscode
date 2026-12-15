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

import type { VbaToken } from '../lexer/tokenKinds';
import { withReachingValue } from './reachingSnapshot';
import type { ConditionalActivityTracker } from '../conditional/conditionalCompilation';
import type { BodyNode, IfBlockNode, LeafStatementNode, Span } from '../parser/nodes';
import { isLeafStatement } from '../parser/nodes';
import { jumpTargetLabelDeclaration, statementLabelDeclaration, statementLabelReferences } from '../flow/procedureLabels';
import { bankersRound, evaluateIntegerConstantExpression, parseVbaIntegerLiteral } from '../constants/integerConstantExpression';
import { dateLiteralSerial } from '../constants/dateLiteral';
import { leavesTheList, trackedLocalsNamedWhole } from './dataflow';
import { isLoopBlock, selectArms } from './blockHeaders';
import { conditionValue, ifConditionTokens, numberValue, type ConditionFacts } from './conditionValue';
import { matchParenFrom, splitTopLevelTokenGroups } from '../lexer/tokenHelpers';
import { resolveRuntimeFunction } from '../runtime/vbaRuntime';
import { calleeKeepsArgument } from './calleeArguments';
import { moduleCompare, type ModuleCompare } from './knownStringCalls';
import {
	bareAssignmentTarget,
	blockFooterLineSpan,
	blockHeaderLineSpan,
	isInactiveNode,
	rawExpressionTokens,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from './walker';

/**
 * The value tokens of each local's reaching assignment, by lowercased name,
 * and of a local array's element by `elementKey`: `a(0) = Null` is under
 * "a(0)".
 */
export type ReachingAssignments = ReadonlyMap<string, readonly VbaToken[]>;

const NONE: ReachingAssignments = new Map();

/** The key a local array's element is held under: "a(0)". */
export function elementKey(lower: string, index: number): string {
	return `${lower}(${index})`;
}

/**
 * What the walk knows an object local holds, by identity: Nothing, from
 * `Set c = Nothing` or a local never set, and a Collection nothing has
 * added to yet, from `Set c = New Collection` or `Dim c As New Collection`.
 * A loop over the one, or until the other is Nothing, runs no pass (issue
 * #483). Any other mention of the name ends it.
 */
export const OBJECT_NOTHING: readonly VbaToken[] = rawExpressionTokens('Nothing');
export const EMPTY_COLLECTION: readonly VbaToken[] = rawExpressionTokens('New Collection');
/** What a Variant local holds before anything assigns it (issue #691). */
export const VARIANT_EMPTY: readonly VbaToken[] = rawExpressionTokens('Empty');

/** Statement heads that write every name they mention. */
const WRITING_HEADS: ReadonlySet<string> = new Set(['set', 'redim', 'erase', 'input', 'get', 'line', 'lset', 'rset', 'mid', 'mid$']);

/** VBA functions that only read an argument named whole. */
const READ_ONLY_INTRINSICS: ReadonlySet<string> = new Set(['lbound', 'ubound', 'isarray', 'len', 'lenb', 'isempty', 'isnull', 'isnumeric', 'typename', 'vartype']);

/**
 * For each statement of the body that some straight-line assignment
 * reaches, the reaching assignments; for a block, those that reach its
 * header. A statement not in the map has none. `initial` is what holds as
 * the procedure starts: each local's declared default, so `x = 1 / x` reads
 * the 0 x starts with (issue #259).
 */
/** What the calls in a statement leave in the names they pass ByRef, by lowercased name. */
export type CallEffects = (toks: readonly VbaToken[]) => ReadonlyMap<string, readonly VbaToken[]>;

const CALL_EFFECTS = new WeakMap<ReachingAssignments, CallEffects>();

/**
 * Has walks from `start` apply `effects` at each statement (issue #449):
 * `ZeroN n`, where ZeroN sets its ByRef parameter to 0, leaves n 0. A start
 * is one procedure's, so its walks share the effects and the cache.
 */
export function setCallEffects(start: ReachingAssignments, effects: CallEffects): void {
	CALL_EFFECTS.set(start, effects);
}

/** The effects of the walk running now; set while a walk runs. */
let walkCallEffects: CallEffects | undefined;

/** What a procedure's declarations say of its locals, for the guards (issue #691). */
export interface DeclaredFacts {
	/** The declared type, lowercased: "long", "variant", "long()" for an array. */
	type(lower: string): string | undefined;
	/** A fixed one-dimension array's bounds. */
	bounds(lower: string): readonly [number, number] | undefined;
	/** The value of a Const or Enum member of the module: `mB` (issue #691). */
	constant(lower: string): number | undefined;
}

const DECLARED_FACTS = new WeakMap<ReachingAssignments, DeclaredFacts>();

/** Has walks from `start` know what the declarations say. */
export function setDeclaredFacts(start: ReachingAssignments, facts: DeclaredFacts): void {
	DECLARED_FACTS.set(start, facts);
}

/** The declarations of the walk running now; set while a walk runs. */
let walkDeclared: DeclaredFacts | undefined;

export function straightLineAssignments(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	initial: ReachingAssignments = NONE,
): ReadonlyMap<BodyNode, ReachingAssignments> {
	return cachedWalk(source, body, activity, initial).result;
}

/**
 * The statements of the body that never run, because a guard whose value the
 * walk knows decides against them (issue #273): `n = 0: If n > 0 Then ...`,
 * the arms after `Case 0` with the selector 0, and everything after
 * `If d = 0 Then Exit Function` with d still 0. A label ends it, since a
 * GoTo may arrive there. A block's own statements are in it when the whole
 * block never runs.
 */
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
 if (bucket && (bucket.firstWalk.source !== source || bucket.firstWalk.activity !== activity)) { bucket = undefined; }
 const byStart = bucket?.byStart ?? new WeakMap<ReachingAssignments, CachedWalk>();
	const callEffects = CALL_EFFECTS.get(initial);
	const declaredFacts = DECLARED_FACTS.get(initial);
 if (bucket && bucket.firstWalk.callEffects === callEffects && bucket.firstWalk.declaredFacts === declaredFacts
  && equalStarts(bucket.firstStart, initial)) {
  bucket.firstStart = initial; byStart.set(initial, bucket.firstWalk); return bucket.firstWalk;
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
	const outer = walkArrays;
	const outerProcedures = walkProcedures;
	const outerElements = walkElements;
	const outerEffects = walkCallEffects;
	const outerDeclared = walkDeclared;
	const outerCollections = walkCollections;
	walkCollections = localCollectionNames(body, activity);
	walkArrays = localArrayNames(body, activity);
	walkCallEffects = callEffects;
	walkDeclared = declaredFacts;
	let exit: ReachingAssignments;
	walkProcedures = moduleProcedureNames(source);
	walkElements = /\)\s*=\s*null\b/i.test(text);
	try {
		exit = walkList(source, body, initial, activity, { out, dead, deadSpans, raiseLeaves: !/\bon\s+error\s+resume\s+next\b/i.test(text), referenced: referencedLabels(source, body, activity) });
	} finally {
		walkArrays = outer;
		walkProcedures = outerProcedures;
		walkElements = outerElements;
		walkCallEffects = outerEffects;
		walkDeclared = outerDeclared;
		walkCollections = outerCollections;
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

/** What one walk collects: each statement's reaching values, and the statements that never run. */
interface WalkOut {
	out: Map<BodyNode, ReachingAssignments>;
	dead: Set<BodyNode>;
	/** The one-line If branches a known condition decides against. */
	deadSpans: Span[];
	/** Whether Err.Raise leaves the list: not when the procedure resumes past errors. */
	raiseLeaves: boolean;
	/** How many times a GoTo, GoSub, Resume or On ... GoTo names each label, by key. */
	referenced: ReadonlyMap<string, number>;
}

/** The end of a statement list no path reaches. */
const UNREACHED: ReachingAssignments = new Map();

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
	const outerWith = walkWithCollection;
	if (node.kind === 'WithBlock') {
		const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
		walkWithCollection = header.length === 2 && walkCollections.has(tokenName(header[1])?.toLowerCase() ?? '');
	}
	try {
		return walkBlockBody(source, node, entry, activity, walk);
	} finally {
		walkWithCollection = outerWith;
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

/** The most passes the walk runs a Do loop's counter through before giving up. */
const DO_COUNTER_PASSES = 4_096;

/**
 * What a Do or While loop's counter holds after the loop ends (issue #479,
 * measured in Excel 16.0): `i = 1: Do While i <= 5: ...: i = i + 1: Loop`
 * leaves i at 6. The body steps the counter by one top-level `i = i + k` or
 * `i = i - k` and writes it nowhere else, nothing in it may leave the loop,
 * and the condition reads only the counter and names the body leaves alone.
 */
function doCounterFinalValue(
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
function forCounterFinalValue(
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
function loopRunsNoPass(source: string, node: BodyNode, entry: ReachingAssignments): { counter?: { name: string; value: number } } | undefined {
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

function signedInteger(toks: readonly VbaToken[]): number | undefined {
	const negative = toks.length === 2 && toks[0].rawText === '-';
	const literal = toks[negative ? 1 : 0];
	if (toks.length !== (negative ? 2 : 1) || literal.kind !== 'integerLiteral') {
		return undefined;
	}
	const value = parseVbaIntegerLiteral(literal.rawText);
	return value === undefined ? undefined : negative ? -value : value;
}

/** Statement heads that may leave a loop or jump within the procedure. */
const LEAVING_HEADS: ReadonlySet<string> = new Set(['exit', 'goto', 'gosub', 'resume', 'return', 'on']);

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

/**
 * An expression of whole numbers and names that hold them here, as the
 * tokens of its value, or undefined: `b + 1` with b at 5 is `6`. Kept to
 * the Long range.
 */
function knownSum(value: readonly VbaToken[], before: ReachingAssignments): readonly VbaToken[] | undefined {
	const result = evaluateIntegerConstantExpression(value.map((tok) => tok.rawText).join(' '), {
		get: (lower) => {
			const held = literalOf(before.get(lower));
			return typeof held === 'number' ? held : undefined;
		},
	});
	return result !== undefined && Number.isInteger(result) && result >= -2147483648 && result <= 2147483647 ? rawExpressionTokens(String(result)) : undefined;
}

/**
 * A built-in call the walk can work out, as the tokens of its whole-number
 * result: `n = Len(s)` with s at "abcde" is `5` (issue #685). Not into a
 * String, which would hold the number's text.
 */
function knownCall(source: string, value: readonly VbaToken[], before: ReachingAssignments, target: string): readonly VbaToken[] | undefined {
	if (!value.some((tok, i) => tokenName(tok) !== undefined && value[i + 1]?.rawText === '(') || walkDeclared?.type(target) === 'string') {
		return undefined;
	}
	const result = numberValue(value, factsFrom(before, source));
	return result !== undefined && Number.isInteger(result) && result >= -2147483648 && result <= 2147483647 ? rawExpressionTokens(String(result)) : undefined;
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

/** What holds after one plain statement runs. */
function afterStatement(source: string, span: Span, before: ReachingAssignments): ReachingAssignments {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const head = tokenText(toks[0]);
	if (head === 'gosub') {
		return NONE;
	}
	// A mention of an object the walk knows may change it: `c.Add 1`.
	const known = [...mentionedNames(toks)].filter((lower) => {
		const value = before.get(lower);
		return value === OBJECT_NOTHING || value === EMPTY_COLLECTION;
	});
	before = without(before, known);
	before = without(before, [...mentionedNames(toks)].map(elementsOf));
	if (WRITING_HEADS.has(head) && !(head === 'line' && tokenText(toks[1]) !== 'input')) {
		const after = without(before, writtenNames(toks));
		const object = head === 'set' ? setObjectValue(toks) : undefined;
		if (!object) {
			return after;
		}
		return withReachingValue(after, object.name, object.value);
	}
	let after = without(before, passedWhole(source, toks, span.start));
	// A name passed ByRef holds what the callee leaves in it (issue #449).
	const effects = walkCallEffects?.(toks);
	if (effects && effects.size > 0) {
		for (const [lower, value] of effects) {
			after = withReachingValue(after, lower, value);
		}
	}
	const bare = bareAssignmentTarget(source, span);
	if (bare && !identityAssignment(bare.name, bare.valueTokens)) {
		const value = bare.valueTokens.filter((tok) => tok.kind !== 'comment');
		// `d = a` copies what a holds here: `a = 0: d = a` leaves d 0, and a
		// later change to a leaves d as it was (issue #346).
		const copied = value.length === 1 ? tokenName(value[0])?.toLowerCase() : undefined;
		// `b = b + 1` with b known: the sum, a whole number (issue #614).
		const computed = copied === undefined && value.some((tok) => tokenName(tok) !== undefined)
			? knownSum(value, before) ?? knownCall(source, value, before, bare.name.toLowerCase())
			: undefined;
		const copiedValue = copied !== undefined && before.has(copied) ? before.get(copied)! : undefined;
		const targetType = walkDeclared?.type(bare.name.toLowerCase());
		const copyAllowed = copiedValue !== undefined
			&& !(copiedValue === VARIANT_EMPTY && targetType !== undefined && targetType !== 'variant');
		after = withReachingValue(after, bare.name.toLowerCase(), copyAllowed ? copiedValue : computed ?? value);
	}
	const element = walkElements ? elementAssignment(toks, before) : undefined;
	if (element) {
		after = withReachingValue(after, element.key, element.value);
	}
	return after;
}

/**
 * `a(0) = Null` on an array the procedure declares, the index a whole
 * number or a local the walk knows holds one: the element's key and its
 * value (issue #332). Null is the one value a rule reads from an element.
 */
function elementAssignment(toks: readonly VbaToken[], before: ReachingAssignments): { key: string; value: readonly VbaToken[] } | undefined {
	const lower = tokenName(toks[0])?.toLowerCase();
	if (!lower || !walkArrays.has(lower) || toks[1]?.rawText !== '(') {
		return undefined;
	}
	let close = -1;
	for (let i = 2, depth = 1; i < toks.length; i++) {
		depth += toks[i].rawText === '(' ? 1 : toks[i].rawText === ')' ? -1 : 0;
		if (depth === 0) {
			close = i;
			break;
		}
	}
	if (close < 0 || toks[close + 1]?.rawText !== '=') {
		return undefined;
	}
	const index = knownIndex(toks.slice(2, close), before);
	const value = toks.slice(close + 2).filter((tok) => tok.kind !== 'comment');
	return index === undefined || value.length !== 1 || tokenText(value[0]) !== 'null' ? undefined : { key: elementKey(lower, index), value };
}

/** A subscript's value: a whole-number literal, or a local holding one here. */
export function knownIndex(subscript: readonly VbaToken[], held: ReachingAssignments): number | undefined {
	const toks = subscript.filter((tok) => tok.kind !== 'comment');
	if (toks.length !== 1) {
		return undefined;
	}
	const lower = tokenName(toks[0])?.toLowerCase();
	const value = lower !== undefined ? literalOf(held.get(lower)) : literalOf(toks);
	return typeof value === 'number' ? value : undefined;
}

/** The marker `without` reads as every element of the array: "a(". */
function elementsOf(lower: string): string {
	return `${lower}(`;
}

const unconditionalTouchedByWalk = new WeakMap<WalkOut, Map<BodyNode, Set<string> | 'all'>>();

/** Every name a block may change, header and footer lines included, or 'all'. */
function touchedInBlock(
	source: string,
	block: BodyNode,
	activity: ConditionalActivityTracker | undefined,
	decided?: (condition: readonly VbaToken[]) => boolean | undefined,
	walk?: WalkOut,
): Set<string> | 'all' {
	let cache: Map<BodyNode, Set<string> | 'all'> | undefined;
	if (!decided && walk) {
		cache = unconditionalTouchedByWalk.get(walk);
		if (!cache) {
			cache = new Map();
			unconditionalTouchedByWalk.set(walk, cache);
		}
		const cached = cache.get(block);
		if (cached !== undefined) {
			return cached;
		}
	}
	const decide = decided ?? (() => undefined);
	const names = new Set<string>();
	if (block.kind === 'ForBlock' && block.controlVariable) {
		names.add(block.controlVariable.toLowerCase());
	}
	for (const span of [blockHeaderLineSpan(source, block.span), blockFooterLineSpan(source, block.span)]) {
		for (const lower of passedWhole(source, statementTokensAfterLeadingLabel(source, span), span.start)) {
			names.add(lower);
		}
	}
	const visit = (list: readonly BodyNode[]): boolean => {
		for (let i = 0; i < list.length; i++) {
			const node = list[i];
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (isLeafStatement(node)) {
				// A label inside the block can be reached from anywhere, and
				// what follows the block then runs with whatever that path held.
				if (jumpTargetLabelDeclaration(source, node.span)) {
					return true;
				}
				// A one-line If with no Else that is decided False changes
				// only what its condition passes, and its tail never runs.
				if (node.kind === 'Statement' && node.singleLineIfBranches) {
					const toks = statementTokensAfterLeadingLabel(source, node.span);
					const condition = ifConditionTokens(toks);
					if (condition && !toks.some((tok) => tokenText(tok) === 'else') && decide(condition) === false) {
						for (const lower of passedWhole(source, [toks[0], ...condition], node.span.start)) {
							names.add(lower);
						}
						while (i + 1 < list.length && isLeafStatement(list[i + 1]) && (list[i + 1] as LeafStatementNode).singleLineIfTail) {
							i++;
						}
						continue;
					}
				}
				const touched = touchedBy(source, [node]);
				if (touched === 'all') {
					return true;
				}
				for (const lower of touched) {
					names.add(lower);
				}
				continue;
			}
			if (node.kind === 'ForBlock' && node.controlVariable) {
				names.add(node.controlVariable.toLowerCase());
			}
			if ('body' in node && Array.isArray(node.body)) {
				if (node.kind === 'IfBlock') {
					// An arm decided against never runs; one decided for is the
					// last that may (issue #575).
					for (const branch of node.branches) {
						for (const lower of passedWhole(source, statementTokensAfterLeadingLabel(source, branch.headerSpan), branch.headerSpan.start)) {
							names.add(lower);
						}
						const condition = branch.branchKind === 'else' ? undefined : ifConditionTokens(statementTokensAfterLeadingLabel(source, branch.headerSpan));
						const verdict = condition ? decide(condition) : undefined;
						if (verdict === false) {
							continue;
						}
						if (visit(branch.body)) {
							return true;
						}
						if (verdict === true) {
							break;
						}
					}
					continue;
				}
				if (visit(node.body as BodyNode[])) {
					return true;
				}
			}
		}
		return false;
	};
	const result: Set<string> | 'all' = 'body' in block && visit(block.body as BodyNode[]) ? 'all' : names;
	cache?.set(block, result);
	return result;
}

const MAX_LOOP_TOUCHED_PASSES = 8;

/**
 * The names a block may change. In a loop, a name written only in an arm that
 * what holds on every pass decides against keeps its value: with a = 0 and
 * nothing else writing a, `If a > 1 Then c.Add a` never runs, so a stays 0
 * (issue #575). The rounds start from nothing changed and add what the arms
 * still live write, until a round adds nothing: every name left out is then
 * written only where it never runs.
 */
function loopTouched(
	source: string,
	node: BodyNode,
	entry: ReachingAssignments,
	activity: ConditionalActivityTracker | undefined,
	walk?: WalkOut,
): Set<string> | 'all' {
	if (!isLoopBlock(node)) {
		return touchedInBlock(source, node, activity, undefined, walk);
	}
	let touched = new Set<string>();
	for (let pass = 0; pass < MAX_LOOP_TOUCHED_PASSES; pass++) {
		const facts = factsFrom(without(entry, touched), source);
		const live = touchedInBlock(source, node, activity, (condition) => conditionValue(condition, facts));
		if (live === 'all' || [...live].every((lower) => touched.has(lower))) {
			return live === 'all' ? live : touched;
		}
		touched = new Set([...touched, ...live]);
	}
	return touchedInBlock(source, node, activity, undefined, walk);
}

/** Every name the statements may change, or 'all' for a GoSub. */
function touchedBy(source: string, stmts: readonly LeafStatementNode[]): Set<string> | 'all' {
	const names = new Set<string>();
	for (const stmt of stmts) {
		for (const span of statementAndBranchSpans(stmt)) {
			const toks = statementTokensAfterLeadingLabel(source, span);
			const head = tokenText(toks[0]);
			if (head === 'gosub') {
				return 'all';
			}
			const changed = WRITING_HEADS.has(head) ? writtenNames(toks) : passedWhole(source, toks, span.start);
			for (const lower of changed) {
				names.add(lower);
			}
			for (const lower of mentionedNames(toks)) {
				names.add(elementsOf(lower));
			}
			const bare = bareAssignmentTarget(source, span);
			if (bare && !identityAssignment(bare.name, bare.valueTokens)) {
				names.add(bare.name.toLowerCase());
			}
		}
	}
	return names;
}

/**
 * `d = d + 0`, `d = d * 1`, `d = 1 * d`, `d = d - 0`, `d = d / 1`: an
 * assignment that leaves a number as it was (issue #350).
 */
export function identityAssignment(name: string, valueTokens: readonly VbaToken[]): boolean {
	const value = valueTokens.filter((tok) => tok.kind !== 'comment');
	const lower = name.toLowerCase();
	const self = (tok: VbaToken | undefined): boolean => tokenName(tok)?.toLowerCase() === lower;
	const literal = (tok: VbaToken | undefined): string | undefined => (tok?.kind === 'integerLiteral' ? tok.rawText.replace(/[%&^]$/, '') : undefined);
	if (value.length !== 3) {
		return false;
	}
	const [a, op, b] = value;
	if (self(a)) {
		return ((op.rawText === '+' || op.rawText === '-') && literal(b) === '0') || ((op.rawText === '*' || op.rawText === '/') && literal(b) === '1');
	}
	return self(b) && ((op.rawText === '+' && literal(a) === '0') || (op.rawText === '*' && literal(a) === '1'));
}

/** The state less every object the walk knows that the span names: a block may have added to it or set it. */
function withoutMentionedObjects(state: ReachingAssignments, source: string, span: Span): ReachingAssignments {
	const known = [...state].filter(([, value]) => value === OBJECT_NOTHING || value === EMPTY_COLLECTION);
	if (known.length === 0) {
		return state;
	}
	const named = mentionedNames(statementTokens(source, span));
	return without(state, known.map(([lower]) => lower).filter((lower) => named.has(lower)));
}

/** `Set c = Nothing` and `Set c = New Collection`: the name and what it now holds. */
function setObjectValue(toks: readonly VbaToken[]): { name: string; value: readonly VbaToken[] } | undefined {
	const name = tokenName(toks[1])?.toLowerCase();
	if (!name || toks[2]?.rawText !== '=') {
		return undefined;
	}
	const value = toks.slice(3).filter((tok) => tok.kind !== 'comment').map((tok) => tok.rawText.toLowerCase()).join(' ');
	return value === 'nothing' ? { name, value: OBJECT_NOTHING }
		: value === 'new collection' || value === 'new vba . collection' ? { name, value: EMPTY_COLLECTION }
		: undefined;
}

/** The arrays the procedure being walked declares, by lowercased name; set while a walk runs. */
let walkArrays: ReadonlySet<string> = new Set();

/**
 * Whether the body being walked sets an element to Null, so the walk keeps
 * element keys: elsewhere `without` need not look for them, which would cost
 * a pass over every local at each statement (issue #322).
 */
let walkElements = false;

/** The names a procedure's Dim statements declare as arrays: their subscripts pass nothing. */
const COLLECTION_METHODS: ReadonlySet<string> = new Set(['add', 'remove', 'item']);

/** The Collection locals of the body being walked, by lowercased name (issue #665); set while a walk runs. */
let walkCollections: ReadonlySet<string> = new Set();

/** Whether the statement being walked sits in `With k`, k one of walkCollections. */
let walkWithCollection = false;

/** The locals the body declares As Collection or As New Collection. */
function localCollectionNames(body: readonly BodyNode[], activity: ConditionalActivityTracker | undefined): Set<string> {
	const out = new Set<string>();
	const visit = (list: readonly BodyNode[]): void => {
		for (const node of list) {
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (node.kind === 'VariableGroup' && !node.isConst) {
				for (const decl of node.declarations) {
					if (!decl.isArray && /^(vba\.)?collection$/i.test(decl.asType ?? '')) {
						out.add(decl.name.toLowerCase());
					}
				}
			} else if (node.kind === 'IfBlock') {
				for (const branch of (node as IfBlockNode).branches) {
					visit(branch.body);
				}
			} else if ('body' in node && Array.isArray(node.body)) {
				visit(node.body as BodyNode[]);
			}
		}
	};
	visit(body);
	return out;
}

function localArrayNames(body: readonly BodyNode[], activity: ConditionalActivityTracker | undefined): Set<string> {
	const out = new Set<string>();
	const visit = (list: readonly BodyNode[]): void => {
		for (const node of list) {
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (node.kind === 'VariableGroup' && !node.isConst) {
				for (const decl of node.declarations) {
					if (decl.isArray) {
						out.add(decl.name.toLowerCase());
					}
				}
			} else if (node.kind === 'IfBlock') {
				for (const branch of (node as IfBlockNode).branches) {
					visit(branch.body);
				}
			} else if ('body' in node && Array.isArray(node.body)) {
				visit(node.body as BodyNode[]);
			}
		}
	};
	visit(body);
	return out;
}

function passedWhole(source: string, toks: readonly VbaToken[], spanStart: number): Iterable<string> {
	const hits = trackedLocalsNamedWhole(toks, spanStart, () => true, READ_ONLY_INTRINSICS, walkArrays, calleeKeepsArgument(source));
	// A VBA library function assigns none of its arguments: `Left$("abc", n)`
	// leaves n as it was (issue #565).
	// A Collection's own methods assign none of their arguments: `k.Add a`,
	// and `.Add a` inside `With k` (issue #665, measured in Excel 16.0).
	const head = toks[0]?.rawText === '.' ? 0 : 1;
	const collection = COLLECTION_METHODS.has(tokenText(toks[head + 1])) && toks[head]?.rawText === '.'
		&& (head === 0 ? walkWithCollection : walkCollections.has(tokenName(toks[0])?.toLowerCase() ?? ''));
	const readOnly = printedArguments(toks);
	for (const [lower, at] of hits) {
		const index = toks.findIndex((tok) => spanStart + tok.start === at);
		if (index < 0) {
			continue;
		}
		if (collection) {
			// Top-level arguments of `k.Add a` / `k.Add(a)` are read-only, but
			// arguments inside nested calls (`k.Add Mutate(d)`) can still be ByRef.
			const outerParen = toks[head + 2]?.rawText === '(';
			let depth = 0;
			for (let k = head + 2; k < index; k++) {
				if (toks[k].rawText === '(') { depth++; }
				else if (toks[k].rawText === ')') { depth = Math.max(0, depth - 1); }
			}
			if (depth <= (outerParen ? 1 : 0)) {
				hits.delete(lower);
				continue;
			}
		}
		if (libraryFunctionArgument(toks, index) || readOnly(index)) {
			hits.delete(lower);
		}
	}
	return hits.keys();
}

/**
 * The tokens Debug.Print, Debug.Assert, `Print #` and `Write #` read and
 * never write, up to the end of the statement or a one-line If's Else:
 * `Debug.Print a` leaves a as it was (issue #655, measured in Excel 16.0).
 * Tokens inside nested call parentheses (`Debug.Print Mutate(d)`) are excluded
 * so ByRef mutations inside printed expressions are not dropped.
 */
function printedArguments(toks: readonly VbaToken[]): (index: number) => boolean {
	const readOnlyIndices = new Set<number>();
	for (let i = 0; i < toks.length; i++) {
		const word = tokenText(toks[i]);
		const debug = word === 'debug' && toks[i + 1]?.rawText === '.' && ['print', 'assert'].includes(tokenText(toks[i + 2]));
		const file = (word === 'print' || word === 'write') && toks[i + 1]?.rawText === '#' && toks[i - 1]?.rawText !== '.';
		if (!debug && !file) {
			continue;
		}
		const start = i + (debug ? 3 : 2);
		let end = start;
		let depth = 0;
		while (end < toks.length && (depth > 0 || (toks[end].rawText !== ':' && tokenText(toks[end]) !== 'else'))) {
			if (toks[end].rawText === '(') {
				depth++;
			} else if (toks[end].rawText === ')') {
				depth = Math.max(0, depth - 1);
			} else if (depth === 0) {
				readOnlyIndices.add(end);
			}
			end++;
		}
		i = end;
	}
	return (index) => readOnlyIndices.has(index);
}

/**
 * The names a writing statement may change: a ReDim's arrays, not the
 * names its bounds read, `ReDim a(n)` leaving n as it was (issue #350);
 * every name of any other.
 */
function writtenNames(toks: readonly VbaToken[]): Set<string> {
	if (tokenText(toks[0]) !== 'redim') {
		return mentionedNames(toks);
	}
	const start = tokenText(toks[1]) === 'preserve' ? 2 : 1;
	const names = new Set<string>();
	for (const group of splitTopLevelTokenGroups(toks, start, ',', toks.length)) {
		const lower = tokenName(group.find((tok) => tok.kind !== 'comment'))?.toLowerCase();
		if (lower) {
			names.add(lower);
		}
	}
	return names;
}

/** The procedures the module being walked declares, by lowercased name; set while a walk runs. */
let walkProcedures: ReadonlySet<string> = new Set();

/** The Subs, Functions, Properties and Declares a module's source declares: one of them hides a VBA function. */
function moduleProcedureNames(source: string): ReadonlySet<string> {
	// One module is walked many times in a row; keeping only the last spares
	// a cache that grows with every edit.
	if (lastProcedures?.source !== source) {
		lastProcedures = {
			source,
			names: new Set([...source.matchAll(/^[ \t]*(?:(?:Public|Private|Friend|Static|Global)[ \t]+)*(?:Sub|Function|Property[ \t]+(?:Get|Let|Set)|Declare(?:[ \t]+PtrSafe)?[ \t]+(?:Sub|Function))[ \t]+([A-Za-z_]\w*)/gim)].map((match) => match[1].toLowerCase())),
		};
	}
	return lastProcedures.names;
}

let lastProcedures: { source: string; names: ReadonlySet<string> } | undefined;

/** Whether the name at `at` stands in the parentheses of a VBA library function's call. */
function libraryFunctionArgument(toks: readonly VbaToken[], at: number): boolean {
	let depth = 0;
	for (let j = at - 1; j > 0; j--) {
		if (toks[j].rawText === ')') {
			depth++;
		} else if (toks[j].rawText === '(' && depth-- === 0) {
			// `Left$(` lexes as Left and a `$`.
			const callAt = toks[j - 1]?.rawText === '$' ? j - 2 : j - 1;
			const callee = tokenName(toks[callAt])?.toLowerCase();
			const qualified = toks[callAt - 1]?.rawText === '.';
			if (!callee || (qualified && tokenText(toks[callAt - 2]) !== 'vba') || (!qualified && walkProcedures.has(callee))) {
				return false;
			}
			return (resolveRuntimeFunction(callee) ?? resolveRuntimeFunction(`${callee}$`))?.kind === 'function';
		}
	}
	return false;
}

function mentionedNames(toks: readonly VbaToken[]): Set<string> {
	const names = new Set<string>();
	for (const tok of toks) {
		const lower = tokenName(tok)?.toLowerCase();
		if (lower) {
			names.add(lower);
		}
	}
	return names;
}

/**
 * The map less each name. A name drops its array's elements too, and a
 * name ending "(" drops only the elements: "a(" drops "a(0)".
 */
function without(map: ReachingAssignments, names: Iterable<string>): ReachingAssignments {
	let next: Map<string, readonly VbaToken[]> | undefined;
	const elements = walkElements ? [...map.keys()].filter((key) => key.endsWith(')')) : [];
	for (const lower of names) {
		if ((next ?? map).has(lower)) {
			next ??= new Map(map);
			next.delete(lower);
		}
		if (elements.length > 0) {
			const prefix = lower.endsWith('(') ? lower : elementsOf(lower);
			for (const key of elements) {
				if (key.startsWith(prefix) && (next ?? map).has(key)) {
					next ??= new Map(map);
					next.delete(key);
				}
			}
		}
	}
	return next ?? map;
}

/** The numbers and strings the reaching assignments give their names, for a condition. */
function factsFrom(current: ReachingAssignments, source: string): ConditionFacts {
	const declared = walkDeclared;
	return {
		value: (lower) => heldValue(current, lower, declared),
		isNothing: (lower) => (current.get(lower) === OBJECT_NOTHING ? true : current.get(lower) === EMPTY_COLLECTION ? false : undefined),
		range: (lower) => datePartRange(current.get(lower)),
		compare: moduleCompare(source),
		isNull: (lower) => {
			if (current.get(lower) === VARIANT_EMPTY) {
				return false;
			}
			const value = current.get(lower)?.filter((tok) => tok.kind !== 'comment');
			return value?.length === 1 && tokenText(value[0]) === 'null' ? true : undefined;
		},
		typeOf: (lower) => declared?.type(lower),
		bounds: (lower) => declared?.bounds(lower),
		isEmpty: (lower) => {
			const t = declared?.type(lower);
			if (t !== undefined && t !== 'variant') {
				return false;
			}
			return current.get(lower) === VARIANT_EMPTY ? true : heldValue(current, lower, declared) !== undefined ? false : undefined;
		},
		count: (lower) => (current.get(lower) === EMPTY_COLLECTION ? 0 : undefined),
	};
}

/** The declared types a fraction is kept whole in, half to even: `n As Long = 2.5` holds 2. */
const WHOLE_TYPES: ReadonlySet<string> = new Set(['byte', 'integer', 'long', 'longlong', 'longptr']);

/**
 * The number or string a name holds where the walk knows it (issue #691):
 * a literal, as its declared type stores it, a date as its serial, or a
 * Const or Enum member of the module, `m = mA` and the bare `mB`. A
 * fraction or a date into a type the walk does not know is not followed.
 */
function heldValue(current: ReachingAssignments, lower: string, declared: DeclaredFacts | undefined): number | string | undefined {
	const toks = current.get(lower);
	const type = declared?.type(lower);
	const literal = literalOf(toks);
	if (literal !== undefined) {
		if (type === 'boolean' && typeof literal === 'number') {
			return literal === 0 ? 0 : -1;
		}
		// A numeric variable assigned a string literal (e.g. `Dim i As Integer: i = "5"`)
		// stores a coerced number, not a String; keeping the raw string would make
		// `i = "05"` evaluate as `"5" = "05"` -> False.
		if (typeof literal === 'string' && type !== undefined && (WHOLE_TYPES.has(type) || type === 'single' || type === 'double' || type === 'currency' || type === 'date' || type === 'boolean')) {
			return undefined;
		}
		return literal;
	}
	if (!toks) {
		return declared?.constant(lower);
	}
	const value = toks.filter((tok) => tok.kind !== 'comment');
	if (value.length !== 1) {
		return undefined;
	}
	const tok = value[0];
	if (tok.kind === 'identifier') {
		return toks === VARIANT_EMPTY ? undefined : declared?.constant(tokenName(tok)?.toLowerCase() ?? '');
	}
	const number = tok.kind === 'floatLiteral' ? Number(tok.rawText.replace(/[!#@]$/, '').replace(/[dD]/, 'e'))
		: tok.kind === 'dateLiteral' ? dateLiteralSerial(tok.rawText) : undefined;
	if (number === undefined || !Number.isFinite(number) || type === undefined) {
		return undefined;
	}
	if (type === 'boolean') {
		return number === 0 ? 0 : -1;
	}
	if (WHOLE_TYPES.has(type)) {
		return bankersRound(number) + 0;
	}
	// A Single compares with a literal in ways this does not follow
	// (`f = 0.1` is True for f As Single = 0.1, measured), so only a value
	// a Single holds exactly is used; a Currency only one of four places.
	if (type === 'single') {
		return Math.fround(number) === number ? number : undefined;
	}
	if (type === 'currency') {
		return Number.isInteger(number * 10000) ? number : undefined;
	}
	return type === 'double' || type === 'date' || type === 'variant' ? number : undefined;
}

/** What VBA's date-part functions return: Second(Now) is 0 to 59. */
const DATE_PART_RANGES: Readonly<Record<string, readonly [number, number]>> = {
	second: [0, 59], minute: [0, 59], hour: [0, 23], day: [1, 31], month: [1, 12], weekday: [1, 7],
};

/**
 * The range a value lies in where it is a date part plus or minus whole
 * numbers: `Second(Now) + 1000` is 1000 to 1059 (issue #565, measured in
 * Excel 16.0: `If b > 5000` is then False on every run).
 */
function datePartRange(value: readonly VbaToken[] | undefined): readonly [number, number] | undefined {
	const toks = (value ?? []).filter((tok) => tok.kind !== 'comment');
	let range: [number, number] | undefined;
	let sign = 1;
	for (let i = 0; i < toks.length;) {
		const word = tokenText(toks[i]);
		let part: readonly [number, number] | undefined;
		if (toks[i].kind === 'integerLiteral') {
			const n = parseVbaIntegerLiteral(toks[i].rawText);
			if (n === undefined) {
				return undefined;
			}
			part = [n, n];
			i++;
		} else if (DATE_PART_RANGES[word] && toks[i + 1]?.rawText === '(' && toks[i - 1]?.rawText !== '.') {
			const close = matchParenFrom(toks, i + 1);
			if (close < 0) {
				return undefined;
			}
			part = DATE_PART_RANGES[word];
			i = close + 1;
		} else {
			return undefined;
		}
		const next: [number, number] = sign > 0 ? [part[0], part[1]] : [-part[1], -part[0]];
		range = range ? [range[0] + next[0], range[1] + next[1]] : next;
		if (i >= toks.length) {
			break;
		}
		if (toks[i].rawText !== '+' && toks[i].rawText !== '-') {
			return undefined;
		}
		sign = toks[i].rawText === '+' ? 1 : -1;
		i++;
	}
	// A lone number is a literal, which the value holds exactly.
	return range && toks.some((tok) => DATE_PART_RANGES[tokenText(tok)]) ? range : undefined;
}

/** A value's tokens as one number or string literal, a sign allowed. */
function literalOf(value: readonly VbaToken[] | undefined): number | string | undefined {
	const toks = (value ?? []).filter((tok) => tok.kind !== 'comment');
	const negative = toks.length === 2 && toks[0].rawText === '-';
	const tok = toks[negative ? 1 : 0];
	if (!tok || toks.length !== (negative ? 2 : 1)) {
		return undefined;
	}
	if (tok.kind === 'integerLiteral') {
		const number = parseVbaIntegerLiteral(tok.rawText);
		return number === undefined ? undefined : negative ? -number : number;
	}
	return tok.kind === 'stringLiteral' && !negative ? tok.rawText.slice(1, -1).replace(/""/g, '"') : undefined;
}

/**
 * The arm of an If or a Select that runs when the walk knows its outcome:
 * every arm, and the one taken (undefined when none is). Undefined when
 * the outcome is not known.
 */
function knownArm(source: string, node: BodyNode, entry: ReachingAssignments): { arms: readonly (readonly BodyNode[])[]; taken: readonly BodyNode[] | undefined } | undefined {
	const facts = factsFrom(entry, source);
	if (node.kind === 'IfBlock') {
		const arms = node.branches.map((branch) => branch.body);
		for (const branch of node.branches) {
			if (branch.branchKind === 'else') {
				return { arms, taken: branch.body };
			}
			const condition = ifConditionTokens(statementTokensAfterLeadingLabel(source, branch.headerSpan));
			const known = condition ? conditionValue(condition, facts) : undefined;
			if (known === undefined) {
				return undefined;
			}
			if (known) {
				return { arms, taken: branch.body };
			}
		}
		return { arms, taken: undefined };
	}
	if (node.kind !== 'SelectBlock') {
		return undefined;
	}
	// `Select Case d` with d known: the first Case whose values match.
	const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
	const selector = header.length === 3 && tokenText(header[1]) === 'case' ? literalOf(header.slice(2)) ?? factsFrom(entry, source).value(tokenName(header[2])?.toLowerCase() ?? '') : undefined;
	if (selector === undefined) {
		return undefined;
	}
	// A string selector matches by the module's Option Compare (issue #686).
	const compare = moduleCompare(source);
	const arms = selectArms(source, node.body as BodyNode[]);
	for (const arm of arms) {
		const caseLine = arm.find((stmt) => isLeafStatement(stmt) && tokenText(statementTokensAfterLeadingLabel(source, stmt.span)[0]) === 'case');
		if (!caseLine) {
			continue;
		}
		const matched = caseMatches(statementTokensAfterLeadingLabel(source, caseLine.span), selector, compare);
		if (matched === undefined) {
			return undefined;
		}
		if (matched) {
			return { arms, taken: arm };
		}
	}
	return { arms, taken: undefined };
}

/**
 * Whether a `Case` line's values take the selector: literals, `Is op v`,
 * `a To b`, Else. A string compares by the module's Option Compare
 * (issue #686), as conditionValue decides it.
 */
function caseMatches(toks: readonly VbaToken[], selector: number | string, compare: ModuleCompare): boolean | undefined {
	if (tokenText(toks[1]) === 'else') {
		return true;
	}
	const literal = (value: number | string): string => (typeof value === 'number' ? String(value) : `"${value.replace(/"/g, '""')}"`);
	const decide = (text: string): boolean | undefined => conditionValue(rawExpressionTokens(text), { value: () => undefined, compare });
	let anyUnknown = false;
	for (const item of splitTopLevelTokenGroups(toks.slice(1), 0, ',')) {
		let matched: boolean | undefined;
		const to = item.findIndex((tok) => tokenText(tok) === 'to');
		if (tokenText(item[0]) === 'is' && item[1]?.kind === 'operator') {
			const value = literalOf(item.slice(2));
			matched = value === undefined || typeof value !== typeof selector ? undefined : decide(`${literal(selector)} ${item[1].rawText} ${literal(value)}`);
		} else if (to > 0) {
			const low = literalOf(item.slice(0, to));
			const high = literalOf(item.slice(to + 1));
			matched = low === undefined || high === undefined || typeof low !== typeof selector || typeof high !== typeof selector ? undefined
				: decide(`${literal(selector)} >= ${literal(low)} And ${literal(selector)} <= ${literal(high)}`);
		} else {
			const value = literalOf(item);
			matched = value === undefined || typeof value !== typeof selector ? undefined : decide(`${literal(selector)} = ${literal(value)}`);
		}
		if (matched === true) {
			return true;
		}
		if (matched === undefined) {
			anyUnknown = true;
		}
	}
	return anyUnknown ? undefined : false;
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
