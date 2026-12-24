// Procedure-level object-state dataflow walk and GoTo-into-With checks.

import { precedesLeadingMemberDot, type MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type {
	BodyNode,
	ForBlockNode,
	LeafStatementNode,
	ModuleNode,
	ProcedureNode,
	Span,
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { PushFn } from '../analysisContext';
import { walkBranchMergedBody, walkStraightLineBody } from '../dataflow';
import { procedureHasUnstructuredFlow } from '../../flow/procedureUnstructured';
import { statementLabelDeclarations, statementLabelReferences } from '../../flow/procedureLabels';
import {
	createObjectDefaultQueries,
	statementMayChangeModuleVariable,
	unreachableStatementsIn,
} from '../typeInference';
import { conditionValue } from '../conditionValue';
import {
	bareAssignmentTarget,
	blockHeaderStatements,
	forEachStatement,
	isInactiveNode,
	localsNamedWhole,
	setAssignmentTarget,
	statementAndBranchSpans,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import {
	moduleObjectFacts,
	qualifiedModuleTracking,
	qualifiedResetCandidates,
	type ModuleObjectFacts,
	type ObjectDefaultQueries,
	type ObjectVariableState,
} from './objectStateFacts';
import { elementTouches, objectArrayElements } from './objectStateArrays';
import {
	checkObjectVariableNotSetStatement,
	localObjectVariablesFor,
	OBJECT_READ_ONLY_INTRINSICS,
	unsetWithObjectReceiver,
} from './objectStateStatement';
import { t } from '../../i18n';

/** What one procedure's object-state walk found, and the state at each Let. */
export interface ObjectStateWalk {
	findings: Array<Parameters<PushFn>>;
	/** The state of the target at each bare Let into a tracked object, by the target's offset. */
	lets: Map<number, ObjectVariableState>;
}

// Bound symbols own procedure walks: a retained parse can be rebound under
// different declaration facts. Source, module, activity and member context
// must still match within that symbol snapshot.
const OBJECT_STATE_WALKS = new WeakMap<ReturnType<typeof buildModuleSymbols>, WeakMap<ProcedureNode, { source: string; mod: ModuleNode; activity: ConditionalActivityTracker | undefined; memberCtx: MemberCompletionContext; walk: ObjectStateWalk }>>();

/**
 * Whether the object a Let assigns through at `offset` is provably set, or
 * provably Nothing, there (issue #193): set-required names 438 only for one
 * that holds an object, and leaves one still Nothing to object-variable-not-set.
 */
export function objectLetStateAt(
	source: string,
	mod: ModuleNode,
	member: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	memberCtx: MemberCompletionContext,
	activity: ConditionalActivityTracker | undefined,
	offset: number,
	defaultQueries?: ObjectDefaultQueries,
): 'set' | 'unset' | 'unknown' {
	return objectStateWalk(source, mod, member, symbols, memberCtx, activity, defaultQueries).lets.get(offset) ?? 'unknown';
}

export function objectStateWalk(
	source: string,
	mod: ModuleNode,
	member: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	memberCtx: MemberCompletionContext,
	activity: ConditionalActivityTracker | undefined,
	defaultQueries?: ObjectDefaultQueries,
): ObjectStateWalk {
	let cache = OBJECT_STATE_WALKS.get(symbols);
	const cached = cache?.get(member);
	if (cached && cached.source === source && cached.mod === mod && cached.activity === activity && cached.memberCtx === memberCtx) {
		cached.source = source;
		return cached.walk;
	}
	const walk: ObjectStateWalk = { findings: [], lets: new Map() };
	const push: PushFn = (...finding) => {
		walk.findings.push(finding);
	};
	walkObjectState(source, moduleObjectFacts(source, mod, memberCtx, activity), member, symbols, memberCtx, activity, push, walk.lets, defaultQueries ?? createObjectDefaultQueries(memberCtx));
	if (!cache) {
		cache = new WeakMap();
		OBJECT_STATE_WALKS.set(symbols, cache);
	}
	cache.set(member, { source, mod, activity, memberCtx, walk });
	return walk;
}

function walkObjectState(
	source: string,
	facts: ModuleObjectFacts,
	member: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	memberCtx: MemberCompletionContext,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	lets: Map<number, ObjectVariableState>,
	defaultQueries: ObjectDefaultQueries,
): void {
	const resolveObjectType = defaultQueries.resolveType;
	const locals = localObjectVariablesFor(source, symbols, member, resolveObjectType);
	const elements = objectArrayElements(source, symbols, member, resolveObjectType, activity);
	const qualifiedObjects = qualifiedResetCandidates(source, member, symbols, memberCtx, resolveObjectType);
	if (locals.size === 0 && elements.keys.size === 0 && qualifiedObjects.size === 0) {
		return;
	}
	const state = new Map<string, ObjectVariableState>();
	// What a module variable holds as the procedure starts is not known.
	for (const key of qualifiedObjects.keys()) {
		state.set(key, 'unknown');
	}
	for (const key of locals.keys()) {
		// A Variant starts Empty, which is no object and not Nothing; what a
		// module variable holds as the procedure starts is not known.
		state.set(key, locals.get(key)!.variant || locals.get(key)!.module ? 'unknown' : 'unset');
	}
	// Each element of a fixed array of objects is Nothing until Set (issue
	// #489); a dynamic one's are, once ReDim allocates them.
	for (const [key, element] of elements.keys) {
		state.set(key, elements.arrays.get(element.array)!.fixed ? 'unset' : 'unknown');
	}
	// The locals some statement anywhere in the procedure Sets: a `GoSub`
	// may run any of those statements before control comes back (issue
	// #108), so after it none of them is provably still Nothing.
	const setAnywhere = new Set<string>();
	forEachStatement(member.body, (stmt) => {
		for (const span of statementAndBranchSpans(stmt)) {
			const lower = setAssignmentTarget(source, span)?.name.toLowerCase();
			if (lower && locals.has(lower)) {
				setAnywhere.add(lower);
			}
		}
	}, activity);
	// The module variables a statement may change through what it calls.
	const moduleVariables = [...locals].filter(([, local]) => local.module).map(([lower]) => lower);
	const moduleTouches = (stmt: LeafStatementNode): string[] => moduleVariables.filter((lower) => statementMayChangeModuleVariable(source, symbols, member, stmt.span, lower));
	// The GoTo-following walk runs the body until its labels settle, and
	// reports on its last run (issue #271).
	let silent = false;
	const report: PushFn = (...finding) => {
		if (!silent) {
			push(...finding);
		}
	};
	const walk = procedureHasUnstructuredFlow(source, member, activity)
		? walkStraightLineBody
		: walkBranchMergedBody;
	// The For Each loops with no way out but the end.
	const nothingAfter = new Set<BodyNode>();
	// A statement a known guard keeps from running (issue #273).
	const unreachable = unreachableStatementsIn(source, member, symbols, activity);
	const qualified = qualifiedObjects.size > 0
		? qualifiedModuleTracking(source, member, symbols, qualifiedObjects, state, report)
		: undefined;
	walk(source, member.body, (node) => isInactiveNode(activity, node) || unreachable.has(node), {
		onStatement: (stmt) => {
			checkObjectVariableNotSetStatement(source, stmt, locals, state, setAnywhere, memberCtx, report, lets, facts, defaultQueries, elements);
			// Code the statement runs may set a module variable (issue #618).
			for (const lower of moduleTouches(stmt)) {
				state.set(lower, 'unknown');
			}
			qualified?.onStatement(stmt);
		},
		onBlock: (node) => {
			qualified?.onBlock(node);
			// The header runs as the block is entered, with the state as it
			// stands: `For i = 1 To c.Count`, `Select Case c.Count` (issue #233).
			if (node.kind === 'SelectBlock' || node.kind === 'DoBlock' || node.kind === 'WhileBlock' || (node.kind === 'ForBlock' && !node.each)) {
				const { before, after } = blockHeaderStatements(source, node);
				if (before) {
					checkObjectVariableNotSetStatement(source, before, locals, state, setAnywhere, memberCtx, report, lets, facts, defaultQueries, elements);
				}
				// `Loop Until x` reads x after the body, with what it entered with
				// when the body never names x (issue #424). Any local the line
				// reads counts, `c` of `Loop While c.Count < 1` too (issue #560).
				if (after && node.kind === 'DoBlock') {
					const inBody = source.slice(before?.span.end ?? node.span.start, after.span.start).toLowerCase();
					const afterToks = statementTokensAfterLeadingLabel(source, after.span);
					const named = afterToks.some((tok) => {
						const lower = tokenName(tok)?.toLowerCase();
						return lower !== undefined && locals.has(lower) && new RegExp(`\\b${lower.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`).test(inBody);
					});
					if (!named) {
						checkObjectVariableNotSetStatement(source, after, locals, state, setAnywhere, memberCtx, report, lets, facts, defaultQueries);
					}
				}
			}
			// A block If's own line and its ElseIf lines read their conditions
			// as the block is entered (issue #424); if an earlier branch guards
			// `If x Is Nothing Then`, later ElseIf conditions only run when x is
			// not Nothing.
			if (node.kind === 'IfBlock') {
				const headerState = new Map(state);
				for (let b = 0; b < node.branches.length; b++) {
					const branch = node.branches[b];
					if (branch.branchKind === 'else') {
						continue;
					}
					const targetState = b === 0 ? state : headerState;
					const headerStmt = { kind: 'Statement' as const, span: branch.headerSpan, raw: source.slice(branch.headerSpan.start, branch.headerSpan.end) };
					checkObjectVariableNotSetStatement(source, headerStmt, locals, targetState, setAnywhere, memberCtx, report, lets, facts, defaultQueries);
					if (b === 0) {
						for (const [k, v] of state) {
							headerState.set(k, v);
						}
					}
					const headerToks = statementTokensAfterLeadingLabel(source, branch.headerSpan);
					if (headerToks.length >= 4 && tokenText(headerToks[2]) === 'is' && tokenText(headerToks[3]) === 'nothing'
						&& (headerToks.length === 4 || tokenText(headerToks[4]) === 'then')) {
						const guarded = tokenName(headerToks[1])?.toLowerCase();
						if (guarded && headerState.get(guarded) === 'unset') {
							headerState.set(guarded, 'set');
						}
					}
				}
			}
			// A For Each that runs to its end leaves the control variable
			// Nothing, so an access after the loop is right to report. One
			// the body can leave early - Exit For, or a GoTo out of it -
			// leaves it on the current element, so nothing is proven
			// (issue #108: `Exit For` on the first sheet, then `ws.Name`).
			if (node.kind === 'ForBlock') {
				// `For Each x In c` with c still Nothing raises 424, not 91:
				// the loop asks the collection for its enumerator (issue #121).
				const over = node.each ? node.sourceExpression?.trim().toLowerCase() : undefined;
				if (over && locals.has(over) && !locals.get(over)!.letOnly && !locals.get(over)!.variant && state.get(over) === 'unset' && node.sourceExpressionSpan) {
					report(
						'objectVariableNotSet',
						`Object variable '${locals.get(over)!.name}' is Nothing when For Each asks it for its elements. This will raise Run-time error '424': Object required.`,
						node.sourceExpressionSpan,
					);
				}
				const lower = node.controlVariable?.toLowerCase();
				if (node.each && lower && locals.has(lower) && !locals.get(lower)!.letOnly) {
					if (!bodyCanLeaveLoop(source, node, activity) && !locals.get(lower)!.variant) {
						nothingAfter.add(node);
					} else if (state.get(lower) === 'unset') {
						state.set(lower, 'unknown');
					}
				}
				return;
			}
			if (node.kind !== 'WithBlock') {
				return;
			}
			const receiver = unsetWithObjectReceiver(source, node, locals, state, elements);
			if (receiver) {
				report(
					'objectVariableNotSet',
					`${receiver.element ? `Element ${receiver.name} of '${receiver.element}'` : `Object variable '${receiver.name}'`} is Nothing before With member access. This will raise Run-time error '91': Object variable or With block variable not set.`,
					receiver.span,
				);
			}
		},
		// A For Each that ends leaves its control variable Nothing, over an
		// empty collection too (issue #336, measured in Excel 16.0).
		afterBlock: (node) => {
			const lower = node.kind === 'ForBlock' ? node.controlVariable?.toLowerCase() : undefined;
			if (lower && nothingAfter.has(node)) {
				state.set(lower, 'unset');
			}
		},
		touchesInStatement: (stmt) => {
			const touched = new Set(
				localsNamedWhole(source, stmt.span, locals, OBJECT_READ_ONLY_INTRINSICS).keys(),
			);
			for (const span of statementAndBranchSpans(stmt)) {
				for (const key of elementTouches(statementTokensAfterLeadingLabel(source, span), elements)) {
					touched.add(key);
				}
			}
			for (const lower of moduleTouches(stmt)) {
				touched.add(lower);
			}
			for (const key of qualified?.touches(stmt) ?? []) {
				touched.add(key);
			}
			// A single-line If's branches Set too. A Let gives a Variant a value.
			for (const span of statementAndBranchSpans(stmt)) {
				const lower = setAssignmentTarget(source, span)?.name.toLowerCase();
				if (lower && locals.has(lower)) {
					touched.add(lower);
				}
				const let_ = bareAssignmentTarget(source, span)?.name.toLowerCase();
				if (let_ && locals.get(let_)?.variant) {
					touched.add(let_);
				}
			}
			return touched;
		},
		demoteToUnknown: (lower) => {
			if (state.get(lower) === 'unset') {
				state.set(lower, 'unknown');
			}
		},
		snapshotState: () => new Map(state),
		restoreState: (snapshot) => {
			state.clear();
			for (const [key, value] of snapshot) {
				state.set(key, value as ObjectVariableState);
			}
		},
		setState: (key, value) => state.set(key, value as ObjectVariableState),
		lattice: { init: 'unset', good: 'set', unknown: 'unknown' },
		// A local never Set is Nothing: `If c Is Nothing Then Exit Function`
		// always leaves (issue #273). 'set' proves nothing, since a Set from
		// a call may store Nothing.
		knownCondition: (condition) => conditionValue(condition, {
			value: () => undefined,
			isNothing: (lower) => (locals.has(lower) && !locals.get(lower)!.letOnly && state.get(lower) === 'unset' ? true : undefined),
		}),
		setSilent: (quiet) => {
			silent = quiet;
		},
	});
}

/**
 * `GoTo L` from outside a With block to a label inside it skips the With
 * statement, so the With has no object: the first leading-dot member after
 * the label raises 91 (issue #184, measured in Excel 16.0). A GoTo inside the
 * same With runs, and so does one into a For loop.
 */
export function checkGoToIntoWith(
	source: string,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const hasWith = (list: readonly BodyNode[]): boolean => list.some((node) =>
		node.kind === 'WithBlock' || ('body' in node && Array.isArray(node.body) && hasWith(node.body as BodyNode[])));
	if (!hasWith(proc.body)) {
		return;
	}
	const labels = new Map<string, { withs: readonly BodyNode[]; access: string | undefined }>();
	const jumps: Array<{ key: string; text: string; span: Span; withs: readonly BodyNode[] }> = [];
	const visit = (list: readonly BodyNode[], withs: readonly BodyNode[]): void => {
		for (let i = 0; i < list.length; i++) {
			const node = list[i];
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (isLeafStatement(node)) {
				for (const label of withs.length > 0 ? statementLabelDeclarations(source, node.span) : []) {
					if (!labels.has(label.key)) {
						labels.set(label.key, { withs, access: firstLeadingDotMember(source, list, i, activity) });
					}
				}
				for (const ref of statementLabelReferences(source, node.span)) {
					if (ref.statementKind === 'goto') {
						jumps.push({ key: ref.key, text: ref.text, span: ref.span, withs });
					}
				}
				continue;
			}
			if ('body' in node && Array.isArray(node.body)) {
				visit(node.body as BodyNode[], node.kind === 'WithBlock' ? [...withs, node] : withs);
			}
		}
	};
	visit(proc.body, []);
	for (const jump of jumps) {
		const target = labels.get(jump.key);
		if (target?.access && target.withs.some((block) => !jump.withs.includes(block))) {
			push(
				'objectVariableNotSet',
				t('vba.diag.objectState.gotoJumpsIntoAWithBlock', { jump: jump.text, access: target.access }),
				jump.span,
			);
		}
	}
}

/**
 * The first leading-dot member (`.Add`) that runs from `list[from]` on, in
 * the statements that follow in a straight line. A block may not run, and an
 * Exit, GoTo or Return leaves, so either ends the search.
 */
function firstLeadingDotMember(
	source: string,
	list: readonly BodyNode[],
	from: number,
	activity: ConditionalActivityTracker | undefined,
): string | undefined {
	for (let j = from; j < list.length; j++) {
		const node = list[j];
		if (isInactiveNode(activity, node) || node.kind === 'VariableGroup') {
			continue;
		}
		if (!isLeafStatement(node)) {
			return undefined;
		}
		const toks = statementTokensAfterLeadingLabel(source, node.span);
		const head = tokenText(toks[0]);
		if (j > from && (head === 'elseif' || head === 'else' || head === 'case')) {
			return undefined;
		}
		// A one-line If always runs its condition, and its branches maybe.
		const then = node.kind === 'Statement' && node.singleLineIfBranches ? toks.findIndex((tok) => tokenText(tok) === 'then') : -1;
		const limit = then >= 0 ? then : toks.length;
		for (let k = 0; k < limit; k++) {
			if (toks[k].rawText === '.' && tokenName(toks[k + 1]) && (k === 0 || precedesLeadingMemberDot(toks[k - 1]))) {
				return `.${toks[k + 1].rawText}`;
			}
		}
		if (then >= 0 || head === 'exit' || head === 'goto' || head === 'return' || head === 'resume' || head === 'end') {
			return undefined;
		}
	}
	return undefined;
}

/**
 * Whether the loop body can leave the loop before it ends: an `Exit For` at
 * its own depth (one inside a nested For leaves that one), or any `GoTo`.
 */
function bodyCanLeaveLoop(
	source: string,
	loop: ForBlockNode,
	activity: ConditionalActivityTracker | undefined,
): boolean {
	const visit = (body: readonly BodyNode[]): boolean => {
		for (const node of body) {
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (node.kind === 'ForBlock') {
				continue; // its Exit For is its own
			}
			if ('body' in node && Array.isArray(node.body)) {
				if (visit(node.body as BodyNode[])) {
					return true;
				}
				continue;
			}
			for (const span of statementAndBranchSpans(node as LeafStatementNode)) {
				const toks = statementTokensAfterLeadingLabel(source, span);
				const head = tokenText(toks[0]);
				if ((head === 'exit' && tokenText(toks[1]) === 'for') || head === 'goto') {
					return true;
				}
			}
		}
		return false;
	};
	return visit(loop.body);
}
