// Array rules: unallocated dynamic-array access and Erase target validation.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { procedureHasUnstructuredFlow } from '../../flow/procedureUnstructured';
import { t } from '../../i18n';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	BodyNode,
	LeafStatementNode,
	ModuleNode,
	ProcedureNode,
	Span
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import {
	procedureSymbolFor,
	type PushFn,
} from '../analysisContext';
import { splitArgSlots } from '../callExtraction';
import { walkBranchMergedBody,walkStraightLineBody } from '../dataflow';
import { isBareOrVbaQualifiedIntrinsicCall } from '../rules/shared';
import {
	declarationShapeEnvironmentFor,
	declaredShapeForSourceBinding,
	isKnownScalarType,
	normalizeType,
	sourceIdentifierBinding,
	unreachableStatementsIn,
	type DeclaredValueShape,
	type SourceDeclaredShape
} from '../typeInference';
import {
	activeModuleMembers,
	bareAssignmentTarget,
	blockHeaderStatements,
	forEachStatement,
	forEachVariableGroup,
	isInactiveNode,
	localsNamedWhole,
	matchParenFrom,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
	topLevelOperatorIndex,
	type ProcedureStatementVisitor
} from '../walker';

import {
	isKeywordAt,
	oneLineText,
	redimStatementTargets,
	singleLineIfRedimTargets,
	splitTopLevelTokenGroups,
	tokenGroupSpan,
} from './arraysTokens';

interface DynamicArrayDeclaration {
	name: string;
	span: Span;
	/** A Variant local that takes a copy of a dynamic array (issue #342). */
	variant?: boolean;
}

type DynamicArrayAllocationState = 'unallocated' | 'allocated' | 'unknown';

/**
 * Rule: a local dynamic array declared as `Dim values() As T` has no storage
 * until ReDim allocates it. This tracks only straight-line local state; nested
 * runtime blocks and helper calls make the state unknown instead of guessed.
 */
export function checkUnallocatedDynamicArrayAccess(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	const unsetFunctions = arrayFunctionsNeverSet(source, mod, activity);
	const erasedByCall = arraysErasedByCalls(source, mod, activity);
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		if (unsetFunctions.size > 0) {
			checkUnsetArrayResults(source, member, symbols, unsetFunctions, activity, push);
		}
		const arrays = localDynamicArrayDeclarationsForBody(member.body, activity);
		const state = new Map<string, DynamicArrayAllocationState>();
		for (const lower of arrays.keys()) {
			state.set(lower, 'unallocated');
		}
		// A Variant that takes a copy of one: `v = a` with a unallocated
		// leaves v an array with no storage (issue #342, measured in Excel 16.0).
		// So does one given Array or Split and then erased (issue #420).
		const fixedArrays = fixedArrayLocals(member.body, activity);
		for (const [lower, decl] of variantArrayCopies(source, member.body, arrays, activity, fixedArrays)) {
			arrays.set(lower, decl);
			state.set(lower, 'unknown');
		}
		if (arrays.size === 0) {
			continue;
		}
		// The GoTo-following walk runs the body until its labels settle,
		// and reports on its last run (issue #271).
		let silent = false;
		const report: PushFn = (...finding) => {
			if (!silent) {
				push(...finding);
			}
		};
		const walk = procedureHasUnstructuredFlow(source, member, activity)
			? walkStraightLineBody
			: walkBranchMergedBody;
		// A statement a known guard keeps from running (issue #273).
		const unreachable = unreachableStatementsIn(source, member, symbols, activity);
		walk(source, member.body, (node) => isInactiveNode(activity, node) || unreachable.has(node), {
			onStatement: (stmt) =>
				checkUnallocatedDynamicArrayAccessStatement(source, stmt, arrays, state, report, erasedByCall, fixedArrays),
			onBlock: (node) => {
				// The header runs as the block is entered: `For i = 0 To
				// UBound(a)`, `Do While i <= UBound(a)`, `Select Case UBound(a)`
				// (issue #342, measured in Excel 16.0).
				if (node.kind === 'SelectBlock' || node.kind === 'DoBlock' || node.kind === 'WhileBlock' || (node.kind === 'ForBlock' && !node.each)) {
					const { before } = blockHeaderStatements(source, node);
					if (before) {
						checkUnallocatedDynamicArrayAccessStatement(source, before, arrays, state, report, undefined, fixedArrays);
					}
				}
				// `For Each x In a` over an array with no storage raises 92, For
				// loop not initialized, not 9 (issue #181, measured in Excel 16.0).
				const over = node.kind === 'ForBlock' && node.each ? node.sourceExpression?.trim().toLowerCase() : undefined;
				if (over && node.kind === 'ForBlock' && node.sourceExpressionSpan && state.get(over) === 'unallocated') {
					report(
						'unallocatedDynamicArrayAccess',
						`Dynamic array '${arrays.get(over)!.name}' is not allocated when For Each asks it for its elements. This will raise Run-time error '92': For loop not initialized.`,
						node.sourceExpressionSpan,
					);
				}
			},
			touchesInStatement: (stmt) => dynamicArrayTouchesInStatement(source, stmt, arrays),
			demoteToUnknown: (lower) => {
				state.set(lower, 'unknown');
			},
			snapshotState: () => new Map(state),
			restoreState: (snapshot) => {
				state.clear();
				for (const [key, value] of snapshot) {
					state.set(key, value as DynamicArrayAllocationState);
				}
			},
			setState: (key, value) => state.set(key, value as DynamicArrayAllocationState),
			lattice: { init: 'unallocated', good: 'allocated', unknown: 'unknown' },
			setSilent: (quiet) => {
				silent = quiet;
			},
		});
	}
}

/** Statement heads after which a procedure may end before its last line. */
const ERASE_LEAVING_HEADS: ReadonlySet<string> = new Set(['exit', 'goto', 'gosub', 'return', 'end', 'resume', 'on', 'stop', 'error']);

/**
 * The names a statement's calls pass to an array parameter the callee ends
 * by erasing: the callee names the parameter only at its top level, the
 * last of those is `Erase p`, and nothing in it may leave early (issue
 * #449, measured in Excel 16.0: `Free a` then `UBound(a)` raises 9).
 */
function arraysErasedByCalls(source: string, mod: ModuleNode, activity: ConditionalActivityTracker | undefined): (toks: readonly VbaToken[]) => ReadonlySet<string> {
	const erasing = new Map<string, Set<number>>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure' || (member.procKind !== 'Sub' && member.procKind !== 'Function')) {
			continue;
		}
		const params = [...member.params.entries()].filter(([, param]) => param.isArray && !param.byVal);
		if (params.length === 0) {
			continue;
		}
		let leaves = false;
		forEachStatement(member.body, (stmt) => {
			if (leaves) { return; }
			for (const span of statementAndBranchSpans(stmt)) {
				const toks = statementTokens(source, span).filter((tok) => tok.kind !== 'integerLiteral');
				const head = tokenText(toks[0]);
				leaves ||= ERASE_LEAVING_HEADS.has(head) || (head === 'err' && tokenText(toks[2]) === 'raise');
			}
		}, activity);
		if (leaves) {
			continue;
		}
		const relevant = new Set(params.map(([, param]) => param.name.toLowerCase()));
		const lastNamed = new Map<string, BodyNode>();
		const nested = new Set<string>();
		for (const node of member.body) {
			const leaf = isLeafStatement(node);
			const active = !isInactiveNode(activity, node);
			// The legacy nested-name check includes inactive non-leaf nodes.
			if (!active && leaf) { continue; }
			for (const tok of statementTokens(source, node.span)) {
				const lower = tokenName(tok)?.toLowerCase();
				if (!lower || !relevant.has(lower)) { continue; }
				if (active) { lastNamed.set(lower, node); }
				if (!leaf) { nested.add(lower); }
			}
		}
		for (const [index, param] of params) {
			const lower = param.name.toLowerCase();
			const last = lastNamed.get(lower);
			const lastToks = last && isLeafStatement(last) ? statementTokens(source, last.span) : [];
			if (!nested.has(lower) && lastToks.length === 2 && tokenText(lastToks[0]) === 'erase' && tokenName(lastToks[1])?.toLowerCase() === lower
				&& !(last?.kind === 'Statement' && last.singleLineIfBranches)) {
				const set = erasing.get(member.name.toLowerCase()) ?? new Set<number>();
				set.add(index);
				erasing.set(member.name.toLowerCase(), set);
			}
		}
	}
	return (toks) => {
		const out = new Set<string>();
		if (erasing.size === 0) {
			return out;
		}
		const call = tokenText(toks[0]) === 'call' ? 1 : 0;
		const indexes = erasing.get(tokenName(toks[call])?.toLowerCase() ?? '');
		if (!indexes || toks[call + 1]?.rawText === '=' || toks[call + 1]?.rawText === '.') {
			return out;
		}
		const parens = toks[call + 1]?.rawText === '(' && matchParenFrom(toks, call + 1) === toks.length - 1;
		const args = parens ? splitTopLevelTokenGroups(toks.slice(call + 2, toks.length - 1), ',') : splitTopLevelTokenGroups(toks.slice(call + 1), ',');
		for (const index of indexes) {
			const arg = args[index];
			const name = arg?.length === 1 ? tokenName(arg[0])?.toLowerCase() : undefined;
			if (name) {
				out.add(name);
			}
		}
		return out;
	};
}

function checkUnallocatedDynamicArrayAccessStatement(
	source: string,
	stmt: LeafStatementNode,
	arrays: ReadonlyMap<string, DynamicArrayDeclaration>,
	state: Map<string, DynamicArrayAllocationState>,
	push: PushFn,
	erasedByCall: (toks: readonly VbaToken[]) => ReadonlySet<string> = () => new Set(),
	fixedArrays: ReadonlySet<string> = new Set(),
): void {
	const redimmed = redimStatementTargets(source, stmt.span);
	if (redimmed.length > 0) {
		for (const target of redimmed) {
			const lower = target.name.toLowerCase();
			if (arrays.has(lower) && target.dimensions.length > 0) {
				state.set(lower, 'allocated');
			}
		}
		return;
	}
	const erased = eraseStatementSimpleTargets(source, stmt.span);
	if (erased.size > 0) {
		for (const lower of erased) {
			if (arrays.has(lower)) {
				// An erased Variant may hold a fixed array, which Erase clears and
				// keeps; one known to hold a dynamic array, from Array, Split, ReDim
				// or a copy, is left with none (issue #420, measured in Excel 16.0).
				// One a first Erase already emptied stays empty (issue #624).
				const variant = arrays.get(lower)!.variant;
				const before = state.get(lower);
				state.set(lower, variant && before !== 'allocated' && before !== 'unallocated' ? 'unknown' : 'unallocated');
			}
		}
		return;
	}
	const conditionalRedims = singleLineIfRedimTargets(source, stmt.span);
	const passedWhole = localsNamedWhole(source, stmt.span, arrays, ARRAY_READ_ONLY_INTRINSICS);
	// An access that follows a whole-array pass in the same statement, as in
	// `If Load(a) Then Debug.Print a(0)`, runs after the callee had its chance
	// to allocate. One that precedes it, as in `Load(a(0))`, does not.
	const followsPass = (hit: { name: string; span: Span }): boolean => {
		const passAt = passedWhole.get(hit.name.toLowerCase());
		return passAt !== undefined && hit.span.start > passAt;
	};
	for (const hit of unallocatedDynamicArrayIndexAccesses(source, stmt.span, arrays, state)) {
		// The "access" may be the target of a ReDim embedded in a single-line
		// If...Then - the allocation itself, not a read. Suppress exactly that
		// target's name-token span; bounds expressions still report.
		if (conditionalRedims.some((t) => t.span.start === hit.span.start && t.span.end === hit.span.end)) {
			continue;
		}
		if (followsPass(hit)) {
			continue;
		}
		push(
			'unallocatedDynamicArrayAccess',
			t('vba.diag.arrays.dynamicArrayIsNotAllocatedBefore', { name: hit.name }),
			hit.span,
		);
	}
	for (const hit of unallocatedDynamicArrayBoundCalls(source, stmt.span, arrays, state)) {
		if (followsPass(hit)) {
			continue;
		}
		push(
			'unallocatedDynamicArrayAccess',
			t('vba.diag.arrays.dynamicArrayIsNotAllocatedBefore2', { name: hit.name, functionName: hit.functionName }),
			hit.span,
		);
	}
	const assignment = bareAssignmentTarget(source, stmt.span);
	const assignmentLower = assignment?.name.toLowerCase();
	if (assignmentLower && arrays.has(assignmentLower)) {
		// `a = b` copies b's storage, or its lack of it (issue #342).
		const value = assignment!.valueTokens.filter((tok) => tok.kind !== 'comment');
		const from = value.length === 1 ? tokenName(value[0])?.toLowerCase() : undefined;
		// A Variant's copy of a fixed array is a dynamic array with its storage
		// (issue #685, measured in Excel 16.0: Erase then empties it).
		state.set(assignmentLower, from && arrays.has(from) ? state.get(from) ?? 'unknown'
			: dynamicArrayCall(value) || (from !== undefined && fixedArrays.has(from) && arrays.get(assignmentLower)!.variant) ? 'allocated' : 'unknown');
	}
	// `Free a`, whose callee ends by erasing its parameter, leaves a
	// unallocated (issue #449, measured in Excel 16.0).
	const erasedThere = passedWhole.size > 0 ? erasedByCall(statementTokens(source, stmt.span)) : new Set<string>();
	for (const lower of passedWhole.keys()) {
		if (erasedThere.has(lower) && arrays.get(lower)?.variant !== true) {
			state.set(lower, 'unallocated');
		} else if (state.get(lower) === 'unallocated') {
			state.set(lower, 'unknown');
		}
	}
	// A conditional (single-line If) ReDim allocates only on one path, so move
	// the array to 'unknown' - mirroring how block-If allocations degrade - not
	// 'allocated'. The 'unallocated' guard keeps an already-allocated array precise.
	for (const target of conditionalRedims) {
		const lower = target.name.toLowerCase();
		if (arrays.has(lower) && target.dimensions.length > 0 && state.get(lower) === 'unallocated') {
			state.set(lower, 'unknown');
		}
	}
	// `If L > 0 Then tb = txt` gives the array storage on one path only.
	for (const branch of statementAndBranchSpans(stmt).slice(1)) {
		const lower = bareAssignmentTarget(source, branch)?.name.toLowerCase();
		if (lower && arrays.has(lower) && state.get(lower) === 'unallocated') {
			state.set(lower, 'unknown');
		}
	}
}

function localDynamicArrayDeclarationsForBody(
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
): Map<string, DynamicArrayDeclaration> {
	const out = new Map<string, DynamicArrayDeclaration>();
	forEachVariableGroup(body as BodyNode[], (group) => {
		if (group.isConst || group.modifier === 'Static') {
			return;
		}
		for (const decl of group.declarations) {
			if (!decl.isArray || decl.arrayBounds) {
				continue;
			}
			const lower = decl.name.toLowerCase();
			if (!out.has(lower)) {
				out.set(lower, { name: decl.name, span: decl.span });
			}
		}
	}, activity);
	return out;
}

/** The Variant locals some statement assigns one of the dynamic arrays whole: `v = a`. */
function variantArrayCopies(
	source: string,
	body: readonly BodyNode[],
	arrays: ReadonlyMap<string, DynamicArrayDeclaration>,
	activity: ConditionalActivityTracker | undefined,
	fixedArrays: ReadonlySet<string> = new Set(),
): Map<string, DynamicArrayDeclaration> {
	const variants = new Map<string, DynamicArrayDeclaration>();
	forEachVariableGroup(body as BodyNode[], (group) => {
		if (group.isConst || group.modifier === 'Static') {
			return;
		}
		for (const decl of group.declarations) {
			const type = normalizeType(decl.asType);
			if (!decl.isArray && !decl.typeSuffix && (type === undefined || type === 'variant')) {
				variants.set(decl.name.toLowerCase(), { name: decl.name, span: decl.span, variant: true });
			}
		}
	}, activity);
	const out = new Map<string, DynamicArrayDeclaration>();
	if (variants.size === 0) {
		return out;
	}
	forEachStatement(body as BodyNode[], (stmt) => {
		const bare = bareAssignmentTarget(source, stmt.span);
		const value = bare?.valueTokens.filter((tok) => tok.kind !== 'comment') ?? [];
		const lower = bare?.name.toLowerCase() ?? '';
		const from = value.length === 1 ? tokenName(value[0])?.toLowerCase() ?? '' : '';
		if (variants.has(lower) && (arrays.has(from) || fixedArrays.has(from) || dynamicArrayCall(value))) {
			out.set(lower, variants.get(lower)!);
		}
	}, activity);
	return out;
}

/** The fixed-size array locals of a body, lowercased (issue #685). */
function fixedArrayLocals(body: readonly BodyNode[], activity: ConditionalActivityTracker | undefined): Set<string> {
	const out = new Set<string>();
	forEachVariableGroup(body as BodyNode[], (group) => {
		if (group.isConst) {
			return;
		}
		for (const decl of group.declarations) {
			if (decl.isArray && decl.arrayBounds !== undefined) {
				out.add(decl.name.toLowerCase());
			}
		}
	}, activity);
	return out;
}

/** `Array(1, 2)` or `Split(s, ",")`, whole: a dynamic array (issue #420). */
function dynamicArrayCall(value: readonly VbaToken[]): boolean {
	const at = tokenText(value[0]) === 'vba' && value[1]?.rawText === '.' ? 2 : 0;
	const name = tokenText(value[at]);
	return (name === 'array' || name === 'split') && value[at + 1]?.rawText === '(' && matchParenFrom(value, at + 1) === value.length - 1;
}

function unallocatedDynamicArrayIndexAccesses(
	source: string,
	span: Span,
	arrays: ReadonlyMap<string, DynamicArrayDeclaration>,
	state: ReadonlyMap<string, DynamicArrayAllocationState>,
): Array<{ name: string; span: Span }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const out: Array<{ name: string; span: Span }> = [];
	for (let i = 0; i < toks.length - 1; i++) {
		if (
			toks[i + 1].rawText !== '(' ||
			toks[i - 1]?.rawText === '.' ||
			toks[i - 1]?.rawText === '!'
		) {
			continue;
		}
		const name = tokenName(toks[i]);
		const lower = name?.toLowerCase();
		if (!name || !lower || !arrays.has(lower) || state.get(lower) !== 'unallocated') {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		// Empty `arr()` passes the whole array ByRef rather than indexing an element.
		if (close <= i + 2) {
			continue;
		}
		out.push({
			name,
			span: { start: span.start + toks[i].start, end: span.start + toks[i].end },
		});
	}
	return out;
}

/**
 * The module's Functions declared to return an array, `As Long()`, whose
 * body never names the result: each returns an array with no storage, so
 * `UBound(F())` raises 9 (issue #448, measured in Excel 16.0).
 */
function arrayFunctionsNeverSet(source: string, mod: ModuleNode, activity: ConditionalActivityTracker | undefined): Map<string, ProcedureNode> {
	const out = new Map<string, ProcedureNode>();
	const seen = new Set<string>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const lower = member.name.toLowerCase();
		if (seen.has(lower)) {
			out.delete(lower);
			continue;
		}
		seen.add(lower);
		if (member.procKind !== 'Function' || !/\(\s*\)\s*$/.test(member.returnType ?? '')) {
			continue;
		}
		// The header names it once; any other mention may set it.
		const named = statementTokens(source, member.span).filter((tok, i, toks) => tokenName(tok)?.toLowerCase() === lower && toks[i - 1]?.rawText !== '.').length;
		if (named === 1) {
			out.set(lower, member);
		}
	}
	return out;
}

/** `UBound(F())` or `LBound(F)` on a Function that never sets its array result. */
function checkUnsetArrayResults(
	source: string,
	member: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	functions: ReadonlyMap<string, ProcedureNode>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const own = new Set([member.name.toLowerCase(), ...member.params.map((param) => param.name.toLowerCase()), ...(procedureSymbolFor(symbols, member)?.children ?? []).map((child) => child.name.toLowerCase())]);
	forEachStatement(member.body, (stmt) => {
		for (const span of statementAndBranchSpans(stmt)) {
			const toks = statementTokens(source, span);
			for (let i = 0; i < toks.length - 2; i++) {
				const bound = tokenText(toks[i]);
				if ((bound !== 'lbound' && bound !== 'ubound') || toks[i + 1].rawText !== '(' || !isBareOrVbaQualifiedIntrinsicCall(toks, i)) {
					continue;
				}
				const lower = tokenName(toks[i + 2])?.toLowerCase() ?? '';
				const fn = own.has(lower) ? undefined : functions.get(lower);
				const end = toks[i + 3]?.rawText === '(' && toks[i + 4]?.rawText === ')' ? i + 4 : i + 2;
				if (!fn || (end === i + 2 && fn.params.length > 0) || (toks[end + 1]?.rawText !== ')' && toks[end + 1]?.rawText !== ',')) {
					continue;
				}
				push(
					'unallocatedDynamicArrayAccess',
					t('vba.diag.arrays.functionNeverSetsItsResultSo', { name: fn.name, token: toks[i].rawText }),
					{ start: span.start + toks[i + 2].start, end: span.start + toks[end].end },
				);
			}
		}
	}, activity);
}

function unallocatedDynamicArrayBoundCalls(
	source: string,
	span: Span,
	arrays: ReadonlyMap<string, DynamicArrayDeclaration>,
	state: ReadonlyMap<string, DynamicArrayAllocationState>,
): Array<{ functionName: string; name: string; span: Span }> {
	const toks = statementTokens(source, span);
	const out: Array<{ functionName: string; name: string; span: Span }> = [];
	for (let i = 0; i < toks.length - 2; i++) {
		const functionName = tokenName(toks[i]);
		const lowerFunction = functionName?.toLowerCase();
		if (lowerFunction !== 'lbound' && lowerFunction !== 'ubound') {
			continue;
		}
		if (toks[i + 1]?.rawText !== '(' || !isBareOrVbaQualifiedIntrinsicCall(toks, i)) {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		if (close < 0) {
			continue;
		}
		const split = splitArgSlots(toks.slice(i + 2, close), span.start);
		const firstSlot = split.slots[0] ?? [];
		if (firstSlot.length !== 1) {
			continue;
		}
		const name = tokenName(firstSlot[0]);
		const lower = name?.toLowerCase();
		if (!name || !lower || !arrays.has(lower) || state.get(lower) !== 'unallocated') {
			continue;
		}
		out.push({
			functionName: functionName!,
			name,
			span: split.spans[0] ?? { start: span.start + firstSlot[0].start, end: span.start + firstSlot[0].end },
		});
	}
	return out;
}

function dynamicArrayTouchesInStatement(
	source: string,
	stmt: LeafStatementNode,
	arrays: ReadonlyMap<string, DynamicArrayDeclaration>,
): Set<string> {
	const out = new Set<string>();
	for (const target of [
		...redimStatementTargets(source, stmt.span),
		...singleLineIfRedimTargets(source, stmt.span),
	]) {
		const lower = target.name.toLowerCase();
		if (arrays.has(lower)) {
			out.add(lower);
		}
	}
	for (const lower of eraseStatementSimpleTargets(source, stmt.span)) {
		if (arrays.has(lower)) {
			out.add(lower);
		}
	}
	const assignment = bareAssignmentTarget(source, stmt.span);
	const assignmentLower = assignment?.name.toLowerCase();
	if (assignmentLower && arrays.has(assignmentLower)) {
		out.add(assignmentLower);
	}
	for (const branch of statementAndBranchSpans(stmt).slice(1)) {
		const lower = bareAssignmentTarget(source, branch)?.name.toLowerCase();
		if (lower && arrays.has(lower)) {
			out.add(lower);
		}
	}
	for (const lower of localsNamedWhole(source, stmt.span, arrays, ARRAY_READ_ONLY_INTRINSICS).keys()) {
		out.add(lower);
	}
	return out;
}

/** Intrinsics that read an array argument and allocate nothing. */
const ARRAY_READ_ONLY_INTRINSICS: ReadonlySet<string> = new Set(['lbound', 'ubound', 'isarray']);

function eraseStatementSimpleTargets(source: string, span: Span): Set<string> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'erase') {
		return new Set();
	}
	const out = new Set<string>();
	for (const group of splitTopLevelTokenGroups(toks.slice(1), ',')) {
		const name = eraseGroupName(group.filter((tok) => tok.kind !== 'comment'));
		if (name) {
			out.add(name.toLowerCase());
		}
	}
	return out;
}

/**
 * The array an Erase target names: `a`, or `a()` with empty parentheses,
 * which Excel compiles as the same target (`Erase a(), b()`, measured in
 * Excel 16.0). Anything longer is an expression.
 */
function eraseGroupName(content: readonly VbaToken[]): string | undefined {
	if (content.length === 1 || (content.length === 3 && content[1].rawText === '(' && content[2].rawText === ')')) {
		return tokenName(content[0]);
	}
	return undefined;
}

/**
 * Rule: Erase targets must be variable/array target names, not arbitrary
 * expressions. This intentionally stays syntax-shaped: array-ness/type
 * resolution is a separate binder-backed slice.
 */
export function checkEraseTargets(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	push: PushFn,
): ProcedureStatementVisitor {
	return (member) => {
		const shapes = declarationShapeEnvironmentFor(symbols, member);
		const procSym = procedureSymbolFor(symbols, member);
		return (stmt) => {
			const elements = eraseElementTargets(source, stmt.span, member.name, (name) => {
				// Only a variable or parameter: what a call returns is left alone.
				const binding = sourceIdentifierBinding(symbols, procSym, projectVisibleSymbols, name, 'expression');
				return binding.scope !== 'ambiguous' && binding.definitions.length > 0
					&& binding.definitions.every((definition) => ERASE_ELEMENT_KINDS.has(definition.kind))
					? declaredShapeForSourceBinding(symbols, procSym, projectVisibleSymbols, name, 'assignmentTarget').shape
					: undefined;
			});
			for (const hit of elements) {
				push(
					'eraseRequiresArray',
					hit.isArray ? t('vba.diag.arrays.eraseTargetIsOneElementOf', { hit: hit.text, name: hit.name }) : t('vba.diag.arrays.eraseTargetGivesASubscriptTo', { hit: hit.text, name: hit.name, asType: hit.asType }),
					hit.span,
				);
			}
			// An element the check above reports is no arbitrary expression.
			for (const hit of invalidEraseTargets(source, stmt.span)) {
				if (elements.some((element) => element.span.start === hit.span.start)) {
					continue;
				}
				push(
					'invalidEraseTarget',
					t('vba.diag.arrays.eraseTargetMustBeAVariable'),
					hit.span,
				);
			}
			for (const hit of eraseScalarTargets(
				source,
				stmt.span,
				shapes,
				(name) => declaredShapeForSourceBinding(
					symbols,
					procSym,
					projectVisibleSymbols,
					name,
					'assignmentTarget',
				),
			)) {
				push(
					'eraseRequiresArray',
					t('vba.diag.arrays.eraseTargetMustBeAnArray', { name: hit.name, asType: hit.asType }),
					hit.span,
				);
			}
		};
	};
}

/** What an Erase target's name may be for its subscript to be read as an element's. */
const ERASE_ELEMENT_KINDS: ReadonlySet<string> = new Set(['localVariable', 'moduleVariable', 'parameter']);

/**
 * `Erase a(1)` with `a(2) As Long`, and `Erase n(1)` with `n As Long`: Erase
 * takes a whole array, and an element of an array whose elements are no
 * Variant, or a number, string, date or Boolean given a subscript, is the VBE
 * compile error Expected array (measured in Excel, Word, PowerPoint and
 * Access 16.0). A Variant's element may hold an array and compiles, and so
 * do an Object's default member and members: `Erase v(1)`, `Erase o(1)`,
 * `Erase c(1)`, `Erase o.x(1)`. A call, `Erase F(1)`, is left alone, and so
 * is the procedure's own name, which is a call there.
 * MS-VBAL 5.4.3.4:
 * https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/f7958382-95a7-47fa-91bd-42262ab9ad32
 */
function eraseElementTargets(
	source: string,
	span: Span,
	procedureName: string,
	variableShape: (name: string) => DeclaredValueShape | undefined,
): Array<{ text: string; name: string; span: Span; asType: string; isArray: boolean }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'erase') {
		return [];
	}
	const out: Array<{ text: string; name: string; span: Span; asType: string; isArray: boolean }> = [];
	for (const group of splitTopLevelTokenGroups(toks.slice(1), ',')) {
		const content = group.filter((tok) => tok.kind !== 'comment');
		const name = tokenName(content[0]);
		// The name, a type character if any (`a&(1)`), then one subscript that is
		// not empty and ends the target. `Erase a(1 To 2)`, `Erase a(1,)` and
		// `Erase a(,)` are Syntax errors instead, and `Erase a(x:=1)` Named
		// arguments not allowed: left to the VBE.
		const open = content[1] && content[1].start === content[0].end && /^[%&^@!#$]$/.test(content[1].rawText) ? 2 : 1;
		if (!name || content[open]?.rawText !== '(' || content.length < open + 3 || matchParenFrom(content, open) !== content.length - 1
			|| content.some((_, i) => isKeywordAt(content, i, 'to'))
			|| splitTopLevelTokenGroups(content.slice(open + 1, -1), ',').some((slot) => slot.length === 0 || topLevelOperatorIndex(slot, ':=') >= 0)
			|| name.toLowerCase() === procedureName.toLowerCase()) {
			continue;
		}
		const shape = variableShape(name);
		const normalized = shape?.asType ? normalizeType(shape.asType) : undefined;
		if (!shape || !normalized || normalized === 'variant' || (!shape.isArray && !isKnownScalarType(normalized))) {
			continue;
		}
		const at = tokenGroupSpan(span, content);
		out.push({ text: oneLineText(source, at), name, span: at, asType: shape.asType!, isArray: shape.isArray });
	}
	return out;
}

function invalidEraseTargets(source: string, span: Span): Array<{ span: Span }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'erase') {
		return [];
	}
	const out: Array<{ span: Span }> = [];
	for (const group of splitTopLevelTokenGroups(toks.slice(1), ',')) {
		const content = group.filter((tok) => tok.kind !== 'comment');
		if (content.length === 0) {
			continue;
		}
		if (eraseTargetLooksVariableLike(content)) {
			continue;
		}
		out.push({ span: tokenGroupSpan(span, content) });
	}
	return out;
}

function eraseScalarTargets(
	source: string,
	span: Span,
	shapes: ReadonlyMap<string, DeclaredValueShape>,
	resolveShape?: (name: string) => SourceDeclaredShape,
): Array<{ name: string; span: Span; asType: string }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'erase') {
		return [];
	}
	const out: Array<{ name: string; span: Span; asType: string }> = [];
	for (const group of splitTopLevelTokenGroups(toks.slice(1), ',')) {
		const content = group.filter((tok) => tok.kind !== 'comment');
		const name = eraseGroupName(content);
		if (!name) {
			continue;
		}
		const resolvedShape = resolveShape?.(name);
		const shape = resolvedShape?.resolved
			? resolvedShape.shape
			: shapes.get(name.toLowerCase());
		if (!shape || shape.isArray || !shape.asType) {
			continue;
		}
		const normalized = normalizeType(shape.asType);
		if (!normalized || normalized === 'variant') {
			continue;
		}
		if (normalized === 'object' || isKnownScalarType(normalized)) {
			out.push({ name, span: tokenGroupSpan(span, content), asType: shape.asType });
		}
	}
	return out;
}

function eraseTargetLooksVariableLike(toks: readonly VbaToken[]): boolean {
	// An array element (`Erase .x(1)`, `Erase t.x(n + 1)`) ends in ')'; keep
	// the stricter check for those so existing element diagnostics stay intact.
	const endsInSubscript = toks[toks.length - 1]?.rawText === ')';
	if (endsInSubscript) {
		if (!tokenName(toks[0])) {
			return false;
		}
		if (toks.some((tok) => ERASE_EXPRESSION_OPERATORS.has(tok.rawText))) {
			return false;
		}
		return true;
	}
	const startsWithDot = toks[0]?.rawText === '.' && tokenName(toks[1]) !== undefined;
	if (!startsWithDot && !tokenName(toks[0])) {
		return false;
	}
	let depth = 0;
	for (let i = 0; i < toks.length; i++) {
		const tok = toks[i];
		if (tok.rawText === '(') {
			depth++;
			continue;
		}
		if (tok.rawText === ')') {
			depth = Math.max(0, depth - 1);
			continue;
		}
		if (depth > 0) {
			continue;
		}
		// A glued type-declaration character (`Erase a&`, `Erase s$`) is part of the name.
		if (i > 0 && '$%&!#@^'.includes(tok.rawText) && tok.start === toks[i - 1].end && tokenName(toks[i - 1]) !== undefined && i === toks.length - 1) {
			continue;
		}
		if (ERASE_EXPRESSION_OPERATORS.has(tok.rawText)) {
			return false;
		}
	}
	return true;
}

const ERASE_EXPRESSION_OPERATORS = new Set([
	'+',
	'-',
	'*',
	'/',
	'\\',
	'^',
	'&',
	'=',
	'<',
	'>',
	'<=',
	'>=',
	'<>',
]);
