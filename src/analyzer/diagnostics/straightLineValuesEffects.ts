// Statement transition effects, touched-variable analysis, and local-name
// collection for straight-line reaching-assignment walks.

import type { ConditionalActivityTracker } from '../conditional/conditionalCompilation';
import type { VbaToken } from '../lexer/tokenKinds';
import { splitTopLevelTokenGroups } from '../lexer/tokenHelpers';
import type { BodyNode, IfBlockNode, LeafStatementNode, Span } from '../parser/nodes';
import { isLeafStatement } from '../parser/nodes';
import { jumpTargetLabelDeclaration } from '../flow/procedureLabels';
import { resolveRuntimeFunction } from '../runtime/vbaRuntime';
import { isLoopBlock } from './blockHeaders';
import { calleeKeepsArgument } from './calleeArguments';
import { conditionValue, ifConditionTokens } from './conditionValue';
import { trackedLocalsNamedWhole } from './dataflow';
import { withReachingValue } from './reachingSnapshot';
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
	COLLECTION_METHODS,
	elementKey,
	elementsOf,
	EMPTY_COLLECTION,
	identityAssignment,
	knownIndex,
	mentionedNames,
	NONE,
	OBJECT_NOTHING,
	READ_ONLY_INTRINSICS,
	VARIANT_EMPTY,
	walkEnv,
	without,
	WRITING_HEADS,
	type ReachingAssignments,
	type WalkOut,
} from './straightLineValuesState';
import { factsFrom, knownCall, knownSum } from './straightLineValuesFacts';

/** What holds after one plain statement runs. */
export function afterStatement(source: string, span: Span, before: ReachingAssignments): ReachingAssignments {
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
	const effects = walkEnv.callEffects?.(toks);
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
		const targetType = walkEnv.declared?.type(bare.name.toLowerCase());
		const copyAllowed = copiedValue !== undefined
			&& !(copiedValue === VARIANT_EMPTY && targetType !== undefined && targetType !== 'variant');
		after = withReachingValue(after, bare.name.toLowerCase(), copyAllowed ? copiedValue : computed ?? value);
	}
	const element = walkEnv.elements ? elementAssignment(toks, before) : undefined;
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
	if (!lower || !walkEnv.arrays.has(lower) || toks[1]?.rawText !== '(') {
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
export function loopTouched(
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
export function touchedBy(source: string, stmts: readonly LeafStatementNode[]): Set<string> | 'all' {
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

/** The locals the body declares As Collection or As New Collection. */
export function localCollectionNames(body: readonly BodyNode[], activity: ConditionalActivityTracker | undefined): Set<string> {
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

export function localArrayNames(body: readonly BodyNode[], activity: ConditionalActivityTracker | undefined): Set<string> {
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

export function passedWhole(source: string, toks: readonly VbaToken[], spanStart: number): Iterable<string> {
	const hits = trackedLocalsNamedWhole(toks, spanStart, () => true, READ_ONLY_INTRINSICS, walkEnv.arrays, calleeKeepsArgument(source));
	// A VBA library function assigns none of its arguments: `Left$("abc", n)`
	// leaves n as it was (issue #565).
	// A Collection's own methods assign none of their arguments: `k.Add a`,
	// and `.Add a` inside `With k` (issue #665, measured in Excel 16.0).
	const head = toks[0]?.rawText === '.' ? 0 : 1;
	const collection = COLLECTION_METHODS.has(tokenText(toks[head + 1])) && toks[head]?.rawText === '.'
		&& (head === 0 ? walkEnv.withCollection : walkEnv.collections.has(tokenName(toks[0])?.toLowerCase() ?? ''));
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
export function writtenNames(toks: readonly VbaToken[]): Set<string> {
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

/** The Subs, Functions, Properties and Declares a module's source declares: one of them hides a VBA function. */
export function moduleProcedureNames(source: string): ReadonlySet<string> {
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
			if (!callee || (qualified && tokenText(toks[callAt - 2]) !== 'vba') || (!qualified && walkEnv.procedures.has(callee))) {
				return false;
			}
			return (resolveRuntimeFunction(callee) ?? resolveRuntimeFunction(`${callee}$`))?.kind === 'function';
		}
	}
	return false;
}
