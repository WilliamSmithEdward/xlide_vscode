// Collection loop checks: counted loop simulation, filling loop simulation,
// scalar-element For Each checks, and loop counter bounds checks.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ModuleNode } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { jumpTargetLabelDeclaration } from '../../flow/procedureLabels';
import type { VbaSymbol } from '../../symbols/symbolModel';
import type { PushFn } from '../analysisContext';
import { counterText, loopCountersAt, numericCounterPasses, type LoopCounter } from '../loopCounters';
import { normalizeType, stringLiteralValue } from '../typeInference';
import {
	activeModuleMembers,
	blockHeaderLineSpan,
	matchParenFrom,
	rawExpressionTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import {
	argumentsAfter,
	collectionLocals,
	literalIndex,
	literalKey,
	type CollectionContents,
} from './collectionStateOperations';
import { t } from '../../i18n';

/**
 * `For Each v In c` with every element of c a number or a string: v holds
 * one, and the body's first line to name v, `v Is Nothing` or `v.Count`,
 * raises 424 (issue #612, measured in Excel 16.0).
 */
export function checkScalarElements(source: string, node: BodyNode, states: ReadonlyMap<string, CollectionContents>, locals: readonly VbaSymbol[], push: PushFn): void {
	if (node.kind !== 'ForBlock' || !node.each || !node.controlVariable || !node.sourceExpression) {
		return;
	}
	const lower = node.controlVariable.toLowerCase();
	const contents = states.get(node.sourceExpression.trim().toLowerCase());
	const local = locals.find((child) => child.name.toLowerCase() === lower);
	const type = normalizeType(local?.asType);
	if (!contents || contents.stale || contents.held.length === 0 || !contents.held.every((held) => held === 'number' || held === 'string')
		|| local?.kind !== 'localVariable' || (type !== undefined && type !== 'variant')) {
		return;
	}
	for (const child of node.body) {
		if (!isLeafStatement(child)) {
			if (new RegExp(`\\b${lower.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'i').test(source.slice(child.span.start, child.span.end))) {
				return;
			}
			continue;
		}
		const toks = statementTokensAfterLeadingLabel(source, child.span);
		const at = toks.findIndex((tok, i) => tokenName(tok)?.toLowerCase() === lower && toks[i - 1]?.rawText !== '.');
		if (at < 0) {
			continue;
		}
		const isOperand = (tokenText(toks[at + 1]) === 'is' && tokenText(toks[at - 1]) !== 'typeof') || (tokenText(toks[at - 1]) === 'is' && tokenText(toks[at - 2]) !== 'typeof');
		const member = toks[at + 1]?.rawText === '.' && tokenName(toks[at + 2]) !== undefined;
		if (isOperand || member) {
			push('variantValueMisuse', t('vba.diag.collectionState.holdsAnElementOfEachA', { token: toks[at].rawText, arg: node.sourceExpression.trim(), arg2: member ? t('vba.direct.collectionStateLoops.withMembers') : t('vba.direct.collectionStateLoops.forIsToCompare') }), { start: child.span.start + toks[at].start, end: child.span.start + toks[at].end });
		}
		return;
	}
}

/** The most passes a counted loop is run for. */
const MAX_SIMULATED_PASSES = 10000;

/**
 * `For i = 1 To c.Count: c.Remove i: Next` on three elements removes 1 and 2,
 * then finds no element 3 (issue #263, measured in Excel 16.0: error 9; and
 * error 5 once the collection is empty). A For loop whose bounds the
 * contents decide, and whose body is plain statements that touch the
 * collection only by `c.Remove k` and `c(k)`, k the counter, a whole number
 * or the counter plus or minus one, is run pass by pass. Anything else in
 * the body that names the collection, writes the counter or may leave the
 * pass stops it.
 */
export function simulateCountedLoop(
	source: string,
	node: BodyNode,
	states: ReadonlyMap<string, CollectionContents>,
	push: PushFn,
	activity: ConditionalActivityTracker | undefined,
): void {
	if (node.kind !== 'ForBlock' || node.each || !node.controlVariable || states.size === 0) {
		return;
	}
	const counter = node.controlVariable.toLowerCase();
	const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
	const eq = header.findIndex((tok) => tok.rawText === '=');
	const to = header.findIndex((tok) => tokenText(tok) === 'to');
	const stepAt = header.findIndex((tok) => tokenText(tok) === 'step');
	const bound = (toks: readonly VbaToken[]): number | undefined => {
		const literal = literalIndex(toks);
		if (literal !== undefined) {
			return literal;
		}
		// `c.Count`, `c.Count - 1`
		const name = tokenName(toks[0])?.toLowerCase();
		const contents = name ? states.get(name) : undefined;
		if (!contents || toks[1]?.rawText !== '.' || tokenText(toks[2]) !== 'count') {
			return undefined;
		}
		if (toks.length === 3) {
			return contents.items.length;
		}
		const offset = toks.length === 5 && (toks[3].rawText === '+' || toks[3].rawText === '-') ? literalIndex([toks[4]]) : undefined;
		return offset === undefined ? undefined : contents.items.length + (toks[3].rawText === '-' ? -offset : offset);
	};
	const start = eq > 0 && to > eq ? bound(header.slice(eq + 1, to)) : undefined;
	const limit = to > 0 ? bound(header.slice(to + 1, stepAt > 0 ? stepAt : header.length)) : undefined;
	const step = stepAt > 0 ? literalIndex(header.slice(stepAt + 1)) : 1;
	if (start === undefined || limit === undefined || step === undefined || step === 0) {
		return;
	}
	interface Use { name: string; display: string; arg: readonly VbaToken[]; base: number; removes: boolean }
	const uses: Use[] = [];
	for (const stmt of node.body) {
		if (activity?.isInactive(stmt.span)) {
			continue;
		}
		if (!isLeafStatement(stmt) || (stmt.kind === 'Statement' && stmt.singleLineIfBranches)) {
			return;
		}
		const toks = statementTokensAfterLeadingLabel(source, stmt.span);
		const head = tokenText(toks[0]);
		if (['exit', 'goto', 'gosub', 'resume', 'return', 'end', 'on', 'stop'].includes(head) || jumpTargetLabelDeclaration(source, stmt.span)) {
			return;
		}
		// The counter only read: an operand, a whole collection index, or the
		// whole Remove argument. Assigned, passed or printed, it is not followed.
		for (let i = 0; i < toks.length; i++) {
			if (tokenName(toks[i])?.toLowerCase() !== counter || toks[i - 1]?.rawText === '.') {
				continue;
			}
			const operand = (i > 0 && toks[i - 1].kind === 'operator') || (toks[i + 1]?.kind === 'operator' && !(i === 0 && toks[i + 1].rawText === '='));
			const indexes = toks[i - 1]?.rawText === '(' && toks[i + 1]?.rawText === ')' && states.has(tokenName(toks[i - 2])?.toLowerCase() ?? '');
			const removes = i === 3 && toks.length === 4 && tokenText(toks[2]) === 'remove' && states.has(tokenName(toks[0])?.toLowerCase() ?? '');
			if (!operand && !indexes && !removes) {
				return;
			}
		}
		for (let i = 0; i < toks.length; i++) {
			const lower = tokenName(toks[i])?.toLowerCase();
			if (!lower || toks[i - 1]?.rawText === '.' || !states.has(lower)) {
				continue;
			}
			if (i === 0 && toks[1]?.rawText === '.' && tokenText(toks[2]) === 'remove' && toks.length > 3) {
				uses.push({ name: lower, display: toks[0].rawText, arg: toks.slice(3), base: stmt.span.start, removes: true });
				break;
			}
			const open = toks[i + 1]?.rawText === '(' ? i + 1 : toks[i + 1]?.rawText === '.' && tokenText(toks[i + 2]) === 'item' && toks[i + 3]?.rawText === '(' ? i + 3 : -1;
			if (open < 0) {
				return; // Add, Count after a change, a pass or a Set: not followed
			}
			const close = matchParenFrom(toks, open);
			if (close < 0) {
				return;
			}
			uses.push({ name: lower, display: toks[i].rawText, arg: toks.slice(open + 1, close), base: stmt.span.start, removes: false });
			i = close;
		}
	}
	if (uses.length === 0) {
		return;
	}
	const indexAt = (arg: readonly VbaToken[], value: number): number | undefined => {
		const literal = literalIndex(arg);
		if (literal !== undefined) {
			return literal;
		}
		if (tokenName(arg[0])?.toLowerCase() !== counter) {
			return undefined;
		}
		if (arg.length === 1) {
			return value;
		}
		const offset = arg.length === 3 && (arg[1].rawText === '+' || arg[1].rawText === '-') ? literalIndex([arg[2]]) : undefined;
		return offset === undefined ? undefined : value + (arg[1].rawText === '-' ? -offset : offset);
	};
	if (uses.some((use) => indexAt(use.arg, start) === undefined)) {
		return;
	}
	const counts = new Map([...new Set(uses.map((use) => use.name))].map((name) => [name, states.get(name)!.items.length]));
	let passes = 0;
	for (let value = start; step > 0 ? value <= limit : value >= limit; value += step) {
		if (++passes > MAX_SIMULATED_PASSES) {
			return;
		}
		for (const use of uses) {
			const count = counts.get(use.name)!;
			const index = indexAt(use.arg, value)!;
			if (index >= 1 && index <= count) {
				if (use.removes) {
					counts.set(use.name, count - 1);
				}
				continue;
			}
			if (passes === 1 && literalIndex(use.arg) !== undefined) {
				return; // the walk into the block reports the first pass
			}
			const span = { start: use.base + use.arg[0].start, end: use.base + use.arg[use.arg.length - 1].end };
			const message = count === 0
				? t('vba.direct.collectionStateLoops.countedLoopEmpty', { controlVariable: node.controlVariable, value, display: use.display })
				: count === 1
					? t('vba.direct.collectionStateLoops.countedLoopOutOfRangeOne', { controlVariable: node.controlVariable, value, display: use.display, index })
					: t('vba.direct.collectionStateLoops.countedLoopOutOfRangeMany', { controlVariable: node.controlVariable, value, display: use.display, count, index });
			push('collectionIndexOutOfRange', message, span);
			return;
		}
	}
}

/**
 * `For i = 1 To 3: c.Add i: Next` (issue #350, measured in Excel 16.0): a
 * For loop with literal bounds whose body is plain statements, each either
 * `c.Add item[, key]` or `c.Remove n` on a tracked collection or one that
 * names none, is run pass by pass. A literal key added on a second pass
 * raises 457 there. What the loop leaves, an empty collection after a loop
 * of no pass included, is returned for after it; a key the code builds
 * leaves the keys unknown. Undefined when the loop cannot be followed.
 */
export function simulateFillingLoop(
	source: string,
	node: BodyNode,
	states: ReadonlyMap<string, CollectionContents>,
	push: PushFn,
	activity: ConditionalActivityTracker | undefined,
): Map<string, CollectionContents> | undefined {
	if (node.kind !== 'ForBlock' || !node.controlVariable || states.size === 0) {
		return undefined;
	}
	const counter = node.controlVariable.toLowerCase();
	// The values the loop variable takes, pass by pass: a counted For's, or
	// the elements of a literal Split or Array a For Each steps through.
	const values: Array<number | string> = [];
	if (node.each) {
		const elements = literalElements(node.sourceExpression ?? '');
		if (!elements) {
			return undefined;
		}
		values.push(...elements);
	} else {
		const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
		const eq = header.findIndex((tok) => tok.rawText === '=');
		const to = header.findIndex((tok) => tokenText(tok) === 'to');
		const stepAt = header.findIndex((tok) => tokenText(tok) === 'step');
		const start = eq > 0 && to > eq ? literalIndex(header.slice(eq + 1, to)) : undefined;
		const limit = to > 0 ? literalIndex(header.slice(to + 1, stepAt > 0 ? stepAt : header.length)) : undefined;
		const step = stepAt > 0 ? literalIndex(header.slice(stepAt + 1)) : 1;
		if (start === undefined || limit === undefined || !step) {
			return undefined;
		}
		for (let value = start; step > 0 ? value <= limit : value >= limit; value += step) {
			if (values.length >= MAX_SIMULATED_PASSES) {
				return undefined;
			}
			values.push(value);
		}
	}
	interface Change { name: string; display: string; add?: { key?: string; keyToks?: readonly VbaToken[]; keyBuilt: boolean; keyIsVariable?: boolean }; remove?: number; base: number }
	const changes: Change[] = [];
	for (const stmt of node.body) {
		if (activity?.isInactive(stmt.span)) {
			continue;
		}
		if (!isLeafStatement(stmt) || (stmt.kind === 'Statement' && stmt.singleLineIfBranches) || jumpTargetLabelDeclaration(source, stmt.span)) {
			return undefined;
		}
		const toks = statementTokensAfterLeadingLabel(source, stmt.span);
		if (['exit', 'goto', 'gosub', 'resume', 'return', 'end', 'on', 'stop'].includes(tokenText(toks[0]))) {
			return undefined;
		}
		const name = tokenName(toks[0])?.toLowerCase();
		const mentions = toks.some((tok, k) => states.has(tokenName(tok)?.toLowerCase() ?? '') && toks[k - 1]?.rawText !== '.');
		if (!name || !states.has(name) || toks[1]?.rawText !== '.') {
			if (mentions || toks.some((tok) => tokenName(tok)?.toLowerCase() === counter && tok === toks[0])) {
				return undefined;
			}
			continue;
		}
		const member = tokenText(toks[2]);
		const args = argumentsAfter(toks, 3);
		if (member === 'add' && args.length >= 1 && args.length <= 2 && !args.some((arg) => arg[1]?.rawText === ':=')) {
			const keyToks = args[1];
			const key = keyToks ? literalKey(keyToks) : undefined;
			// `c.Add p, p` in a For Each: the key is the element of the pass.
			const keyIsVariable = node.each && keyToks?.length === 1 && tokenName(keyToks[0])?.toLowerCase() === counter;
			changes.push({ name, display: toks[0].rawText, base: stmt.span.start, add: { key, keyToks, keyBuilt: !keyIsVariable && keyToks !== undefined && keyToks.length > 0 && key === undefined, keyIsVariable } });
			continue;
		}
		const index = member === 'remove' && args.length === 1 ? literalIndex(args[0]) : undefined;
		if (index === undefined) {
			return undefined;
		}
		changes.push({ name, display: toks[0].rawText, base: stmt.span.start, remove: index });
	}
	if (changes.length === 0) {
		return undefined;
	}
	const after = new Map<string, CollectionContents>();
	for (const change of changes) {
		if (!after.has(change.name)) {
			const contents = states.get(change.name)!;
			after.set(change.name, { items: [...contents.items], keysKnown: contents.keysKnown, shapes: [...contents.shapes], held: [...contents.held] });
		}
	}
	let passes = 0;
	for (const value of values) {
		passes++;
		for (const change of changes) {
			const contents = after.get(change.name)!;
			if (change.remove !== undefined) {
				if (change.remove < 1 || change.remove > contents.items.length) {
					return undefined; // the walk into the block reports a first pass
				}
				contents.items.splice(change.remove - 1, 1);
				contents.shapes.splice(change.remove - 1, 1);
				contents.held.splice(change.remove - 1, 1);
				continue;
			}
			const key = change.add!.keyIsVariable ? String(value).toLowerCase() : change.add!.key;
			if (key !== undefined && contents.keysKnown && contents.items.includes(key)) {
				if (passes > 1) {
					const keyToks = change.add!.keyToks!;
					push('collectionKeyInUse', t('vba.diag.collectionState.onThePassOfTheFor', { controlVariable: node.controlVariable, value: typeof value === 'string' ? JSON.stringify(value) : value, display: change.display, token: keyToks[0].rawText }), { start: change.base + keyToks[0].start, end: change.base + keyToks[keyToks.length - 1].end });
				}
				return undefined;
			}
			contents.items.push(key);
			contents.shapes.push(undefined);
			contents.held.push(undefined);
			if (change.add!.keyBuilt) {
				contents.keysKnown = false;
			}
		}
	}
	return after;
}

/** The elements of `Split("a,b", ",")` or `Array("a", "b")` written with literals, as Strings (issue #350). */
function literalElements(expression: string): string[] | undefined {
	const toks = rawExpressionTokens(expression);
	const callee = tokenText(toks[0]);
	if ((callee !== 'split' && callee !== 'array') || toks[1]?.rawText !== '(' || matchParenFrom(toks, 1) !== toks.length - 1) {
		return undefined;
	}
	const args = argumentsAfter(toks, 1);
	if (!args.every((arg) => arg.length === 1 && arg[0].kind === 'stringLiteral')) {
		return undefined;
	}
	const texts = args.map((arg) => stringLiteralValue(arg[0].rawText));
	if (callee === 'array') {
		return texts;
	}
	if (texts.length < 1 || texts.length > 2 || texts[1] === '' || texts[0] === '') {
		return undefined;
	}
	return texts[0].split(texts[1] ?? ' ');
}

/**
 * A loop counter indexing a Collection outside 1 to Count (issue #200,
 * measured in Excel 16.0): `For i = 0 To c.Count - 1` reads c(0) on its
 * first pass, and `For i = 1 To c.Count + 1` reads past the last element on
 * its last. Collections are 1-based; an index outside raises 9, or 5 when
 * the collection is empty. The contents are not tracked into a loop, so the
 * error is 9 only where the loop's own bounds show it runs with an element.
 */
export function checkCollectionLoopCounters(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const locals = collectionLocals(member, activity);
		const collections = new Set(locals.typedCollectionLocals);
		for (const param of member.params) {
			if (!param.isArray && normalizeType(param.asType) === 'collection') {
				collections.add(param.name.toLowerCase());
			}
		}
		if (collections.size === 0) {
			continue;
		}
		for (const [stmt, counters] of loopCountersAt(source, member.body, activity)) {
			const toks = statementTokensAfterLeadingLabel(source, stmt.span);
			for (let i = 0; i + 1 < toks.length; i++) {
				const lower = tokenName(toks[i])?.toLowerCase();
				if (!lower || !collections.has(lower) || toks[i - 1]?.rawText === '.') {
					continue;
				}
				// `c(i)` or `c.Item(i)`
				const open = toks[i + 1].rawText === '(' ? i + 1
					: toks[i + 1].rawText === '.' && tokenText(toks[i + 2]) === 'item' && toks[i + 3]?.rawText === '(' ? i + 3 : -1;
				const close = open < 0 ? -1 : matchParenFrom(toks, open);
				const arg = close === open + 2 ? toks[open + 1] : undefined;
				const counter = arg ? counters.get(tokenName(arg)?.toLowerCase() ?? '') : undefined;
				const message = counter && arg ? collectionCounterMessage(toks[i].rawText, lower, arg.rawText, counter) : undefined;
				if (arg && message) {
					push('collectionIndexOutOfRange', message, { start: stmt.span.start + arg.start, end: stmt.span.start + arg.end });
				}
			}
		}
	}
}

function collectionCounterMessage(name: string, lower: string, counterName: string, counter: LoopCounter): string | undefined {
	const count = (atom: { kind: string; name: string }): boolean => atom.kind === 'count' && atom.name === lower;
	let reached: { pass: 'first' | 'last'; valueText: string } | undefined;
	for (const pass of numericCounterPasses(counter, () => undefined)) {
		if (pass.value < 1) {
			reached = { pass: pass.pass, valueText: String(pass.value) };
			break;
		}
	}
	if (!reached) {
		const passes: Array<['first' | 'last', typeof counter.first | undefined]> = [['first', counter.first], ['last', counter.last]];
		for (const [pass, value] of passes) {
			if (value?.atom && count(value.atom) && value.offset > 0) {
				reached = { pass, valueText: counterText(value) };
				break;
			}
		}
	}
	if (!reached) {
		return undefined;
	}
	const hasElement = runsWithAnElement(counter, count);
	if (reached.pass === 'first') {
		return hasElement
			? t('vba.direct.collectionStateLoops.counterFirstPassError9', { counterName, value: reached.valueText, name })
			: t('vba.direct.collectionStateLoops.counterFirstPassError9Or5', { counterName, value: reached.valueText, name });
	}
	return hasElement
		? t('vba.direct.collectionStateLoops.counterLastPassError9', { counterName, value: reached.valueText, name })
		: t('vba.direct.collectionStateLoops.counterLastPassError9Or5', { counterName, value: reached.valueText, name });
}

/** Whether the loop's bounds show it runs only when the collection has an element: `For i = 0 To c.Count - 1`. */
function runsWithAnElement(counter: LoopCounter, count: (atom: { kind: string; name: string }) => boolean): boolean {
	const [low, high] = counter.step > 0 ? [counter.first, counter.last] : [counter.last, counter.first];
	// The loop runs when low <= Count + offset, so Count >= low - offset.
	return !low?.atom && high?.atom !== undefined && count(high.atom) && low !== undefined && low.offset - high.offset >= 1;
}
