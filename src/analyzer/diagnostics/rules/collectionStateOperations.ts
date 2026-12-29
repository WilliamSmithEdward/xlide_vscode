// Collection state operations: tracked contents, statement mutations, and
// Add/Remove/Item validation helpers (issue #121).

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import type { IntegerConstantLookup } from '../../constants/integerConstantExpression';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { ProcedureNode, Span } from '../../parser/nodes';
import type { PushFn } from '../analysisContext';
import { normalizeType, stringLiteralValue } from '../typeInference';
import {
	forEachVariableGroup,
	matchParenFrom,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { arrayValueShape, shapeSubscriptViolation, type FixedArrayBound } from './arrays';
import { t } from '../../i18n';

export interface CollectionContents {
	/** Keys in element order; undefined for an element added without a key. */
	items: (string | undefined)[];
	/** False once an Add named a key the rule could not read, or ordered by Before/After. */
	keysKnown: boolean;
	/** The bounds of the array each element holds, where an Add gave it `Array(...)`; aligned with items. */
	shapes: (FixedArrayBound | undefined)[];
	/**
	 * What each element is, where an Add gave it a tracked Collection, which
	 * the element then shares, or a number literal (issue #452); aligned with
	 * items.
	 */
	held: Held[];
	/** Set once a name for this collection stopped being followed: it may have changed unseen. */
	stale?: boolean;
}

export type Held = CollectionContents | 'number' | 'string' | undefined;

export function emptyContents(): CollectionContents {
	return { items: [], keysKnown: true, shapes: [], held: [] };
}

/** What `c(1)`, `c("k")` or `c.Item(1)`, the whole of a value, reads from a tracked collection. */
export function heldItemRead(value: readonly VbaToken[], states: ReadonlyMap<string, CollectionContents>): { held: Held } | undefined {
	const toks = value.filter((tok) => tok.kind !== 'comment');
	const contents = states.get(tokenName(toks[0])?.toLowerCase() ?? '');
	const open = toks[1]?.rawText === '(' ? 1 : toks[1]?.rawText === '.' && tokenText(toks[2]) === 'item' && toks[3]?.rawText === '(' ? 3 : -1;
	if (!contents || contents.stale || open < 0 || matchParenFrom(toks, open) !== toks.length - 1) {
		return undefined;
	}
	const arg = toks.slice(open + 1, toks.length - 1);
	const key = literalKeyText(arg);
	const index = literalIndex(arg) ?? (key !== undefined && contents.keysKnown && contents.items.includes(key) ? contents.items.indexOf(key) + 1 : undefined);
	return index !== undefined && index >= 1 && index <= contents.held.length ? { held: contents.held[index - 1] } : undefined;
}

/** Stops following a name and any aliases sharing its contents; what it named may now change unseen. */
export function forgetCollection(states: Map<string, CollectionContents>, lower: string): void {
	const contents = states.get(lower);
	if (contents) {
		contents.stale = true;
		for (const [alias, held] of states) {
			if (held === contents) {
				states.delete(alias);
			}
		}
	}
	states.delete(lower);
}

/** A copy of the states in which two names that shared one collection still do. */
export function cloneStates(states: ReadonlyMap<string, CollectionContents>): Map<string, CollectionContents> {
	const copies = new Map<CollectionContents, CollectionContents>();
	// An element that is a collection is copied once, as the name sharing it is.
	const copyOf = (contents: CollectionContents): CollectionContents => {
		let copy = copies.get(contents);
		if (!copy) {
			copy = { items: [...contents.items], keysKnown: contents.keysKnown, shapes: [...contents.shapes], held: [], ...(contents.stale ? { stale: true } : {}) };
			copies.set(contents, copy);
			copy.held = contents.held.map((held) => (typeof held === 'object' ? copyOf(held) : held));
		}
		return copy;
	};
	const out = new Map<string, CollectionContents>();
	for (const [lower, contents] of states) {
		out.set(lower, copyOf(contents));
	}
	return out;
}

export function collectionLocals(
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
	staticProcedure = false,
): { newLocals: Set<string>; plainLocals: Set<string>; variantLocals: Set<string>; typedCollectionLocals: Set<string> } {
	const newLocals = new Set<string>();
	const plainLocals = new Set<string>();
	const variantLocals = new Set<string>();
	const typedCollectionLocals = new Set<string>();
	forEachVariableGroup(proc.body, (group) => {
		if (group.isConst || group.modifier.toLowerCase() === 'static' || staticProcedure) {
			return;
		}
		for (const decl of group.declarations) {
			const type = normalizeType(decl.asType);
			if (!decl.isArray && (type === undefined || type === 'variant') && !/[%&^!#@$]$/.test(decl.name)) {
				variantLocals.add(decl.name.toLowerCase());
			}
			// An Object is followed from `Set o = New Collection` on, as a
			// Collection is: `o(1)` on it empty raises 5 (issue #415).
			if (decl.isArray || (type !== 'collection' && !(type === 'object' && !decl.isNew))) {
				continue;
			}
			const lower = decl.name.toLowerCase();
			(decl.isNew ? newLocals : plainLocals).add(lower);
			if (type === 'collection') {
				typedCollectionLocals.add(lower);
			}
		}
	}, activity);
	return { newLocals, plainLocals, variantLocals, typedCollectionLocals };
}

/** Drops every tracked collection a statement names anywhere. */
export function forgetMentioned(source: string, span: Span, states: Map<string, CollectionContents>): void {
	for (const tok of statementTokensAfterLeadingLabel(source, span)) {
		const lower = tokenName(tok)?.toLowerCase();
		if (lower && states.has(lower)) {
			forgetCollection(states, lower);
		}
	}
}

export type IndexOf = (arg: readonly VbaToken[]) => number | undefined;

export function checkStatement(
	base: Span,
	toks: readonly VbaToken[],
	states: Map<string, CollectionContents>,
	push: PushFn,
	isEmpty: (lower: string) => boolean,
	indexOf: IndexOf = literalIndex,
	optionBase = 0,
	lookup?: IntegerConstantLookup,
	scalarLocal: (lower: string) => boolean = () => false,
	keyOf: KeyOf = literalKeyText,
): void {
	const at = (from: number, to: number): Span => ({ start: base.start + toks[from].start, end: base.start + toks[to].end });
	// First pass: reads and the recognised forms, in source order. A mention
	// in any other shape ends tracking of that variable after this statement.
	const toForget = new Set<string>();
	const mutations: Array<() => void> = [];
	let i = 0;
	if (tokenText(toks[0]) === 'call') {
		i = 1;
	}
	const first = i;
	// `c.Add inner`: the element shares inner, which the Add leaves as it is.
	const heldOf = (item: readonly VbaToken[]): Held => {
		const named = item.length === 1 ? tokenName(item[0])?.toLowerCase() : undefined;
		const contents = named ? states.get(named) : undefined;
		if (contents) {
			return contents;
		}
		// `c.Add New Collection`: an empty Collection no name holds (issue #306).
		if (item.length === 2 && tokenText(item[0]) === 'new' && tokenText(item[1]) === 'collection') {
			return emptyContents();
		}
		return literalIndex(item) !== undefined || (item.length === 1 && item[0].kind === 'floatLiteral') ? 'number' : item.length === 1 && item[0].kind === 'stringLiteral' ? 'string' : undefined;
	};
	const addsWhole = states.has(tokenName(toks[first])?.toLowerCase() ?? '') && toks[first + 1]?.rawText === '.' && tokenText(toks[first + 2]) === 'add'
		? argumentsAfter(toks, first + 3)[0] : undefined;
	const addedName = addsWhole?.length === 1 && tokenName(addsWhole[0]) ? addsWhole[0] : undefined;
	const item = { base, toks, push, indexOf, mutations, isEmpty, optionBase, heldOf, scalarLocal, first };
	for (; i < toks.length; i++) {
		const lower = tokenName(toks[i])?.toLowerCase();
		if (!lower || !states.has(lower) || toks[i - 1]?.rawText === '.' || toks[i] === addedName) {
			continue;
		}
		const state = states.get(lower)!;
		const next = toks[i + 1];
		// `c(index)` or `c("key")`
		if (next?.rawText === '(') {
			const close = matchParenFrom(toks, i + 1);
			if (close > i + 2 && checkRead(lower, state, toks.slice(i + 2, close), at(i + 2, close - 1), push, indexOf, keyOf)) {
				checkItemArray(base, toks, toks[i].rawText, state, toks.slice(i + 2, close), close, push, indexOf, lookup);
				useHeldItem(item, i, toks[i].rawText, state, toks.slice(i + 2, close), close);
				continue;
			}
			toForget.add(lower);
			continue;
		}
		if (next?.rawText !== '.') {
			toForget.add(lower);
			continue;
		}
		const memberName = tokenText(toks[i + 2]);
		if (memberName === 'count') {
			continue;
		}
		if (memberName === 'item') {
			const itemClose = toks[i + 3]?.rawText === '(' ? matchParenFrom(toks, i + 3) : -1;
			if (itemClose > i + 4 && checkRead(lower, state, toks.slice(i + 4, itemClose), at(i + 4, itemClose - 1), push, indexOf, keyOf)) {
				checkItemArray(base, toks, toks[i].rawText, state, toks.slice(i + 4, itemClose), itemClose, push, indexOf, lookup);
				useHeldItem(item, i, `${toks[i].rawText}.Item`, state, toks.slice(i + 4, itemClose), itemClose);
				continue;
			}
			toForget.add(lower);
			continue;
		}
		if ((memberName === 'add' || memberName === 'remove') && i === (tokenText(toks[0]) === 'call' ? 1 : 0)) {
			const args = argumentsAfter(toks, i + 3);
			if (memberName === 'add') {
				mutations.push(() => add(lower, state, args, base, push, isEmpty, indexOf, optionBase, heldOf));
			} else if (args.length === 1) {
				mutations.push(() => remove(lower, state, args[0], base, push, indexOf));
			} else {
				toForget.add(lower);
			}
			continue;
		}
		toForget.add(lower);
	}
	for (const mutation of mutations) {
		mutation();
	}
	for (const lower of toForget) {
		forgetCollection(states, lower);
	}
}

interface ItemContext {
	base: Span;
	toks: readonly VbaToken[];
	push: PushFn;
	indexOf: IndexOf;
	mutations: Array<() => void>;
	isEmpty: (lower: string) => boolean;
	optionBase: number;
	heldOf: (item: readonly VbaToken[]) => Held;
	scalarLocal: (lower: string) => boolean;
	/** The statement's first token after a Call. */
	first: number;
}

/**
 * What follows `c(k)` where element k is a Collection the code added, or a
 * number (issue #452, measured in Excel 16.0): an index or key into the
 * inner Collection, and its Add and Remove, are judged against what it
 * holds; a number indexed raises 13 and a member of one 424; a Collection
 * Let into a typed local raises 450, its default member Item needing an
 * index. Any other use of an inner Collection may change it unseen.
 */
function useHeldItem(ctx: ItemContext, nameAt: number, display: string, state: CollectionContents, arg: readonly VbaToken[], close: number): void {
	const { toks, base } = ctx;
	const key = literalKey(arg);
	const index = ctx.indexOf(arg) ?? (key !== undefined && state.keysKnown && state.items.includes(key) ? state.items.indexOf(key) + 1 : undefined);
	const held = index !== undefined && index >= 1 ? state.held[index - 1] : undefined;
	if (held === undefined || (typeof held === 'object' && held.stale)) {
		return;
	}
	const shown = `${display}(${arg.map((tok) => tok.rawText).join('')})`;
	const spanOf = (from: number, to: number): Span => ({ start: base.start + toks[from].start, end: base.start + toks[to].end });
	const after = toks[close + 1]?.rawText;
	const member = after === '.' ? tokenText(toks[close + 2]) : undefined;
	// `Set c(1) = o`: Item has no Property Set, so the Set reaches what the
	// item holds: 424 on a value, 438 on an object (issue #306, measured in
	// Excel 16.0).
	if (tokenText(toks[0]) === 'set' && nameAt === 1 && after === '=') {
		if (held === 'number' || held === 'string') {
			ctx.push(
				'variantValueMisuse',
				held === 'number'
					? t('vba.direct.collectionStateOperations.setItemNumber', { shown })
					: t('vba.direct.collectionStateOperations.setItemString', { shown }),
				spanOf(nameAt, close),
			);
		} else {
			ctx.push('runtimeMemberNotFound', t('vba.direct.collectionStateOperations.setItemObject', { shown }), spanOf(nameAt, close));
		}
		return;
	}
	if (held === 'number' || held === 'string') {
		// `c(1) = 5`: a Let into the item, which only an object's default
		// member could take (issue #305, measured in Excel 16.0).
		if (after === '=' && nameAt === ctx.first) {
			ctx.push(
				'variantValueMisuse',
				held === 'number'
					? t('vba.direct.collectionStateOperations.letItemNumber', { shown })
					: t('vba.direct.collectionStateOperations.letItemString', { shown }),
				spanOf(nameAt, close),
			);
		} else if (after === '(') {
			ctx.push(
				'variantValueMisuse',
				held === 'number'
					? t('vba.direct.collectionStateOperations.indexItemNumber', { shown })
					: t('vba.direct.collectionStateOperations.indexItemString', { shown }),
				spanOf(nameAt, matchParenFrom(toks, close + 1)),
			);
		} else if (member) {
			ctx.push(
				'variantValueMisuse',
				held === 'number'
					? t('vba.direct.collectionStateOperations.memberOnItemNumber', { shown, member: toks[close + 2].rawText })
					: t('vba.direct.collectionStateOperations.memberOnItemString', { shown, member: toks[close + 2].rawText }),
				spanOf(nameAt, close + 2),
			);
		}
		return;
	}
	if (after === '(' || (member === 'item' && toks[close + 3]?.rawText === '(')) {
		const open = after === '(' ? close + 1 : close + 3;
		const innerClose = matchParenFrom(toks, open);
		if (innerClose > open + 1) {
			checkRead(shown, held, toks.slice(open + 1, innerClose), spanOf(open + 1, innerClose - 1), ctx.push, ctx.indexOf);
		}
		return;
	}
	if (member === 'count') {
		return;
	}
	if ((member === 'add' || member === 'remove') && nameAt === ctx.first) {
		const args = argumentsAfter(toks, close + 3);
		if (member === 'add') {
			ctx.mutations.push(() => add(shown, held, args, base, ctx.push, ctx.isEmpty, ctx.indexOf, ctx.optionBase, ctx.heldOf));
		} else if (args.length === 1) {
			ctx.mutations.push(() => remove(shown, held, args[0], base, ctx.push, ctx.indexOf));
		} else {
			held.stale = true;
		}
		return;
	}
	if (member !== undefined) {
		held.stale = true;
		return;
	}
	// `v = c(1)` with v a Long or a Variant.
	const target = tokenName(toks[ctx.first])?.toLowerCase();
	if (target && toks[ctx.first + 1]?.rawText === '=' && nameAt === ctx.first + 2 && close === toks.length - 1 && ctx.scalarLocal(target)) {
		ctx.push('objectDefaultValue', t('vba.direct.collectionStateOperations.collectionItemNeedsIndexForTarget', { shown, target: toks[ctx.first].rawText }), spanOf(nameAt, close));
	}
}

/** `c(1)(5)`: the parentheses after an item read, against the array the item holds. */
function checkItemArray(
	base: Span,
	toks: readonly VbaToken[],
	name: string,
	state: CollectionContents,
	arg: readonly VbaToken[],
	close: number,
	push: PushFn,
	indexOf: IndexOf,
	lookup: IntegerConstantLookup | undefined,
): void {
	const index = toks[close + 1]?.rawText === '(' ? indexOf(arg) : undefined;
	const shape = index === undefined ? undefined : state.shapes[index - 1];
	const hit = shape && shapeSubscriptViolation(base, toks, { ...shape, name: `${name}(${index})` }, close + 1, lookup);
	if (hit) {
		push(hit.rule ?? 'arraySubscriptOutOfBounds', hit.message, hit.span);
	}
}

/** The argument groups of a statement-form or parenthesised member call starting at `from`. */
export function argumentsAfter(toks: readonly VbaToken[], from: number): VbaToken[][] {
	let body = toks.slice(from);
	if (body[0]?.rawText === '(' && matchParenFrom(toks, from) === toks.length - 1) {
		body = body.slice(1, -1);
	}
	const out: VbaToken[][] = [];
	let current: VbaToken[] = [];
	let depth = 0;
	for (const tok of body) {
		if (tok.rawText === '(') {
			depth++;
		} else if (tok.rawText === ')') {
			depth--;
		}
		if (tok.rawText === ',' && depth === 0) {
			out.push(current);
			current = [];
			continue;
		}
		current.push(tok);
	}
	if (current.length > 0 || out.length > 0) {
		out.push(current);
	}
	return out;
}

export function literalKey(arg: readonly VbaToken[]): string | undefined {
	return arg.length === 1 && arg[0].kind === 'stringLiteral' ? stringLiteralValue(arg[0].rawText).toLowerCase() : undefined;
}

/** The whole-number value of a literal argument, optionally negated. */
export function literalIndex(arg: readonly VbaToken[]): number | undefined {
	if (arg.length === 1 && arg[0].kind === 'integerLiteral') {
		return parseVbaIntegerLiteral(arg[0].rawText);
	}
	if (arg.length === 2 && arg[0].rawText === '-' && arg[1].kind === 'integerLiteral') {
		const value = parseVbaIntegerLiteral(arg[1].rawText);
		return value === undefined ? undefined : -value;
	}
	return undefined;
}

/** Judges `c(arg)` or `c.Item(arg)`; false when the argument is not a literal the rule reads. */
function checkRead(name: string, state: CollectionContents, arg: readonly VbaToken[], span: Span, push: PushFn, indexOf: IndexOf, keyOf: KeyOf = literalKeyText): boolean {
	const index = indexOf(arg);
	if (index !== undefined) {
		reportIndex(name, state, index, span, push);
		return true;
	}
	const key = keyOf(arg);
	if (key !== undefined) {
		reportKey(name, state, key, span, push);
		return true;
	}
	return false;
}

/** The key an argument names: a string literal, or a String local known to hold one (issue #346). */
export type KeyOf = (arg: readonly VbaToken[]) => string | undefined;

export function literalKeyText(arg: readonly VbaToken[]): string | undefined {
	return arg.length === 1 && arg[0].kind === 'stringLiteral' ? stringLiteralValue(arg[0].rawText) : undefined;
}

function reportIndex(name: string, state: CollectionContents, index: number, span: Span, push: PushFn): void {
	if (state.items.length === 0) {
		push('collectionIndexOutOfRange', t('vba.diag.collectionState.holdsNothingHereSoNoIndex', { name }), span);
		return;
	}
	if (index < 1 || index > state.items.length) {
		push(
			'collectionIndexOutOfRange',
			state.items.length === 1
				? t('vba.diag.collectionState.holdsElementHereIndexed1ToSingle', { name, index })
				: t('vba.diag.collectionState.holdsElementHereIndexed1To', { name, count: state.items.length, index }),
			span,
		);
	}
}

function reportKey(name: string, state: CollectionContents, key: string, span: Span, push: PushFn): boolean {
	if (state.items.length === 0) {
		push('collectionKeyNotFound', t('vba.diag.collectionState.holdsNothingHereSoNoKey', { name }), span);
		return true;
	}
	if (state.keysKnown && !state.items.includes(key.toLowerCase())) {
		push('collectionKeyNotFound', t('vba.diag.collectionState.noElementOfWasAddedWith', { name, key }), span);
		return true;
	}
	return false;
}

const ADD_PARAMETERS = ['item', 'key', 'before', 'after'];

/** Add's arguments by parameter, positional or named; undefined when a name is unknown. */
function addArguments(args: readonly VbaToken[][]): Map<string, VbaToken[]> | undefined {
	const out = new Map<string, VbaToken[]>();
	for (let k = 0; k < args.length; k++) {
		const arg = args[k];
		if (arg[1]?.rawText === ':=') {
			const param = tokenText(arg[0]);
			if (!ADD_PARAMETERS.includes(param)) {
				return undefined;
			}
			out.set(param, arg.slice(2));
		} else if (arg.length > 0 && k < ADD_PARAMETERS.length) {
			out.set(ADD_PARAMETERS[k], arg);
		}
	}
	return out;
}

/**
 * What Add refuses before it adds (issue #219, measured in Excel 16.0): a key
 * that is a number or True rather than a string raises 13; Before and After
 * together raise 5; either one on an empty collection raises 5; and an index
 * outside 1 to Count raises 9 (Before:=0, After:=2 with one element).
 */
function addRefusal(name: string, state: CollectionContents, byName: ReadonlyMap<string, VbaToken[]>, base: Span, isEmpty: (lower: string) => boolean, indexOf: IndexOf): { rule: 'collectionAddArgument' | 'collectionIndexOutOfRange'; message: string; span: Span } | undefined {
	const spanOf = (arg: readonly VbaToken[]): Span => ({ start: base.start + arg[0].start, end: base.start + arg[arg.length - 1].end });
	const key = byName.get('key');
	const keyLiteral = key ? key.filter((t) => t.kind !== 'comment') : [];
	const nonString = keyLiteral.length > 0 && (literalIndex(keyLiteral) !== undefined
		|| (keyLiteral.length === 1 && keyLiteral[0].kind === 'floatLiteral')
		|| (keyLiteral.length === 1 && (tokenText(keyLiteral[0]) === 'true' || tokenText(keyLiteral[0]) === 'false')));
	const emptyKey = keyLiteral.length === 1 && isEmpty(tokenName(keyLiteral[0])?.toLowerCase() ?? '');
	if (emptyKey) {
		return { rule: 'collectionAddArgument', message: t('vba.diag.collectionState.theKeyOfAddIsWhich', { name, token: keyLiteral[0].rawText }), span: spanOf(keyLiteral) };
	}
	if (nonString) {
		return { rule: 'collectionAddArgument', message: t('vba.diag.collectionState.theKeyOfAddIsNot', { name, list: keyLiteral.map((t) => t.rawText).join('') }), span: spanOf(keyLiteral) };
	}
	// `k = 5` then `c.Add 1, k`: a local known to hold a number (issue #349).
	const heldNumber = keyLiteral.length === 1 && tokenName(keyLiteral[0]) ? indexOf(keyLiteral) : undefined;
	if (heldNumber !== undefined) {
		return { rule: 'collectionAddArgument', message: t('vba.diag.collectionState.theKeyOfAddIsWhich2', { name, token: keyLiteral[0].rawText, heldNumber }), span: spanOf(keyLiteral) };
	}
	const before = byName.get('before');
	const after = byName.get('after');
	if (before && after) {
		return { rule: 'collectionAddArgument', message: t('vba.diag.collectionState.addIsGivenBothBeforeAnd', { name }), span: spanOf(after) };
	}
	const position = before ?? after;
	if (!position) {
		return undefined;
	}
	if (state.items.length === 0) {
		return { rule: 'collectionIndexOutOfRange', message: t('vba.diag.collectionState.holdsNothingHereSoNamesNo', { name, arg: before ? 'Before' : 'After' }), span: spanOf(position) };
	}
	// `c.Add 2, "b", "zz"`: Before names a key no element has (issue #349).
	const positionKey = literalKey(position);
	if (positionKey !== undefined && state.keysKnown && !state.items.includes(positionKey)) {
		return { rule: 'collectionAddArgument', message: t('vba.diag.collectionState.noElementOfWasAddedWith2', { name, token: position[0].rawText, arg: before ? 'Before' : 'After' }), span: spanOf(position) };
	}
	const index = indexOf(position);
	if (index !== undefined && (index < 1 || index > state.items.length)) {
		return {
			rule: 'collectionIndexOutOfRange',
			message: state.items.length === 1
				? t('vba.diag.collectionState.holdsElementHereIndexed1To2Single', { name, arg: before ? 'Before' : 'After', index })
				: t('vba.diag.collectionState.holdsElementHereIndexed1To2', { name, count: state.items.length, arg: before ? 'Before' : 'After', index }),
			span: spanOf(position),
		};
	}
	return undefined;
}

function add(name: string, state: CollectionContents, rawArgs: VbaToken[][], base: Span, push: PushFn, isEmpty: (lower: string) => boolean, indexOf: IndexOf, optionBase: number, heldOf: (item: readonly VbaToken[]) => Held = () => undefined): void {
	const byName = addArguments(rawArgs);
	if (!byName) {
		state.items.push(undefined);
		state.shapes.push(undefined);
		state.held.push(undefined);
		state.keysKnown = false;
		return;
	}
	const refusal = addRefusal(name, state, byName, base, isEmpty, indexOf);
	if (refusal) {
		push(refusal.rule, refusal.message, refusal.span);
		return;
	}
	const args = [byName.get('item') ?? [], byName.get('key') ?? [], byName.get('before') ?? [], byName.get('after') ?? []];
	const keyArg = args[1];
	const key = keyArg && keyArg.length > 0 ? literalKey(keyArg) : undefined;
	if (keyArg && keyArg.length > 0 && key === undefined) {
		state.keysKnown = false;
	}
	if (key !== undefined && state.keysKnown && state.items.includes(key)) {
		push('collectionKeyInUse', t('vba.diag.collectionState.alreadyHasAnElementWithThe', { name, arg: stringLiteralValue(keyArg[0].rawText) }), { start: base.start + keyArg[0].start, end: base.start + keyArg[keyArg.length - 1].end });
		return;
	}
	if (args.length > 2 && args.slice(2).some((arg) => arg.length > 0)) {
		// Before or After: the position is not followed, the count is.
		state.items.push(key);
		state.keysKnown = false;
		state.shapes = state.items.map(() => undefined);
		state.held = state.items.map(() => undefined);
		return;
	}
	state.items.push(key);
	state.shapes.push(args[0].length > 0 ? arrayValueShape(args[0], name, optionBase) : undefined);
	state.held.push(heldOf(args[0]));
}

function remove(name: string, state: CollectionContents, arg: VbaToken[], base: Span, push: PushFn, indexOf: IndexOf): void {
	const span = { start: base.start + arg[0].start, end: base.start + arg[arg.length - 1].end };
	const index = indexOf(arg);
	if (index !== undefined) {
		if (state.items.length === 0 || index < 1 || index > state.items.length) {
			reportIndex(name, state, index, span, push);
			return;
		}
		state.items.splice(index - 1, 1);
		state.shapes.splice(index - 1, 1);
		state.held.splice(index - 1, 1);
		return;
	}
	const key = literalKey(arg);
	if (key === undefined) {
		// A variable index or key: one element fewer, which one unknown.
		state.items.pop();
		state.keysKnown = false;
		state.shapes = state.items.map(() => undefined);
		state.held = state.items.map(() => undefined);
		return;
	}
	if (reportKey(name, state, stringLiteralValue(arg[0].rawText), span, push)) {
		return;
	}
	const position = state.items.indexOf(key);
	if (position >= 0) {
		state.items.splice(position, 1);
		state.shapes.splice(position, 1);
		state.held.splice(position, 1);
	} else {
		state.items.pop();
		state.keysKnown = false;
		state.shapes = state.items.map(() => undefined);
		state.held = state.items.map(() => undefined);
	}
}
