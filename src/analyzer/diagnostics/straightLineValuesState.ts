// Shared types, constants, active walk environment, and token/map helpers for
// straight-line reaching-assignment analysis.

import type { VbaToken } from '../lexer/tokenKinds';
import type { BodyNode, Span } from '../parser/nodes';
import { parseVbaIntegerLiteral } from '../constants/integerConstantExpression';
import { rawExpressionTokens, statementTokens, tokenName } from './walker';

/**
 * The value tokens of each local's reaching assignment, by lowercased name,
 * and of a local array's element by `elementKey`: `a(0) = Null` is under
 * "a(0)".
 */
export type ReachingAssignments = ReadonlyMap<string, readonly VbaToken[]>;

export const NONE: ReachingAssignments = new Map();

/** The end of a statement list no path reaches. */
export const UNREACHED: ReachingAssignments = new Map();

/** The key a local array's element is held under: "a(0)". */
export function elementKey(lower: string, index: number): string {
	return `${lower}(${index})`;
}

/** The marker `without` reads as every element of the array: "a(". */
export function elementsOf(lower: string): string {
	return `${lower}(`;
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
export const WRITING_HEADS: ReadonlySet<string> = new Set(['set', 'redim', 'erase', 'input', 'get', 'line', 'lset', 'rset', 'mid', 'mid$']);

/** VBA functions that only read an argument named whole. */
export const READ_ONLY_INTRINSICS: ReadonlySet<string> = new Set(['lbound', 'ubound', 'isarray', 'len', 'lenb', 'isempty', 'isnull', 'isnumeric', 'typename', 'vartype']);

/** Collection methods that only read their top-level arguments. */
export const COLLECTION_METHODS: ReadonlySet<string> = new Set(['add', 'remove', 'item']);

/** Statement heads that may leave a loop or jump within the procedure. */
export const LEAVING_HEADS: ReadonlySet<string> = new Set(['exit', 'goto', 'gosub', 'resume', 'return', 'on']);

/** What the calls in a statement leave in the names they pass ByRef, by lowercased name. */
export type CallEffects = (toks: readonly VbaToken[]) => ReadonlyMap<string, readonly VbaToken[]>;

export const CALL_EFFECTS = new WeakMap<ReachingAssignments, CallEffects>();

/**
 * Has walks from `start` apply `effects` at each statement (issue #449):
 * `ZeroN n`, where ZeroN sets its ByRef parameter to 0, leaves n 0. A start
 * is one procedure's, so its walks share the effects and the cache.
 */
export function setCallEffects(start: ReachingAssignments, effects: CallEffects): void {
	CALL_EFFECTS.set(start, effects);
}

/** What a procedure's declarations say of its locals, for the guards (issue #691). */
export interface DeclaredFacts {
	/** The declared type, lowercased: "long", "variant", "long()" for an array. */
	type(lower: string): string | undefined;
	/** A fixed one-dimension array's bounds. */
	bounds(lower: string): readonly [number, number] | undefined;
	/** The value of a Const or Enum member of the module: `mB` (issue #691). */
	constant(lower: string): number | undefined;
}

export const DECLARED_FACTS = new WeakMap<ReachingAssignments, DeclaredFacts>();

/** Has walks from `start` know what the declarations say. */
export function setDeclaredFacts(start: ReachingAssignments, facts: DeclaredFacts): void {
	DECLARED_FACTS.set(start, facts);
}

/** What one walk collects: each statement's reaching values, and the statements that never run. */
export interface WalkOut {
	out: Map<BodyNode, ReachingAssignments>;
	dead: Set<BodyNode>;
	/** The one-line If branches a known condition decides against. */
	deadSpans: Span[];
	/** Whether Err.Raise leaves the list: not when the procedure resumes past errors. */
	raiseLeaves: boolean;
	/** How many times a GoTo, GoSub, Resume or On ... GoTo names each label, by key. */
	referenced: ReadonlyMap<string, number>;
}

/** Per-walk synchronous state saved and restored around each procedure walk. */
export interface WalkEnv {
	arrays: ReadonlySet<string>;
	elements: boolean;
	collections: ReadonlySet<string>;
	withCollection: boolean;
	procedures: ReadonlySet<string>;
	callEffects: CallEffects | undefined;
	declared: DeclaredFacts | undefined;
}

export const walkEnv: WalkEnv = {
	arrays: new Set(),
	elements: false,
	collections: new Set(),
	withCollection: false,
	procedures: new Set(),
	callEffects: undefined,
	declared: undefined,
};

export function mentionedNames(toks: readonly VbaToken[]): Set<string> {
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
export function without(map: ReachingAssignments, names: Iterable<string>): ReachingAssignments {
	let next: Map<string, readonly VbaToken[]> | undefined;
	const elements = walkEnv.elements ? [...map.keys()].filter((key) => key.endsWith(')')) : [];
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

/** The state less every object the walk knows that the span names: a block may have added to it or set it. */
export function withoutMentionedObjects(state: ReachingAssignments, source: string, span: Span): ReachingAssignments {
	const known = [...state].filter(([, value]) => value === OBJECT_NOTHING || value === EMPTY_COLLECTION);
	if (known.length === 0) {
		return state;
	}
	const named = mentionedNames(statementTokens(source, span));
	return without(state, known.map(([lower]) => lower).filter((lower) => named.has(lower)));
}

export function signedInteger(toks: readonly VbaToken[]): number | undefined {
	const negative = toks.length === 2 && toks[0].rawText === '-';
	const literal = toks[negative ? 1 : 0];
	if (toks.length !== (negative ? 2 : 1) || literal.kind !== 'integerLiteral') {
		return undefined;
	}
	const value = parseVbaIntegerLiteral(literal.rawText);
	return value === undefined ? undefined : negative ? -value : value;
}

/** A value's tokens as one number or string literal, a sign allowed. */
export function literalOf(value: readonly VbaToken[] | undefined): number | string | undefined {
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
