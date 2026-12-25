// Small token utilities shared across analyzer features so statement-level
// token handling (comment/newline filtering, identifier extraction, leading
// line numbers, paren matching) cannot drift between surfaces.

import type { VbaToken } from './tokenKinds';
import { tokenize, tokenizeCached } from './tokenize';
import type { Span } from '../parser/nodes';

// \p{L}/\p{M}: VBA identifiers may use any locale letter, and a combining mark
// continues a name. The ASCII-only form made `Dim g As Прибор` resolve to no
// type at all, so that receiver offered no members - not even its ASCII ones.
export const IDENT_RE = /^[\p{L}_][\p{L}\p{M}\p{N}_]*$/u;

/** The identifier-shaped words inside arbitrary text, in order, as written. */
export function identifiersIn(text: string): string[] {
	return text.match(/[\p{L}_][\p{L}\p{M}\p{N}_]*/gu) ?? [];
}

/** The same words lower-cased, the way VBA compares names. */
export function identifierWords(text: string): string[] {
	return identifiersIn(text).map((word) => word.toLowerCase());
}

/** A token's span, relative to its statement, made absolute against `base`. */
export function absoluteSpan(base: Span, token: VbaToken): Span {
	return { start: base.start + token.start, end: base.start + token.end };
}

/** First token whose inclusive end reaches offset, or tokens.length.
 * Lexer token spans are ordered; callers choose their own boundary policy. */
export function firstTokenEndingAtOrAfter(tokens: readonly VbaToken[], offset: number): number {
	let lo = 0, hi = tokens.length;
	while (lo < hi) {
		const mid = lo + Math.floor((hi - lo) / 2);
		if (tokens[mid].end < offset) { lo = mid + 1; }
		else { hi = mid; }
	}
	return lo;
}

/** Whether `token` is a type character glued to the name before it: the `$` of `total$`. */
export function isTypeSuffixOf(token: VbaToken | undefined, name: VbaToken | undefined): boolean {
	return Boolean(token && name && /^[$%&!#@^]$/.test(token.rawText) && name.end === token.start && isIdentLike(name));
}

export function isIdentLike(token: VbaToken): boolean {
	return (
		(token.kind === 'identifier' || token.kind === 'keyword') &&
		IDENT_RE.test(token.rawText)
	);
}

/**
 * Significant tokens of a source span, excluding comments and newlines.
 *
 * Re-lexes the slice on every call. Use this only for one-off or derived
 * strings (where {@link statementTokensCached} would thrash its by-source
 * cache); every surface walking a module's own statements should use the
 * cached variant instead.
 */
export function statementTokens(
	source: string,
	span: { start: number; end: number },
): VbaToken[] {
	return tokenize(source.slice(span.start, span.end)).filter(
		(t) => t.kind !== 'comment' && t.kind !== 'newline',
	);
}

// Statement-token cache (audit #5, hoisted here from the diagnostics engine
// so every surface shares one implementation): independent consumers
// re-tokenized the same statement 25-40 times per pass. Tokens are cached
// per source string (value identity, bounded LRU of 2) and per
// statement span, so one pass lexes each statement once. Callers must not
// mutate the returned arrays or their tokens.
const STATEMENT_TOKEN_CACHE_MAX = 2;
const statementTokenCache: { src: string; byStart: Map<number, Map<number, VbaToken[]>> }[] = [];

/** Significant tokens of a statement span, excluding comments and newlines (memoized per pass). */
export function statementTokensCached(
	source: string,
	span: { start: number; end: number },
): VbaToken[] {
	let entry: { src: string; byStart: Map<number, Map<number, VbaToken[]>> } | undefined;
	for (let i = 0; i < statementTokenCache.length; i += 1) {
		if (statementTokenCache[i].src === source) {
			entry = statementTokenCache[i];
			// Adopt the caller's instance. A host that re-materialises module text
			// per call - a worker boundary, a pipe, a re-read - hands over a NEW
			// string with the same content, so every lookup compared a megabyte of
			// characters and this pass, asked hundreds of thousands of times, went
			// quadratic in module size. Adopting makes the first lookup of a pass
			// pay one comparison and every lookup after it settle on the pointer.
			entry.src = source;
			if (i > 0) {
				statementTokenCache.splice(i, 1);
				statementTokenCache.unshift(entry);
			}
			break;
		}
	}
	if (!entry) {
		entry = { src: source, byStart: unchangedStatementPrefix(source) };
		statementTokenCache.unshift(entry);
		if (statementTokenCache.length > STATEMENT_TOKEN_CACHE_MAX) {
			statementTokenCache.pop();
		}
	}
	// Two number-keyed levels instead of a `${start}:${end}` string key: a
	// full pass looks statements up hundreds of thousands of times, and the
	// per-call key allocation plus string hashing was the analysis pass's
	// single largest profile frame. Integer keys also cannot lose precision
	// the way the ancient `start * 2^32 + end` numeric scheme did.
	let byEnd = entry.byStart.get(span.start);
	if (!byEnd) {
		byEnd = new Map();
		entry.byStart.set(span.start, byEnd);
	}
	let toks = byEnd.get(span.end);
	if (!toks) {
		toks = deriveStatementTokens(source, span) ?? statementTokens(source, span);
		byEnd.set(span.end, toks);
	}
	return toks;
}

// Copy only the span maps, borrowing immutable token arrays wholly before the
// changed physical line. Do not retain previous entries: that would turn a
// bounded cache into a chain holding every typed source snapshot alive.
function unchangedStatementPrefix(source: string): Map<number, Map<number, VbaToken[]>> {
	const byStart = new Map<number, Map<number, VbaToken[]>>();
	if (source.length < 4096) { return byStart; }
	const previous = statementTokenCache.find(entry => Math.abs(entry.src.length - source.length) <= 128);
	if (!previous) { return byStart; }
	const limit = Math.min(previous.src.length, source.length);
	let common = 0;
	while (common < limit && previous.src.charCodeAt(common) === source.charCodeAt(common)) { common++; }
	if (common < 4096) { return byStart; }
	const boundary = Math.max(source.lastIndexOf('\n', common - 1), source.lastIndexOf('\r', common - 1)) + 1;
	for (const [start, oldEnds] of previous.byStart) {
		if (!Number.isFinite(start) || start < 0 || start >= boundary) { continue; }
		const ends = new Map<number, VbaToken[]>();
		for (const [end, tokens] of oldEnds) {
			if (end >= start && end <= boundary) { ends.set(end, tokens); }
		}
		if (ends.size > 0) { byStart.set(start, ends); }
	}
	return byStart;
}

/**
 * Derives a statement's span-relative significant tokens from the module's
 * shared token stream instead of re-lexing the statement's text. The whole
 * module is already tokenized once (tokenizeCached); re-running the lexer per
 * statement was the analysis pass's largest remaining cost on big modules.
 * Statement spans start at statement boundaries, which are line-start lexer
 * contexts in both the module stream and an isolated slice, so the token
 * streams agree; if a module token ever straddles the span boundary (which a
 * well-formed statement span never produces), we return undefined and the
 * caller falls back to lexing the slice.
 */
function deriveStatementTokens(
	source: string,
	span: { start: number; end: number },
): VbaToken[] | undefined {
	const all = tokenizeCached(source);
	// Binary search: first token ending after the span starts.
	let lo = 0;
	let hi = all.length - 1;
	let first = all.length;
	while (lo <= hi) {
		const mid = (lo + hi) >> 1;
		if (all[mid].end > span.start) {
			first = mid;
			hi = mid - 1;
		} else {
			lo = mid + 1;
		}
	}
	const out: VbaToken[] = [];
	for (let i = first; i < all.length; i += 1) {
		const tok = all[i];
		if (tok.start >= span.end) {
			break;
		}
		if (tok.start < span.start || tok.end > span.end) {
			return undefined;
		}
		if (tok.kind === 'comment' || tok.kind === 'newline') {
			continue;
		}
		out.push({ ...tok, start: tok.start - span.start, end: tok.end - span.start });
	}
	return out;
}

/** Lower bound in a source-ordered token stream; returns length past the last token. */
export function firstTokenAtOrAfter(tokens: readonly Pick<VbaToken, 'start'>[], offset: number): number {
	let lo = 0;
	let hi = tokens.length;
	while (lo < hi) {
		const mid = lo + Math.floor((hi - lo) / 2);
		if (tokens[mid].start < offset) {
			lo = mid + 1;
		} else {
			hi = mid;
		}
	}
	return lo;
}

/** Identifier-like name of a token (unwraps bracketed identifiers). */
export function tokenName(token: VbaToken | undefined): string | undefined {
	if (!token) {
		return undefined;
	}
	if (token.kind === 'identifier' || token.kind === 'keyword') {
		return token.rawText;
	}
	if (token.kind === 'bracketedIdentifier') {
		// Strip the surrounding brackets, but only when both are present: the
		// tokenizer still emits a bracketedIdentifier for an unterminated
		// `[name` at line end (tokenize.ts), where a blind slice(1, -1) would
		// drop a real character.
		const raw = token.rawText;
		return raw.startsWith('[') && raw.endsWith(']') ? raw.slice(1, -1) : raw;
	}
	return undefined;
}

/** A relational operator (MS-VBAL 5.6.9.5) in its standard spelling. */
export type RelationalOperator = '=' | '<>' | '<' | '>' | '<=' | '>=';

export const RELATIONAL_OPERATORS: ReadonlySet<string> = new Set(['=', '<>', '<', '>', '<=', '>=']);

/** Parameter mechanism modifiers (MS-VBAL 5.3.1.x). */
export const VBA_PARAMETER_MODIFIERS: ReadonlySet<string> = new Set(['optional', 'byval', 'byref', 'paramarray']);

/** Access and storage modifiers that may lead a procedure or declaration (MS-VBAL 5.2.3). */
export const VBA_PROCEDURE_MODIFIERS: ReadonlySet<string> = new Set(['public', 'private', 'friend', 'global', 'static']);

/** VBA type-declaration suffix characters that the lexer emits as standalone tokens. */
export const VBA_TYPE_DECLARATION_CHARS: ReadonlySet<string> = new Set(['$', '%', '&', '!', '#', '@', '^']);

/** Finds the `(` matching the `)` at `close` in a single O(N) backward scan. */
export function matchParenBackward(toks: readonly VbaToken[], close: number): number {
	let depth = 0;
	for (let i = close; i >= 0; i--) {
		const raw = toks[i].rawText;
		if (raw === ')') {
			depth++;
		} else if (raw === '(') {
			depth--;
			if (depth === 0) {
				return i;
			}
		}
	}
	return -1;
}

/** Two single-character relational tokens that make one operator, in either order. */
const RELATIONAL_PAIRS: Readonly<Record<string, RelationalOperator>> = {
	'<>': '<>',
	'><': '<>',
	'<=': '<=',
	'=<': '<=',
	'>=': '>=',
	'=>': '>=',
};

/**
 * The relational operator `tokens[index]` starts, and how many tokens it
 * takes. MS-VBAL 5.6.9.5 writes `<>`, `<=` and `>=` as two special tokens in
 * either order, so whitespace may stand between them: the VBE reads `a < > b`
 * as `a <> b` and `a = > b` as `a >= b`. The lexer joins the two when they
 * touch. Tokens at or past `end` are out of reach.
 */
export function relationalOperatorAt(
	tokens: readonly VbaToken[],
	index: number,
	end = tokens.length,
): { operator: RelationalOperator; length: 1 | 2 } | undefined {
	const token = index < end ? tokens[index] : undefined;
	if (token?.kind !== 'operator') {
		return undefined;
	}
	const text = token.canonicalText ?? token.rawText;
	if (!RELATIONAL_OPERATORS.has(text)) {
		return undefined;
	}
	const next = index + 1 < end ? tokens[index + 1] : undefined;
	const pair = next?.kind === 'operator' ? RELATIONAL_PAIRS[token.rawText + next.rawText] : undefined;
	return pair ? { operator: pair, length: 2 } : { operator: text as RelationalOperator, length: 1 };
}

/**
 * Canonical (case-folded) text of a token used for keyword matching. For
 * keyword tokens the lexer already provides canonicalText; otherwise we lower
 * the raw text because VBA is case-insensitive (MS-VBAL 3.3.5).
 */
export function tokenWord(token: VbaToken | undefined): string {
	return (token?.canonicalText ?? token?.rawText ?? '').toLowerCase();
}

/** True when the token is a decimal line-number literal. */
export function isDecimalLineNumber(token: VbaToken | undefined): boolean {
	return token?.kind === 'integerLiteral' && /^\d+$/.test(token.rawText);
}

/**
 * True when only spaces and tabs stand between the line's start and `offset`.
 * A label is one only there, after the line number if there is one: in
 * `10: L1:` the VBE reads L1 as a call (issue #230).
 */
export function startsPhysicalLine(source: string, offset: number): boolean {
	let i = offset - 1;
	while (i >= 0 && (source[i] === ' ' || source[i] === '\t')) {
		i--;
	}
	return i < 0 || source[i] === '\n' || source[i] === '\r';
}

/** Drops the leading line-number token when one prefixes the statement. */
export function tokensWithoutLeadingLineNumber(tokens: readonly VbaToken[]): VbaToken[] {
	return tokens.length > 1 && isDecimalLineNumber(tokens[0])
		? [...tokens.slice(1)]
		: [...tokens];
}

/** Index of the ')' matching the '(' at `open`, or -1 when unmatched. */
export function matchParenFrom(tokens: readonly VbaToken[], open: number): number {
	let depth = 0;
	for (let i = open; i < tokens.length; i += 1) {
		const raw = tokens[i].rawText;
		if (raw === '(') {
			depth += 1;
		} else if (raw === ')') {
			depth -= 1;
			if (depth === 0) {
				return i;
			}
		}
	}
	return -1;
}

/** Split tokens[from, to) into separator-delimited groups at paren depth 0. */
export function splitTopLevelTokenGroups(
	tokens: readonly VbaToken[],
	from: number,
	separator: string,
	to = tokens.length,
): VbaToken[][] {
	const groups: VbaToken[][] = [];
	let current: VbaToken[] = [];
	let depth = 0;
	for (let i = from; i < to; i++) {
		const raw = tokens[i].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth = Math.max(0, depth - 1);
		}
		if (depth === 0 && raw === separator) {
			groups.push(current);
			current = [];
			continue;
		}
		current.push(tokens[i]);
	}
	groups.push(current);
	return groups;
}

/** First '=' outside parentheses, retaining raw-token assignment semantics. */
export function topLevelEqualsIndex(tokens: readonly VbaToken[]): number {
	let depth = 0;
	for (let i = 0; i < tokens.length; i++) {
		const raw = tokens[i].rawText;
		if (raw === '(') { depth++; }
		else if (raw === ')') { depth--; }
		else if (raw === '=' && depth === 0) { return i; }
	}
	return -1;
}

/**
 * The `Rem` on the compiler-directive statement whose `#` is `tokens[hash]`:
 * the word itself (it stays one after `Then`) or the comment the lexer starts
 * with it, but not a member name (`x.Rem`). The VBE does not read Rem as a comment on a directive line: an
 * #If, #ElseIf, #Else or #End If line holding one is no directive at all, and
 * a #Const line holding one is a syntax error (issue #1321). The scan stops at
 * the statement's newline or colon, and an apostrophe comment ends it.
 */
export function directiveRem(tokens: readonly VbaToken[], hash: number): VbaToken | undefined {
	for (let i = hash + 1; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind === 'newline' || tok.kind === 'colon') {
			return undefined;
		}
		if (tok.kind === 'comment') {
			return /^rem\b/i.test(tok.rawText) ? tok : undefined;
		}
		// `x.Rem` and `x!Rem` name a member: that line is still a directive.
		if (tokenWord(tok) === 'rem' && tokens[i - 1].rawText !== '.' && tokens[i - 1].rawText !== '!') {
			return tok;
		}
	}
	return undefined;
}

export const DIRECTIVE_WORDS: ReadonlySet<string> = new Set(['if', 'elseif', 'else', 'end', 'endif', 'const']);
const NO_STARTS: ReadonlySet<number> = new Set();
// One scan per token array: the parser, analyzeVbaStructure and
// malformed-statement each ask, and malformed-statement asks once per line.
const remDirectiveStartsByTokens = new WeakMap<readonly VbaToken[], ReadonlySet<number>>();

/**
 * The start offsets of the `#` of every #If, #ElseIf, #Else, #End If or
 * #Const line holding a `Rem`, which the VBE does not act on as that
 * directive (issue #1321): a #Const one defines nothing, even in a skipped
 * arm, where a plain #Const still does. Only a `#` that starts its physical
 * line counts (the token before
 * it is a newline: a continued line has none), so the parser, which asks by
 * statement offset, and analyzeVbaStructure, which asks by line, agree.
 */
export function remDirectiveStarts(source: string): ReadonlySet<number> {
	if (!/rem/i.test(source)) {
		return NO_STARTS;
	}
	const tokens = tokenizeCached(source);
	const cached = remDirectiveStartsByTokens.get(tokens);
	if (cached) {
		return cached;
	}
	const starts = new Set<number>();
	remDirectiveStartsByTokens.set(tokens, starts);
	for (let i = 0; i < tokens.length; i++) {
		if (tokens[i].kind === 'directive'
			&& (i === 0 || tokens[i - 1].kind === 'newline')
			&& DIRECTIVE_WORDS.has(tokenWord(tokens[i + 1]))
			&& directiveRem(tokens, i) !== undefined) {
			starts.add(tokens[i].start);
		}
	}
	return starts;
}

/** The statement colon after the compiler directive whose `#` is `tokens[hash]`, on its own line. */
export function directiveColon(tokens: readonly VbaToken[], hash: number): VbaToken | undefined {
	for (let i = hash + 1; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind === 'colon') {
			return tok;
		}
		if (tok.kind === 'newline' || tok.kind === 'comment') {
			return undefined;
		}
	}
	return undefined;
}

const colonDirectiveStartsByTokens = new WeakMap<readonly VbaToken[], ReadonlySet<number>>();

/**
 * The start offsets of the `#` of every #If, #ElseIf, #Else, #End If or
 * #Const line a statement colon follows, with nothing, a comment or code
 * after it. The VBE does not read such a line as a directive at all: it
 * opens, divides, closes and defines nothing, is skipped with a skipped arm,
 * and is an error where it is compiled (issue #1323, measured in Excel 16.0).
 * As for a Rem, only a `#` that starts its physical line counts.
 */
export function colonDirectiveStarts(source: string): ReadonlySet<number> {
	if (!source.includes(':')) {
		return NO_STARTS;
	}
	const tokens = tokenizeCached(source);
	const cached = colonDirectiveStartsByTokens.get(tokens);
	if (cached) {
		return cached;
	}
	const starts = new Set<number>();
	colonDirectiveStartsByTokens.set(tokens, starts);
	for (let i = 0; i < tokens.length; i++) {
		if (tokens[i].kind === 'directive'
			&& (i === 0 || tokens[i - 1].kind === 'newline')
			&& DIRECTIVE_WORDS.has(tokenWord(tokens[i + 1]))
			&& directiveColon(tokens, i) !== undefined) {
			starts.add(tokens[i].start);
		}
	}
	return starts;
}

const misplacedDirectiveStartsByTokens = new WeakMap<readonly VbaToken[], ReadonlySet<number>>();

/**
 * The start offsets of the `#` of every #If, #ElseIf, #Else, #End If or
 * #Const that does not start its logical line: after a statement's or a
 * label's colon, another directive's colon, or a line number. The VBE reads
 * a directive only where it starts its logical line, after nothing but blanks
 * and line continuations; elsewhere it opens, divides, closes and defines
 * nothing, and is an error where it is compiled (issue #1331, measured in
 * Excel 16.0). The lexer makes a directive token after a colon, and an
 * operator after a line number; both are listed.
 */
export function misplacedDirectiveStarts(source: string): ReadonlySet<number> {
	if (!source.includes('#')) {
		return NO_STARTS;
	}
	const tokens = tokenizeCached(source);
	const cached = misplacedDirectiveStartsByTokens.get(tokens);
	if (cached) {
		return cached;
	}
	const starts = new Set<number>();
	misplacedDirectiveStartsByTokens.set(tokens, starts);
	for (let i = 1; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.rawText !== '#' || !DIRECTIVE_WORDS.has(tokenWord(tokens[i + 1]))) {
			continue;
		}
		const afterColon = tok.kind === 'directive' && tokens[i - 1].kind !== 'newline';
		const afterLineNumber = tok.kind === 'operator' && isDecimalLineNumber(tokens[i - 1])
			&& (i === 1 || tokens[i - 2].kind === 'newline');
		if (afterColon || afterLineNumber) {
			starts.add(tok.start);
		}
	}
	return starts;
}
