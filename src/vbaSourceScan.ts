// Pure, dependency-free VBA source-scan utilities shared by the structural
// analyzer, smart editing features, rename, the test runner, and commands.
// Keeping this module free of any `vscode` import means it can be unit-tested
// directly with vitest.

import { isReservedIdentifier } from './analyzer/lexer/keywordTable';
import type { Span } from './analyzer/parser/nodes';

// VBA identifiers may use any locale letter, and a combining mark continues a
// name (Thai and Devanagari build a letter from a base plus a mark). The
// ASCII-only forms made go-to-definition, find-references, rename and
// smart-enter block completion do nothing at all on a Cyrillic, Greek, Thai or
// Japanese name: VS Code selects the word with VBA_IDENTIFIER_RE, and it
// matched none of it.
//
// Any regex built from VBA_IDENTIFIER_PATTERN needs the `u` flag, or \p{L} is
// read as a literal 'p{L}' and silently matches nothing.
export const VBA_IDENTIFIER_PATTERN = '[\\p{L}_][\\p{L}\\p{M}\\p{N}_]*';
export const VBA_IDENTIFIER_RE = /[\p{L}_][\p{L}\p{M}\p{N}_]*/u;
export const VBA_IDENTIFIER_NAME_RE = /^[\p{L}_][\p{L}\p{M}\p{N}_]*$/u;
export const VBA_MODULE_NAME_MAX_LENGTH = 31;

/** Input-box validator for VBA module names: undefined when valid, message otherwise. */
export function validateVbaModuleName(name: string): string | undefined {
    if (!VBA_IDENTIFIER_NAME_RE.test(name)) {
        return 'Module names must start with a letter or underscore and use only letters, digits, and underscores';
    }
    if (name.length > VBA_MODULE_NAME_MAX_LENGTH) {
        return `Module names must be at most ${VBA_MODULE_NAME_MAX_LENGTH} characters`;
    }
    if (isReservedIdentifier(name)) {
        return 'Module names cannot be VBA reserved words';
    }
    return undefined;
}

const VBA_IDENTIFIER_WORD_RE = /[\p{L}_][\p{L}\p{M}\p{N}_]*/gu;

export interface VbaIdentifierOccurrence {
    line: number;
    column: number;
    offset: number;
    text: string;
}

/** A logical line after string/comment stripping and continuation joining. */
export interface LogicalLine {
    /** Stripped, continuation-joined text. */
    text: string;
    /** 0-based physical line where this logical line begins. */
    line: number;
}

/**
 * Replaces string-literal contents and trailing comments with spaces so that
 * keyword detection never trips over text inside quotes or comments, while
 * keeping every column aligned with the original line.
 */
export function stripVba(line: string): string {
    return stripVbaLine(line).text;
}

/** A comment ending in ` _` runs on through the next line (MS-VBAL 3.3.1). */
const COMMENT_CONTINUES_RE = /\s_[ \t]*$/;

/**
 * Every line stripped as {@link stripVba} strips one, and the lines a comment
 * runs on to through ` _` blanked whole: they are comment text, however much
 * they look like code.
 */
export function stripVbaLines(lines: readonly string[]): string[] {
    const out: string[] = [];
    let inComment = false;
    for (const line of lines) {
        if (inComment) {
            out.push(' '.repeat(line.length));
            inComment = COMMENT_CONTINUES_RE.test(line);
            continue;
        }
        const { text, commentStart } = stripVbaLine(line);
        out.push(text);
        inComment = commentStart >= 0 && COMMENT_CONTINUES_RE.test(line.slice(commentStart));
    }
    return out;
}

/** {@link stripVba}, and where the line's comment starts (-1 when it has none). */
function stripVbaLine(line: string): { text: string; commentStart: number } {
    // Most code lines contain nothing to blank. Avoid allocating a character
    // array and joining it again for each line in every structural scan.
    if (!/["']|rem\b/i.test(line)) { return { text: line, commentStart: -1 }; }
    const chars = line.split('');
    let inString = false;
    let commentStart = -1;
    for (let i = 0; i < chars.length; i++) {
        const c = chars[i];
        if (inString) {
            if (c === '"') {
                if (chars[i + 1] === '"') {
                    chars[i] = ' ';
                    chars[i + 1] = ' ';
                    i++;
                } else {
                    chars[i] = ' ';
                    inString = false;
                }
            } else {
                chars[i] = ' ';
            }
        } else if (c === '"') {
            chars[i] = ' ';
            inString = true;
        } else if (c === "'") {
            commentStart = i;
            for (let j = i; j < chars.length; j++) { chars[j] = ' '; }
            break;
        }
    }
    let out = chars.join('');
    // Blank out a `Rem` comment to end of line, keeping column alignment. A `Rem`
    // comment begins at a statement start: the line start OR after a `:` statement
    // separator (e.g. `x = 1: Rem note`). Blanking only the whole-line form let a
    // `: Rem ...` comment's text - including any `:` inside it - leak into the
    // colon-split logical lines as phantom block openers/closers. After code it
    // is a comment too, as the lexer reads it (issue #231), except as a member
    // name (`o.Rem`, `o!Rem`, `[Rem]`) and right after Then, where it stays a word.
    const remKeywordStart = remCommentStart(out);
    if (remKeywordStart >= 0) {
        out = out.slice(0, remKeywordStart) + ' '.repeat(out.length - remKeywordStart);
        commentStart = commentStart < 0 ? remKeywordStart : Math.min(commentStart, remKeywordStart);
    }
    return { text: out, commentStart };
}

/** Where the first `Rem` that starts a comment stands in a string-blanked line, or -1. */
function remCommentStart(line: string): number {
    // A digit or `_` cannot start a name, so the lexer starts `Rem` straight
    // after one as a word of its own (`1Rem`, `_Rem`); after a letter it is
    // the tail of a longer name (`x1Rem`), and inside `[...]` part of one.
    const word = /Rem(?![\p{L}\p{M}0-9_])/giu;
    for (let m = word.exec(line); m; m = word.exec(line)) {
        const head = line.slice(0, m.index);
        const run = /[\p{L}\p{M}0-9_]*$/u.exec(head)?.[0] ?? '';
        if (/\p{L}/u.test(run) || head.lastIndexOf('[') > head.lastIndexOf(']')) {
            continue;
        }
        const before = line.slice(0, m.index).replace(/[ \t]+$/, '');
        if (!/[.![]$/.test(before) && !/(^|\W)Then$/i.test(before)) {
            return m.index;
        }
    }
    return -1;
}

/**
 * Precomputes the absolute offset at which each physical line starts.
 * Treats CR, CRLF, and LF as line terminators, matching the analyzer lexer
 * and VS Code's own line splitting.
 */
export function lineStartOffsets(source: string): number[] {
    const starts = [0];
    for (let i = 0; i < source.length; i++) {
        const ch = source[i];
        if (ch === '\r') {
            if (source[i + 1] === '\n') {
                i++;
            }
            starts.push(i + 1);
        } else if (ch === '\n') {
            starts.push(i + 1);
        }
    }
    return starts;
}

/** The 0-based index of the line holding `offset`, given `lineStartOffsets(source)`. */
export function lineIndexOf(lineStarts: readonly number[], offset: number): number {
    let low = 0;
    let high = lineStarts.length - 1;
    while (low < high) {
        const mid = (low + high + 1) >> 1;
        if (lineStarts[mid] <= offset) {
            low = mid;
        } else {
            high = mid - 1;
        }
    }
    return low;
}

/** Converts a 0-based character offset to a 1-based {line, column} pair. */
export function offsetToLineColumn(
    lineStarts: readonly number[],
    offset: number,
): { line: number; column: number } {
    const line = lineIndexOf(lineStarts, offset);
    return { line: line + 1, column: offset - lineStarts[line] + 1 };
}

/** Offset at which the line holding `offset` starts. Lines break at LF here. */
export function lineStartAt(source: string, offset: number): number {
    // A search from index 0 would find a leading LF and answer 1 for offset 0.
    return offset <= 0 ? 0 : source.lastIndexOf('\n', offset - 1) + 1;
}

/** Like lineStartAt, for text whose lines may also break at a lone CR. */
export function lineStartAtAnyBreak(source: string, offset: number): number {
    if (offset <= 0) {
        return 0;
    }
    // Stop at the nearest break: separate LF/CR searches rescan the prefix
    // whenever a file uses only one of those terminators.
    const from = offset - 1;
    const start = Number.isNaN(from) ? source.length - 1
        : Math.min(source.length - 1, Math.max(0, Math.trunc(from)));
    for (let i = start; i >= 0; i--) {
        if (source[i] === '\n' || source[i] === '\r') { return i + 1; }
    }
    return 0;
}

/** Offset of the first CR or LF at or after `from`, or source.length at EOF. */
export function lineEndAtOrAfter(source: string, from: number): number {
    for (let i = from; i < source.length; i++) {
        if (source[i] === '\r' || source[i] === '\n') {
            return i;
        }
    }
    return source.length;
}

/** `span` widened to whole lines, the last line's break included. */
export function wholeLineSpan(source: string, span: Span): Span {
    const lines = wholeLineSpanAnyBreak(source, span);
    // Preserve LF-based boundary behavior when a span begins inside CRLF.
    if (source[lines.start] === '\n' && source[lines.start - 1] === '\r') {
        lines.start = lineStartAtAnyBreak(source, lines.start - 1);
    }
    return lines;
}

/** Physical lines may end with LF, CRLF or a lone CR. */
export function wholeLineSpanAnyBreak(source: string, span: Span): Span {
    const end = lineEndAtOrAfter(source, span.end);
    const breakLength = end < source.length ? (source[end] === '\r' && source[end + 1] === '\n' ? 2 : 1) : 0;
    return { start: lineStartAtAnyBreak(source, span.start), end: end + breakLength };
}

/** The physical line around `offset`: after the previous LF up to the next, minus a trailing CR. */
export function physicalLineSpanAtOffset(source: string, offset: number): Span {
    const safe = Math.max(0, Math.min(offset, source.length));
    const start = lineStartAt(source, safe);
    const after = source.indexOf('\n', safe);
    let end = after < 0 ? source.length : after;
    if (end > start && source[end - 1] === '\r') {
        end--;
    }
    return { start, end };
}

/** Returns the leading spaces/tabs for a source line or snippet of text. */
export function leadingWhitespace(text: string): string {
    return /^[ \t]*/.exec(text)?.[0] ?? '';
}

/** Normalizes CR, CRLF, and LF line terminators to LF. */
export function normalizeEol(text: string): string {
    return text.replace(/\r\n|\r/g, '\n');
}

/** Line terminator to use when re-serializing edits to `source`. */
export function detectEol(source: string): string {
    if (source.includes('\r\n')) { return '\r\n'; }
    return source.includes('\n') || !source.includes('\r') ? '\n' : '\r';
}

/** True for VBE attribute header lines such as `Attribute VB_Name = "..."`. */
export function isVbaAttributeLine(line: string): boolean {
    return /^\s*Attribute\s+(?:VB_[A-Za-z0-9_]+|[A-Za-z_][\w.]*\.VB_[A-Za-z0-9_]+)\s*=/.test(line);
}

/**
 * Drops the block a class or UserForm header opens with, returning the index of
 * the first line after it.
 *
 * A standard module's header is attribute lines alone, but a class opens with
 * `VERSION 1.0 CLASS` / `BEGIN` / ... / `END` and a UserForm with `VERSION 5.00`
 * / `Begin {GUID} Name` / ... / `End`, the form's block nesting once per
 * control. Filtering attribute lines alone left all of that on screen, so
 * hiding headers did nothing on a .cls and even less on a .frm.
 *
 * A block that never closes is left alone: showing too much beats hiding code.
 */
export function vbaHeaderBlockEnd(lines: readonly string[]): number {
    let index = 0;
    while (index < lines.length && lines[index].trim() === '') {
        index += 1;
    }
    if (index >= lines.length || !/^\s*VERSION\b/i.test(lines[index])) {
        return 0;
    }
    index += 1;
    while (index < lines.length && (lines[index].trim() === '' || /^\s*Object\s*=/i.test(lines[index]))) {
        index += 1;
    }
    if (index >= lines.length || !/^\s*Begin\b/i.test(lines[index])) {
        // `VERSION` with no block after it: drop just that line.
        return index;
    }
    let depth = 0;
    for (; index < lines.length; index += 1) {
        const line = lines[index];
        if (/^\s*Begin\b/i.test(line)) {
            depth += 1;
            continue;
        }
        if (/^\s*End\b/i.test(line)) {
            depth -= 1;
            if (depth === 0) {
                return index + 1;
            }
            continue;
        }
        // Inside the block only property assignments, `BeginProperty` groups
        // (a VB6 form's Font), and blank lines are legal. Anything else means
        // the block never closed, and scanning on would let a body `End Sub`
        // close it and take the whole module with it.
        if (line.trim() !== '' && !/^\s*[\w.]+\s*=/.test(line)
            && !/^\s*(?:BeginProperty|EndProperty)\b/i.test(line)) {
            return 0;
        }
    }
    return 0;
}

/**
 * A source's stripped lines and line starts, kept per source text within a
 * character budget, least recently used first out. Find References and
 * Rename scan every module of the project, twice each (the member-access pass
 * and the bare pass), and stripping each whole module again every time was
 * half the query. Callers must not change what is returned.
 */
const STRIPPED_SOURCE_BUDGET_CHARS = 16_000_000;
const strippedSources = new Map<string, { lines: readonly string[]; starts: readonly number[] }>();
let strippedSourceChars = 0;

function strippedSource(source: string, cache = true): { lines: readonly string[]; starts: readonly number[] } {
    const kept = cache ? strippedSources.get(source) : undefined;
    if (kept) {
        strippedSources.delete(source);
        strippedSources.set(source, kept);
        return kept;
    }
    const entry = { lines: stripVbaLines(source.split(/\r\n|\r|\n/)), starts: lineStartOffsets(source) };
    if (!cache) { return entry; }
    strippedSources.set(source, entry);
    strippedSourceChars += source.length;
    for (const oldest of strippedSources.keys()) {
        if (strippedSourceChars <= STRIPPED_SOURCE_BUDGET_CHARS || oldest === source) {
            break;
        }
        strippedSources.delete(oldest);
        strippedSourceChars -= oldest.length;
    }
    return entry;
}

export interface IdentifierOccurrenceOptions {
    /** Scoped slices can retain a large parent string; keep their stripping ephemeral. */
    cacheStrippedSource?: boolean;
}

/**
 * Finds whole-word identifier occurrences while ignoring strings and comments.
 * Offsets are absolute source offsets so callers do not recompute line starts.
 */
export function findIdentifierOccurrences(
    source: string,
    name: string,
    /** Inclusive bounds on an occurrence's starting offset. */
    range?: Span,
    options: IdentifierOccurrenceOptions = {},
): VbaIdentifierOccurrence[] {
    return findIdentifierOccurrencesForNames(source, [name], range, options).get(name.toLowerCase()) ?? [];
}

/** Finds several names in one source sweep, keyed by their lowercase spelling. */
export function findIdentifierOccurrencesForNames(
    source: string,
    names: readonly string[],
    /** Inclusive bounds on an occurrence's starting offset. */
    range?: Span,
    options: IdentifierOccurrenceOptions = {},
): Map<string, VbaIdentifierOccurrence[]> {
    const out = new Map<string, VbaIdentifierOccurrence[]>();
    for (const name of names) { out.set(name.toLowerCase(), []); }
    if (out.size === 0 || (range && range.start > range.end)) { return out; }
    // Keep the common single-name path a direct string comparison, avoiding
    // a map lookup for every unrelated identifier in references/rename.
    const singleName = out.size === 1 ? out.keys().next().value : undefined;
    const singleMatches = singleName !== undefined ? out.get(singleName) : undefined;
    const { lines, starts } = strippedSource(source, options.cacheStrippedSource !== false);
    // Reuse whole-source stripping so comments continued from earlier lines
    // keep their context. Only the identifier sweep is confined to the range.
    const firstLine = range ? lineIndexOf(starts, range.start) : 0;
    const lastLine = range ? lineIndexOf(starts, range.end) : lines.length - 1;
    for (let i = firstLine; i <= lastLine; i++) {
        const stripped = lines[i];
        VBA_IDENTIFIER_WORD_RE.lastIndex = 0;
        let m: RegExpExecArray | null;
        while ((m = VBA_IDENTIFIER_WORD_RE.exec(stripped)) !== null) {
            const lower = m[0].toLowerCase();
            const matches = singleName !== undefined
                ? (lower === singleName ? singleMatches : undefined)
                : out.get(lower);
            if (matches) {
                const offset = (starts[i] ?? 0) + m.index;
                if (range && (offset < range.start || offset > range.end)) { continue; }
                matches.push({
                    line: i,
                    column: m.index,
                    offset,
                    text: m[0],
                });
            }
        }
    }
    return out;
}

/** Splits source, strips each line, and joins `_` line continuations. */
export function toLogicalLines(source: string): { stripped: string[]; logical: LogicalLine[] } {
    const raw = source.split(/\r\n|\r|\n/);
    const stripped = stripVbaLines(raw);
    return { stripped, logical: logicalLinesFromStripped(stripped, raw) };
}

/**
 * Joins `_` line continuations and splits `:` statement separators over lines
 * that already have strings/comments blanked. Shared by the legacy stripVba
 * substrate ({@link toLogicalLines}) and the analyzer-lexer substrate Smart
 * Enter sits on (src/analyzer/lexer/strippedLines.ts, audit #74).
 */
export function logicalLinesFromStripped(stripped: string[], raw?: readonly string[]): LogicalLine[] {
    const logical: LogicalLine[] = [];
    let i = 0;
    while (i < stripped.length) {
        let text = stripped[i];
        const startLine = i;
        // With the raw lines, a ` _` that blanking a comment left at the end
        // (`x = y _Rem note`) is not a continuation: the line itself must end so.
        while (/\s_[ \t]*$/.test(text) && (!raw || /\s_[ \t]*$/.test(raw[i] ?? '')) && i + 1 < stripped.length) {
            text = text.replace(/\s_[ \t]*$/, ' ') + stripped[i + 1];
            i++;
        }
        for (const segment of splitColonStatements(text)) {
            logical.push({ text: segment, line: startLine });
        }
        i++;
    }
    return logical;
}

/**
 * True for a segment that is exactly an `If ... Then` header, opening a block,
 * after any line number. `d.Then` and `d!Then` end in a member, not the keyword.
 */
const BLOCK_IF_HEADER_RE = /^(?:\d+\s+)?If\b.*(?<![.!])\bThen$/i;

/**
 * A date/time literal, whose interior colons are part of the VALUE:
 * `#12:30:00 PM#`, `#1/1/2020#`, `#1/1/2020 12:30#`.
 *
 * Deliberately narrow. `#` also opens a file number and a preprocessor
 * directive, and neither may be treated as a literal: requiring a leading
 * DIGIT and nothing but date punctuation inside means `Print #1, x: Close #2`
 * never matches, so the separator between those two statements survives.
 */
const DATE_LITERAL_RE = /#[0-9][0-9/:. -]*(?:[AaPp][Mm])?[ ]*#/g;

/** Offsets covered by a date/time literal, whose colons are not separators. */
function dateLiteralOffsets(text: string): ReadonlySet<number> {
    const inside = new Set<number>();
    if (!text.includes('#')) {
        return inside;
    }
    for (const match of text.matchAll(DATE_LITERAL_RE)) {
        for (let i = 0; i < match[0].length; i++) {
            inside.add(match.index + i);
        }
    }
    return inside;
}

export function splitColonStatements(text: string): string[] {
    const out: string[] = [];
    const inDateLiteral = dateLiteralOffsets(text);
    let start = 0;
    for (let i = 0; i < text.length; i++) {
        if (text[i] !== ':') {
            continue;
        }
        // `:=` is the NAMED-ARGUMENT operator, never a statement separator.
        // Splitting there tore `If Range(Cell1:="a1") Is Nothing Then` into
        // `If Range(Cell1` and `="a1") Is Nothing Then`, so no block opened and
        // the matching `End If` was reported as unmatched (issue #51). A
        // statement can never BEGIN with `=`, so this cannot swallow a real
        // separator - a line label followed by one is not VBA.
        if (/^[ \t]*=/.test(text.slice(i + 1))) {
            continue;
        }
        // The colons in `#12:30:00 PM#` belong to the literal, and produced the
        // same unmatched-If report for `If Now > #12:30:00 PM# Then`.
        if (inDateLiteral.has(i)) {
            continue;
        }
        const segment = text.slice(start, i);
        // A colon straight after `Then` separates statements INSIDE a
        // single-line If; it does not end the header. Splitting there left a
        // bare `If ... Then` segment, which reads as a block opener, so
        // `If utc_NegativeOffset Then: utc_Offset = -utc_Offset` - a common
        // idiom, and twice in Tim Hall's VBA-JSON - reported a missing End If
        // against the enclosing block.
        if (BLOCK_IF_HEADER_RE.test(segment.trim())) {
            continue;
        }
        out.push(`${' '.repeat(start)}${segment}`);
        start = i + 1;
    }
    out.push(`${' '.repeat(start)}${text.slice(start)}`);
    return out.filter((segment) => segment.trim().length > 0);
}
