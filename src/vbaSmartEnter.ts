// Pure, dependency-free smart-editing helpers for the vba language: Smart
// Enter block completion, With-member continuation, loop-iterator sync, and
// procedure-header paren repair. Keeping this module free of any `vscode`
// import means it can be unit-tested directly with vitest.
//
// The stripped-line substrate (strings/comments blanked, columns preserved)
// is derived from the analyzer lexer (src/analyzer/lexer/strippedLines.ts,
// audit #74), so one lexer defines string/comment semantics for Smart Enter
// and keyword completion.
// tests/editor/smartEnterSubstrateComparison.test.ts pins the substrate
// against the legacy stripVba scanner corpus-wide.

import { lexerStrippedLine, lexerStrippedLines } from './analyzer/lexer/strippedLines';
import {
    leadingWhitespace,
    lineStartAt,
    lineStartOffsets,
    logicalLinesFromStripped,
    splitColonStatements,
    VBA_IDENTIFIER_PATTERN,
} from './vbaSourceScan';
import { CLOSE_PHRASE, matchCloser, matchOpener, type BlockKind } from './vbaStructuralDiagnostics';

export interface VbaSmartBlockOpener {
    /** Closing statement smart-enter should insert. */
    endKeyword: string;
    /** Optional text to place on the indented body line before moving the caret. */
    bodyPrefix?: string;
    /** When true, keep the opener's indentation instead of indenting one level deeper. */
    keepIndent?: boolean;
}

export interface VbaSmartEnterOptions {
    /** Emit bare `Next` without the loop variable when closing a `For` loop. */
    omitNextLoopVariable?: boolean;
    /** Insert `On Error GoTo 0` when pressing Enter after `On Error GoTo <label>`. */
    autoInsertOnErrorGoTo0?: boolean;
}

export interface VbaSmartBlockInsertion {
    /** Text that should occupy the editable body line after Enter. */
    bodyText: string;
    /** Number of lines after the editor-created line where `bodyText` lands. */
    bodyLineOffset: number;
    /** Replacement for the editor-created body line. */
    replacementText: string;
}

export type VbaSmartBlockLayout = 'comfy' | 'compact';

/** The indentation level a snippet or block template is written with. */
export const VBA_BLOCK_INDENT_UNIT = '\t';
export const DEFAULT_VBA_SMART_BLOCK_LAYOUT: VbaSmartBlockLayout = 'comfy';
/**
 * A With member line: a leading dot with a member after it. A lone `.`, the
 * dot XLIDE seeds, is no member yet, so Enter on it seeds no other (issue #1620).
 */
export const WITH_MEMBER_LINE_RE = /^[ \t]*\.[ \t]*[\p{L}_[]/u;

/** The editor options that decide what one indentation level is. */
export interface VbaIndentOptions {
    insertSpaces?: boolean | string;
    tabSize?: number | string;
    indentSize?: number | string;
}

/** The widest indent size taken from settings, far above any real one. */
const MAX_VBA_INDENT_SIZE = 32;

/**
 * One indentation level as the editor writes it: a tab, or with
 * `insertSpaces` as many spaces as its indent size, which VS Code takes from
 * `tabSize` unless `editor.indentSize` is set. A size read from raw settings
 * is not validated by VS Code, so one above MAX_VBA_INDENT_SIZE is ignored
 * rather than repeated into a huge string on every completion.
 */
export function vbaIndentUnit(options: VbaIndentOptions): string {
    if (options.insertSpaces === false) {
        return '\t';
    }
    const size = [options.indentSize, options.tabSize]
        .map(Number)
        .find((value) => Number.isInteger(value) && value > 0 && value <= MAX_VBA_INDENT_SIZE);
    return ' '.repeat(size ?? 4);
}

export function normalizeSmartBlockLayout(value: unknown): VbaSmartBlockLayout {
    return value === 'compact' ? 'compact' : DEFAULT_VBA_SMART_BLOCK_LAYOUT;
}

export interface VbaLoopIteratorSyncEdit {
    /** Absolute source span to replace. */
    span: { start: number; end: number };
    /** Iterator text copied from the edited side of the loop pair. */
    newText: string;
}

export interface VbaProcedureHeaderParensEdit {
    startCol: number;
    endCol: number;
    newText: string;
}

interface SmartOpenBlock {
    kind: BlockKind;
    closer: string;
}

interface PhysicalLine {
    text: string;
    start: number;
    end: number;
}

interface LoopIteratorToken {
    name: string;
    span: { start: number; end: number };
}

interface LoopOpenerLine {
    kind: 'opener';
    iterator: LoopIteratorToken;
}

interface LoopNextLine {
    kind: 'next';
    closeCount: number;
    iterator?: LoopIteratorToken;
}

type LoopLineInfo = LoopOpenerLine | LoopNextLine;

// The VBE takes the access word and Static in either order: `Public Static
// Sub` and `Static Public Sub` both declare a procedure (issue #1496).
const PROCEDURE_MODIFIERS = '(?:(?:Public|Private|Friend|Global)\\s+(?:Static\\s+)?|Static\\s+(?:(?:Public|Private|Friend|Global)\\s+)?)?';
const PROCEDURE_OPENER_RE = new RegExp(`^${PROCEDURE_MODIFIERS}(?:Sub|Function|Property)\\b`, 'i');
const PROCEDURE_CLOSER_RE = /^End\s+(?:Sub|Function|Property)\b/i;
/** `On Error GoTo <label>` with a VBA label identifier (not `0` or `-1`). */
const ON_ERROR_GOTO_LABEL_RE = /^On\s+Error\s+GoTo\s+([\p{L}_][\p{L}\p{M}\p{N}_]*)$/iu;
/** A Type field: one name, perhaps an array's bounds, then As. */
const TYPE_FIELD_RE = /^[\p{L}_][\p{L}\p{M}\p{N}_]*\s*(?:\([^)]*\)\s*)?As\b/iu;

export function procedureHeaderParensEdit(line: string): VbaProcedureHeaderParensEdit | undefined {
    const stripped = lexerStrippedLine(line);
    const patterns = [
        new RegExp(
            `^(\\s*${PROCEDURE_MODIFIERS}Sub\\s+${VBA_IDENTIFIER_PATTERN})(\\s*)$`,
            'iu',
        ),
        new RegExp(
            `^(\\s*${PROCEDURE_MODIFIERS}Function\\s+${VBA_IDENTIFIER_PATTERN})(\\s*(?:As\\s+.+)?\\s*)$`,
            'iu',
        ),
        new RegExp(
            `^(\\s*${PROCEDURE_MODIFIERS}Property\\s+Get\\s+${VBA_IDENTIFIER_PATTERN})(\\s*(?:As\\s+.+)?\\s*)$`,
            'iu',
        ),
    ];
    for (const pattern of patterns) {
        const match = pattern.exec(stripped);
        if (!match) {
            continue;
        }
        const col = match[1].length;
        return { startCol: col, endCol: col, newText: '()' };
    }
    return undefined;
}

/**
 * If the stripped line opens a block that is safe to complete immediately after
 * Enter, returns the closing statement and any body-line prefix.
 */
export function detectSmartBlockOpener(
    strippedLine: string,
    options?: VbaSmartEnterOptions,
): VbaSmartBlockOpener | undefined {
    const t = strippedLine.trim();
    if (!t || /\s_$/.test(t) || splitColonStatements(t).length > 1 || /(?<!:):$/.test(t)) {
        return undefined;
    }
    // A Type field named like a block word, `Sub As Long` or `Next(1 To 2) As Long`
    // (issue #1619). No block line has As straight after its first word.
    if (TYPE_FIELD_RE.test(t)) {
        return undefined;
    }

    if (options?.autoInsertOnErrorGoTo0 && ON_ERROR_GOTO_LABEL_RE.test(t)) {
        return { endKeyword: 'On Error GoTo 0', keepIndent: true };
    }

    const opener = matchOpener(t);
    if (!opener) {
        return undefined;
    }
    if (!isCompleteSmartBlockOpener(t, opener.kind)) {
        return undefined;
    }

    if (opener.kind === 'For') {
        if (options?.omitNextLoopVariable) {
            return { endKeyword: 'Next' };
        }
        const iterator = forIteratorName(t);
        return { endKeyword: iterator ? `Next ${iterator}` : 'Next' };
    }
    if (opener.kind === 'With') {
        return { endKeyword: CLOSE_PHRASE[opener.kind], bodyPrefix: '.' };
    }
    return { endKeyword: CLOSE_PHRASE[opener.kind] };
}

/**
 * Returns the still-open smart-block closers before an offset, ordered from
 * outermost to innermost. Used by keyword completion so close suggestions and
 * Smart Enter share the same block-opening rules.
 */
export function openSmartBlockClosersBefore(
    source: string,
    offset = source.length,
): string[] {
    const safeOffset = Math.max(0, Math.min(offset, source.length));
    const logical = logicalLinesFromStripped(lexerStrippedLines(source.slice(0, safeOffset)));
    const stack: SmartOpenBlock[] = [];

    const closeOne = (kind: BlockKind): void => {
        let idx = -1;
        for (let k = stack.length - 1; k >= 0; k--) {
            if (stack[k].kind === kind) {
                idx = k;
                break;
            }
        }
        if (idx >= 0) {
            stack.length = idx;
        }
    };

    for (const ll of logical) {
        const t = ll.text.trim();
        if (!t) { continue; }
        if (/^(#\s*ElseIf|#\s*Else)\b/i.test(t)) { continue; }

        if (/^Next\b/i.test(t)) {
            const rest = t.replace(/^Next\b/i, '').trim();
            const count = rest === '' ? 1 : rest.split(',').length;
            for (let n = 0; n < count; n++) { closeOne('For'); }
            continue;
        }

        const closer = matchCloser(t);
        if (closer) {
            closeOne(closer);
            continue;
        }

        const opener = detectSmartBlockOpener(t);
        const matched = opener ? matchOpener(t) : undefined;
        if (opener && matched) {
            stack.push({ kind: matched.kind, closer: opener.endKeyword });
        }
    }

    return stack.map((open) => open.closer);
}

/** Whether an edited line/column can need loop synchronization, without module text. */
export function loopIteratorSyncMayApply(lineText: string, character: number): boolean {
    const info = parseLoopLine({ text: lineText, start: 0, end: lineText.length });
    return Boolean(info?.iterator && offsetTouchesSpan(character, info.iterator.span));
}

/**
 * When the edit position is on a simple `For` / `For Each` iterator or its
 * matching `Next name`, returns the paired iterator replacement.
 */
export function resolveLoopIteratorSyncEdit(
    source: string,
    offset: number,
): VbaLoopIteratorSyncEdit | undefined {
    const safeOffset = Math.max(0, Math.min(offset, source.length));
    // Cheap early-out: most edits are not on a For/Next iterator, so parse
    // just the edited physical line before splitting the whole document.
    const info = parseLoopLine(physicalLineAt(source, safeOffset));
    if (!info?.iterator || !offsetTouchesSpan(safeOffset, info.iterator.span)) {
        return undefined;
    }

    const lines = physicalLines(source);
    const lineIndex = physicalLineAtOffset(lines, safeOffset);

    const counterpart = info.kind === 'opener'
        ? findMatchingNextLine(lines, lineIndex)
        : findMatchingOpenerLine(lines, lineIndex);
    if (!counterpart?.iterator) {
        return undefined;
    }
    if (counterpart.iterator.name === info.iterator.name) {
        return undefined;
    }

    return {
        span: counterpart.iterator.span,
        newText: info.iterator.name,
    };
}

/**
 * Computes the body-line indentation Smart Enter should own after a block
 * opener. If the editor already produced a deeper indent, keep it; otherwise
 * move one configured indentation unit deeper than the opener.
 */
export function smartBlockBodyIndent(
    openerLine: string,
    currentBodyLine = '',
    indentUnit = VBA_BLOCK_INDENT_UNIT,
): string {
    const openerIndent = leadingWhitespace(openerLine);
    const currentIndent = leadingWhitespace(currentBodyLine);
    const expectedIndent = openerIndent + indentUnit;
    if (currentIndent.startsWith(expectedIndent)) {
        return currentIndent;
    }
    return expectedIndent;
}

/**
 * Body-line text Smart Enter should leave after a block opener. For `With`,
 * this includes the seeded leading dot after the computed indentation.
 */
export function smartBlockBodyText(
    openerLine: string,
    currentBodyLine: string,
    opener: Pick<VbaSmartBlockOpener, 'bodyPrefix' | 'keepIndent'>,
    indentUnit = VBA_BLOCK_INDENT_UNIT,
): string {
    const indent = opener.keepIndent
        ? leadingWhitespace(openerLine)
        : smartBlockBodyIndent(openerLine, currentBodyLine, indentUnit);
    return indent + (opener.bodyPrefix ?? '');
}

/**
 * Builds the exact body-line replacement for Smart Enter. The normal shape is:
 * opener line, spacer line, one indented editable body line, spacer line, then
 * the closer on its own line.
 */
export function smartBlockInsertion(
    openerLine: string,
    currentBodyLine: string,
    opener: VbaSmartBlockOpener,
    options: {
        eol?: string;
        insertCloser?: boolean;
        indentUnit?: string;
        layout?: VbaSmartBlockLayout;
    } = {},
): VbaSmartBlockInsertion {
    const bodyText = smartBlockBodyText(
        openerLine,
        currentBodyLine,
        opener,
        options.indentUnit,
    );
    const eol = options.eol ?? '\n';
    if (options.insertCloser === false) {
        return {
            bodyText,
            bodyLineOffset: 0,
            replacementText: bodyText,
        };
    }
    const layout = options.layout ?? DEFAULT_VBA_SMART_BLOCK_LAYOUT;
    if (layout === 'compact') {
        return {
            bodyText,
            bodyLineOffset: 0,
            replacementText: `${bodyText}${eol}${leadingWhitespace(openerLine)}${opener.endKeyword}`,
        };
    }
    return {
        bodyText,
        bodyLineOffset: 1,
        replacementText: `${eol}${bodyText}${eol}${eol}${leadingWhitespace(openerLine)}${opener.endKeyword}`,
    };
}

/**
 * When Enter is pressed after a leading-dot member line inside an active With
 * block, the next line should keep the same indentation and seed another dot.
 */
export function withMemberContinuationText(
    source: string,
    previousLineIndex: number,
): string | undefined {
    const lines = source.split(/\r\n|\r|\n/);
    const previousLine = lines[previousLineIndex];
    if (previousLine === undefined) {
        return undefined;
    }
    const strippedPrev = lexerStrippedLine(previousLine);
    if (!WITH_MEMBER_LINE_RE.test(strippedPrev) || /\s_[ \t]*$/.test(strippedPrev)) {
        return undefined;
    }

    const starts = lineStartOffsets(source);
    const previousLineEnd = (starts[previousLineIndex] ?? 0) + previousLine.length;
    if (!openSmartBlockClosersBefore(source, previousLineEnd).includes('End With')) {
        return undefined;
    }

    return `${leadingWhitespace(previousLine)}.`;
}

/**
 * When Enter is pressed at the end of a whole-line VBA comment, the new line
 * continues the comment: the same indentation, the same apostrophe run, and
 * (when mirrorSpacing is on) the same run of spaces that followed the apostrophe
 * so the comment text lines up. Returns undefined when the line above is not a
 * whole-line comment (a trailing comment after code never continues).
 */
export function commentContinuationText(
    source: string,
    previousLineIndex: number,
    mirrorSpacing: boolean,
): string | undefined {
    const lines = source.split(/\r\n|\r|\n/);
    const previousLine = lines[previousLineIndex];
    if (previousLine === undefined) {
        return undefined;
    }
    return commentContinuationForLine(previousLine, mirrorSpacing);
}

/** Comment continuation depends only on the previous physical line. */
export function commentContinuationForLine(previousLine: string, mirrorSpacing: boolean): string | undefined {
    // Leading indentation, the apostrophe run, then the spaces that follow it.
    const match = /^([ \t]*)('+)([ \t]*)/.exec(previousLine);
    if (!match) {
        return undefined;
    }
    const [, indent, apostrophes, spacesAfter] = match;
    return `${indent}${apostrophes}${mirrorSpacing ? spacesAfter : ''}`;
}

/**
 * Returns true if the smart-enter block opener already has a compatible closer
 * before the next procedure opener or end of file.
 * `strippedLines` must already have strings/comments removed.
 */
export function isSmartBlockClosedAhead(
    strippedLines: string[], openerIdx: number, opener: VbaSmartBlockOpener,
): boolean {
    const endRe = closerRegex(opener.endKeyword);
    const openerLine = strippedLines[openerIdx]?.trim() ?? '';
    const openerKind = matchOpener(openerLine)?.kind;
    if (!openerKind) {
        for (let i = openerIdx + 1; i < strippedLines.length; i++) {
            const t = strippedLines[i].trim();
            if (!t) { continue; }
            for (const seg of splitColonStatements(t)) {
                const s = seg.trim();
                if (!s) { continue; }
                const afterLabel = s.replace(/^[\p{L}_][\p{L}\p{M}\p{N}_]*:\s*/u, '');
                if (endRe.test(afterLabel)) { return true; }
            }
            if (isProcedureOpener(t) || PROCEDURE_CLOSER_RE.test(t)) { return false; }
        }
        return false;
    }

    const isModuleBlock = openerKind === 'Sub' || openerKind === 'Function'
        || openerKind === 'Property' || openerKind === 'Type' || openerKind === 'Enum';
    if (isModuleBlock) {
        for (let i = openerIdx + 1; i < strippedLines.length; i++) {
            const t = strippedLines[i].trim();
            if (!t) { continue; }
            if (endRe.test(t)) { return true; }
            if (isProcedureOpener(t)) { return false; }
        }
        return false;
    }

    // For nested/procedure-scoped blocks (If, For, With, Do, Select, While),
    // balance openers vs. closers of the same kind within the enclosing procedure
    // so nested blocks or blocks typed above an already-closed sibling still get closed.
    let scopeStart = 0;
    for (let i = openerIdx - 1; i >= 0; i--) {
        const t = strippedLines[i].trim();
        if (isProcedureOpener(t)) {
            scopeStart = i + 1;
            break;
        }
    }
    let scopeEnd = strippedLines.length;
    for (let i = openerIdx + 1; i < strippedLines.length; i++) {
        const t = strippedLines[i].trim();
        if (isProcedureOpener(t)) {
            scopeEnd = i;
            break;
        }
    }

    let openers = 0;
    let closers = 0;
    for (let i = scopeStart; i < scopeEnd; i++) {
        const t = strippedLines[i].trim();
        if (!t) { continue; }
        for (const seg of splitColonStatements(t)) {
            const s = seg.trim();
            if (!s) { continue; }
            if (matchOpener(s)?.kind === openerKind) {
                openers++;
            } else if (endRe.test(s)) {
                if (openerKind === 'For') {
                    const rest = s.replace(/^Next\b/i, '').trim();
                    closers += nextCloseCount(rest);
                } else {
                    closers++;
                }
            }
        }
    }
    return openers <= closers;
}

function forIteratorName(t: string): string | undefined {
    return /^For\s+(?:Each\s+)?([\p{L}_][\p{L}\p{M}\p{N}_]*)/iu.exec(t)?.[1];
}

function physicalLines(source: string): PhysicalLine[] {
    const lines: PhysicalLine[] = [];
    let start = 0;
    for (let i = 0; i < source.length; i++) {
        if (source[i] !== '\n') { continue; }
        const end = i > start && source[i - 1] === '\r' ? i - 1 : i;
        lines.push({ text: source.slice(start, end), start, end });
        start = i + 1;
    }
    lines.push({ text: source.slice(start), start, end: source.length });
    return lines;
}

function physicalLineAtOffset(lines: PhysicalLine[], offset: number): number {
    for (let i = 0; i < lines.length; i++) {
        if (offset >= lines[i].start && offset <= lines[i].end) {
            return i;
        }
    }
    return lines.length - 1;
}

// Extracts the single physical line containing `offset` without splitting the
// whole document; mirrors physicalLineAtOffset, including its fall-back to the
// final line when the offset sits on the LF of a CRLF pair.
function physicalLineAt(source: string, offset: number): PhysicalLine {
    const start = lineStartAt(source, offset);
    const nl = source.indexOf('\n', offset);
    const end = nl === -1
        ? source.length
        : (nl > start && source[nl - 1] === '\r' ? nl - 1 : nl);
    if (offset <= end) {
        return { text: source.slice(start, end), start, end };
    }
    const lastStart = source.lastIndexOf('\n') + 1;
    return { text: source.slice(lastStart), start: lastStart, end: source.length };
}

const LOOP_PROC_BOUNDARY_RE = /^\s*(?:(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\b|End\s+(?:Sub|Function|Property)\b)/i;

function parseLoopLine(line: PhysicalLine): LoopLineInfo | undefined {
    if (!/^\s*(?:For|Next)\b/i.test(line.text)) {
        return undefined;
    }
    const stripped = lexerStrippedLine(line.text);

    let m = /^(\s*For\s+Each\s+)([\p{L}_][\p{L}\p{M}\p{N}_]*)\s+In\b/iu.exec(stripped);
    if (m) {
        return { kind: 'opener', iterator: tokenFromMatch(line.start, m) };
    }

    m = /^(\s*For\s+)([\p{L}_][\p{L}\p{M}\p{N}_]*)\s*=/iu.exec(stripped);
    if (m) {
        return { kind: 'opener', iterator: tokenFromMatch(line.start, m) };
    }

    const next = /^(\s*)Next\b(.*)$/i.exec(stripped);
    if (!next) {
        return undefined;
    }

    const closeCount = nextCloseCount(next[2].trim());
    m = /^(\s*Next\s+)([\p{L}_][\p{L}\p{M}\p{N}_]*)\s*$/iu.exec(stripped);
    return {
        kind: 'next',
        closeCount,
        iterator: m ? tokenFromMatch(line.start, m) : undefined,
    };
}

function tokenFromMatch(lineStart: number, match: RegExpExecArray): LoopIteratorToken {
    const name = match[2];
    const col = match[1].length;
    return {
        name,
        span: { start: lineStart + col, end: lineStart + col + name.length },
    };
}

function nextCloseCount(rest: string): number {
    if (!rest) { return 1; }
    return Math.max(1, rest.split(',').map((part) => part.trim()).filter(Boolean).length);
}

function findMatchingNextLine(lines: PhysicalLine[], openerIndex: number): LoopNextLine | undefined {
    let depth = 0;
    for (let i = openerIndex + 1; i < lines.length; i++) {
        if (LOOP_PROC_BOUNDARY_RE.test(lines[i].text)) {
            return undefined;
        }
        const info = parseLoopLine(lines[i]);
        if (!info) { continue; }
        if (info.kind === 'opener') {
            depth++;
            continue;
        }

        if (depth === 0) {
            return info.closeCount === 1 ? info : undefined;
        }

        depth -= info.closeCount;
        if (depth < 0) {
            return undefined;
        }
    }
    return undefined;
}

function findMatchingOpenerLine(lines: PhysicalLine[], nextIndex: number): LoopOpenerLine | undefined {
    let depth = 0;
    for (let i = nextIndex - 1; i >= 0; i--) {
        if (LOOP_PROC_BOUNDARY_RE.test(lines[i].text)) {
            return undefined;
        }
        const info = parseLoopLine(lines[i]);
        if (!info) { continue; }
        if (info.kind === 'next') {
            depth += info.closeCount;
            continue;
        }

        if (depth === 0) {
            return info;
        }
        depth--;
    }
    return undefined;
}

function offsetTouchesSpan(offset: number, span: { start: number; end: number }): boolean {
    return offset >= span.start && offset <= span.end;
}

function isCompleteSmartBlockOpener(t: string, kind: BlockKind): boolean {
    switch (kind) {
        case 'With':
            return /^With\s+\S/i.test(t);
        case 'If':
            return /^If\s+\S.+\bThen\s*$/i.test(t);
        case 'For':
            return (
                /^For\s+Each\s+[\p{L}_][\p{L}\p{M}\p{N}_]*\s+In\s+\S/iu.test(t) ||
                /^For\s+[\p{L}_][\p{L}\p{M}\p{N}_]*\s*=.+\bTo\b.+/iu.test(t)
            );
        case 'Do':
            return /^Do\s*$/i.test(t) || /^Do\s+(?:While|Until)\s+\S/i.test(t);
        case 'Select':
            return /^Select\s+Case\s+\S/i.test(t);
        case 'While':
            return /^While\s+\S/i.test(t);
        case 'PreprocessorIf':
            return /^#\s*If\s+.+\bThen\s*$/i.test(t);
        default:
            return true;
    }
}

function isProcedureOpener(t: string): boolean {
    return PROCEDURE_OPENER_RE.test(t);
}

function closerRegex(endKeyword: string): RegExp {
    if (/^Next\b/i.test(endKeyword)) {
        return /^Next\b/i;
    }
    if (/^#\s*End\s*If$/i.test(endKeyword)) {
        // Accept `#EndIf` without a space (and optional space after `#`),
        // matching matchCloser in src/vbaStructuralDiagnostics.ts.
        return /^#\s*End\s*If\b/i;
    }
    if (/^End\s+If$/i.test(endKeyword)) {
        // MS-VBAL 5.4.2.8 accepts the one word `EndIf` as the closer too.
        return /^End\s*If\b/i;
    }
    const escaped = endKeyword
        .replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
        .replace(/\s+/g, '\\s+');
    return new RegExp(`^${escaped}\\b`, 'i');
}
