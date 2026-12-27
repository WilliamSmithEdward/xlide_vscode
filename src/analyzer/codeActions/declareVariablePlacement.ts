// Declaration-site placement and logical-statement helpers for declare-variable
// quick fixes (#539, #540). Pure analyzer module (zero vscode or Node imports).

import { tokenize } from '../lexer/tokenize';
import type {
    BodyNode,
    IfBlockNode,
    ProcedureNode,
    SelectBlockNode,
    Span,
} from '../parser/nodes';
import type { VbaToken } from '../lexer/tokenKinds';
import {
    detectEol,
    leadingWhitespace,
    lineEndAtOrAfter,
    lineStartAtAnyBreak,
} from '../../vbaSourceScan';

export interface DeclarationSite {
    insertAt: number;
    indent: string;
    eol: string;
    inline?: boolean;
}

export function procedureBodyStartOffset(source: string, member: ProcedureNode): number | undefined {
    const first = member.body[0];
    if (first) {
        return first.span.start;
    }
    const afterHeader = lineStartAfter(source, member.span.start);
    return afterHeader <= member.span.end ? afterHeader : undefined;
}

export function findInnermostBlockOfKind<T extends BodyNode>(
    body: readonly BodyNode[],
    offset: number,
    kind: T['kind'],
): T | undefined {
    for (const stmt of body) {
        if (offset < stmt.span.start || offset > stmt.span.end) {
            continue;
        }
        let deeper: T | undefined;
        if ('body' in stmt && Array.isArray(stmt.body)) {
            deeper = findInnermostBlockOfKind<T>(stmt.body, offset, kind);
        }
        if (deeper) {
            return deeper;
        }
        if (stmt.kind === kind) {
            return stmt as T;
        }
    }
    return undefined;
}

export function subStatementStartIndex(toks: readonly VbaToken[], tokIdx: number): number {
    let start = 0;
    let depth = 0;
    for (let i = 0; i < tokIdx; i++) {
        const raw = toks[i].rawText;
        if (raw === '(') {
            depth++;
        } else if (raw === ')' && depth > 0) {
            depth--;
        } else if (depth === 0) {
            const lower = raw.toLowerCase();
            if (
                toks[i].kind === 'colon' ||
                (toks[i].kind === 'keyword' && (lower === 'then' || lower === 'else'))
            ) {
                start = i + 1;
            }
        }
    }
    if (start < tokIdx && toks[start].kind === 'integerLiteral') {
        start++;
    }
    return start;
}

export function subStatementEndIndex(toks: readonly VbaToken[], tokIdx: number): number {
    let depth = 0;
    for (let i = tokIdx; i < toks.length; i++) {
        const raw = toks[i].rawText;
        if (raw === '(') {
            depth++;
        } else if (raw === ')' && depth > 0) {
            depth--;
        } else if (depth === 0) {
            const lower = raw.toLowerCase();
            if (
                toks[i].kind === 'colon' ||
                (toks[i].kind === 'keyword' && (lower === 'then' || lower === 'else'))
            ) {
                return i;
            }
        }
    }
    return toks.length;
}

export function findTokenIndexAt(
    toks: readonly VbaToken[],
    baseOffset: number,
    absoluteStart: number,
): number {
    for (let i = 0; i < toks.length; i++) {
        const absStart = baseOffset + toks[i].start;
        const absEnd = baseOffset + toks[i].end;
        if (absoluteStart >= absStart && absoluteStart < absEnd) {
            return i;
        }
    }
    return -1;
}

export function firstStatementTokenIndex(toks: readonly VbaToken[]): number {
    let idx = 0;
    if (idx < toks.length && toks[idx].kind === 'integerLiteral') {
        idx++;
    }
    if (
        idx + 1 < toks.length &&
        toks[idx].kind === 'identifier' &&
        toks[idx + 1].kind === 'colon'
    ) {
        idx += 2;
    }
    return idx < toks.length ? idx : -1;
}

export function declarationSiteFor(source: string, member: ProcedureNode): DeclarationSite | undefined {
    const first = member.body[0];
    if (first) {
        const firstLineStart = lineStartAtAnyBreak(source, first.span.start);
        if (source.slice(firstLineStart, first.span.start).trim() !== '') {
            return { insertAt: first.span.start, indent: '', eol: '', inline: true };
        }
    }

    let lastDecl: BodyNode | undefined;
    for (const stmt of member.body) {
        if ('body' in stmt) {
            break;
        }
        const text = source.slice(stmt.span.start, stmt.span.end).trim();
        if (text === '' || text.startsWith("'")) {
            continue;
        }
        if (!/^(?:Dim|Static|Const)\b/i.test(text)) {
            break;
        }
        lastDecl = stmt;
    }

    const eol = detectEol(source);
    if (lastDecl) {
        const trailingOnLine = source
            .slice(lastDecl.span.end, lineEndAtOrAfter(source, lastDecl.span.end))
            .trimStart();
        if (trailingOnLine.startsWith(':')) {
            // `Dim a As Long: For i = 1 To 5` shares a physical line with executable statements;
            // insert a new Dim line right above it rather than after the whole physical line.
            return {
                insertAt: lineStartAtAnyBreak(source, lastDecl.span.start),
                indent: leadingWhitespaceOfLineAt(source, lastDecl.span.start),
                eol,
            };
        }
        return {
            insertAt: lineStartAfter(source, lastDecl.span.end),
            indent: leadingWhitespaceOfLineAt(source, lastDecl.span.start),
            eol,
        };
    }

    if (first) {
        return {
            insertAt: lineStartAtAnyBreak(source, first.span.start),
            indent: leadingWhitespaceOfLineAt(source, first.span.start),
            eol,
        };
    }

    const afterHeader = lineStartAfter(source, member.span.start);
    return {
        insertAt: afterHeader,
        indent: '    ',
        eol,
    };
}

/**
 * Computes the insertion site directly above the FIRST usage of `variableName` in `member` (#540),
 * matching the indentation of that statement's starting line while guarding against line
 * continuations, `Case` arms, `ElseIf`/`Else` clauses, and single-line procedures.
 */
export function aboveUsageSiteFor(
    source: string,
    member: ProcedureNode,
    variableName: string,
    fallbackSpan: Span,
): DeclarationSite | undefined {
    const bodyStart = procedureBodyStartOffset(source, member);
    if (bodyStart === undefined) {
        return declarationSiteFor(source, member);
    }

    const firstUseOffset =
        findFirstUsageOffsetInBody(source, bodyStart, member.span.end, variableName) ??
        fallbackSpan.start;

    const headerLineStart = lineStartAtAnyBreak(source, member.span.start);
    const useLineStart = lineStartAtAnyBreak(source, firstUseOffset);

    // Single-line procedure (e.g. `Sub Foo(): b = 2: End Sub`): insert inline right before
    // the sub-statement using the variable so the declaration remains inside the procedure.
    if (useLineStart === headerLineStart) {
        return inlineAboveUsageSite(source, member, headerLineStart, firstUseOffset);
    }

    const eol = detectEol(source);
    // Walk up past any VBA line continuations (` _`) so we never split a continued statement.
    let anchorLineStart = logicalStatementLineStart(source, firstUseOffset);
    anchorLineStart = liftOutOfBranchHeaders(source, member, anchorLineStart);

    return {
        insertAt: anchorLineStart,
        indent: leadingWhitespaceOfLineAt(source, anchorLineStart),
        eol,
    };
}

function inlineAboveUsageSite(
    source: string,
    member: ProcedureNode,
    headerLineStart: number,
    firstUseOffset: number,
): DeclarationSite | undefined {
    const lineEnd = lineEndAtOrAfter(source, headerLineStart);
    const lineToks = tokenize(source.slice(headerLineStart, lineEnd)).filter(
        (t) => t.kind !== 'newline' && t.kind !== 'comment',
    );
    const idx = findTokenIndexAt(lineToks, headerLineStart, firstUseOffset);
    if (idx >= 0) {
        const subStartIdx = subStatementStartIndex(lineToks, idx);
        const insertAt = headerLineStart + lineToks[subStartIdx].start;
        return { insertAt, indent: '', eol: '', inline: true };
    }
    return declarationSiteFor(source, member);
}

/**
 * Lifts an insertion anchor upward out of `Case`, `ElseIf`, and `Else` headers:
 * a statement cannot legally sit between `Select Case` and its first `Case`, and placing
 * `Dim` above `ElseIf`/`Else` inside the preceding branch reads awkwardly.
 */
function liftOutOfBranchHeaders(
    source: string,
    member: ProcedureNode,
    initialAnchor: number,
): number {
    let anchorLineStart = initialAnchor;
    for (let lift = 0; lift < 16; lift++) {
        const anchorLineText = source
            .slice(anchorLineStart, lineEndAtOrAfter(source, anchorLineStart))
            .trim();
        let liftedStart: number | undefined;
        if (/^Case\b/i.test(anchorLineText)) {
            const selectBlock = findInnermostBlockOfKind<SelectBlockNode>(
                member.body,
                anchorLineStart,
                'SelectBlock',
            );
            if (selectBlock) {
                liftedStart = logicalStatementLineStart(source, selectBlock.span.start);
            }
        } else if (/^(?:ElseIf|Else)\b/i.test(anchorLineText)) {
            const ifBlock = findInnermostBlockOfKind<IfBlockNode>(
                member.body,
                anchorLineStart,
                'IfBlock',
            );
            if (ifBlock) {
                liftedStart = logicalStatementLineStart(source, ifBlock.span.start);
            }
        }
        if (liftedStart === undefined || liftedStart >= anchorLineStart) {
            break;
        }
        anchorLineStart = liftedStart;
    }
    return anchorLineStart;
}

function findFirstUsageOffsetInBody(
    source: string,
    bodyStart: number,
    bodyEnd: number,
    variableName: string,
): number | undefined {
    const targetLower = variableName.toLowerCase();
    const toks = tokenize(source.slice(bodyStart, bodyEnd));
    let atLineStart = true;

    for (let i = 0; i < toks.length; i++) {
        const tok = toks[i];
        if (tok.kind === 'newline') {
            atLineStart = true;
            continue;
        }
        if (tok.kind === 'comment') {
            continue;
        }

        const prevNonTrivia = previousCodeToken(toks, i);
        const nextNonTrivia = nextCodeToken(toks, i);

        if (tok.kind === 'identifier' && tok.rawText.toLowerCase() === targetLower) {
            // Skip member names (`obj.x`, `rs!x`).
            if (prevNonTrivia && (prevNonTrivia.rawText === '.' || prevNonTrivia.rawText === '!')) {
                atLineStart = false;
                continue;
            }
            // Skip named argument labels (`Foo x:=1`).
            if (
                nextNonTrivia?.rawText === ':=' ||
                (nextNonTrivia?.kind === 'colon' && nextCodeToken(toks, i + 1)?.rawText === '=')
            ) {
                atLineStart = false;
                continue;
            }
            // Skip standalone line labels (`x:` at start of line).
            if (atLineStart && nextNonTrivia?.kind === 'colon') {
                atLineStart = false;
                continue;
            }
            return bodyStart + tok.start;
        }

        atLineStart = false;
    }

    return undefined;
}

function previousCodeToken(toks: readonly VbaToken[], idx: number): VbaToken | undefined {
    for (let i = idx - 1; i >= 0; i--) {
        if (toks[i].kind !== 'newline' && toks[i].kind !== 'comment') {
            return toks[i];
        }
    }
    return undefined;
}

function nextCodeToken(toks: readonly VbaToken[], idx: number): VbaToken | undefined {
    for (let i = idx + 1; i < toks.length; i++) {
        if (toks[i].kind !== 'newline' && toks[i].kind !== 'comment') {
            return toks[i];
        }
    }
    return undefined;
}

function logicalStatementLineStart(source: string, offset: number): number {
    let lineStart = lineStartAtAnyBreak(source, offset);
    while (lineStart > 0) {
        const prevEnd =
            lineStart >= 2 && source[lineStart - 2] === '\r' && source[lineStart - 1] === '\n'
                ? lineStart - 2
                : lineStart - 1;
        const prevStart = lineStartAtAnyBreak(source, prevEnd);
        const prevText = stripLineComment(source.slice(prevStart, prevEnd)).trimEnd();
        if (endsWithLineContinuation(prevText)) {
            lineStart = prevStart;
            continue;
        }
        break;
    }
    return lineStart;
}

export function logicalStatementSpanAt(source: string, offset: number): Span {
    const start = logicalStatementLineStart(source, offset);
    let end = lineEndAtOrAfter(source, Math.max(0, offset));
    while (end < source.length) {
        const lineText = stripLineComment(
            source.slice(lineStartAtAnyBreak(source, end), end),
        ).trimEnd();
        if (endsWithLineContinuation(lineText)) {
            const nextLineStart = lineStartAfter(source, end);
            if (nextLineStart <= end) {
                break;
            }
            end = lineEndAtOrAfter(source, nextLineStart);
            continue;
        }
        break;
    }
    return { start, end };
}

function endsWithLineContinuation(trimmedLineWithoutComment: string): boolean {
    return (
        trimmedLineWithoutComment.length >= 2 &&
        trimmedLineWithoutComment.endsWith('_') &&
        /[ \t]/.test(trimmedLineWithoutComment[trimmedLineWithoutComment.length - 2])
    );
}

function stripLineComment(line: string): string {
    let inString = false;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (inString) {
            if (ch === '"') {
                if (line[i + 1] === '"') {
                    i++;
                } else {
                    inString = false;
                }
            }
            continue;
        }
        if (ch === '"') {
            inString = true;
        } else if (ch === "'") {
            return line.slice(0, i);
        }
    }
    return line;
}

function lineStartAfter(source: string, offset: number): number {
    const next = lineEndAtOrAfter(source, Math.max(0, offset));
    if (next >= source.length) {
        return next;
    }
    return next + (source[next] === '\r' && source[next + 1] === '\n' ? 2 : 1);
}

function leadingWhitespaceOfLineAt(source: string, offset: number): string {
    const start = lineStartAtAnyBreak(source, offset);
    const end = lineEndAtOrAfter(source, start);
    return leadingWhitespace(source.slice(start, end));
}
