// Pure, dependency-free structural block-balance diagnostics used by the
// diagnostics provider. Keeping this module free of any `vscode` import means
// it can be unit-tested directly with vitest.

import { colonDirectiveStarts, remDirectiveStarts } from './analyzer/lexer/tokenHelpers';
import { leadingWhitespace, lineIndexOf, lineStartOffsets, stripVba, toLogicalLines } from './vbaSourceScan';

export interface VbaStructuralDiagnostic {
    /** 0-based physical line of the relevant token. */
    line: number;
    /** 0-based start column (inclusive). */
    startCol: number;
    /** 0-based end column (exclusive). */
    endCol: number;
    /** Stable diagnostic code for editor integrations. */
    code?: 'missing-block-closer' | 'unmatched-block-closer' | 'mismatched-end-keyword' | 'module-declaration-in-procedure';
    /** Closing phrase that can repair a missing-block diagnostic. */
    expectedClose?: string;
    /** 0-based physical line before which the missing closer should be inserted. */
    insertLine?: number;
    /** Token replacement that can repair an obvious mismatched closer. */
    expectedCloseReplacement?: {
        line: number;
        startCol: number;
        endCol: number;
        text: string;
    };
    message: string;
    severity: 'error' | 'warning';
}

export interface VbaStructuralAnalysisOptions {
    /**
     * Returns true for physical source lines that belong to a proven-inactive
     * conditional-compilation branch. Preprocessor lines are still analyzed so
     * #If/#Else/#End If balance remains checked. For an #ElseIf or #Else line
     * it answers for the arm that line ends, as the line-start query of the
     * conditional activity tracker does.
     */
    isInactiveLine?: (line: number) => boolean;
}

export type BlockKind =
    | 'Sub' | 'Function' | 'Property'
    | 'If' | 'With' | 'Select' | 'Type' | 'Enum'
    | 'For' | 'Do' | 'While' | 'PreprocessorIf';

export interface OpenBlock {
    kind: BlockKind;
    /** 0-based physical line of the opener. */
    line: number;
    /** Friendly descriptor, e.g. "Sub Foo" or "If". */
    label: string;
    /** Arms of the `#If` chains enclosing the opener, outermost first. */
    branch?: readonly ConditionalArm[];
}

/** One arm of one `#If` chain: which chain, and which of its arms. */
interface ConditionalArm {
    chain: number;
    arm: number;
}

/**
 * Whether two arm paths disagree about which arm of a chain they are in. Such
 * blocks are alternatives: at most one of them is ever compiled, so a second
 * opener is a restatement of the first rather than a new block that needs its
 * own closer (github.com/WilliamSmithEdward/xlide_vscode/issues/58).
 */
function armsDiverge(
    a: readonly ConditionalArm[] | undefined,
    b: readonly ConditionalArm[] | undefined,
): boolean {
    for (const outer of a ?? []) {
        for (const inner of b ?? []) {
            if (outer.chain === inner.chain) {
                return outer.arm !== inner.arm;
            }
        }
    }
    return false;
}

interface ColumnSpan {
    startCol: number;
    endCol: number;
}

interface ModuleDeclarationInProcedureHit {
    label: string;
    span: ColumnSpan;
}

/** The closing phrase expected for each block kind. */
export const CLOSE_PHRASE: Record<BlockKind, string> = {
    Sub: 'End Sub',
    Function: 'End Function',
    Property: 'End Property',
    If: 'End If',
    With: 'End With',
    Select: 'End Select',
    Type: 'End Type',
    Enum: 'End Enum',
    For: 'Next',
    Do: 'Loop',
    While: 'Wend',
    PreprocessorIf: '#End If',
};

/** The opener keyword shown when a stray closer has no match. */
const OPEN_WORD: Record<BlockKind, string> = {
    Sub: 'Sub',
    Function: 'Function',
    Property: 'Property',
    If: 'If',
    With: 'With',
    Select: 'Select Case',
    Type: 'Type',
    Enum: 'Enum',
    For: 'For',
    Do: 'Do',
    While: 'While',
    PreprocessorIf: '#If',
};

/** Detects a block closer on a stripped, trimmed logical line. */
export function matchCloser(t: string): BlockKind | undefined {
    if (/^#\s*End\s*If\b/i.test(t) || /^#\s*EndIf\b/i.test(t)) { return 'PreprocessorIf'; }
    const end = /^End\s+(Sub|Function|Property|If|With|Select|Type|Enum)\b/i.exec(t);
    if (end) {
        const w = end[1].toLowerCase();
        if (w === 'sub') { return 'Sub'; }
        if (w === 'function') { return 'Function'; }
        if (w === 'property') { return 'Property'; }
        if (w === 'if') { return 'If'; }
        if (w === 'with') { return 'With'; }
        if (w === 'select') { return 'Select'; }
        if (w === 'type') { return 'Type'; }
        return 'Enum';
    }
    // MS-VBAL 5.4.2.8 closes a block If with `End If` or the one word `EndIf`.
    if (/^EndIf\b/i.test(t)) { return 'If'; }
    if (/^Loop\b/i.test(t)) { return 'Do'; }
    if (/^Wend\b/i.test(t)) { return 'While'; }
    return undefined;
}

/** A line ending in the keyword Then; `d.Then` and `d!Then` end in a member. */
const BLOCK_IF_END_RE = /(?<![.!])\bThen\s*$/i;

/**
 * The block a one-line If opens in its Then or Else tail: the segment after
 * the last top-level `Then`/`Else` of `If ... Then With c` or
 * `If ... Then x = 1 Else For i = 1 To 2` (MS-VBAL 5.4.2.9; issue #128). Only
 * the loop, With and Select openers count: a nested `If ... Then` in a tail
 * is itself a one-line If.
 */
function singleLineIfTailOpener(t: string): OpenBlock | undefined {
    if (!/^(?:If|Else)\b/i.test(t) || BLOCK_IF_END_RE.test(t)) { return undefined; }
    // `With d.Else` ends in a member named Else, not the keyword (issue #1496).
    const parts = t.split(/(?<![.!])\b(?:Then|Else)\b/i);
    const tail = parts[parts.length - 1].trim();
    if (!tail || /^If\b/i.test(tail)) { return undefined; }
    const opener = matchOpener(tail);
    return opener && !isProcedureBlockKind(opener.kind) && opener.kind !== 'If' && opener.kind !== 'PreprocessorIf' ? opener : undefined;
}

/**
 * True when a string literal follows the trailing `Then` of an `If` line (for
 * example `If True Then "orphan"`). `stripVba` blanks string literals to
 * spaces, which otherwise makes such a malformed one-line `If` look like a
 * block `If` ending in `Then` and triggers a phantom `missing-block-closer`.
 */
function hasStringLiteralAfterThen(
    physical: readonly string[],
    stripped: readonly string[],
    startLine: number,
): boolean {
    let endLine = startLine;
    while (endLine + 1 < stripped.length && /\s_[ \t]*$/.test(stripped[endLine])) {
        endLine++;
    }
    for (let line = endLine; line >= startLine; line--) {
        const s = stripped[line];
        const m = /(?<![.!])\bThen\b/gi;
        let last: RegExpExecArray | null = null;
        let cur: RegExpExecArray | null;
        while ((cur = m.exec(s)) !== null) {
            last = cur;
        }
        if (last) {
            const rest = (physical[line] ?? '').slice(last.index + last[0].length).trimStart();
            if (rest.startsWith('"')) {
                return true;
            }
            for (let next = line + 1; next <= endLine; next++) {
                if ((physical[next] ?? '').trimStart().startsWith('"')) {
                    return true;
                }
            }
            return false;
        }
    }
    return false;
}

/** Detects a block opener on a stripped, trimmed logical line. */
export function matchOpener(t: string): OpenBlock | undefined {
    let m: RegExpExecArray | null;
    if (/^#\s*If\b/i.test(t)) { return { kind: 'PreprocessorIf', line: 0, label: '#If' }; }
    // \p{L}: VBA procedure/type names may use any locale letter; the old
    // ASCII class made `Sub Proverka()` written in Cyrillic invisible here,
    // so its End Sub reported as unmatched - a false error on Russian code.
    // \p{M} because Thai and Devanagari names are a base letter plus a
    // combining mark, and truncating at the mark captured only half the name.
    //
    // The class deliberately does NOT require a valid identifier START here.
    // Block matching asks whether a block opened, and `Public Sub 1Bad()`
    // opens one: the name is wrong, which invalid-identifier-start already
    // reports on that very line. Refusing to see the header made its `End
    // Sub` report as an orphan too - two findings for one mistake, the second
    // naming a line where nothing is wrong.
    m = /^(?:(?:Public|Private|Friend|Global)\s+(?:Static\s+)?|Static\s+(?:(?:Public|Private|Friend|Global)\s+)?)?(Sub|Function)\s+([\p{L}\p{M}\p{N}_]+)/iu.exec(t);
    if (m) {
        const kind = (/^sub$/i.test(m[1]) ? 'Sub' : 'Function') as BlockKind;
        return { kind, line: 0, label: `${kind} ${m[2]}` };
    }
    m = /^(?:(?:Public|Private|Friend|Global)\s+(?:Static\s+)?|Static\s+(?:(?:Public|Private|Friend|Global)\s+)?)?Property\s+(Get|Let|Set)\s+([\p{L}\p{M}\p{N}_]+)/iu.exec(t);
    if (m) { return { kind: 'Property', line: 0, label: `Property ${m[2]}` }; }
    m = /^(?:(?:Public|Private|Global)\s+)?Type\s+([\p{L}\p{M}\p{N}_]+)/iu.exec(t);
    if (m) { return { kind: 'Type', line: 0, label: `Type ${m[1]}` }; }
    m = /^(?:(?:Public|Private|Global)\s+)?Enum\s+([\p{L}\p{M}\p{N}_]+)/iu.exec(t);
    if (m) { return { kind: 'Enum', line: 0, label: `Enum ${m[1]}` }; }
    if (/^Select\s+Case\b/i.test(t)) { return { kind: 'Select', line: 0, label: 'Select Case' }; }
    if (/^If\b/i.test(t) && BLOCK_IF_END_RE.test(t)) { return { kind: 'If', line: 0, label: 'If' }; }
    if (/^For\b/i.test(t)) { return { kind: 'For', line: 0, label: 'For' }; }
    if (/^Do\b/i.test(t)) { return { kind: 'Do', line: 0, label: 'Do' }; }
    if (/^While\b/i.test(t)) { return { kind: 'While', line: 0, label: 'While' }; }
    if (/^With\b/i.test(t)) { return { kind: 'With', line: 0, label: 'With' }; }
    return undefined;
}

function fullLineProblem(
    physical: string[], line: number, message: string, severity: 'error' | 'warning',
    details: Pick<VbaStructuralDiagnostic, 'code' | 'expectedClose' | 'insertLine' | 'expectedCloseReplacement'> = {},
    span = defaultDiagnosticColumnSpan(physical[line] ?? ''),
): VbaStructuralDiagnostic {
    return {
        line,
        startCol: span.startCol,
        endCol: span.endCol,
        message,
        severity,
        ...details,
    };
}

function defaultDiagnosticColumnSpan(raw: string): ColumnSpan {
    const startCol = raw.length - raw.trimStart().length;
    return {
        startCol,
        endCol: Math.max(raw.length, startCol + 1),
    };
}

function blockOpenerColumnSpan(raw: string, kind: BlockKind): ColumnSpan | undefined {
    const stripped = stripVba(raw);
    switch (kind) {
        case 'Sub':
            return capturedColumnSpan(stripped, /^(\s*)(?:(?:Public|Private|Friend|Global)\s+(?:Static\s+)?|Static\s+(?:(?:Public|Private|Friend|Global)\s+)?)?(Sub)\b/i);
        case 'Function':
            return capturedColumnSpan(stripped, /^(\s*)(?:(?:Public|Private|Friend|Global)\s+(?:Static\s+)?|Static\s+(?:(?:Public|Private|Friend|Global)\s+)?)?(Function)\b/i);
        case 'Property':
            return capturedColumnSpan(stripped, /^(\s*)(?:(?:Public|Private|Friend|Global)\s+(?:Static\s+)?|Static\s+(?:(?:Public|Private|Friend|Global)\s+)?)?(Property\s+(?:Get|Let|Set))\b/i);
        case 'If':
            return capturedColumnSpan(stripped, /^(\s*)(If)\b/i);
        case 'With':
            return capturedColumnSpan(stripped, /^(\s*)(With)\b/i);
        case 'Select':
            return capturedColumnSpan(stripped, /^(\s*)(Select\s+Case)\b/i);
        case 'Type':
            return capturedColumnSpan(stripped, /^(\s*)(?:(?:Public|Private|Global)\s+)?(Type)\b/i);
        case 'Enum':
            return capturedColumnSpan(stripped, /^(\s*)(?:(?:Public|Private|Global)\s+)?(Enum)\b/i);
        case 'For':
            return capturedColumnSpan(stripped, /^(\s*)(For(?:\s+Each)?)\b/i);
        case 'Do':
            return capturedColumnSpan(stripped, /^(\s*)(Do(?:\s+(?:While|Until))?)\b/i);
        case 'While':
            return capturedColumnSpan(stripped, /^(\s*)(While)\b/i);
        case 'PreprocessorIf':
            return capturedColumnSpan(stripped, /^(\s*)(#\s*If)\b/i);
    }
}

function blockCloserColumnSpan(raw: string, kind: BlockKind): ColumnSpan | undefined {
    const stripped = stripVba(raw);
    switch (kind) {
        case 'Sub':
            return capturedColumnSpan(stripped, /^(\s*)(End\s+Sub)\b/i);
        case 'Function':
            return capturedColumnSpan(stripped, /^(\s*)(End\s+Function)\b/i);
        case 'Property':
            return capturedColumnSpan(stripped, /^(\s*)(End\s+Property)\b/i);
        case 'If':
            return capturedColumnSpan(stripped, /^(\s*)(End\s+If|EndIf)\b/i);
        case 'With':
            return capturedColumnSpan(stripped, /^(\s*)(End\s+With)\b/i);
        case 'Select':
            return capturedColumnSpan(stripped, /^(\s*)(End\s+Select)\b/i);
        case 'Type':
            return capturedColumnSpan(stripped, /^(\s*)(End\s+Type)\b/i);
        case 'Enum':
            return capturedColumnSpan(stripped, /^(\s*)(End\s+Enum)\b/i);
        case 'For':
            return capturedColumnSpan(stripped, /^(\s*)(Next)\b/i);
        case 'Do':
            return capturedColumnSpan(stripped, /^(\s*)(Loop)\b/i);
        case 'While':
            return capturedColumnSpan(stripped, /^(\s*)(Wend)\b/i);
        case 'PreprocessorIf':
            return capturedColumnSpan(stripped, /^(\s*)(#\s*End\s*If|#\s*EndIf)\b/i);
    }
}

function preprocessorBranchColumnSpan(raw: string): ColumnSpan | undefined {
    return capturedColumnSpan(stripVba(raw), /^(\s*)(#\s*ElseIf|#\s*Else)\b/i);
}

function moduleDeclarationInProcedureHit(raw: string): ModuleDeclarationInProcedureHit | undefined {
    const stripped = stripVba(raw);
    const procedure = capturedColumnSpan(
        stripped,
        /^(\s*)(?:(?:Public|Private|Friend|Global)\s+(?:Static\s+)?|Static\s+(?:(?:Public|Private|Friend|Global)\s+)?)?(Sub|Function)\b/i,
    );
    if (procedure) {
        return { label: 'Procedure declarations', span: procedure };
    }

    const property = capturedColumnSpan(
        stripped,
        /^(\s*)(?:(?:Public|Private|Friend|Global)\s+(?:Static\s+)?|Static\s+(?:(?:Public|Private|Friend|Global)\s+)?)?(Property\s+(?:Get|Let|Set))\b/i,
    );
    if (property) {
        return { label: 'Procedure declarations', span: property };
    }

    const typeDeclaration = capturedColumnSpan(
        stripped,
        /^(\s*)(?:(?:Public|Private|Global)\s+)?(Type)\b/i,
    );
    if (typeDeclaration) {
        return { label: 'Type declarations', span: typeDeclaration };
    }

    const enumDeclaration = capturedColumnSpan(
        stripped,
        /^(\s*)(?:(?:Public|Private|Global)\s+)?(Enum)\b/i,
    );
    if (enumDeclaration) {
        return { label: 'Enum declarations', span: enumDeclaration };
    }

    const declare = capturedColumnSpan(
        stripped,
        /^(\s*)(?:(?:Public|Private)\s+)?(Declare)\b/i,
    );
    if (declare) {
        return { label: 'Declare statements', span: declare };
    }

    return undefined;
}

function activeProcedureBlock(stack: OpenBlock[]): OpenBlock | undefined {
    for (let i = stack.length - 1; i >= 0; i--) {
        const block = stack[i];
        if (block.kind === 'Sub' || block.kind === 'Function' || block.kind === 'Property') {
            return block;
        }
    }
    return undefined;
}

function isProcedureBlockKind(kind: BlockKind): boolean {
    return kind === 'Sub' || kind === 'Function' || kind === 'Property';
}

/** A comment-stripped line that starts a procedure: `Public Sub Main()`, `Property Get X()`. */
const PROCEDURE_HEADER_LINE = /^\s*(?:(?:Public|Private|Friend|Static)\s+)*(?:Sub|Function|Property)\s+[A-Za-z_\[]/i;

/** A comment-stripped line that closes a procedure. */
const PROCEDURE_END_LINE = /^\s*End\s+(?:Sub|Function|Property)\b/i;

/**
 * A comment-stripped line that can be no member of a Type or an Enum: a
 * declaration, a procedure header, an Option or a directive. A member is a
 * name, with `As` or `=` after it.
 */
const NO_MEMBER_LINE = /^\s*(?:(?:Public|Private|Friend|Global|Static)\s+[A-Za-z_\[]|(?:Sub|Function|Property|Dim|Const|Declare|Type|Enum|Event|Option|Implements)\s+(?!As\b)[A-Za-z_\[]|#)/i;

/**
 * Whether this opener restates the block already open, from a different arm of
 * the same `#If` chain.
 *
 * VBA lets the arms of a chain open a block differently - `With Sheet1` in one
 * and `With Sheet2` in the other, or `If x > 0` against `If x >= 0` - with a
 * single closer below the `#End If`. Only one arm compiles, so only one opener
 * is real. This used to test same-kind-and-same-label instead of the arm, which
 * both missed every opener that differs between arms (a phantom
 * missing-block-closer) and wrongly merged two identical openers inside ONE arm
 * (a real missing closer, unreported).
 */
function isConditionalAlternativeOpener(
    stack: readonly OpenBlock[],
    branch: readonly ConditionalArm[],
): boolean {
    const active = stack[stack.length - 1];
    return !!active && armsDiverge(active.branch, branch);
}

// Inside a Type, a word and an As clause with a type is a member whatever the
// word: `Next As Long` closes nothing and `With As New Collection` opens
// nothing (VBE oracle reserved_member_name_*). `Type As` is a member as before.
function isTypeFieldInsideType(stack: readonly OpenBlock[], text: string): boolean {
    return stack[stack.length - 1]?.kind === 'Type' &&
        /^(?:Type\s+As\b|[\p{L}\p{M}\p{N}_]+\s+As\s+(?:New\s+|(?!New(?:\s|$)))(?:[\p{L}_]|\[[^\]]))/iu.test(text.trim());
}

function isPreprocessorLine(trimmed: string): boolean {
    return /^#\s*(?:Const|If|ElseIf|Else|End\s*If|EndIf)\b/i.test(trimmed);
}

function capturedColumnSpan(stripped: string, pattern: RegExp): ColumnSpan | undefined {
    const match = pattern.exec(stripped);
    if (!match) {
        return undefined;
    }
    const prefix = match[1] ?? '';
    const text = match[2] ?? match[0].slice(prefix.length);
    const startCol = prefix.length + match[0].slice(prefix.length).indexOf(text);
    return {
        startCol,
        endCol: startCol + text.length,
    };
}

/**
 * Performs structural block-balance analysis on VBA source, reporting:
 *  - openers with no matching closer (missing `End Sub`, `Next`, ...),
 *  - closers with no matching opener (stray `End If`, `Loop`, ...),
 *  - mismatched nesting (an inner block left unclosed).
 */
export function analyzeVbaStructure(
    source: string,
    options: VbaStructuralAnalysisOptions = {},
): VbaStructuralDiagnostic[] {
    const physical = source.split(/\r\n|\r|\n/);
    const { stripped, logical } = toLogicalLines(source);
    const stack: OpenBlock[] = [];
    // One entry per open `#If`, carrying which arm of it we are currently in.
    // endHeight: the block-stack height when the first arm that was read ended;
    // a closer in a later arm that would go below it restates that arm's closer
    // (issue #130).
    const preprocessorStack: Array<{ line: number; chain: number; arm: number; endHeight?: number; inProcedure?: boolean }> = [];
    let conditionalChains = 0;
    const currentBranch = (): ConditionalArm[] =>
        preprocessorStack.map((frame) => ({ chain: frame.chain, arm: frame.arm }));
    const problems: VbaStructuralDiagnostic[] = [];
    // A directive line holding a Rem is no directive to the VBE (issue
    // #1321): an #If, #ElseIf, #Else or #End If one opens, continues and
    // closes nothing, and a #Const one is skipped like the rest.
    const remStarts = remDirectiveStarts(source);
    // Nor is one a statement colon follows (issue #1323); on that line no `#`
    // segment is a directive.
    const colonStarts = colonDirectiveStarts(source);
    const lineStarts = remStarts.size > 0 || colonStarts.size > 0 ? lineStartOffsets(source) : [];
    // True when physical line `i` runs on into the next through ` _`.
    const continues = (i: number): boolean => /\s_[ \t]*$/.test(stripped[i] ?? '') && /\s_[ \t]*$/.test(physical[i] ?? '');
    // Keyed by the logical line's first physical line, which a bare ` _` line
    // before the `#` moves up.
    const logicalLineOf = (offset: number): number => {
        let line = lineIndexOf(lineStarts, offset);
        while (line > 0 && continues(line - 1)) {
            line--;
        }
        return line;
    };
    const remDirectiveLines = new Set([...remStarts].map(logicalLineOf));
    const colonDirectiveLines = new Set([...colonStarts].map(logicalLineOf));
    // The first character of the logical line starting at `line`, past blanks
    // and bare ` _` lines. The colon segments drop an empty one, so `: #If`
    // reaches the loop as a first segment (issue #1331).
    const logicalLineHead = (line: number): string => {
        for (let i = line; i < stripped.length; i++) {
            const text = stripped[i] ?? '';
            const continued = continues(i);
            const body = (continued ? text.replace(/\s_[ \t]*$/, '') : text).trim();
            if (body || !continued) {
                return body.charAt(0);
            }
        }
        return '';
    };

    const closeOne = (closerKind: BlockKind, line: number, closerWord: string): void => {
        let idx = -1;
        for (let k = stack.length - 1; k >= 0; k--) {
            if (stack[k].kind === closerKind) { idx = k; break; }
        }
        if (idx === -1) {
            const top = stack[stack.length - 1];
            if (top && isProcedureBlockKind(top.kind) && isProcedureBlockKind(closerKind)) {
                // A Sub closes with End Sub only, and a Function with End Function:
                // the VBE refuses another procedure closer there, "Expected End Sub"
                // or "Expected End Function". A Property takes any of the three
                // (issue #1726, measured in Excel, Word, PowerPoint and Access
                // 16.0), so there it is a style warning. Either way the procedure
                // is closed (stack.pop below), and the quick fix swaps the keyword.
                const refused = top.kind !== 'Property';
                const closerSpan = blockCloserColumnSpan(physical[line] ?? '', closerKind);
                problems.push(fullLineProblem(
                    physical, top.line,
                    refused
                        ? `Procedure '${top.label}' is closed with '${CLOSE_PHRASE[closerKind]}'; a ${top.kind} closes with '${CLOSE_PHRASE[top.kind]}'. This is a VBE compile error: Expected ${CLOSE_PHRASE[top.kind]}.`
                        : `Procedure '${top.label}' is closed with '${CLOSE_PHRASE[closerKind]}'; use '${CLOSE_PHRASE[top.kind]}' to match the opening keyword.`,
                    refused ? 'error' : 'warning',
                    {
                        code: 'mismatched-end-keyword',
                        expectedClose: CLOSE_PHRASE[top.kind],
                        insertLine: line,
                        expectedCloseReplacement: closerSpan
                            ? {
                                line,
                                startCol: closerSpan.startCol,
                                endCol: closerSpan.endCol,
                                text: CLOSE_PHRASE[top.kind],
                            }
                            : undefined,
                    },
                    blockOpenerColumnSpan(physical[top.line] ?? '', top.kind),
                ));
                stack.pop();
                return;
            }
            problems.push(fullLineProblem(
                physical, line,
                `'${closerWord}' has no matching '${OPEN_WORD[closerKind]}'.`,
                'error',
                { code: 'unmatched-block-closer' },
                blockCloserColumnSpan(physical[line] ?? '', closerKind),
            ));
            return;
        }
        // Anything above the matched opener was never closed.
        for (let k = stack.length - 1; k > idx; k--) {
            const open = stack[k];
            problems.push(fullLineProblem(
                physical, open.line,
                `Missing '${CLOSE_PHRASE[open.kind]}' for '${open.label}'.`,
                'error',
                {
                    code: 'missing-block-closer',
                    expectedClose: CLOSE_PHRASE[open.kind],
                    insertLine: line,
                },
                blockOpenerColumnSpan(physical[open.line] ?? '', open.kind),
            ));
        }
        stack.length = idx;
    };

    let previousLine = -1;
    for (const ll of logical) {
        const firstOnLine = ll.line !== previousLine;
        previousLine = ll.line;
        // A line number ahead of the statement (`10  For i = 1 To 3`, as MZ-Tools
        // writes for Erl) is a label, not part of the block keyword (issue #131).
        const raw = ll.text.trim();
        const t = raw.replace(/^\d+(?:\s+|$)/, '');
        // A directive starts its logical line: after a colon, a label or a
        // line number a `#` is none, and opens and closes nothing (issue
        // #1331, measured in Excel 16.0).
        const misplaced = (): boolean => !firstOnLine || logicalLineHead(ll.line) !== '#';
        if (!t || (t.startsWith('#') && (misplaced() || remDirectiveLines.has(ll.line) || colonDirectiveLines.has(ll.line)))) { continue; }
        if (options.isInactiveLine?.(ll.line) && !isPreprocessorLine(t)) {
            continue;
        }

        if (/^#\s*If\b/i.test(t)) {
            preprocessorStack.push({ line: ll.line, chain: conditionalChains++, arm: 0, inProcedure: activeProcedureBlock(stack) !== undefined });
            continue;
        }

        const preprocessorBranch = /^(#\s*ElseIf|#\s*Else)\b/i.exec(t);
        if (preprocessorBranch) {
            if (preprocessorStack.length === 0) {
                problems.push(fullLineProblem(
                    physical, ll.line,
                    `'${preprocessorBranch[1].replace(/\s+/g, ' ')}' has no matching '#If'.`,
                    'error',
                    { code: 'unmatched-block-closer' },
                    preprocessorBranchColumnSpan(physical[ll.line] ?? ''),
                ));
            } else {
                const frame = preprocessorStack[preprocessorStack.length - 1];

                // A skipped arm ran none of its closers, so it sets no height.
                if (frame.endHeight === undefined && !options.isInactiveLine?.(ll.line)) {
                    frame.endHeight = stack.length;
                }

                frame.arm += 1;
            }
            continue;
        }

        if (/^#\s*End\s*If\b/i.test(t) || /^#\s*EndIf\b/i.test(t)) {
            if (preprocessorStack.length === 0) {
                problems.push(fullLineProblem(
                    physical, ll.line,
                    `'#End If' has no matching '#If'.`,
                    'error',
                    { code: 'unmatched-block-closer' },
                    blockCloserColumnSpan(physical[ll.line] ?? '', 'PreprocessorIf'),
                ));
            } else {
                preprocessorStack.pop();
            }
            continue;
        }

        // Only one arm of a chain is compiled: a closer in a later arm that
        // would take the stack below where the first read arm left it is the
        // same closer restated (issue #130: `End If` written in both arms).
        const restated = (): boolean => {
            const endHeight = preprocessorStack[preprocessorStack.length - 1]?.endHeight;
            return endHeight !== undefined && stack.length - 1 < endHeight;
        };

        if (isTypeFieldInsideType(stack, t)) {
            continue;
        }

        if (/^Next\b/i.test(t)) {
            const rest = t.replace(/^Next\b/i, '').trim();
            const count = rest === '' ? 1 : rest.split(',').length;
            for (let n = 0; n < count; n++) { if (!restated()) { closeOne('For', ll.line, 'Next'); } }
            continue;
        }

        const closer = matchCloser(t);
        if (closer) {
            const word = closer === 'PreprocessorIf'
                ? '#End If'
                : /^End\b/i.test(t)
                    ? `End ${closer === 'Select' ? 'Select' : closer}`
                    : t.split(/\s+/)[0];
            if (!restated()) { closeOne(closer, ll.line, word); }
            continue;
        }

        // A one-line If can hold a whole block after Then or Else, joined by
        // colons: `If a Then With c: .Add 1: End With` (issue #128, measured in
        // Excel 16.0). The closers arrive as their own colon segments, so the
        // opener in the tail must open a block here too.
        const rawOpener = matchOpener(t) ?? singleLineIfTailOpener(t);
        const opener = rawOpener?.kind === 'If' && hasStringLiteralAfterThen(physical, stripped, ll.line)
            ? undefined
            : rawOpener;
        const branch = currentBranch();
        const isConditionalAlternativeHeader = !!opener &&
            isConditionalAlternativeOpener(stack, branch);
        const activeProcedure = activeProcedureBlock(stack);
        if (activeProcedure) {
            const declaration = moduleDeclarationInProcedureHit(physical[ll.line] ?? '');
            const procedureIndent = leadingWhitespace(physical[activeProcedure.line] ?? '').length;
            // Compare the two LINES' indents. declaration.span.startCol is the
            // column of the keyword, which for `Public Function` is 7 even at
            // column 1 - so an unindented procedure header after an unclosed
            // one used to read as nested, and every later procedure in the
            // module was reported (issue #40: 7,199 findings for one typo).
            // A header at the same indent is instead the resynchronisation
            // point VBA itself guarantees: procedures cannot nest, so the
            // previous one ended and its missing-closer is the whole story.
            const declarationIndent = leadingWhitespace(physical[ll.line] ?? '').length;
            if (declaration && !isConditionalAlternativeHeader && declarationIndent > procedureIndent) {
                problems.push(fullLineProblem(
                    physical,
                    ll.line,
                    `${declaration.label} must appear in the module declarations section, not inside a procedure.`,
                    'error',
                    { code: 'module-declaration-in-procedure' },
                    declaration.span,
                ));
            }
        }

        if (opener) {
            if (isConditionalAlternativeHeader) {
                continue;
            }
            stack.push({ ...opener, line: ll.line, branch });
        }
    }

    // Where the closer of a block still open at the end of the module goes
    // (issue #1724): before the line that ends it, else at the module's end.
    // The closer of an unclosed Sub put after the next procedure's End Sub,
    // or an End Type after it, leaves the module refused as it was.
    const firstLineAfter = (from: number, ends: RegExp): number | undefined => {
        for (let i = from + 1; i < stripped.length; i++) {
            if (!continues(i - 1) && ends.test(stripped[i] ?? '')) {
                // Above the comment lines that sit on the line, and the blank
                // lines above those, so the closer follows the block's last line.
                let line = i;
                while (line - 1 > from && (physical[line - 1] ?? '').trim() !== '' && (stripped[line - 1] ?? '').trim() === '') { line--; }
                while (line - 1 > from && (physical[line - 1] ?? '').trim() === '') { line--; }
                return line;
            }
        }
        return undefined;
    };
    const closerLine = (open: OpenBlock): number => {
        if (isProcedureBlockKind(open.kind)) {
            return firstLineAfter(open.line, PROCEDURE_HEADER_LINE) ?? physical.length;
        }
        return open.kind === 'Type' || open.kind === 'Enum' ? firstLineAfter(open.line, NO_MEMBER_LINE) ?? physical.length : physical.length;
    };
    for (const open of stack) {
        problems.push(fullLineProblem(
            physical, open.line,
            `Missing '${CLOSE_PHRASE[open.kind]}' for '${open.label}'.`,
            'error',
            {
                code: 'missing-block-closer',
                expectedClose: CLOSE_PHRASE[open.kind],
                insertLine: closerLine(open),
            },
            blockOpenerColumnSpan(physical[open.line] ?? '', open.kind),
        ));
    }
    for (const { line, inProcedure } of preprocessorStack) {
        problems.push(fullLineProblem(
            physical, line,
            `Missing '${CLOSE_PHRASE.PreprocessorIf}' for '#If'.`,
            'error',
            {
                code: 'missing-block-closer',
                expectedClose: CLOSE_PHRASE.PreprocessorIf,
                // Inside a procedure, before the line that closes it.
                insertLine: (inProcedure ? firstLineAfter(line, PROCEDURE_END_LINE) : undefined) ?? physical.length,
            },
            blockOpenerColumnSpan(physical[line] ?? '', 'PreprocessorIf'),
        ));
    }

    problems.sort((a, b) => a.line - b.line || a.startCol - b.startCol);
    return problems;
}
