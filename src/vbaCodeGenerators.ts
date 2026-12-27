// Smart VBA Code Generators and Declaration Alignment (pure TypeScript).
//
// Zero vscode or Node imports so all generators work identically in desktop,
// VS Code Web, and Vitest:
//   1. Wrap Procedure in Error Handler (with optional Excel Application state guard).
//   2. Generate Property Get / Let / Set accessors from Private / Dim class fields.
//   3. Ensure Option Explicit (preserving VERSION/BEGIN/END and Attribute VB_* headers).
//   4. Align `As` clauses across contiguous declarations, Type blocks, and multi-line
//      procedure parameter lists using Unicode East Asian Fullwidth visual columns.

import { stripVbaLineStringsAndComments, VBA_PROC_END_RE, VBA_PROC_START_RE } from './vbaCallGraph';
import { detectEol, isVbaAttributeLine, vbaHeaderBlockEnd } from './vbaSourceScan';

export interface RefactorTextResult {
    changed: boolean;
    source: string;
    reason?: string;
}

type StateGuardHost = 'excel' | 'word' | 'powerpoint' | 'access';

export interface WrapErrorHandlerOptions {
    /** Save and restore Excel ScreenUpdating, EnableEvents, and Calculation state. */
    guardExcelState?: boolean;
    /** Save and restore Application state appropriate for the given Office host. */
    stateGuardHost?: StateGuardHost;
    /** Indentation unit used for generated statements (default 4 spaces). */
    indent?: string;
}

export interface AlignAsOptions {
    /** 1-based target visual column for declaration blocks (default 29). */
    declarationColumn?: number;
    /** Column increment when a declaration prefix does not fit (default 4). */
    columnStep?: number;
    /** Visual column width of a tab character (default 4). */
    tabSize?: number;
    /** Optional 1-based inclusive start line when aligning a selection. */
    startLine?: number;
    /** Optional 1-based inclusive end line when aligning a selection. */
    endLine?: number;
}

const VALUE_TYPES = new Set([
    'boolean',
    'byte',
    'currency',
    'date',
    'decimal',
    'double',
    'integer',
    'long',
    'longlong',
    'longptr',
    'single',
    'string',
    'variant',
]);

function findEnclosingProcedure(
    lines: readonly string[],
    line1Based: number,
): { startIdx: number; headerEndIdx: number; endIdx: number; kind: string; name: string } | null {
    if (lines.length === 0 || line1Based < 1) {
        return null;
    }
    let startIdx = -1;
    let kind = '';
    let name = '';
    const clampedIdx = Math.min(lines.length - 1, Math.max(0, line1Based - 1));
    for (let i = clampedIdx; i >= 0; i--) {
        const cleaned = stripVbaLineStringsAndComments(lines[i] ?? '');
        if (i < clampedIdx && VBA_PROC_END_RE.test(cleaned)) {
            return null;
        }
        const m = cleaned.match(VBA_PROC_START_RE);
        if (m?.[3]) {
            startIdx = i;
            const k = (m[2] ?? 'Sub').toLowerCase();
            kind = k.startsWith('property') ? 'Property' : k === 'function' ? 'Function' : 'Sub';
            name = m[3];
            break;
        }
    }
    if (startIdx < 0) return null;

    // Walk past multiline `_` signature continuations.
    let headerEndIdx = startIdx;
    while (
        headerEndIdx + 1 < lines.length &&
        /[ \t]_$/.test(stripVbaLineStringsAndComments(lines[headerEndIdx] ?? '').trimEnd())
    ) {
        headerEndIdx++;
    }

    let endIdx = -1;
    for (let i = headerEndIdx + 1; i < lines.length; i++) {
        if (VBA_PROC_END_RE.test(stripVbaLineStringsAndComments(lines[i] ?? ''))) {
            endIdx = i;
            break;
        }
    }
    if (endIdx < 0) return null;

    return { startIdx, headerEndIdx, endIdx, kind, name };
}

/** Replaces every `Exit <kind>` match outside strings/comments using exact column offsets. */
function rewriteExitStatements(rawLine: string, exitStmtRe: RegExp): string {
    const cleaned = stripVbaLineStringsAndComments(rawLine);
    exitStmtRe.lastIndex = 0;
    const spans: { start: number; end: number }[] = [];
    let m: RegExpExecArray | null;
    while ((m = exitStmtRe.exec(cleaned)) !== null) {
        spans.push({ start: m.index, end: m.index + m[0].length });
    }
    if (spans.length === 0) {
        return rawLine;
    }
    let out = rawLine;
    for (let i = spans.length - 1; i >= 0; i--) {
        const span = spans[i]!;
        out = out.slice(0, span.start) + 'GoTo CleanExit' + out.slice(span.end);
    }
    return out;
}

/**
 * Wraps the procedure enclosing `line1Based` (1-based) in a structured
 * `On Error GoTo ErrHandler` / `CleanExit:` scaffold. Idempotent when an
 * `On Error GoTo <label>` handler is already present.
 */
export function wrapProcedureInErrorHandler(
    source: string,
    line1Based: number,
    options: WrapErrorHandlerOptions = {},
): RefactorTextResult {
    const eol = detectEol(source);
    const lines = source.split(/\r\n|\r|\n/);
    const proc = findEnclosingProcedure(lines, line1Based);
    if (!proc) {
        return { changed: false, source, reason: 'no-procedure' };
    }

    const bodyLines = lines.slice(proc.headerEndIdx + 1, proc.endIdx);
    // Idempotent: skip if an On Error GoTo <label> handler already exists.
    if (
        bodyLines.some((l) =>
            /\bOn\s+Error\s+GoTo\s+[\p{L}_]/iu.test(stripVbaLineStringsAndComments(l)),
        )
    ) {
        return { changed: false, source, reason: 'already-handled' };
    }

    const exitStmtRe = new RegExp(`\\bExit\\s+${proc.kind}\\b`, 'gi');
    const rewrittenBody = bodyLines.map((raw) => rewriteExitStatements(raw, exitStmtRe));

    const indent = options.indent ?? '    ';
    const guardHost: StateGuardHost | undefined =
        options.stateGuardHost ?? (options.guardExcelState ? 'excel' : undefined);
    const prologue: string[] = [];
    if (guardHost === 'excel') {
        prologue.push(
            `${indent}Dim prevScreenUpdating As Boolean: prevScreenUpdating = Application.ScreenUpdating`,
            `${indent}Dim prevEnableEvents As Boolean: prevEnableEvents = Application.EnableEvents`,
            `${indent}Dim prevCalc As XlCalculation: prevCalc = Application.Calculation`,
            `${indent}On Error GoTo ErrHandler`,
            `${indent}Application.ScreenUpdating = False`,
            `${indent}Application.EnableEvents = False`,
            `${indent}Application.Calculation = xlCalculationManual`,
        );
    } else if (guardHost === 'word') {
        prologue.push(
            `${indent}Dim prevScreenUpdating As Boolean: prevScreenUpdating = Application.ScreenUpdating`,
            `${indent}On Error GoTo ErrHandler`,
            `${indent}Application.ScreenUpdating = False`,
        );
    } else if (guardHost === 'powerpoint') {
        prologue.push(
            `${indent}Dim prevDisplayAlerts As PpAlertLevel: prevDisplayAlerts = Application.DisplayAlerts`,
            `${indent}On Error GoTo ErrHandler`,
            `${indent}Application.DisplayAlerts = ppAlertsNone`,
        );
    } else if (guardHost === 'access') {
        prologue.push(
            `${indent}On Error GoTo ErrHandler`,
            `${indent}Application.Echo False`,
        );
    } else {
        prologue.push(`${indent}On Error GoTo ErrHandler`);
    }

    const epilogue: string[] = ['', 'CleanExit:'];
    if (guardHost === 'excel') {
        epilogue.push(
            `${indent}Application.Calculation = prevCalc`,
            `${indent}Application.EnableEvents = prevEnableEvents`,
            `${indent}Application.ScreenUpdating = prevScreenUpdating`,
        );
    } else if (guardHost === 'word') {
        epilogue.push(`${indent}Application.ScreenUpdating = prevScreenUpdating`);
    } else if (guardHost === 'powerpoint') {
        epilogue.push(`${indent}Application.DisplayAlerts = prevDisplayAlerts`);
    } else if (guardHost === 'access') {
        epilogue.push(`${indent}Application.Echo True`);
    }
    epilogue.push(
        `${indent}Exit ${proc.kind}`,
        '',
        'ErrHandler:',
        `${indent}MsgBox "Error " & Err.Number & " in ${proc.name}: " & Err.Description, vbExclamation`,
        `${indent}Resume CleanExit`,
    );

    const next = [
        ...lines.slice(0, proc.headerEndIdx + 1),
        ...prologue,
        ...rewrittenBody,
        ...epilogue,
        ...lines.slice(proc.endIdx),
    ];

    return { changed: true, source: next.join(eol) };
}

function derivePropertyName(fieldName: string): string {
    const stripped = fieldName.replace(/^(?:m_|p_|_|m(?=\p{Lu}))/u, '');
    if (!stripped) return fieldName;
    const first = [...stripped][0] ?? '';
    return first.toUpperCase() + stripped.slice(first.length);
}

/**
 * Generates `Property Get` / `Property Let` (or `Property Set` for object types)
 * accessors for `Private` or `Dim` fields in lines `[startLine1Based..endLine1Based]`
 * (1-based inclusive). Skips fields that already have a matching property.
 */
export function generateClassProperties(
    source: string,
    startLine1Based: number,
    endLine1Based: number,
    indent = '    ',
): RefactorTextResult {
    const eol = detectEol(source);
    const lines = source.split(/\r\n|\r|\n/);
    const lo = Math.max(0, Math.min(startLine1Based, endLine1Based) - 1);
    const hi = Math.min(lines.length - 1, Math.max(startLine1Based, endLine1Based) - 1);

    // Collect existing property names so we never duplicate.
    const existingProps = new Set<string>();
    const existingPropRe =
        /^\s*(?:(?:Public|Private|Friend|Global|Static)\s+)*Property\s+(?:Get|Let|Set)\s+([\p{L}_][\p{L}\p{N}\p{M}_]*)(?![\p{L}\p{N}\p{M}_])/iu;
    for (const l of lines) {
        const pm = stripVbaLineStringsAndComments(l).match(existingPropRe);
        if (pm?.[1]) existingProps.add(pm[1].toLowerCase());
    }

    const fieldRe =
        /^\s*(?:Private|Dim)\s+([\p{L}_][\p{L}\p{N}\p{M}_]*)(?:\s+As\s+(?:New\s+)?([\p{L}_][\p{L}\p{N}\p{M}_.]*))?/iu;
    const blocks: string[] = [];

    for (let i = lo; i <= hi; i++) {
        const cleaned = stripVbaLineStringsAndComments(lines[i] ?? '');
        const m = cleaned.match(fieldRe);
        if (!m?.[1]) continue;
        const field = m[1];
        const typeName = m[2] ?? 'Variant';
        const propName = derivePropertyName(field);
        if (propName.toLowerCase() === field.toLowerCase()) continue;
        if (existingProps.has(propName.toLowerCase())) continue;
        existingProps.add(propName.toLowerCase());

        const isValue = VALUE_TYPES.has(typeName.toLowerCase());
        if (isValue) {
            blocks.push(
                [
                    `Public Property Get ${propName}() As ${typeName}`,
                    `${indent}${propName} = ${field}`,
                    `End Property`,
                    ``,
                    `Public Property Let ${propName}(ByVal value As ${typeName})`,
                    `${indent}${field} = value`,
                    `End Property`,
                ].join(eol),
            );
        } else {
            blocks.push(
                [
                    `Public Property Get ${propName}() As ${typeName}`,
                    `${indent}Set ${propName} = ${field}`,
                    `End Property`,
                    ``,
                    `Public Property Set ${propName}(ByVal value As ${typeName})`,
                    `${indent}Set ${field} = value`,
                    `End Property`,
                ].join(eol),
            );
        }
    }

    if (blocks.length === 0) {
        return { changed: false, source, reason: 'no-fields' };
    }

    const trimmedEnd = source.replace(/\s+$/, '');
    const next = `${trimmedEnd}${eol}${eol}${blocks.join(`${eol}${eol}`)}${eol}`;
    return { changed: true, source: next };
}

/**
 * Ensures a VBA module declares `Option Explicit` (idempotent; preserves leading
 * `VERSION ... BEGIN ... END` blocks and `Attribute VB_*` lines).
 */
export function ensureOptionExplicit(source: string): RefactorTextResult {
    const eol = detectEol(source);
    const lines = source.split(/\r\n|\r|\n/);

    for (const raw of lines) {
        const cleaned = stripVbaLineStringsAndComments(raw);
        if (/^\s*Option\s+Explicit\b/i.test(cleaned)) {
            return { changed: false, source, reason: 'already-present' };
        }
    }

    // Insert after any leading VERSION/BEGIN/END header block and Attribute VB_* lines.
    let insertAt = vbaHeaderBlockEnd(lines);
    while (
        insertAt < lines.length &&
        (isVbaAttributeLine(lines[insertAt] ?? '') || /^\s*Attribute\s+VB_/i.test(lines[insertAt] ?? ''))
    ) {
        insertAt++;
    }

    const next = [...lines.slice(0, insertAt), 'Option Explicit', ...lines.slice(insertAt)];
    return { changed: true, source: next.join(eol) };
}

// ---------------------------------------------------------------------------
// Visual column calculation & Align `As` Clauses
// ---------------------------------------------------------------------------

const COMBINING_ZERO_WIDTH_RE = /^[\p{Mn}\p{Me}]$/u;

/**
 * Returns true if `codePoint` is an East Asian Wide or Fullwidth character that
 * occupies 2 display columns in a monospace editor.
 */
export function isFullWidthCodePoint(codePoint: number): boolean {
    if (codePoint < 0x1100) {
        return false;
    }
    return (
        (codePoint >= 0x1100 && codePoint <= 0x115f) ||
        codePoint === 0x2329 ||
        codePoint === 0x232a ||
        (codePoint >= 0x2e80 && codePoint <= 0x303e) ||
        (codePoint >= 0x3040 && codePoint <= 0xa4cf) ||
        (codePoint >= 0xac00 && codePoint <= 0xd7a3) ||
        (codePoint >= 0xf900 && codePoint <= 0xfaff) ||
        (codePoint >= 0xfe10 && codePoint <= 0xfe19) ||
        (codePoint >= 0xfe30 && codePoint <= 0xfe6f) ||
        (codePoint >= 0xff00 && codePoint <= 0xff60) ||
        (codePoint >= 0xffe0 && codePoint <= 0xffe6) ||
        (codePoint >= 0x1f300 && codePoint <= 0x1f64f) ||
        (codePoint >= 0x1f900 && codePoint <= 0x1f9ff) ||
        (codePoint >= 0x20000 && codePoint <= 0x2fffd) ||
        (codePoint >= 0x30000 && codePoint <= 0x3fffd)
    );
}

/**
 * Computes the 1-based visual display column at 1-based UTF-16 position
 * `column1Based` in `line`, expanding tabs to `tabSize` stops and counting East
 * Asian Fullwidth/Wide characters as 2 columns and non-spacing combining marks
 * as 0 columns.
 */
export function visualColumnAt(line: string, column1Based: number, tabSize = 4): number {
    const safeTab = Math.max(1, Math.trunc(tabSize));
    const limit = Math.min(line.length, Math.max(0, column1Based - 1));
    let visualOffset = 0;
    let i = 0;
    while (i < limit) {
        const cp = line.codePointAt(i)!;
        const step = cp > 0xffff ? 2 : 1;
        if (cp === 0x09) {
            visualOffset += safeTab - (visualOffset % safeTab);
        } else if (isFullWidthCodePoint(cp)) {
            visualOffset += 2;
        } else if (!COMBINING_ZERO_WIDTH_RE.test(String.fromCodePoint(cp))) {
            visualOffset += 1;
        }
        i += step;
    }
    return visualOffset + 1;
}

interface ParsedAsLine {
    prefix: string;
    rest: string;
    asColumn: number;
}

const DEFAULT_DECLARATION_COLUMN = 29;
const DEFAULT_COLUMN_STEP = 4;
const DEFAULT_TAB_SIZE = 4;

const DECL_START_RE =
    /^([ \t]*)(?:(?:Private|Public|Global)\s+(?:Const|WithEvents)\s+|(?:Dim)\s+WithEvents\s+|(?:ReDim)\s+(?:Preserve\s+)?|(?:Dim|Private|Public|Global|Static|Const)\s+)/i;
const NON_VAR_AFTER_VIS_RE =
    /^[ \t]*(?:Private|Public|Global|Friend|Static)\s+(?:Static\s+)?(?:Sub|Function|Property|Type|Enum|Declare|Event)\b/i;
const TYPE_START_RE = /^[ \t]*(?:(?:Private|Public|Global)\s+)?Type\s+[\p{L}_]/iu;
const TYPE_END_RE = /^[ \t]*End\s+Type\b/i;
const PROC_HEADER_RE =
    /^[ \t]*(?:Static[ \t]+)?(?:(?:Public|Private|Friend|Global)[ \t]+)?(?:Static[ \t]+)?(?:Declare[ \t]+(?:PtrSafe[ \t]+)?)?(?:Sub|Function|Property[ \t]+(?:Get|Let|Set)|Event)[ \t]+[\p{L}_]/iu;

function visualWidth(text: string, tabSize: number): number {
    return visualColumnAt(text, text.length + 1, tabSize) - 1;
}

function isWordChar(ch: string | undefined): boolean {
    return ch !== undefined && /[\p{L}\p{N}\p{M}_]/u.test(ch);
}

/** Whether `line` ends with a VBA line continuation (` _`) outside strings and comments. */
function hasLineContinuation(line: string): boolean {
    let inString = false;
    let inDate = false;
    let codeEnd = line.length;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i]!;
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
        if (inDate) {
            if (ch === '#') {
                inDate = false;
            }
            continue;
        }
        if (ch === '"') {
            inString = true;
        } else if (ch === '#') {
            inDate = true;
        } else if (ch === "'") {
            codeEnd = i;
            break;
        }
    }
    const trimmed = line.slice(0, codeEnd).trimEnd();
    return trimmed.length >= 2 && trimmed.endsWith('_') && /\s/.test(trimmed[trimmed.length - 2]!);
}

/** Finds the index of the opening `(` of a procedure parameter list, ignoring strings/comments. */
function findParamListOpenParen(line: string): number {
    let inString = false;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i]!;
        if (inString) {
            if (ch === '"') {
                if (line[i + 1] === '"') i++;
                else inString = false;
            }
            continue;
        }
        if (ch === '"') {
            inString = true;
        } else if (ch === "'") {
            return -1;
        } else if (ch === '(') {
            return i;
        }
    }
    return -1;
}

function parseAsLine(
    line: string,
    scanStart: number,
    forParam: boolean,
    tabSize: number,
): ParsedAsLine | null {
    let inString = false;
    let inDate = false;
    let parenDepth = 0;
    let asIndex = -1;
    let sawTopLevelComma = false;

    for (let i = scanStart; i < line.length; i++) {
        const ch = line[i]!;
        if (inString) {
            if (ch === '"') {
                if (line[i + 1] === '"') i++;
                else inString = false;
            }
            continue;
        }
        if (inDate) {
            if (ch === '#') inDate = false;
            continue;
        }
        if (ch === '"') {
            inString = true;
            continue;
        }
        if (ch === '#') {
            inDate = true;
            continue;
        }
        if (ch === "'") {
            break;
        }
        if (ch === '(') {
            parenDepth++;
            continue;
        }
        if (ch === ')') {
            if (parenDepth === 0) {
                if (forParam) {
                    break;
                }
            } else {
                parenDepth--;
            }
            continue;
        }
        if (parenDepth > 0) {
            continue;
        }
        if (ch === ',') {
            if (!forParam) {
                return null;
            }
            if (asIndex === -1) {
                return null;
            }
            sawTopLevelComma = true;
            continue;
        }
        if ((ch === 'A' || ch === 'a') && (line[i + 1] === 's' || line[i + 1] === 'S')) {
            const prev = line[i - 1];
            const next = line[i + 2];
            if (
                !isWordChar(prev) &&
                !isWordChar(next) &&
                prev !== undefined &&
                /\s/.test(prev) &&
                next !== undefined &&
                /\s/.test(next)
            ) {
                if (asIndex !== -1) {
                    return null;
                }
                if (sawTopLevelComma) {
                    return null;
                }
                asIndex = i;
                i++;
            }
        }
    }

    if (asIndex === -1) {
        return null;
    }

    const prefix = line.slice(0, asIndex).trimEnd();
    if (prefix.length === 0) {
        return null;
    }
    return {
        prefix,
        rest: line.slice(asIndex),
        asColumn: visualColumnAt(line, asIndex + 1, tabSize),
    };
}

function leadingIndentOf(line: string): string {
    const match = /^[ \t]*/.exec(line);
    return match ? match[0] : '';
}

function isDeclarationLine(line: string, inTypeBlock: boolean): boolean {
    const trimmed = line.trim();
    if (trimmed.length === 0 || trimmed.startsWith("'")) {
        return false;
    }
    if (inTypeBlock) {
        return !TYPE_END_RE.test(line);
    }
    if (NON_VAR_AFTER_VIS_RE.test(line)) {
        return false;
    }
    return DECL_START_RE.test(line);
}

function computeSteppedColumn(minRequiredCol: number, baseColumn: number, step: number): number {
    if (minRequiredCol <= baseColumn) {
        return baseColumn;
    }
    return baseColumn + Math.ceil((minRequiredCol - baseColumn) / step) * step;
}

/**
 * Aligns `As` keywords across contiguous single-variable declaration blocks,
 * `Type ... End Type` field blocks, and multi-line procedure parameter lists
 * (without modifying Function/Property return-type `As` clauses after `)`).
 * Preserves the input's line-ending style.
 */
export function alignAsClauses(source: string, options: AlignAsOptions = {}): string {
    const baseColumn = Math.max(2, options.declarationColumn ?? DEFAULT_DECLARATION_COLUMN);
    const columnStep = Math.max(1, options.columnStep ?? DEFAULT_COLUMN_STEP);
    const tabSize = Math.max(1, options.tabSize ?? DEFAULT_TAB_SIZE);
    const eol = detectEol(source);
    const lines = source.split(/\r\n|\r|\n/);

    const rangeStart = Math.max(0, (options.startLine ?? 1) - 1);
    const rangeEnd = Math.min(lines.length - 1, (options.endLine ?? lines.length) - 1);
    const inRange = (idx: number): boolean => idx >= rangeStart && idx <= rangeEnd;

    const out = lines.slice();
    let inTypeBlock = false;
    let i = 0;

    while (i < lines.length) {
        const line = lines[i]!;

        // Track `Type ... End Type` blocks so their field lines align like `Dim` declarations.
        if (!inTypeBlock && TYPE_START_RE.test(line)) {
            inTypeBlock = true;
            i++;
            continue;
        }
        if (inTypeBlock && TYPE_END_RE.test(line)) {
            inTypeBlock = false;
            i++;
            continue;
        }

        // 1. Multi-line procedure parameter list (`Sub` / `Function` / `Property` / `Event` / `Declare`).
        if (!inTypeBlock && PROC_HEADER_RE.test(line) && hasLineContinuation(line)) {
            const openParen = findParamListOpenParen(line);
            let endIdx = i;
            while (endIdx + 1 < lines.length && hasLineContinuation(lines[endIdx]!)) {
                endIdx++;
            }

            if (openParen !== -1 && endIdx > i) {
                const entries: { lineIdx: number; parsed: ParsedAsLine }[] = [];
                for (let k = i; k <= endIdx; k++) {
                    const scanFrom = k === i ? openParen + 1 : 0;
                    const parsed = parseAsLine(lines[k]!, scanFrom, true, tabSize);
                    if (parsed) {
                        entries.push({ lineIdx: k, parsed });
                    }
                }

                if (entries.length >= 2 && entries.some((e) => inRange(e.lineIdx))) {
                    const anchorCol = entries[0]!.parsed.asColumn;
                    let minRequiredCol = anchorCol;
                    for (const entry of entries) {
                        const needed = visualWidth(entry.parsed.prefix, tabSize) + 2;
                        if (needed > minRequiredCol) {
                            minRequiredCol = needed;
                        }
                    }
                    for (const entry of entries) {
                        if (!inRange(entry.lineIdx)) {
                            continue;
                        }
                        const spaces = Math.max(
                            1,
                            minRequiredCol - 1 - visualWidth(entry.parsed.prefix, tabSize),
                        );
                        out[entry.lineIdx] = `${entry.parsed.prefix}${' '.repeat(spaces)}${entry.parsed.rest}`;
                    }
                }
            }

            i = endIdx + 1;
            continue;
        }

        // 2. Consecutive single-variable declarations sharing the same leading indentation.
        if (isDeclarationLine(line, inTypeBlock)) {
            const parsedFirst = parseAsLine(line, 0, false, tabSize);
            if (parsedFirst) {
                const blockIndent = leadingIndentOf(line);
                const block: { lineIdx: number; parsed: ParsedAsLine }[] = [
                    { lineIdx: i, parsed: parsedFirst },
                ];
                let j = i + 1;
                while (j < lines.length) {
                    const nextLine = lines[j]!;
                    if (inTypeBlock && TYPE_END_RE.test(nextLine)) {
                        break;
                    }
                    if (
                        !isDeclarationLine(nextLine, inTypeBlock) ||
                        leadingIndentOf(nextLine) !== blockIndent
                    ) {
                        break;
                    }
                    const parsedNext = parseAsLine(nextLine, 0, false, tabSize);
                    if (!parsedNext) {
                        break;
                    }
                    block.push({ lineIdx: j, parsed: parsedNext });
                    j++;
                }

                if (block.some((e) => inRange(e.lineIdx))) {
                    let maxRequiredCol = 0;
                    for (const entry of block) {
                        const needed = visualWidth(entry.parsed.prefix, tabSize) + 2;
                        if (needed > maxRequiredCol) {
                            maxRequiredCol = needed;
                        }
                    }
                    const targetCol = computeSteppedColumn(maxRequiredCol, baseColumn, columnStep);
                    for (const entry of block) {
                        if (!inRange(entry.lineIdx)) {
                            continue;
                        }
                        const spaces = Math.max(
                            1,
                            targetCol - 1 - visualWidth(entry.parsed.prefix, tabSize),
                        );
                        out[entry.lineIdx] = `${entry.parsed.prefix}${' '.repeat(spaces)}${entry.parsed.rest}`;
                    }
                }

                i = j;
                continue;
            }
        }

        i++;
    }

    return out.join(eol);
}
