// One-click VBA Procedure XML Doc-Comment Generator.
//
// Pure TypeScript module (zero vscode or Node imports) that inspects the VBA
// Sub, Function, or Property header at or enclosing a 1-based line and emits a
// minimal zero-width text edit inserting XLIDE XML doc comments (`''' <summary>`,
// `''' <param name="...">`, `''' <returns>`).

import { attachedCommentsStart, leadingDocLines } from './analyzer/docs/docComment';
import { stripVbaLineStringsAndComments, VBA_PROC_END_RE } from './vbaCallGraph';
import { detectEol, lineStartOffsets } from './vbaSourceScan';

export interface ParsedVbaParam {
    name: string;
    typeName: string;
    optional: boolean;
    byVal: boolean;
    paramArray: boolean;
}

export interface ParsedVbaProcedure {
    /** 1-based physical line where the procedure header begins. */
    headerStartLine: number;
    indent: string;
    kind: 'Sub' | 'Function' | 'Property Get' | 'Property Let' | 'Property Set';
    name: string;
    params: ParsedVbaParam[];
    /** Declared or implicit (`Variant`) return type for Function / Property Get, else null. */
    returnType: string | null;
}

export interface DocCommentLabels {
    summary?: (name: string) => string;
    param?: (param: ParsedVbaParam) => string;
    returns?: (returnType: string) => string;
}

export type DocCommentEditResult =
    | {
          ok: true;
          /** 0-based character offset in `source` where the doc comment should be inserted. */
          insertOffset: number;
          text: string;
          procedureName: string;
      }
    | {
          ok: false;
          reason: 'no-procedure' | 'already-documented';
      };

const HEADER_START_RE =
    /^([ \t]*)(?:(?:Public|Private|Friend|Global|Static)[ \t]+)*(Sub|Function|Property[ \t]+(?:Get|Let|Set))[ \t]+([\p{L}_][\p{L}\p{N}\p{M}_]*)(?![\p{L}\p{N}\p{M}_])/iu;

const TYPE_SUFFIX_MAP: Readonly<Record<string, string>> = {
    '%': 'Integer',
    '&': 'Long',
    '!': 'Single',
    '#': 'Double',
    '@': 'Currency',
    '$': 'String',
};

function escapeXmlText(text: string): string {
    return text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
}

function escapeXmlAttr(text: string): string {
    return escapeXmlText(text).replace(/"/g, '&quot;');
}

/** Joins VBA line continuations (` _`) starting at 0-based `startIndex`. */
function joinContinuedHeader(lines: readonly string[], startIndex: number): string {
    let combined = lines[startIndex] ?? '';
    let idx = startIndex;
    while (/[ \t]_$/.test(combined.trimEnd()) && idx + 1 < lines.length) {
        combined = combined.trimEnd().slice(0, -1).trimEnd() + ' ' + (lines[idx + 1] ?? '').trim();
        idx++;
    }
    return combined;
}

/** Strips a trailing inline `'` comment outside string literals. */
function stripTrailingComment(line: string): string {
    let inString = false;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i]!;
        if (ch === '"') {
            if (inString && line[i + 1] === '"') {
                i++;
            } else {
                inString = !inString;
            }
        } else if (ch === "'" && !inString) {
            return line.slice(0, i).trimEnd();
        }
    }
    return line.trimEnd();
}

/** Splits a VBA parameter list on top-level commas (ignoring strings and nested parens). */
function splitParams(raw: string): string[] {
    const parts: string[] = [];
    let current = '';
    let depth = 0;
    let inString = false;
    for (let i = 0; i < raw.length; i++) {
        const ch = raw[i]!;
        if (ch === '"') {
            if (inString && raw[i + 1] === '"') {
                current += '""';
                i++;
                continue;
            }
            inString = !inString;
            current += ch;
            continue;
        }
        if (!inString) {
            if (ch === '(') depth++;
            else if (ch === ')' && depth > 0) depth--;
            else if (ch === ',' && depth === 0) {
                parts.push(current.trim());
                current = '';
                continue;
            }
        }
        current += ch;
    }
    if (current.trim().length > 0) {
        parts.push(current.trim());
    }
    return parts;
}

function parseSingleParam(raw: string): ParsedVbaParam | null {
    // Strip default value (`= ...`) outside strings.
    let withoutDefault = raw;
    let inString = false;
    for (let i = 0; i < raw.length; i++) {
        const ch = raw[i]!;
        if (ch === '"') {
            if (inString && raw[i + 1] === '"') {
                i++;
            } else {
                inString = !inString;
            }
        } else if (ch === '=' && !inString) {
            withoutDefault = raw.slice(0, i).trim();
            break;
        }
    }

    let rest = withoutDefault.trim();
    let optional = false;
    let byVal = false;
    let paramArray = false;

    for (;;) {
        const mod = /^(Optional|ByVal|ByRef|ParamArray)\s+/i.exec(rest);
        if (!mod) break;
        const kw = mod[1]!.toLowerCase();
        if (kw === 'optional') optional = true;
        else if (kw === 'byval') byVal = true;
        else if (kw === 'paramarray') paramArray = true;
        rest = rest.slice(mod[0].length).trim();
    }

    const nameMatch = /^([\p{L}_][\p{L}\p{N}\p{M}_]*)([%&!#@$])?(?:\s*\(\s*\))?/u.exec(rest);
    if (!nameMatch?.[1]) {
        return null;
    }
    const name = nameMatch[1];
    const suffix = nameMatch[2];
    const afterName = rest.slice(nameMatch[0].length).trim();
    const typeMatch = /^As\s+(.+)$/i.exec(afterName);
    const typeName = typeMatch ? typeMatch[1]!.trim() : (suffix ? TYPE_SUFFIX_MAP[suffix] : undefined) ?? 'Variant';

    return { name, typeName, optional, byVal, paramArray };
}

/**
 * Finds and parses the VBA procedure header at or enclosing `line1Based` (1-based).
 * Returns null if the line lies outside any procedure header or body.
 */
export function parseProcedureAtLine(
    lines: readonly string[],
    line1Based: number,
): ParsedVbaProcedure | null {
    if (lines.length === 0 || line1Based < 1) {
        return null;
    }
    const clamped = Math.min(line1Based, lines.length);
    let headerIdx = -1;
    for (let i = clamped - 1; i >= 0; i--) {
        const cleanedLine = stripVbaLineStringsAndComments(lines[i] ?? '');
        if (HEADER_START_RE.test(cleanedLine)) {
            headerIdx = i;
            break;
        }
        if (i < clamped - 1 && VBA_PROC_END_RE.test(cleanedLine)) {
            return null;
        }
    }
    if (headerIdx < 0) {
        return null;
    }

    const full = joinContinuedHeader(lines, headerIdx);
    const clean = stripTrailingComment(full);

    const m = HEADER_START_RE.exec(clean);
    if (!m?.[2] || !m[3]) {
        return null;
    }
    const indent = m[1] ?? '';
    const kindLower = m[2].replace(/\s+/g, ' ').toLowerCase();
    const kind: ParsedVbaProcedure['kind'] =
        kindLower === 'sub'
            ? 'Sub'
            : kindLower === 'function'
              ? 'Function'
              : kindLower === 'property get'
                ? 'Property Get'
                : kindLower === 'property let'
                  ? 'Property Let'
                  : 'Property Set';
    const name = m[3];

    let afterNameIdx = m.index + m[0].length;
    let nameSuffix: string | undefined;
    if (afterNameIdx < clean.length && clean[afterNameIdx]! in TYPE_SUFFIX_MAP) {
        nameSuffix = clean[afterNameIdx];
        afterNameIdx++;
    }
    while (afterNameIdx < clean.length && /[ \t]/.test(clean[afterNameIdx]!)) {
        afterNameIdx++;
    }

    let params: ParsedVbaParam[] = [];
    let tail: string;

    if (clean[afterNameIdx] === '(') {
        let depth = 0;
        let closeIdx = -1;
        let inStr = false;
        for (let i = afterNameIdx; i < clean.length; i++) {
            const ch = clean[i]!;
            if (ch === '"') {
                if (inStr && clean[i + 1] === '"') {
                    i++;
                } else {
                    inStr = !inStr;
                }
            } else if (!inStr) {
                if (ch === '(') depth++;
                else if (ch === ')') {
                    depth--;
                    if (depth === 0) {
                        closeIdx = i;
                        break;
                    }
                }
            }
        }
        if (closeIdx < 0) {
            return null;
        }
        const paramsRaw = clean.slice(afterNameIdx + 1, closeIdx).trim();
        params = paramsRaw.length
            ? splitParams(paramsRaw)
                  .map(parseSingleParam)
                  .filter((p): p is ParsedVbaParam => p !== null)
            : [];
        tail = clean.slice(closeIdx + 1).trim();
    } else {
        tail = clean.slice(afterNameIdx).trim();
        if (tail.length > 0 && !/^As\b/i.test(tail) && !tail.startsWith(':')) {
            return null;
        }
    }

    // Strip any single-line colon body after the return clause.
    const colonIdx = tail.indexOf(':');
    if (colonIdx >= 0) {
        tail = tail.slice(0, colonIdx).trim();
    }

    let returnType: string | null = null;
    if (kind === 'Function' || kind === 'Property Get') {
        const retMatch = /^As\s+(.+)$/i.exec(tail);
        returnType = retMatch
            ? retMatch[1]!.trim()
            : (nameSuffix ? TYPE_SUFFIX_MAP[nameSuffix] : undefined) ?? 'Variant';
    }

    return {
        headerStartLine: headerIdx + 1,
        indent,
        kind,
        name,
        params,
        returnType,
    };
}

function defaultSummaryText(name: string): string {
    return `Describe ${name}.`;
}

function defaultParamText(param: ParsedVbaParam): string {
    const qualifiers: string[] = [param.typeName];
    if (param.optional) qualifiers.push('Optional');
    if (param.paramArray) qualifiers.push('ParamArray');
    return `The ${param.name} value (${qualifiers.join(', ')}).`;
}

function defaultReturnsText(returnType: string): string {
    return `The return value (${returnType}).`;
}

function formatXmlDocTag(
    indent: string,
    tag: string,
    body: string,
    attr?: readonly [string, string],
): string {
    const attrPart = attr ? ` ${attr[0]}="${escapeXmlAttr(attr[1])}"` : '';
    return [indent, "''' ", '<', tag, attrPart, '>', escapeXmlText(body), '</', tag, '>'].join('');
}

/** Builds an XLIDE XML doc-comment block (`''' <summary>`, `<param>`, `<returns>`). */
export function buildProcedureDocComment(
    proc: ParsedVbaProcedure,
    eol = '\n',
    labels: DocCommentLabels = {},
): string {
    const summaryFn = labels.summary ?? defaultSummaryText;
    const paramFn = labels.param ?? defaultParamText;
    const returnsFn = labels.returns ?? defaultReturnsText;

    const p = proc.indent;
    const out: string[] = [formatXmlDocTag(p, 'summary', summaryFn(proc.name))];
    for (const param of proc.params) {
        out.push(formatXmlDocTag(p, 'param', paramFn(param), ['name', param.name]));
    }
    if (proc.returnType !== null) {
        out.push(formatXmlDocTag(p, 'returns', returnsFn(proc.returnType)));
    }
    return out.join(eol) + eol;
}

/**
 * Generates a zero-width insertion edit placing an XLIDE XML doc comment above
 * the procedure enclosing `line1Based` (1-based). Detects existing `'''` blocks
 * transparently through `'@EntryPoint` and `'@xlide-*` directives via
 * `leadingDocLines` so comments are never duplicated.
 */
export function generateProcedureDocCommentEdit(
    source: string,
    line1Based: number,
    labels?: DocCommentLabels,
): DocCommentEditResult {
    const lines = source.split(/\r\n|\r|\n/);
    const proc = parseProcedureAtLine(lines, line1Based);
    if (!proc) {
        return { ok: false, reason: 'no-procedure' };
    }

    const starts = lineStartOffsets(source);
    const declStart = starts[proc.headerStartLine - 1] ?? 0;
    if (leadingDocLines(source, declStart).length > 0) {
        return { ok: false, reason: 'already-documented' };
    }

    const insertOffset = attachedCommentsStart(source, declStart);
    const eol = detectEol(source);
    const text = buildProcedureDocComment(proc, eol, labels);

    return {
        ok: true,
        insertOffset,
        text,
        procedureName: proc.name,
    };
}
