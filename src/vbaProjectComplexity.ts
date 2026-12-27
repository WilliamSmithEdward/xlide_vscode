// VBA Procedure Complexity & Maintainability Analyzer (pure TypeScript).
//
// Computes Cyclomatic Complexity, Max Nesting Depth, Lines of Code (LOC), and
// Parameter Count for every Sub, Function, and Property across a VBA project,
// and detects modules with code that lack `Option Explicit`.

import {
    isXlideHelperModule,
    stripVbaLineStringsAndComments,
    VBA_PROC_END_RE,
    VBA_PROC_START_RE,
} from './vbaCallGraph';
import { isVbaAttributeLine, vbaHeaderBlockEnd } from './vbaSourceScan';

export interface ComplexityModuleInput {
    project?: string | null;
    module: string;
    source: string;
}

export interface ProjectComplexityOptions {
    /** Include XLIDE helper modules in the analysis (default false). */
    includeHelperModules?: boolean;
}

export interface ProcedureComplexity {
    project: string | null;
    module: string;
    procedure: string;
    /** 1-based start line of the procedure header. */
    line: number;
    loc: number;
    params: number;
    complexity: number;
    maxNesting: number;
    rating: 'ok' | 'warn' | 'high';
}

export interface MissingOptionExplicitModule {
    project: string | null;
    module: string;
    source: string;
}

const SINGLE_LINE_PROC_END_RE = /:[ \t]*End[ \t]+(?:Sub|Function|Property)\b/i;

function compareNames(a: string, b: string): number {
    return a.localeCompare(b, 'en', { sensitivity: 'base' }) || a.localeCompare(b, 'en');
}

function extractParams(header: string): string {
    const open = header.indexOf('(');
    if (open < 0) return '';
    let depth = 0;
    for (let i = open; i < header.length; i++) {
        const ch = header[i];
        if (ch === '(') {
            depth++;
        } else if (ch === ')') {
            depth--;
            if (depth === 0) {
                return header.slice(open + 1, i);
            }
        }
    }
    return header.slice(open + 1);
}

function countParams(rawParams: string): number {
    const trimmed = rawParams.trim();
    if (!trimmed) return 0;
    let depth = 0;
    let count = 1;
    for (const ch of trimmed) {
        if (ch === '(') depth++;
        else if (ch === ')') depth = Math.max(0, depth - 1);
        else if (ch === ',' && depth === 0) count++;
    }
    return count;
}

function rateProcedure(complexity: number, maxNesting: number, loc: number): ProcedureComplexity['rating'] {
    if (complexity >= 15 || maxNesting >= 5 || loc >= 120) {
        return 'high';
    }
    if (complexity >= 8 || maxNesting >= 3 || loc >= 60) {
        return 'warn';
    }
    return 'ok';
}

/** Analyzes all procedures in a single VBA module. */
export function analyzeModuleComplexity(
    module: string,
    source: string,
    project: string | null = null,
): ProcedureComplexity[] {
    const lines = source.split(/\r\n|\r|\n/);
    const out: ProcedureComplexity[] = [];

    let active: {
        name: string;
        line: number;
        params: number;
        loc: number;
        complexity: number;
        nesting: number;
        maxNesting: number;
    } | null = null;

    for (let i = 0; i < lines.length; i++) {
        const cleaned = stripVbaLineStringsAndComments(lines[i] ?? '');
        const trimmed = cleaned.trim();

        if (!active) {
            const m = cleaned.match(VBA_PROC_START_RE);
            if (m?.[3]) {
                // Join multi-line `_` signature continuations so all parameters are counted.
                let headerCombined = cleaned;
                let headerEnd = i;
                let headerLoc = 1;
                while (
                    /[ \t]_$/.test(headerCombined.trimEnd()) &&
                    headerEnd + 1 < lines.length
                ) {
                    headerEnd++;
                    const nextCleaned = stripVbaLineStringsAndComments(lines[headerEnd] ?? '');
                    if (nextCleaned.trim().length > 0) {
                        headerLoc++;
                    }
                    headerCombined =
                        headerCombined.trimEnd().slice(0, -1).trimEnd() + ' ' + nextCleaned.trim();
                }

                const params = countParams(extractParams(headerCombined));
                if (SINGLE_LINE_PROC_END_RE.test(headerCombined)) {
                    out.push({
                        project,
                        module,
                        procedure: m[3],
                        line: i + 1,
                        loc: headerLoc,
                        params,
                        complexity: 1,
                        maxNesting: 0,
                        rating: rateProcedure(1, 0, headerLoc),
                    });
                } else {
                    active = {
                        name: m[3],
                        line: i + 1,
                        params,
                        loc: headerLoc,
                        complexity: 1,
                        nesting: 0,
                        maxNesting: 0,
                    };
                }
                i = headerEnd;
            }
            continue;
        }

        if (trimmed.length > 0) {
            active.loc++;
        }

        if (VBA_PROC_END_RE.test(cleaned)) {
            out.push({
                project,
                module,
                procedure: active.name,
                line: active.line,
                loc: active.loc,
                params: active.params,
                complexity: active.complexity,
                maxNesting: active.maxNesting,
                rating: rateProcedure(active.complexity, active.maxNesting, active.loc),
            });
            active = null;
            continue;
        }

        if (!trimmed) continue;

        // Decision points contributing to Cyclomatic Complexity.
        if (/^If\b/i.test(trimmed)) {
            active.complexity++;
            // Block If (ends with `Then` and nothing after) increases nesting depth.
            if (/\bThen\s*$/i.test(trimmed)) {
                active.nesting++;
                if (active.nesting > active.maxNesting) active.maxNesting = active.nesting;
            }
        } else if (/^ElseIf\b/i.test(trimmed)) {
            active.complexity++;
        } else if (/^(?:For|Do|While)\b/i.test(trimmed)) {
            active.complexity++;
            active.nesting++;
            if (active.nesting > active.maxNesting) active.maxNesting = active.nesting;
        } else if (/^Select\s+Case\b/i.test(trimmed)) {
            active.nesting++;
            if (active.nesting > active.maxNesting) active.maxNesting = active.nesting;
        } else if (/^Case\b/i.test(trimmed) && !/^Case\s+Else\b/i.test(trimmed)) {
            active.complexity++;
        } else if (/^With\b/i.test(trimmed)) {
            active.nesting++;
            if (active.nesting > active.maxNesting) active.maxNesting = active.nesting;
        } else if (/^(?:End\s+If|End\s+Select|End\s+With|Next|Loop|Wend)\b/i.test(trimmed)) {
            active.nesting = Math.max(0, active.nesting - 1);
        }

        // Boolean operators, IIf, and named On Error GoTo <label> branches (including Unicode labels).
        const boolOps = trimmed.match(/\b(?:And|Or|Xor|IIf)\b/gi);
        if (boolOps) active.complexity += boolOps.length;
        if (/\bOn\s+Error\s+GoTo\s+[\p{L}_]/iu.test(trimmed)) {
            active.complexity++;
        }
    }

    return out;
}

/**
 * Analyzes all modules in a project and returns procedures sorted by complexity
 * descending. Filters out XLIDE helper modules by default.
 */
export function analyzeProjectComplexity(
    modules: readonly ComplexityModuleInput[],
    options: ProjectComplexityOptions = {},
): ProcedureComplexity[] {
    const includeHelpers = options.includeHelperModules === true;
    const all: ProcedureComplexity[] = [];
    for (const m of modules) {
        if (!includeHelpers && isXlideHelperModule(m.module)) continue;
        all.push(...analyzeModuleComplexity(m.module, m.source, m.project ?? null));
    }
    return all.sort(
        (a, b) =>
            b.complexity - a.complexity ||
            b.maxNesting - a.maxNesting ||
            b.loc - a.loc ||
            compareNames(a.module, b.module) ||
            compareNames(a.procedure, b.procedure),
    );
}

/**
 * Finds modules that contain real code (excluding empty or attribute-only
 * document modules) and lack an `Option Explicit` declaration. Filters out
 * XLIDE helper modules by default.
 */
export function findModulesMissingOptionExplicit(
    modules: readonly ComplexityModuleInput[],
    options: ProjectComplexityOptions = {},
): MissingOptionExplicitModule[] {
    const includeHelpers = options.includeHelperModules === true;
    const missing: MissingOptionExplicitModule[] = [];

    for (const mod of modules) {
        if (!includeHelpers && isXlideHelperModule(mod.module)) continue;
        const lines = mod.source.split(/\r\n|\r|\n/);
        const startIdx = vbaHeaderBlockEnd(lines);
        let hasOptionExplicit = false;
        let hasCode = false;

        for (let i = startIdx; i < lines.length; i++) {
            const raw = lines[i] ?? '';
            if (isVbaAttributeLine(raw) || /^\s*Attribute\s+VB_/i.test(raw)) {
                continue;
            }
            const trimmed = stripVbaLineStringsAndComments(raw).trim();
            if (!trimmed) continue;
            if (/^Option\s+Explicit\b/i.test(trimmed)) {
                hasOptionExplicit = true;
                break;
            }
            hasCode = true;
        }

        if (hasCode && !hasOptionExplicit) {
            missing.push({
                project: mod.project ?? null,
                module: mod.module,
                source: mod.source,
            });
        }
    }

    return missing.sort((a, b) => compareNames(a.module, b.module));
}

function escapeCsvCell(value: string): string {
    if (/[",\r\n]/.test(value)) {
        return `"${value.replace(/"/g, '""')}"`;
    }
    return value;
}

function escapeMarkdownCell(value: string): string {
    return value.replace(/\\/g, '\\\\').replace(/\|/g, '\\|');
}

/** Formats complexity hotspots as a Markdown table or CSV text. */
export function formatComplexityReport(
    rows: readonly ProcedureComplexity[],
    format: 'markdown' | 'csv',
): string {
    if (format === 'csv') {
        const out = ['Module,Procedure,Line,Complexity,MaxNesting,LOC,Params,Rating'];
        for (const r of rows) {
            out.push(
                [
                    escapeCsvCell(r.module),
                    escapeCsvCell(r.procedure),
                    String(r.line),
                    String(r.complexity),
                    String(r.maxNesting),
                    String(r.loc),
                    String(r.params),
                    r.rating,
                ].join(','),
            );
        }
        return out.join('\n');
    }

    const out = [
        '| Module | Procedure | Line | Complexity | Max Nesting | LOC | Params | Rating |',
        '| --- | --- | ---: | ---: | ---: | ---: | ---: | --- |',
    ];
    for (const r of rows) {
        out.push(
            `| ${escapeMarkdownCell(r.module)} | ${escapeMarkdownCell(r.procedure)} | ${r.line} | ${r.complexity} | ${r.maxNesting} | ${r.loc} | ${r.params} | ${r.rating} |`,
        );
    }
    return out.join('\n');
}
