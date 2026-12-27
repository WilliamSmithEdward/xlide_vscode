// Cross-module VBA Call Graph, Call Hierarchy, and Module Dependency Graph.
//
// Pure TypeScript module (zero vscode or Node imports) so it runs identically
// in desktop, VS Code Web, and Vitest.

import { stripVba } from './vbaSourceScan';

/**
 * Matches a VBA procedure declaration start line, supporting visibility
 * (`Public`, `Private`, `Friend`, `Global`) and `Static` in either order, plus
 * Unicode identifiers including combining marks (`\p{M}`).
 *
 * Capture groups:
 *   1: visibility modifier if present (`Public` | `Private` | `Friend` | `Global`)
 *   2: procedure kind (`Sub` | `Function` | `Property Get` | `Property Let` | `Property Set`)
 *   3: procedure name
 */
export const VBA_PROC_START_RE =
    /^[ \t]*(?:Static[ \t]+)?(?:(Public|Private|Friend|Global)[ \t]+)?(?:Static[ \t]+)?(Sub|Function|Property[ \t]+(?:Get|Let|Set))[ \t]+([\p{L}_][\p{L}\p{N}\p{M}_]*)(?![\p{L}\p{N}\p{M}_])/iu;

/** Matches a VBA procedure closing statement (`End Sub`, `End Function`, `End Property`). */
export const VBA_PROC_END_RE = /^[ \t]*End[ \t]+(?:Sub|Function|Property)\b/i;

const SINGLE_LINE_PROC_END_RE = /:[ \t]*End[ \t]+(?:Sub|Function|Property)\b/i;

/**
 * Replaces string literal contents and comments (`'` and `Rem`) on a single
 * VBA line with spaces while preserving exact character column offsets.
 */
export function stripVbaLineStringsAndComments(line: string): string {
    return stripVba(line);
}

const XLIDE_HELPER_MODULES = new Set([
    'xlideassert',
    'xlidetestdispatch',
    'xlidetestruntime',
    'xlideimmediatescratch',
    'xliderun',
]);

/**
 * Returns true when `name` is an XLIDE-generated support or staging module
 * (`XlideAssert`, `XlideTestDispatch`, `XlideTestRuntime`,
 * `XlideImmediateScratch`, `XlideRun`, or `XlideRun_*`).
 */
export function isXlideHelperModule(name: string): boolean {
    const lower = name.trim().toLowerCase();
    return XLIDE_HELPER_MODULES.has(lower) || lower.startsWith('xliderun_');
}

export interface CallGraphModuleInput {
    project?: string | null;
    module: string;
    source: string;
}

export interface CallGraphOptions {
    /** Include XLIDE helper modules in the graph (default false). */
    includeHelperModules?: boolean;
}

export interface ModuleDependencyGraphOptions extends CallGraphOptions {
    /** Pre-built project call graph to reuse instead of rescanning modules. */
    graph?: ProjectCallGraph;
}

export interface ProcedureDef {
    project: string | null;
    module: string;
    name: string;
    kind: 'Sub' | 'Function' | 'Property Get' | 'Property Let' | 'Property Set';
    scope: 'Public' | 'Private' | 'Friend';
    /** 1-based start line of the procedure header. */
    startLine: number;
    /** 1-based end line of the procedure (`End Sub`/`End Function`/`End Property`). */
    endLine: number;
    /** 0-based start column of the procedure name on `startLine`. */
    nameColumn: number;
    /** 0-based exclusive end column of the procedure name on `startLine`. */
    nameEndColumn: number;
    isEntryPoint: boolean;
}

export interface CallSite {
    fromProject: string | null;
    fromModule: string;
    fromProcedure: string;
    /** 1-based line number of the call site. */
    fromLine: number;
    /** 0-based start column of the called procedure identifier on `fromLine`. */
    fromColumn: number;
    /** 0-based exclusive end column of the called procedure identifier on `fromLine`. */
    fromEndColumn: number;
    toProject: string | null;
    toModule: string;
    toProcedure: string;
    /** 1-based start line of the target procedure definition. */
    toLine: number;
    snippet: string;
}

export interface CallHierarchyNode {
    project: string | null;
    module: string;
    procedure: string;
    /** 1-based start line of this procedure's definition. */
    line: number;
    /** 1-based line of the call site linking this node to its parent, or null for the root. */
    callSiteLine: number | null;
    /** 0-based start column of the call site on `callSiteLine`, or null for the root. */
    callSiteColumn: number | null;
    /** 0-based exclusive end column of the call site on `callSiteLine`, or null for the root. */
    callSiteEndColumn: number | null;
    snippet: string;
    isEntryPoint: boolean;
    isCycle: boolean;
    children: CallHierarchyNode[];
}

interface ModuleDependencyNode {
    project: string | null;
    module: string;
    procedureCount: number;
    inDegree: number;
    outDegree: number;
    inCycle: boolean;
    isHub: boolean;
    isIsolated: boolean;
}

interface ModuleDependencyEdge {
    from: string;
    to: string;
    callCount: number;
    inCycle: boolean;
    calls: { fromProcedure: string; toProcedure: string; line: number }[];
}

export interface ModuleDependencyGraph {
    nodes: ModuleDependencyNode[];
    edges: ModuleDependencyEdge[];
    cycles: string[][];
}

export interface ProjectCallGraph {
    procedures: ProcedureDef[];
    callSites: CallSite[];
}

/**
 * Multi-host entry point pattern across Excel, Word, PowerPoint, Access, and VB6
 * event handlers and auto-run macros.
 */
const ENTRY_POINT_RE =
    /^(?:Workbook_|Worksheet_|Document_|Form_|Report_|UserForm_|Auto_Open$|Auto_Close$|AutoExec$|AutoOpen$|AutoNew$|AutoClose$|AutoExit$|.*_(?:Click|Change|Initialize|Terminate|Activate|Deactivate|BeforeClose|BeforeSave|SelectionChange|DblClick|Open|Load|Unload|Current|SlideShowBegin|SlideShowEnd|SlideShowNextSlide|PresentationOpen|PresentationClose|PresentationBeforeClose|PresentationBeforeSave|NewPresentation)$)/iu;

const VBA_KEYWORDS = new Set([
    'if',
    'then',
    'else',
    'elseif',
    'end',
    'for',
    'to',
    'step',
    'next',
    'each',
    'in',
    'do',
    'while',
    'wend',
    'loop',
    'until',
    'select',
    'case',
    'with',
    'dim',
    'redim',
    'preserve',
    'const',
    'set',
    'let',
    'call',
    'sub',
    'function',
    'property',
    'get',
    'public',
    'private',
    'friend',
    'global',
    'static',
    'byval',
    'byref',
    'optional',
    'paramarray',
    'as',
    'new',
    'nothing',
    'true',
    'false',
    'null',
    'empty',
    'and',
    'or',
    'not',
    'xor',
    'mod',
    'is',
    'like',
    'on',
    'error',
    'goto',
    'resume',
    'exit',
    'option',
    'explicit',
    'compare',
    'base',
    'debug',
    'print',
    'msgbox',
    'me',
    'err',
    'cstr',
    'clng',
    'cint',
    'cdbl',
    'cbool',
    'cdate',
    'ccur',
    'cvar',
    'len',
    'left',
    'right',
    'mid',
    'trim',
    'ltrim',
    'rtrim',
    'ucase',
    'lcase',
    'instr',
    'replace',
    'split',
    'join',
    'ubound',
    'lbound',
    'isarray',
    'isempty',
    'isnull',
    'isnumeric',
    'isobject',
    'typename',
    'vartype',
    'iif',
    'format',
    'array',
    'val',
    'str',
    'chr',
    'asc',
    'timer',
    'now',
    'date',
    'time',
    'doevents',
]);

function compareNames(a: string, b: string): number {
    return a.localeCompare(b, 'en', { sensitivity: 'base' }) || a.localeCompare(b, 'en');
}

function procKey(module: string, proc: string): string {
    return `${module.toLowerCase()}\u0000${proc.toLowerCase()}`;
}

function normalizeProcedureKind(rawKind: string): ProcedureDef['kind'] {
    const norm = rawKind.replace(/\s+/g, ' ').toLowerCase();
    if (norm === 'function') return 'Function';
    if (norm === 'property get') return 'Property Get';
    if (norm === 'property let') return 'Property Let';
    if (norm === 'property set') return 'Property Set';
    return 'Sub';
}

function normalizeProcedureScope(rawScope: string | undefined): ProcedureDef['scope'] {
    const low = (rawScope ?? 'public').toLowerCase();
    if (low === 'private') return 'Private';
    if (low === 'friend') return 'Friend';
    return 'Public';
}

/** Extracts lowercase parameter names from a procedure header (including continuation lines). */
function extractLocalParameterNames(
    lines: readonly string[],
    startLine1Based: number,
    headerEndLine1Based: number,
): Set<string> {
    const names = new Set<string>();
    let combined = '';
    for (let ln = startLine1Based; ln <= headerEndLine1Based; ln++) {
        const cleaned = stripVbaLineStringsAndComments(lines[ln - 1] ?? '').trimEnd();
        const withoutCont = /[ \t]_$/.test(cleaned) ? cleaned.slice(0, -1).trimEnd() : cleaned;
        combined = combined ? `${combined} ${withoutCont.trim()}` : withoutCont;
    }
    const open = combined.indexOf('(');
    if (open < 0) return names;
    let depth = 0;
    let close = -1;
    for (let i = open; i < combined.length; i++) {
        const ch = combined[i];
        if (ch === '(') depth++;
        else if (ch === ')') {
            depth--;
            if (depth === 0) {
                close = i;
                break;
            }
        }
    }
    if (close <= open + 1) return names;
    const rawParams = combined.slice(open + 1, close);
    let current = '';
    let pDepth = 0;
    const parts: string[] = [];
    for (const ch of rawParams) {
        if (ch === '(') pDepth++;
        else if (ch === ')' && pDepth > 0) pDepth--;
        else if (ch === ',' && pDepth === 0) {
            parts.push(current.trim());
            current = '';
            continue;
        }
        current += ch;
    }
    if (current.trim()) parts.push(current.trim());

    for (const part of parts) {
        let rest = part.split('=')[0]?.trim() ?? '';
        for (;;) {
            const mod = /^(?:Optional|ByVal|ByRef|ParamArray)\s+/i.exec(rest);
            if (!mod) break;
            rest = rest.slice(mod[0].length).trim();
        }
        const nm = /^([\p{L}_][\p{L}\p{N}\p{M}_]*)/u.exec(rest);
        if (nm?.[1]) {
            names.add(nm[1].toLowerCase());
        }
    }
    return names;
}

/** Records local variable/constant names declared on a Dim/Const/Static line. */
function collectLocalDeclNames(cleanedLine: string, locals: Set<string>): void {
    const m = /^\s*(?:Dim|Const|Static)\s+(.+)$/i.exec(cleanedLine);
    if (!m?.[1]) return;
    let current = '';
    let depth = 0;
    const items: string[] = [];
    for (const ch of m[1]) {
        if (ch === '(') depth++;
        else if (ch === ')' && depth > 0) depth--;
        else if (ch === ',' && depth === 0) {
            items.push(current.trim());
            current = '';
            continue;
        }
        current += ch;
    }
    if (current.trim()) items.push(current.trim());
    for (const item of items) {
        const nm = /^(?:WithEvents\s+)?([\p{L}_][\p{L}\p{N}\p{M}_]*)/iu.exec(item);
        if (nm?.[1]) {
            locals.add(nm[1].toLowerCase());
        }
    }
}

/** Finds the 1-based line after any trailing ` _` header continuations. */
function findHeaderEndLine(lines: readonly string[], startLine1Based: number, endLine1Based: number): number {
    let idx = startLine1Based - 1;
    while (idx + 1 < endLine1Based) {
        const cleaned = stripVbaLineStringsAndComments(lines[idx] ?? '');
        if (!/[ \t]_$/.test(cleaned.trimEnd())) {
            break;
        }
        idx++;
    }
    return idx + 1;
}

/** Scans all modules to extract procedures and resolved intra/inter-module call sites. */
export function buildProjectCallGraph(
    modules: readonly CallGraphModuleInput[],
    options: CallGraphOptions = {},
): ProjectCallGraph {
    const includeHelpers = options.includeHelperModules === true;
    const activeModules = includeHelpers
        ? modules
        : modules.filter((m) => !isXlideHelperModule(m.module));

    const procedures: ProcedureDef[] = [];
    const linesByModule = new Map<
        string,
        { project: string | null; module: string; lines: string[] }
    >();

    for (const mod of activeModules) {
        const lines = mod.source.split(/\r\n|\r|\n/);
        linesByModule.set(mod.module.toLowerCase(), {
            project: mod.project ?? null,
            module: mod.module,
            lines,
        });

        let current: ProcedureDef | null = null;
        for (let i = 0; i < lines.length; i++) {
            const lineNo = i + 1;
            const raw = lines[i] ?? '';
            const cleaned = stripVbaLineStringsAndComments(raw);
            if (!current) {
                const m = cleaned.match(VBA_PROC_START_RE);
                if (m?.[3]) {
                    const name = m[3];
                    const nameColumn = (m.index ?? 0) + m[0].length - name.length;
                    const proc: ProcedureDef = {
                        project: mod.project ?? null,
                        module: mod.module,
                        name,
                        kind: normalizeProcedureKind(m[2] ?? 'Sub'),
                        scope: normalizeProcedureScope(m[1]),
                        startLine: lineNo,
                        endLine: lineNo,
                        nameColumn,
                        nameEndColumn: nameColumn + name.length,
                        isEntryPoint: ENTRY_POINT_RE.test(name),
                    };
                    if (SINGLE_LINE_PROC_END_RE.test(cleaned)) {
                        procedures.push(proc);
                    } else {
                        current = proc;
                    }
                }
            } else if (VBA_PROC_END_RE.test(cleaned)) {
                current.endLine = lineNo;
                procedures.push(current);
                current = null;
            }
        }
        if (current) {
            current.endLine = lines.length;
            procedures.push(current);
        }
    }

    // Index procedures by lowercase name and by module+name.
    const byName = new Map<string, ProcedureDef[]>();
    const byModAndName = new Map<string, ProcedureDef>();
    for (const p of procedures) {
        const low = p.name.toLowerCase();
        const list = byName.get(low) ?? [];
        list.push(p);
        byName.set(low, list);
        byModAndName.set(procKey(p.module, p.name), p);
    }

    const callSites: CallSite[] = [];
    const identRe = /(?:([\p{L}_][\p{L}\p{N}\p{M}_]*)\s*\.\s*)?([\p{L}_][\p{L}\p{N}\p{M}_]*)/gu;

    for (const caller of procedures) {
        const entry = linesByModule.get(caller.module.toLowerCase());
        if (!entry) continue;
        const seenOnLine = new Set<string>();
        const headerEndLine = findHeaderEndLine(entry.lines, caller.startLine, caller.endLine);
        const localNames = extractLocalParameterNames(entry.lines, caller.startLine, headerEndLine);

        // Pre-scan local Dim/Const/Static names across the procedure body.
        for (let lineNo = headerEndLine + 1; lineNo < caller.endLine; lineNo++) {
            const cleaned = stripVbaLineStringsAndComments(entry.lines[lineNo - 1] ?? '');
            if (/^\s*(?:Dim|Const|Static)\b/i.test(cleaned)) {
                collectLocalDeclNames(cleaned, localNames);
            }
        }

        // Walk body lines (skipping signature header and continuation lines).
        for (let lineNo = headerEndLine + 1; lineNo < caller.endLine; lineNo++) {
            const rawLine = entry.lines[lineNo - 1] ?? '';
            const cleaned = stripVbaLineStringsAndComments(rawLine);
            if (!cleaned.trim()) continue;
            // Skip Dim / Const / Static / ReDim declaration lines.
            if (/^\s*(?:Dim|Const|Static|ReDim)\b/i.test(cleaned)) continue;

            seenOnLine.clear();
            identRe.lastIndex = 0;
            let match: RegExpExecArray | null;
            while ((match = identRe.exec(cleaned)) !== null) {
                const qualifier = match[1] ?? null;
                const name = match[2] ?? '';
                const lowName = name.toLowerCase();
                if (VBA_KEYWORDS.has(lowName)) continue;

                const before = cleaned.slice(0, match.index);
                const afterIdx = match.index + match[0].length;
                const rest = cleaned.slice(afterIdx);

                // Ignore member access on a prior expression (e.g. `Sheets(1).Calculate` or `.Copy`).
                if (!qualifier && /[.!]\s*$/.test(before)) {
                    continue;
                }
                // Ignore local parameters and local Dim/Const/Static variables shadowing procedures.
                if (!qualifier && localNames.has(lowName)) {
                    continue;
                }
                // Ignore line label targets of GoTo / Resume.
                if (!qualifier && /\b(?:GoTo|Resume)\s+$/i.test(before)) {
                    continue;
                }
                // Avoid matching the LHS of a Function/Property return assignment (`FuncName = ...`).
                if (!qualifier && lowName === caller.name.toLowerCase() && /^\s*=/.test(rest)) {
                    continue;
                }

                let target: ProcedureDef | undefined;
                if (qualifier) {
                    if (qualifier.toLowerCase() === 'me') {
                        target = byModAndName.get(procKey(caller.module, name));
                    } else {
                        const qualTarget = byModAndName.get(procKey(qualifier, name));
                        if (
                            qualTarget &&
                            (qualTarget.scope !== 'Private' ||
                                qualTarget.module.toLowerCase() === caller.module.toLowerCase())
                        ) {
                            target = qualTarget;
                        }
                    }
                } else {
                    // Prefer same-module match first, then non-Private cross-module match.
                    const sameMod = byModAndName.get(procKey(caller.module, name));
                    if (sameMod) {
                        target = sameMod;
                    } else {
                        const candidates = byName.get(lowName);
                        if (candidates && candidates.length > 0) {
                            target = candidates.find((c) => c.scope !== 'Private');
                        }
                    }
                }

                if (!target) continue;
                // Skip self-name unless explicitly invoked with parentheses or Call.
                if (
                    target.module.toLowerCase() === caller.module.toLowerCase() &&
                    target.name.toLowerCase() === caller.name.toLowerCase() &&
                    !/^\s*\(/.test(rest) &&
                    !/\bCall\s+$/i.test(before)
                ) {
                    continue;
                }

                const dedupeKey = `${lineNo}:${procKey(target.module, target.name)}`;
                if (seenOnLine.has(dedupeKey)) continue;
                seenOnLine.add(dedupeKey);

                const fromEndColumn = match.index + match[0].length;
                const fromColumn = fromEndColumn - name.length;

                callSites.push({
                    fromProject: caller.project,
                    fromModule: caller.module,
                    fromProcedure: caller.name,
                    fromLine: lineNo,
                    fromColumn,
                    fromEndColumn,
                    toProject: target.project,
                    toModule: target.module,
                    toProcedure: target.name,
                    toLine: target.startLine,
                    snippet: rawLine.trim(),
                });
            }
        }
    }

    return { procedures, callSites };
}

/**
 * Finds the procedure definition in `module` enclosing `line1Based` (1-based,
 * inclusive of header and closing `End` line), or null if outside any procedure.
 */
export function findProcedureAtLine(
    graph: ProjectCallGraph,
    module: string,
    line1Based: number,
): ProcedureDef | null {
    const modLower = module.toLowerCase();
    for (const proc of graph.procedures) {
        if (
            proc.module.toLowerCase() === modLower &&
            line1Based >= proc.startLine &&
            line1Based <= proc.endLine
        ) {
            return proc;
        }
    }
    return null;
}

/** Builds a recursive Incoming or Outgoing Call Hierarchy tree with cycle detection. */
export function buildCallHierarchy(
    graph: ProjectCallGraph,
    targetModule: string,
    targetProcedure: string,
    direction: 'incoming' | 'outgoing',
    maxDepth = 8,
): CallHierarchyNode | null {
    const rootDef =
        graph.procedures.find(
            (p) =>
                p.module.toLowerCase() === targetModule.toLowerCase() &&
                p.name.toLowerCase() === targetProcedure.toLowerCase(),
        ) ?? graph.procedures.find((p) => p.name.toLowerCase() === targetProcedure.toLowerCase());

    if (!rootDef) {
        return null;
    }

    const procMap = new Map<string, ProcedureDef>();
    for (const p of graph.procedures) {
        procMap.set(procKey(p.module, p.name), p);
    }

    const expand = (
        def: ProcedureDef,
        callSiteLine: number | null,
        callSiteColumn: number | null,
        callSiteEndColumn: number | null,
        snippet: string,
        ancestors: Set<string>,
        depth: number,
    ): CallHierarchyNode => {
        const children: CallHierarchyNode[] = [];

        if (depth < maxDepth) {
            const edges =
                direction === 'incoming'
                    ? graph.callSites.filter(
                          (c) =>
                              c.toModule.toLowerCase() === def.module.toLowerCase() &&
                              c.toProcedure.toLowerCase() === def.name.toLowerCase(),
                      )
                    : graph.callSites.filter(
                          (c) =>
                              c.fromModule.toLowerCase() === def.module.toLowerCase() &&
                              c.fromProcedure.toLowerCase() === def.name.toLowerCase(),
                      );

            // Deduplicate repeated calls to the same procedure at the same level (keep earliest line).
            const seenChild = new Set<string>();
            for (const edge of edges) {
                const nextMod = direction === 'incoming' ? edge.fromModule : edge.toModule;
                const nextProc = direction === 'incoming' ? edge.fromProcedure : edge.toProcedure;
                const nextKey = procKey(nextMod, nextProc);
                if (seenChild.has(nextKey)) continue;
                seenChild.add(nextKey);

                const nextDef = procMap.get(nextKey);
                if (!nextDef) continue;

                if (ancestors.has(nextKey)) {
                    children.push({
                        project: nextDef.project,
                        module: nextDef.module,
                        procedure: nextDef.name,
                        line: nextDef.startLine,
                        callSiteLine: edge.fromLine,
                        callSiteColumn: edge.fromColumn,
                        callSiteEndColumn: edge.fromEndColumn,
                        snippet: edge.snippet,
                        isEntryPoint: nextDef.isEntryPoint,
                        isCycle: true,
                        children: [],
                    });
                } else {
                    const nextAncestors = new Set(ancestors);
                    nextAncestors.add(nextKey);
                    children.push(
                        expand(
                            nextDef,
                            edge.fromLine,
                            edge.fromColumn,
                            edge.fromEndColumn,
                            edge.snippet,
                            nextAncestors,
                            depth + 1,
                        ),
                    );
                }
            }
        }

        return {
            project: def.project,
            module: def.module,
            procedure: def.name,
            line: def.startLine,
            callSiteLine,
            callSiteColumn,
            callSiteEndColumn,
            snippet,
            isEntryPoint: def.isEntryPoint,
            isCycle: false,
            children,
        };
    };

    const rootKey = procKey(rootDef.module, rootDef.name);
    return expand(rootDef, null, null, null, '', new Set([rootKey]), 0);
}

/**
 * Computes a Module-to-Module Dependency Graph with Tarjan SCC circular
 * dependency detection, hub/isolated metrics, and default filtering of XLIDE
 * helper modules.
 */
export function buildModuleDependencyGraph(
    modules: readonly CallGraphModuleInput[],
    options: ModuleDependencyGraphOptions = {},
): ModuleDependencyGraph {
    const includeHelpers = options.includeHelperModules === true;
    const activeModules = includeHelpers
        ? modules
        : modules.filter((m) => !isXlideHelperModule(m.module));
    const cg = options.graph ?? buildProjectCallGraph(activeModules, { includeHelperModules: includeHelpers });

    const procCountByMod = new Map<string, number>();
    const projectByMod = new Map<string, string | null>();
    const canonicalName = new Map<string, string>();

    for (const m of activeModules) {
        const low = m.module.toLowerCase();
        canonicalName.set(low, m.module);
        projectByMod.set(low, m.project ?? null);
        procCountByMod.set(low, 0);
    }
    for (const p of cg.procedures) {
        if (!includeHelpers && isXlideHelperModule(p.module)) continue;
        const low = p.module.toLowerCase();
        canonicalName.set(low, p.module);
        procCountByMod.set(low, (procCountByMod.get(low) ?? 0) + 1);
    }

    // Aggregate cross-module edges.
    const edgeMap = new Map<string, ModuleDependencyEdge>();
    const adj = new Map<string, Set<string>>();
    for (const name of canonicalName.values()) {
        adj.set(name, new Set());
    }

    for (const site of cg.callSites) {
        if (!includeHelpers && (isXlideHelperModule(site.fromModule) || isXlideHelperModule(site.toModule))) {
            continue;
        }
        const fromLow = site.fromModule.toLowerCase();
        const toLow = site.toModule.toLowerCase();
        if (fromLow === toLow) continue;
        const from = canonicalName.get(fromLow) ?? site.fromModule;
        const to = canonicalName.get(toLow) ?? site.toModule;
        const key = `${from}\u0000${to}`;
        const edge = edgeMap.get(key) ?? {
            from,
            to,
            callCount: 0,
            inCycle: false,
            calls: [],
        };
        edge.callCount++;
        edge.calls.push({
            fromProcedure: site.fromProcedure,
            toProcedure: site.toProcedure,
            line: site.fromLine,
        });
        edgeMap.set(key, edge);
        if (!adj.has(from)) adj.set(from, new Set());
        adj.get(from)!.add(to);
    }

    // Tarjan's Strongly Connected Components to find all circular module dependencies.
    let index = 0;
    const indices = new Map<string, number>();
    const lowlink = new Map<string, number>();
    const onStack = new Set<string>();
    const stack: string[] = [];
    const cycles: string[][] = [];

    const strongConnect = (v: string): void => {
        indices.set(v, index);
        lowlink.set(v, index);
        index++;
        stack.push(v);
        onStack.add(v);

        for (const w of adj.get(v) ?? []) {
            if (!indices.has(w)) {
                strongConnect(w);
                lowlink.set(v, Math.min(lowlink.get(v)!, lowlink.get(w)!));
            } else if (onStack.has(w)) {
                lowlink.set(v, Math.min(lowlink.get(v)!, indices.get(w)!));
            }
        }

        if (lowlink.get(v) === indices.get(v)) {
            const scc: string[] = [];
            let w: string;
            do {
                w = stack.pop()!;
                onStack.delete(w);
                scc.push(w);
            } while (w !== v);
            if (scc.length > 1) {
                cycles.push(scc.sort(compareNames));
            }
        }
    };

    for (const mod of [...canonicalName.values()].sort(compareNames)) {
        if (!indices.has(mod)) {
            strongConnect(mod);
        }
    }

    const cycleNodes = new Set<string>();
    for (const scc of cycles) {
        for (const m of scc) cycleNodes.add(m);
    }

    const inDeg = new Map<string, number>();
    const outDeg = new Map<string, number>();
    const edges = [...edgeMap.values()].sort(
        (a, b) => compareNames(a.from, b.from) || compareNames(a.to, b.to),
    );
    for (const e of edges) {
        if (cycleNodes.has(e.from) && cycleNodes.has(e.to)) {
            e.inCycle = cycles.some((scc) => scc.includes(e.from) && scc.includes(e.to));
        }
        outDeg.set(e.from, (outDeg.get(e.from) ?? 0) + 1);
        inDeg.set(e.to, (inDeg.get(e.to) ?? 0) + 1);
    }

    const nodes: ModuleDependencyNode[] = [...canonicalName.entries()]
        .map(([low, mod]) => {
            const iDeg = inDeg.get(mod) ?? 0;
            const oDeg = outDeg.get(mod) ?? 0;
            return {
                project: projectByMod.get(low) ?? null,
                module: mod,
                procedureCount: procCountByMod.get(low) ?? 0,
                inDegree: iDeg,
                outDegree: oDeg,
                inCycle: cycleNodes.has(mod),
                isHub: iDeg >= 2 && iDeg + oDeg >= 3,
                isIsolated: iDeg === 0 && oDeg === 0,
            };
        })
        .sort(
            (a, b) =>
                b.inDegree + b.outDegree - (a.inDegree + a.outDegree) ||
                compareNames(a.module, b.module),
        );

    return { nodes, edges, cycles };
}

/**
 * Formats a ModuleDependencyGraph as a Mermaid flowchart diagram with
 * collision-free ASCII node IDs for non-ASCII module names.
 */
export function formatDependencyGraphMermaid(depGraph: ModuleDependencyGraph): string {
    const lines: string[] = ['flowchart LR'];
    const idByModule = new Map<string, string>();
    const usedIds = new Set<string>();
    let nextFallback = 1;

    const safeId = (name: string): string => {
        const existing = idByModule.get(name);
        if (existing) return existing;
        const ascii = name.replace(/[^A-Za-z0-9_]/g, '_');
        let candidate = /^[A-Za-z][A-Za-z0-9_]*$/.test(ascii) ? ascii : `M${nextFallback++}`;
        while (usedIds.has(candidate)) {
            candidate = `M${nextFallback++}`;
        }
        usedIds.add(candidate);
        idByModule.set(name, candidate);
        return candidate;
    };

    for (const node of depGraph.nodes) {
        const id = safeId(node.module);
        const label = node.module.replace(/"/g, '&quot;');
        lines.push(`  ${id}["${label} (${node.procedureCount})"]`);
    }
    for (const edge of depGraph.edges) {
        const arrow = edge.inCycle ? '-.->' : '-->';
        const label = edge.callCount === 1 ? '1 call' : `${edge.callCount} calls`;
        lines.push(`  ${safeId(edge.from)} ${arrow}|${label}| ${safeId(edge.to)}`);
    }
    return lines.join('\n');
}
