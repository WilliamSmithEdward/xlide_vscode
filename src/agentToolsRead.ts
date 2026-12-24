import * as vscode from 'vscode';
import { moduleContentToken } from './moduleContentToken';
import type { ProjectAnalysisResult } from './vbaProjectWideAnalysis';
import { analyzeProject } from './vbaProjectWideAnalysis';
import { modulePartHeading, readModuleParts, splitModuleLines, type ModuleLineRange } from './moduleParts';
import { findMacroContainerFiles, findPowerQueryXlsxFiles } from './macroContainerDiscovery';
import { projectIdentityKey } from './projectIdentity';
import { gitChangesReport } from './gitModuleCompare';
import {
    confirmReadOutsideWorkspace,
    noCodeNote,
    textResult,
    type AgentToolsContext,
} from './agentToolsShared';

interface ListModulesInput { filePath: string; }
interface ListSubsInput { filePath: string; moduleName: string; }
interface SearchModulesInput { filePath: string; query: string; isRegex?: boolean; matchCase?: boolean; maxResults?: number; }
interface ReadModuleInput { filePath: string; moduleName: string; startLine?: number; endLine?: number; ranges?: ModuleLineRange[]; procedures?: string[]; }
interface ListSheetsInput { filePath: string; }
interface GetProjectInfoInput { filePath: string; }
interface ValidateProjectInput { filePath: string; }
interface AnalyzeProjectInput { filePath: string; moduleName?: string; }
interface ReadCellsInput { filePath: string; sheet: string; range: string; }
interface ReadFormulasInput { filePath: string; sheet: string; range: string; }
interface ListReferencesInput { filePath: string; }
/** `sheet` is the old name for `surface`, still accepted. */
interface ListShapesInput { filePath: string; surface?: string; sheet?: string; }
interface GitChangesInput { filePath: string; revision?: string; moduleName?: string; }

export function registerReadAgentTools(ctx: AgentToolsContext): vscode.Disposable[] {
    const { bridge, gitDeps, registerTool } = ctx;
    return [
        // ----------------------------------------------------------------
        // xlide_listProjects
        // ----------------------------------------------------------------
        registerTool<Record<string, never>>('xlide_listProjects', {
            async invoke(_options, _token) {
                const [macroUris, pqXlsxUris] = await Promise.all([
                    findMacroContainerFiles(),
                    findPowerQueryXlsxFiles(),
                ]);
                const seen = new Set<string>();
                const files: string[] = [];
                for (const u of [...macroUris, ...pqXlsxUris]) {
                    const key = projectIdentityKey(u.fsPath);
                    if (seen.has(key)) { continue; }
                    seen.add(key);
                    files.push(u.fsPath);
                }
                files.sort((a, b) => a.localeCompare(b));
                return textResult(JSON.stringify(files, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_listModules
        // ----------------------------------------------------------------
        registerTool<ListModulesInput>('xlide_listModules', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const modules = await bridge.call<Array<{ name: string; type: string }>>(
                    'listModules',
                    { path: options.input.filePath },
                    token,
                );
                const note = modules.length === 0 ? await noCodeNote(bridge, options.input.filePath) : '';
                return textResult(`${JSON.stringify(modules, null, 2)}${note}`);
            },
        }),

        // ----------------------------------------------------------------
        // xlide_listSubs
        // ----------------------------------------------------------------
        registerTool<ListSubsInput>('xlide_listSubs', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const subs = await bridge.call<Array<{ name: string; kind: string; line: number }>>(
                    'listSubs',
                    { path: options.input.filePath, module: options.input.moduleName },
                    token,
                );
                return textResult(JSON.stringify(subs, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_searchModules
        // ----------------------------------------------------------------
        registerTool<SearchModulesInput>('xlide_searchModules', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const { filePath, query, isRegex, matchCase, maxResults } = options.input;
                const cap = typeof maxResults === 'number' && Number.isFinite(maxResults)
                    ? Math.min(2000, Math.max(1, Math.floor(maxResults)))
                    : 200;
                let matcher: (line: string) => boolean;
                if (isRegex) {
                    if (query.length > 500) {
                        return textResult('Invalid regular expression: pattern exceeds 500 characters.');
                    }
                    let re: RegExp;
                    try {
                        re = new RegExp(query, matchCase ? 'u' : 'iu');
                    } catch (err) {
                        return textResult(`Invalid regular expression: ${(err as Error).message}`);
                    }
                    matcher = (line) => re.test(line);
                } else {
                    const needle = matchCase ? query : query.toLowerCase();
                    matcher = (line) => (matchCase ? line : line.toLowerCase()).includes(needle);
                }

                const modules = await bridge.call<Array<{ name: string; source?: string }>>(
                    'readModules', { path: filePath }, token,
                );
                const hits: Array<{ moduleName: string; line: number; text: string }> = [];
                let capped = false;
                for (const module of modules) {
                    if (token.isCancellationRequested) {
                        throw new vscode.CancellationError();
                    }
                    if (capped) { break; }
                    if (typeof module.source !== 'string') { continue; }
                    const lines = module.source.split(/\r?\n/);
                    for (let i = 0; i < lines.length; i += 1) {
                        if (!matcher(lines[i])) { continue; }
                        if (hits.length >= cap) { capped = true; break; }
                        hits.push({ moduleName: module.name, line: i + 1, text: lines[i].trim() });
                    }
                }
                // Say so when results were dropped: a truncated list that looks
                // complete is worse than no list.
                const note = capped ? `\n(stopped at ${cap} matches; narrow the query or raise maxResults)` : '';
                return textResult(`${JSON.stringify(hits, null, 2)}${note}`);
            },
        }),

        // ----------------------------------------------------------------
        // xlide_readModule
        // ----------------------------------------------------------------
        registerTool<ReadModuleInput>('xlide_readModule', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const { filePath, moduleName, startLine, endLine, ranges, procedures } = options.input;
                if (ranges !== undefined && !Array.isArray(ranges)) {
                    return textResult('ranges must be a list of {startLine, endLine}.');
                }
                if (procedures !== undefined && !Array.isArray(procedures)) {
                    return textResult('procedures must be a list of procedure names.');
                }
                const result = await bridge.call<{ source: string }>(
                    'readModule',
                    { path: filePath, module: moduleName },
                    token,
                );
                const contentToken = moduleContentToken(result.source);
                const lines = splitModuleLines(result.source);
                // A window or a part is over the WHOLE module, so the token
                // still describes what a later conditional write is checked
                // against.
                if (ranges?.length || procedures?.length) {
                    // Several parts in one call, each under a line that says
                    // which lines it is, so an edit can name them back.
                    const parts = readModuleParts(result.source, { ranges, procedures });
                    if (!parts.ok) {
                        return textResult(parts.message);
                    }
                    return textResult([
                        `contentToken: ${contentToken} (${lines.length} lines)`,
                        ...parts.parts.map((part) => `${modulePartHeading(part)}\n${part.text}`),
                    ].join('\n'));
                }
                if (startLine === undefined && endLine === undefined) {
                    return textResult(`contentToken: ${contentToken} (${lines.length} lines)\n${result.source}`);
                }
                const from = Math.max(1, startLine ?? 1);
                const to = Math.min(lines.length, endLine ?? lines.length);
                return textResult(
                    `contentToken: ${contentToken} (lines ${from}-${to} of ${lines.length})\n${lines.slice(from - 1, to).join('\n')}`,
                );
            },
        }),

        // ----------------------------------------------------------------
        // xlide_listSheets
        // ----------------------------------------------------------------
        registerTool<ListSheetsInput>('xlide_listSheets', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const result = await bridge.call<{ sheets: Array<{ name: string; dimensions: string }> }>(
                    'listSheets',
                    { path: options.input.filePath },
                    token,
                );
                return textResult(JSON.stringify(result.sheets, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_getProjectInfo
        // ----------------------------------------------------------------
        registerTool<GetProjectInfoInput>('xlide_getProjectInfo', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const result = await bridge.call<{
                    modules: Array<{ name: string; type: string }>;
                    sheets: Array<{ name: string; dimensions: string }>;
                    namedRanges: Array<{ name: string; ref: string }>;
                }>('getProjectInfo', { path: options.input.filePath }, token);
                const note = result.modules.length === 0
                    ? await noCodeNote(bridge, options.input.filePath)
                    : '';
                return textResult(`${JSON.stringify(result, null, 2)}${note}`);
            },
        }),

        // ----------------------------------------------------------------
        // xlide_validateProject
        // ----------------------------------------------------------------
        registerTool<ValidateProjectInput>('xlide_validateProject', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const result = await bridge.call<{ issues: string[] }>(
                    'validateProject',
                    { path: options.input.filePath },
                    token,
                );
                return textResult(JSON.stringify(result, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_analyzeProject
        // ----------------------------------------------------------------
        registerTool<AnalyzeProjectInput>('xlide_analyzeProject', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const { filePath, moduleName } = options.input;
                const result = await analyzeProject(bridge, filePath, { token });
                if (!moduleName) {
                    return textResult(JSON.stringify(result, null, 2));
                }
                // Checking one module you just edited should not mean reading
                // back every finding in the project.
                const wanted = moduleName.toLowerCase();
                const forModule = (p: { moduleName: string }) => p.moduleName.toLowerCase() === wanted;
                const problems = result.problems.filter(forModule);
                const scoped: ProjectAnalysisResult = {
                    ...result,
                    moduleCount: 1,
                    problems,
                    suppressedProblems: result.suppressedProblems.filter(forModule),
                    errorCount: problems.filter((p) => p.severity === 'error').length,
                    warningCount: problems.filter((p) => p.severity === 'warning').length,
                };
                return textResult(JSON.stringify(scoped, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_readCells
        // ----------------------------------------------------------------
        registerTool<ReadCellsInput>('xlide_readCells', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const { filePath, sheet, range } = options.input;
                const result = await bridge.call<{ data: unknown[][] }>(
                    'readCells',
                    { path: filePath, sheet, range },
                    token,
                );
                return textResult(JSON.stringify(result.data, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_readFormulas
        // ----------------------------------------------------------------
        registerTool<ReadFormulasInput>('xlide_readFormulas', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const { filePath, sheet, range } = options.input;
                const result = await bridge.call<{ data: unknown[][] }>(
                    'readFormulas',
                    { path: filePath, sheet, range },
                    token,
                );
                return textResult(JSON.stringify(result.data, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_listReferences
        // ----------------------------------------------------------------
        registerTool<ListReferencesInput>('xlide_listReferences', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const result = await bridge.call<{ references: unknown[] }>(
                    'listReferences',
                    { path: options.input.filePath },
                    token,
                );
                return textResult(JSON.stringify(result.references, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_listShapes
        // ----------------------------------------------------------------
        registerTool<ListShapesInput>('xlide_listShapes', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, token) {
                const { filePath } = options.input;
                const surface = options.input.surface ?? options.input.sheet;
                const result = await bridge.call<{ surfaces: unknown[] }>(
                    'listShapes',
                    { path: filePath, ...(surface ? { surface } : {}) },
                    token,
                );
                return textResult(JSON.stringify(result.surfaces, null, 2));
            },
        }),

        // ----------------------------------------------------------------
        // xlide_gitChanges
        // ----------------------------------------------------------------
        // `git diff` on a workbook says "binary files differ"; this reads the
        // committed workbook with the engine and diffs it module by module,
        // so an agent can review a change or write a commit message from it.
        // Refusals (no repository, untracked) come back as a report, so the
        // agent can read the reason instead of catching an error.
        registerTool<GitChangesInput>('xlide_gitChanges', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, _token) {
                const { filePath, revision, moduleName } = options.input;
                const report = await gitChangesReport(gitDeps, filePath, revision || 'HEAD', moduleName);
                return textResult(JSON.stringify(report, null, 2));
            },
        }),
    ];
}
