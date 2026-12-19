import * as vscode from 'vscode';
import { checkModuleContentToken, moduleContentToken } from './moduleContentToken';
import type { ProjectAnalysisResult } from './vbaProjectWideAnalysis';
import * as fs from 'fs';
import * as path from 'path';
import { applyModuleEdits, modulePartHeading, readModuleParts, splitModuleLines, type ModuleEdit, type ModuleLineRange } from './moduleParts';
import { applyImportModuleSyncPlan, selectedModuleSyncItems } from './moduleImport';
import { buildImportModuleSyncPlan, type ImportMode, type ModuleSyncPlan } from './moduleSyncPlan';
import { effectiveProjectModuleSyncSettings } from './projectModuleSyncSettings';
import { errorMessage } from './util/errors';
import { isInWorkspaceFolder } from './util/workspaceUris';
import { ProjectEngine } from './projectEngine';
import { ProjectExplorer } from './projectExplorer';
import { XlideFileSystemProvider } from './xlideFileSystem';
import { VbaSymbolIndex } from './vbaSymbolIndex';
import { findMacroContainerFiles, findPowerQueryXlsxFiles, isPathXlideIgnored } from './macroContainerDiscovery';
import { projectIdentityKey } from './projectIdentity';
import { normalizeIgnorePath } from './xlideIgnore';
import { canAddVbaProjectTo, containerAppNameForPath } from './macroContainerUi';
import {
    agentWriteDiffsEnabled,
    discardPendingAgentReview,
    keepAgentChange,
    onDidChangePendingAgentReviews,
    openAgentReviewDiff,
    pendingAgentReviews,
    pqAgentReviewKey,
    presentAgentModuleWrite,
    registerAgentDiffProvider,
    renamePendingAgentReview,
    revertAgentChange,
    type AgentWriteReviewDeps,
} from './xlideAgentDiff';
import {
    deleteProjectModule,
    renameProjectModule,
    writeProjectModule,
    type ProjectModuleOperationDeps,
} from './projectModuleOperations';
import {
    exportProjectModules,
} from './moduleExport';
import { type ExportMode, type FolderLayout } from './projectSettings';
import { setProjectModuleSyncExportMode } from './projectModuleSyncSettings';
import { analyzeProject } from './vbaProjectWideAnalysis';
import { executeVbaTestRun } from './vbaTestRunPipeline';
import { agentVbaTestArtifactPayloadFromPipeline } from './agentVbaTestArtifacts';
import {
    describeVbaTestSelection,
    summarizeVbaTestRun,
    type VbaTestSelectionOptions,
} from './vbaTestRunner';
import { formatChangeSummary, withWriteAudit } from './xlideWriteAudit';
import { runWriteWithHostCoordination } from './officeWriteCoordinator';
import { registerXlideCommand } from './xlideCommandRegistration';
import { gitChangesReport, gitModuleCompareDeps, type GitModuleCompareDeps } from './gitModuleCompare';
import { registerAgentMcpProvider } from './agentMcpProvider';
import type { AgentMcpToolManifestEntry } from './agentMcpServer';
import type { PowerQueryDetail, PowerQueryProjectListing } from './vba/powerQuery/workbookPowerQuery';
import { previewPowerQuery } from './powerQuery/pqLivePreview';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';

// --------------------------------------------------------------------------
// Input types matching the inputSchema in package.json
// --------------------------------------------------------------------------

interface ListModulesInput { filePath: string; }
interface ListSubsInput    { filePath: string; moduleName: string; }
interface SearchModulesInput { filePath: string; query: string; isRegex?: boolean; matchCase?: boolean; maxResults?: number; }
interface ReadModuleInput  { filePath: string; moduleName: string; startLine?: number; endLine?: number; ranges?: ModuleLineRange[]; procedures?: string[]; }
interface WriteModuleInput { filePath: string; moduleName: string; source: string; expectedContentToken?: string; kind?: string; }
interface EditModuleInput  { filePath: string; moduleName: string; expectedContentToken?: string; edits?: ModuleEdit[]; }
interface RenameModuleInput { filePath: string; moduleName: string; newName: string; }
interface DeleteModuleInput { filePath: string; moduleName: string; }
interface ListSheetsInput  { filePath: string; }
interface GetProjectInfoInput { filePath: string; }
interface ValidateProjectInput { filePath: string; }
interface AnalyzeProjectInput { filePath: string; moduleName?: string; }
interface RunVbaTestsInput {
    filePath: string;
    moduleName?: string;
    procedureName?: string;
    testIds?: string[];
    includeTags?: string[];
    excludeTags?: string[];
    failFast?: boolean;
    includeHostEvents?: boolean;
}
interface CreateProjectInput { filePath: string; }
interface ReadCellsInput   { filePath: string; sheet: string; range: string; }
interface ReadFormulasInput { filePath: string; sheet: string; range: string; }
interface WriteCellsInput  { filePath: string; sheet: string; startCell: string; data: unknown[][]; }
/** `sheet` is the old name for `surface`, still accepted. */
interface ListReferencesInput { filePath: string; }
interface AddReferenceInput { filePath: string; library: string; }
interface RemoveReferenceInput { filePath: string; library: string; }
interface ListShapesInput  { filePath: string; surface?: string; sheet?: string; }
interface EditShapeInput {
    filePath: string;
    surface?: string;
    sheet?: string;
    action: 'add' | 'update' | 'delete';
    name?: string;
    type?: string;
    range?: string;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    text?: string;
    macro?: string;
    linkedCell?: string;
    inputRange?: string;
    altText?: string;
    newName?: string;
    hidden?: boolean;
    rotation?: number;
    zOrder?: string;
    fill?: Record<string, unknown>;
    line?: Record<string, unknown>;
    font?: Record<string, unknown>;
}
interface ExportModulesInput { filePath: string; exportFolder?: string; exportMode?: ExportMode; folderLayout?: FolderLayout; }
interface ImportModulesInput { filePath: string; importFolder?: string; importMode?: ImportMode; folderLayout?: FolderLayout; adjustFolderAnnotations?: boolean; modules?: string[]; }
interface ConfigureExportModeInput { filePath: string; exportMode: ExportMode; }
interface GitChangesInput { filePath: string; revision?: string; moduleName?: string; }
interface ListQueriesInput { filePath: string; }
interface ReadQueryInput { filePath: string; queryName: string; }
interface WriteQueryInput { filePath: string; queryName: string; formula: string; description?: string; groupId?: string; isPrivate?: boolean; expectedContentToken?: string; }
interface RenameQueryInput { filePath: string; queryName: string; newName: string; updateReferences?: boolean; }
interface DeleteQueryInput { filePath: string; queryName: string; }
interface PreviewQueryInput { filePath: string; queryName: string; maxRows?: number; stepName?: string; formula?: string; }

function shapeActionTitle(action: string): string {
    return action === 'add' ? 'Add shape' : action === 'delete' ? 'Delete shape' : 'Change shape';
}

function localizedShapeActionTitle(action: string): string {
    return action === 'add'
        ? uiT('ui.commands.agent.shapeAddTitle')
        : action === 'delete'
            ? uiT('ui.commands.agent.shapeDeleteTitle')
            : uiT('ui.commands.agent.shapeChangeTitle');
}

function textResult(value: string): vscode.LanguageModelToolResult {
    return new vscode.LanguageModelToolResult([
        new vscode.LanguageModelTextPart(value),
    ]);
}

/** `text` as an inline code span, fenced past any backticks it holds. */
function codeSpan(text: string): string {
    const longest = Math.max(0, ...(text.match(/`+/g) ?? []).map((run) => run.length));
    const fence = '`'.repeat(longest + 1);
    return `${fence} ${text} ${fence}`;
}

/**
 * The prepareInvocation of a tool that only reads. A file in the workspace
 * is read without asking. Anything else asks first. An agent following
 * instructions planted in a module or a cell could otherwise pull code and
 * data from any Office file the user can open into the chat.
 */
function confirmReadOutsideWorkspace(filePath: unknown): vscode.PreparedToolInvocation | undefined {
    if (typeof filePath === 'string' && isInWorkspaceFolder(filePath)) {
        return undefined;
    }
    const shown = typeof filePath === 'string' ? codeSpan(filePath) : uiT('ui.commands.agent.aFile');
    return {
        confirmationMessages: {
            title: uiT('ui.commands.agent.readOutsideWorkspaceTitle'),
            message: new vscode.MarkdownString(
                uiT('ui.commands.agent.readOutsideWorkspaceMessage', { shown }),
            ),
        },
    };
}

/**
 * The line a listing tool adds when it found no code, said plainly enough
 * that an agent does not read it as a failure.
 *
 * A bare `[]` is ambiguous in a way that matters: a project with nothing in
 * it will take a new module, and a file with no project at all will not.
 * Neither is an error - a workbook saved as .xlsm before the first macro is
 * written has no VBA project in it, and XLIDE reads it perfectly well - so
 * the answer says which state it is rather than leaving an agent to find out
 * by having a write refused.
 */
async function noCodeNote(bridge: ProjectEngine, filePath: string): Promise<string> {
    const name = path.basename(filePath);
    const app = containerAppNameForPath(filePath);
    let hasVbaProject: boolean;
    try {
        ({ hasVbaProject } = await bridge.call<{ hasVbaProject: boolean }>(
            'hasVbaProject', { path: filePath },
        ));
    } catch {
        return '';
    }
    return hasVbaProject
        ? `\n\n${name} has a VBA project with no modules in it yet. This is not an error; `
            + 'xlide_writeModule adds the first one.'
        : `\n\n${name} has no VBA project in it at all, which is how ${app} saves a macro-enabled `
            + 'file that has never held a macro. This is not an error and there is nothing to '
            + 'retry: XLIDE read the file fine. xlide_writeModule cannot put the first module in. '
            + (canAddVbaProjectTo(filePath)
                ? "Ask the user to add a project: the file's \"No VBA in this file yet\" row in the XLIDE tree "
                    + 'offers Add VBA Project. '
                : `This is a legacy file, so the first macro has to be written in ${app} and saved. `)
            + 'Everything else about the file (sheets, cells, shapes) is readable and writable now.';
}

function vbaTestSelectionFromInput(input: RunVbaTestsInput): VbaTestSelectionOptions | undefined {
    const selection: VbaTestSelectionOptions = {
        moduleName: input.moduleName,
        procedureName: input.procedureName,
        testIds: input.testIds,
        includeTags: input.includeTags,
        excludeTags: input.excludeTags,
    };
    if (
        !selection.moduleName &&
        !selection.procedureName &&
        !selection.testIds?.length &&
        !selection.includeTags?.length &&
        !selection.excludeTags?.length
    ) {
        return undefined;
    }
    return selection;
}

function isAbsoluteCrossPlatform(value: string): boolean {
    return value.startsWith('/') || value.startsWith('\\') || /^[a-zA-Z]:[/\\]/.test(value);
}

function resolveFolderAgainstFile(folder: string, filePath: string | undefined): string {
    if (isAbsoluteCrossPlatform(folder) || !filePath) {
        return folder;
    }
    const normFile = normalizeIgnorePath(filePath);
    const lastSlash = normFile.lastIndexOf('/');
    const baseDir = lastSlash > 0 ? normFile.slice(0, lastSlash) : lastSlash === 0 ? '/' : '';
    return baseDir ? normalizeIgnorePath(`${baseDir}/${folder}`) : folder;
}

async function findIgnoredToolPath(input: Record<string, unknown>): Promise<string | undefined> {
    const filePath = typeof input.filePath === 'string' && input.filePath.length > 0
        ? input.filePath
        : undefined;
    if (filePath && await isPathXlideIgnored(filePath)) {
        return filePath;
    }
    for (const folderKey of ['exportFolder', 'importFolder'] as const) {
        const folder = input[folderKey];
        if (typeof folder === 'string' && folder.length > 0) {
            const resolved = resolveFolderAgainstFile(folder, filePath);
            if (await isPathXlideIgnored(resolved, { isDirectory: true })) {
                return folder;
            }
        }
    }
    return undefined;
}

export function registerAgentTools(
    context: vscode.ExtensionContext,
    bridge: ProjectEngine,
    explorer: ProjectExplorer,
    fsProvider: XlideFileSystemProvider,
    vbaIndex: VbaSymbolIndex,
    gitDeps: GitModuleCompareDeps = gitModuleCompareDeps(bridge),
    log?: (line: string) => void,
    pqFsProvider?: { notifyQueryChanged(projectPath: string, queryName: string): void },
): vscode.Disposable[] {
    const registeredTools = new Map<string, vscode.LanguageModelTool<Record<string, unknown>>>();
    const registerTool = <T>(
        name: string,
        tool: vscode.LanguageModelTool<T>,
    ): vscode.Disposable => {
        const guarded: vscode.LanguageModelTool<T> = {
            ...tool,
            async invoke(options, token) {
                const input = (options?.input ?? {}) as Record<string, unknown>;
                const blocked = await findIgnoredToolPath(input);
                if (blocked !== undefined) {
                    throw new Error(`Refused: "${blocked}" is ignored by .xlideignore.`);
                }
                return tool.invoke(options, token);
            },
        };
        registeredTools.set(name, guarded as unknown as vscode.LanguageModelTool<Record<string, unknown>>);
        return vscode.lm.registerTool(name, guarded);
    };
    const ops: ProjectModuleOperationDeps = { bridge, explorer, fsProvider, vbaIndex };
    // Revert runs through the same audited write path as the tools, so the
    // audit log shows the user's revert next to the agent write it undoes.
    const agentDiffDeps: AgentWriteReviewDeps = {
        readModuleSource: async (filePath: string, moduleName: string): Promise<string> => {
            const current = await bridge.call<{ source: string }>(
                'readModule', { path: filePath, module: moduleName },
            );
            return current.source;
        },
        writeModuleSource: async (filePath: string, moduleName: string, source: string): Promise<void> => {
            await withWriteAudit({
                command: 'xlide.revertAgentChange',
                operation: 'write-module',
                projectPath: filePath,
                moduleName,
                failedSummary: 'Revert agent change: 0 changed, 1 failed',
            }, async () => ({
                // agentReviewHandled: the revert resolves its own review.
                result: await writeProjectModule(
                    ops,
                    { filePath, moduleName, source },
                    { agentReviewHandled: true },
                ),
                summary: 'Revert agent change: 1 changed',
            }));
        },
        deleteModule: async (filePath: string, moduleName: string): Promise<void> => {
            await withWriteAudit({
                command: 'xlide.revertAgentChange',
                operation: 'delete-module',
                projectPath: filePath,
                moduleName,
                failedSummary: 'Revert agent change: 0 changed, 1 failed',
            }, async () => ({
                result: await deleteProjectModule(ops, { filePath, moduleName }),
                summary: 'Revert agent change: 1 removed',
            }));
        },
        readPowerQueryFormula: async (filePath: string, queryName: string): Promise<string> => {
            const current = await bridge.call<PowerQueryDetail>(
                'readPowerQuery', { path: filePath, query: queryName },
            );
            return current.formula;
        },
        writePowerQueryFormula: async (filePath: string, queryName: string, formula: string): Promise<void> => {
            await withWriteAudit({
                command: 'xlide.revertAgentChange',
                operation: 'writePowerQuery',
                projectPath: filePath,
                moduleName: queryName,
                failedSummary: `Revert agent Power Query "${queryName}": 0 changed, 1 failed`,
            }, async () => {
                await runWriteWithHostCoordination(filePath, () => bridge.call('writePowerQuery', {
                    path: filePath,
                    query: queryName,
                    formula,
                }));
                return { result: true, summary: `Revert agent Power Query "${queryName}": 1 changed` };
            });
            pqFsProvider?.notifyQueryChanged(filePath, queryName);
            explorer.refreshPowerQueries(filePath);
        },
        deletePowerQuery: async (filePath: string, queryName: string): Promise<void> => {
            await withWriteAudit({
                command: 'xlide.revertAgentChange',
                operation: 'deletePowerQuery',
                projectPath: filePath,
                moduleName: queryName,
                failedSummary: `Revert agent Power Query "${queryName}": 0 removed, 1 failed`,
            }, async () => {
                await runWriteWithHostCoordination(filePath, () => bridge.call('deletePowerQuery', {
                    path: filePath,
                    query: queryName,
                }));
                return { result: true, summary: `Revert agent Power Query "${queryName}": 1 removed` };
            });
            pqFsProvider?.notifyQueryChanged(filePath, queryName);
            explorer.refreshPowerQueries(filePath);
        },
    };
    /**
     * Writes a module the way the write tools do, and presents the write for
     * review when the call is chat-driven: the before-image the caller read,
     * against what the module holds now. The summary line for the result.
     */
    async function writeModuleForAgent(request: {
        command: 'xlide_writeModule' | 'xlide_editModule';
        operationLabel: string;
        filePath: string;
        moduleName: string;
        source: string;
        kind?: string;
        wantsReview: boolean;
        before: { source: string; existed: boolean };
    }): Promise<string> {
        const { filePath, moduleName, kind } = request;
        const { summary } = await withWriteAudit({
            command: request.command,
            operation: 'write-module',
            projectPath: filePath,
            moduleName,
            failedSummary: `${request.operationLabel}: 0 changed, 1 failed`,
        }, async () => {
            // agentReviewHandled only when a review will actually be
            // presented below; a token-less programmatic write is tracked
            // like any other out-of-band write.
            const result = await writeProjectModule(
                ops,
                { filePath, moduleName, source: request.source, ...(kind !== undefined ? { kind } : {}) },
                { agentReviewHandled: request.wantsReview },
            );
            return {
                result,
                summary: formatChangeSummary({ operation: request.operationLabel, changed: [moduleName] }),
            };
        });
        if (request.wantsReview) {
            let afterSource = request.source;
            try {
                afterSource = await agentDiffDeps.readModuleSource(filePath, moduleName);
            } catch {
                // The write succeeded; the review still opens with the
                // requested source as the after-image.
            }
            void presentAgentModuleWrite(filePath, moduleName, {
                before: request.before.source,
                beforeExisted: request.before.existed,
                after: afterSource,
            });
        }
        return summary;
    }

    /**
     * The plan an import call describes and the items it applies: what the
     * confirmation shows, and what invoke runs. The folder is the call's, or
     * the one the project's settings record from its last export.
     */
    async function planImport(
        input: ImportModulesInput,
    ): Promise<{ plan: ModuleSyncPlan; selectedIds: string[] } | { refused: string }> {
        const { filePath, importMode, folderLayout, adjustFolderAnnotations, modules } = input;
        if (importMode !== undefined && importMode !== 'updateOnly' && importMode !== 'trueUpStandardClass') {
            return { refused: `importMode must be 'updateOnly' or 'trueUpStandardClass', not '${String(importMode)}'.` };
        }
        if (folderLayout !== undefined && folderLayout !== 'flat' && folderLayout !== 'folders') {
            return { refused: `folderLayout must be 'flat' or 'folders', not '${String(folderLayout)}'.` };
        }
        if (modules !== undefined && (!Array.isArray(modules) || modules.some((name) => typeof name !== 'string'))) {
            return { refused: 'modules must be a list of module names.' };
        }
        const settings = await effectiveProjectModuleSyncSettings(filePath);
        const folder = input.importFolder ?? settings.folderPath;
        if (!folder) {
            return {
                refused: 'No folder to import from: pass importFolder, or export first, which records the folder in '
                    + `${path.basename(settings.settingsPath)}.`,
            };
        }
        if (!path.isAbsolute(folder)) {
            return { refused: 'importFolder must be an absolute path.' };
        }
        let isFolder = false;
        try {
            isFolder = (await fs.promises.stat(folder)).isDirectory();
        } catch {
            // Not there: refused below.
        }
        if (!isFolder) {
            return { refused: `"${folder}" is not a folder.` };
        }
        const plan = await buildImportModuleSyncPlan(bridge, {
            projectPath: filePath,
            importFolder: folder,
            importMode: importMode ?? settings.importMode,
            folderLayout: folderLayout ?? settings.folderLayout,
            folderPathSource: input.importFolder ? 'session' : settings.folderPathSource,
            importModeSource: importMode ? 'session' : settings.importModeSource,
            folderLayoutSource: folderLayout ? 'session' : settings.folderLayoutSource,
            adjustFolderAnnotations: adjustFolderAnnotations === true,
            settingsPath: settings.settingsPath,
            // The confirmation counts the items and the apply writes them;
            // nobody looks at a diff.
            withDiffs: false,
        });
        // What the preview would check, plus the files it would list as
        // unchanged or skipped, so the result says what became of every file.
        let items = plan.items.filter((item) =>
            item.checked || item.status === 'unchanged' || item.status === 'skipping-import');
        if (modules?.length) {
            const wanted = new Set(modules.map((name) => name.toLowerCase()));
            const known = new Set(plan.items.map((item) => item.moduleName.toLowerCase()));
            const missing = modules.filter((name) => !known.has(name.toLowerCase()));
            if (missing.length > 0) {
                const files = plan.items.map((item) => item.relativeName).sort().join(', ') || 'no module files';
                return {
                    refused: `No file in ${folder} is for ${missing.map((name) => `"${name}"`).join(', ')}. `
                        + `The folder has: ${files}.`,
                };
            }
            items = plan.items.filter((item) => wanted.has(item.moduleName.toLowerCase()));
        }
        return { plan, selectedIds: items.map((item) => item.id) };
    }

    const disposables: vscode.Disposable[] = [
        registerAgentDiffProvider(),
        // The tree marks follow pending reviews: redraw the module that gained
        // or lost one, and the folders it sits under.
        onDidChangePendingAgentReviews((change) => {
            explorer.refreshAgentReviewMarks(change.filePath, change.moduleName);
        }),
        registerXlideCommand('xlide.reviewAgentChange', async (node?: { filePath?: string; moduleName?: string; pqQueryName?: string }) => {
            const targetKey = node?.moduleName ?? (node?.pqQueryName ? pqAgentReviewKey(node.pqQueryName) : undefined);
            if (!node?.filePath || !targetKey) {
                return;
            }
            await openAgentReviewDiff(node.filePath, targetKey);
        }),
        registerXlideCommand('xlide.keepAgentChange', (node?: { filePath?: string; moduleName?: string; pqQueryName?: string }) => {
            const targetKey = node?.moduleName ?? (node?.pqQueryName ? pqAgentReviewKey(node.pqQueryName) : undefined);
            if (!node?.filePath || !targetKey) {
                return;
            }
            keepAgentChange(node.filePath, targetKey);
        }),
        registerXlideCommand('xlide.revertAgentChange', async (node?: { filePath?: string; moduleName?: string; pqQueryName?: string }) => {
            const targetKey = node?.moduleName ?? (node?.pqQueryName ? pqAgentReviewKey(node.pqQueryName) : undefined);
            if (!node?.filePath || !targetKey) {
                return;
            }
            await revertAgentChange(agentDiffDeps, node.filePath, targetKey);
        }),
        // The buttons above the tree (issue #94): every pending review at
        // once. Revert asks first, since it writes every module back.
        registerXlideCommand('xlide.keepAllAgentChanges', () => {
            for (const { filePath, moduleName } of pendingAgentReviews()) {
                keepAgentChange(filePath, moduleName);
            }
        }),
        registerXlideCommand('xlide.revertAllAgentChanges', async () => {
            const pending = pendingAgentReviews();
            if (pending.length === 0) {
                return;
            }
            const revertAllBtn = uiT('ui.commands.agent.revertAllButton');
            const choice = await vscode.window.showWarningMessage(
                pending.length === 1
                    ? uiT('ui.commands.agent.revertAllTitleOne')
                    : uiT('ui.commands.agent.revertAllTitleMany', { count: pending.length }),
                {
                    modal: true,
                    detail: uiT('ui.commands.agent.revertAllDetail'),
                },
                revertAllBtn,
            );
            if (choice !== revertAllBtn) {
                return;
            }
            for (const { filePath, moduleName } of pending) {
                await revertAgentChange(agentDiffDeps, filePath, moduleName);
            }
        }),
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
        // xlide_writeModule  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<WriteModuleInput>('xlide_writeModule', {
            async invoke(options, _token) {
                const { filePath, moduleName, source, expectedContentToken } = options.input;
                if (typeof source !== 'string') {
                    return textResult('source must be a string.');
                }
                // What a create makes. The description offered kind='class'
                // and the tool never read it, so every new module was standard.
                const kind = options.input.kind?.toLowerCase();
                if (kind !== undefined && kind !== 'standard' && kind !== 'class') {
                    return textResult(`kind must be 'standard' or 'class', not '${options.input.kind}'.`);
                }
                // Only chat-driven invocations carry a toolInvocationToken;
                // programmatic calls get no review surface.
                const wantsReview = options.toolInvocationToken !== undefined
                    && agentWriteDiffsEnabled();
                let existingModule: { name: string; type: string } | undefined;
                if (kind !== undefined || expectedContentToken || wantsReview) {
                    existingModule = (await bridge.call<Array<{ name: string; type: string }>>(
                        'listModules', { path: filePath },
                    )).find((module) => module.name.toLowerCase() === moduleName.toLowerCase());
                }
                if (kind !== undefined && existingModule && existingModule.type !== kind) {
                    // Given for a module of the other kind, the code went into that
                    // module as it was: class code in a standard module, where `Me`
                    // does not compile.
                    return textResult(
                        `"${existingModule.name}" is already a ${existingModule.type} module, and kind only chooses what a new `
                        + 'module is. Write it without kind, or use a name no module has.',
                    );
                }
                // The before-image feeds both the stale-token check and the
                // keep/revert review; a missing module (a create) reads as ''.
                // Only treat a module as newly created when listModules confirmed
                // it does not exist, so a transient readModule failure cannot
                // record beforeExisted=false and cause Revert to delete it.
                let beforeSource = '';
                let beforeExisted = false;
                if ((expectedContentToken || wantsReview) && existingModule) {
                    const current = await bridge.call<{ source: string }>(
                        'readModule', { path: filePath, module: existingModule.name },
                    );
                    beforeSource = current.source;
                    beforeExisted = true;
                }
                if (expectedContentToken) {
                    const stale = checkModuleContentToken(beforeSource, expectedContentToken, moduleName);
                    if (stale) {
                        return textResult(stale.message);
                    }
                }
                const summary = await writeModuleForAgent({
                    command: 'xlide_writeModule',
                    operationLabel: 'Write module',
                    filePath,
                    moduleName,
                    source,
                    kind,
                    wantsReview,
                    before: { source: beforeSource, existed: beforeExisted },
                });
                return textResult(`${summary}\nModule "${moduleName}" written successfully.`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, moduleName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.writeModuleInvocation', { moduleName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.writeModuleTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.writeModuleMessage', { moduleName, filePath }),
                        ),
                    },
                };
            },
        }),

        // ----------------------------------------------------------------
        // xlide_editModule  (requires user confirmation)
        // ----------------------------------------------------------------
        // Parts of a module changed in one call (issue #95): line ranges and
        // procedures, named as the read showed them. The edits only mean
        // anything against that read, so the token is required here where
        // the whole-module write leaves it optional.
        registerTool<EditModuleInput>('xlide_editModule', {
            async invoke(options, _token) {
                const { filePath, moduleName, expectedContentToken, edits } = options.input;
                if (!expectedContentToken) {
                    return textResult(
                        'expectedContentToken is required: the edits name lines of the module as xlide_readModule '
                        + 'last showed it. Read the module and pass the contentToken from that read.',
                    );
                }
                if (!Array.isArray(edits) || edits.length === 0) {
                    return textResult('edits must list at least one edit.');
                }
                let before: string;
                try {
                    before = (await bridge.call<{ source: string }>('readModule', { path: filePath, module: moduleName })).source;
                } catch (err) {
                    return textResult(
                        `Module "${moduleName}" could not be read: ${errorMessage(err)}. `
                        + 'xlide_editModule changes a module the file has; xlide_writeModule creates one.',
                    );
                }
                const stale = checkModuleContentToken(before, expectedContentToken, moduleName);
                if (stale) {
                    return textResult(stale.message);
                }
                const edited = applyModuleEdits(before, edits);
                if (!edited.ok) {
                    return textResult(edited.message);
                }
                const wantsReview = options.toolInvocationToken !== undefined && agentWriteDiffsEnabled();
                const summary = await writeModuleForAgent({
                    command: 'xlide_editModule',
                    operationLabel: 'Edit module',
                    filePath,
                    moduleName,
                    source: edited.source,
                    wantsReview,
                    before: { source: before, existed: true },
                });
                const now = await agentDiffDeps.readModuleSource(filePath, moduleName).catch(() => edited.source);
                const lines = [
                    summary,
                    `Module "${moduleName}" edited. contentToken: ${moduleContentToken(now)} (${splitModuleLines(now).length} lines)`,
                ];
                // The engine stores a module as it keeps one: blank lines
                // above its code are dropped. Where that moved the lines, the
                // arithmetic below would name the wrong ones.
                if (now.replace(/\r\n?/g, '\n') === edited.source.replace(/\r\n?/g, '\n')) {
                    lines.push(...edited.applied.map((edit) => edit.newStartLine === undefined
                        ? `- ${edit.label}: removed`
                        : `- ${edit.label}: now lines ${edit.newStartLine}-${edit.newEndLine}`));
                } else {
                    lines.push('The module was stored in a different layout than the edits made (blank lines above its code are dropped); read it again for line numbers.');
                }
                return textResult(lines.join('\n'));
            },
            async prepareInvocation(options, _token) {
                const { filePath, moduleName, edits } = options.input;
                const count = Array.isArray(edits) ? edits.length : 0;
                return {
                    invocationMessage: uiT('ui.commands.agent.editModuleInvocation', { moduleName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.editModuleTitle'),
                        message: new vscode.MarkdownString(
                            count === 1
                                ? uiT('ui.commands.agent.editModuleMessageOne', { moduleName, filePath })
                                : uiT('ui.commands.agent.editModuleMessageMany', { count, moduleName, filePath }),
                        ),
                    },
                };
            },
        }),

        // ----------------------------------------------------------------
        // xlide_renameModule  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<RenameModuleInput>('xlide_renameModule', {
            async invoke(options, _token) {
                const { filePath, moduleName, newName } = options.input;
                let renamedTo = newName;
                const { summary } = await withWriteAudit({
                    command: 'xlide_renameModule',
                    operation: 'rename-module',
                    projectPath: filePath,
                    moduleName,
                    failedSummary: 'Rename module: 0 changed, 1 failed',
                }, async () => {
                    const result = await renameProjectModule(ops, { filePath, moduleName, newName });
                    // An Access form's module keeps its prefix: `Form_Customers`.
                    renamedTo = result.moduleName ?? newName;
                    return {
                        result,
                        moduleName: renamedTo,
                        summary: formatChangeSummary({
                            operation: 'Rename module',
                            changed: [`${moduleName} -> ${renamedTo}`],
                        }),
                    };
                });
                return textResult(`${summary}\nModule "${moduleName}" renamed to "${renamedTo}".`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, moduleName, newName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.renameModuleInvocation', { moduleName, newName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.renameModuleTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.renameModuleMessage', { moduleName, newName, filePath }),
                        ),
                    },
                };
            },
        }),

        // ----------------------------------------------------------------
        // xlide_deleteModule  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<DeleteModuleInput>('xlide_deleteModule', {
            async invoke(options, _token) {
                const { filePath, moduleName } = options.input;
                const { summary } = await withWriteAudit({
                    command: 'xlide_deleteModule',
                    operation: 'delete-module',
                    projectPath: filePath,
                    moduleName,
                    failedSummary: 'Delete module: 0 changed, 1 failed',
                }, async () => {
                    const result = await deleteProjectModule(ops, { filePath, moduleName });
                    return {
                        result,
                        summary: formatChangeSummary({
                            operation: 'Delete module',
                            changed: [moduleName],
                        }),
                    };
                });
                return textResult(`${summary}\nModule "${moduleName}" deleted.`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, moduleName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.deleteModuleInvocation', { moduleName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.deleteModuleTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.deleteModuleMessage', { moduleName, filePath }),
                        ),
                    },
                };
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
        // xlide_runVbaTests
        // ----------------------------------------------------------------
        registerTool<RunVbaTestsInput>('xlide_runVbaTests', {
            async invoke(options, _token) {
                const { filePath, failFast, includeHostEvents } = options.input;
                const selection = vbaTestSelectionFromInput(options.input);
                const result = await executeVbaTestRun(bridge, filePath, { selection, failFast });
                if (result.kind === 'blocked-support') {
                    return textResult(JSON.stringify({
                        ok: false,
                        blocked: true,
                        reason: 'test-support',
                        filePath,
                        support: result.support,
                    }, null, 2));
                }
                if (result.kind === 'blocked-com') {
                    return textResult(JSON.stringify({
                        ok: false,
                        blocked: true,
                        reason: 'office-com',
                        filePath,
                        runtime: result.runtime,
                    }, null, 2));
                }
                if (result.kind === 'blocked-busy') {
                    return textResult(JSON.stringify({
                        ok: false,
                        blocked: true,
                        reason: 'run-in-progress',
                        filePath,
                        activeRun: result.activeRunDescription,
                        advice: 'A VBA test run is already executing. Wait for it to finish, then retry.',
                    }, null, 2));
                }

                const { execution } = result;
                const summary = summarizeVbaTestRun(execution.report);
                const ok = summary.failed === 0 &&
                    summary.timeout === 0 &&
                    summary.hostError === 0 &&
                    summary.xpass === 0;
                const artifacts = agentVbaTestArtifactPayloadFromPipeline(result.artifacts);
                return textResult(JSON.stringify({
                    ok,
                    summary,
                    artifacts,
                    report: execution.report,
                    ...(includeHostEvents ? { hostEvents: execution.hostEvents } : {}),
                }, null, 2));
            },
            async prepareInvocation(options, _token) {
                const { filePath, failFast } = options.input;
                const selection = vbaTestSelectionFromInput(options.input);
                const scope = describeVbaTestSelection(selection) || uiT('ui.commands.agent.allTestsScope');
                const app = containerAppNameForPath(filePath);
                return {
                    invocationMessage: uiT('ui.commands.agent.runTestsInvocation', { filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.runTestsTitle'),
                        message: new vscode.MarkdownString(
                            failFast
                                ? uiT('ui.commands.agent.runTestsMessageFailFast', { scope, filePath, app })
                                : uiT('ui.commands.agent.runTestsMessage', { scope, filePath, app }),
                        ),
                    },
                };
            },
        }),

        // ----------------------------------------------------------------
        // xlide_createProject
        // ----------------------------------------------------------------
        registerTool<CreateProjectInput>('xlide_createProject', {
            async invoke(options, _token) {
                const { filePath } = options.input;
                const { result } = await withWriteAudit({
                    command: 'xlide_createProject',
                    operation: 'create-project',
                    projectPath: filePath,
                    failedSummary: 'Create project: 0 changed, 1 failed',
                }, async () => {
                    if (!path.isAbsolute(filePath)) {
                        // A relative path resolves against this process's cwd, which
                        // is not the user's workspace, so the existsSync overwrite guard
                        // below could check a different directory than the write.
                        throw new Error(
                            `xlide_createProject requires an absolute filePath (got "${filePath}").`,
                        );
                    }
                    if (fs.existsSync(filePath)) {
                        throw new Error(
                            `File already exists: "${filePath}". ` +
                            `xlide_createProject does not overwrite existing projects - choose a different filePath.`,
                        );
                    }
                    const result = await bridge.call<{ ok: boolean; path: string }>(
                        'createProject',
                        { path: filePath },
                    );
                    explorer.refresh();
                    return {
                        result,
                        summary: formatChangeSummary({
                            operation: 'Create project',
                            changed: [filePath],
                        }),
                    };
                });
                return textResult(JSON.stringify(result, null, 2));
            },
            async prepareInvocation(options, _token) {
                const { filePath } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.createProjectInvocation', { filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.createProjectTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.createProjectMessage', {
                                app: containerAppNameForPath(filePath),
                                filePath,
                            }),
                        ),
                    },
                };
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
        // xlide_writeCells  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<WriteCellsInput>('xlide_writeCells', {
            async invoke(options, _token) {
                const { filePath, sheet, startCell, data } = options.input;
                const { summary } = await withWriteAudit({
                    command: 'xlide_writeCells',
                    operation: 'write-cells',
                    projectPath: filePath,
                    failedSummary: 'Write cells: 0 changed, 1 failed',
                }, async () => {
                    // Coordinated like a module write: with the workbook open in
                    // Excel, the lock is handled the way the user's setting says.
                    const result = await runWriteWithHostCoordination(filePath, () => bridge.call('writeCells', {
                        path: filePath,
                        sheet,
                        startCell,
                        data,
                    }));
                    return {
                        result,
                        summary: formatChangeSummary({
                            operation: 'Write cells',
                            changed: [`${sheet}!${startCell}`],
                        }),
                    };
                });
                return textResult(`${summary}\nCells written to sheet "${sheet}" starting at "${startCell}".`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, sheet, startCell } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.writeCellsInvocation', { sheet, filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.writeCellsTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.writeCellsMessage', { sheet, startCell, filePath }),
                        ),
                    },
                };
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
        // xlide_addReference  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<AddReferenceInput>('xlide_addReference', {
            async invoke(options, _token) {
                const { filePath, library } = options.input;
                const { result, summary } = await withWriteAudit({
                    command: 'xlide_addReference',
                    operation: 'add-reference',
                    projectPath: filePath,
                    failedSummary: 'Add reference: 0 changed, 1 failed',
                }, async () => {
                    // Writing the project, so it is coordinated with the host
                    // the same way a module write is.
                    const added = await runWriteWithHostCoordination(filePath, () =>
                        bridge.call<{ added: boolean; name: string }>('addReference', {
                            path: filePath,
                            library,
                        }));
                    return {
                        result: added,
                        summary: formatChangeSummary({
                            operation: 'Add reference',
                            changed: added.added ? [added.name] : [],
                        }),
                    };
                });
                return textResult(result.added
                    ? `${summary}\nThe project now references ${result.name}, so its VBA can name ${result.name} types early bound.`
                    : `The project already references ${result.name}; nothing was changed.`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, library } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.addReferenceInvocation', { library, filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.addReferenceTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.addReferenceMessage', { library, filePath }),
                        ),
                    },
                };
            },
        }),

        // ----------------------------------------------------------------
        // xlide_removeReference  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<RemoveReferenceInput>('xlide_removeReference', {
            async invoke(options, _token) {
                const { filePath, library } = options.input;
                const { result, summary } = await withWriteAudit({
                    command: 'xlide_removeReference',
                    operation: 'remove-reference',
                    projectPath: filePath,
                    failedSummary: 'Remove reference: 0 changed, 1 failed',
                }, async () => {
                    const gone = await runWriteWithHostCoordination(filePath, () =>
                        bridge.call<{ removed: boolean; name: string }>('removeReference', {
                            path: filePath,
                            library,
                        }));
                    return {
                        result: gone,
                        summary: formatChangeSummary({
                            operation: 'Remove reference',
                            changed: gone.removed ? [gone.name] : [],
                        }),
                    };
                });
                return textResult(result.removed
                    ? `${summary}\nThe project no longer references ${result.name}. Code that named ${result.name} types early bound no longer compiles.`
                    : `The project does not reference ${result.name}; nothing was changed.`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, library } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.removeReferenceInvocation', { library, filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.removeReferenceTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.removeReferenceMessage', { library, filePath }),
                        ),
                    },
                };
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
        // xlide_editShape  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<EditShapeInput>('xlide_editShape', {
            async invoke(options, _token) {
                const { filePath, surface: named, sheet, ...edit } = options.input;
                // Word's body is the surface a caller who names none means.
                const surface = named ?? sheet ?? '';
                const { result, summary } = await withWriteAudit({
                    command: 'xlide_editShape',
                    operation: 'edit-shape',
                    projectPath: filePath,
                    failedSummary: `${shapeActionTitle(edit.action)}: 0 changed, 1 failed`,
                }, async () => {
                    const result = await runWriteWithHostCoordination(filePath, () => bridge.call<{ ok: true; name: string }>('editShape', {
                        path: filePath,
                        surface,
                        ...edit,
                    }));
                    const shape = surface ? `${surface}!${result.name}` : result.name;
                    return {
                        result,
                        summary: formatChangeSummary({
                            operation: shapeActionTitle(edit.action),
                            ...(edit.action === 'delete' ? { removed: [shape] } : { changed: [shape] }),
                        }),
                    };
                });
                // The tree's own edit path says the same; the watcher alone
                // would not move a sheet that has its first shape now.
                explorer.refreshShapes(filePath, { shapesChanged: true });
                const done = edit.action === 'add' ? 'added' : edit.action === 'delete' ? 'deleted' : 'changed';
                const where = surface ? ` on "${surface}"` : '';
                return textResult(`${summary}\nShape "${result.name}" ${done}${where} in "${filePath}".`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, action, name, type, range, macro, left, top } = options.input;
                const surface = options.input.surface ?? options.input.sheet;
                const at = range
                    ? uiT('ui.commands.agent.shapeAtRange', { range })
                    : (left !== undefined || top !== undefined
                        ? uiT('ui.commands.agent.shapeAtCoords', { left: left ?? 0, top: top ?? 0 })
                        : '');
                const what = action === 'add'
                    ? uiT('ui.commands.agent.shapeAddTarget', {
                        type: type ?? uiT('ui.commands.agent.shapeDefaultType'),
                        namedPart: name ? uiT('ui.commands.agent.shapeNamedPart', { name }) : '',
                        atPart: at ? ` ${at}` : '',
                    })
                    : `**${name ?? '?'}**`;
                const link = macro === undefined
                    ? ''
                    : (macro
                        ? uiT('ui.commands.agent.shapeMacroLink', { macro })
                        : uiT('ui.commands.agent.shapeNoMacroLink'));
                const { hidden, rotation, zOrder, fill, line, font } = options.input;
                const look = [
                    hidden === undefined
                        ? ''
                        : (hidden ? uiT('ui.commands.agent.shapeLookHidden') : uiT('ui.commands.agent.shapeLookShown')),
                    fill || line || font ? uiT('ui.commands.agent.shapeLookRestyled') : '',
                    rotation === undefined ? '' : uiT('ui.commands.agent.shapeLookRotated', { rotation }),
                    zOrder
                        ? (zOrder === 'front'
                            ? uiT('ui.commands.agent.shapeLookMovedFront')
                            : zOrder === 'back'
                                ? uiT('ui.commands.agent.shapeLookMovedBack')
                                : uiT('ui.commands.agent.shapeLookMovedOther', { zOrder }))
                        : '',
                ].filter(Boolean);
                const styled = look.length > 0 ? `, ${look.join(', ')}` : '';
                const where = surface ? uiT('ui.commands.agent.shapeOnSurfacePart', { surface }) : '';
                const details = `${what}${link}${styled}${where}`;
                const actionTitle = localizedShapeActionTitle(action);
                const messageKey = action === 'add'
                    ? 'ui.commands.agent.editShapeAddMessage'
                    : action === 'update'
                        ? 'ui.commands.agent.editShapeUpdateMessage'
                        : 'ui.commands.agent.editShapeDeleteMessage';
                return {
                    invocationMessage: surface
                        ? uiT('ui.commands.agent.editShapeOnSurfaceInvocation', { actionTitle, surface, filePath })
                        : uiT('ui.commands.agent.editShapeInvocation', { actionTitle, filePath }),
                    confirmationMessages: {
                        title: actionTitle,
                        message: new vscode.MarkdownString(uiT(messageKey, { details, filePath })),
                    },
                };
            },
        }),
        // ----------------------------------------------------------------
        // xlide_exportModules  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<ExportModulesInput>('xlide_exportModules', {
            async invoke(options, _token) {
                const { filePath, exportFolder, exportMode, folderLayout } = options.input;
                if (exportFolder !== undefined && !path.isAbsolute(exportFolder)) {
                    return textResult('exportFolder must be an absolute path.');
                }
                if (exportMode !== undefined && exportMode !== 'exportAll' && exportMode !== 'trueUp') {
                    return textResult(`exportMode must be 'exportAll' or 'trueUp', not '${String(exportMode)}'.`);
                }
                if (folderLayout !== undefined && folderLayout !== 'flat' && folderLayout !== 'folders') {
                    return textResult(`folderLayout must be 'flat' or 'folders', not '${String(folderLayout)}'.`);
                }
                const { result, summary } = await withWriteAudit({
                    command: 'xlide_exportModules',
                    operation: 'export-modules',
                    projectPath: filePath,
                    targetPath: exportFolder,
                    failedSummary: 'Export modules: 0 changed, 1 failed',
                }, async () => {
                    const result = await exportProjectModules(bridge, { filePath, exportFolder, exportMode, folderLayout });
                    return {
                        result,
                        targetPath: result.exportFolder,
                        summary: formatChangeSummary({
                            operation: 'Export modules',
                            changed: result.writtenFiles,
                            removed: result.removedFiles,
                        }),
                    };
                });
                return textResult(JSON.stringify({ ...result, changeSummary: summary }, null, 2));
            },
            async prepareInvocation(options, _token) {
                const { filePath, exportFolder, exportMode, folderLayout } = options.input;
                const layoutPart = folderLayout
                    ? uiT('ui.commands.agent.exportModulesLayoutPart', { folderLayout })
                    : '';
                const folderPart = exportFolder
                    ? uiT('ui.commands.agent.exportModulesToFolderPart', { exportFolder })
                    : uiT('ui.commands.agent.exportModulesConfiguredFolderPart');
                return {
                    invocationMessage: uiT('ui.commands.agent.exportModulesInvocation', { filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.exportModulesTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.exportModulesMessage', {
                                filePath,
                                exportMode: exportMode ?? 'exportAll',
                                layoutPart,
                                folderPart,
                            }),
                        ),
                    },
                };
            },
        }),

        // ----------------------------------------------------------------
        // xlide_importModules  (requires user confirmation)
        // ----------------------------------------------------------------
        // The Import Modules from Folder command, without its preview: the
        // confirmation says what the folder would change, and the apply is
        // the command's own (issue #92).
        registerTool<ImportModulesInput>('xlide_importModules', {
            async invoke(options, _token) {
                const { filePath } = options.input;
                const planned = await planImport(options.input);
                if ('refused' in planned) {
                    return textResult(planned.refused);
                }
                const { plan, selectedIds } = planned;
                const wantsReview = options.toolInvocationToken !== undefined && agentWriteDiffsEnabled();
                const result = await applyImportModuleSyncPlan(ops, plan, selectedIds, {
                    command: 'xlide_importModules',
                    log: () => undefined,
                    agentReviewHandled: wantsReview,
                });
                if (wantsReview) {
                    // Each module the import wrote is an agent write: the
                    // same diff and Keep / Revert as xlide_writeModule gives.
                    for (const module of result.written) {
                        try {
                            const after = await agentDiffDeps.readModuleSource(filePath, module.moduleName);
                            void presentAgentModuleWrite(filePath, module.moduleName, {
                                before: module.before,
                                beforeExisted: module.beforeExisted,
                                after,
                            });
                        } catch {
                            // Written, but not readable back: nothing to show.
                        }
                    }
                }
                const folderMismatches = plan.items
                    .filter((item) => item.folderMismatch)
                    .map((item) => ({
                        module: item.moduleName,
                        file: item.relativeName,
                        diskFolder: item.diskFolder ?? null,
                        annotatedFolder: item.annotatedFolder ?? null,
                        adjusted: Boolean(plan.adjustFolderAnnotations),
                    }));
                return textResult(JSON.stringify({
                    filePath,
                    importFolder: plan.folderPath,
                    importMode: plan.importMode,
                    folderLayout: plan.folderLayout,
                    updated: result.written.filter((module) => module.beforeExisted).map((module) => module.moduleName),
                    created: result.written.filter((module) => !module.beforeExisted).map((module) => module.moduleName),
                    removed: result.removed,
                    skipped: result.skipped.map((skip) => ({ module: skip.moduleName, file: skip.relativeName, reason: skip.reason })),
                    failed: result.failed,
                    ...(folderMismatches.length > 0 ? { folderMismatches } : {}),
                    changeSummary: result.summary,
                }, null, 2));
            },
            async prepareInvocation(options, _token) {
                const { filePath } = options.input;
                let detail = uiT('ui.commands.agent.importModulesBaseDetail');
                try {
                    const planned = await planImport(options.input);
                    if ('plan' in planned) {
                        const chosen = selectedModuleSyncItems(planned.plan, planned.selectedIds);
                        const count = (status: string): number => chosen.filter((item) => item.status === status).length;
                        const updateCount = count('will-update');
                        const createCount = count('will-create');
                        const deleteCount = count('will-remove');
                        const acted = updateCount + createCount + deleteCount;
                        const summary = uiT('ui.commands.agent.importModulesPlanSummary', {
                            folderPath: planned.plan.folderPath,
                            importMode: planned.plan.importMode,
                            updateCount,
                            createCount,
                            deleteCount,
                            skippedCount: chosen.length - acted,
                        });
                        detail = `${summary}\n\n${detail}`;
                    }
                } catch {
                    // The confirmation says what it can; invoke reports the failure.
                }
                return {
                    invocationMessage: uiT('ui.commands.agent.importModulesInvocation', { filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.importModulesTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.importModulesMessage', { filePath, detail }),
                        ),
                    },
                };
            },
        }),

        // ----------------------------------------------------------------
        // xlide_configureExportMode  (requires user confirmation)
        // ----------------------------------------------------------------
        registerTool<ConfigureExportModeInput>('xlide_configureExportMode', {
            async invoke(options, _token) {
                const { filePath, exportMode } = options.input;
                if (!path.isAbsolute(filePath)) {
                    return textResult('filePath must be an absolute path.');
                }
                if (exportMode !== 'exportAll' && exportMode !== 'trueUp') {
                    return textResult(`exportMode must be 'exportAll' or 'trueUp', not '${String(exportMode)}'.`);
                }
                const { result: updated } = await withWriteAudit({
                    command: 'xlide_configureExportMode',
                    operation: 'configure-export-mode',
                    projectPath: filePath,
                    failedSummary: 'Configure export mode: 0 changed, 1 failed',
                }, async () => {
                    const saved = await setProjectModuleSyncExportMode(filePath, exportMode);
                    return {
                        result: saved,
                        targetPath: saved.settingsPath,
                        summary: `Configure export mode: set to ${exportMode}`,
                    };
                });
                return textResult(JSON.stringify({ filePath, ...updated }, null, 2));
            },
            async prepareInvocation(options, _token) {
                const { filePath, exportMode } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.configureExportModeInvocation', { filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.configureExportModeTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.configureExportModeMessage', {
                                filePathSpan: codeSpan(filePath),
                                exportModeSpan: codeSpan(String(exportMode)),
                            }),
                        ),
                    },
                };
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

        // ----------------------------------------------------------------
        // Power Query tools (list, read, write, rename, delete, preview)
        // ----------------------------------------------------------------
        registerTool<ListQueriesInput>('xlide_listQueries', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, _token) {
                const { filePath } = options.input;
                const listing = await bridge.call<PowerQueryProjectListing>('listPowerQueries', { path: filePath });
                return textResult(JSON.stringify(listing, null, 2));
            },
        }),

        registerTool<ReadQueryInput>('xlide_readQuery', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, _token) {
                const { filePath, queryName } = options.input;
                const detail = await bridge.call<PowerQueryDetail>('readPowerQuery', { path: filePath, query: queryName });
                const contentToken = moduleContentToken(detail.formula);
                return textResult(JSON.stringify({ ...detail, contentToken }, null, 2));
            },
        }),

        registerTool<WriteQueryInput>('xlide_writeQuery', {
            async invoke(options, _token) {
                const { filePath, queryName, formula, description, groupId, isPrivate, expectedContentToken } = options.input;
                if (typeof formula !== 'string') {
                    throw new Error('formula must be a string containing Power Query M code.');
                }
                let beforeFormula = '';
                let beforeExisted = false;
                const wantsReview = options.toolInvocationToken !== undefined && agentWriteDiffsEnabled();
                if (expectedContentToken || wantsReview) {
                    try {
                        const current = await bridge.call<PowerQueryDetail>('readPowerQuery', { path: filePath, query: queryName });
                        beforeFormula = current.formula;
                        beforeExisted = true;
                    } catch (err) {
                        const msg = errorMessage(err);
                        if (!/not found|no Power Query DataMashup/i.test(msg)) {
                            throw err;
                        }
                        // Creating a new query
                    }
                }
                if (expectedContentToken) {
                    const stale = checkModuleContentToken(beforeFormula, expectedContentToken, queryName);
                    if (stale) {
                        return textResult(stale.message);
                    }
                }
                const { summary } = await withWriteAudit(
                    {
                        command: 'xlide_writeQuery',
                        operation: 'writePowerQuery',
                        projectPath: filePath,
                        moduleName: queryName,
                        failedSummary: `Failed to write Power Query "${queryName}".`,
                    },
                    async () => {
                        await runWriteWithHostCoordination(filePath, () => bridge.call('writePowerQuery', {
                            path: filePath,
                            query: queryName,
                            formula,
                            ...(description !== undefined ? { description } : {}),
                            ...(groupId !== undefined ? { groupId } : {}),
                            ...(isPrivate !== undefined ? { isPrivate } : {}),
                        }));
                        return { result: true, summary: `Wrote Power Query "${queryName}" in "${filePath}".` };
                    },
                );
                pqFsProvider?.notifyQueryChanged(filePath, queryName);
                explorer.refreshPowerQueries(filePath);
                const storedFormula = formula.trim();
                if (wantsReview) {
                    await presentAgentModuleWrite(filePath, pqAgentReviewKey(queryName), {
                        before: beforeExisted ? beforeFormula : '',
                        beforeExisted,
                        after: storedFormula,
                    });
                }
                return textResult(`${summary}\nPower Query "${queryName}" written successfully. contentToken: ${moduleContentToken(storedFormula)}`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, queryName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.writeQueryInvocation', { queryName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.writeQueryTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.writeQueryMessage', { queryName, filePath }),
                        ),
                    },
                };
            },
        }),

        registerTool<RenameQueryInput>('xlide_renameQuery', {
            async invoke(options, _token) {
                const { filePath, queryName, newName, updateReferences } = options.input;
                await withWriteAudit(
                    {
                        command: 'xlide_renameQuery',
                        operation: 'renamePowerQuery',
                        projectPath: filePath,
                        moduleName: `${queryName} -> ${newName}`,
                        failedSummary: `Failed to rename Power Query "${queryName}".`,
                    },
                    async () => {
                        await runWriteWithHostCoordination(filePath, () => bridge.call('renamePowerQuery', {
                            path: filePath,
                            query: queryName,
                            newName,
                            updateReferences: updateReferences !== false,
                        }));
                        return { result: true, summary: `Renamed Power Query "${queryName}" to "${newName}".` };
                    },
                );
                pqFsProvider?.notifyQueryChanged(filePath, queryName);
                pqFsProvider?.notifyQueryChanged(filePath, newName);
                renamePendingAgentReview(filePath, pqAgentReviewKey(queryName), pqAgentReviewKey(newName));
                explorer.refresh();
                return textResult(`Renamed Power Query "${queryName}" to "${newName}" in "${filePath}".`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, queryName, newName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.renameQueryInvocation', { queryName, newName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.renameQueryTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.renameQueryMessage', { queryName, newName, filePath }),
                        ),
                    },
                };
            },
        }),

        registerTool<DeleteQueryInput>('xlide_deleteQuery', {
            async invoke(options, _token) {
                const { filePath, queryName } = options.input;
                await withWriteAudit(
                    {
                        command: 'xlide_deleteQuery',
                        operation: 'deletePowerQuery',
                        projectPath: filePath,
                        moduleName: queryName,
                        failedSummary: `Failed to delete Power Query "${queryName}".`,
                    },
                    async () => {
                        await runWriteWithHostCoordination(filePath, () => bridge.call('deletePowerQuery', {
                            path: filePath,
                            query: queryName,
                        }));
                        return { result: true, summary: `Deleted Power Query "${queryName}".` };
                    },
                );
                pqFsProvider?.notifyQueryChanged(filePath, queryName);
                discardPendingAgentReview(filePath, pqAgentReviewKey(queryName));
                explorer.refresh();
                return textResult(`Deleted Power Query "${queryName}" from "${filePath}".`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, queryName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.deleteQueryInvocation', { queryName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.deleteQueryTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.deleteQueryMessage', { queryName, filePath }),
                        ),
                    },
                };
            },
        }),

        registerTool<PreviewQueryInput>('xlide_previewQuery', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, _token) {
                const { filePath, queryName, maxRows, stepName, formula } = options.input;
                const evalFormula = typeof formula === 'string' && formula.trim().length > 0
                    ? formula
                    : (await bridge.call<PowerQueryDetail>('readPowerQuery', { path: filePath, query: queryName })).formula;
                const preview = await previewPowerQuery(filePath, queryName, evalFormula, {
                    maxRows: maxRows ?? 50,
                    ...(stepName ? { stepName } : {}),
                    useDraftFormula: typeof formula === 'string' && formula.trim().length > 0,
                    keepSessionWarm: false,
                });
                return textResult(JSON.stringify(preview, null, 2));
            },
        }),
    ];
    const pkg = context?.extension?.packageJSON as {
        version?: unknown;
        contributes?: { languageModelTools?: AgentMcpToolManifestEntry[] };
    } | undefined;
    const manifestTools = Array.isArray(pkg?.contributes?.languageModelTools)
        ? pkg.contributes.languageModelTools
        : [];
    const version = typeof pkg?.version === 'string' ? pkg.version : '0.0.0';
    disposables.push(registerAgentMcpProvider({
        tools: registeredTools,
        manifestTools,
        version,
        log,
    }));
    return disposables;
}
