import * as vscode from 'vscode';
import * as fs from 'fs';
import * as path from 'path';
import { checkModuleContentToken, moduleContentToken } from './moduleContentToken';
import { applyModuleEdits, splitModuleLines, type ModuleEdit } from './moduleParts';
import { applyImportModuleSyncPlan, selectedModuleSyncItems } from './moduleImport';
import { buildImportModuleSyncPlan, type ImportMode, type ModuleSyncPlan } from './moduleSyncPlan';
import { effectiveProjectModuleSyncSettings, setProjectModuleSyncExportMode } from './projectModuleSyncSettings';
import { errorMessage } from './util/errors';
import { containerAppNameForPath } from './macroContainerUi';
import {
    agentWriteDiffsEnabled,
    presentAgentModuleWrite,
} from './xlideAgentDiff';
import {
    deleteProjectModule,
    renameProjectModule,
} from './projectModuleOperations';
import { exportProjectModules } from './moduleExport';
import { type ExportMode, type FolderLayout } from './projectSettings';
import { executeVbaTestRun } from './vbaTestRunPipeline';
import { agentVbaTestArtifactPayloadFromPipeline } from './agentVbaTestArtifacts';
import {
    describeVbaTestSelection,
    summarizeVbaTestRun,
    type VbaTestSelectionOptions,
} from './vbaTestRunner';
import { formatChangeSummary, withWriteAudit } from './xlideWriteAudit';
import { runWriteWithHostCoordination } from './officeWriteCoordinator';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';
import {
    codeSpan,
    textResult,
    type AgentToolsContext,
} from './agentToolsShared';

interface WriteModuleInput { filePath: string; moduleName: string; source: string; expectedContentToken?: string; kind?: string; }
interface EditModuleInput { filePath: string; moduleName: string; expectedContentToken?: string; edits?: ModuleEdit[]; }
interface RenameModuleInput { filePath: string; moduleName: string; newName: string; }
interface DeleteModuleInput { filePath: string; moduleName: string; }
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
interface WriteCellsInput { filePath: string; sheet: string; startCell: string; data: unknown[][]; }
interface AddReferenceInput { filePath: string; library: string; }
interface RemoveReferenceInput { filePath: string; library: string; }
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

export function registerWriteAgentTools(ctx: AgentToolsContext): vscode.Disposable[] {
    const { bridge, explorer, ops, agentDiffDeps, registerTool, writeModuleForAgent } = ctx;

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

    return [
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
                const layoutLabel = folderLayout === 'flat'
                    ? uiT('ui.webviews.moduleSync.layoutFlat')
                    : folderLayout === 'folders'
                        ? uiT('ui.webviews.moduleSync.layoutFolders')
                        : folderLayout;
                const layoutPart = layoutLabel
                    ? uiT('ui.commands.agent.exportModulesLayoutPart', { folderLayout: layoutLabel })
                    : '';
                const folderPart = exportFolder
                    ? uiT('ui.commands.agent.exportModulesToFolderPart', { exportFolder })
                    : uiT('ui.commands.agent.exportModulesConfiguredFolderPart');
                const exportModeLabel = exportMode === 'trueUp'
                    ? uiT('ui.webviews.moduleSync.exportTrueUpOpt')
                    : uiT('ui.webviews.moduleSync.exportAllOpt');
                return {
                    invocationMessage: uiT('ui.commands.agent.exportModulesInvocation', { filePath }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.exportModulesTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.exportModulesMessage', {
                                filePath,
                                exportMode: exportModeLabel,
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
                        const importModeLabel = planned.plan.importMode === 'trueUpStandardClass'
                            ? uiT('ui.webviews.moduleSync.importTrueUpOpt')
                            : uiT('ui.webviews.moduleSync.importUpdateOpt');
                        const summary = uiT('ui.commands.agent.importModulesPlanSummary', {
                            folderPath: planned.plan.folderPath,
                            importMode: importModeLabel,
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
    ];
}
