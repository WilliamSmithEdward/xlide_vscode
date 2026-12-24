import * as vscode from 'vscode';
import { takeRenameForUndo } from '../vbaRenameHistory';
import * as path from 'path';
import {
    encodeFormMarkupUri,
    isProjectLockedError,
    reportProjectLocked,
} from '../xlideFileSystem';
import { FORM_MARKUP_LANGUAGE_ID, XLIDE_VBA_LANGUAGE_ID } from '../languageIds';
import type { ProjectEngine } from '../projectEngine';
import { errorMessage } from '../util/errors';
import { applyOpenDocumentSources } from '../vbaOpenDocuments';
import { validateVbaModuleName } from '../vbaSourceScan';
import { projectClassModuleDefinition } from '../vbaNavigation';
import { buildVbaProjectIndexAsync } from '../vbaProjectAnalysis';
import { projectClassReferenceEdit } from '../vbaClassRename';
import { projectStandardModuleReferenceEdit } from '../vbaStandardModuleRename';
import { projectUserFormReferenceEdit } from '../vbaUserFormRename';
import { recordXlideWriteAuditEvent as recordWriteAudit } from '../xlideWriteAudit';
import {
    deleteProjectModule,
    refreshProjectState,
    renameProjectModule,
    writeProjectModule,
} from '../projectModuleOperations';
import { registerXlideCommand } from '../xlideCommandRegistration';
import { HOST_LIBRARIES, type VbaProjectReference } from '../vba/vbaProjectReferences';
import { projectLibraryDependencies } from '../vbaReferenceDependencies';
import type { VbaProjectModuleInput } from '../vbaProjectAnalysis';
import { hostTokenForFileName } from '../analyzer/host/hostRegistry';
import { runWriteWithHostCoordination } from '../officeWriteCoordinator';
import { containerAppNameForPath } from '../macroContainerUi';
import type { XlideNode } from '../projectExplorer';
import {
    logChangeSummary,
    type CommandDeps,
    outputLogger,
    openModuleDocument,
} from './shared';
import { uiT } from '../uiI18n';
import '../uiI18nCommandsCatalog';

/** Best-effort lowercased set of the project's existing module names. */
async function existingModuleNamesLower(bridge: ProjectEngine, filePath: string): Promise<Set<string>> {
    try {
        const modules = await bridge.call<Array<{ name: string }>>('listModules', { path: filePath });
        return new Set(modules.map((m) => m.name.toLowerCase()));
    } catch {
        // The project may be locked/unavailable; the write itself will surface
        // that. Skip the duplicate check rather than blocking the prompt.
        return new Set();
    }
}

/**
 * Prompts for a new module name, rejecting both invalid syntax and names that
 * already exist in the project (an existing name would silently overwrite that
 * module's code). Returns undefined if the user cancels.
 */
async function promptForNewModuleName(
    bridge: ProjectEngine,
    filePath: string,
    options: { prompt: string; placeHolder: string },
): Promise<string | undefined> {
    const existing = await existingModuleNamesLower(bridge, filePath);
    return vscode.window.showInputBox({
        prompt: options.prompt,
        placeHolder: options.placeHolder,
        validateInput: (value) => {
            const syntax = validateVbaModuleName(value);
            if (syntax) { return syntax; }
            if (existing.has(value.trim().toLowerCase())) {
                return uiT('ui.commands.crud.moduleAlreadyExists', { name: value.trim() });
            }
            return undefined;
        },
    });
}

/** Surfaces a project write failure, preferring the friendly "open in Excel" notice. */
function surfaceProjectWriteError(filePath: string, err: unknown, fallbackPrefix: string): void {
    if (isProjectLockedError(errorMessage(err))) {
        reportProjectLocked(filePath, 'write', err);
    } else {
        void vscode.window.showErrorMessage(`${fallbackPrefix}: ${err}`);
    }
}

/** Resolves the target project path for module creation from a project, folder, or module row. */
export function targetProjectPathForCreate(node?: XlideNode): string | undefined {
    if (!node?.filePath) { return undefined; }
    if (node.kind === 'project' || node.kind === 'folder' || node.kind === 'module') {
        return node.filePath;
    }
    return undefined;
}

/**
 * Module kinds that have a design to open: a UserForm, an Access form or
 * report, and the VB6 designers, which carry their own header instead.
 */
const DESIGNABLE_MODULE_TYPES: ReadonlySet<string> = new Set([
    'userform', 'accessform', 'accessreport',
]);

export function registerProjectCrudCommands(deps: CommandDeps): vscode.Disposable[] {
    const { bridge, explorer, fsProvider, out, vbaIndex } = deps;

    const log = outputLogger(out);

    /** What each designer object is called where the user can see it. */
    const DESIGNER_WORDS = {
        userform: {
            title: 'UserForm',
            command: 'xlide.newUserForm',
            placeHolder: 'FrmMain',
            promptKey: 'ui.commands.crud.newUserFormPrompt',
            errorPrefixKey: 'ui.commands.crud.failedToCreateUserForm',
        },
        form: {
            title: 'form',
            command: 'xlide.newAccessForm',
            placeHolder: 'Orders',
            promptKey: 'ui.commands.crud.newAccessFormPrompt',
            errorPrefixKey: 'ui.commands.crud.failedToCreateAccessForm',
        },
        report: {
            title: 'report',
            command: 'xlide.newAccessReport',
            placeHolder: 'Invoices',
            promptKey: 'ui.commands.crud.newAccessReportPrompt',
            errorPrefixKey: 'ui.commands.crud.failedToCreateAccessReport',
        },
    } as const;

    /**
     * Create a designer object and open its markup: a UserForm in the project,
     * or an Access form or report in the database. The engine decides which
     * from the container; the kind here is what the user asked for and what
     * the messages say.
     */
    async function newDesigner(
        node: XlideNode,
        kind: keyof typeof DESIGNER_WORDS,
    ): Promise<void> {
        const filePath = targetProjectPathForCreate(node);
        if (!filePath) { return; }
        const words = DESIGNER_WORDS[kind];
        const name = await promptForNewModuleName(bridge, filePath, {
            prompt: uiT(words.promptKey),
            placeHolder: words.placeHolder,
        });
        if (!name) { return; }
        try {
            const created = await runWriteWithHostCoordination(filePath, () =>
                bridge.call('addForm', {
                    path: filePath,
                    module: name,
                    source: 'Option Explicit\r\n',
                    ...(kind === 'userform' ? {} : { kind }),
                })) as { moduleName?: string } | undefined;
            const opened = created?.moduleName ?? name;
            const summaryText = logChangeSummary(log, words.command.replace('xlide.', ''), {
                operation: `Create ${words.title}`,
                changed: [opened],
            });
            recordWriteAudit({
                command: words.command,
                operation: `create-${kind}`,
                outcome: 'succeeded',
                projectPath: filePath,
                moduleName: opened,
                summary: summaryText,
            });
            explorer.refresh();
            const doc = await vscode.workspace.openTextDocument(
                encodeFormMarkupUri(filePath, opened),
            );
            await vscode.languages.setTextDocumentLanguage(doc, FORM_MARKUP_LANGUAGE_ID);
            await vscode.window.showTextDocument(doc, { preview: false });
        } catch (err) {
            recordWriteAudit({
                command: words.command,
                operation: `create-${kind}`,
                outcome: 'failed',
                projectPath: filePath,
                moduleName: name,
                summary: `Create ${words.title}: 0 changed, 1 failed`,
                error: err,
            });
            surfaceProjectWriteError(
                filePath, err, uiT(words.errorPrefixKey),
            );
        }
    }

    return [
        // Put the last rename back as one operation (issue #9 rule 10).
        // A rename edits several modules; an editor's undo stack is per
        // document, so undoing in one file would leave the rest renamed.
        registerXlideCommand('xlide.undoRename', async () => {
            const snapshot = takeRenameForUndo();
            if (!snapshot) {
                void vscode.window.showInformationMessage(uiT('ui.commands.crud.noRenameToUndo'));
                return;
            }
            try {
                for (const image of snapshot.modules) {
                    await writeProjectModule(
                        { bridge, explorer, fsProvider, vbaIndex },
                        { filePath: snapshot.projectPath, moduleName: image.moduleName, source: image.before },
                    );
                }
                vbaIndex.invalidate(snapshot.projectPath);
                const summaryText = logChangeSummary(log, 'undoRename', {
                    operation: 'Undo rename',
                    changed: snapshot.modules.map((image) => image.moduleName),
                });
                void vscode.window.showInformationMessage(
                    uiT('ui.commands.crud.undoRenameSuccess', { summary: summaryText }),
                );
            } catch (err) {
                void vscode.window.showErrorMessage(
                    uiT('ui.commands.crud.undoRenameFailed', {
                        error: err instanceof Error ? err.message : String(err),
                    }),
                );
            }
        }),

        // Create a new, empty macro-enabled file for any supported host
        registerXlideCommand('xlide.newProject', async () => {
            const defaultDir = vscode.workspace.workspaceFolders?.[0]?.uri;
            const target = await vscode.window.showSaveDialog({
                title: uiT('ui.commands.crud.newProjectDialogTitle'),
                // A host-neutral base name: the dialog keeps it when the user
                // switches the type filter, so "NewWorkbook.docm" must never
                // be the default a Word document is born with.
                defaultUri: defaultDir ? vscode.Uri.joinPath(defaultDir, 'NewFile.xlsm') : undefined,
                // One filter per file kind: the dialog auto-appends only the
                // FIRST extension of the selected filter, so a bundled
                // "docm;dotm" filter could never produce a .dotm without the
                // user typing the extension by hand.
                filters: {
                    [uiT('ui.commands.crud.filterExcelXlsm')]: ['xlsm'],
                    [uiT('ui.commands.crud.filterExcelXlsb')]: ['xlsb'],
                    [uiT('ui.commands.crud.filterExcelXlam')]: ['xlam'],
                    [uiT('ui.commands.crud.filterExcelXltm')]: ['xltm'],
                    [uiT('ui.commands.crud.filterWordDocm')]: ['docm'],
                    [uiT('ui.commands.crud.filterWordDotm')]: ['dotm'],
                    [uiT('ui.commands.crud.filterPowerPointPptm')]: ['pptm'],
                    [uiT('ui.commands.crud.filterPowerPointPotm')]: ['potm'],
                    [uiT('ui.commands.crud.filterAccessAccdb')]: ['accdb'],
                    [uiT('ui.commands.crud.filterAccessAccda')]: ['accda'],
                    [uiT('ui.commands.crud.filterAccessMdb')]: ['mdb'],
                    [uiT('ui.commands.crud.filterAccessMda')]: ['mda'],
                },
            });
            if (!target) { return; }
            const filePath = target.fsPath;
            const name = path.basename(filePath);
            await vscode.window.withProgress(
                {
                    location: vscode.ProgressLocation.Notification,
                    title: uiT('ui.commands.crud.creatingFileProgress', { name }),
                    cancellable: false,
                },
                async () => {
                    await bridge.call<{ ok: boolean; path: string }>('createProject', { path: filePath });
                    log(`[newProject] Created "${filePath}"`);
                    explorer.refresh();
                    void vscode.window.showInformationMessage(uiT('ui.commands.crud.createdFileInfo', { name }));
                },
            );
        }, { get errorPrefix() { return uiT('ui.commands.crud.createFileErrorPrefix'); }, logTag: 'newProject', log }),

        // A macro-enabled file saved before its first macro has no VBA
        // project; its tree row offers this. The project starts the way the
        // application starts one: document modules for the workbook and its
        // sheets, or ThisDocument, or nothing for a presentation.
        registerXlideCommand('xlide.addVbaProject', async (node?: XlideNode) => {
            const filePath = node?.filePath;
            if (!filePath) { return; }
            const name = path.basename(filePath);
            const app = containerAppNameForPath(filePath);
            const starts: Record<string, string> = {
                Excel: uiT('ui.commands.crud.addVbaProjectDetailExcel'),
                Word: uiT('ui.commands.crud.addVbaProjectDetailWord'),
                PowerPoint: uiT('ui.commands.crud.addVbaProjectDetailPowerPoint'),
            };
            const addProjectBtn = uiT('ui.commands.crud.addVbaProjectButton');
            const choice = await vscode.window.showInformationMessage(
                uiT('ui.commands.crud.addVbaProjectTitle', { name }),
                { modal: true, detail: starts[app] ?? '' },
                addProjectBtn,
            );
            if (choice !== addProjectBtn) { return; }
            try {
                const result = await runWriteWithHostCoordination(filePath, () =>
                    bridge.call<{ ok: boolean; modules: string[] }>('addVbaProject', { path: filePath }));
                const summaryText = logChangeSummary(log, 'addVbaProject', {
                    operation: 'Add VBA project',
                    changed: result.modules,
                });
                recordWriteAudit({
                    command: 'xlide.addVbaProject',
                    operation: 'add-vba-project',
                    outcome: 'succeeded',
                    projectPath: filePath,
                    summary: summaryText,
                });
                refreshProjectState(deps, filePath);
                vscode.window.setStatusBarMessage(uiT('ui.commands.crud.addedVbaProjectStatus', { name }), 5000);
            } catch (err) {
                recordWriteAudit({
                    command: 'xlide.addVbaProject',
                    operation: 'add-vba-project',
                    outcome: 'failed',
                    projectPath: filePath,
                    summary: 'Add VBA project: failed',
                    error: err,
                });
                surfaceProjectWriteError(filePath, err, uiT('ui.commands.crud.failedToAddVbaProject'));
            }
        }),

        registerXlideCommand('xlide.newModule', async (node: XlideNode) => {
            const filePath = targetProjectPathForCreate(node);
            if (!filePath) { return; }
            const name = await promptForNewModuleName(bridge, filePath, {
                prompt: uiT('ui.commands.crud.newModulePrompt'),
                placeHolder: 'Module1',
            });
            if (!name) { return; }

            const stub = `Option Explicit\r\n\r\nSub ${name}_Main()\r\n\r\nEnd Sub\r\n`;
            try {
                await writeProjectModule(deps, {
                    filePath,
                    moduleName: name,
                    source: stub,
                });
                const summaryText = logChangeSummary(log, 'newModule', {
                    operation: 'Create module',
                    changed: [name],
                });
                recordWriteAudit({
                    command: 'xlide.newModule',
                    operation: 'create-module',
                    outcome: 'succeeded',
                    projectPath: filePath,
                    moduleName: name,
                    summary: summaryText,
                });
                // Open the new module immediately
                const doc = await openModuleDocument(filePath, name);
                await vscode.window.showTextDocument(doc, { preview: false });
            } catch (err) {
                recordWriteAudit({
                    command: 'xlide.newModule',
                    operation: 'create-module',
                    outcome: 'failed',
                    projectPath: filePath,
                    moduleName: name,
                    summary: 'Create module: 0 changed, 1 failed',
                    error: err,
                });
                surfaceProjectWriteError(filePath, err, uiT('ui.commands.crud.failedToCreateModule'));
            }
        }),

        // Add a new class module
        registerXlideCommand('xlide.newClassModule', async (node: XlideNode) => {
            const filePath = targetProjectPathForCreate(node);
            if (!filePath) { return; }
            const name = await promptForNewModuleName(bridge, filePath, {
                prompt: uiT('ui.commands.crud.newClassModulePrompt'),
                placeHolder: 'MyClass',
            });
            if (!name) { return; }

            const stub = `Option Explicit\r\n\r\nPrivate Sub Class_Initialize()\r\n\r\nEnd Sub\r\n\r\nPrivate Sub Class_Terminate()\r\n\r\nEnd Sub\r\n`;
            try {
                await writeProjectModule(deps, {
                    filePath,
                    moduleName: name,
                    source: stub,
                    kind: 'class',
                });
                const summaryText = logChangeSummary(log, 'newClassModule', {
                    operation: 'Create class module',
                    changed: [name],
                });
                recordWriteAudit({
                    command: 'xlide.newClassModule',
                    operation: 'create-class-module',
                    outcome: 'succeeded',
                    projectPath: filePath,
                    moduleName: name,
                    summary: summaryText,
                });
                const doc = await openModuleDocument(filePath, name);
                await vscode.window.showTextDocument(doc, { preview: false });
            } catch (err) {
                recordWriteAudit({
                    command: 'xlide.newClassModule',
                    operation: 'create-class-module',
                    outcome: 'failed',
                    projectPath: filePath,
                    moduleName: name,
                    summary: 'Create class module: 0 changed, 1 failed',
                    error: err,
                });
                surfaceProjectWriteError(filePath, err, uiT('ui.commands.crud.failedToCreateClassModule'));
            }
        }),

        // Add a new UserForm: the module with its code-behind and a designer
        // storage authored natively - no Office application is involved.
        registerXlideCommand('xlide.newUserForm', (node: XlideNode) => newDesigner(node, 'userform')),
        // An Access database keeps its designer objects in the database rather
        // than in the project, and has two kinds of them.
        registerXlideCommand('xlide.newAccessForm', (node: XlideNode) => newDesigner(node, 'form')),
        registerXlideCommand('xlide.newAccessReport', (node: XlideNode) => newDesigner(node, 'report')),

        // Open a form's markup projection beside its code-behind.
        registerXlideCommand('xlide.openFormMarkup', async (node: XlideNode) => {
            if (node?.kind !== 'module' || !node.moduleName
                || !DESIGNABLE_MODULE_TYPES.has(node.moduleType ?? '')) { return; }
            try {
                const doc = await vscode.workspace.openTextDocument(encodeFormMarkupUri(node.filePath, node.moduleName));
                await vscode.languages.setTextDocumentLanguage(doc, FORM_MARKUP_LANGUAGE_ID);
                await vscode.window.showTextDocument(doc, { preview: false });
            } catch (err) {
                void vscode.window.showErrorMessage(
                    uiT('ui.commands.crud.openFormMarkupError', { error: errorMessage(err) }),
                );
            }
        }),

        // Rename a module
        registerXlideCommand('xlide.renameModule', async (node: XlideNode) => {
            if (!node?.moduleName) { return; }
            const newName = await vscode.window.showInputBox({
                prompt: uiT('ui.commands.crud.renameModulePrompt', { moduleName: node.moduleName }),
                value: node.moduleName,
                validateInput: validateVbaModuleName,
            });
            if (!newName || newName === node.moduleName) { return; }

            let moduleRenamed = false;
            let renamedTo = newName;
            try {
                const modules = applyOpenDocumentSources(
                    await vbaIndex.getAllModules(node.filePath),
                    node.filePath,
                );
                const project = await buildVbaProjectIndexAsync(modules);
                const byModule = new Map(modules.map((mod) => [mod.moduleName.toLowerCase(), mod]));
                // The shared operation coordinates with Excel, carries a pending
                // agent review to the new name and tells open editors the old
                // module is gone; project state refreshes once, in `finally`.
                const renameRequest = { filePath: node.filePath, moduleName: node.moduleName, newName };
                const rename = async (): Promise<void> => {
                    const result = await renameProjectModule(deps, renameRequest, { refreshProjectState: false });
                    // An Access form's module keeps its prefix: `Form_Customers`.
                    renamedTo = result.moduleName ?? newName;
                    moduleRenamed = true;
                    vbaIndex.invalidate(node.filePath);
                };
                if (node.moduleType === 'class') {
                    const definition = projectClassModuleDefinition(
                        project,
                        node.moduleName,
                        node.moduleName,
                    );
                    if (!definition) {
                        throw new Error(uiT('ui.commands.crud.notProjectClassModule', { moduleName: node.moduleName }));
                    }
                    const references = projectClassReferenceEdit(
                        node.filePath,
                        byModule,
                        project,
                        node.moduleName,
                        definition,
                        newName,
                    );
                    await rename();
                    await applyReferenceEdit(references, 'class');
                } else if (node.moduleType === 'userform') {
                    // A form's name is a type and its default instance:
                    // `Dim f As UserForm1` and `UserForm1.Show` both follow.
                    const references = projectUserFormReferenceEdit(
                        node.filePath,
                        byModule,
                        project,
                        node.moduleName,
                        newName,
                    );
                    await rename();
                    await applyReferenceEdit(references, 'form');
                } else {
                    const references = projectStandardModuleReferenceEdit(
                        node.filePath,
                        byModule,
                        project,
                        node.moduleName,
                        newName,
                    );
                    await rename();
                    await applyReferenceEdit(references, 'standard module');
                }
                const summaryText = logChangeSummary(log, 'renameModule', {
                    operation: 'Rename module',
                    changed: [`${node.moduleName} -> ${renamedTo}`],
                });
                recordWriteAudit({
                    command: 'xlide.renameModule',
                    operation: 'rename-module',
                    outcome: 'succeeded',
                    projectPath: node.filePath,
                    moduleName: renamedTo,
                    summary: summaryText,
                });
            } catch (err) {
                const prefix = moduleRenamed
                    ? uiT('ui.commands.crud.renamedButReferencesFailed')
                    : uiT('ui.commands.crud.renameFailed');
                recordWriteAudit({
                    command: 'xlide.renameModule',
                    operation: 'rename-module',
                    outcome: 'failed',
                    projectPath: node.filePath,
                    moduleName: moduleRenamed ? renamedTo : node.moduleName,
                    summary: moduleRenamed
                        ? 'Rename module: 1 changed, 1 failed'
                        : 'Rename module: 0 changed, 1 failed',
                    error: err,
                });
                surfaceProjectWriteError(node.filePath, err, prefix);
            } finally {
                if (moduleRenamed) {
                    refreshProjectState(deps, node.filePath);
                }
            }
        }),

        // Delete a module (with confirmation)
        registerXlideCommand('xlide.deleteModule', async (node: XlideNode) => {
            if (!node?.moduleName) { return; }

            // Prevent deletion of document-type modules
            if (node.moduleType === 'document') {
                vscode.window.showWarningMessage(
                    uiT('ui.commands.crud.cannotDeleteDocumentModule', { moduleName: node.moduleName }),
                );
                return;
            }

            const deleteBtn = uiT('ui.commands.crud.deleteButton');
            const choice = await vscode.window.showWarningMessage(
                uiT('ui.commands.crud.deleteModuleConfirm', {
                    moduleName: node.moduleName,
                    projectName: path.basename(node.filePath),
                }),
                { modal: true },
                deleteBtn,
            );
            if (choice !== deleteBtn) { return; }

            try {
                await deleteProjectModule(deps, {
                    filePath: node.filePath,
                    moduleName: node.moduleName,
                });
                const summaryText = logChangeSummary(log, 'deleteModule', {
                    operation: 'Delete module',
                    changed: [node.moduleName],
                });
                recordWriteAudit({
                    command: 'xlide.deleteModule',
                    operation: 'delete-module',
                    outcome: 'succeeded',
                    projectPath: node.filePath,
                    moduleName: node.moduleName,
                    summary: summaryText,
                });
            } catch (err) {
                recordWriteAudit({
                    command: 'xlide.deleteModule',
                    operation: 'delete-module',
                    outcome: 'failed',
                    projectPath: node.filePath,
                    moduleName: node.moduleName,
                    summary: 'Delete module: 0 changed, 1 failed',
                    error: err,
                });
                surfaceProjectWriteError(node.filePath, err, uiT('ui.commands.crud.deleteFailed'));
            }
        }),

        // Give the project a reference to another application's type library,
        // so its VBA can name that application's types early bound. The quick
        // fix on a missing reference calls this with both arguments; the
        // project node's menu calls it with neither and asks.
        registerXlideCommand('xlide.addProjectReference', async (
            target?: XlideNode | string,
            library?: string,
        ) => {
            const filePath = typeof target === 'string'
                ? target
                : target?.kind === 'project' ? target.filePath : undefined;
            if (!filePath) { return; }
            try {
                const chosen = library ?? await pickLibrary(bridge, filePath);
                if (!chosen) { return; }
                const result = await runWriteWithHostCoordination(filePath, () =>
                    bridge.call<{ added: boolean; name: string }>('addReference', {
                        path: filePath,
                        library: chosen,
                    }));
                if (!result.added) {
                    void vscode.window.showInformationMessage(
                        uiT('ui.commands.crud.alreadyReferencesLibrary', { name: result.name }),
                    );
                    return;
                }
                // The references decide which object models the analyzer and
                // completion answer from, so the project's cached context has
                // to go before the new one can be seen.
                refreshProjectState({ explorer, vbaIndex }, filePath);
                const summaryText = logChangeSummary(log, 'addProjectReference', {
                    operation: 'Add reference',
                    changed: [result.name],
                });
                recordWriteAudit({
                    command: 'xlide.addProjectReference',
                    operation: 'add-reference',
                    outcome: 'succeeded',
                    projectPath: filePath,
                    summary: summaryText,
                });
                void vscode.window.showInformationMessage(
                    uiT('ui.commands.crud.addedReferenceInfo', { name: result.name }),
                );
            } catch (err) {
                recordWriteAudit({
                    command: 'xlide.addProjectReference',
                    operation: 'add-reference',
                    outcome: 'failed',
                    projectPath: filePath,
                    summary: 'Add reference: 0 changed, 1 failed',
                    error: err,
                });
                surfaceProjectWriteError(filePath, err, uiT('ui.commands.crud.failedToAddReference'));
            }
        }),

        // Take a reference away again, as unchecking it in Tools > References
        // does. Asked for by name, because a project's references are not only
        // the four applications XLIDE can add.
        registerXlideCommand('xlide.removeProjectReference', async (
            target?: XlideNode | string,
            library?: string,
        ) => {
            const filePath = typeof target === 'string'
                ? target
                : target?.kind === 'project' ? target.filePath : undefined;
            if (!filePath) { return; }
            try {
                const chosen = library ?? await pickDeclaredReference(bridge, filePath);
                if (!chosen) { return; }
                // The VBE takes a reference away without a word about the code
                // that needs it. XLIDE knows which modules name it, so it says so
                // while the project still compiles.
                if (!await confirmReferenceRemoval(() => vbaIndex.getAllModules(filePath), filePath, chosen)) { return; }
                const result = await runWriteWithHostCoordination(filePath, () =>
                    bridge.call<{ removed: boolean; name: string }>('removeReference', {
                        path: filePath,
                        library: chosen,
                    }));
                if (!result.removed) {
                    void vscode.window.showInformationMessage(
                        uiT('ui.commands.crud.doesNotReferenceLibrary', { name: result.name }),
                    );
                    return;
                }
                refreshProjectState({ explorer, vbaIndex }, filePath);
                const summaryText = logChangeSummary(log, 'removeProjectReference', {
                    operation: 'Remove reference',
                    changed: [result.name],
                });
                recordWriteAudit({
                    command: 'xlide.removeProjectReference',
                    operation: 'remove-reference',
                    outcome: 'succeeded',
                    projectPath: filePath,
                    summary: summaryText,
                });
                void vscode.window.showInformationMessage(
                    uiT('ui.commands.crud.removedReferenceInfo', { name: result.name }),
                );
            } catch (err) {
                recordWriteAudit({
                    command: 'xlide.removeProjectReference',
                    operation: 'remove-reference',
                    outcome: 'failed',
                    projectPath: filePath,
                    summary: 'Remove reference: 0 changed, 1 failed',
                    error: err,
                });
                surfaceProjectWriteError(filePath, err, uiT('ui.commands.crud.failedToRemoveReference'));
            }
        }),
    ];
}

/** Asks which of the project's own references to take away. */
async function pickDeclaredReference(
    bridge: ProjectEngine,
    filePath: string,
): Promise<string | undefined> {
    const { references } = await bridge.call<{ references: VbaProjectReference[] }>(
        'listReferences', { path: filePath },
    );
    if (references.length === 0) {
        void vscode.window.showInformationMessage(uiT('ui.commands.crud.declaresNoReferences'));
        return undefined;
    }
    const picked = await vscode.window.showQuickPick(
        references.map((reference) => ({
            label: reference.name,
            // The description half of the libid is the library's own name for
            // itself, which is what Tools > References lists.
            description: reference.libid.split('#')[4] ?? reference.kind,
            name: reference.name,
        })),
        {
            title: uiT('ui.commands.crud.removeReferencePickerTitle'),
            placeHolder: uiT('ui.commands.crud.removeReferencePickerPlaceholder'),
        },
    );
    return picked?.name;
}

/**
 * Warns when modules name the library, since they may fail after
 * the reference goes. Answers true when there is nothing to warn about, so
 * the caller asks nothing in the ordinary case.
 */
async function confirmReferenceRemoval(
    loadModules: () => Promise<readonly VbaProjectModuleInput[]>,
    filePath: string,
    library: string,
): Promise<boolean> {
    let naming: string[];
    try {
        const modules = applyOpenDocumentSources(await loadModules(), filePath);
        naming = await projectLibraryDependencies(modules, library);
    } catch {
        // Unreadable for the moment: the removal itself will surface that.
        return true;
    }
    if (naming.length === 0) {
        return true;
    }
    const listed = naming.length > 3
        ? uiT('ui.commands.crud.namingListMore', {
            firstThree: naming.slice(0, 3).join(', '),
            extraCount: naming.length - 3,
        })
        : naming.join(', ');
    const removeAnywayBtn = uiT('ui.commands.crud.removeAnywayButton');
    const choice = await vscode.window.showWarningMessage(
        naming.length === 1
            ? uiT('ui.commands.crud.confirmRemoveReferenceOne', { listed, library })
            : uiT('ui.commands.crud.confirmRemoveReferenceMany', { listed, library }),
        { modal: true },
        removeAnywayBtn,
    );
    return choice === removeAnywayBtn;
}

/**
 * Asks which object library to reference, when the caller did not say. The
 * file's own host is left out: that library is implicit in the project, which
 * is why the VBE shows it checked and greyed.
 */
async function pickLibrary(bridge: ProjectEngine, filePath: string): Promise<string | undefined> {
    const own = hostTokenForFileName(filePath);
    const { references } = await bridge.call<{ references: VbaProjectReference[] }>(
        'listReferences', { path: filePath },
    );
    const available = Object.entries(HOST_LIBRARIES).filter(([token, library]) =>
        token !== own && !references.some((reference) =>
            reference.name.toLowerCase() === library.name.toLowerCase() ||
            reference.libid.toLowerCase().includes(library.guid.toLowerCase())),
    );
    if (available.length === 0) {
        void vscode.window.showInformationMessage(uiT('ui.commands.crud.alreadyHasAllSupportedReferences'));
        return undefined;
    }
    const picked = await vscode.window.showQuickPick(
        available
            .map(([token, library]) => ({
                label: library.name,
                description: library.description,
                token,
            })),
        {
            title: uiT('ui.commands.crud.addReferencePickerTitle'),
            placeHolder: uiT('ui.commands.crud.addReferencePickerPlaceholder'),
        },
    );
    return picked?.token;
}

/** Opens every module the rename touches as VBA, so the edit lands on the right language, then applies it. */
async function applyReferenceEdit(
    references: { count: number; uris: readonly vscode.Uri[]; edit: vscode.WorkspaceEdit },
    what: 'class' | 'form' | 'standard module',
): Promise<void> {
    if (references.count === 0) { return; }
    for (const uri of references.uris) {
        const doc = await vscode.workspace.openTextDocument(uri);
        await vscode.languages.setTextDocumentLanguage(doc, XLIDE_VBA_LANGUAGE_ID);
    }
    const applied = await vscode.workspace.applyEdit(references.edit);
    if (!applied) {
        const errorKey = what === 'class'
            ? 'ui.commands.crud.referenceEditsNotAppliedClass'
            : what === 'form'
                ? 'ui.commands.crud.referenceEditsNotAppliedForm'
                : 'ui.commands.crud.referenceEditsNotAppliedStandard';
        throw new Error(uiT(errorKey));
    }
}
