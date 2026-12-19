// Commands that launch the application owning the file - Excel, Word,
// PowerPoint or Access - and run a macro in it.
//
// Desktop only, by construction: there is no Office to launch from a
// browser. platformFeaturesNode registers these and platformFeaturesWeb
// does not, which is also what keeps child_process out of the web bundle.

import * as vscode from 'vscode';
import * as path from 'path';
import * as cp from 'child_process';
import {
    decodeModuleUri,
    XLIDE_SCHEME,
} from '../xlideFileSystem';
import { xlideOfficeAttachToRunningFromConfig } from '../globalSettings';
import { containerAppNameForPath } from '../macroContainerUi';
import { OFFICE_HOST_APPS, officeHostForPath } from '../officeHostApps';
import { resolveProjectTarget } from '../projectTarget';
import { describeLockHolders, findFileLockHolders } from '../fileLockHolders';
import { registerXlideCommand } from '../xlideCommandRegistration';
import type { XlideNode } from '../projectExplorer';
import { errorMessage } from '../util/errors';
import {
    HostMacroError,
    openFileInHost,
    runHostMacro,
    type HostOpenOutcome,
} from '../officeHostLauncher';
import {
    closeFileInHost,
    markFileOpenedByXlide,
    resolveHostCoordinationSettings,
    shouldAttemptClose,
    withFileReopenSuppressed,
} from '../officeWriteCoordinator';
import {
    procedureAtCursor,
    requiredParameterNames,
    resolveProjectPath,
    type CommandDeps,
    outputLogger,
} from './shared';
import { uiT } from '../uiI18n';
import '../uiI18nCommandsCatalog';

export function registerOfficeAppCommands(deps: CommandDeps): vscode.Disposable[] {
    const { out } = deps;

    const log = outputLogger(out);

    /** Hands the file to whatever the operating system has registered for it. */
    async function openThroughShell(filePath: string): Promise<boolean> {
        const opened = await vscode.env.openExternal(vscode.Uri.file(filePath));
        if (!opened) {
            vscode.window.showErrorMessage(
                uiT('ui.commands.officeApp.couldNotOpenInApp', {
                    name: path.basename(filePath),
                    app: containerAppNameForPath(filePath),
                }),
            );
        }
        return opened;
    }

    /**
     * Opens the file in the application that owns it, read-only when asked.
     *
     * A tree row names its own file. A keybinding names nothing, so the file
     * comes from the shared ladder - which is the same one the sidebar's Open
     * button resolves, so the two never disagree. A window that does not say
     * which project is meant opens nothing: several files and no signal is
     * ambiguous, and opening the wrong workbook in Excel is worse than
     * opening none.
     */
    const openCommand = (readOnly: boolean, tag: string) => async (node?: XlideNode): Promise<void> => {
        const filePath = resolveProjectPath(node)
            ?? (await resolveProjectTarget({ workspaceState: deps.context.workspaceState }))?.filePath;
        if (filePath) {
            await openInHostApp(filePath, readOnly, tag);
            return;
        }
        log(`[${tag}] No project to open: nothing in this window says which one is meant.`);
    };

    function shouldAttachToRunningApp(): boolean {
        return xlideOfficeAttachToRunningFromConfig(vscode.workspace.getConfiguration('xlide')).value;
    }

    /**
     * Starts the file's application off Windows, where there is no COM: the
     * application bundle on macOS, LibreOffice's matching module on Linux.
     * Answers false when the platform has neither for this host.
     */
    function spawnHostApp(filePath: string, readOnly: boolean): boolean {
        const host = officeHostForPath(filePath);
        const info = host ? OFFICE_HOST_APPS[host] : undefined;
        const onError = (err: Error): void => void vscode.window.showErrorMessage(
            uiT('ui.commands.officeApp.couldNotOpenProject', { error: errorMessage(err) }),
        );
        if (process.platform === 'darwin' && info?.macAppName) {
            const child = cp.spawn('open', ['-a', info.macAppName, filePath], { stdio: 'ignore', detached: true });
            child.on('error', onError);
            child.unref();
            return true;
        }
        if (process.platform !== 'darwin' && info?.libreOfficeFlag) {
            const child = cp.spawn(
                'libreoffice',
                [info.libreOfficeFlag, '--norestore', ...(readOnly ? ['--view'] : []), filePath],
                { stdio: 'ignore', detached: true },
            );
            child.on('error', onError);
            child.unref();
            return true;
        }
        return false;
    }

    async function openInHostApp(filePath: string, readOnly: boolean, tag: string): Promise<void> {
        log(`[${tag}] Requested for: ${filePath}`);
        try {
            // Opening the file shows no code, and the application keeps its own
            // VBA project protection, so no password is asked here (issue #1327).
            if (process.platform === 'win32' && officeHostForPath(filePath)) {
                const app = containerAppNameForPath(filePath);
                void openFileInHost(filePath, { attachToRunning: shouldAttachToRunningApp(), readOnly }, log)
                    .then((outcome) => {
                        if (!outcome.keptEditing) {
                            // Remember XLIDE opened this file so closeTracked coordination can
                            // later close it without touching files the user opened manually.
                            markFileOpenedByXlide(filePath);
                        }
                        return reportReadOnlyOpen(filePath, app, outcome);
                    })
                    .catch((err: Error) => {
                        void vscode.window.showErrorMessage(
                            uiT('ui.commands.officeApp.couldNotOpenInAppWithDetail', {
                                name: path.basename(filePath),
                                app,
                                error: err.message,
                            }),
                        );
                    });
                return;
            }
            if (process.platform === 'win32' || !spawnHostApp(filePath, readOnly)) {
                void openThroughShell(filePath);
            }
        } catch (err) {
            vscode.window.showErrorMessage(
                uiT('ui.commands.officeApp.failedToOpenProject', { error: String(err) }),
            );
        }
    }

    /**
     * Says so when a read-only open could not deliver what it is for: a file
     * XLIDE can save to while you look at it. Silence was the old behaviour,
     * and the window said Read-Only while every save failed.
     */
    async function reportReadOnlyOpen(filePath: string, app: string, outcome: HostOpenOutcome): Promise<void> {
        const name = path.basename(filePath);
        if (outcome.keptEditing === 'unsaved') {
            void vscode.window.showWarningMessage(
                uiT('ui.commands.officeApp.alreadyOpenUnsaved', { name, app }),
            );
        } else if (outcome.keptEditing === 'couldNotClose') {
            void vscode.window.showWarningMessage(
                uiT('ui.commands.officeApp.alreadyOpenCouldNotReopen', { name, app }),
            );
        } else if (outcome.lockedElsewhere) {
            // A read-only workbook holds no lock, so whatever Restart Manager
            // finds holding the file is the copy in the way.
            const holders = await findFileLockHolders(filePath, log);
            const holder = holders && holders.length > 0
                ? describeLockHolders(holders)
                : uiT('ui.commands.officeApp.anotherAppWindow', { app });
            void vscode.window.showWarningMessage(
                uiT('ui.commands.officeApp.lockedElsewhere', { name, holder }),
            );
        } else if (outcome.noReadOnlyOpen) {
            void vscode.window.showInformationMessage(
                uiT('ui.commands.officeApp.noReadOnlyOpen', { app, name }),
            );
        }
    }

    function showRunMacroFailure(err: unknown, appName: string): void {
        if (err instanceof HostMacroError &&
            (err.code === 'REOPEN_BLOCKED' || err.code === 'REOPEN_FAILED')) {
            void vscode.window.showWarningMessage(
                uiT('ui.commands.officeApp.macroHostWarning', { message: err.message }),
            );
            return;
        }
        const message = errorMessage(err);
        // The host was busy and kept rejecting the COM call even after XLIDE's
        // retries (RPC_E_CALL_REJECTED / RETRYLATER) - almost always a modal
        // dialog left open, such as a MsgBox from a previous run.
        if (/rejected by callee|RPC_E_CALL_REJECTED|0x80010001|RETRYLATER|0x8001010A/i.test(message)) {
            void vscode.window.showWarningMessage(
                uiT('ui.commands.officeApp.appBusyCannotRunMacro', { appName }),
            );
            return;
        }
        void vscode.window.showErrorMessage(
            uiT('ui.commands.officeApp.failedToRunMacro', { error: message }),
        );
    }

    return [
            // Open the file in the application that owns it: Excel, Word,
            // PowerPoint or Access.
            registerXlideCommand('xlide.openInOfficeApp', openCommand(false, 'openInOfficeApp')),
            registerXlideCommand('xlide.openInOfficeAppReadOnly', openCommand(true, 'openInOfficeAppReadOnly')),
            // The ids these two commands had while they only opened Excel. They
            // stay registered, undeclared, so a keybinding made against them
            // keeps working.
            registerXlideCommand('xlide.openWorkbook', openCommand(false, 'openInOfficeApp')),
            registerXlideCommand('xlide.openWorkbookReadOnly', openCommand(true, 'openInOfficeAppReadOnly')),

            // Detect the Sub/Function at the cursor and open the project, then guide to run it
            registerXlideCommand('xlide.runMacroAtCursor', async () => {
                const editor = vscode.window.activeTextEditor;
                if (!editor || editor.document.uri.scheme !== XLIDE_SCHEME) {
                    vscode.window.showWarningMessage(uiT('ui.commands.officeApp.openModuleToRunMacro'));
                    return;
                }

                // Named once the file is known, for the failure message below.
                let appName = uiT('ui.commands.officeApp.defaultAppName');
                try {
                    // Decode the URI to get filePath and moduleName
                    const { projectPath, moduleName } = decodeModuleUri(editor.document.uri);
                    log(`[runMacro] Requested from module: ${moduleName} in ${projectPath}`);

                    // Find which procedure the cursor is in (parser-based, so
                    // Friend/Global/Static modifiers are recognized too). Done before
                    // saving so a no-op cursor position bails out without a save.
                    const procedure = procedureAtCursor(editor);
                    if (!procedure) {
                        vscode.window.showWarningMessage(uiT('ui.commands.officeApp.cursorNotInSubOrFunction'));
                        return;
                    }
                    // F5 runs the macro with no arguments (Application.Run with no
                    // args), so a procedure with required parameters cannot run - VBA
                    // rejects the call. Refuse up front with a clear message instead of
                    // surfacing the opaque COM failure.
                    const required = requiredParameterNames(procedure);
                    if (required.length > 0) {
                        vscode.window.showWarningMessage(
                            required.length > 1
                                ? uiT('ui.commands.officeApp.requiredParamMany', {
                                    name: procedure.name,
                                    params: required.join(', '),
                                })
                                : uiT('ui.commands.officeApp.requiredParamOne', {
                                    name: procedure.name,
                                    params: required.join(', '),
                                }),
                        );
                        return;
                    }
                    const currentProc = procedure.name;

                    const app = containerAppNameForPath(projectPath);
                    appName = app;
                    const macro = { moduleName, procedureName: currentProc };

                    // Suppress XLIDE's own post-save reopen for THIS file across the
                    // whole run: F5 saves the dirty module and then reopens the file
                    // itself to run the macro. Holding suppression over the save AND the
                    // macro run keeps any reopen (this save's, or a concurrent save of
                    // another module in the same file) from racing that one.
                    await withFileReopenSuppressed(projectPath, async () => {
                        // Persist in-editor changes first so the macro reflects the
                        // current source rather than the last-saved version. A save
                        // that failed has already said why, and running on would run
                        // the stale code.
                        if (editor.document.isDirty && !(await editor.document.save())) {
                            log('[runMacro] the module could not be saved; not running');
                            return;
                        }

                        if (process.platform === 'win32' && officeHostForPath(projectPath)) {
                            // Open in the visible owning application and run the macro
                            // through its COM, per the harness-measured semantics of
                            // each host (officeHostLauncher.ts).
                            const attachToRunning = shouldAttachToRunningApp();
                            log(`[runMacro] attachToRunning=${attachToRunning}`);
                            try {
                                await runHostMacro(projectPath, macro, { attachToRunning }, log);
                            } catch (err) {
                                // The file is open for editing in its application (locked).
                                // Honor the coordination policy: close it and retry (the
                                // macro script then reopens it to run) instead of asking
                                // the user to close it by hand. block mode still rethrows.
                                const settings = resolveHostCoordinationSettings();
                                if (err instanceof HostMacroError && err.code === 'REOPEN_BLOCKED'
                                    && settings.mode !== 'block' && shouldAttemptClose(settings, projectPath)) {
                                    log(`[runMacro] reopen blocked; coordinationMode=${settings.mode}, closing in ${app}`);
                                    await closeFileInHost(projectPath, { force: settings.mode === 'closeForce' }, log);
                                    // The macro host is about to reopen the file on retry;
                                    // record it now so it stays tracked even if the macro
                                    // itself then errors (RUN_FAILED) before we mark below.
                                    markFileOpenedByXlide(projectPath);
                                    await runHostMacro(projectPath, macro, { attachToRunning }, log);
                                } else {
                                    // RUN_FAILED means the macro host already reopened the
                                    // project before the macro raised, so record it
                                    // (mirroring the post-success mark below) so a later
                                    // save can still free the lock. Then rethrow.
                                    if (err instanceof HostMacroError && err.code === 'RUN_FAILED') {
                                        markFileOpenedByXlide(projectPath);
                                    }
                                    throw err;
                                }
                            }
                            // The macro host left the file open; record it so a later
                            // save can free the lock automatically.
                            markFileOpenedByXlide(projectPath);
                            return;
                        }

                        // No COM off Windows: open in the owning application, read-only
                        // where the platform can, with guidance naming the exact macro.
                        if (!spawnHostApp(projectPath, true) && !(await openThroughShell(projectPath))) {
                            return;
                        }
                        vscode.window.showInformationMessage(
                            uiT('ui.commands.officeApp.openedRunFromDialog', {
                                name: path.basename(projectPath),
                                moduleName,
                                procedureName: currentProc,
                            }),
                        );
                    });
                } catch (err) {
                    showRunMacroFailure(err, appName);
                }
            }),
        ];
    }
