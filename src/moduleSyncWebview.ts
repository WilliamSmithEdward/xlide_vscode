import * as vscode from 'vscode';
import * as path from 'path';
import type { ImportMode, ModuleSyncFolderSource, ModuleSyncModeSource, ModuleSyncPlan } from './moduleSyncPlan';
import { settingsPathForProject, type ExportMode, type FolderLayout } from './projectSettings';
import { measurePerformance, measurePerformanceSync } from './performanceTrace';
import { escapeAttr, escapeHtml, randomNonce, scriptJson } from './webview/html';
import { webviewHeadHtml } from './webview/page';
import { DebouncedRefresher, RefreshGate } from './webview/refresh';
import { renderWebviewTemplate } from './webview/templates';
import { errorMessage } from './util/errors';
import { getActiveUiLanguage, getActiveUiTextDirection, hasActiveUiMessages, onDidChangeUiLanguage, uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export interface ModuleSyncApplyResult {
    summary: string;
    changed: number;
    skipped: number;
    removed?: number;
    failed: number;
}

export interface ModuleSyncSettings {
    folderPath: string;
    folderPathSource?: ModuleSyncFolderSource;
    exportMode?: ExportMode;
    exportModeSource?: ModuleSyncModeSource;
    importMode?: ImportMode;
    importModeSource?: ModuleSyncModeSource;
    folderLayout?: FolderLayout;
    folderLayoutSource?: ModuleSyncModeSource;
    adjustFolderAnnotations?: boolean;
    settingsPath?: string;
}

export interface ModuleSyncPreviewOptions {
    onChooseFolder?: (current: ModuleSyncSettings) => Promise<ModuleSyncPlan | undefined>;
    onRefresh?: (settings: ModuleSyncSettings, context?: { reason?: 'user' | 'language' }) => Promise<ModuleSyncPlan>;
    onReloadProjectSettings?: () => Promise<ModuleSyncPlan | undefined>;
    onSaveSettings?: (settings: ModuleSyncSettings) => Promise<ModuleSyncApplyResult>;
}

export function openModuleSyncPreview(
    context: vscode.ExtensionContext,
    plan: ModuleSyncPlan,
    onApply: (plan: ModuleSyncPlan, selectedIds: readonly string[]) => Promise<ModuleSyncApplyResult>,
    options: ModuleSyncPreviewOptions = {},
): Promise<ModuleSyncApplyResult | undefined> {
    return new Promise((resolve) => {
        const panel = vscode.window.createWebviewPanel(
            'xlide.moduleSyncPreview',
            plan.direction === 'export'
                ? uiT('ui.webviews.moduleSync.exportPreviewTitle')
                : uiT('ui.webviews.moduleSync.importPreviewTitle'),
            vscode.ViewColumn.One,
            {
                enableScripts: true,
                // Required: plan refreshes arrive as postMessage updates, so the
                // stored html goes stale and the selection state lives in the DOM.
                retainContextWhenHidden: true,
                localResourceRoots: [context.extensionUri],
            },
        );
        let resolved = false;
        let disposed = false;
        let watchedFolderPath: string | undefined;
        let folderWatcherDisposables: vscode.Disposable[] = [];
        let suppressFolderWatcherUntil = 0;
        let suppressSettingsWatcherUntil = 0;
        const done = (result: ModuleSyncApplyResult | undefined): void => {
            if (!resolved) {
                resolved = true;
                resolve(result);
            }
        };
        const safePostMessage = async (payload: unknown): Promise<void> => {
            if (disposed) {
                return;
            }
            try {
                await panel.webview.postMessage(payload);
            } catch {
                // Panel disposed between the check and postMessage delivery.
            }
        };
        const sameFsPath = (left: string, right: string): boolean => {
            const a = path.resolve(left);
            const b = path.resolve(right);
            return process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b;
        };

        let currentPlan = plan;
        const disposeFolderWatcher = (): void => {
            for (const disposable of folderWatcherDisposables) {
                disposable.dispose();
            }
            folderWatcherDisposables = [];
            watchedFolderPath = undefined;
        };
        const postRefreshError = (err: unknown): void => {
            void safePostMessage({ type: 'error', error: errorMessage(err) });
        };
        const gate = new RefreshGate();
        const folderRefresher = new DebouncedRefresher({
            refresh: () => refreshPlanFromDisk(),
            onError: postRefreshError,
            defaultDelayMs: 300,
            gate,
        });
        const settingsRefresher = new DebouncedRefresher({
            refresh: () => refreshPlanFromProjectSettings(),
            onError: postRefreshError,
            defaultDelayMs: 300,
            gate,
        });
        const configureFolderWatcher = (): void => {
            if (!options.onRefresh || disposed || !currentPlan.folderPath || watchedFolderPath === currentPlan.folderPath) {
                return;
            }
            disposeFolderWatcher();
            watchedFolderPath = currentPlan.folderPath;
            const watcher = vscode.workspace.createFileSystemWatcher(
                new vscode.RelativePattern(currentPlan.folderPath, '**/*'),
            );
            const refreshIfRelevant = (uri: vscode.Uri): void => {
                if (Date.now() < suppressFolderWatcherUntil) {
                    return;
                }
                if (isModuleSyncWatchedPath(uri.fsPath)) {
                    folderRefresher.schedule();
                }
            };
            folderWatcherDisposables = [
                watcher.onDidChange(refreshIfRelevant),
                watcher.onDidCreate(refreshIfRelevant),
                watcher.onDidDelete(refreshIfRelevant),
                watcher,
            ];
        };
        const runExclusive = <T>(operation: () => Promise<T>): Promise<T> => gate.runExclusive(operation);
        const updateCurrentPlan = (nextPlan: ModuleSyncPlan): void => {
            currentPlan = nextPlan;
            configureFolderWatcher();
        };
        async function refreshPlanFromDisk(): Promise<void> {
            const refresh = options.onRefresh;
            if (!refresh || disposed || Date.now() < suppressFolderWatcherUntil) {
                return;
            }
            await measurePerformance('moduleSync.refreshFromDisk', currentPlan.direction, async () => {
                await safePostMessage({ type: 'refreshing', message: uiT('ui.webviews.moduleSync.diskRefreshing') });
                const nextPlan = await refresh(settingsFromPlan(currentPlan));
                if (disposed) { return; }
                updateCurrentPlan(nextPlan);
                await safePostMessage({
                    type: 'plan',
                    plan: currentPlan,
                    message: uiT('ui.webviews.moduleSync.diskRefreshed'),
                });
            });
        }
        async function refreshPlanFromProjectSettings(): Promise<void> {
            const reload = options.onReloadProjectSettings;
            if (!reload || disposed || Date.now() < suppressSettingsWatcherUntil) {
                return;
            }
            await measurePerformance('moduleSync.refreshProjectSettings', currentPlan.direction, async () => {
                await safePostMessage({ type: 'refreshing', message: uiT('ui.webviews.moduleSync.settingsRefreshing') });
                const nextPlan = await reload();
                if (disposed) { return; }
                if (nextPlan) {
                    updateCurrentPlan(nextPlan);
                    await safePostMessage({
                        type: 'plan',
                        plan: currentPlan,
                        message: uiT('ui.webviews.moduleSync.settingsRefreshed'),
                    });
                } else {
                    await safePostMessage({ type: 'ready' });
                }
            });
        }
        configureFolderWatcher();
        const projectSettingsPath = settingsPathForProject(currentPlan.projectPath);
        const projectSettingsWatcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(
            path.dirname(projectSettingsPath),
            '*',
        ));
        const scheduleSettingsRefresh = (uri: vscode.Uri): void => {
            if (Date.now() < suppressSettingsWatcherUntil) {
                return;
            }
            if (sameFsPath(uri.fsPath, projectSettingsPath)) {
                settingsRefresher.schedule();
            }
        };
        const projectSettingsWatcherDisposables = [
            projectSettingsWatcher.onDidCreate(scheduleSettingsRefresh),
            projectSettingsWatcher.onDidChange(scheduleSettingsRefresh),
            projectSettingsWatcher.onDidDelete(scheduleSettingsRefresh),
            projectSettingsWatcher,
        ];
        panel.webview.html = measurePerformanceSync(
            'moduleSync.renderHtml',
            `${currentPlan.direction}:${currentPlan.items.length} items`,
            () => renderModuleSyncHtml(currentPlan),
        );
        const messageSub = panel.webview.onDidReceiveMessage(async (message: {
            type?: string;
            selectedIds?: string[];
            folderPath?: string;
            exportMode?: ExportMode;
            importMode?: ImportMode;
            folderLayout?: FolderLayout;
            itemId?: string;
            side?: 'left' | 'right';
            showHeaders?: boolean;
            autoSaveSettings?: boolean;
            quiet?: boolean;
        }) => {
            if (message.type === 'cancel') {
                done(undefined);
                panel.dispose();
                return;
            }
            if (message.type === 'copy-code') {
                const item = currentPlan.items.find((candidate) => candidate.id === message.itemId);
                if (!item || (message.side !== 'left' && message.side !== 'right')) {
                    await safePostMessage({ type: 'error', error: uiT('ui.webviews.moduleSync.noCodeToCopy') });
                    return;
                }
                const code = message.side === 'left'
                    ? (message.showHeaders ? item.leftRawCode : item.leftCode)
                    : (message.showHeaders ? item.rightRawCode : item.rightCode);
                try {
                    await vscode.env.clipboard.writeText(code);
                    await safePostMessage({ type: 'copied', side: message.side });
                } catch (err) {
                    await safePostMessage({ type: 'error', error: errorMessage(err) });
                }
                return;
            }
            if (message.type === 'choose-folder') {
                const chooseFolder = options.onChooseFolder;
                if (!chooseFolder) {
                    return;
                }
                await safePostMessage({ type: 'refreshing' });
                try {
                    await measurePerformance('moduleSync.chooseFolder', currentPlan.direction, async () => {
                        await runExclusive(async () => {
                            const nextPlan = await chooseFolder(settingsFromMessage(currentPlan, message));
                            if (disposed) { return; }
                            if (nextPlan) {
                                updateCurrentPlan(nextPlan);
                                await safePostMessage({
                                    type: 'plan',
                                    plan: currentPlan,
                                    message: uiT('ui.webviews.moduleSync.settingsUpdatedReview'),
                                    autoSaveSettings: true,
                                });
                            } else {
                                await safePostMessage({ type: 'ready' });
                            }
                        });
                    });
                } catch (err) {
                    const error = errorMessage(err);
                    await safePostMessage({ type: 'error', error });
                }
                return;
            }
            if (message.type === 'refresh-settings') {
                const refresh = options.onRefresh;
                if (!refresh) {
                    return;
                }
                await safePostMessage({ type: 'refreshing' });
                try {
                    await measurePerformance('moduleSync.refreshSettings', currentPlan.direction, async () => {
                        await runExclusive(async () => {
                            const nextPlan = await refresh(settingsFromMessage(currentPlan, message), { reason: 'user' });
                            if (disposed) { return; }
                            updateCurrentPlan(nextPlan);
                            await safePostMessage({
                                type: 'plan',
                                plan: currentPlan,
                                message: uiT('ui.webviews.moduleSync.settingsUpdatedReview'),
                                autoSaveSettings: message.autoSaveSettings === true,
                            });
                        });
                    });
                } catch (err) {
                    const error = errorMessage(err);
                    await safePostMessage({ type: 'error', error });
                }
                return;
            }
            if (message.type === 'save-settings') {
                const saveSettings = options.onSaveSettings;
                if (!saveSettings) {
                    return;
                }
                if (!message.quiet) {
                    await safePostMessage({ type: 'saving-settings' });
                }
                try {
                    await runExclusive(async () => {
                        suppressSettingsWatcherUntil = Date.now() + 2000;
                        try {
                            const result = await saveSettings(settingsFromMessage(currentPlan, message));
                            await safePostMessage({ type: 'settings-saved', result, quiet: message.quiet === true });
                        } finally {
                            suppressSettingsWatcherUntil = Date.now() + 1000;
                        }
                    });
                } catch (err) {
                    const error = errorMessage(err);
                    await safePostMessage({ type: 'error', error });
                }
                return;
            }
            if (message.type !== 'apply') {
                return;
            }
            const selectedIds = message.selectedIds ?? [];
            await safePostMessage({ type: 'applying' });
            try {
                await measurePerformance('moduleSync.apply', currentPlan.direction, async () => {
                    await runExclusive(async () => {
                        suppressFolderWatcherUntil = Date.now() + 2000;
                        suppressSettingsWatcherUntil = Date.now() + 2000;
                        try {
                            const result = await onApply(currentPlan, selectedIds);
                            await safePostMessage({ type: 'applied', result });
                            done(result);
                        } finally {
                            suppressFolderWatcherUntil = Date.now() + 1000;
                            suppressSettingsWatcherUntil = Date.now() + 1000;
                        }
                    });
                });
            } catch (err) {
                const error = errorMessage(err);
                await safePostMessage({ type: 'error', error });
            }
        });
        let pendingLanguageRefresh = false;
        const runLanguageRefresh = (): void => {
            if (disposed) {
                return;
            }
            if (gate.inFlight) {
                if (!pendingLanguageRefresh) {
                    pendingLanguageRefresh = true;
                    gate.onceIdle(() => {
                        if (!pendingLanguageRefresh || disposed) {
                            return;
                        }
                        pendingLanguageRefresh = false;
                        runLanguageRefresh();
                    });
                }
                return;
            }
            panel.title = currentPlan.direction === 'export'
                ? uiT('ui.webviews.moduleSync.exportPreviewTitle')
                : uiT('ui.webviews.moduleSync.importPreviewTitle');
            const refresh = options.onRefresh;
            if (refresh) {
                void runExclusive(async () => {
                    const nextPlan = await refresh(settingsFromPlan(currentPlan), { reason: 'language' });
                    if (disposed) { return; }
                    updateCurrentPlan(nextPlan);
                    panel.title = currentPlan.direction === 'export'
                        ? uiT('ui.webviews.moduleSync.exportPreviewTitle')
                        : uiT('ui.webviews.moduleSync.importPreviewTitle');
                    panel.webview.html = renderModuleSyncHtml(currentPlan);
                }).catch(postRefreshError);
            } else {
                panel.webview.html = renderModuleSyncHtml(currentPlan);
            }
        };
        const languageSub = onDidChangeUiLanguage(() => {
            runLanguageRefresh();
        });
        panel.onDidDispose(() => {
            disposed = true;
            languageSub.dispose();
            folderRefresher.dispose();
            settingsRefresher.dispose();
            disposeFolderWatcher();
            for (const disposable of projectSettingsWatcherDisposables) {
                disposable.dispose();
            }
            messageSub.dispose();
            done(undefined);
        });
    });
}

export function renderModuleSyncHtml(plan: ModuleSyncPlan): string {
    const nonce = randomNonce();
    const planJson = scriptJson(plan);
    let js: string;
    if (!hasActiveUiMessages()) {
        js = renderWebviewTemplate('assets/webview/moduleSync.js', { planJson });
    } else {
        const planPlaceholder = '__XLIDE_MODULE_SYNC_PLAN_JSON__';
        js = renderWebviewTemplate('assets/webview/moduleSync.js', { planJson: planPlaceholder });
        const jsLiteral = (key: string): string => scriptJson(uiT(key));
        const jsReplacements: ReadonlyArray<readonly [string, string]> = [
            ["title.startsWith('Repo:')", `title.startsWith(${jsLiteral('ui.webviews.moduleSync.repoPrefix')})`],
            ["title.startsWith('File:')", `title.startsWith(${jsLiteral('ui.webviews.moduleSync.filePrefix')})`],
            [
                "'skipping import unless the module already exists in the file'",
                jsLiteral('ui.webviews.moduleSync.skippingImportSubstring'),
            ],
            ["'Export folder' : 'Import folder'", `${jsLiteral('ui.webviews.moduleSync.exportFolder')} : ${jsLiteral('ui.webviews.moduleSync.importFolder')}`],
            ["el('modeLabel').textContent = 'Export mode'", `el('modeLabel').textContent = ${jsLiteral('ui.webviews.moduleSync.exportMode')}`],
            ["el('modeLabel').textContent = 'Import mode'", `el('modeLabel').textContent = ${jsLiteral('ui.webviews.moduleSync.importMode')}`],
            ["'Export All (No Deletes)'", jsLiteral('ui.webviews.moduleSync.exportAllOpt')],
            ["'Export All + Delete Missing'", jsLiteral('ui.webviews.moduleSync.exportTrueUpOpt')],
            ["'Import/Update (No Deletes)'", jsLiteral('ui.webviews.moduleSync.importUpdateOpt')],
            ["'Import/Update + Delete Missing'", jsLiteral('ui.webviews.moduleSync.importTrueUpOpt')],
            ["el('selectChanged').textContent = 'Select Pending'", `el('selectChanged').textContent = ${jsLiteral('ui.webviews.moduleSync.selectPending')}`],
            ["el('apply').textContent = 'Apply Selected'", `el('apply').textContent = ${jsLiteral('ui.webviews.moduleSync.applySelected')}`],
            ["'Hide Headers in Diff' : 'Show Headers in Diff'", `${jsLiteral('ui.webviews.moduleSync.hideHeaders')} : ${jsLiteral('ui.webviews.moduleSync.showHeaders')}`],
            ["'No module differences found for the current settings.'", jsLiteral('ui.webviews.moduleSync.noDiffs')],
            ["el('result').textContent = 'Refreshing...'", `el('result').textContent = ${jsLiteral('ui.webviews.moduleSync.refreshing')}`],
            ["message.message || 'Refreshing...'", `message.message || ${jsLiteral('ui.webviews.moduleSync.refreshing')}`],
            ["el('result').textContent = 'Choosing folder...'", `el('result').textContent = ${jsLiteral('ui.webviews.moduleSync.choosingFolder')}`],
            ["el('result').textContent = 'Applying...'", `el('result').textContent = ${jsLiteral('ui.webviews.moduleSync.applying')}`],
            ["el('result').textContent = 'Saving settings...'", `el('result').textContent = ${jsLiteral('ui.webviews.moduleSync.savingSettings')}`],
            ["'Settings auto-saved.'", jsLiteral('ui.webviews.moduleSync.settingsAutoSaved')],
            ["'Left code copied.' : 'Right code copied.'", `${jsLiteral('ui.webviews.moduleSync.leftCopied')} : ${jsLiteral('ui.webviews.moduleSync.rightCopied')}`],
            ["el('apply').textContent = 'Applied'", `el('apply').textContent = ${jsLiteral('ui.webviews.moduleSync.applied')}`],
            [
                "message.message || 'Settings updated. Review the refreshed diff before applying.'",
                `message.message || ${jsLiteral('ui.webviews.moduleSync.settingsUpdatedReview')}`,
            ],
        ];
        for (const [target, replacement] of jsReplacements) {
            js = js.replaceAll(target, () => replacement);
        }
        js = js.replace(planPlaceholder, () => planJson);
    }

    const slots: Readonly<Record<string, string>> = {
        HEAD: webviewHeadHtml(nonce, plan.title),
        CSS: renderWebviewTemplate('assets/webview/moduleSync.css', {}),
        JS: js,
    };
    let html = renderWebviewTemplate('assets/webview/moduleSync.html', {
        head: '__XLIDE_SLOT_HEAD__',
        nonce,
        css: '__XLIDE_SLOT_CSS__',
        js: '__XLIDE_SLOT_JS__',
    }).replace('<html lang="en">', () => `<html lang="${escapeAttr(getActiveUiLanguage())}" dir="${getActiveUiTextDirection()}">`);
    if (hasActiveUiMessages()) {
        const htmlReplacements: ReadonlyArray<readonly [string, string]> = [
            ['>Change</button>', `>${escapeHtml(uiT('ui.webviews.moduleSync.changeFolder'))}</button>`],
            ['>Export mode</label>', `>${escapeHtml(uiT('ui.webviews.moduleSync.exportMode'))}</label>`],
            ['>Export All (No Deletes)</option>', `>${escapeHtml(uiT('ui.webviews.moduleSync.exportAllOpt'))}</option>`],
            ['>Export All + Delete Missing</option>', `>${escapeHtml(uiT('ui.webviews.moduleSync.exportTrueUpOpt'))}</option>`],
            ['>Folder layout</label>', `>${escapeHtml(uiT('ui.webviews.moduleSync.folderLayout'))}</label>`],
            ['>By @Folder Annotation</option>', `>${escapeHtml(uiT('ui.webviews.moduleSync.layoutFolders'))}</option>`],
            ['>Flat (Single Folder)</option>', `>${escapeHtml(uiT('ui.webviews.moduleSync.layoutFlat'))}</option>`],
            ['>Cancel</button>', `>${escapeHtml(uiT('ui.webviews.moduleSync.cancel'))}</button>`],
            ['>Apply Selected</button>', `>${escapeHtml(uiT('ui.webviews.moduleSync.applySelected'))}</button>`],
            ['>Select Pending</button>', `>${escapeHtml(uiT('ui.webviews.moduleSync.selectPending'))}</button>`],
            ['>Clear</button>', `>${escapeHtml(uiT('ui.webviews.moduleSync.clear'))}</button>`],
            ['>Show Headers in Diff</button>', `>${escapeHtml(uiT('ui.webviews.moduleSync.showHeaders'))}</button>`],
            ['>Copy</button>', `>${escapeHtml(uiT('ui.webviews.moduleSync.copy'))}</button>`],
        ];
        for (const [target, replacement] of htmlReplacements) {
            html = html.replaceAll(target, () => replacement);
        }
    }
    return html.replace(/__XLIDE_SLOT_([A-Z_]+)__/g, (whole, key: string) => (
        Object.prototype.hasOwnProperty.call(slots, key) ? slots[key] : whole
    ));
}


function settingsFromMessage(
    plan: ModuleSyncPlan,
    message: { folderPath?: string; exportMode?: ExportMode; importMode?: ImportMode; folderLayout?: FolderLayout },
): ModuleSyncSettings {
    const exportModeSource = message.exportMode !== undefined && message.exportMode !== plan.exportMode
        ? 'session'
        : plan.exportModeSource;
    const importModeSource = message.importMode !== undefined && message.importMode !== plan.importMode
        ? 'session'
        : plan.importModeSource;
    const folderLayoutChanged = message.folderLayout !== undefined && message.folderLayout !== plan.folderLayout;
    const folderLayoutSource = folderLayoutChanged
        ? 'session'
        : plan.folderLayoutSource;
    return {
        folderPath: message.folderPath ?? plan.folderPath,
        folderPathSource: plan.folderPathSource,
        exportMode: message.exportMode ?? plan.exportMode,
        exportModeSource,
        importMode: message.importMode ?? plan.importMode,
        importModeSource,
        folderLayout: message.folderLayout ?? plan.folderLayout,
        folderLayoutSource,
        adjustFolderAnnotations: folderLayoutChanged ? undefined : plan.adjustFolderAnnotations,
        settingsPath: plan.settingsPath,
    };
}

export function settingsFromPlan(plan: ModuleSyncPlan): ModuleSyncSettings {
    return {
        folderPath: plan.folderPath,
        folderPathSource: plan.folderPathSource,
        exportMode: plan.exportMode,
        exportModeSource: plan.exportModeSource,
        importMode: plan.importMode,
        importModeSource: plan.importModeSource,
        folderLayout: plan.folderLayout,
        folderLayoutSource: plan.folderLayoutSource,
        adjustFolderAnnotations: plan.adjustFolderAnnotations,
        settingsPath: plan.settingsPath,
    };
}

function isModuleSyncWatchedPath(filePath: string): boolean {
    return /\.(bas|cls|frm)$/i.test(filePath);
}
