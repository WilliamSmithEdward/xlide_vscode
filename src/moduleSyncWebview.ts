import * as vscode from 'vscode';
import * as path from 'path';
import type { ImportMode, ModuleSyncFolderSource, ModuleSyncModeSource, ModuleSyncPlan } from './moduleSyncPlan';
import { settingsPathForProject, type ExportMode, type FolderLayout } from './projectSettings';
import { measurePerformance, measurePerformanceSync } from './performanceTrace';
import { escapeAttr, escapeHtml, scriptJson } from './webview/html';
import { bindWebviewLanguageRefresh, createXlideWebviewPanel, safePostWebviewMessage } from './webview/panelRegistry';
import { disposeAll } from './util/disposables';
import { DebouncedRefresher, RefreshGate } from './webview/refresh';
import { renderStarfallWebviewHtml } from './webview/templates';
import { errorMessage } from './util/errors';
import { uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';
import './uiI18nWebviewsExtraCatalog';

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
    _context: vscode.ExtensionContext,
    plan: ModuleSyncPlan,
    onApply: (plan: ModuleSyncPlan, selectedIds: readonly string[]) => Promise<ModuleSyncApplyResult>,
    options: ModuleSyncPreviewOptions = {},
): Promise<ModuleSyncApplyResult | undefined> {
    return new Promise((resolve) => {
        // retainContextWhenHidden is required: plan refreshes arrive as postMessage updates,
        // so the stored html goes stale and the selection state lives in the DOM.
        const panel = createXlideWebviewPanel(
            'xlide.moduleSyncPreview',
            plan.direction === 'export'
                ? uiT('ui.webviews.moduleSync.exportPreviewTitle')
                : uiT('ui.webviews.moduleSync.importPreviewTitle'),
            { viewColumn: vscode.ViewColumn.One, retainContextWhenHidden: true },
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
            await safePostWebviewMessage(panel.webview, payload);
        };
        const sameFsPath = (left: string, right: string): boolean => {
            const a = path.resolve(left);
            const b = path.resolve(right);
            return process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b;
        };

        let currentPlan = plan;
        const disposeFolderWatcher = (): void => {
            disposeAll(folderWatcherDisposables);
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
        const runLanguageRefresh = (): void => {
            if (disposed) {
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
        let idleWaitRegistered = false;
        const languageSub = bindWebviewLanguageRefresh(panel, runLanguageRefresh, {
            isBusy: () => {
                if (!gate.inFlight) {
                    return false;
                }
                if (!idleWaitRegistered) {
                    idleWaitRegistered = true;
                    gate.onceIdle(() => {
                        idleWaitRegistered = false;
                        if (!disposed) {
                            languageSub.flushIfDirty();
                        }
                    });
                }
                return true;
            },
        });
        panel.onDidDispose(() => {
            disposed = true;
            languageSub.dispose();
            folderRefresher.dispose();
            settingsRefresher.dispose();
            disposeFolderWatcher();
            disposeAll(projectSettingsWatcherDisposables);
            messageSub.dispose();
            done(undefined);
        });
    });
}

export function renderModuleSyncHtml(plan: ModuleSyncPlan): string {
    const planJson = scriptJson(plan);
    const i18nJson = scriptJson({
        repoPrefix: uiT('ui.webviews.moduleSync.repoPrefix'),
        filePrefix: uiT('ui.webviews.moduleSync.filePrefix'),
        skippingImportSubstring: uiT('ui.webviews.moduleSync.skippingImportSubstring'),
        exportFolder: uiT('ui.webviews.moduleSync.exportFolder'),
        importFolder: uiT('ui.webviews.moduleSync.importFolder'),
        exportMode: uiT('ui.webviews.moduleSync.exportMode'),
        importMode: uiT('ui.webviews.moduleSync.importMode'),
        exportAllOpt: uiT('ui.webviews.moduleSync.exportAllOpt'),
        exportTrueUpOpt: uiT('ui.webviews.moduleSync.exportTrueUpOpt'),
        importUpdateOpt: uiT('ui.webviews.moduleSync.importUpdateOpt'),
        importTrueUpOpt: uiT('ui.webviews.moduleSync.importTrueUpOpt'),
        selectPending: uiT('ui.webviews.moduleSync.selectPending'),
        applySelected: uiT('ui.webviews.moduleSync.applySelected'),
        hideHeaders: uiT('ui.webviews.moduleSync.hideHeaders'),
        showHeaders: uiT('ui.webviews.moduleSync.showHeaders'),
        noDiffs: uiT('ui.webviews.moduleSync.noDiffs'),
        refreshing: uiT('ui.webviews.moduleSync.refreshing'),
        choosingFolder: uiT('ui.webviews.moduleSync.choosingFolder'),
        applying: uiT('ui.webviews.moduleSync.applying'),
        savingSettings: uiT('ui.webviews.moduleSync.savingSettings'),
        settingsAutoSaved: uiT('ui.webviews.moduleSync.settingsAutoSaved'),
        leftCopied: uiT('ui.webviews.moduleSync.leftCopied'),
        rightCopied: uiT('ui.webviews.moduleSync.rightCopied'),
        applied: uiT('ui.webviews.moduleSync.applied'),
        settingsUpdatedReview: uiT('ui.webviews.moduleSync.settingsUpdatedReview'),
        selectModuleAria: uiT('ui.webviews.moduleSync.selectModuleAria'),
        sourcePrefix: uiT('ui.webviews.moduleSync.sourcePrefix'),
        selectedCount: uiT('ui.webviews.moduleSync.selectedCount'),
        skippingImportCount: uiT('ui.webviews.moduleSync.skippingImportCount'),
        autoSavingSettings: uiT('ui.webviews.moduleSync.autoSavingSettings'),
        settingsChangedAutoSaving: uiT('ui.webviews.moduleSync.settingsChangedAutoSaving'),
        settingsFileDetail: uiT('ui.webviews.moduleSync.settingsFileDetail'),
        sourceProjectOverride: uiT('ui.webviews.moduleSync.source.projectOverride'),
        sourceCurrentSession: uiT('ui.webviews.moduleSync.source.currentSession'),
        sourceMachineSetting: uiT('ui.webviews.moduleSync.source.machineSetting'),
        sourceUnknown: uiT('ui.webviews.moduleSync.source.unknown'),
        sourceBuiltInDefault: uiT('ui.webviews.moduleSync.source.builtInDefault'),
        sourceProjectSidecar: uiT('ui.webviews.moduleSync.source.projectSidecar'),
        sourceNotSaved: uiT('ui.webviews.moduleSync.source.notSaved'),
        copyTooltipLeft: uiT('ui.webviews.moduleSync.copyTooltip.left'),
        copyTooltipRight: uiT('ui.webviews.moduleSync.copyTooltip.right'),
        copyTooltipNoRepoCode: uiT('ui.webviews.moduleSync.copyTooltip.noRepoCode'),
        copyTooltipRepoMissing: uiT('ui.webviews.moduleSync.copyTooltip.repoMissing'),
        copyTooltipNoFileCode: uiT('ui.webviews.moduleSync.copyTooltip.noFileCode'),
        copyTooltipFileMissing: uiT('ui.webviews.moduleSync.copyTooltip.fileMissing'),
        copyTooltipNoLeftCode: uiT('ui.webviews.moduleSync.copyTooltip.noLeftCode'),
        copyTooltipNoRightCode: uiT('ui.webviews.moduleSync.copyTooltip.noRightCode'),
        modeDescExportTrueUp: uiT('ui.webviews.moduleSync.modeDesc.exportTrueUp'),
        modeDescExportAll: uiT('ui.webviews.moduleSync.modeDesc.exportAll'),
        modeDescImportTrueUp: uiT('ui.webviews.moduleSync.modeDesc.importTrueUp'),
        modeDescImportUpdate: uiT('ui.webviews.moduleSync.modeDesc.importUpdate'),
        tooltipFolderExport: uiT('ui.webviews.moduleSync.tooltip.folderExport'),
        tooltipFolderImport: uiT('ui.webviews.moduleSync.tooltip.folderImport'),
        tooltipFolderSource: uiT('ui.webviews.moduleSync.tooltip.folderSource'),
        tooltipChooseFolderExport: uiT('ui.webviews.moduleSync.tooltip.chooseFolderExport'),
        tooltipChooseFolderImport: uiT('ui.webviews.moduleSync.tooltip.chooseFolderImport'),
        tooltipModeSource: uiT('ui.webviews.moduleSync.tooltip.modeSource'),
        tooltipFolderLayout: uiT('ui.webviews.moduleSync.tooltip.folderLayout'),
        tooltipLayoutSource: uiT('ui.webviews.moduleSync.tooltip.layoutSource'),
        tooltipSelectPendingImport: uiT('ui.webviews.moduleSync.tooltip.selectPendingImport'),
        tooltipSelectPendingExport: uiT('ui.webviews.moduleSync.tooltip.selectPendingExport'),
        tooltipClear: uiT('ui.webviews.moduleSync.tooltip.clear'),
        tooltipApplyImport: uiT('ui.webviews.moduleSync.tooltip.applyImport'),
        tooltipApplyExport: uiT('ui.webviews.moduleSync.tooltip.applyExport'),
        tooltipCancel: uiT('ui.webviews.moduleSync.tooltip.cancel'),
        tooltipToggleHeaders: uiT('ui.webviews.moduleSync.tooltip.toggleHeaders'),
    });

    return renderStarfallWebviewHtml({
        htmlAssetPath: 'assets/webview/moduleSync.html',
        title: plan.title,
        jsAssetPath: 'assets/webview/moduleSync.js',
        slots: { planJson, i18nJson },
        replaceAll: true,
        localizedReplacements: [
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
            ['aria-label="Modules to sync"', `aria-label="${escapeAttr(uiT('ui.webviews.moduleSync.modulesListAria'))}"`],
            ['aria-label="Resize module list"', `aria-label="${escapeAttr(uiT('ui.webviews.moduleSync.resizeListAria'))}"`],
        ],
    });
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
