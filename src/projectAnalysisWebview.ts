import * as vscode from 'vscode';
import * as path from 'path';
import type { ProjectAnalysisProblem, ProjectAnalysisResult } from './vbaProjectWideAnalysis';
import {
    buildProjectAnalysisPlainText,
    buildProjectAnalysisResultsModel,
    type ProjectAnalysisResultRow,
    type ProjectAnalysisResultsModel,
} from './projectAnalysisResultsModel';
import {
    ANALYSIS_SEVERITIES,
    isAnalysisRuleTracked,
    type AnalysisSeverityFilter,
} from './analysisSettingsCore';
import { diagnosticMetadataForCode } from './analyzer';
import { setGlobalAnalysisRuleTracked } from './analysisOptions';
import {
    effectiveProjectAnalysisSettings,
    resetProjectAnalysisRuleTracking,
    setProjectAnalysisRuleTracked,
    type EffectiveProjectAnalysisSettings,
} from './projectAnalysisSettings';
import { sanitizeFileName } from './moduleExport';
import { settingsPathForProject } from './projectSettings';
import { sameProjectPath } from './xlideFileSystem';
import { moduleLocationOfDocument } from './vbaDocumentLocation';
import { measurePerformance } from './performanceTrace';
import { escapeAttr, escapeHtml, scriptJson } from './webview/html';
import { sf } from './webview/sf';
import {
    renderWebviewErrorPageHtml,
    statHtml,
} from './webview/page';
import {
    bindWebviewLanguageRefresh,
    bridgeWebviewMessages,
    createWebviewPanelRegistry,
    createXlideWebviewPanel,
    pickPanelEntryForRetarget,
    registerOwnedPanel,
    safePostWebviewMessage,
} from './webview/panelRegistry';
import { DebouncedRefresher } from './webview/refresh';
import { renderStarfallWebviewHtml } from './webview/templates';
import { errorMessage } from './util/errors';
import { disposeAll } from './util/disposables';
import { getActiveUiLanguage, hasActiveUiMessages, uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';
import './uiI18nWebviewsExtraCatalog';

export type ProjectAnalysisSuppressScope = 'block' | 'member' | 'module';

export interface ProjectAnalysisResultsOptions {
    onOpenProblem?: (problem: ProjectAnalysisProblem, analysisPanelColumn?: vscode.ViewColumn) => Promise<void>;
    onQuickFixProblem?: (
        problem: ProjectAnalysisProblem,
        analysisPanelColumn?: vscode.ViewColumn,
        fixIndex?: number,
    ) => Promise<boolean>;
    onSuppressProblem?: (
        problem: ProjectAnalysisProblem,
        scope: ProjectAnalysisSuppressScope,
        analysisPanelColumn?: vscode.ViewColumn,
    ) => Promise<void>;
    onAskCopilot?: (problem: ProjectAnalysisProblem, analysisPanelColumn?: vscode.ViewColumn) => Promise<void>;
    onRefreshResult?: () => Promise<ProjectAnalysisResult>;
}

interface ProjectAnalysisMessage {
    type?: string;
    index?: number;
    scope?: ProjectAnalysisSuppressScope;
    severity?: string;
    severities?: string[];
    fixIndex?: number;
    suppressed?: boolean;
    tracked?: boolean;
    trackingScope?: 'project' | 'global';
    code?: string;
    moduleName?: string;
    moduleType?: string;
    line?: number;
    column?: number;
    endColumn?: number;
    message?: string;
}

interface OpenProjectAnalysisResultsPanelEntry {
    panel: vscode.WebviewPanel;
    options: ProjectAnalysisResultsOptions;
    getFilePath: () => string;
    refresh: () => Promise<void>;
    setResult: (result: ProjectAnalysisResult) => void;
    rewatchSidecar: (filePath: string) => void;
    showErrorPage: (error: string) => void;
}

const PROJECT_ANALYSIS_REFRESH_DELAY_MS = 350;
const PROJECT_ANALYSIS_TEXT_CHANGE_REFRESH_DELAY_MS = 1200;

const openProjectAnalysisResultsPanels = createWebviewPanelRegistry<OpenProjectAnalysisResultsPanelEntry>();

export function hasOpenProjectAnalysisPanels(): boolean {
    return openProjectAnalysisResultsPanels.size() > 0;
}

export function setOpenProjectAnalysisRunningForRetarget(
    nextFilePath: string,
    running: boolean,
): void {
    const target = pickPanelEntryForRetarget(openProjectAnalysisResultsPanels, nextFilePath);
    if (!target) {
        return;
    }
    void safePostWebviewMessage(target.panel.webview, { type: 'analysisRunning', running });
}

export async function retargetOpenProjectAnalysis(
    result: ProjectAnalysisResult,
    options?: ProjectAnalysisResultsOptions,
): Promise<boolean> {
    const target = pickPanelEntryForRetarget(openProjectAnalysisResultsPanels, result.filePath);
    if (!target) {
        return false;
    }
    const previousFilePath = target.getFilePath();
    if (options) {
        target.options = options;
    }
    target.setResult(result);
    target.rewatchSidecar(result.filePath);
    openProjectAnalysisResultsPanels.rekey(previousFilePath, result.filePath, target);
    try {
        await target.refresh();
    } catch (err) {
        target.showErrorPage(errorMessage(err));
    }
    return true;
}

export function openProjectAnalysisResults(
    context: vscode.ExtensionContext,
    result: ProjectAnalysisResult,
    options: ProjectAnalysisResultsOptions = {},
): vscode.WebviewPanel {
    const existing = openProjectAnalysisResultsPanels.get(result.filePath);
    if (existing) {
        existing.options = options;
        existing.setResult(result);
        existing.panel.reveal(vscode.ViewColumn.Active);
        void existing.refresh().catch((err) => {
            existing.showErrorPage(errorMessage(err));
        });
        return existing.panel;
    }

    let lastAnalyzedAt = new Date().toISOString();
    let currentResult = result;
    let currentModel = buildProjectAnalysisResultsModel(currentResult);
    let disposed = false;
    let htmlRendered = false;
    let ignoreOwnSettingsRefresh = false;
    let ignoreOwnSettingsRefreshTimer: ReturnType<typeof setTimeout> | undefined;
    // retainContextWhenHidden is required: refreshes arrive as postMessage model
    // updates, so the stored html goes stale and filter/sort state lives in the DOM.
    const panel = createXlideWebviewPanel(
        'xlideProjectAnalysisResults',
        uiT('ui.webviews.projectAnalysis.panelTitle', { projectName: currentModel.projectName }),
        { retainContextWhenHidden: true },
    );

    const updateResult = (nextResult: ProjectAnalysisResult): void => {
        lastAnalyzedAt = new Date().toISOString();
        currentResult = nextResult;
        currentModel = buildProjectAnalysisResultsModel(currentResult);
    };

    /** Full document render: first paint and recovery from the error page. */
    const renderPanel = async (): Promise<void> => {
        await measurePerformance('projectAnalysis.renderPanel', currentModel.projectName, async () => {
        const analysisSettings = await effectiveProjectAnalysisSettings(currentResult.filePath);
        if (disposed) { return; }
        panel.title = uiT('ui.webviews.projectAnalysis.panelTitle', { projectName: currentModel.projectName });
        panel.webview.html = renderProjectAnalysisResultsHtml(
            currentModel,
            analysisSettings,
            { lastAnalyzedAt, canRunAnalysis: !!entry.options.onRefreshResult },
        );
        htmlRendered = true;
        });
    };

    /** Non-destructive refresh: posts the new model for client-side re-render. */
    const postModelUpdate = async (): Promise<void> => {
        await measurePerformance('projectAnalysis.postModelUpdate', currentModel.projectName, async () => {
        const analysisSettings = await effectiveProjectAnalysisSettings(currentResult.filePath);
        if (disposed) { return; }
        panel.title = uiT('ui.webviews.projectAnalysis.panelTitle', { projectName: currentModel.projectName });
        await panel.webview.postMessage({
            type: 'model',
            model: buildProjectAnalysisClientModel(currentModel, analysisSettings, {
                lastAnalyzedAt, canRunAnalysis: !!entry.options.onRefreshResult,
            }),
        });
        });
    };

    const refreshView = (): Promise<void> => htmlRendered ? postModelUpdate() : renderPanel();

    const showErrorPage = (error: string): void => {
        if (disposed) { return; }
        htmlRendered = false;
        panel.webview.html = renderProjectAnalysisErrorHtml(currentModel.projectName, error);
    };

    const entry: OpenProjectAnalysisResultsPanelEntry = {
        panel,
        options,
        getFilePath: () => currentResult.filePath,
        refresh: refreshView,
        setResult: updateResult,
        rewatchSidecar: () => { /* assigned below */ },
        showErrorPage,
    };
    openProjectAnalysisResultsPanels.set(result.filePath, entry);

    const refresher = new DebouncedRefresher({
        refresh: async () => {
            if (disposed) { return; }
            await panel.webview.postMessage({ type: 'analysisRunning', running: true });
            try {
                if (entry.options.onRefreshResult) {
                    const nextResult = await entry.options.onRefreshResult();
                    if (disposed) { return; }
                    updateResult(nextResult);
                }
                if (!disposed) {
                    await refreshView();
                }
            } finally {
                if (!disposed) {
                    await panel.webview.postMessage({ type: 'analysisRunning', running: false });
                }
            }
        },
        onError: (err) => {
            if (disposed) { return; }
            const error = errorMessage(err);
            void panel.webview.postMessage({ type: 'error', error });
        },
        defaultDelayMs: PROJECT_ANALYSIS_REFRESH_DELAY_MS,
    });

    const scheduleRefresh = (delayMs?: number): void => refresher.schedule(delayMs);

    const refreshAfterAnalysisMutation = (): Promise<void> => refresher.refreshNow();

    const ignoreOwnSidecarRefreshBriefly = (): void => {
        ignoreOwnSettingsRefresh = true;
        if (ignoreOwnSettingsRefreshTimer) {
            clearTimeout(ignoreOwnSettingsRefreshTimer);
        }
        ignoreOwnSettingsRefreshTimer = setTimeout(() => {
            ignoreOwnSettingsRefresh = false;
            ignoreOwnSettingsRefreshTimer = undefined;
        }, 1000);
    };

    const scheduleSidecarRefresh = (): void => {
        if (ignoreOwnSettingsRefresh) {
            return;
        }
        scheduleRefresh();
    };

    const problemAt = (index: unknown, suppressed?: boolean): ProjectAnalysisProblem | undefined => {
        if (typeof index !== 'number') {
            return undefined;
        }
        return suppressed
            ? currentResult.suppressedProblems[index]
            : currentResult.problems[index];
    };

    const problemForOpenMessage = (message: ProjectAnalysisMessage): ProjectAnalysisProblem | undefined => {
        const indexedProblem = problemAt(message.index, message.suppressed);
        const rowProblem = problemFromOpenMessage(message);
        if (indexedProblem && (!rowProblem || sameProblemLocation(indexedProblem, rowProblem))) {
            return indexedProblem;
        }
        return rowProblem ?? indexedProblem;
    };

    // For MUTATING row actions (suppress / quick-fix / ask-Copilot / rule
    // tracking) the client also sends the finding's stable identity. If a
    // background refresh shifted the problem array underneath the panel, the
    // problem now at the sent index will not match that identity - refuse to act
    // so we never suppress or rewrite the WRONG finding.
    const verifiedMutationProblem = (message: ProjectAnalysisMessage): ProjectAnalysisProblem | undefined => {
        const indexed = problemAt(message.index, message.suppressed);
        if (!indexed) {
            return undefined;
        }
        const identity = problemFromOpenMessage(message);
        if (identity && !sameProblemLocation(indexed, identity)) {
            return undefined;
        }
        return indexed;
    };

    const reportText = (json: boolean): string => json
        ? JSON.stringify(currentModel, null, 2)
        : buildProjectAnalysisPlainText(currentModel);

    void renderPanel().catch((err) => {
        showErrorPage(errorMessage(err));
    });
    const messageSub = bridgeWebviewMessages(
        panel.webview,
        async (message: ProjectAnalysisMessage) => {
            if (message.type === 'runAnalysis') {
                if (entry.options.onRefreshResult) {
                    await refresher.refreshNow();
                }
                return;
            }
            if (message.type === 'openProblem') {
                const problem = problemForOpenMessage(message);
                if (problem && entry.options.onOpenProblem) {
                    await entry.options.onOpenProblem(problem, panel.viewColumn);
                }
                return;
            }
            if (message.type === 'suppressProblem') {
                const problem = verifiedMutationProblem(message);
                const scope = message.scope;
                if (problem && message.suppressed === true) {
                    await panel.webview.postMessage({ type: 'error', error: uiT('ui.webviews.projectAnalysis.alreadySuppressed') });
                    return;
                }
                if (problem && scope && !problem.suppressionScopes.includes(scope)) {
                    await panel.webview.postMessage({ type: 'error', error: uiT('ui.webviews.projectAnalysis.invalidIgnoreScope', { scope }) });
                    return;
                }
                if (problem && scope && entry.options.onSuppressProblem) {
                    await entry.options.onSuppressProblem(problem, scope, panel.viewColumn);
                    await panel.webview.postMessage({ type: 'suppressed', scope });
                    await refreshAfterAnalysisMutation();
                }
                return;
            }
            if (message.type === 'askCopilot') {
                const problem = verifiedMutationProblem(message);
                if (problem && entry.options.onAskCopilot) {
                    await entry.options.onAskCopilot(problem, panel.viewColumn);
                }
                return;
            }
            if (message.type === 'quickFixProblem') {
                const problem = verifiedMutationProblem(message);
                const applied = problem && entry.options.onQuickFixProblem
                    ? await entry.options.onQuickFixProblem(problem, panel.viewColumn, message.fixIndex)
                    : false;
                await panel.webview.postMessage({
                    type: applied ? 'quickFixed' : 'quickFixUnavailable',
                });
                if (applied) {
                    await refreshAfterAnalysisMutation();
                }
                return;
            }
            if (message.type === 'setRuleTracking') {
                const problem = verifiedMutationProblem(message);
                const code = typeof message.code === 'string' ? message.code : problem?.code;
                if (code) {
                    const scope = message.trackingScope === 'global' ? 'global' : 'project';
                    if (scope === 'project') {
                        ignoreOwnSidecarRefreshBriefly();
                    }
                    const update = scope === 'global'
                        ? await setGlobalAnalysisRuleTracked(code, message.tracked === true)
                        : await setProjectAnalysisRuleTracked(currentResult.filePath, code, message.tracked === true);
                    // Re-arm the suppression window now that the sidecar write has
                    // resolved, so a slow filesystem-watcher notification after the
                    // initial window still does not trigger a redundant self-refresh.
                    if (scope === 'project') {
                        ignoreOwnSidecarRefreshBriefly();
                    }
                    await refreshAfterAnalysisMutation();
                    await panel.webview.postMessage({
                        type: 'ruleTrackingChanged',
                        scope,
                        code: update.code ?? code,
                        tracked: update.tracked,
                        untrackedRules: update.untrackedRules,
                    });
                }
                return;
            }
            if (message.type === 'resetAnalysisRuleTracking') {
                ignoreOwnSidecarRefreshBriefly();
                await resetProjectAnalysisRuleTracking(currentResult.filePath);
                ignoreOwnSidecarRefreshBriefly();
                await refreshAfterAnalysisMutation();
                return;
            }
            if (message.type === 'copyReport' || message.type === 'copyJson') {
                await vscode.env.clipboard.writeText(reportText(message.type === 'copyJson'));
                await panel.webview.postMessage({ type: 'copied' });
                return;
            }
            if (message.type === 'exportReport' || message.type === 'exportJson') {
                const json = message.type === 'exportJson';
                const extension = json ? 'json' : 'txt';
                const target = await vscode.window.showSaveDialog({
                    title: json
                        ? uiT('ui.webviews.projectAnalysis.exportJsonDialogTitle')
                        : uiT('ui.webviews.projectAnalysis.exportReportDialogTitle'),
                    defaultUri: vscode.Uri.file(path.join(
                        path.dirname(currentModel.filePath),
                        `${sanitizeFileName(currentModel.projectName)}.xlide-analysis.${extension}`,
                    )),
                    filters: json
                        ? { [uiT('ui.webviews.projectAnalysis.filterJson')]: ['json'] }
                        : { [uiT('ui.webviews.projectAnalysis.filterText')]: ['txt'] },
                });
                if (target) {
                    await vscode.workspace.fs.writeFile(
                        target,
                        Buffer.from(reportText(json), 'utf8'),
                    );
                    await panel.webview.postMessage({ type: 'exported' });
                }
            }
        },
    );

    const configSub = vscode.workspace.onDidChangeConfiguration((e) => {
        if (
            e.affectsConfiguration('xlide.analysis')
            || e.affectsConfiguration('xlide.diagnostics')
        ) {
            scheduleRefresh();
        }
    });
    const languageSub = bindWebviewLanguageRefresh(panel, () => {
        if (disposed) {
            return;
        }
        htmlRendered = false;
        currentModel = buildProjectAnalysisResultsModel(currentResult);
        refresher.schedule(0);
    });
    const textChangeSub = vscode.workspace.onDidChangeTextDocument((e) => {
        if (isProjectDocument(e.document, currentResult.filePath)) {
            scheduleRefresh(PROJECT_ANALYSIS_TEXT_CHANGE_REFRESH_DELAY_MS);
        }
    });
    const saveSub = vscode.workspace.onDidSaveTextDocument((document) => {
        if (isProjectDocument(document, currentResult.filePath)) {
            scheduleRefresh();
        }
    });
    let sidecarDisposables: vscode.Disposable[] = [];
    const bindSidecarWatcher = (filePath: string): void => {
        disposeAll(sidecarDisposables);
        sidecarDisposables = [];
        if (disposed) {
            return;
        }
        const sidecarPath = settingsPathForProject(filePath);
        const sidecarWatcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(
            path.dirname(sidecarPath),
            path.basename(sidecarPath),
        ));
        sidecarDisposables = [
            sidecarWatcher,
            sidecarWatcher.onDidCreate(scheduleSidecarRefresh),
            sidecarWatcher.onDidChange(scheduleSidecarRefresh),
            sidecarWatcher.onDidDelete(scheduleSidecarRefresh),
        ];
    };
    entry.rewatchSidecar = bindSidecarWatcher;
    bindSidecarWatcher(currentResult.filePath);
    const panelDisposables = [
        messageSub,
        configSub,
        languageSub,
        textChangeSub,
        saveSub,
    ];
    registerOwnedPanel(context.subscriptions, panel, () => {
        disposed = true;
        if (openProjectAnalysisResultsPanels.get(currentResult.filePath) === entry) {
            openProjectAnalysisResultsPanels.delete(currentResult.filePath);
        }
        refresher.dispose();
        if (ignoreOwnSettingsRefreshTimer) {
            clearTimeout(ignoreOwnSettingsRefreshTimer);
            ignoreOwnSettingsRefreshTimer = undefined;
        }
        disposeAll(sidecarDisposables);
        sidecarDisposables = [];
        disposeAll(panelDisposables);
    });

    return panel;
}

function isProjectDocument(document: vscode.TextDocument, filePath: string): boolean {
    const location = moduleLocationOfDocument(document);
    return location !== undefined && sameProjectPath(location.projectPath, filePath);
}

interface ProjectAnalysisClientRow {
    index: number;
    suppressed: boolean;
    moduleName: string;
    moduleType: string;
    moduleOrder: number;
    severity: ProjectAnalysisResultRow['severity'];
    severityLabel: string;
    vbeCompileEquivalent: boolean;
    line: number;
    column: number;
    endColumn: number;
    rule: string;
    ruleCode: string;
    message: string;
    evidence: string;
    evidenceLabel: string;
    quickFixTitles: string[];
    suppressionScopes: string[];
    tracked: boolean;
    trackingSource: 'tracked' | 'project' | 'global';
    statusKey: 'tracked' | 'untracked' | 'suppressed';
    statusLabel: string;
    location: string;
}

interface ProjectAnalysisRunState {
    lastAnalyzedAt?: string;
    canRunAnalysis?: boolean;
}

interface ProjectAnalysisClientModel {
    activeLanguage: string;
    sortByTemplate: string;
    lastAnalyzedAt?: string;
    canRunAnalysis: boolean;
    projectName: string;
    totalProblems: number;
    errorCount: number;
    warningCount: number;
    informationCount: number;
    suppressedCount: number;
    untrackedCount: number;
    moduleCount: number;
    groups: Array<{ moduleName: string; moduleIcon: string; moduleTypeLabel: string; total: number }>;
    rows: ProjectAnalysisClientRow[];
    visibleSeverities: readonly AnalysisSeverityFilter[];
    untrackedRules: readonly string[];
    analysisSettingsKey: string;
    rulesSourceIsProject: boolean;
    projectUntrackedRules: Array<{ code: string; title: string }>;
}

/** Everything the webview script needs to render or re-render the panel body. */
function buildProjectAnalysisClientModel(
    model: ProjectAnalysisResultsModel,
    analysisSettings: EffectiveProjectAnalysisSettings,
    runState: ProjectAnalysisRunState = {},
): ProjectAnalysisClientModel {
    const untrackedRules = analysisSettings.untrackedRules;
    const moduleOrder = new Map(model.groups.map((group, index) => [group.moduleName.toLowerCase(), index]));
    const rows = [...model.rows, ...model.suppressedRows].map((row): ProjectAnalysisClientRow => {
        const tracked = isAnalysisRuleTracked(row.code, untrackedRules);
        const trackingSource = analysisRuleTrackingSourceForRow(
            tracked,
            row.code,
            analysisSettings.projectUntrackedRules,
        );
        return {
            index: row.index,
            suppressed: row.suppressed,
            moduleName: row.moduleName,
            moduleType: row.moduleType,
            moduleOrder: moduleOrder.get(row.moduleName.toLowerCase()) ?? 9999,
            severity: row.severity,
            severityLabel: severityOptionLabel(row.severity),
            vbeCompileEquivalent: row.vbeCompileEquivalent,
            line: row.line,
            column: row.column,
            endColumn: row.endColumn,
            rule: row.code || row.ruleTitle,
            ruleCode: row.code,
            message: row.message,
            evidence: row.diagnosticKind,
            evidenceLabel: evidenceKindLabel(row.diagnosticKind),
            quickFixTitles: row.quickFixTitles,
            suppressionScopes: row.suppressionScopes,
            tracked,
            trackingSource,
            statusKey: !tracked ? 'untracked' : (row.suppressed ? 'suppressed' : 'tracked'),
            statusLabel: !tracked
                ? analysisRuleTrackingStatusLabel(trackingSource)
                : (row.suppressed
                    ? uiT('ui.webviews.projectAnalysis.status.suppressed')
                    : uiT('ui.webviews.projectAnalysis.status.tracked')),
            location: row.location,
        };
    });
    return {
        activeLanguage: getActiveUiLanguage(),
        sortByTemplate: uiT('ui.webviews.projectAnalysis.sortBy', { label: '{column}' }),
        lastAnalyzedAt: runState.lastAnalyzedAt,
        canRunAnalysis: runState.canRunAnalysis === true,
        projectName: model.projectName,
        totalProblems: model.totalProblems,
        // Derive all three counts uniformly from the same row set so the
        // Information stat cannot silently desync from Errors/Warnings.
        errorCount: model.rows.filter((row) => row.severity === 'error').length,
        warningCount: model.rows.filter((row) => row.severity === 'warning').length,
        informationCount: model.rows.filter((row) => row.severity === 'information').length,
        suppressedCount: rows.filter((row) => row.suppressed && row.tracked).length,
        untrackedCount: rows.filter((row) => !row.tracked).length,
        moduleCount: model.moduleCount,
        groups: model.groups.map((group) => ({
            moduleName: group.moduleName,
            moduleIcon: group.moduleIcon,
            moduleTypeLabel: group.moduleTypeLabel,
            total: group.total,
        })),
        rows,
        visibleSeverities: analysisSettings.visibleSeverities,
        untrackedRules: analysisSettings.untrackedRules,
        analysisSettingsKey: projectAnalysisSettingsKey(analysisSettings),
        rulesSourceIsProject: analysisSettings.untrackedRulesSource === 'project',
        projectUntrackedRules: [...analysisSettings.projectUntrackedRules]
            .sort((left, right) => left.localeCompare(right))
            .map((code) => ({ code, title: diagnosticMetadataForCode(code)?.title ?? code })),
    };
}

export function renderProjectAnalysisResultsHtml(
    model: ProjectAnalysisResultsModel,
    analysisSettings: EffectiveProjectAnalysisSettings,
    runState: ProjectAnalysisRunState = {},
): string {
    const clientModel = buildProjectAnalysisClientModel(model, analysisSettings, runState);
    const modelJson = scriptJson(clientModel);
    const rowsHtml = clientModel.rows.length === 0
        ? `<div class="empty">${escapeHtml(uiT('ui.webviews.projectAnalysis.noFindings'))}</div>`
        : clientModel.rows.map((row) => `
            <button
                class="problemRow severity-${escapeAttr(row.severity)}"
                type="button"
                data-open-index="${row.index}"
                data-suppressed="${row.suppressed ? 'yes' : 'no'}"
                data-status="${row.statusKey}"
                data-module="${escapeAttr(row.moduleName)}"
                data-module-type="${escapeAttr(row.moduleType)}"
                data-module-order="${row.moduleOrder}"
                data-severity="${escapeAttr(row.severity)}"
                data-compile="${row.vbeCompileEquivalent ? 'yes' : 'no'}"
                data-line="${row.line}"
                data-column="${row.column}"
                data-end-column="${row.endColumn}"
                data-rule="${escapeAttr(row.rule)}"
                data-rule-code="${escapeAttr(row.ruleCode)}"
                data-message="${escapeAttr(row.message)}"
                data-evidence="${escapeAttr(row.evidence)}"
                data-evidence-label="${escapeAttr(row.evidenceLabel)}"
                data-quick-fixes="${escapeAttr(JSON.stringify(row.quickFixTitles))}"
                data-suppression-scopes="${escapeAttr(JSON.stringify(row.suppressionScopes))}"
                data-tracked="${row.tracked ? 'yes' : 'no'}"
                data-tracking-source="${escapeAttr(row.trackingSource)}"
            >
                <span class="cell severity">${escapeHtml(row.severityLabel)}</span>
                <span class="cell status">${escapeHtml(row.statusLabel)}</span>
                <span class="cell location">${escapeHtml(row.location)}</span>
                <span class="cell code">${escapeHtml(row.rule)}</span>
                <span class="cell kind">${escapeHtml(row.evidenceLabel)}</span>
                <span class="cell message">${escapeHtml(row.message)}</span>
            </button>
        `).join('');
    const moduleButtons = [
        `<button class="moduleFilter" data-sf="${sf('xlide-btn')}" type="button" data-module-filter="all" aria-pressed="true">${escapeHtml(uiT('ui.webviews.projectAnalysis.allModules'))} <span>${clientModel.totalProblems}</span></button>`,
        ...clientModel.groups.map((group) => `
                <button class="moduleFilter" data-sf="${sf('xlide-btn')}" type="button" data-module-filter="${escapeAttr(group.moduleName)}" aria-pressed="false">
                    <span class="moduleIdentity">
                        <span class="moduleIcon" title="${escapeAttr(group.moduleTypeLabel)}">${escapeHtml(group.moduleIcon)}</span>
                        <span class="moduleName">${escapeHtml(group.moduleName)}</span>
                    </span>
                    <span>${group.total}</span>
                </button>
            `),
    ].join('');
    const filterButtons = ANALYSIS_SEVERITIES.map((severity) => {
        const active = clientModel.visibleSeverities.includes(severity);
        return `<button class="filterButton" data-sf="${sf('xlide-btn')}" type="button" data-severity-toggle="${severity}" aria-pressed="${active ? 'true' : 'false'}">${severityFilterLabel(severity)}</button>`;
    }).join('');
    const projectUntrackedRulesHtml = projectUntrackedRulesSettingsHtml(clientModel.projectUntrackedRules);
    const rulesSourceIsProject = clientModel.rulesSourceIsProject;
    const summaryStatsHtml = [
        statHtml(String(clientModel.errorCount), uiT('ui.webviews.projectAnalysis.stat.errors')),
        statHtml(String(clientModel.warningCount), uiT('ui.webviews.projectAnalysis.stat.warnings')),
        statHtml(String(clientModel.informationCount), uiT('ui.webviews.projectAnalysis.stat.information')),
        statHtml(String(clientModel.suppressedCount), uiT('ui.webviews.projectAnalysis.stat.suppressed')),
        statHtml(String(clientModel.untrackedCount), uiT('ui.webviews.projectAnalysis.stat.untracked')),
        statHtml(String(clientModel.moduleCount), uiT('ui.webviews.projectAnalysis.stat.modules')),
    ].join('');

    return renderStarfallWebviewHtml({
        htmlAssetPath: 'assets/webview/projectAnalysis.html',
        title: uiT('ui.webviews.projectAnalysis.title'),
        jsAssetPath: 'assets/webview/projectAnalysis.js',
        substitutions: {
            runAnalysisDisabled: clientModel.canRunAnalysis ? '' : 'disabled',
            rulesResetDisabled: rulesSourceIsProject ? '' : 'disabled',
        },
        slots: {
            projectName: escapeHtml(model.projectName),
            lastAnalyzedAt: escapeAttr(clientModel.lastAnalyzedAt ?? ''),
            lastAnalysisLabel: escapeHtml(clientModel.lastAnalyzedAt
                ? new Date(clientModel.lastAnalyzedAt).toLocaleString(
                    hasActiveUiMessages() ? clientModel.activeLanguage : undefined,
                )
                : uiT('ui.webviews.projectAnalysis.unavailable')),
            summaryStats: summaryStatsHtml,
            moduleButtons,
            filterButtons,
            sortHeaders: [
                sortHeaderHtml('severity', uiT('ui.webviews.projectAnalysis.col.severity')),
                sortHeaderHtml('status', uiT('ui.webviews.projectAnalysis.col.status')),
                sortHeaderHtml('location', uiT('ui.webviews.projectAnalysis.col.location')),
                sortHeaderHtml('rule', uiT('ui.webviews.projectAnalysis.col.rule')),
                sortHeaderHtml('evidence', uiT('ui.webviews.projectAnalysis.col.evidence')),
                sortHeaderHtml('message', uiT('ui.webviews.projectAnalysis.col.message')),
            ].join(''),
            rows: rowsHtml,
            rulesSourceLabel: escapeHtml(rulesSourceIsProject
                ? uiT('ui.webviews.projectAnalysis.rulesSource.file')
                : uiT('ui.webviews.projectAnalysis.rulesSource.none')),
            projectUntrackedRules: projectUntrackedRulesHtml,
            modelJson,
            i18nJson: projectAnalysisI18nJson(),
        },
        transformLocalizedHtml: localizeProjectAnalysisStaticHtml,
    });
}

function projectAnalysisI18nJson(): string {
    return scriptJson({
        runningAnalysis: uiT('ui.webviews.projectAnalysis.runningAnalysis'),
        runAnalysis: uiT('ui.webviews.projectAnalysis.runAnalysis'),
        unavailable: uiT('ui.webviews.projectAnalysis.unavailable'),
        statErrors: uiT('ui.webviews.projectAnalysis.stat.errors'),
        statWarnings: uiT('ui.webviews.projectAnalysis.stat.warnings'),
        statInformation: uiT('ui.webviews.projectAnalysis.stat.information'),
        statSuppressed: uiT('ui.webviews.projectAnalysis.stat.suppressed'),
        statUntracked: uiT('ui.webviews.projectAnalysis.stat.untracked'),
        statModules: uiT('ui.webviews.projectAnalysis.stat.modules'),
        allModules: uiT('ui.webviews.projectAnalysis.allModules'),
        noFindings: uiT('ui.webviews.projectAnalysis.noFindings'),
        sourceWord: uiT('ui.webviews.projectAnalysis.sourceWord'),
        rulesSourceFile: uiT('ui.webviews.projectAnalysis.rulesSource.file'),
        rulesSourceNone: uiT('ui.webviews.projectAnalysis.rulesSource.none'),
        noUntrackedRules: uiT('ui.webviews.projectAnalysis.noUntrackedRules'),
        settingsColRule: uiT('ui.webviews.projectAnalysis.settingsCol.rule'),
        settingsColTitle: uiT('ui.webviews.projectAnalysis.settingsCol.title'),
        settingsColAction: uiT('ui.webviews.projectAnalysis.settingsCol.action'),
        track: uiT('ui.webviews.projectAnalysis.track'),
        noFilteredFindings: uiT('ui.webviews.projectAnalysis.noFilteredFindings'),
        untrackInProject: uiT('ui.webviews.projectAnalysis.untrackInProject'),
        trackInProject: uiT('ui.webviews.projectAnalysis.trackInProject'),
        untrackGlobally: uiT('ui.webviews.projectAnalysis.untrackGlobally'),
        trackGlobally: uiT('ui.webviews.projectAnalysis.trackGlobally'),
        toastCopied: uiT('ui.webviews.projectAnalysis.toast.copied'),
        toastExported: uiT('ui.webviews.projectAnalysis.toast.exported'),
        toastSuppressed: uiT('ui.webviews.projectAnalysis.toast.suppressed'),
        toastQuickFixed: uiT('ui.webviews.projectAnalysis.toast.quickFixed'),
        toastQuickFixUnavailable: uiT('ui.webviews.projectAnalysis.toast.quickFixUnavailable'),
        toastRuleTrackingUpdated: uiT('ui.webviews.projectAnalysis.toast.ruleTrackingUpdated'),
        toastTrackedGlobally: uiT('ui.webviews.projectAnalysis.toast.trackedGlobally'),
        toastTrackedInFile: uiT('ui.webviews.projectAnalysis.toast.trackedInFile'),
        toastUntrackedGlobally: uiT('ui.webviews.projectAnalysis.toast.untrackedGlobally'),
        toastUntrackedInFile: uiT('ui.webviews.projectAnalysis.toast.untrackedInFile'),
        toastActionFailed: uiT('ui.webviews.projectAnalysis.toast.actionFailed'),
        sortBy: uiT('ui.webviews.projectAnalysis.sortBy'),
        sortedAscendingTitle: uiT('ui.webviews.projectAnalysis.sortedAscendingTitle'),
        sortedDescendingTitle: uiT('ui.webviews.projectAnalysis.sortedDescendingTitle'),
        visibleCountShown: uiT('ui.webviews.projectAnalysis.visibleCountShown'),
        visibleCountShownWithHidden: uiT('ui.webviews.projectAnalysis.visibleCountShownWithHidden'),
    });
}

function localizeProjectAnalysisStaticHtml(html: string): string {
    const htmlReplacements: ReadonlyArray<readonly [string, string]> = [
        ['<h1>XLIDE Analysis Results</h1>', `<h1>${escapeHtml(uiT('ui.webviews.projectAnalysis.title'))}</h1>`],
        ['Last analysis: <time', `${escapeHtml(uiT('ui.webviews.projectAnalysis.lastAnalysisPrefix'))} <time`],
        ['>Run Analysis</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.runAnalysis'))}</button>`],
        ['>Analysis Settings</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.analysisSettings'))}</button>`],
        ['>Copy Report</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.copyReport'))}</button>`],
        ['>Copy JSON</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.copyJson'))}</button>`],
        ['>Export Report</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.exportReport'))}</button>`],
        ['>Export JSON</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.exportJson'))}</button>`],
        ['aria-label="Analysis summary"', `aria-label="${escapeAttr(uiT('ui.webviews.projectAnalysis.summaryAria'))}"`],
        ['<h2>Modules</h2>', `<h2>${escapeHtml(uiT('ui.webviews.projectAnalysis.stat.modules'))}</h2>`],
        ['aria-label="Filters"', `aria-label="${escapeAttr(uiT('ui.webviews.projectAnalysis.filtersAria'))}"`],
        ['>Show Non-Tracked / Suppressed</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.showHidden'))}</button>`],
        ['aria-label="Analysis findings"', `aria-label="${escapeAttr(uiT('ui.webviews.projectAnalysis.findingsAria'))}"`],
        ['>Ask Copilot</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.askCopilot'))}</button>`],
        ['<span>Quick Fix</span>', `<span>${escapeHtml(uiT('ui.webviews.projectAnalysis.quickFix'))}</span>`],
        ['>Ignore Block</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.ignoreBlock'))}</button>`],
        ['>Ignore Sub/Function</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.ignoreMember'))}</button>`],
        ['>Ignore Module</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.ignoreModule'))}</button>`],
        ['>Untrack In Project</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.untrackInProject'))}</button>`],
        ['>Untrack Globally</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.untrackGlobally'))}</button>`],
        ['<h2 id="analysisSettingsTitle">Analysis Settings</h2>', `<h2 id="analysisSettingsTitle">${escapeHtml(uiT('ui.webviews.projectAnalysis.analysisSettings'))}</h2>`],
        ['>Close</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.close'))}</button>`],
        ['<h3>Project Untracked Rules</h3>', `<h3>${escapeHtml(uiT('ui.webviews.projectAnalysis.projectUntrackedRulesHeading'))}</h3>`],
        ['<div class="settingsSource">Source: ', `<div class="settingsSource">${escapeHtml(uiT('ui.webviews.projectAnalysis.sourceWord'))}: `],
        ['>Track All</button>', `>${escapeHtml(uiT('ui.webviews.projectAnalysis.trackAll'))}</button>`],
    ];
    let out = html;
    for (const [target, replacement] of htmlReplacements) {
        out = out.replace(target, () => replacement);
    }
    return out;
}


function renderProjectAnalysisErrorHtml(
    projectName: string,
    error: string,
): string {
    return renderWebviewErrorPageHtml({
        title: uiT('ui.webviews.projectAnalysis.errorPage.title'),
        heading: uiT('ui.webviews.projectAnalysis.errorPage.heading'),
        subtitle: projectName,
        error,
        help: uiT('ui.webviews.projectAnalysis.errorPage.help'),
    });
}

function sortHeaderHtml(key: string, label: string): string {
    return `<button
        class="cell"
        data-sf="${sf('xlide-sort-header')}"
        type="button"
        role="columnheader"
        data-sort="${escapeAttr(key)}"
        data-sort-label="${escapeAttr(label)}"
        aria-sort="none"
        title="${escapeAttr(uiT('ui.webviews.projectAnalysis.sortBy', { label }))}"
    ><span class="sortHeaderText">${escapeHtml(label)}</span><span class="sortIndicator" aria-hidden="true"></span></button>`;
}

function problemFromOpenMessage(message: ProjectAnalysisMessage): ProjectAnalysisProblem | undefined {
    const moduleName = typeof message.moduleName === 'string' && message.moduleName.trim()
        ? message.moduleName
        : undefined;
    const line = positiveIntegerFromUnknown(message.line);
    const column = positiveIntegerFromUnknown(message.column);
    const rawEndColumn = positiveIntegerFromUnknown(message.endColumn);
    if (!moduleName || line === undefined || column === undefined) {
        return undefined;
    }
    return {
        moduleName,
        moduleType: typeof message.moduleType === 'string' && message.moduleType.trim()
            ? message.moduleType
            : 'standard',
        line,
        column,
        endColumn: Math.max(column + 1, rawEndColumn ?? column + 1),
        severity: analysisProblemSeverityFromUnknown(message.severity),
        code: typeof message.code === 'string' ? message.code : undefined,
        message: typeof message.message === 'string' ? message.message : '',
        suppressionScopes: [],
    };
}

function sameProblemLocation(left: ProjectAnalysisProblem, right: ProjectAnalysisProblem): boolean {
    return left.moduleName.toLowerCase() === right.moduleName.toLowerCase() &&
        left.line === right.line &&
        left.column === right.column &&
        // Include the rule code: distinct findings can share an exact line:column,
        // so a mutating action (suppress/quick-fix) must not act on a co-located
        // finding with a different code after a background refresh shifts indices.
        (left.code ?? '').trim().toLowerCase() === (right.code ?? '').trim().toLowerCase();
}

function positiveIntegerFromUnknown(value: unknown): number | undefined {
    return Number.isInteger(value) && Number(value) > 0 ? Number(value) : undefined;
}

function analysisProblemSeverityFromUnknown(value: unknown): ProjectAnalysisProblem['severity'] {
    return value === 'error' || value === 'warning' || value === 'information'
        ? value
        : 'information';
}

function projectAnalysisSettingsKey(settings: EffectiveProjectAnalysisSettings): string {
    return JSON.stringify({
        visibleSeverities: [...settings.visibleSeverities],
        visibleSeveritiesSource: settings.visibleSeveritiesSource,
        untrackedRules: [...settings.untrackedRules].sort((left, right) => left.localeCompare(right)),
        untrackedRulesSource: settings.untrackedRulesSource,
        ruleSeverityOverrides: Object.entries(settings.ruleSeverityOverrides)
            .sort(([left], [right]) => left.localeCompare(right)),
        ruleSeverityOverridesSource: settings.ruleSeverityOverridesSource,
    });
}

function analysisRuleTrackingSourceForRow(
    tracked: boolean,
    code: string | undefined,
    projectUntrackedRules: readonly string[],
): 'tracked' | 'project' | 'global' {
    if (tracked) {
        return 'tracked';
    }
    const normalizedCode = typeof code === 'string' ? code.trim().toLowerCase() : '';
    if (normalizedCode && projectUntrackedRules.includes(normalizedCode)) {
        return 'project';
    }
    return 'global';
}

function analysisRuleTrackingStatusLabel(source: 'tracked' | 'project' | 'global'): string {
    switch (source) {
        case 'tracked':
            return uiT('ui.webviews.projectAnalysis.status.tracked');
        case 'project':
            return uiT('ui.webviews.projectAnalysis.status.untrackedInFile');
        case 'global':
            return uiT('ui.webviews.projectAnalysis.status.untrackedGlobally');
    }
}

function projectUntrackedRulesSettingsHtml(
    projectUntrackedRules: ReadonlyArray<{ code: string; title: string }>,
): string {
    if (projectUntrackedRules.length === 0) {
        return `<div class="settingsEmpty">${escapeHtml(uiT('ui.webviews.projectAnalysis.noUntrackedRules'))}</div>`;
    }
    return `
        <table class="settingsTable">
            <thead>
                <tr>
                    <th class="settingsTableCode" scope="col">${escapeHtml(uiT('ui.webviews.projectAnalysis.settingsCol.rule'))}</th>
                    <th scope="col">${escapeHtml(uiT('ui.webviews.projectAnalysis.settingsCol.title'))}</th>
                    <th class="settingsTableAction" scope="col">${escapeHtml(uiT('ui.webviews.projectAnalysis.settingsCol.action'))}</th>
                </tr>
            </thead>
            <tbody>
                ${projectUntrackedRules.map((rule) => `
                        <tr>
                            <td class="settingsTableCode">${escapeHtml(rule.code)}</td>
                            <td>${escapeHtml(rule.title)}</td>
                            <td class="settingsTableAction">
                                <button data-sf="${sf('xlide-btn', 'secondary', 'compact')}" type="button" data-settings-track-rule-code="${escapeAttr(rule.code)}">${escapeHtml(uiT('ui.webviews.projectAnalysis.track'))}</button>
                            </td>
                        </tr>
                    `).join('')}
            </tbody>
        </table>
    `;
}

function severityFilterLabel(severity: AnalysisSeverityFilter): string {
    switch (severity) {
        case 'error':
            return escapeHtml(uiT('ui.webviews.projectAnalysis.stat.errors'));
        case 'warning':
            return escapeHtml(uiT('ui.webviews.projectAnalysis.stat.warnings'));
        case 'information':
            return escapeHtml(uiT('ui.webviews.projectAnalysis.stat.information'));
    }
}

function severityOptionLabel(severity: ProjectAnalysisResultRow['severity']): string {
    switch (severity) {
        case 'error':
            return uiT('ui.webviews.globalSettings.option.error');
        case 'warning':
            return uiT('ui.webviews.globalSettings.option.warning');
        case 'information':
            return uiT('ui.webviews.globalSettings.option.information');
        default:
            return String(severity);
    }
}

function evidenceKindLabel(kind: string): string {
    switch (kind) {
        case 'compile-error':
            return uiT('ui.webviews.projectAnalysis.evidence.compileError');
        case 'deterministic-runtime-error':
            return uiT('ui.webviews.projectAnalysis.evidence.deterministicRuntimeError');
        case 'runtime-risk':
            return uiT('ui.webviews.projectAnalysis.evidence.runtimeRisk');
        case 'style-policy':
            return uiT('ui.webviews.projectAnalysis.evidence.stylePolicy');
        case 'compile':
            return uiT('ui.webviews.projectAnalysis.evidence.compile');
        case 'runtime':
            return uiT('ui.webviews.projectAnalysis.evidence.runtime');
        case 'analysis':
            return uiT('ui.webviews.projectAnalysis.evidence.analysis');
        case 'structural':
            return uiT('ui.webviews.projectAnalysis.evidence.structural');
        case 'unknown':
            return uiT('ui.webviews.projectAnalysis.evidence.unknown');
        default:
            return kind;
    }
}


