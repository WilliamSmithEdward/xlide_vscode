import * as vscode from 'vscode';
import {
    formatComplexityReport,
    type MissingOptionExplicitModule,
    type ProcedureComplexity,
} from './vbaProjectComplexity';
import { escapeAttr, escapeHtml, scriptJson } from './webview/html';
import { sf, sfSlot } from './webview/sf';
import {
    bindWebviewLanguageRefresh,
    bridgeWebviewMessages,
    createWebviewPanelRegistry,
    createXlideWebviewPanel,
    pickPanelEntryForRetarget,
    registerOwnedPanel,
    safePostWebviewMessage,
} from './webview/panelRegistry';
import { renderStarfallWebviewHtml } from './webview/templates';
import { disposeAll } from './util/disposables';
import {
    getActiveUiLanguage,
    getCanonicalUiMessages,
    registerCanonicalUiMessages,
    uiT,
} from './uiI18n';
import './uiI18nWebviewsCatalog';

export const PROJECT_HEALTH_CANONICAL_MESSAGES: Readonly<Record<string, string>> = {
    'ui.webviews.projectHealth.panelTitle': 'XLIDE Project Health: {projectName}',
    'ui.webviews.projectHealth.title': 'XLIDE Project Health & Complexity',
    'ui.webviews.projectHealth.refresh': 'Refresh',
    'ui.webviews.projectHealth.refreshing': 'Refreshing...',
    'ui.webviews.projectHealth.copyMarkdown': 'Copy Markdown',
    'ui.webviews.projectHealth.copyCsv': 'Copy CSV',
    'ui.webviews.projectHealth.summaryAria': 'Project health summary',
    'ui.webviews.projectHealth.stat.procedures': 'Procedures',
    'ui.webviews.projectHealth.stat.highRisk': 'High Risk',
    'ui.webviews.projectHealth.stat.warnings': 'Warnings',
    'ui.webviews.projectHealth.stat.missingOptionExplicit': 'Missing Option Explicit',
    'ui.webviews.projectHealth.stat.averageComplexity': 'Avg Complexity',
    'ui.webviews.projectHealth.missingBanner.aria': 'Modules missing Option Explicit',
    'ui.webviews.projectHealth.missingBanner.title': 'Missing Option Explicit ({count})',
    'ui.webviews.projectHealth.missingBanner.description':
        'These modules contain code without Option Explicit. Click a module badge to inspect it, or add Option Explicit to all affected modules.',
    'ui.webviews.projectHealth.missingBanner.fixButton': 'Fix Missing Option Explicit',
    'ui.webviews.projectHealth.missingBanner.fixing': 'Fixing...',
    'ui.webviews.projectHealth.missingBanner.openModuleTitle': 'Open {module} at line 1',
    'ui.webviews.projectHealth.toolbar.ratingFiltersAria': 'Filter by risk rating',
    'ui.webviews.projectHealth.filter.all': 'All',
    'ui.webviews.projectHealth.filter.high': 'High',
    'ui.webviews.projectHealth.filter.warn': 'Warning',
    'ui.webviews.projectHealth.filter.ok': 'OK',
    'ui.webviews.projectHealth.toolbar.moduleFilterAria': 'Filter by module',
    'ui.webviews.projectHealth.toolbar.allModules': 'All modules',
    'ui.webviews.projectHealth.toolbar.searchAria': 'Search modules or procedures',
    'ui.webviews.projectHealth.toolbar.searchPlaceholder': 'Filter by module or procedure...',
    'ui.webviews.projectHealth.visibleCount': '{shown} of {total} shown',
    'ui.webviews.projectHealth.tableAria': 'Procedure complexity table',
    'ui.webviews.projectHealth.col.module': 'Module',
    'ui.webviews.projectHealth.col.procedure': 'Procedure',
    'ui.webviews.projectHealth.col.line': 'Line',
    'ui.webviews.projectHealth.col.complexity': 'Complexity',
    'ui.webviews.projectHealth.col.maxNesting': 'Max Nesting',
    'ui.webviews.projectHealth.col.loc': 'LOC',
    'ui.webviews.projectHealth.col.params': 'Params',
    'ui.webviews.projectHealth.col.rating': 'Rating',
    'ui.webviews.projectHealth.rating.high': 'High',
    'ui.webviews.projectHealth.rating.warn': 'Warning',
    'ui.webviews.projectHealth.rating.ok': 'OK',
    'ui.webviews.projectHealth.sortBy': 'Sort by {label}',
    'ui.webviews.projectHealth.sortAscTitle': 'Sorted ascending by {label}. Click to sort descending.',
    'ui.webviews.projectHealth.sortDescTitle': 'Sorted descending by {label}. Click to sort ascending.',
    'ui.webviews.projectHealth.emptyNoProcedures': 'No VBA procedures found in this project.',
    'ui.webviews.projectHealth.emptyFiltered': 'No procedures match the current filters.',
    'ui.webviews.projectHealth.toast.copiedMarkdown': 'Copied Markdown complexity report to clipboard.',
    'ui.webviews.projectHealth.toast.copiedCsv': 'Copied CSV complexity report to clipboard.',
    'ui.webviews.projectHealth.toast.refreshed': 'Project health metrics refreshed.',
    'ui.webviews.projectHealth.toast.fixSucceeded': 'Added Option Explicit to {fixed} module(s).',
    'ui.webviews.projectHealth.toast.fixPartial': 'Added Option Explicit to {fixed} module(s); {failed} failed.',
    'ui.webviews.projectHealth.toast.fixFailed': 'Could not add Option Explicit to {failed} module(s).',
    'ui.webviews.projectHealth.toast.noMissingOptionExplicit': 'All modules already have Option Explicit.',
    'ui.webviews.projectHealth.toast.navigationUnavailable': 'Navigation to this procedure is unavailable.',
    'ui.webviews.projectHealth.toast.fixUnavailable': 'Automatic Option Explicit fix is unavailable.',
    'ui.webviews.projectHealth.toast.refreshUnavailable': 'Project health refresh is unavailable.',
    'ui.webviews.projectHealth.toast.actionFailed': 'XLIDE project health action failed.',
};

// Register canonical fallbacks only for keys not already loaded from uiI18nWebviewsCatalog.
const existingCanonicalMessages = getCanonicalUiMessages();
const missingCanonicalMessages: Record<string, string> = {};
for (const [key, value] of Object.entries(PROJECT_HEALTH_CANONICAL_MESSAGES)) {
    if (!(key in existingCanonicalMessages)) {
        missingCanonicalMessages[key] = value;
    }
}
if (Object.keys(missingCanonicalMessages).length > 0) {
    registerCanonicalUiMessages(missingCanonicalMessages);
}

export interface ProjectHealthInspectorData {
    filePath: string;
    projectName: string;
    procedures: readonly ProcedureComplexity[];
    missingOptionExplicit: readonly MissingOptionExplicitModule[];
}

export interface ProjectHealthInspectorOptions {
    onOpenProcedure?: (moduleName: string, line: number) => Promise<void>;
    onFixOptionExplicit?: (moduleNames: string[]) => Promise<{ fixed: number; failed: number }>;
    onRefresh?: () => Promise<{
        procedures: readonly ProcedureComplexity[];
        missingOptionExplicit: readonly MissingOptionExplicitModule[];
    }>;
}

export interface ProjectHealthRenderOptions {
    canRefresh?: boolean;
    canFixOptionExplicit?: boolean;
}

export interface ProjectHealthStats {
    procedureCount: number;
    highRiskCount: number;
    warningCount: number;
    okCount: number;
    missingOptionExplicitCount: number;
    averageComplexity: number;
    averageComplexityLabel: string;
}

interface ProjectHealthClientModel {
    activeLanguage: string;
    projectName: string;
    canRefresh: boolean;
    canFixOptionExplicit: boolean;
    stats: ProjectHealthStats;
    modules: string[];
    missingOptionExplicit: Array<{ module: string }>;
    procedures: Array<{
        module: string;
        procedure: string;
        line: number;
        complexity: number;
        maxNesting: number;
        loc: number;
        params: number;
        rating: ProcedureComplexity['rating'];
    }>;
}

interface ProjectHealthMessage {
    type?: string;
    moduleName?: string;
    line?: number;
    moduleNames?: unknown;
    format?: string;
}

interface OpenProjectHealthPanelEntry {
    panel: vscode.WebviewPanel;
    options: ProjectHealthInspectorOptions;
    getFilePath: () => string;
    setData: (data: ProjectHealthInspectorData) => void;
    postModel: () => Promise<void>;
}

const openProjectHealthPanels = createWebviewPanelRegistry<OpenProjectHealthPanelEntry>();

export function hasOpenProjectHealthPanels(): boolean {
    return openProjectHealthPanels.size() > 0;
}

export async function retargetOpenProjectHealth(
    data: ProjectHealthInspectorData,
    options?: ProjectHealthInspectorOptions,
): Promise<boolean> {
    const target = pickPanelEntryForRetarget(openProjectHealthPanels, data.filePath);
    if (!target) {
        return false;
    }
    const previousFilePath = target.getFilePath();
    if (options) {
        target.options = options;
    }
    target.setData(data);
    openProjectHealthPanels.rekey(previousFilePath, data.filePath, target);
    await target.postModel();
    return true;
}

export function computeProjectHealthStats(
    data: Pick<ProjectHealthInspectorData, 'procedures' | 'missingOptionExplicit'>,
): ProjectHealthStats {
    const procedureCount = data.procedures.length;
    let highRiskCount = 0;
    let warningCount = 0;
    let okCount = 0;
    let totalComplexity = 0;

    for (const proc of data.procedures) {
        totalComplexity += proc.complexity;
        if (proc.rating === 'high') {
            highRiskCount += 1;
        } else if (proc.rating === 'warn') {
            warningCount += 1;
        } else {
            okCount += 1;
        }
    }

    const averageComplexity =
        procedureCount === 0 ? 0 : Math.round((totalComplexity / procedureCount) * 10) / 10;
    const averageComplexityLabel =
        procedureCount === 0 ? '0.0' : (totalComplexity / procedureCount).toFixed(1);

    return {
        procedureCount,
        highRiskCount,
        warningCount,
        okCount,
        missingOptionExplicitCount: data.missingOptionExplicit.length,
        averageComplexity,
        averageComplexityLabel,
    };
}

function compareNames(left: string, right: string): number {
    return left.localeCompare(right, 'en', { sensitivity: 'base' }) || left.localeCompare(right, 'en');
}

function buildProjectHealthClientModel(
    data: ProjectHealthInspectorData,
    options: ProjectHealthRenderOptions = {},
): ProjectHealthClientModel {
    const stats = computeProjectHealthStats(data);
    const moduleSet = new Set<string>();
    for (const proc of data.procedures) {
        moduleSet.add(proc.module);
    }
    const modules = [...moduleSet].sort(compareNames);

    return {
        activeLanguage: getActiveUiLanguage(),
        projectName: data.projectName,
        canRefresh: options.canRefresh !== false,
        canFixOptionExplicit: options.canFixOptionExplicit !== false,
        stats,
        modules,
        missingOptionExplicit: data.missingOptionExplicit.map((m) => ({ module: m.module })),
        procedures: data.procedures.map((proc) => ({
            module: proc.module,
            procedure: proc.procedure,
            line: proc.line,
            complexity: proc.complexity,
            maxNesting: proc.maxNesting,
            loc: proc.loc,
            params: proc.params,
            rating: proc.rating,
        })),
    };
}

function projectHealthI18nJson(): string {
    return scriptJson({
        refresh: uiT('ui.webviews.projectHealth.refresh'),
        refreshing: uiT('ui.webviews.projectHealth.refreshing'),
        statProcedures: uiT('ui.webviews.projectHealth.stat.procedures'),
        statHighRisk: uiT('ui.webviews.projectHealth.stat.highRisk'),
        statWarnings: uiT('ui.webviews.projectHealth.stat.warnings'),
        statMissingOptionExplicit: uiT('ui.webviews.projectHealth.stat.missingOptionExplicit'),
        statAverageComplexity: uiT('ui.webviews.projectHealth.stat.averageComplexity'),
        missingBannerTitle: uiT('ui.webviews.projectHealth.missingBanner.title'),
        fixButton: uiT('ui.webviews.projectHealth.missingBanner.fixButton'),
        fixing: uiT('ui.webviews.projectHealth.missingBanner.fixing'),
        openModuleTitle: uiT('ui.webviews.projectHealth.missingBanner.openModuleTitle'),
        filterAll: uiT('ui.webviews.projectHealth.filter.all'),
        filterHigh: uiT('ui.webviews.projectHealth.filter.high'),
        filterWarn: uiT('ui.webviews.projectHealth.filter.warn'),
        filterOk: uiT('ui.webviews.projectHealth.filter.ok'),
        allModules: uiT('ui.webviews.projectHealth.toolbar.allModules'),
        visibleCount: uiT('ui.webviews.projectHealth.visibleCount'),
        ratingHigh: uiT('ui.webviews.projectHealth.rating.high'),
        ratingWarn: uiT('ui.webviews.projectHealth.rating.warn'),
        ratingOk: uiT('ui.webviews.projectHealth.rating.ok'),
        sortBy: uiT('ui.webviews.projectHealth.sortBy'),
        sortAscTitle: uiT('ui.webviews.projectHealth.sortAscTitle'),
        sortDescTitle: uiT('ui.webviews.projectHealth.sortDescTitle'),
        emptyNoProcedures: uiT('ui.webviews.projectHealth.emptyNoProcedures'),
        emptyFiltered: uiT('ui.webviews.projectHealth.emptyFiltered'),
        toastActionFailed: uiT('ui.webviews.projectHealth.toast.actionFailed'),
    });
}

function ratingLabel(rating: ProcedureComplexity['rating']): string {
    if (rating === 'high') {
        return uiT('ui.webviews.projectHealth.rating.high');
    }
    if (rating === 'warn') {
        return uiT('ui.webviews.projectHealth.rating.warn');
    }
    return uiT('ui.webviews.projectHealth.rating.ok');
}

function healthStatHtml(value: string | number, label: string, variant?: 'danger' | 'warn'): string {
    const statSf = variant ? sf('xlide-stat', variant) : sf('xlide-stat');
    return `<div class="stat" data-sf="${statSf}"><strong data-sf="${sfSlot<'xlide-stat'>('@value')}">${escapeHtml(String(value))}</strong><span data-sf="${sfSlot<'xlide-stat'>('@label')}">${escapeHtml(label)}</span></div>`;
}

function ratingBadgeTone(rating: ProcedureComplexity['rating']): 'error' | 'warn' | 'success' {
    if (rating === 'high') {
        return 'error';
    }
    if (rating === 'warn') {
        return 'warn';
    }
    return 'success';
}

function sortHeaderHtml(
    key: string,
    label: string,
    options: { numeric?: boolean; defaultSort?: 'ascending' | 'descending' | 'none' } = {},
): string {
    const ariaSort = options.defaultSort ?? 'none';
    const headerSf = options.numeric ? sf('xlide-sort-header', 'numeric') : sf('xlide-sort-header');
    const title =
        ariaSort === 'descending'
            ? uiT('ui.webviews.projectHealth.sortDescTitle', { label })
            : ariaSort === 'ascending'
              ? uiT('ui.webviews.projectHealth.sortAscTitle', { label })
              : uiT('ui.webviews.projectHealth.sortBy', { label });
    return `<button class="cell" data-sf="${headerSf}" type="button" role="columnheader" data-sort="${escapeAttr(key)}" data-sort-label="${escapeAttr(label)}" aria-sort="${ariaSort}" title="${escapeAttr(title)}"><span class="sortHeaderText">${escapeHtml(label)}</span><span class="sortIndicator" aria-hidden="true"></span></button>`;
}

export function renderProjectHealthHtml(
    data: ProjectHealthInspectorData,
    options: ProjectHealthRenderOptions = {},
): string {
    const clientModel = buildProjectHealthClientModel(data, options);
    const { stats } = clientModel;

    const summaryStats = [
        healthStatHtml(stats.procedureCount, uiT('ui.webviews.projectHealth.stat.procedures')),
        healthStatHtml(
            stats.highRiskCount,
            uiT('ui.webviews.projectHealth.stat.highRisk'),
            stats.highRiskCount > 0 ? 'danger' : undefined,
        ),
        healthStatHtml(
            stats.warningCount,
            uiT('ui.webviews.projectHealth.stat.warnings'),
            stats.warningCount > 0 ? 'warn' : undefined,
        ),
        healthStatHtml(
            stats.missingOptionExplicitCount,
            uiT('ui.webviews.projectHealth.stat.missingOptionExplicit'),
            stats.missingOptionExplicitCount > 0 ? 'warn' : undefined,
        ),
        healthStatHtml(
            stats.averageComplexityLabel,
            uiT('ui.webviews.projectHealth.stat.averageComplexity'),
        ),
    ].join('');

    const missingModulesHtml = clientModel.missingOptionExplicit
        .map(
            (item) =>
                `<button class="moduleBadge" data-sf="${sf('xlide-btn', 'compact')}" type="button" data-open-module="${escapeAttr(item.module)}" data-open-line="1" title="${escapeAttr(uiT('ui.webviews.projectHealth.missingBanner.openModuleTitle', { module: item.module }))}">${escapeHtml(item.module)}</button>`,
        )
        .join('');

    const ratingDefs: ReadonlyArray<readonly [string, string, number]> = [
        ['all', uiT('ui.webviews.projectHealth.filter.all'), stats.procedureCount],
        ['high', uiT('ui.webviews.projectHealth.filter.high'), stats.highRiskCount],
        ['warn', uiT('ui.webviews.projectHealth.filter.warn'), stats.warningCount],
        ['ok', uiT('ui.webviews.projectHealth.filter.ok'), stats.okCount],
    ];
    const ratingFilterButtons = ratingDefs
        .map(([id, label, count]) => {
            const active = id === 'all';
            return `<button data-sf="${sf('xlide-btn', 'pill')}" type="button" data-rating-filter="${id}" aria-pressed="${active ? 'true' : 'false'}"><span>${escapeHtml(label)}</span><span class="filterCount">${count}</span></button>`;
        })
        .join('');

    const moduleFilterOptions = [
        `<option value="all">${escapeHtml(uiT('ui.webviews.projectHealth.toolbar.allModules'))}</option>`,
        ...clientModel.modules.map(
            (modName) => `<option value="${escapeAttr(modName)}">${escapeHtml(modName)}</option>`,
        ),
    ].join('');

    const sortHeaders = [
        sortHeaderHtml('module', uiT('ui.webviews.projectHealth.col.module')),
        sortHeaderHtml('procedure', uiT('ui.webviews.projectHealth.col.procedure')),
        sortHeaderHtml('line', uiT('ui.webviews.projectHealth.col.line'), { numeric: true }),
        sortHeaderHtml('complexity', uiT('ui.webviews.projectHealth.col.complexity'), {
            numeric: true,
            defaultSort: 'descending',
        }),
        sortHeaderHtml('maxNesting', uiT('ui.webviews.projectHealth.col.maxNesting'), { numeric: true }),
        sortHeaderHtml('loc', uiT('ui.webviews.projectHealth.col.loc'), { numeric: true }),
        sortHeaderHtml('params', uiT('ui.webviews.projectHealth.col.params'), { numeric: true }),
        sortHeaderHtml('rating', uiT('ui.webviews.projectHealth.col.rating')),
    ].join('');

    const rows =
        clientModel.procedures.length === 0
            ? `<div class="empty noDataEmpty" data-sf="${sf('xlide-empty')}">${escapeHtml(uiT('ui.webviews.projectHealth.emptyNoProcedures'))}</div>`
            : clientModel.procedures
                  .map(
                      (proc) =>
                          `<button class="procRow" type="button" role="row" data-open-procedure="yes" data-module="${escapeAttr(proc.module)}" data-procedure="${escapeAttr(proc.procedure)}" data-line="${proc.line}" data-complexity="${proc.complexity}" data-max-nesting="${proc.maxNesting}" data-loc="${proc.loc}" data-params="${proc.params}" data-rating="${escapeAttr(proc.rating)}">` +
                          `<span class="cell moduleCell" role="cell">${escapeHtml(proc.module)}</span>` +
                          `<span class="cell procCell" role="cell">${escapeHtml(proc.procedure)}</span>` +
                          `<span class="cell numCell" role="cell">${proc.line}</span>` +
                          `<span class="cell numCell complexityCell" role="cell">${proc.complexity}</span>` +
                          `<span class="cell numCell" role="cell">${proc.maxNesting}</span>` +
                          `<span class="cell numCell" role="cell">${proc.loc}</span>` +
                          `<span class="cell numCell" role="cell">${proc.params}</span>` +
                          `<span class="cell ratingCell" role="cell"><span data-sf="${sf('xlide-badge', 'pill', ratingBadgeTone(proc.rating))}">${escapeHtml(ratingLabel(proc.rating))}</span></span>` +
                          `</button>`,
                  )
                  .join('');

    const hasMissing = clientModel.missingOptionExplicit.length > 0;

    return renderStarfallWebviewHtml({
        htmlAssetPath: 'assets/webview/projectHealth.html',
        title: uiT('ui.webviews.projectHealth.title'),
        jsAssetPath: 'assets/webview/projectHealth.js',
        includeCommonScript: true,
        substitutions: {
            refreshDisabled: clientModel.canRefresh ? '' : 'disabled',
            missingBannerHidden: hasMissing ? '' : 'hidden',
            fixOptionExplicitDisabled: clientModel.canFixOptionExplicit && hasMissing ? '' : 'disabled',
        },
        slots: {
            headingTitle: escapeHtml(uiT('ui.webviews.projectHealth.title')),
            projectName: escapeHtml(clientModel.projectName),
            refreshLabel: escapeHtml(uiT('ui.webviews.projectHealth.refresh')),
            copyMarkdownLabel: escapeHtml(uiT('ui.webviews.projectHealth.copyMarkdown')),
            copyCsvLabel: escapeHtml(uiT('ui.webviews.projectHealth.copyCsv')),
            summaryAria: escapeAttr(uiT('ui.webviews.projectHealth.summaryAria')),
            summaryStats,
            missingBannerAria: escapeAttr(uiT('ui.webviews.projectHealth.missingBanner.aria')),
            missingBannerTitle: escapeHtml(
                uiT('ui.webviews.projectHealth.missingBanner.title', {
                    count: stats.missingOptionExplicitCount,
                }),
            ),
            missingBannerDesc: escapeHtml(uiT('ui.webviews.projectHealth.missingBanner.description')),
            fixOptionExplicitLabel: escapeHtml(uiT('ui.webviews.projectHealth.missingBanner.fixButton')),
            missingModulesHtml,
            ratingFiltersAria: escapeAttr(uiT('ui.webviews.projectHealth.toolbar.ratingFiltersAria')),
            ratingFilterButtons,
            moduleFilterAria: escapeAttr(uiT('ui.webviews.projectHealth.toolbar.moduleFilterAria')),
            moduleFilterOptions,
            searchAria: escapeAttr(uiT('ui.webviews.projectHealth.toolbar.searchAria')),
            searchPlaceholder: escapeAttr(uiT('ui.webviews.projectHealth.toolbar.searchPlaceholder')),
            visibleCountLabel: escapeHtml(
                uiT('ui.webviews.projectHealth.visibleCount', {
                    shown: stats.procedureCount,
                    total: stats.procedureCount,
                }),
            ),
            tableAria: escapeAttr(uiT('ui.webviews.projectHealth.tableAria')),
            sortHeaders,
            rows,
            modelJson: scriptJson(clientModel),
            i18nJson: projectHealthI18nJson(),
        },
    });
}

function normalizePositiveLine(value: unknown): number {
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 1) {
        return 1;
    }
    return Math.floor(value);
}

function normalizeRequestedModules(
    requested: unknown,
    fallback: readonly MissingOptionExplicitModule[],
): string[] {
    if (Array.isArray(requested)) {
        const cleaned = requested
            .filter((item): item is string => typeof item === 'string' && item.trim().length > 0)
            .map((item) => item.trim());
        if (cleaned.length > 0) {
            return [...new Set(cleaned)];
        }
    }
    return fallback.map((m) => m.module);
}

export function openProjectHealthInspector(
    context: vscode.ExtensionContext,
    data: ProjectHealthInspectorData,
    options: ProjectHealthInspectorOptions = {},
): vscode.WebviewPanel {
    const existing = openProjectHealthPanels.get(data.filePath);
    if (existing) {
        existing.options = options;
        existing.setData(data);
        existing.panel.reveal(vscode.ViewColumn.Active);
        void existing.postModel();
        return existing.panel;
    }

    let currentData: ProjectHealthInspectorData = {
        filePath: data.filePath,
        projectName: data.projectName,
        procedures: [...data.procedures],
        missingOptionExplicit: [...data.missingOptionExplicit],
    };
    let disposed = false;

    const panel = createXlideWebviewPanel(
        'xlideProjectHealth',
        uiT('ui.webviews.projectHealth.panelTitle', { projectName: currentData.projectName }),
        { retainContextWhenHidden: true },
    );

    const renderOptions = (): ProjectHealthRenderOptions => ({
        canRefresh: Boolean(entry.options.onRefresh),
        canFixOptionExplicit: Boolean(entry.options.onFixOptionExplicit),
    });

    const renderFullHtml = (): void => {
        if (disposed) {
            return;
        }
        panel.title = uiT('ui.webviews.projectHealth.panelTitle', { projectName: currentData.projectName });
        panel.webview.html = renderProjectHealthHtml(currentData, renderOptions());
    };

    const postModel = async (): Promise<void> => {
        if (disposed) {
            return;
        }
        panel.title = uiT('ui.webviews.projectHealth.panelTitle', { projectName: currentData.projectName });
        await safePostWebviewMessage(panel.webview, {
            type: 'model',
            model: buildProjectHealthClientModel(currentData, renderOptions()),
        });
    };

    const setData = (nextData: ProjectHealthInspectorData): void => {
        currentData = {
            filePath: nextData.filePath,
            projectName: nextData.projectName,
            procedures: [...nextData.procedures],
            missingOptionExplicit: [...nextData.missingOptionExplicit],
        };
    };

    const entry: OpenProjectHealthPanelEntry = {
        panel,
        options,
        getFilePath: () => currentData.filePath,
        setData,
        postModel,
    };
    openProjectHealthPanels.set(data.filePath, entry);

    const messageSub = bridgeWebviewMessages<ProjectHealthMessage>(panel.webview, async (message) => {
        if (!message || typeof message !== 'object') {
            return;
        }

        if (message.type === 'openProcedure') {
            const moduleName = typeof message.moduleName === 'string' ? message.moduleName.trim() : '';
            if (!moduleName) {
                return;
            }
            if (!entry.options.onOpenProcedure) {
                await safePostWebviewMessage(panel.webview, {
                    type: 'error',
                    error: uiT('ui.webviews.projectHealth.toast.navigationUnavailable'),
                });
                return;
            }
            await entry.options.onOpenProcedure(moduleName, normalizePositiveLine(message.line));
            return;
        }

        if (message.type === 'fixOptionExplicit') {
            const moduleNames = normalizeRequestedModules(
                message.moduleNames,
                currentData.missingOptionExplicit,
            );
            if (moduleNames.length === 0) {
                await safePostWebviewMessage(panel.webview, {
                    type: 'toast',
                    message: uiT('ui.webviews.projectHealth.toast.noMissingOptionExplicit'),
                });
                return;
            }
            if (!entry.options.onFixOptionExplicit) {
                await safePostWebviewMessage(panel.webview, {
                    type: 'error',
                    error: uiT('ui.webviews.projectHealth.toast.fixUnavailable'),
                });
                return;
            }
            await safePostWebviewMessage(panel.webview, {
                type: 'busy',
                action: 'fixOptionExplicit',
                running: true,
            });
            try {
                const result = await entry.options.onFixOptionExplicit(moduleNames);
                if (disposed) {
                    return;
                }
                const feedback =
                    result.failed > 0 && result.fixed > 0
                        ? uiT('ui.webviews.projectHealth.toast.fixPartial', {
                              fixed: result.fixed,
                              failed: result.failed,
                          })
                        : result.failed > 0
                          ? uiT('ui.webviews.projectHealth.toast.fixFailed', { failed: result.failed })
                          : uiT('ui.webviews.projectHealth.toast.fixSucceeded', { fixed: result.fixed });
                await safePostWebviewMessage(panel.webview, { type: 'toast', message: feedback });
                if (entry.options.onRefresh) {
                    const refreshed = await entry.options.onRefresh();
                    if (disposed) {
                        return;
                    }
                    currentData = {
                        ...currentData,
                        procedures: [...refreshed.procedures],
                        missingOptionExplicit: [...refreshed.missingOptionExplicit],
                    };
                    await postModel();
                }
            } finally {
                if (!disposed) {
                    await safePostWebviewMessage(panel.webview, {
                        type: 'busy',
                        action: 'fixOptionExplicit',
                        running: false,
                    });
                }
            }
            return;
        }

        if (message.type === 'copyReport') {
            const format = message.format === 'csv' ? 'csv' : 'markdown';
            const report = formatComplexityReport(currentData.procedures, format);
            await vscode.env.clipboard.writeText(report);
            await safePostWebviewMessage(panel.webview, {
                type: 'toast',
                message:
                    format === 'csv'
                        ? uiT('ui.webviews.projectHealth.toast.copiedCsv')
                        : uiT('ui.webviews.projectHealth.toast.copiedMarkdown'),
            });
            return;
        }

        if (message.type === 'refresh') {
            if (!entry.options.onRefresh) {
                await safePostWebviewMessage(panel.webview, {
                    type: 'error',
                    error: uiT('ui.webviews.projectHealth.toast.refreshUnavailable'),
                });
                return;
            }
            await safePostWebviewMessage(panel.webview, {
                type: 'busy',
                action: 'refresh',
                running: true,
            });
            try {
                const refreshed = await entry.options.onRefresh();
                if (disposed) {
                    return;
                }
                currentData = {
                    ...currentData,
                    procedures: [...refreshed.procedures],
                    missingOptionExplicit: [...refreshed.missingOptionExplicit],
                };
                await postModel();
                await safePostWebviewMessage(panel.webview, {
                    type: 'toast',
                    message: uiT('ui.webviews.projectHealth.toast.refreshed'),
                });
            } finally {
                if (!disposed) {
                    await safePostWebviewMessage(panel.webview, {
                        type: 'busy',
                        action: 'refresh',
                        running: false,
                    });
                }
            }
        }
    });

    const languageSub = bindWebviewLanguageRefresh(panel, renderFullHtml);

    registerOwnedPanel(context.subscriptions, panel, () => {
        disposed = true;
        if (openProjectHealthPanels.get(currentData.filePath) === entry) {
            openProjectHealthPanels.delete(currentData.filePath);
        }
        disposeAll([messageSub, languageSub]);
    });

    renderFullHtml();
    return panel;
}
