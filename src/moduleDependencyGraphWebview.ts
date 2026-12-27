import * as vscode from 'vscode';
import {
    formatDependencyGraphMermaid,
    type ModuleDependencyGraph,
} from './vbaCallGraph';
import { escapeAttr, escapeHtml, scriptJson } from './webview/html';
import { sf, sfSlot } from './webview/sf';
import { renderWebviewErrorPageHtml, statHtml } from './webview/page';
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
import { errorMessage } from './util/errors';
import { disposeAll } from './util/disposables';
import { getActiveUiLanguage, uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export interface ModuleDependencyGraphData {
    filePath: string;
    projectName: string;
    graph: ModuleDependencyGraph;
    mermaid: string;
}

export interface ModuleDependencyGraphOptions {
    onOpenModule?: (moduleName: string) => Promise<void>;
    onRefresh?: () => Promise<{ graph: ModuleDependencyGraph; mermaid: string }>;
}

export interface ModuleDependencyGraphRenderOptions {
    canRefresh?: boolean;
}

export interface ModuleDependencyGraphStats {
    moduleCount: number;
    edgeCount: number;
    callCount: number;
    cycleCount: number;
    hubCount: number;
    isolatedCount: number;
}

interface ModuleDependencyGraphClientModel {
    activeLanguage: string;
    projectName: string;
    canRefresh: boolean;
    stats: ModuleDependencyGraphStats;
    graph: ModuleDependencyGraph;
}

interface ModuleDependencyGraphMessage {
    type?: string;
    moduleName?: unknown;
}

interface OpenModuleDependencyGraphPanelEntry {
    panel: vscode.WebviewPanel;
    options: ModuleDependencyGraphOptions;
    getFilePath: () => string;
    setData: (data: ModuleDependencyGraphData) => void;
    postModel: () => Promise<void>;
    showErrorPage: (error: string) => void;
}

const openModuleDependencyGraphPanels =
    createWebviewPanelRegistry<OpenModuleDependencyGraphPanelEntry>();

export function hasOpenModuleDependencyGraphPanels(): boolean {
    return openModuleDependencyGraphPanels.size() > 0;
}

export async function retargetOpenModuleDependencyGraph(
    data: ModuleDependencyGraphData,
    options?: ModuleDependencyGraphOptions,
): Promise<boolean> {
    const target = pickPanelEntryForRetarget(openModuleDependencyGraphPanels, data.filePath);
    if (!target) {
        return false;
    }
    const previousFilePath = target.getFilePath();
    if (options) {
        target.options = options;
    }
    target.setData(data);
    openModuleDependencyGraphPanels.rekey(previousFilePath, data.filePath, target);
    try {
        await target.postModel();
    } catch (err) {
        target.showErrorPage(errorMessage(err));
    }
    return true;
}

export function computeModuleDependencyGraphStats(
    graph: ModuleDependencyGraph,
): ModuleDependencyGraphStats {
    let callCount = 0;
    for (const edge of graph.edges) {
        callCount += edge.callCount;
    }
    let hubCount = 0;
    let isolatedCount = 0;
    for (const node of graph.nodes) {
        if (node.isHub) {
            hubCount++;
        }
        if (node.isIsolated) {
            isolatedCount++;
        }
    }
    return {
        moduleCount: graph.nodes.length,
        edgeCount: graph.edges.length,
        callCount,
        cycleCount: graph.cycles.length,
        hubCount,
        isolatedCount,
    };
}

function buildClientModel(
    data: ModuleDependencyGraphData,
    canRefresh: boolean,
): ModuleDependencyGraphClientModel {
    return {
        activeLanguage: getActiveUiLanguage(),
        projectName: data.projectName,
        canRefresh,
        stats: computeModuleDependencyGraphStats(data.graph),
        graph: data.graph,
    };
}

function renderSummaryStatsHtml(stats: ModuleDependencyGraphStats): string {
    const cyclesStatHtml =
        stats.cycleCount > 0
            ? `<div class="stat statAlert" data-sf="${sf('xlide-stat')}" data-alert="true"><strong data-sf="${sfSlot<'xlide-stat'>('@value')}">${escapeHtml(String(stats.cycleCount))}</strong><span data-sf="${sfSlot<'xlide-stat'>('@label')}">${escapeHtml(uiT('ui.webviews.depGraph.stat.cycles'))}</span></div>`
            : statHtml(stats.cycleCount, uiT('ui.webviews.depGraph.stat.cycles'));

    return [
        statHtml(stats.moduleCount, uiT('ui.webviews.depGraph.stat.modules')),
        statHtml(stats.edgeCount, uiT('ui.webviews.depGraph.stat.edges')),
        statHtml(stats.callCount, uiT('ui.webviews.depGraph.stat.calls')),
        cyclesStatHtml,
        statHtml(stats.hubCount, uiT('ui.webviews.depGraph.stat.hubs')),
        statHtml(stats.isolatedCount, uiT('ui.webviews.depGraph.stat.isolated')),
    ].join('');
}

function renderCycleBannerContentHtml(cycles: readonly string[][]): string {
    if (cycles.length === 0) {
        return '';
    }
    const heading = `<div class="cycleBannerTitle">${escapeHtml(
        uiT('ui.webviews.depGraph.cycleBannerHeading', { count: cycles.length }),
    )}</div>`;
    const chains = cycles
        .map((cycle) => {
            const sequence = cycle.length > 0 ? [...cycle, cycle[0]] : [];
            const parts = sequence.map((mod, idx) => {
                const button = `<button type="button" class="cycleModuleBtn" data-sf="${sf('xlide-btn', 'ghost', 'compact')}" data-cycle-module="${escapeAttr(mod)}">${escapeHtml(mod)}</button>`;
                if (idx === 0) {
                    return button;
                }
                return `<span class="cycleArrow" aria-hidden="true">-&gt;</span>${button}`;
            });
            return `<div class="cycleChain">${parts.join('')}</div>`;
        })
        .join('');
    return `${heading}<div class="cycleChains">${chains}</div>`;
}

function depGraphI18nJson(): string {
    return scriptJson({
        title: uiT('ui.webviews.depGraph.title'),
        refresh: uiT('ui.webviews.depGraph.refresh'),
        refreshing: uiT('ui.webviews.depGraph.refreshing'),
        copyMermaid: uiT('ui.webviews.depGraph.copyMermaid'),
        statModules: uiT('ui.webviews.depGraph.stat.modules'),
        statEdges: uiT('ui.webviews.depGraph.stat.edges'),
        statCalls: uiT('ui.webviews.depGraph.stat.calls'),
        statCycles: uiT('ui.webviews.depGraph.stat.cycles'),
        statHubs: uiT('ui.webviews.depGraph.stat.hubs'),
        statIsolated: uiT('ui.webviews.depGraph.stat.isolated'),
        layoutLayered: uiT('ui.webviews.depGraph.layoutLayered'),
        layoutCircular: uiT('ui.webviews.depGraph.layoutCircular'),
        cycleBannerHeading: uiT('ui.webviews.depGraph.cycleBannerHeading'),
        graphAria: uiT('ui.webviews.depGraph.graphAria'),
        inspectorHeading: uiT('ui.webviews.depGraph.inspectorHeading'),
        inspectorToggleCollapse: uiT('ui.webviews.depGraph.inspectorToggleCollapse'),
        inspectorToggleExpand: uiT('ui.webviews.depGraph.inspectorToggleExpand'),
        inspectorEmpty: uiT('ui.webviews.depGraph.inspectorEmpty'),
        inspectorProcedures: uiT('ui.webviews.depGraph.inspectorProcedures'),
        inspectorIncoming: uiT('ui.webviews.depGraph.inspectorIncoming'),
        inspectorOutgoing: uiT('ui.webviews.depGraph.inspectorOutgoing'),
        inspectorNoIncoming: uiT('ui.webviews.depGraph.inspectorNoIncoming'),
        inspectorNoOutgoing: uiT('ui.webviews.depGraph.inspectorNoOutgoing'),
        inspectorCycleBadge: uiT('ui.webviews.depGraph.inspectorCycleBadge'),
        inspectorHubBadge: uiT('ui.webviews.depGraph.inspectorHubBadge'),
        inspectorIsolatedBadge: uiT('ui.webviews.depGraph.inspectorIsolatedBadge'),
        inspectorCycleWarning: uiT('ui.webviews.depGraph.inspectorCycleWarning'),
        openModule: uiT('ui.webviews.depGraph.openModule'),
        openModuleWithName: uiT('ui.webviews.depGraph.openModuleWithName'),
        callCountSingle: uiT('ui.webviews.depGraph.callCountSingle'),
        callCountPlural: uiT('ui.webviews.depGraph.callCountPlural'),
        nodeTooltip: uiT('ui.webviews.depGraph.nodeTooltip'),
        edgeTooltip: uiT('ui.webviews.depGraph.edgeTooltip'),
        emptyGraph: uiT('ui.webviews.depGraph.emptyGraph'),
        emptyFiltered: uiT('ui.webviews.depGraph.emptyFiltered'),
        toastActionFailed: uiT('ui.webviews.depGraph.toast.actionFailed'),
    });
}

function renderModuleDependencyGraphErrorHtml(
    projectName: string,
    error: string,
): string {
    return renderWebviewErrorPageHtml({
        title: uiT('ui.webviews.depGraph.errorPage.title'),
        heading: uiT('ui.webviews.depGraph.errorPage.heading'),
        subtitle: projectName,
        error,
        help: uiT('ui.webviews.depGraph.errorPage.help'),
    });
}

export function renderModuleDependencyGraphHtml(
    data: ModuleDependencyGraphData,
    options: ModuleDependencyGraphRenderOptions = {},
): string {
    const canRefresh = options.canRefresh !== false;
    const clientModel = buildClientModel(data, canRefresh);
    const hasCycles = data.graph.cycles.length > 0;
    const initialStageContent =
        data.graph.nodes.length === 0
            ? `<div data-sf="${sf('xlide-empty')}">${escapeHtml(uiT('ui.webviews.depGraph.emptyGraph'))}</div>`
            : '';

    return renderStarfallWebviewHtml({
        htmlAssetPath: 'assets/webview/moduleDependencyGraph.html',
        title: uiT('ui.webviews.depGraph.panelTitle', { projectName: data.projectName }),
        jsAssetPath: 'assets/webview/moduleDependencyGraph.js',
        includeCommonScript: true,
        substitutions: {
            refreshDisabled: canRefresh ? '' : ' disabled',
            cyclesOnlyDisabled: hasCycles ? '' : ' disabled',
            cycleBannerHidden: hasCycles ? '' : ' hidden',
        },
        slots: {
            title: escapeHtml(uiT('ui.webviews.depGraph.title')),
            projectName: escapeHtml(data.projectName),
            refreshLabel: escapeHtml(uiT('ui.webviews.depGraph.refresh')),
            copyMermaidLabel: escapeHtml(uiT('ui.webviews.depGraph.copyMermaid')),
            summaryAria: escapeAttr(uiT('ui.webviews.depGraph.summaryAria')),
            summaryStats: renderSummaryStatsHtml(clientModel.stats),
            cycleBannerAria: escapeAttr(uiT('ui.webviews.depGraph.cycleBannerAria')),
            cycleBannerContent: renderCycleBannerContentHtml(data.graph.cycles),
            controlsAria: escapeAttr(uiT('ui.webviews.depGraph.controlsAria')),
            layoutAria: escapeAttr(uiT('ui.webviews.depGraph.layoutAria')),
            layoutLayeredLabel: escapeHtml(uiT('ui.webviews.depGraph.layoutLayered')),
            layoutCircularLabel: escapeHtml(uiT('ui.webviews.depGraph.layoutCircular')),
            hideIsolatedLabel: escapeHtml(uiT('ui.webviews.depGraph.hideIsolated')),
            cyclesOnlyLabel: escapeHtml(uiT('ui.webviews.depGraph.cyclesOnly')),
            searchPlaceholder: escapeAttr(uiT('ui.webviews.depGraph.searchPlaceholder')),
            searchAria: escapeAttr(uiT('ui.webviews.depGraph.searchAria')),
            zoomOutLabel: escapeAttr(uiT('ui.webviews.depGraph.zoomOut')),
            zoomInLabel: escapeAttr(uiT('ui.webviews.depGraph.zoomIn')),
            zoomFitLabel: escapeHtml(uiT('ui.webviews.depGraph.zoomFit')),
            zoomLevelAria: escapeAttr(uiT('ui.webviews.depGraph.zoomLevelAria')),
            legendCycleLabel: escapeHtml(uiT('ui.webviews.depGraph.legendCycle')),
            legendCycleTitle: escapeAttr(uiT('ui.webviews.depGraph.legendCycleTitle')),
            legendHubLabel: escapeHtml(uiT('ui.webviews.depGraph.legendHub')),
            legendHubTitle: escapeAttr(uiT('ui.webviews.depGraph.legendHubTitle')),
            legendIsolatedLabel: escapeHtml(uiT('ui.webviews.depGraph.legendIsolated')),
            legendIsolatedTitle: escapeAttr(uiT('ui.webviews.depGraph.legendIsolatedTitle')),
            graphAria: escapeAttr(uiT('ui.webviews.depGraph.graphAria')),
            initialStageContent,
            inspectorAria: escapeAttr(uiT('ui.webviews.depGraph.inspectorAria')),
            inspectorHeading: escapeHtml(uiT('ui.webviews.depGraph.inspectorHeading')),
            inspectorToggleLabel: escapeHtml(uiT('ui.webviews.depGraph.inspectorToggleCollapse')),
            inspectorEmpty: escapeHtml(uiT('ui.webviews.depGraph.inspectorEmpty')),
            modelJson: scriptJson(clientModel),
            i18nJson: depGraphI18nJson(),
        },
    });
}

export function openModuleDependencyGraph(
    context: vscode.ExtensionContext,
    data: ModuleDependencyGraphData,
    options: ModuleDependencyGraphOptions = {},
): vscode.WebviewPanel {
    const existing = openModuleDependencyGraphPanels.get(data.filePath);
    if (existing) {
        existing.options = options;
        existing.setData(data);
        existing.panel.reveal(vscode.ViewColumn.Active);
        void existing.postModel().catch((err) => {
            existing.showErrorPage(errorMessage(err));
        });
        return existing.panel;
    }

    let currentData: ModuleDependencyGraphData = {
        ...data,
        mermaid: data.mermaid || formatDependencyGraphMermaid(data.graph),
    };
    let disposed = false;
    let refreshing = false;
    let htmlRendered = false;

    const panel = createXlideWebviewPanel(
        'xlideModuleDependencyGraph',
        uiT('ui.webviews.depGraph.panelTitle', { projectName: currentData.projectName }),
        { retainContextWhenHidden: true },
    );

    const renderPanel = (): void => {
        if (disposed) {
            return;
        }
        panel.title = uiT('ui.webviews.depGraph.panelTitle', {
            projectName: currentData.projectName,
        });
        panel.webview.html = renderModuleDependencyGraphHtml(currentData, {
            canRefresh: Boolean(entry.options.onRefresh),
        });
        htmlRendered = true;
    };

    const postModel = async (): Promise<void> => {
        if (disposed) {
            return;
        }
        if (!htmlRendered) {
            renderPanel();
            return;
        }
        panel.title = uiT('ui.webviews.depGraph.panelTitle', {
            projectName: currentData.projectName,
        });
        await safePostWebviewMessage(panel.webview, {
            type: 'model',
            model: buildClientModel(currentData, Boolean(entry.options.onRefresh)),
        });
    };

    const showErrorPage = (error: string): void => {
        if (disposed) {
            return;
        }
        htmlRendered = false;
        panel.webview.html = renderModuleDependencyGraphErrorHtml(
            currentData.projectName,
            error,
        );
    };

    const entry: OpenModuleDependencyGraphPanelEntry = {
        panel,
        options,
        getFilePath: () => currentData.filePath,
        setData: (nextData) => {
            currentData = {
                ...nextData,
                mermaid: nextData.mermaid || formatDependencyGraphMermaid(nextData.graph),
            };
        },
        postModel,
        showErrorPage,
    };
    openModuleDependencyGraphPanels.set(data.filePath, entry);

    const languageSub = bindWebviewLanguageRefresh(
        panel,
        () => {
            if (disposed) {
                return;
            }
            renderPanel();
        },
        { isBusy: () => refreshing },
    );

    const messageSub = bridgeWebviewMessages<ModuleDependencyGraphMessage>(
        panel.webview,
        async (message) => {
            if (message.type === 'openModule') {
                const moduleName =
                    typeof message.moduleName === 'string' ? message.moduleName.trim() : '';
                if (moduleName && entry.options.onOpenModule) {
                    await entry.options.onOpenModule(moduleName);
                }
                return;
            }
            if (message.type === 'copyMermaid') {
                const mermaidText =
                    currentData.mermaid || formatDependencyGraphMermaid(currentData.graph);
                await vscode.env.clipboard.writeText(mermaidText);
                await safePostWebviewMessage(panel.webview, {
                    type: 'toast',
                    message: uiT('ui.webviews.depGraph.copiedMermaid'),
                });
                return;
            }
            if (message.type === 'refresh') {
                if (!entry.options.onRefresh || refreshing) {
                    return;
                }
                refreshing = true;
                await safePostWebviewMessage(panel.webview, {
                    type: 'refreshing',
                    refreshing: true,
                });
                try {
                    const updated = await entry.options.onRefresh();
                    if (disposed) {
                        return;
                    }
                    currentData = {
                        ...currentData,
                        graph: updated.graph,
                        mermaid: updated.mermaid || formatDependencyGraphMermaid(updated.graph),
                    };
                    await postModel();
                    await safePostWebviewMessage(panel.webview, {
                        type: 'toast',
                        message: uiT('ui.webviews.depGraph.refreshed'),
                    });
                } finally {
                    refreshing = false;
                    if (!disposed) {
                        await safePostWebviewMessage(panel.webview, {
                            type: 'refreshing',
                            refreshing: false,
                        });
                        languageSub.flushIfDirty();
                    }
                }
            }
        },
    );

    try {
        renderPanel();
    } catch (err) {
        showErrorPage(errorMessage(err));
    }

    const panelDisposables = [messageSub, languageSub];
    registerOwnedPanel(context.subscriptions, panel, () => {
        disposed = true;
        if (openModuleDependencyGraphPanels.get(currentData.filePath) === entry) {
            openModuleDependencyGraphPanels.delete(currentData.filePath);
        }
        disposeAll(panelDisposables);
    });

    return panel;
}
