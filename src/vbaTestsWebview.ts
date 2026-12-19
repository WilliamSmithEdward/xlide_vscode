import * as path from 'path';
import * as vscode from 'vscode';
import { measurePerformance } from './performanceTrace';
import { escapeAttr, escapeHtml, randomNonce, scriptJson } from './webview/html';
import {
    renderWebviewErrorPageHtml,
    webviewHeadHtml,
    WEBVIEW_TOAST_CSS,
    WEBVIEW_TOAST_HTML,
    WEBVIEW_TOAST_SCRIPT,
} from './webview/page';
import { bridgeWebviewMessages, createWebviewPanelRegistry } from './webview/panelRegistry';
import { DebouncedRefresher } from './webview/refresh';
import { WEBVIEW_BODY_CSS, WEBVIEW_PRIMARY_BUTTON_CSS, xlideAccentPaletteCss } from './webview/styles';
import { renderWebviewTemplate } from './webview/templates';
import { errorMessage } from './util/errors';
import { XLIDE_SCHEME, decodeModuleUri, projectIdentityKey } from './xlideFileSystem';
import { getActiveUiLanguage, getActiveUiTextDirection, hasActiveUiMessages, uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export type VbaTestSupportState = 'installed' | 'missing' | 'outdated' | 'blocked' | 'unknown';

export interface VbaTestSupportStatusModel {
    state: VbaTestSupportState;
    title: string;
    description: string;
    actionLabel: string;
    canInstall: boolean;
    canRun: boolean;
}

export type VbaTestRuntimeState = 'installed' | 'missing' | 'blocked' | 'unknown';

export interface VbaTestRuntimeStatusModel {
    state: VbaTestRuntimeState;
    title: string;
    description: string;
    canRun: boolean;
}

export interface VbaTestTagFilterModel {
    name: string;
    testCount: number;
}

export interface VbaTestListItemModel {
    id: string;
    qualifiedName: string;
    moduleName: string;
    procedureName: string;
    line: number;
    tags: string[];
}

export interface VbaTestDiscoveryStatusModel {
    totalTests: number;
    taggedTests: number;
    untaggedTests: number;
    tags: VbaTestTagFilterModel[];
    tests: VbaTestListItemModel[];
    error?: string;
}

export interface VbaTestLastFailedModel {
    count: number;
    tests: Array<{
        id: string;
        qualifiedName: string;
        status: string;
    }>;
}

export interface VbaTestsPanelModel {
    filePath: string;
    projectName: string;
    support: VbaTestSupportStatusModel;
    runtime: VbaTestRuntimeStatusModel;
    discovery: VbaTestDiscoveryStatusModel;
    lastFailed?: VbaTestLastFailedModel;
}

export interface VbaTestsRunFilterRequest {
    includeTags: string[];
    excludeTags: string[];
    failFast: boolean;
}

export interface VbaTestsRunSelectedRequest {
    testIds: string[];
    failFast: boolean;
}

export interface VbaTestsRunModeRequest {
    failFast: boolean;
}

export interface VbaTestsPanelOptions {
    getModel: () => Promise<VbaTestsPanelModel>;
    onInstallSupport?: () => Promise<void>;
    onRunAll?: (request: VbaTestsRunModeRequest) => Promise<void>;
    onRunWithFilters?: (request: VbaTestsRunFilterRequest) => Promise<void>;
    onRunSelected?: (request: VbaTestsRunSelectedRequest) => Promise<void>;
    onRunCurrentModule?: (request: VbaTestsRunModeRequest) => Promise<void>;
    onRunCurrentTest?: (request: VbaTestsRunModeRequest) => Promise<void>;
    onRerunFailed?: (request: VbaTestsRunModeRequest) => Promise<void>;
    onDidChangeProjectTree?: vscode.Event<unknown>;
}

interface VbaTestsWebviewMessage {
    type?: string;
    includeTags?: unknown;
    excludeTags?: unknown;
    testIds?: unknown;
    failFast?: unknown;
}

interface OpenVbaTestsPanelEntry {
    panel: vscode.WebviewPanel;
    options: VbaTestsPanelOptions;
    refresh: () => Promise<void>;
}

const openVbaTestsPanels = createWebviewPanelRegistry<OpenVbaTestsPanelEntry>();

export function openVbaTestsPanel(
    context: vscode.ExtensionContext,
    filePath: string,
    options: VbaTestsPanelOptions,
): vscode.WebviewPanel {
    const existing = openVbaTestsPanels.get(filePath);
    if (existing) {
        existing.options = options;
        existing.panel.reveal(vscode.ViewColumn.Active);
        void existing.refresh().catch((err) => {
            const error = errorMessage(err);
            void existing.panel.webview.postMessage({ type: 'error', error });
        });
        return existing.panel;
    }

    let disposed = false;
    let renderVersion = 0;
    let actionBusy = false;
    const panel = vscode.window.createWebviewPanel(
        'xlideVbaTests',
        uiT('ui.webviews.vbaTests.panelTitle', { projectName: path.basename(filePath) }),
        vscode.ViewColumn.Active,
        {
            // No retainContextWhenHidden: every refresh reassigns webview.html,
            // and the script restores its filter state from vscode.getState.
            enableScripts: true,
        },
    );
    panel.webview.html = renderVbaTestsLoadingHtml(path.basename(filePath));
    const entry: OpenVbaTestsPanelEntry = {
        panel,
        options,
        refresh: async () => { /* assigned below */ },
    };

    const renderPanel = async (): Promise<void> => {
        const version = ++renderVersion;
        await measurePerformance('vbaTests.renderPanel', path.basename(filePath), async () => {
        const model = await entry.options.getModel();
        if (disposed || version !== renderVersion) {
            return;
        }
        panel.title = uiT('ui.webviews.vbaTests.panelTitle', { projectName: model.projectName });
        panel.webview.html = renderVbaTestsHtml(model);
        });
    };
    entry.refresh = renderPanel;
    openVbaTestsPanels.set(filePath, entry);

    const refresher = new DebouncedRefresher({
        refresh: renderPanel,
        onError: (err) => {
            if (disposed) { return; }
            const error = errorMessage(err);
            void panel.webview.postMessage({ type: 'error', error });
        },
        defaultDelayMs: 250,
    });

    const runAndRefresh = async (
        operation: (() => Promise<void>) | undefined,
        missingMessage: string,
    ): Promise<void> => {
        if (actionBusy) {
            return;
        }
        if (!operation) {
            if (!disposed) {
                await panel.webview.postMessage({ type: 'error', error: missingMessage });
            }
            return;
        }
        actionBusy = true;
        try {
            await refresher.runExclusive(async () => {
                await operation();
                await renderPanel();
            });
        } finally {
            actionBusy = false;
        }
    };

    void renderPanel().catch((err) => {
        if (disposed) {
            return;
        }
        const error = errorMessage(err);
        panel.webview.html = renderVbaTestsErrorHtml(path.basename(filePath), error);
    });

    const messageSub = bridgeWebviewMessages(
        panel.webview,
        async (message: VbaTestsWebviewMessage) => {
            if (message.type === 'installSupport') {
                // installVbaTestSupportModule already shows a native success toast,
                // and a postMessage here races the full webview.html reload (the new
                // document may not have re-attached its message listener yet), so a
                // 'refreshed' toast could be silently dropped. Rely on the native one.
                await runAndRefresh(entry.options.onInstallSupport, uiT('ui.webviews.vbaTests.installUnavailable'));
                return;
            }
            if (message.type === 'runAll') {
                const request = runModeRequestFromMessage(message);
                await runAndRefresh(
                    entry.options.onRunAll
                        ? () => entry.options.onRunAll?.(request) ?? Promise.resolve()
                        : undefined,
                    uiT('ui.webviews.vbaTests.runUnavailable'),
                );
                return;
            }
            if (message.type === 'runWithFilters') {
                const request = runFilterRequestFromMessage(message);
                await runAndRefresh(
                    entry.options.onRunWithFilters
                        ? () => entry.options.onRunWithFilters?.(request) ?? Promise.resolve()
                        : undefined,
                    uiT('ui.webviews.vbaTests.filteredRunUnavailable'),
                );
                return;
            }
            if (message.type === 'runSelected') {
                const request = runSelectedRequestFromMessage(message);
                await runAndRefresh(
                    entry.options.onRunSelected
                        ? () => entry.options.onRunSelected?.(request) ?? Promise.resolve()
                        : undefined,
                    uiT('ui.webviews.vbaTests.selectedRunUnavailable'),
                );
                return;
            }
            if (message.type === 'runCurrentModule') {
                const request = runModeRequestFromMessage(message);
                await runAndRefresh(
                    entry.options.onRunCurrentModule
                        ? () => entry.options.onRunCurrentModule?.(request) ?? Promise.resolve()
                        : undefined,
                    uiT('ui.webviews.vbaTests.currentModuleUnavailable'),
                );
                return;
            }
            if (message.type === 'runCurrentTest') {
                const request = runModeRequestFromMessage(message);
                await runAndRefresh(
                    entry.options.onRunCurrentTest
                        ? () => entry.options.onRunCurrentTest?.(request) ?? Promise.resolve()
                        : undefined,
                    uiT('ui.webviews.vbaTests.currentTestUnavailable'),
                );
                return;
            }
            if (message.type === 'rerunFailed') {
                const request = runModeRequestFromMessage(message);
                await runAndRefresh(
                    entry.options.onRerunFailed
                        ? () => entry.options.onRerunFailed?.(request) ?? Promise.resolve()
                        : undefined,
                    uiT('ui.webviews.vbaTests.rerunFailedUnavailable'),
                );
            }
        },
    );

    const treeSub = entry.options.onDidChangeProjectTree?.(() => refresher.schedule());
    // Re-discover tests when a module of THIS workbook is saved. The explorer tree
    // event only fires when the changed module's node is already rendered, so on its
    // own it misses content changes (a new/edited test sub) to modules that are not
    // currently expanded in the explorer; a save reliably reflects the on-disk
    // workbook the discovery reads.
    const projectKey = projectIdentityKey(filePath);
    const saveSub = vscode.workspace.onDidSaveTextDocument((doc) => {
        if (doc.uri.scheme !== XLIDE_SCHEME) {
            return;
        }
        try {
            if (projectIdentityKey(decodeModuleUri(doc.uri).projectPath) === projectKey) {
                refresher.schedule();
            }
        } catch {
            // Not a decodable module URI; ignore.
        }
    });
    const configSub = vscode.workspace.onDidChangeConfiguration?.((event) => {
        if (event.affectsConfiguration('xlide.language')) {
            refresher.schedule();
        }
    });
    const panelDisposables = [
        messageSub,
        refresher,
        saveSub,
        ...(configSub ? [configSub] : []),
        ...(treeSub ? [treeSub] : []),
    ];
    panel.onDidDispose(() => {
        disposed = true;
        openVbaTestsPanels.delete(filePath);
        for (const sub of panelDisposables) {
            sub.dispose();
        }
        const subIdx = context.subscriptions.indexOf(panel);
        if (subIdx >= 0) {
            context.subscriptions.splice(subIdx, 1);
        }
    });

    context.subscriptions.push(panel);
    return panel;
}

export function renderVbaTestsHtml(model: VbaTestsPanelModel): string {
    const nonce = randomNonce();
    const runEnabled = model.support.canRun && model.runtime.canRun;
    const runDisabled = runEnabled ? '' : 'disabled';
    const installDisabled = model.support.canInstall ? '' : 'disabled';
    const installTitle = model.support.canInstall
        ? uiT('ui.webviews.vbaTests.installTitle', {
            actionLabel: model.support.actionLabel,
            projectName: model.projectName,
        })
        : model.support.description;
    const runHelp = !model.support.canRun
        ? uiT('ui.webviews.vbaTests.installHelp')
        : !model.runtime.canRun
            ? model.runtime.description
            : '';
    const hasTagFilters = model.discovery.tags.length > 0;
    const failedCount = model.lastFailed?.count ?? 0;
    const hasLastFailed = failedCount > 0;
    const hasTests = model.discovery.tests.length > 0;
    const filterRunDisabled = runEnabled && hasTagFilters ? '' : 'disabled';
    const selectedRunDisabled = runEnabled && hasTests ? '' : 'disabled';
    const rerunFailedDisabled = runEnabled && hasLastFailed ? '' : 'disabled';
    const filterRunTitle = !runEnabled
        ? runHelp
        : hasTagFilters
            ? uiT('ui.webviews.vbaTests.filterRunReadyTitle')
            : uiT('ui.webviews.vbaTests.filterRunEmptyTitle');
    const selectedRunTitle = !runEnabled
        ? runHelp
        : hasTests
            ? uiT('ui.webviews.vbaTests.selectedRunReadyTitle')
            : uiT('ui.webviews.vbaTests.selectedRunEmptyTitle');
    const currentScopeTitle = !runEnabled
        ? runHelp
        : uiT('ui.webviews.vbaTests.currentScopeTitle', { projectName: model.projectName });
    const rerunFailedTitle = !runEnabled
        ? runHelp
        : hasLastFailed
            ? uiT(
                failedCount === 1
                    ? 'ui.webviews.vbaTests.rerunFailedTitleOne'
                    : 'ui.webviews.vbaTests.rerunFailedTitleMany',
                { count: failedCount },
            )
            : uiT('ui.webviews.vbaTests.rerunFailedEmptyTitle');
    const tagNamesJson = scriptJson(model.discovery.tags.map((tag) => tag.name));
    const testIdsJson = scriptJson(model.discovery.tests.map((test) => test.id));
    const projectPathJson = scriptJson(model.filePath);
    const canRunJson = JSON.stringify(runEnabled);
    const hasTagsJson = JSON.stringify(hasTagFilters);
    const hasTestsJson = JSON.stringify(hasTests);
    const hasLastFailedJson = JSON.stringify(hasLastFailed);
    const i18nPlaceholder = '__XLIDE_VBA_TESTS_I18N_JSON__';
    const i18nJson = scriptJson({
        activeLanguage: getActiveUiLanguage(),
        includeTagsLabel: uiT('ui.webviews.vbaTests.includeTags'),
        excludeTagsLabel: uiT('ui.webviews.vbaTests.excludeTags'),
        discoveredTemplate: uiT('ui.webviews.vbaTests.discoveredCount', { count: '{total}' }),
    });
    let js = renderWebviewTemplate('assets/webview/vbaTests.js', {
        toastScript: WEBVIEW_TOAST_SCRIPT,
        projectPathJson,
        tagNamesJson,
        testIdsJson,
        canRunJson,
        hasTagsJson,
        hasTestsJson,
        hasLastFailedJson,
        i18nJson: i18nPlaceholder,
    });
    if (hasActiveUiMessages()) {
        js = js
            .replace(
                "|| 'XLIDE test action failed'",
                () => `|| ${scriptJson(uiT('ui.webviews.vbaTests.actionFailed'))}`,
            )
            .replace(
                "showToast('Test support refreshed')",
                () => `showToast(${scriptJson(uiT('ui.webviews.vbaTests.supportRefreshed'))})`,
            );
    }
    js = js.replace(i18nPlaceholder, () => i18nJson);

    const rerunCountSuffix = hasLastFailed ? ` (${failedCount})` : '';
    const slots: Readonly<Record<string, string>> = {
        HEAD: webviewHeadHtml(nonce, uiT('ui.webviews.vbaTests.headTitle')),
        CSS: renderWebviewTemplate('assets/webview/vbaTests.css', {
            accentPalette: xlideAccentPaletteCss(),
            bodyCss: WEBVIEW_BODY_CSS,
            primaryButtonCss: WEBVIEW_PRIMARY_BUTTON_CSS,
            toastCss: WEBVIEW_TOAST_CSS,
        }),
        PROJECT_NAME: escapeHtml(model.projectName),
        INSTALL_TITLE: escapeAttr(installTitle),
        INSTALL_LABEL: escapeHtml(model.support.actionLabel),
        SUPPORT_TITLE: escapeHtml(model.support.title),
        SUPPORT_DESCRIPTION: escapeHtml(model.support.description),
        RUNTIME_TITLE: escapeHtml(model.runtime.title),
        RUNTIME_DESCRIPTION: escapeHtml(model.runtime.description),
        SELECTED_RUN_TITLE: escapeAttr(selectedRunTitle),
        CURRENT_SCOPE_TITLE: escapeAttr(currentScopeTitle),
        FILTER_RUN_TITLE: escapeAttr(filterRunTitle),
        RERUN_FAILED_TITLE: escapeAttr(rerunFailedTitle),
        RUN_HELP: runHelp ? `<p class="helpText">${escapeHtml(runHelp)}</p>` : '',
        TEST_SELECTION: renderTestSelection(model),
        TAG_FILTERS: renderTagFilters(model),
        TOAST_HTML: WEBVIEW_TOAST_HTML,
        JS: js,
    };
    let html = renderWebviewTemplate('assets/webview/vbaTests.html', {
        head: '__XLIDE_SLOT_HEAD__',
        nonce,
        css: '__XLIDE_SLOT_CSS__',
        projectName: '__XLIDE_SLOT_PROJECT_NAME__',
        supportState: escapeAttr(model.support.state),
        installTitle: '__XLIDE_SLOT_INSTALL_TITLE__',
        installDisabled,
        installLabel: '__XLIDE_SLOT_INSTALL_LABEL__',
        supportTitle: '__XLIDE_SLOT_SUPPORT_TITLE__',
        supportDescription: '__XLIDE_SLOT_SUPPORT_DESCRIPTION__',
        runtimeState: escapeAttr(model.runtime.state),
        runtimeTitle: '__XLIDE_SLOT_RUNTIME_TITLE__',
        runtimeDescription: '__XLIDE_SLOT_RUNTIME_DESCRIPTION__',
        runDisabled,
        selectedRunTitle: '__XLIDE_SLOT_SELECTED_RUN_TITLE__',
        selectedRunDisabled,
        currentScopeTitle: '__XLIDE_SLOT_CURRENT_SCOPE_TITLE__',
        filterRunTitle: '__XLIDE_SLOT_FILTER_RUN_TITLE__',
        filterRunDisabled,
        rerunFailedTitle: '__XLIDE_SLOT_RERUN_FAILED_TITLE__',
        rerunFailedDisabled,
        rerunFailedCount: rerunCountSuffix,
        runHelp: '__XLIDE_SLOT_RUN_HELP__',
        testSelection: '__XLIDE_SLOT_TEST_SELECTION__',
        tagFilters: '__XLIDE_SLOT_TAG_FILTERS__',
        toastHtml: '__XLIDE_SLOT_TOAST_HTML__',
        js: '__XLIDE_SLOT_JS__',
    }).replace('<html lang="en">', () => `<html lang="${escapeAttr(getActiveUiLanguage())}" dir="${getActiveUiTextDirection()}">`);
    if (hasActiveUiMessages()) {
        const htmlReplacements: ReadonlyArray<readonly [string, string]> = [
            ['<h1>XLIDE Unit Tests</h1>', `<h1>${escapeHtml(uiT('ui.webviews.vbaTests.heading'))}</h1>`],
            ['<h2>Test Support</h2>', `<h2>${escapeHtml(uiT('ui.webviews.vbaTests.testSupportHeading'))}</h2>`],
            ['<h2>Runtime</h2>', `<h2>${escapeHtml(uiT('ui.webviews.vbaTests.runtimeHeading'))}</h2>`],
            ['<h2>Run</h2>', `<h2>${escapeHtml(uiT('ui.webviews.vbaTests.runHeading'))}</h2>`],
            ['>Run All Tests</button>', `>${escapeHtml(uiT('ui.webviews.vbaTests.runAll'))}</button>`],
            ['>Run Selected</button>', `>${escapeHtml(uiT('ui.webviews.vbaTests.runSelected'))}</button>`],
            ['>Run Current Module</button>', `>${escapeHtml(uiT('ui.webviews.vbaTests.runCurrentModule'))}</button>`],
            ['>Run Current Test</button>', `>${escapeHtml(uiT('ui.webviews.vbaTests.runCurrentTest'))}</button>`],
            ['>Run With Filters</button>', `>${escapeHtml(uiT('ui.webviews.vbaTests.runWithFilters'))}</button>`],
            [`>Rerun Failed${rerunCountSuffix}</button>`, `>${escapeHtml(uiT('ui.webviews.vbaTests.rerunFailed'))}${rerunCountSuffix}</button>`],
        ];
        for (const [target, replacement] of htmlReplacements) {
            html = html.replace(target, () => replacement);
        }
    }
    return html.replace(/__XLIDE_SLOT_([A-Z_]+)__/g, (whole, key: string) => (
        Object.prototype.hasOwnProperty.call(slots, key) ? slots[key] : whole
    ));
}


function renderVbaTestsLoadingHtml(projectName: string): string {
    const nonce = randomNonce();
    const title = uiT('ui.webviews.vbaTests.panelTitle', { projectName });
    return /* html */`<!DOCTYPE html>
<html lang="${escapeAttr(getActiveUiLanguage())}" dir="${getActiveUiTextDirection()}">
${webviewHeadHtml(nonce, title, { allowScripts: false })}
<style nonce="${nonce}">
body { font-family: var(--vscode-font-family, sans-serif); color: var(--vscode-foreground); padding: 20px; }
.loading { color: var(--vscode-descriptionForeground); font-size: 13px; }
</style>
<body>
<h2>${escapeHtml(title)}</h2>
<p class="loading">${escapeHtml(uiT('ui.webviews.vbaTests.loading'))}</p>
</body>
</html>`;
}

function renderVbaTestsErrorHtml(projectName: string, error: string): string {
    return renderWebviewErrorPageHtml({
        title: uiT('ui.webviews.vbaTests.errorPage.title'),
        heading: uiT('ui.webviews.vbaTests.errorPage.heading'),
        subtitle: projectName,
        error,
    });
}

function renderTestSelection(model: VbaTestsPanelModel): string {
    const discovery = model.discovery;
    const testSummary = discovery.error
        ? escapeHtml(discovery.error)
        : escapeHtml(uiT('ui.webviews.vbaTests.discoveredCount', { count: discovery.tests.length }));
    return /* html */`<div class="filterPanel">
        <div class="testListHeader">
            <div>
                <div class="filterTitle">${escapeHtml(uiT('ui.webviews.vbaTests.testsTitle'))}</div>
                <div class="filterSummary" id="selectedTestSummary" data-has-error="${discovery.error ? 'true' : 'false'}">${testSummary}</div>
            </div>
            <span class="filterTools">
                <button class="secondary compact" type="button" data-test-action="selectAll">${escapeHtml(uiT('ui.webviews.vbaTests.selectAll'))}</button>
                <button class="secondary compact" type="button" data-test-action="clear">${escapeHtml(uiT('ui.webviews.vbaTests.clear'))}</button>
            </span>
        </div>
        ${discovery.tests.length > 0 ? /* html */`
            <div class="testList">
                ${discovery.tests.map(renderTestChoice).join('')}
            </div>
        ` : /* html */`
            <div class="emptyState">${escapeHtml(uiT('ui.webviews.vbaTests.noTestsDiscovered'))}</div>
        `}
    </div>`;
}

function renderTestChoice(test: VbaTestListItemModel): string {
    const tags = test.tags.length > 0
        ? test.tags.map((tag) => `<span class="testTag">${escapeHtml(tag)}</span>`).join('')
        : `<span class="subtle">${escapeHtml(uiT('ui.webviews.vbaTests.untagged'))}</span>`;
    return /* html */`<label class="testChoice" title="${escapeAttr(uiT('ui.webviews.vbaTests.testAtLine', { qualifiedName: test.qualifiedName, line: test.line }))}">
        <input type="checkbox" data-test-id="${escapeAttr(test.id)}" checked>
        <span class="testInfo">
            <span class="testName">${escapeHtml(test.qualifiedName)}</span>
            <span class="testMeta">${escapeHtml(test.moduleName)}:${test.line}</span>
        </span>
        <span class="testTags">${tags}</span>
    </label>`;
}

function renderTagFilters(model: VbaTestsPanelModel): string {
    const discovery = model.discovery;
    const tagSummary = discovery.error
        ? escapeHtml(discovery.error)
        : escapeHtml(uiT('ui.webviews.vbaTests.tagSummary', {
            tagCount: discovery.tags.length,
            taggedTests: discovery.taggedTests,
        }));
    return /* html */`<div class="filterPanel">
        <div class="filterHeader">
            <div>
                <div class="filterTitle">${escapeHtml(uiT('ui.webviews.vbaTests.tagFiltersTitle'))}</div>
                <div class="filterSummary">${tagSummary}</div>
            </div>
            <label class="checkRow" title="${escapeAttr(uiT('ui.webviews.vbaTests.failFastTitle'))}">
                <input id="failFast" type="checkbox">
                <span>${escapeHtml(uiT('ui.webviews.vbaTests.failFast'))}</span>
            </label>
        </div>
        ${discovery.tags.length > 0 ? /* html */`
            <div class="filterColumns">
                ${renderTagFilterColumn('include', uiT('ui.webviews.vbaTests.includeTags'), discovery.tags, true)}
                ${renderTagFilterColumn('exclude', uiT('ui.webviews.vbaTests.excludeTags'), discovery.tags, false)}
            </div>
            <div class="filterSummary" id="filterSummary"></div>
        ` : /* html */`
            <div class="emptyState">${escapeHtml(uiT('ui.webviews.vbaTests.noTagsDiscovered'))}</div>
        `}
    </div>`;
}

function renderTagFilterColumn(
    kind: 'include' | 'exclude',
    title: string,
    tags: readonly VbaTestTagFilterModel[],
    checked: boolean,
): string {
    return /* html */`<div class="filterColumn">
        <div class="filterColumnHeader">
            <span class="filterColumnTitle">${escapeHtml(title)}</span>
            <span class="filterTools">
                <button class="secondary compact" type="button" data-filter-action="selectAll" data-filter-kind="${kind}">${escapeHtml(uiT('ui.webviews.vbaTests.selectAll'))}</button>
                <button class="secondary compact" type="button" data-filter-action="clear" data-filter-kind="${kind}">${escapeHtml(uiT('ui.webviews.vbaTests.clear'))}</button>
            </span>
        </div>
        <div class="tagList">
            ${tags.map((tag) => renderTagFilterChoice(kind, tag, checked)).join('')}
        </div>
    </div>`;
}

function renderTagFilterChoice(
    kind: 'include' | 'exclude',
    tag: VbaTestTagFilterModel,
    checked: boolean,
): string {
    return /* html */`<label class="tagChoice">
        <input type="checkbox" data-filter-kind="${kind}" data-tag="${escapeAttr(tag.name)}" ${checked ? 'checked' : ''}>
        <span class="tagName">${escapeHtml(tag.name)}</span>
        <span class="tagCount">${tag.testCount}</span>
    </label>`;
}

function runFilterRequestFromMessage(message: VbaTestsWebviewMessage): VbaTestsRunFilterRequest {
    return {
        includeTags: stringListFromUnknown(message.includeTags),
        excludeTags: stringListFromUnknown(message.excludeTags),
        failFast: Boolean(message.failFast),
    };
}

function runSelectedRequestFromMessage(message: VbaTestsWebviewMessage): VbaTestsRunSelectedRequest {
    return {
        testIds: stringListFromUnknown(message.testIds),
        failFast: Boolean(message.failFast),
    };
}

function runModeRequestFromMessage(message: VbaTestsWebviewMessage): VbaTestsRunModeRequest {
    return {
        failFast: Boolean(message.failFast),
    };
}

function stringListFromUnknown(value: unknown): string[] {
    if (!Array.isArray(value)) {
        return [];
    }
    const seen = new Set<string>();
    const result: string[] = [];
    for (const item of value) {
        const tag = String(item).trim();
        const key = tag.toLowerCase();
        if (!tag || seen.has(key)) {
            continue;
        }
        seen.add(key);
        result.push(tag);
    }
    return result;
}

