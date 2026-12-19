import * as vscode from 'vscode';
import type { VbaTestCase, VbaTestRunItem, VbaTestRunReport, VbaTestRunSummary } from './vbaTestRunner';
import { describeVbaTestSelection, summarizeVbaTestRun } from './vbaTestRunner';
import { escapeAttr, escapeHtml, randomNonce, scriptJson } from './webview/html';
import {
    statHtml,
    webviewHeadHtml,
    WEBVIEW_TOAST_CSS,
    WEBVIEW_TOAST_HTML,
    WEBVIEW_TOAST_SCRIPT,
} from './webview/page';
import { bridgeWebviewMessages, createWebviewPanelRegistry } from './webview/panelRegistry';
import { WEBVIEW_BODY_CSS, WEBVIEW_PRIMARY_BUTTON_CSS, xlideAccentPaletteCss } from './webview/styles';
import { renderWebviewTemplate } from './webview/templates';
import { getActiveUiLanguage, getActiveUiTextDirection, hasActiveUiMessages, onDidChangeUiLanguage, uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export interface VbaTestResultsOptions {
    onRerunFailed?: () => Promise<void>;
    onOpenTest?: (test: VbaTestCase) => Promise<void>;
}

interface OpenVbaTestResultsPanelEntry {
    panel: vscode.WebviewPanel;
    options: VbaTestResultsOptions;
    report: VbaTestRunReport;
    running?: boolean;
}

export interface VbaTestResultsRenderOptions {
    canRerunFailed?: boolean;
    isRunning?: boolean;
}

interface VbaTestResultsWebviewMessage {
    type?: string;
    index?: number;
}

const openVbaTestResultsPanels = createWebviewPanelRegistry<OpenVbaTestResultsPanelEntry>();

export function openVbaTestResults(
    context: vscode.ExtensionContext,
    report: VbaTestRunReport,
    options: VbaTestResultsOptions = {},
): vscode.WebviewPanel {
    const existing = openVbaTestResultsPanels.get(report.filePath);
    if (existing) {
        existing.options = options;
        existing.report = report;
        existing.running = false;
        existing.panel.title = uiT('ui.webviews.vbaTestResults.panelTitle', { projectName: report.projectName });
        existing.panel.webview.html = renderVbaTestResultsHtml(report, {
            canRerunFailed: Boolean(options.onRerunFailed),
            isRunning: false,
        });
        existing.panel.reveal(vscode.ViewColumn.Active);
        return existing.panel;
    }

    const panel = vscode.window.createWebviewPanel(
        'xlideVbaTestResults',
        uiT('ui.webviews.vbaTestResults.panelTitle', { projectName: report.projectName }),
        vscode.ViewColumn.Active,
        {
            enableScripts: true,
            // Required: setVbaTestResultsRunning posts running-state updates
            // while the panel may be hidden; a dead iframe would drop them.
            retainContextWhenHidden: true,
        },
    );
    const entry: OpenVbaTestResultsPanelEntry = {
        panel,
        options,
        report,
    };
    openVbaTestResultsPanels.set(report.filePath, entry);
    const messageSub = bridgeWebviewMessages(panel.webview, async (message: VbaTestResultsWebviewMessage) => {
        if (message.type === 'openTest') {
            const test = typeof message.index === 'number'
                ? entry.report.results[message.index]?.test
                : undefined;
            if (!test || !entry.options.onOpenTest) {
                await panel.webview.postMessage({ type: 'error', error: uiT('ui.webviews.vbaTestResults.navigationUnavailable') });
                return;
            }
            await entry.options.onOpenTest(test);
            return;
        }
        if (message.type !== 'rerunFailed') {
            return;
        }
        if (!entry.options.onRerunFailed) {
            await panel.webview.postMessage({ type: 'error', error: uiT('ui.webviews.vbaTestResults.rerunUnavailable') });
            return;
        }
        entry.running = true;
        try {
            await entry.options.onRerunFailed();
        } finally {
            entry.running = false;
        }
        await panel.webview.postMessage({ type: 'rerunComplete' });
    });
    const languageSub = onDidChangeUiLanguage(() => {
        panel.title = uiT('ui.webviews.vbaTestResults.panelTitle', { projectName: entry.report.projectName });
        panel.webview.html = renderVbaTestResultsHtml(entry.report, {
            canRerunFailed: Boolean(entry.options.onRerunFailed),
            isRunning: Boolean(entry.running),
        });
    });
    panel.onDidDispose(() => {
        languageSub.dispose();
        messageSub.dispose();
        openVbaTestResultsPanels.delete(report.filePath);
        const subIdx = context.subscriptions.indexOf(panel);
        if (subIdx >= 0) {
            context.subscriptions.splice(subIdx, 1);
        }
    });
    panel.webview.html = renderVbaTestResultsHtml(report, {
        canRerunFailed: Boolean(options.onRerunFailed),
        isRunning: Boolean(entry.running),
    });
    context.subscriptions.push(panel);
    return panel;
}

export function setVbaTestResultsRunning(filePath: string, running: boolean): void {
    const entry = openVbaTestResultsPanels.get(filePath);
    if (!entry) {
        return;
    }
    entry.running = running;
    void entry.panel.webview.postMessage({ type: 'setRunning', running });
}

export function renderVbaTestResultsHtml(
    report: VbaTestRunReport,
    options: VbaTestResultsRenderOptions = {},
): string {
    const nonce = randomNonce();
    const summary = summarizeVbaTestRun(report);
    const selectionDescription = describeVbaTestSelection(report.discovery.selection);
    const timing = runTimingSummary(report);
    const rerunFailedCount = report.results.filter((result) => isRerunnableFailureStatus(result.status)).length;
    const canRerunFailed = Boolean(options.canRerunFailed && rerunFailedCount > 0);
    const isRunning = Boolean(options.isRunning);
    const rerunRunningAttrs = isRunning ? ' data-initial-running="true" disabled' : '';
    const rows = report.results.map((result, index) => `
        <tr class="${escapeAttr(result.status)}">
            <td><span class="status">${escapeHtml(statusLabel(result.status))}</span></td>
            <td>
                <button
                    class="testNameLink"
                    type="button"
                    data-open-test-index="${index}"
                    title="${escapeAttr(uiT('ui.webviews.vbaTestResults.openTestTitle', { qualifiedName: result.test.qualifiedName }))}"
                >${escapeHtml(result.test.qualifiedName)}</button>
                <div class="meta">${escapeHtml(`${result.test.moduleName}:${result.test.line}:${result.test.column}`)}</div>
            </td>
            <td class="tagCell">${testMetadataHtml(result.test.metadata)}</td>
            <td>${escapeHtml(uiT('ui.webviews.vbaTestResults.durationMs', { durationMs: result.durationMs }))}</td>
            <td class="detailsCell">${resultDetailsHtml(result)}</td>
        </tr>
    `).join('');

    let js = renderWebviewTemplate('assets/webview/vbaTestResults.js', {
        toastScript: WEBVIEW_TOAST_SCRIPT,
    });
    if (hasActiveUiMessages()) {
        js = js.replace(
            "|| 'XLIDE test action failed'",
            () => `|| ${scriptJson(uiT('ui.webviews.vbaTests.actionFailed'))}`,
        );
    }

    const slots: Readonly<Record<string, string>> = {
        HEAD: webviewHeadHtml(nonce, uiT('ui.webviews.vbaTestResults.title')),
        CSS: renderWebviewTemplate('assets/webview/vbaTestResults.css', {
            accentPalette: xlideAccentPaletteCss(),
            bodyCss: WEBVIEW_BODY_CSS,
            primaryButtonCss: WEBVIEW_PRIMARY_BUTTON_CSS,
            toastCss: WEBVIEW_TOAST_CSS,
        }),
        SUBTITLE: escapeHtml(
            selectionDescription
                ? `${report.projectName} - ${selectionDescription}`
                : report.projectName,
        ),
        STARTED_ISO: escapeAttr(timing.startedIso),
        STARTED_LABEL: escapeHtml(timing.startedLabel),
        STOPPED_ISO: escapeAttr(timing.stoppedIso),
        STOPPED_LABEL: escapeHtml(timing.stoppedLabel),
        ELAPSED: escapeHtml(uiT('ui.webviews.vbaTestResults.elapsedTotal', { durationMs: report.durationMs })),
        RERUN_ACTIONS: canRerunFailed ? `<div class="actions">
                    <button type="button" data-action="rerunFailed"${rerunRunningAttrs} title="${escapeAttr(uiT(
                        rerunFailedCount === 1
                            ? 'ui.webviews.vbaTestResults.rerunFailedTitleOne'
                            : 'ui.webviews.vbaTestResults.rerunFailedTitleMany',
                        { count: rerunFailedCount },
                    ))}">${escapeHtml(uiT('ui.webviews.vbaTestResults.rerunFailedButton', { count: rerunFailedCount }))}</button>
                </div>` : '',
        SUMMARY: renderSummary(summary),
        RESULTS: rows
            ? `<div class="tableWrap"><table aria-label="${escapeAttr(uiT('ui.webviews.vbaTestResults.tableAria'))}">
            <thead>
                <tr>
                    <th>${escapeHtml(uiT('ui.webviews.vbaTestResults.col.status'))}</th>
                    <th>${escapeHtml(uiT('ui.webviews.vbaTestResults.col.test'))}</th>
                    <th>${escapeHtml(uiT('ui.webviews.vbaTestResults.col.tags'))}</th>
                    <th>${escapeHtml(uiT('ui.webviews.vbaTestResults.col.duration'))}</th>
                    <th>${escapeHtml(uiT('ui.webviews.vbaTestResults.col.details'))}</th>
                </tr>
            </thead>
            <tbody>${rows}</tbody>
        </table></div>`
            : `<div class="empty">${escapeHtml(emptyResultsMessage(report, selectionDescription))}</div>`,
        CONTRACT: escapeHtml(report.discovery.contract),
        TOAST_HTML: WEBVIEW_TOAST_HTML,
        JS: js,
    };
    let html = renderWebviewTemplate('assets/webview/vbaTestResults.html', {
        head: '__XLIDE_SLOT_HEAD__',
        nonce,
        css: '__XLIDE_SLOT_CSS__',
        subtitle: '__XLIDE_SLOT_SUBTITLE__',
        startedIso: '__XLIDE_SLOT_STARTED_ISO__',
        startedLabel: '__XLIDE_SLOT_STARTED_LABEL__',
        stoppedIso: '__XLIDE_SLOT_STOPPED_ISO__',
        stoppedLabel: '__XLIDE_SLOT_STOPPED_LABEL__',
        elapsed: '__XLIDE_SLOT_ELAPSED__',
        rerunActions: '__XLIDE_SLOT_RERUN_ACTIONS__',
        summary: '__XLIDE_SLOT_SUMMARY__',
        results: '__XLIDE_SLOT_RESULTS__',
        contract: '__XLIDE_SLOT_CONTRACT__',
        toastHtml: '__XLIDE_SLOT_TOAST_HTML__',
        js: '__XLIDE_SLOT_JS__',
    }).replace('<html lang="en">', () => `<html lang="${escapeAttr(getActiveUiLanguage())}" dir="${getActiveUiTextDirection()}">`);
    if (hasActiveUiMessages()) {
        html = html
            .replace('<h1>XLIDE VBA Test Results</h1>', () => `<h1>${escapeHtml(uiT('ui.webviews.vbaTestResults.title'))}</h1>`)
            .replace('aria-label="Run timing"', () => `aria-label="${escapeAttr(uiT('ui.webviews.vbaTestResults.runTimingAria'))}"`)
            .replace('<span class="runTimingLabel">Started</span>', () => `<span class="runTimingLabel">${escapeHtml(uiT('ui.webviews.vbaTestResults.started'))}</span>`)
            .replace('<span class="runTimingLabel">Stopped</span>', () => `<span class="runTimingLabel">${escapeHtml(uiT('ui.webviews.vbaTestResults.stopped'))}</span>`)
            .replace('<span class="runTimingLabel">Elapsed</span>', () => `<span class="runTimingLabel">${escapeHtml(uiT('ui.webviews.vbaTestResults.elapsed'))}</span>`);
    }
    return html.replace(/__XLIDE_SLOT_([A-Z_]+)__/g, (whole, key: string) => (
        Object.prototype.hasOwnProperty.call(slots, key) ? slots[key] : whole
    ));
}

function emptyResultsMessage(report: VbaTestRunReport, selectionDescription: string): string {
    if (selectionDescription && report.discovery.unfilteredTestCount > 0) {
        return uiT('ui.webviews.vbaTestResults.emptyFiltered');
    }
    if (report.discovery.selection?.moduleName) {
        return uiT('ui.webviews.vbaTestResults.emptyModule', {
            moduleName: report.discovery.selection.moduleName,
        });
    }
    return uiT('ui.webviews.vbaTestResults.emptyProject');
}

function renderSummary(summary: VbaTestRunSummary): string {
    return `<section class="stats" aria-label="${escapeAttr(uiT('ui.webviews.vbaTestResults.summaryAria'))}">
        ${statHtml(summary.total, uiT('ui.webviews.vbaTestResults.stat.tests'))}
        ${statHtml(summary.passed, uiT('ui.webviews.vbaTestResults.stat.passed'))}
        ${statHtml(summary.failed, uiT('ui.webviews.vbaTestResults.stat.failed'))}
        ${statHtml(summary.timeout, uiT('ui.webviews.vbaTestResults.stat.timeout'))}
        ${statHtml(summary.hostError, uiT('ui.webviews.vbaTestResults.stat.hostErrors'))}
        ${statHtml(summary.skipped, uiT('ui.webviews.vbaTestResults.stat.skipped'))}
        ${statHtml(summary.xfail, uiT('ui.webviews.vbaTestResults.stat.xfail'))}
        ${statHtml(summary.xpass, uiT('ui.webviews.vbaTestResults.stat.xpass'))}
    </section>`;
}

function runTimingSummary(report: VbaTestRunReport): {
    startedLabel: string;
    startedIso: string;
    stoppedLabel: string;
    stoppedIso: string;
} {
    const startedAt = new Date(report.startedAt);
    if (!Number.isFinite(startedAt.getTime())) {
        const unknown = uiT('ui.webviews.vbaTestResults.unknownTime');
        return {
            startedLabel: unknown,
            startedIso: '',
            stoppedLabel: unknown,
            stoppedIso: '',
        };
    }
    const stoppedAt = new Date(startedAt.getTime() + Math.max(0, report.durationMs));
    const startedLabel = formatRunTimestamp(startedAt);
    // durationMs is normally finite, but a single non-finite value upstream would
    // make stoppedAt an Invalid Date and toISOString() throw, taking down the whole
    // panel render. Degrade the stopped fields to the started value instead.
    const stoppedFinite = Number.isFinite(stoppedAt.getTime());
    return {
        startedLabel,
        startedIso: startedAt.toISOString(),
        stoppedLabel: stoppedFinite ? formatRunTimestamp(stoppedAt) : startedLabel,
        stoppedIso: stoppedFinite ? stoppedAt.toISOString() : '',
    };
}

function formatRunTimestamp(value: Date): string {
    return value.toLocaleString(hasActiveUiMessages() ? getActiveUiLanguage() : undefined, {
        year: 'numeric',
        month: 'short',
        day: '2-digit',
        hour: '2-digit',
        minute: '2-digit',
        second: '2-digit',
    });
}

function statusLabel(status: string): string {
    switch (status) {
        case 'passed':
            return uiT('ui.webviews.vbaTestResults.status.passed');
        case 'failed':
            return uiT('ui.webviews.vbaTestResults.status.failed');
        case 'timeout':
            return uiT('ui.webviews.vbaTestResults.status.timeout');
        case 'host-error':
            return uiT('ui.webviews.vbaTestResults.status.hostError');
        case 'skipped':
            return uiT('ui.webviews.vbaTestResults.status.skipped');
        case 'xfail':
            return uiT('ui.webviews.vbaTestResults.status.xfail');
        case 'xpass':
            return uiT('ui.webviews.vbaTestResults.status.xpass');
        default:
            return status;
    }
}

function isRerunnableFailureStatus(status: string): boolean {
    return status === 'failed' ||
        status === 'timeout' ||
        status === 'host-error' ||
        status === 'xpass';
}

function testMetadataHtml(metadata: {
    tags: readonly string[];
    owner?: string;
    requirement?: string;
    timeoutMs?: number;
    expectedError?: number | 'any';
    skipReason?: string;
    xfailReason?: string;
}): string {
    const tags = [
        ...metadata.tags,
        metadata.owner ? `owner:${metadata.owner}` : '',
        metadata.requirement ? `req:${metadata.requirement}` : '',
        metadata.timeoutMs ? `timeout:${metadata.timeoutMs}ms` : '',
        metadata.expectedError ? `expected-error:${metadata.expectedError}` : '',
    ].filter(Boolean);
    if (tags.length === 0) {
        return '';
    }
    return `<div class="tagSet">${tags.map((tag) => `<span class="tag">${escapeHtml(tag)}</span>`).join('')}</div>`;
}

// result.error is already cleaned by the execution layer (vbaTestFailureMessages.ts).
function resultDetailsHtml(result: VbaTestRunItem): string {
    const details = result.error ? `<div class="errorMessage">${escapeHtml(result.error)}</div>` : '';
    const output = result.output?.length
        ? `<div class="testOutput"><div class="outputLabel">${escapeHtml(uiT('ui.webviews.vbaTestResults.outputLabel'))}</div>${result.output
            .map((line) => `<div class="outputLine">${escapeHtml(line)}</div>`)
            .join('')}</div>`
        : '';
    return `${details}${output}`;
}

