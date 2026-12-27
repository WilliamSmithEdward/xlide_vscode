import * as fs from 'node:fs';
import * as path from 'node:path';
import * as vm from 'node:vm';
import * as vscode from 'vscode';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import {
    computeProjectHealthStats,
    openProjectHealthInspector,
    PROJECT_HEALTH_CANONICAL_MESSAGES,
    renderProjectHealthHtml,
    type ProjectHealthInspectorData,
} from '../../src/projectHealthWebview';
import { formatComplexityReport, type ProcedureComplexity } from '../../src/vbaProjectComplexity';
import { notifyUiLanguageChanged, resetUiMessages, setUiMessages } from '../../src/uiI18n';

function sampleProcedures(): ProcedureComplexity[] {
    return [
        {
            project: 'Book.xlsm',
            module: 'ModBilling',
            procedure: 'ProcessInvoices',
            line: 14,
            loc: 145,
            params: 6,
            complexity: 18,
            maxNesting: 5,
            rating: 'high',
        },
        {
            project: 'Book.xlsm',
            module: 'ModBilling',
            procedure: 'ValidateRow',
            line: 170,
            loc: 65,
            params: 3,
            complexity: 9,
            maxNesting: 3,
            rating: 'warn',
        },
        {
            project: 'Book.xlsm',
            module: 'ModUtils',
            procedure: 'TrimLabel',
            line: 5,
            loc: 8,
            params: 1,
            complexity: 1,
            maxNesting: 0,
            rating: 'ok',
        },
    ];
}

function sampleData(overrides: Partial<ProjectHealthInspectorData> = {}): ProjectHealthInspectorData {
    return {
        filePath: 'C:/work/Book.xlsm',
        projectName: 'Book.xlsm',
        procedures: sampleProcedures(),
        missingOptionExplicit: [
            { project: 'Book.xlsm', module: 'ModLegacy', source: 'Sub Run()\nEnd Sub\n' },
            { project: 'Book.xlsm', module: 'Sheet1', source: 'Sub Click()\nEnd Sub\n' },
        ],
        ...overrides,
    };
}

function fakeWebviewPanel(): vscode.WebviewPanel & {
    visible: boolean;
    disposePanel: () => void;
    emitMessage: (message: unknown) => Promise<void>;
} {
    let disposeHandler: (() => void) | undefined;
    let messageHandler: ((message: unknown) => unknown) | undefined;
    return {
        title: '',
        visible: true,
        viewColumn: vscode.ViewColumn.Active,
        webview: {
            cspSource: 'test-csp',
            html: '',
            postMessage: vi.fn(async () => true),
            onDidReceiveMessage: vi.fn((handler: (message: unknown) => unknown) => {
                messageHandler = handler;
                return { dispose: vi.fn() };
            }),
        },
        reveal: vi.fn(),
        onDidChangeViewState: vi.fn(() => ({ dispose: vi.fn() })),
        onDidDispose: vi.fn((handler: () => void) => {
            disposeHandler = handler;
            return { dispose: vi.fn() };
        }),
        disposePanel: () => disposeHandler?.(),
        emitMessage: async (message: unknown) => {
            await messageHandler?.(message);
        },
    } as unknown as vscode.WebviewPanel & {
        visible: boolean;
        disposePanel: () => void;
        emitMessage: (message: unknown) => Promise<void>;
    };
}

function extractScriptBlocks(html: string): Array<{ isJson: boolean; id: string | null; body: string }> {
    const scripts: Array<{ isJson: boolean; id: string | null; body: string }> = [];
    const re = /<script\b([^>]*)>([\s\S]*?)<\/script>/gi;
    let match: RegExpExecArray | null;
    while ((match = re.exec(html)) !== null) {
        const attrs = match[1];
        const isJson = /\btype\s*=\s*["']application\/json["']/i.test(attrs);
        const idMatch = /\bid\s*=\s*["']([^"']+)["']/i.exec(attrs);
        scripts.push({ isJson, id: idMatch ? idMatch[1] : null, body: match[2] });
    }
    return scripts;
}

describe('project health & complexity webview', () => {
    beforeEach(() => {
        vi.clearAllMocks();
        resetUiMessages();
    });

    afterEach(() => {
        resetUiMessages();
    });

    it('computes summary statistics for populated and empty projects', () => {
        const populated = computeProjectHealthStats(sampleData());
        expect(populated).toEqual({
            procedureCount: 3,
            highRiskCount: 1,
            warningCount: 1,
            okCount: 1,
            missingOptionExplicitCount: 2,
            averageComplexity: 9.3,
            averageComplexityLabel: '9.3',
        });

        const empty = computeProjectHealthStats(
            sampleData({ procedures: [], missingOptionExplicit: [] }),
        );
        expect(empty).toEqual({
            procedureCount: 0,
            highRiskCount: 0,
            warningCount: 0,
            okCount: 0,
            missingOptionExplicitCount: 0,
            averageComplexity: 0,
            averageComplexityLabel: '0.0',
        });
    });

    it('renders StarfallCSS HTML with strict CSP, valid scripts, stats, and sortable procedure table', () => {
        const html = renderProjectHealthHtml(
            sampleData({
                projectName: 'Budget <2026>.xlsm',
                procedures: [
                    ...sampleProcedures(),
                    {
                        project: 'Budget <2026>.xlsm',
                        module: 'Mod<Safe>',
                        procedure: 'Check&Run',
                        line: 12,
                        loc: 10,
                        params: 2,
                        complexity: 2,
                        maxNesting: 1,
                        rating: 'ok',
                    },
                ],
            }),
        );

        expect(html).toContain('<html lang="en" dir="ltr">');
        expect(html).toContain('<body data-sf="xlide-health-page">');
        expect(html).toContain("default-src 'none'; style-src 'nonce-");
        expect(html).toContain('XLIDE Project Health &amp; Complexity');
        expect(html).toContain('Budget &lt;2026&gt;.xlsm');
        expect(html).toContain('Mod&lt;Safe&gt;');
        expect(html).toContain('Check&amp;Run');
        expect(html).toContain('window.xlideWebview');
        expect(html).toContain('id="toast" data-sf="xlide-toast"');

        // Summary stats
        expect(html).toContain('<strong data-sf="@value">4</strong><span data-sf="@label">Procedures</span>');
        expect(html).toContain('<strong data-sf="@value">1</strong><span data-sf="@label">High Risk</span>');
        expect(html).toContain('<strong data-sf="@value">1</strong><span data-sf="@label">Warnings</span>');
        expect(html).toContain(
            '<strong data-sf="@value">2</strong><span data-sf="@label">Missing Option Explicit</span>',
        );
        expect(html).toContain('<strong data-sf="@value">7.5</strong><span data-sf="@label">Avg Complexity</span>');

        // Sortable column headers with aria-sort
        expect(html).toContain('data-sort="module"');
        expect(html).toContain('data-sort="procedure"');
        expect(html).toContain('data-sort="line"');
        expect(html).toContain('data-sort="complexity"');
        expect(html).toContain('aria-sort="descending"');
        expect(html).toContain('data-sort="maxNesting"');
        expect(html).toContain('data-sort="loc"');
        expect(html).toContain('data-sort="params"');
        expect(html).toContain('data-sort="rating"');

        // Colored rating badges
        expect(html).toContain('data-sf="xlide-badge pill error">High</span>');
        expect(html).toContain('data-sf="xlide-badge pill warn">Warning</span>');
        expect(html).toContain('data-sf="xlide-badge pill success">OK</span>');

        // Zero inline event handlers and zero double-escaped HTML entities in markup
        const markup = html
            .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '')
            .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, '');
        expect(markup).not.toMatch(/\son[a-z]+\s*=/i);
        expect(/&amp;(?:quot|apos|lt|gt|amp|#\d+|#x[0-9a-f]+);/i.test(markup)).toBe(false);

        // Validate every JSON and JS script block parses cleanly
        const scripts = extractScriptBlocks(html);
        const modelScript = scripts.find((s) => s.id === 'xlide-model');
        const i18nScript = scripts.find((s) => s.id === 'xlide-i18n');
        expect(modelScript?.isJson).toBe(true);
        expect(i18nScript?.isJson).toBe(true);
        expect(() => JSON.parse(modelScript!.body)).not.toThrow();
        expect(() => JSON.parse(i18nScript!.body)).not.toThrow();

        const jsScripts = scripts.filter((s) => !s.isJson);
        expect(jsScripts.length).toBeGreaterThanOrEqual(3);
        for (const s of jsScripts) {
            expect(() => new vm.Script(s.body)).not.toThrow();
        }
    });

    it('renders rating filter pills, module dropdown options, and search box', () => {
        const html = renderProjectHealthHtml(sampleData());

        expect(html).toContain('data-rating-filter="all" aria-pressed="true"');
        expect(html).toContain('data-rating-filter="high" aria-pressed="false"');
        expect(html).toContain('data-rating-filter="warn" aria-pressed="false"');
        expect(html).toContain('data-rating-filter="ok" aria-pressed="false"');
        expect(html).toContain('<option value="all">All modules</option>');
        expect(html).toContain('<option value="ModBilling">ModBilling</option>');
        expect(html).toContain('<option value="ModUtils">ModUtils</option>');
        expect(html).toContain('id="searchInput" type="search"');
        expect(html).toContain('3 of 3 shown');
    });

    it('shows the missing Option Explicit banner when modules are affected and hides it when none are', () => {
        const withMissing = renderProjectHealthHtml(sampleData());
        expect(withMissing).toContain('id="missingOptionExplicitSection"');
        expect(withMissing).not.toMatch(/id="missingOptionExplicitSection"[^>]*\bhidden\b/);
        expect(withMissing).toContain('Missing Option Explicit (2)');
        expect(withMissing).toContain('data-open-module="ModLegacy" data-open-line="1"');
        expect(withMissing).toContain('data-open-module="Sheet1" data-open-line="1"');
        expect(withMissing).toContain('id="fixOptionExplicitBtn"');
        expect(withMissing).toContain('Fix Missing Option Explicit');

        const withoutMissing = renderProjectHealthHtml(sampleData({ missingOptionExplicit: [] }));
        expect(withoutMissing).toMatch(/id="missingOptionExplicitSection"[^>]*\bhidden\b/);
        expect(withoutMissing).toMatch(/id="fixOptionExplicitBtn"[^>]*\bdisabled\b/);
    });

    it('renders clean empty state when no procedures exist', () => {
        const html = renderProjectHealthHtml(sampleData({ procedures: [], missingOptionExplicit: [] }));

        expect(html).toContain('No VBA procedures found in this project.');
        expect(html).toContain('0 of 0 shown');
        expect(html).toContain('<strong data-sf="@value">0.0</strong><span data-sf="@label">Avg Complexity</span>');
    });

    it('renders RTL dir attribute and localized text when an RTL language is active', () => {
        setUiMessages(
            {
                'ui.webviews.projectHealth.title': 'صحة المشروع وتعقيده في XLIDE',
                'ui.webviews.projectHealth.refresh': 'تحديث',
                'ui.webviews.projectHealth.emptyNoProcedures': 'لا توجد إجراءات VBA في هذا المشروع.',
            },
            'ar',
        );

        const html = renderProjectHealthHtml(sampleData({ procedures: [], missingOptionExplicit: [] }));

        expect(html).toContain('<html lang="ar" dir="rtl">');
        expect(html).toContain('صحة المشروع وتعقيده في XLIDE');
        expect(html).toContain('>تحديث</button>');
        expect(html).toContain('لا توجد إجراءات VBA في هذا المشروع.');
    });

    it('reuses a singleton panel per project and refreshes on language change', () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;

        const first = openProjectHealthInspector(context, sampleData());
        const second = openProjectHealthInspector(
            context,
            sampleData({ procedures: sampleProcedures().slice(0, 1) }),
        );

        expect(first).toBe(second);
        expect(vscode.window.createWebviewPanel).toHaveBeenCalledTimes(1);
        expect(vscode.window.createWebviewPanel).toHaveBeenCalledWith(
            'xlideProjectHealth',
            'XLIDE Project Health: Book.xlsm',
            vscode.ViewColumn.Active,
            expect.objectContaining({
                enableScripts: true,
                localResourceRoots: [],
                retainContextWhenHidden: true,
            }),
        );
        expect(panel.reveal).toHaveBeenCalledWith(vscode.ViewColumn.Active);
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'model',
            model: expect.objectContaining({
                projectName: 'Book.xlsm',
                stats: expect.objectContaining({ procedureCount: 1 }),
            }),
        });

        setUiMessages({ 'ui.webviews.projectHealth.panelTitle': 'صحة XLIDE: {projectName}' }, 'ar');
        notifyUiLanguageChanged();
        expect(panel.title).toBe('صحة XLIDE: Book.xlsm');
        expect(panel.webview.html).toContain('<html lang="ar" dir="rtl">');

        panel.disposePanel();
        expect(context.subscriptions).toHaveLength(0);
    });

    it('handles openProcedure messages for procedure rows and missing Option Explicit badges', async () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;
        const onOpenProcedure = vi.fn(async () => undefined);

        openProjectHealthInspector(context, sampleData(), { onOpenProcedure });
        await panel.emitMessage({ type: 'openProcedure', moduleName: 'ModBilling', line: 14 });
        await panel.emitMessage({ type: 'openProcedure', moduleName: 'ModLegacy', line: 1 });
        await panel.emitMessage({ type: 'openProcedure', moduleName: 'ModUtils', line: -5 });

        expect(onOpenProcedure).toHaveBeenNthCalledWith(1, 'ModBilling', 14);
        expect(onOpenProcedure).toHaveBeenNthCalledWith(2, 'ModLegacy', 1);
        expect(onOpenProcedure).toHaveBeenNthCalledWith(3, 'ModUtils', 1);
        panel.disposePanel();
    });

    it('handles fixOptionExplicit messages with toast feedback and refreshes model', async () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;
        const onFixOptionExplicit = vi.fn(async () => ({ fixed: 2, failed: 0 }));
        const onRefresh = vi.fn(async () => ({
            procedures: sampleProcedures(),
            missingOptionExplicit: [],
        }));

        openProjectHealthInspector(context, sampleData(), { onFixOptionExplicit, onRefresh });
        await panel.emitMessage({ type: 'fixOptionExplicit' });

        expect(onFixOptionExplicit).toHaveBeenCalledWith(['ModLegacy', 'Sheet1']);
        expect(onRefresh).toHaveBeenCalledTimes(1);
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'busy',
            action: 'fixOptionExplicit',
            running: true,
        });
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'toast',
            message: 'Added Option Explicit to 2 module(s).',
        });
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'model',
            model: expect.objectContaining({
                missingOptionExplicit: [],
                stats: expect.objectContaining({ missingOptionExplicitCount: 0 }),
            }),
        });
        expect(panel.webview.postMessage).toHaveBeenLastCalledWith({
            type: 'busy',
            action: 'fixOptionExplicit',
            running: false,
        });

        // Partial failure feedback when targeting explicit modules
        onFixOptionExplicit.mockResolvedValueOnce({ fixed: 1, failed: 1 });
        await panel.emitMessage({ type: 'fixOptionExplicit', moduleNames: ['ModA', 'ModB'] });
        expect(onFixOptionExplicit).toHaveBeenLastCalledWith(['ModA', 'ModB']);
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'toast',
            message: 'Added Option Explicit to 1 module(s); 1 failed.',
        });

        panel.disposePanel();
    });

    it('copies Markdown and CSV complexity reports to clipboard and posts toast confirmation', async () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;
        const data = sampleData();

        openProjectHealthInspector(context, data);
        await panel.emitMessage({ type: 'copyReport', format: 'markdown' });
        expect(vscode.env.clipboard.writeText).toHaveBeenLastCalledWith(
            formatComplexityReport(data.procedures, 'markdown'),
        );
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'toast',
            message: 'Copied Markdown complexity report to clipboard.',
        });

        await panel.emitMessage({ type: 'copyReport', format: 'csv' });
        expect(vscode.env.clipboard.writeText).toHaveBeenLastCalledWith(
            formatComplexityReport(data.procedures, 'csv'),
        );
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'toast',
            message: 'Copied CSV complexity report to clipboard.',
        });

        panel.disposePanel();
    });

    it('refreshes metrics via onRefresh and updates subsequent copyReport output', async () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;
        const refreshedProcedures = sampleProcedures().slice(0, 1);
        const onRefresh = vi.fn(async () => ({
            procedures: refreshedProcedures,
            missingOptionExplicit: [],
        }));

        openProjectHealthInspector(context, sampleData(), { onRefresh });
        await panel.emitMessage({ type: 'refresh' });

        expect(onRefresh).toHaveBeenCalledTimes(1);
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'model',
            model: expect.objectContaining({
                stats: expect.objectContaining({ procedureCount: 1, missingOptionExplicitCount: 0 }),
            }),
        });

        await panel.emitMessage({ type: 'copyReport', format: 'csv' });
        expect(vscode.env.clipboard.writeText).toHaveBeenLastCalledWith(
            formatComplexityReport(refreshedProcedures, 'csv'),
        );

        panel.disposePanel();
    });

    it('declares every literal uiT key used in projectHealthWebview.ts with no positional placeholders or em dashes', () => {
        const source = fs.readFileSync(
            path.resolve(__dirname, '../../src/projectHealthWebview.ts'),
            'utf8',
        );
        const usedKeys = new Set<string>();
        for (const match of source.matchAll(/\buiT\(\s*(['"])([^'"]+)\1/g)) {
            usedKeys.add(match[2]);
        }

        const declaredKeys = new Set(Object.keys(PROJECT_HEALTH_CANONICAL_MESSAGES));
        expect([...usedKeys].filter((k) => !declaredKeys.has(k))).toEqual([]);
        expect([...declaredKeys].filter((k) => !usedKeys.has(k))).toEqual([]);

        for (const [key, value] of Object.entries(PROJECT_HEALTH_CANONICAL_MESSAGES)) {
            expect(value.trim().length, `empty value for ${key}`).toBeGreaterThan(0);
            expect(/\{\d+\}/.test(value), `positional placeholder in ${key}`).toBe(false);
            expect(value.includes('\u2014'), `em dash in ${key}`).toBe(false);
        }
    });
});
