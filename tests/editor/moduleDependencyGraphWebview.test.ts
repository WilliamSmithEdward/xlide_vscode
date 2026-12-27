import * as vscode from 'vscode';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
    buildModuleDependencyGraph,
    formatDependencyGraphMermaid,
    type ModuleDependencyGraph,
} from '../../src/vbaCallGraph';
import {
    computeModuleDependencyGraphStats,
    hasOpenModuleDependencyGraphPanels,
    openModuleDependencyGraph,
    renderModuleDependencyGraphHtml,
    retargetOpenModuleDependencyGraph,
    type ModuleDependencyGraphData,
} from '../../src/moduleDependencyGraphWebview';
import { notifyUiLanguageChanged, resetUiMessages, setUiMessages, uiT } from '../../src/uiI18n';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

function sampleGraphWithCycle(): ModuleDependencyGraph {
    return buildModuleDependencyGraph([
        {
            module: 'ModMain',
            source: [
                'Public Sub RunAll()',
                '    ModA.StepA',
                '    ModUtil.LogMsg',
                '    ModHub.Process',
                'End Sub',
            ].join('\n'),
        },
        {
            module: 'ModA',
            source: [
                'Public Sub StepA()',
                '    ModB.StepB',
                '    ModHub.Process',
                'End Sub',
            ].join('\n'),
        },
        {
            module: 'ModB',
            source: [
                'Public Sub StepB()',
                '    ModA.StepA',
                '    ModHub.Process',
                'End Sub',
            ].join('\n'),
        },
        {
            module: 'ModHub',
            source: [
                'Public Sub Process()',
                '    ModUtil.LogMsg',
                'End Sub',
            ].join('\n'),
        },
        {
            module: 'ModUtil',
            source: 'Public Sub LogMsg()\nEnd Sub',
        },
        {
            module: 'ModUnused',
            source: 'Public Sub Standalone()\nEnd Sub',
        },
    ]);
}

function acyclicGraph(): ModuleDependencyGraph {
    return buildModuleDependencyGraph([
        {
            module: 'Entry',
            source: 'Public Sub Start()\n    Helper.Work\nEnd Sub',
        },
        {
            module: 'Helper',
            source: 'Public Sub Work()\nEnd Sub',
        },
    ]);
}

function emptyGraph(): ModuleDependencyGraph {
    return { nodes: [], edges: [], cycles: [] };
}

function dataFixture(
    graph: ModuleDependencyGraph = sampleGraphWithCycle(),
    overrides: Partial<ModuleDependencyGraphData> = {},
): ModuleDependencyGraphData {
    return {
        filePath: 'C:/work/Finance.xlsm',
        projectName: 'Finance.xlsm',
        graph,
        mermaid: formatDependencyGraphMermaid(graph),
        ...overrides,
    };
}

describe('module dependency graph webview', () => {
    beforeEach(() => {
        vi.clearAllMocks();
        resetUiMessages();
    });

    afterEach(() => {
        resetUiMessages();
    });

    it('renders StarfallCSS HTML, strict CSP, stats bar, and cycle banner', () => {
        const data = dataFixture();
        const stats = computeModuleDependencyGraphStats(data.graph);
        expect(stats).toEqual({
            moduleCount: 6,
            edgeCount: 8,
            callCount: 8,
            cycleCount: 1,
            hubCount: 2,
            isolatedCount: 1,
        });

        const html = renderModuleDependencyGraphHtml(data);

        expect(html).toContain('<html lang="en" dir="ltr">');
        expect(html).toContain('<body data-sf="xlide-dep-graph-page">');
        expect(html).toContain("default-src 'none'; style-src 'nonce-");
        expect(html).toContain("script-src 'nonce-");
        expect(html).toContain('id="xlide-model"');
        expect(html).toContain('id="xlide-i18n"');
        expect(html).toContain('window.xlideWebview');
        expect(html).toContain('id="toast"');
        expect(html).toContain('id="layoutLayered"');
        expect(html).toContain('id="layoutCircular"');
        expect(html).toContain('id="hideIsolated"');
        expect(html).toContain('id="moduleSearch"');
        expect(html).toContain('id="zoomFit"');
        expect(html).toContain('id="inspector"');
        expect(html).toContain('class="stat statAlert" data-sf="xlide-stat" data-alert="true"');
        expect(html).toContain('id="cycleBanner"');
        expect(html).not.toContain('id="cycleBanner" aria-label="' + uiT('ui.webviews.depGraph.cycleBannerAria') + '" hidden');
        expect(html).toContain('data-cycle-module="ModA"');
        expect(html).toContain('data-cycle-module="ModB"');
        expect(html).not.toMatch(/<[a-z][^>]*\sstyle=/i);
    });

    it('hides the cycle banner and omits cycle alert styling when there are no cycles', () => {
        const data = dataFixture(acyclicGraph());
        const html = renderModuleDependencyGraphHtml(data, { canRefresh: false });

        expect(html).not.toContain('class="stat statAlert"');
        expect(html).not.toContain('data-alert="true"');
        expect(html).toContain('id="cycleBanner"');
        expect(html).toMatch(/id="cycleBanner"[^>]*hidden/);
        expect(html).toMatch(/id="cyclesOnly"[^>]*disabled/);
        expect(html).toMatch(/id="refreshGraph"[^>]*disabled/);
    });

    it('renders the empty graph state cleanly', () => {
        const data = dataFixture(emptyGraph(), { mermaid: 'flowchart LR' });
        const html = renderModuleDependencyGraphHtml(data);

        expect(html).toContain('data-sf="xlide-empty"');
        expect(html).toContain(uiT('ui.webviews.depGraph.emptyGraph'));
        expect(html).toMatch(/id="cycleBanner"[^>]*hidden/);
        expect(html).toContain('"moduleCount":0');
    });

    it('sets dir="rtl" and applies localized UI strings for RTL languages', () => {
        setUiMessages(
            {
                'ui.webviews.depGraph.title': 'مخطط اعتماديات الوحدات',
                'ui.webviews.depGraph.panelTitle': 'مخطط XLIDE: {projectName}',
                'ui.webviews.depGraph.stat.modules': 'الوحدات',
                'ui.webviews.depGraph.copyMermaid': 'نسخ Mermaid',
            },
            'ar',
        );

        const html = renderModuleDependencyGraphHtml(dataFixture(acyclicGraph()));

        expect(html).toContain('<html lang="ar" dir="rtl">');
        expect(html).toContain('<title>مخطط XLIDE: Finance.xlsm</title>');
        expect(html).toContain('<h1>مخطط اعتماديات الوحدات</h1>');
        expect(html).toContain('الوحدات');
        expect(html).toContain('نسخ Mermaid');
    });

    it('escapes HTML and script-closing sequences in project and module names', () => {
        const trickyGraph = buildModuleDependencyGraph([
            { module: 'ModSafe', source: 'Public Sub Test()\nEnd Sub' },
        ]);
        const data = dataFixture(trickyGraph, {
            projectName: '</script><img src=x onerror=alert(1)>',
        });

        const html = renderModuleDependencyGraphHtml(data);

        expect(html).not.toContain('<img src=x onerror=alert(1)>');
        expect(html).toContain('&lt;/script&gt;&lt;img src=x onerror=alert(1)&gt;');
        expect(html).toContain('\\u003c/script>');
    });

    it('reuses a singleton panel per project and reveals it on repeat opens', () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;

        const first = openModuleDependencyGraph(context, dataFixture());
        const second = openModuleDependencyGraph(context, dataFixture(acyclicGraph()));

        expect(first).toBe(second);
        expect(vscode.window.createWebviewPanel).toHaveBeenCalledTimes(1);
        expect(vscode.window.createWebviewPanel).toHaveBeenCalledWith(
            'xlideModuleDependencyGraph',
            uiT('ui.webviews.depGraph.panelTitle', { projectName: 'Finance.xlsm' }),
            vscode.ViewColumn.Active,
            {
                enableScripts: true,
                localResourceRoots: [],
                retainContextWhenHidden: true,
            },
        );
        expect(panel.reveal).toHaveBeenCalledWith(vscode.ViewColumn.Active);
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'model',
            model: expect.objectContaining({
                projectName: 'Finance.xlsm',
                stats: expect.objectContaining({ moduleCount: 2, cycleCount: 0 }),
            }),
        });

        panel.disposePanel();
        expect(context.subscriptions).toHaveLength(0);
    });

    it('handles openModule, copyMermaid, and refresh messages', async () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;

        const onOpenModule = vi.fn(async () => undefined);
        const updatedGraph = acyclicGraph();
        const updatedMermaid = formatDependencyGraphMermaid(updatedGraph);
        const onRefresh = vi.fn(async () => ({
            graph: updatedGraph,
            mermaid: updatedMermaid,
        }));

        const initial = dataFixture();
        openModuleDependencyGraph(context, initial, { onOpenModule, onRefresh });
        const receive = vi.mocked(panel.webview.onDidReceiveMessage).mock.calls[0][0];

        await receive({ type: 'openModule', moduleName: 'ModA' });
        await receive({ type: 'openModule', moduleName: '   ' });
        expect(onOpenModule).toHaveBeenCalledTimes(1);
        expect(onOpenModule).toHaveBeenCalledWith('ModA');

        await receive({ type: 'copyMermaid' });
        expect(vscode.env.clipboard.writeText).toHaveBeenCalledWith(initial.mermaid);
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'toast',
            message: uiT('ui.webviews.depGraph.copiedMermaid'),
        });

        await receive({ type: 'refresh' });
        expect(onRefresh).toHaveBeenCalledTimes(1);
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'refreshing',
            refreshing: true,
        });
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'model',
            model: expect.objectContaining({
                stats: expect.objectContaining({ moduleCount: 2, edgeCount: 1, cycleCount: 0 }),
            }),
        });
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'toast',
            message: uiT('ui.webviews.depGraph.refreshed'),
        });
        expect(panel.webview.postMessage).toHaveBeenLastCalledWith({
            type: 'refreshing',
            refreshing: false,
        });

        await receive({ type: 'copyMermaid' });
        expect(vscode.env.clipboard.writeText).toHaveBeenLastCalledWith(updatedMermaid);

        panel.disposePanel();
    });

    it('reports refresh errors cleanly and resets refreshing state', async () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;
        const onRefresh = vi.fn(async () => {
            throw new Error('Project closed');
        });

        openModuleDependencyGraph(context, dataFixture(), { onRefresh });
        const receive = vi.mocked(panel.webview.onDidReceiveMessage).mock.calls[0][0];

        await receive({ type: 'refresh' });

        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'refreshing',
            refreshing: true,
        });
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'refreshing',
            refreshing: false,
        });
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'error',
            error: 'Project closed',
        });

        panel.disposePanel();
    });

    it('re-renders panel HTML and title when UI language changes', () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;

        openModuleDependencyGraph(context, dataFixture(acyclicGraph()));
        expect(panel.webview.html).toContain('<html lang="en" dir="ltr">');

        setUiMessages(
            {
                'ui.webviews.depGraph.panelTitle': 'الاعتماديات: {projectName}',
                'ui.webviews.depGraph.title': 'مخطط الوحدات',
            },
            'ar',
        );
        notifyUiLanguageChanged();

        expect(panel.title).toBe('الاعتماديات: Finance.xlsm');
        expect(panel.webview.html).toContain('<html lang="ar" dir="rtl">');
        expect(panel.webview.html).toContain('<h1>مخطط الوحدات</h1>');

        panel.disposePanel();
    });

    it('retargets an open panel in place on Target File switch without stealing focus', async () => {
        let messageHandler: ((msg: unknown) => Promise<void> | void) | undefined;
        const panel = fakeWebviewPanel();
        vi.mocked(panel.webview.onDidReceiveMessage).mockImplementation((cb) => {
            messageHandler = cb;
            return { dispose: vi.fn() };
        });
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;
        const openA = vi.fn(async () => undefined);
        const openB = vi.fn(async () => undefined);

        openModuleDependencyGraph(
            context,
            dataFixture(acyclicGraph(), { filePath: 'C:/work/BookA.xlsm', projectName: 'BookA.xlsm' }),
            { onOpenModule: openA },
        );
        expect(hasOpenModuleDependencyGraphPanels()).toBe(true);
        expect(panel.title).toBe('XLIDE Dependency Graph: BookA.xlsm');

        const retargeted = await retargetOpenModuleDependencyGraph(
            dataFixture(sampleGraphWithCycle(), { filePath: 'C:/work/BookB.xlsm', projectName: 'BookB.xlsm' }),
            { onOpenModule: openB },
        );
        expect(retargeted).toBe(true);
        expect(panel.title).toBe('XLIDE Dependency Graph: BookB.xlsm');
        expect(panel.reveal).not.toHaveBeenCalled();
        expect(panel.webview.postMessage).toHaveBeenCalledWith(
            expect.objectContaining({
                type: 'model',
                model: expect.objectContaining({ projectName: 'BookB.xlsm' }),
            }),
        );

        await messageHandler?.({ type: 'openModule', moduleName: 'ModHub' });
        expect(openB).toHaveBeenCalledWith('ModHub');
        expect(openA).not.toHaveBeenCalled();

        // Leaf driver ModMain (inDegree 0, outDegree 3) is not classified as a Hub
        const byMod = new Map(sampleGraphWithCycle().nodes.map((n) => [n.module, n]));
        expect(byMod.get('ModMain')?.isHub).toBe(false);
        expect(byMod.get('ModHub')?.isHub).toBe(true);

        panel.disposePanel();
        expect(hasOpenModuleDependencyGraphPanels()).toBe(false);
    });
});

function fakeWebviewPanel(): vscode.WebviewPanel & { disposePanel: () => void } {
    let disposeHandler: (() => void) | undefined;
    return {
        title: '',
        visible: true,
        viewColumn: vscode.ViewColumn.Active,
        webview: {
            cspSource: 'test-csp',
            html: '',
            postMessage: vi.fn(async () => true),
            onDidReceiveMessage: vi.fn(() => ({ dispose: vi.fn() })),
        },
        reveal: vi.fn(),
        onDidChangeViewState: vi.fn(() => ({ dispose: vi.fn() })),
        onDidDispose: vi.fn((handler: () => void) => {
            disposeHandler = handler;
            return { dispose: vi.fn() };
        }),
        disposePanel: () => disposeHandler?.(),
    } as unknown as vscode.WebviewPanel & { disposePanel: () => void };
}
