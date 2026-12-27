import { osPlatform } from './util/osPlatform';
import * as vscode from 'vscode';
import { MACRO_CONTAINER_GLOB } from './macroContainerUi';
import {
    onDidChangeXlideIgnore,
    registerXlideIgnoreWatcher,
} from './macroContainerDiscovery';
import * as path from 'path';
import { errorMessage } from './util/errors';
import { debounce } from './util/debounce';
import { ProjectExplorer } from './projectExplorer';
import { VbaOutlineProvider, revealOutlineSymbolInEditor } from './vbaOutlineView';
import {
    VbaRegionsProvider,
    revealRegionInEditor,
    runCopyRegionLocation,
    runCopyRegionName,
    runFoldAllVbaRegions,
    runGoToVbaRegion,
    runSurroundWithVbaRegion,
    runToggleFoldRegion,
    runUnfoldAllVbaRegions,
} from './vbaRegionsView';
import {
    VbaCodeTagsProvider,
    copyCodeTagLocation,
    copyCodeTagText,
    revealCodeTagInEditor,
} from './vbaCodeTagsView';
import { XLIDE_PQ_SCHEME, XlidePowerQueryFileSystemProvider } from './powerQuery/pqFileSystem';
import { registerPowerQueryLanguageProviders } from './powerQuery/mLanguageProviders';
import { registerPowerQueryCommands } from './powerQuery/pqEditorWebview';
import { disposeExcelPreviewSession } from './powerQuery/pqLivePreview';
import {
    isVbaDocument,
    XlideFileSystemProvider,
    XLIDE_SCHEME,
} from './xlideFileSystem';
import { XLIDE_VBA_LANGUAGE_ID } from './languageIds';
import { ProjectEngine } from './projectEngine';
import {
    analysisSourceForDocument,
    moduleLocationOfDocument,
    modulesWithNoTabLeft,
} from './vbaDocumentLocation';
import { readFolderAnnotation } from './vba/folderAnnotation';
import { splitVbaSource } from './vba/moduleSource';
import { setVb6CodePage } from './vba/vb6/vb6Project';
import { platformFeatures } from './platformFeatures';
import { registerCommands } from './commands';
import { registerVbaLanguageProviders } from './vbaLanguageProviders';
import { XlideStatusBar } from './statusBar';
import { OpenTargetStatusBar } from './openTargetStatusBar';
import { VbaCaretProcedureTracker } from './vbaCaretProcedure';
import { ExplorerFollow } from './explorerFollow';
import { registerXlideDirtyModuleBackups } from './xlideDirtyModuleBackups';
import { registerVbaEditorCommands } from './vbaEditorCommands';
import { registerXlideCommand } from './xlideCommandRegistration';
import { createRecordedOutputChannel } from './xlideOutputLog';
import { setHostCoordinationLog } from './officeWriteCoordinator';
import { setAnalysisFailureLog } from './analysisFailureLog';
import { registerXlideGlobalSettingsWebview } from './globalSettingsWebview';
import { registerXlideLocalization } from './localization';
import './uiI18nCatalog';
import { uiT } from './uiI18n';
import {
    setXlideGlobalSettingValue,
    xlideExplorerAutoExpandCollapseFromConfig,
    xlideExplorerMemberSortFromConfig,
    xlideExplorerViewFromConfig,
    xlideOutlineAutoExpandCollapseFromConfig,
    xlideOutlineFollowCursorFromConfig,
    xlideOutlineSortFromConfig,
    xlideVb6CodePageFromConfig,
    xlidePerformanceTraceFromConfig,
    type XlideExplorerMemberSort,
    type XlideExplorerView,
} from './globalSettings';
import { createExplorerViewSetter } from './explorerViewToggle';
import { AgentReviewDecorationProvider } from './agentReviewDecorations';
import { onDidChangePendingAgentReviews, pendingAgentReviewCount } from './xlideAgentDiff';
import { refreshProjectStateOnOutsideChange } from './projectModuleOperations';
import { watchWorkspaceProjectFiles } from './projectFileChanges';
import { watchOpenedProjects } from './projectTarget';
import { registerXlideSidebar } from './xlideSidebar';
import { setExtensionAssetRoot } from './extensionAssets';
import { setPerformanceTraceLogger } from './performanceTrace';
import { setProjectAnalysisWorker } from './vbaProjectWideAnalysis';
import { XLIDE_VBA_EDITOR_OVERRIDES } from './xlideVbaEditorOverrides';

// ---------------------------------------------------------------------------
// Activation
// ---------------------------------------------------------------------------

export function activate(context: vscode.ExtensionContext): void {
    // Bundled assets (assets/**) resolve against the installed extension root,
    // not the src/ tree (see extensionAssets.ts).
    setExtensionAssetRoot(context.extensionUri.fsPath);
    const out = createRecordedOutputChannel(vscode.window.createOutputChannel('XLIDE'));
    setPerformanceTraceLogger(
        (line) => out.appendLine(line),
        () => xlidePerformanceTraceFromConfig(vscode.workspace.getConfiguration('xlide')).value,
    );
    // Route Excel-coordination traces (file-system save path, shared module
    // operations) to the XLIDE output channel.
    setHostCoordinationLog((line) => out.appendLine(line));
    setAnalysisFailureLog((line) => out.appendLine(line));
    out.appendLine('XLIDE activating...');

    // Dev-only commands stay out of the command palette unless the extension
    // host is running in Development mode (see menus.commandPalette).
    void vscode.commands.executeCommand(
        'setContext',
        'xlide.devMode',
        context.extensionMode === vscode.ExtensionMode.Development,
    );

    // Commands that need a shell, a local Office install or a git binary are
    // not registered in the browser (see platformFeatures.ts), so they are
    // kept out of the palette too rather than appearing and failing.
    void vscode.commands.executeCommand('setContext', 'xlide.isWeb', platformFeatures.name === 'web');
    out.appendLine(`XLIDE platform: ${platformFeatures.name}`);

    void platformFeatures.cleanupStaleTempDirs()
        .then((cleanup) => {
            if (cleanup && (cleanup.deleted > 0 || cleanup.failed > 0)) {
                out.appendLine(
                    `VBA test temp cleanup: scanned=${cleanup.scanned} deleted=${cleanup.deleted} failed=${cleanup.failed}`,
                );
            }
        })
        .catch((err) => {
            const message = errorMessage(err);
            out.appendLine(`VBA test temp cleanup skipped: ${message}`);
        });

    const bridge = new ProjectEngine(context, out);
    const fsProvider = new XlideFileSystemProvider(bridge);
    const pqFsProvider = new XlidePowerQueryFileSystemProvider(bridge, (line) => out.appendLine(line));
    platformFeatures.registerDesigners(context, bridge);
    // Modules that differ from the last commit, for the tree's `M`/`A` marks.
    // Computed from git and the engine's own parse of the committed workbook,
    // once per change, and only for the projects the tree has drawn. A
    // workspace with no git to ask gets marks that are always absent.
    const gitMarks = platformFeatures.createChangeMarks(bridge, (line) => out.appendLine(line));
    const explorer = new ProjectExplorer(bridge, out, gitMarks, context.extensionUri);
    // One answer to "which procedure is the caret in", shared by the status bar
    // and the tree so the two never disagree.
    const caret = new VbaCaretProcedureTracker();
    const statusBar = new XlideStatusBar(caret);
    // Where the Open in Office Application keys go; there is no Office to
    // open in a browser, so no keys and no item there.
    const openTargetStatusBar = platformFeatures.name === 'web'
        ? undefined
        : new OpenTargetStatusBar(context.workspaceState);
    // The project engine runs in-process: there is no backend to install,
    // start, probe, or recover, so nothing gates the tree or the sidebar.
    const sidebar = registerXlideSidebar({
        workspaceState: context.workspaceState,
        offersMcpEditMirror: platformFeatures.name === 'desktop',
    });
    sidebar.refresh();

    // Keep reference outside subscriptions for post-start auto-expand and reveal.
    const treeView = vscode.window.createTreeView('xlide.explorer', {
        treeDataProvider: explorer,
        showCollapseAll: true,
    });
    explorer.attachTreeView(treeView);
    context.subscriptions.push(
        pqFsProvider,
        vscode.workspace.registerFileSystemProvider(XLIDE_PQ_SCHEME, pqFsProvider, { isCaseSensitive: false }),
        pqFsProvider.onDidSaveQuery(({ projectPath }) => explorer.refreshPowerQueries(projectPath)),
        ...registerPowerQueryLanguageProviders(bridge, {
            onDidSaveQuery: pqFsProvider.onDidSaveQuery,
            onDidNotifyQueryChanged: pqFsProvider.onDidNotifyQueryChanged,
        }),
        ...registerPowerQueryCommands(bridge, explorer, pqFsProvider, (line) => out.appendLine(line)),
    );

    // Dedicated XLIDE Outline view: renders the active VBA module's members
    // with the exact same official-Codicon base glyphs, italic `fx` Functions,
    // and color-coded padlock visibility overlays as the XLIDE tree (VS Code's
    // built-in Outline DocumentSymbol API does not support custom SVGs).
    const outlineProvider = new VbaOutlineProvider(context.extensionUri);
    const outlineView = vscode.window.createTreeView('xlide.outline', {
        treeDataProvider: outlineProvider,
        showCollapseAll: true,
    });
    outlineProvider.attachTreeView(outlineView);

    const regionsProvider = new VbaRegionsProvider();
    const regionsView = vscode.window.createTreeView('xlide.regions', {
        treeDataProvider: regionsProvider,
        showCollapseAll: true,
    });
    regionsProvider.attachTreeView(regionsView);

    const tagsProvider = new VbaCodeTagsProvider();
    const tagsView = vscode.window.createTreeView('xlide.tags', {
        treeDataProvider: tagsProvider,
        showCollapseAll: true,
    });
    tagsProvider.attachTreeView(tagsView);
    // What the tree shows, for the integration suite: nothing in the API says
    // which rows are expanded. Never registered in an installed extension.
    if (context.extensionMode !== vscode.ExtensionMode.Production) {
        context.subscriptions.push(
            vscode.commands.registerCommand('xlide.dev.explorerViewState', () => explorer.probeViewState()),
            vscode.commands.registerCommand('xlide.dev.focusExplorerRow', (row: string) => explorer.focusRowForTest(row)),
        );
    }

    // Agent edits awaiting review: coloured and badged rows, and a count on
    // the view itself, which shows on the Explorer icon while it is closed.
    const agentReviewDecorations = new AgentReviewDecorationProvider(gitMarks);
    const showPendingAgentReviewCount = (): void => {
        const count = pendingAgentReviewCount();
        treeView.badge = count === 0
            ? undefined
            : {
                value: count,
                tooltip: count === 1
                    ? uiT('ui.extension.agentReviewOne')
                    : uiT('ui.extension.agentReviewMany', { count }),
            };
        // The Keep All and Revert All buttons above the tree show while there
        // is something to decide.
        void vscode.commands.executeCommand('setContext', 'xlide.agentReviewsPending', count > 0);
    };
    showPendingAgentReviewCount();
    context.subscriptions.push(
        agentReviewDecorations,
        vscode.window.registerFileDecorationProvider(agentReviewDecorations),
        onDidChangePendingAgentReviews(showPendingAgentReviewCount),
        gitMarks,
        gitMarks.onDidChange((projectPath) => explorer.refreshGitMarks(projectPath)),
        ...platformFeatures.watchRepositories(gitMarks),
    );

    // The Tree / Folders buttons above the explorer are the setting, so the
    // button, the settings page, and settings.json all say the same thing.
    // The buttons key off XLIDE's own context rather than the setting, so they
    // still agree with the tree in a window that cannot write the setting.
    const applyExplorerView = (view?: XlideExplorerView): void => {
        const next = view ?? xlideExplorerViewFromConfig(vscode.workspace.getConfiguration('xlide')).value;
        explorer.setView(next);
        void vscode.commands.executeCommand('setContext', 'xlide.explorerView', next);
    };
    applyExplorerView();
    const applyExplorerMemberSort = (): void => {
        explorer.setMemberSort(xlideExplorerMemberSortFromConfig(vscode.workspace.getConfiguration('xlide')).value);
    };
    applyExplorerMemberSort();
    const applyOutlineSort = (): void => {
        outlineProvider.setSortOrder(xlideOutlineSortFromConfig(vscode.workspace.getConfiguration('xlide')).value);
    };
    applyOutlineSort();
    const applyOutlineFollowCursor = (): void => {
        const enabled = xlideOutlineFollowCursorFromConfig(vscode.workspace.getConfiguration('xlide')).value;
        outlineProvider.setFollowCursor(enabled);
        void vscode.commands.executeCommand('setContext', 'xlide.outlineFollowCursor', enabled);
    };
    applyOutlineFollowCursor();
    const applyOutlineAutoExpandCollapse = (): void => {
        const enabled = xlideOutlineAutoExpandCollapseFromConfig(vscode.workspace.getConfiguration('xlide')).value;
        outlineProvider.setAutoExpandCollapse(enabled);
        void vscode.commands.executeCommand('setContext', 'xlide.outlineAutoExpandCollapse', enabled);
    };
    applyOutlineAutoExpandCollapse();

    // The code page VB6 files are read and written in (issue #205): the
    // setting when it names one, else the machine's own.
    const applyVb6CodePage = (): void => {
        const page = Number(xlideVb6CodePageFromConfig(vscode.workspace.getConfiguration('xlide')).value);
        setVb6CodePage(Number.isInteger(page) && page > 0 ? page : undefined);
    };
    applyVb6CodePage();
    context.subscriptions.push(vscode.workspace.onDidChangeConfiguration((e) => {
        if (e.affectsConfiguration('xlide.vb6.codePage')) {
            applyVb6CodePage();
            explorer.refresh();
        }
    }));

    const setExplorerView = createExplorerViewSetter({
        applyView: applyExplorerView,
        persist: (view) => setXlideGlobalSettingValue(
            vscode.workspace.getConfiguration('xlide'),
            'explorer.view',
            view,
        ),
        log: (line) => out.appendLine(line),
        warnPersistFailed: () => {
            const reloadBtn = uiT('ui.extension.reloadWindow');
            void vscode.window.showWarningMessage(
                uiT('ui.extension.explorerViewPersistWarning'),
                reloadBtn,
            ).then((choice) => {
                if (choice === reloadBtn) {
                    void vscode.commands.executeCommand('workbench.action.reloadWindow');
                }
            });
        },
    });

    // VBA language services: syntax-aware symbol index + providers. The
    // analysis worker keeps full diagnostic passes off the extension-host
    // thread; if it cannot start, diagnostics fall back to in-host analysis.
    const analysisWorkerClient = platformFeatures.createAnalysisWorker(
        path.join(context.extensionPath, 'out', 'analysisWorker.js'),
        (line: string) => out.appendLine(line),
    );
    if (analysisWorkerClient) {
        context.subscriptions.push(new vscode.Disposable(() => {
            setProjectAnalysisWorker(undefined);
            analysisWorkerClient.dispose();
        }));
    }
    // Analyze Workbook (the command, the agent tool, and the support bundle's
    // anonymized report) rides the same worker so a large module's analysis
    // never blocks the host mid-command.
    setProjectAnalysisWorker(analysisWorkerClient);
    // Early error findings must not wait behind project/semantic analysis.
    const errorWorkerClient = platformFeatures.createAnalysisWorker(
        path.join(context.extensionPath, 'out', 'analysisWorker.js'),
        (line: string) => out.appendLine(`Errors: ${line}`),
    );
    if (errorWorkerClient) {
        context.subscriptions.push(new vscode.Disposable(() => errorWorkerClient.dispose()));
    }
    const { index: vbaIndex, projectIndexService, refreshDiagnostics } = registerVbaLanguageProviders(
        context,
        bridge,
        analysisWorkerClient,
        (line: string) => out.appendLine(line),
        errorWorkerClient,
    );
    const localization = registerXlideLocalization({
        context,
        log: (line: string) => out.appendLine(line),
        onMessagesApplied: (messages) => {
            analysisWorkerClient?.setMessages?.(messages);
            errorWorkerClient?.setMessages?.(messages);
            refreshDiagnostics();
            explorer.refresh();
            outlineProvider.refresh();
            regionsProvider.refresh();
            tagsProvider.refresh();
            sidebar.refresh();
            statusBar.refresh();
            openTargetStatusBar?.refresh();
            showPendingAgentReviewCount();
        },
    });
    context.subscriptions.push(...localization.disposables);
    registerVbaEditorCommands(context);
    registerXlideVbaLanguageSync(context, out);
    void ensureXlideVbaEditorOverrides(out);

    // Register the explorer/palette commands up front in their own subscription
    // batch, isolated in a try/catch. The tree view above is created
    // independently, so if any other registration later in activation throws,
    // the tree would stay clickable while its commands were missing - surfacing
    // as "command 'xlide.openModule' not found" until the window is reloaded.
    // Registering commands first (and not letting one failure abort the rest)
    // keeps that from happening.
    try {
        context.subscriptions.push(
            ...registerCommands(context, bridge, explorer, fsProvider, out, vbaIndex, projectIndexService),
        );
    } catch (err) {
        out.appendLine(
            'XLIDE: command registration failed during activation: '
            + errorMessage(err),
        );
    }

    // Register the virtual filesystem resiliently too. openModule opens
    // xlide-vba:// documents through this provider, so if a stale re-activation
    // has already registered the scheme, letting registerFileSystemProvider throw
    // would abort the rest of activation and strand the tree with "no provider
    // for xlide-vba://..." - the same failure class as the command registration
    // above, just with a different symptom ("cannot open module").
    context.subscriptions.push(fsProvider);
    try {
        context.subscriptions.push(
            vscode.workspace.registerFileSystemProvider(XLIDE_SCHEME, fsProvider, {
                isCaseSensitive: osPlatform() !== 'win32',
                isReadonly: false,
            }),
        );
    } catch (err) {
        out.appendLine(
            'XLIDE: filesystem provider registration failed (already registered?): '
            + errorMessage(err),
        );
    }

    context.subscriptions.push(
        out,

        registerXlideDirtyModuleBackups(context, out),

        treeView,
        explorer,
        outlineView,
        outlineProvider,
        regionsView,
        regionsProvider,
        tagsView,
        tagsProvider,
        registerXlideCommand('xlide.outline.revealSymbol', revealOutlineSymbolInEditor),
        registerXlideCommand('xlide.regions.revealRegion', revealRegionInEditor),
        registerXlideCommand('xlide.regions.toggleScope', () => {
            regionsProvider.toggleScope();
        }),
        registerXlideCommand('xlide.regions.toggleFold', runToggleFoldRegion),
        registerXlideCommand('xlide.regions.copyLocation', runCopyRegionLocation),
        registerXlideCommand('xlide.regions.copyName', runCopyRegionName),
        registerXlideCommand('xlide.foldAllRegions', runFoldAllVbaRegions),
        registerXlideCommand('xlide.unfoldAllRegions', runUnfoldAllVbaRegions),
        registerXlideCommand('xlide.goToRegion', runGoToVbaRegion),
        registerXlideCommand('xlide.surroundWithRegion', runSurroundWithVbaRegion),
        registerXlideCommand('xlide.tags.revealTag', revealCodeTagInEditor),
        registerXlideCommand('xlide.tags.cycleGroupMode', () => {
            tagsProvider.cycleGroupMode();
        }),
        registerXlideCommand('xlide.tags.toggleScope', () => {
            tagsProvider.toggleScope();
        }),
        registerXlideCommand('xlide.tags.refresh', () => {
            tagsProvider.refresh();
        }),
        registerXlideCommand('xlide.tags.copyLocation', copyCodeTagLocation),
        registerXlideCommand('xlide.tags.copyText', copyCodeTagText),

        // The tree follows the editor: the module being edited open, the
        // others folded, and the caret's procedure selected. Every input
        // only asks for a pass, and a newer request overtakes an older one
        // (see explorerFollow.ts).
        new ExplorerFollow({
            explorer,
            treeView,
            caret,
            enabled: () => xlideExplorerAutoExpandCollapseFromConfig(vscode.workspace.getConfiguration('xlide')).value,
            modulesClosedBy: (event) => event.closed.length === 0 ? [] : modulesWithNoTabLeft(
                event.closed,
                () => vscode.window.tabGroups.all.flatMap((group) => group.tabs),
            ),
        }),

        // The Tree / Folders buttons, which write the setting rather than a
        // second piece of state that could disagree with it.
        registerXlideCommand('xlide.explorer.showTree', () => setExplorerView('tree')),
        registerXlideCommand('xlide.explorer.showFolders', () => setExplorerView('folders')),
        // The member order, picked from a list and kept in the setting.
        registerXlideCommand('xlide.explorer.sortMembers', async () => {
            const current = explorer.memberSort;
            const choices: Array<vscode.QuickPickItem & { sort: XlideExplorerMemberSort }> = [
                { sort: 'code', label: uiT('ui.extension.sort.asInCode'), description: uiT('ui.extension.sort.asInCodeDescription') },
                { sort: 'name', label: uiT('ui.extension.sort.byName') },
                { sort: 'kind', label: uiT('ui.extension.sort.byKind'), description: uiT('ui.extension.sort.byKindExplorerDescription') },
                { sort: 'visibility', label: uiT('ui.extension.sort.byVisibility'), description: uiT('ui.extension.sort.byVisibilityDescription') },
            ];
            for (const choice of choices) {
                if (choice.sort === current) { choice.label = `$(check) ${choice.label}`; }
            }
            const picked = await vscode.window.showQuickPick(choices, { placeHolder: uiT('ui.extension.sort.explorerPlaceholder') });
            if (!picked || picked.sort === current) { return; }
            explorer.setMemberSort(picked.sort);
            try {
                await setXlideGlobalSettingValue(vscode.workspace.getConfiguration('xlide'), 'explorer.memberSort', picked.sort);
            } catch (err) {
                out.appendLine(`Explorer member order set to ${picked.sort} for this window only: ${errorMessage(err)}`);
            }
        }),
        registerXlideCommand('xlide.outline.sort', async () => {
            const current = outlineProvider.sortOrder;
            const choices: Array<vscode.QuickPickItem & { sort: XlideExplorerMemberSort }> = [
                { sort: 'code', label: uiT('ui.extension.sort.asInCode'), description: uiT('ui.extension.sort.asInCodeDescription') },
                { sort: 'name', label: uiT('ui.extension.sort.byName') },
                { sort: 'kind', label: uiT('ui.extension.sort.byKind'), description: uiT('ui.extension.sort.byKindOutlineDescription') },
                { sort: 'visibility', label: uiT('ui.extension.sort.byVisibility'), description: uiT('ui.extension.sort.byVisibilityDescription') },
            ];
            for (const choice of choices) {
                if (choice.sort === current) { choice.label = `$(check) ${choice.label}`; }
            }
            const picked = await vscode.window.showQuickPick(choices, { placeHolder: uiT('ui.extension.sort.outlinePlaceholder') });
            if (!picked || picked.sort === current) { return; }
            outlineProvider.setSortOrder(picked.sort);
            try {
                await setXlideGlobalSettingValue(vscode.workspace.getConfiguration('xlide'), 'outline.sort', picked.sort);
            } catch (err) {
                out.appendLine(`Outline symbol order set to ${picked.sort} for this window only: ${errorMessage(err)}`);
            }
        }),
        registerXlideCommand('xlide.outline.toggleFollowCursor', async () => {
            const next = !outlineProvider.followCursor;
            outlineProvider.setFollowCursor(next);
            void vscode.commands.executeCommand('setContext', 'xlide.outlineFollowCursor', next);
            try {
                await setXlideGlobalSettingValue(vscode.workspace.getConfiguration('xlide'), 'outline.followCursor', next);
            } catch (err) {
                out.appendLine(`Outline follow cursor set to ${next} for this window only: ${errorMessage(err)}`);
            }
        }),
        registerXlideCommand('xlide.outline.toggleAutoExpandCollapse', async () => {
            const next = !outlineProvider.autoExpandCollapse;
            outlineProvider.setAutoExpandCollapse(next);
            void vscode.commands.executeCommand('setContext', 'xlide.outlineAutoExpandCollapse', next);
            try {
                await setXlideGlobalSettingValue(
                    vscode.workspace.getConfiguration('xlide'),
                    'outline.autoExpandCollapse',
                    next,
                );
            } catch (err) {
                out.appendLine(`Outline auto-expand set to ${next} for this window only: ${errorMessage(err)}`);
            }
        }),
        vscode.workspace.onDidChangeConfiguration((e) => {
            if (e.affectsConfiguration('xlide.explorer.view')) {
                applyExplorerView();
            }
            if (e.affectsConfiguration('xlide.explorer.memberSort')) {
                applyExplorerMemberSort();
            }
            if (e.affectsConfiguration('xlide.outline.sort')) {
                applyOutlineSort();
            }
            if (e.affectsConfiguration('xlide.outline.followCursor')) {
                applyOutlineFollowCursor();
            }
            if (e.affectsConfiguration('xlide.outline.autoExpandCollapse')) {
                applyOutlineAutoExpandCollapse();
            }
        }),

        // Watch .xlideignore files so the explorer, sidebar, status bar, and
        // agent tools pick up changes immediately.
        registerXlideIgnoreWatcher(),
        onDidChangeXlideIgnore(() => explorer.refresh()),

        // Refresh the explorer when macro-container files are added or removed
        // Debounced so rapid file-system events (save storms) coalesce into one refresh.
        (() => {
            const debouncedRefresh = debounce(() => explorer.refresh(), 200);
            const watcher = vscode.workspace.createFileSystemWatcher(MACRO_CONTAINER_GLOB);
            const xlsxWatcher = vscode.workspace.createFileSystemWatcher('**/*.xlsx');
            const createSubscription = watcher.onDidCreate(debouncedRefresh);
            const deleteSubscription = watcher.onDidDelete(debouncedRefresh);
            const xlsxCreateSub = xlsxWatcher.onDidCreate(debouncedRefresh);
            const xlsxDeleteSub = xlsxWatcher.onDidDelete(debouncedRefresh);
            const xlsxChangeSub = xlsxWatcher.onDidChange((uri) => {
                explorer.refreshPowerQueries(uri.fsPath);
            });
            // A save from Excel or another window changes what differs from
            // HEAD, and can move its shapes; the marks and the shape rows
            // follow the file, not only XLIDE's own writes.
            const changeSubscription = watcher.onDidChange((uri) => {
                gitMarks.invalidate(uri.fsPath);
                explorer.refreshShapes(uri.fsPath);
            });
            return new vscode.Disposable(() => {
                debouncedRefresh.dispose();
                createSubscription.dispose();
                deleteSubscription.dispose();
                changeSubscription.dispose();
                watcher.dispose();
                xlsxCreateSub.dispose();
                xlsxDeleteSub.dispose();
                xlsxChangeSub.dispose();
                xlsxWatcher.dispose();
            });
        })(),

        // Show the XLIDE output channel (used by the explorer welcome view).
        registerXlideCommand('xlide.showOutput', () => {
            out.show(true);
        }),

        caret,

        ...sidebar.disposables,
        registerXlideGlobalSettingsWebview(out),
        ...platformFeatures.registerAgentTools(context, bridge, explorer, fsProvider, vbaIndex, (line) => out.appendLine(line), pqFsProvider),
        // The MCP server's edits, reported to a loopback port, shown the way
        // the tools' own writes are (see mcpEditMirror.ts).
        ...platformFeatures.mirrorMcpEdits(context, bridge, explorer, (line) => out.appendLine(line)),

        statusBar,
        ...(openTargetStatusBar ? [openTargetStatusBar] : []),
        bridge,
    );

    const updateModuleSourceMetadata = (projectPath: string, moduleName: string, source: string,
        fromEditor = true): void => {
        explorer.setModuleFolder(projectPath, moduleName, readFolderAnnotation(source).folder);
        // Only document modules use code presence for sheet placement. Avoid
        // splitting every standard module's source on each debounced edit.
        const node = explorer.getModuleNode(projectPath, moduleName);
        if (!node || node.moduleType === 'document') {
            explorer.setModuleCodePresence(projectPath, moduleName, splitVbaSource(source).body.trim().length > 0,
                { fromEditor });
        }
    };

    // When the symbol index updates (e.g. after a rename or save), refresh
    // the matching module's sub list in the explorer so renamed procedures
    // appear immediately. A module an agent or a command rewrote can have a
    // different @Folder annotation, so the folder layout follows it too.
    context.subscriptions.push(
        vbaIndex.onDidChange(({ projectPath, moduleName }) => {
            if (!projectPath || !moduleName) {
                explorer.refresh();
                return;
            }
            gitMarks.invalidate(projectPath);
            explorer.refreshModuleSubs(projectPath, moduleName);
            const source = vbaIndex.peekModule(projectPath, moduleName)?.source;
            if (source !== undefined) {
                updateModuleSourceMetadata(projectPath, moduleName, source, false);
            }
        }),

        // The VBE saved the workbook, or git replaced it: when its VBA changed,
        // what XLIDE read from it is read again, as after its own writes. Open
        // module documents follow through the file system provider.
        refreshProjectStateOnOutsideChange({ bridge, explorer, vbaIndex }),

        // What notices such a save for a project with nothing of it open,
        // which is every project the user is only looking at in the tree.
        watchWorkspaceProjectFiles(),

        // Remembers which project was last worked in, so a keybinding pressed
        // with the focus somewhere else still knows what "the project" means.
        watchOpenedProjects(),

        // The folder layout follows the open editor, not the file on disk: an
        // annotation edited in a module moves it while you type. Debounced,
        // since this reads the module text and a keystroke is not a folder.
        (() => {
            const pending = new Map<string, vscode.TextDocument>();
            const flush = debounce(() => {
                for (const document of pending.values()) {
                    if (document.isClosed) { continue; }
                    const location = moduleLocationOfDocument(document);
                    if (!location) { continue; }
                    updateModuleSourceMetadata(location.projectPath, location.moduleName, analysisSourceForDocument(document));
                }
                pending.clear();
            }, 300);
            const changed = vscode.workspace.onDidChangeTextDocument((e) => {
                if (!moduleLocationOfDocument(e.document)) { return; }
                pending.set(e.document.uri.toString(), e.document);
                flush();
            });
            // With the editor closed the container is the truth again, whether
            // the edit was saved into it or thrown away.
            const closed = vscode.workspace.onDidCloseTextDocument((document) => {
                pending.delete(document.uri.toString());
                const location = moduleLocationOfDocument(document);
                if (location) {
                    explorer.forgetModuleFolder(location.projectPath, location.moduleName);
                }
            });
            return new vscode.Disposable(() => {
                flush.dispose();
                changed.dispose();
                closed.dispose();
            });
        })(),
    );

    // Item 7: Auto-expand the first project so modules are visible. Listing
    // projects only globs the workspace; expanding the first one performs the
    // first bridge call, which lazy-starts the backend. Workspaces without
    // Excel workbooks (or with the explorer hidden) never open a workbook.
    if (treeView.visible) {
        const autoExpandTimer = setTimeout(() => {
            if (!treeView.visible) { return; }
            void explorer.warmProjectCache().then(firstNode => {
                if (firstNode && treeView.visible) {
                    // Returned, not fired and forgotten: a reveal that cannot
                    // place the node rejects, and the catch below is the only
                    // thing standing between that and an unhandled rejection.
                    return treeView.reveal(firstNode, { select: false, focus: false, expand: true });
                }
                return undefined;
            }).catch((err: unknown) => out.appendLine(
                `XLIDE auto-expand failed: ${errorMessage(err)}`,
            ));
        }, 250);
        context.subscriptions.push(new vscode.Disposable(() => clearTimeout(autoExpandTimer)));
    }
}

export async function deactivate(): Promise<void> {
    platformFeatures.disposeActiveSessions();
    await disposeExcelPreviewSession();
}

interface ConfigurationLanguageInspect<T> {
    globalLanguageValue?: T;
    workspaceLanguageValue?: T;
    workspaceFolderLanguageValue?: T;
}

function languageOverrideValue<T>(
    inspected: ConfigurationLanguageInspect<T> | undefined,
): T | undefined {
    return inspected?.workspaceFolderLanguageValue
        ?? inspected?.workspaceLanguageValue
        ?? inspected?.globalLanguageValue;
}

/**
 * Extension configuration defaults lose to a user's global editor settings.
 * Shape the XLIDE minimap into a clean rail while preserving explicit
 * [xlide-vba] choices, except for the stale hidden-rail values written by an
 * earlier development build.
 */
async function ensureXlideVbaEditorOverrides(out: vscode.OutputChannel): Promise<void> {
    const config = vscode.workspace.getConfiguration('editor', { languageId: XLIDE_VBA_LANGUAGE_ID });
    const staleHiddenRail =
        languageOverrideValue<boolean>(config.inspect('minimap.enabled')) === false &&
        languageOverrideValue<number>(config.inspect('overviewRulerLanes')) === 0;
    for (const override of XLIDE_VBA_EDITOR_OVERRIDES) {
        const inspected = config.inspect(override.key);
        const hasLanguageOverride = languageOverrideValue(inspected) !== undefined;
        if (hasLanguageOverride && !staleHiddenRail) {
            continue;
        }
        if (config.get(override.key) === override.value) {
            continue;
        }
        try {
            await config.update(override.key, override.value, vscode.ConfigurationTarget.Global, true);
            out.appendLine(`Set editor.${override.key}=${override.value} for [${XLIDE_VBA_LANGUAGE_ID}].`);
        } catch (err) {
            const message = errorMessage(err);
            out.appendLine(`Could not set editor.${override.key} for [${XLIDE_VBA_LANGUAGE_ID}]: ${message}`);
        }
    }
}

function registerXlideVbaLanguageSync(context: vscode.ExtensionContext, out: vscode.OutputChannel): void {
    const syncDocument = (document: vscode.TextDocument): void => {
        // A form's markup is XML, which Open Form Markup sets; forcing it to
        // VBA the moment its editor showed undid that.
        if (document.uri.scheme !== XLIDE_SCHEME || !isVbaDocument(document)
            || document.languageId === XLIDE_VBA_LANGUAGE_ID) {
            return;
        }
        void Promise.resolve(vscode.languages.setTextDocumentLanguage(document, XLIDE_VBA_LANGUAGE_ID))
            .catch((err: Error) => {
                out.appendLine(`Could not set XLIDE VBA language for ${document.uri.toString()}: ${err.message}`);
            });
    };

    for (const document of vscode.workspace.textDocuments) {
        syncDocument(document);
    }

    context.subscriptions.push(
        vscode.workspace.onDidOpenTextDocument(syncDocument),
        vscode.window.onDidChangeVisibleTextEditors((editors) => {
            for (const editor of editors) {
                syncDocument(editor.document);
            }
        }),
    );
}

