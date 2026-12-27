import * as vscode from 'vscode';
import * as path from 'path';
import {
    decodeModuleUri,
    sameProjectPath,
    activeLocalVbaEditor,
    projectIdentityKey,
} from '../xlideFileSystem';
import {
    describeVbaTestSelection,
    discoverProjectVbaTests,
    summarizeVbaTestTags,
    summarizeVbaTestRun,
    type VbaTestCase,
    type VbaTestRunItem,
    type VbaTestRunReport,
    type VbaTestSelectionOptions,
} from '../vbaTestRunner';
import { type VbaTestRunOptions } from '../vbaTestExecution';
import { executeVbaTestRun } from '../vbaTestRunPipeline';
import { openVbaTestResults, setVbaTestResultsRunning } from '../vbaTestResultsWebview';
import { checkOfficeComAvailability } from '../officeComAvailability';
import { officeHostForPath } from '../officeHostApps';
import {
    hasOpenVbaTestsPanels,
    openVbaTestsPanel,
    retargetOpenVbaTestsPanel,
    type VbaTestsPanelOptions,
    type VbaTestsRunFilterRequest,
    type VbaTestsRunSelectedRequest,
    type VbaTestSupportStatusModel,
    type VbaTestsPanelModel,
} from '../vbaTestsWebview';
import { onDidChangeSelectedTargetProject } from '../projectTarget';
import {
    normalizeVbaTestSupportModuleSource,
    XLIDE_ASSERT_MODULE_NAME,
    XLIDE_ASSERT_MODULE_SOURCE,
} from '../vbaTestSupportModule';
import { findVbaTestSupportModule, getVbaTestSupportStatus } from '../vbaTestSupportStatus';
import { registerXlideCommand } from '../xlideCommandRegistration';
import { recordXlideWriteAuditEvent as recordWriteAudit } from '../xlideWriteAudit';
import { writeProjectModule } from '../projectModuleOperations';
import type { XlideNode } from '../projectExplorer';
import { errorMessage } from '../util/errors';
import {
    logChangeSummary,
    procedureNameAtCursor,
    resolveProjectPath,
    showAnalysisSourceDocument,
    type CommandDeps,
    outputLogger,
    openModuleDocument,
} from './shared';
import { uiT } from '../uiI18n';
import '../uiI18nCommandsCatalog';

interface VbaTestLastFailedRun {
    testIds: string[];
    tests: Array<{
        id: string;
        qualifiedName: string;
        status: VbaTestRunItem['status'];
    }>;
}

const VBA_TEST_RERUN_FAILED_STATUSES = new Set<VbaTestRunItem['status']>([
    'failed',
    'timeout',
    'host-error',
    'xpass',
]);

export function registerVbaTestCommands(deps: CommandDeps): vscode.Disposable[] {
    const { context, bridge, explorer, out } = deps;
    const lastFailedVbaTestRuns = new Map<string, VbaTestLastFailedRun>();

    const log = outputLogger(out);

    function updateLastFailedVbaTestRun(report: VbaTestRunReport): void {
        const failed = report.results
            .filter((result) => VBA_TEST_RERUN_FAILED_STATUSES.has(result.status))
            .map((result) => ({
                id: result.test.id,
                qualifiedName: result.test.qualifiedName,
                status: result.status,
            }));
        const key = projectIdentityKey(report.filePath);
        if (failed.length === 0) {
            lastFailedVbaTestRuns.delete(key);
            return;
        }
        lastFailedVbaTestRuns.set(key, {
            testIds: failed.map((test) => test.id),
            tests: failed,
        });
    }

    function lastFailedRunForProject(filePath: string): VbaTestLastFailedRun | undefined {
        return lastFailedVbaTestRuns.get(projectIdentityKey(filePath));
    }

    async function rerunFailedVbaTestsForProject(filePath: string, failFast?: boolean): Promise<void> {
        const failed = lastFailedRunForProject(filePath);
        if (!failed || failed.testIds.length === 0) {
            void vscode.window.showInformationMessage(
                uiT('ui.commands.vbaTest.noFailedToRerun', { name: path.basename(filePath) }),
            );
            return;
        }
        await runVbaTestsForProject(filePath, {
            selection: {
                testIds: failed.testIds,
            },
            ...(failFast !== undefined ? { failFast } : {}),
        });
    }

    async function openVbaTestCase(filePath: string, test: VbaTestCase): Promise<void> {
        const doc = await openModuleDocument(filePath, test.moduleName);
        const editor = await showAnalysisSourceDocument(doc);
        const line = Math.max(0, test.line - 1);
        const column = Math.max(0, test.column - 1);
        const position = new vscode.Position(line, column);
        editor.selection = new vscode.Selection(position, position);
        editor.revealRange(new vscode.Range(position, position), vscode.TextEditorRevealType.InCenterIfOutsideViewport);
    }

    async function runVbaTestsForProject(
        filePath: string,
        options: VbaTestRunOptions = {},
    ): Promise<void> {
        const name = path.basename(filePath);
        const selectionDescription = describeVbaTestSelection(options.selection);
        let resultsPanelRunning = false;
        try {
            const result = await executeVbaTestRun(bridge, filePath, {
                ...options,
                log,
                runTests: (run) => {
                    resultsPanelRunning = true;
                    setVbaTestResultsRunning(filePath, true);
                    return vscode.window.withProgress(
                        {
                            location: vscode.ProgressLocation.Notification,
                            title: selectionDescription
                                ? uiT('ui.commands.vbaTest.runningWithScopeProgress', {
                                    scope: selectionDescription,
                                    name,
                                })
                                : uiT('ui.commands.vbaTest.runningProgress', { name }),
                            cancellable: false,
                        },
                        (progress) => run(progress),
                    );
                },
            });
            if (result.kind === 'blocked-support') {
                openVbaTestsForProject(filePath);
                void vscode.window.showWarningMessage(
                    uiT('ui.commands.vbaTest.installSupportFirst', { name }),
                );
                return;
            }
            if (result.kind === 'blocked-com') {
                openVbaTestsForProject(filePath);
                void vscode.window.showWarningMessage(
                    uiT('ui.commands.vbaTest.comBlockedWarning', { description: result.runtime.description }),
                );
                return;
            }
            if (result.kind === 'blocked-busy') {
                void vscode.window.showWarningMessage(
                    uiT('ui.commands.vbaTest.alreadyInProgress', { activeRun: result.activeRunDescription }),
                );
                return;
            }
            const { report } = result.execution;
            log(`[runVbaTests] Report JSON:\n${JSON.stringify(report, null, 2)}`);
            if (result.artifacts.ok) {
                const { artifacts, settings } = result.artifacts;
                log(`[runVbaTests] Artifacts written to ${artifacts.runDirectory}`);
                log(`[runVbaTests] CI status written to ${artifacts.statusPath}`);
                log(`[runVbaTests] Artifact settings source folder=${settings.artifactFolderSource} retention=${settings.artifactRetentionSource}`);
            } else {
                log(`[runVbaTests] Artifact write failed: ${result.artifacts.error}`);
                void vscode.window.showWarningMessage(
                    uiT('ui.commands.vbaTest.artifactWriteFailed', { error: result.artifacts.error }),
                );
            }
            updateLastFailedVbaTestRun(report);
            openVbaTestResults(context, report, {
                onRerunFailed: () => rerunFailedVbaTestsForProject(filePath),
                onOpenTest: (test) => openVbaTestCase(filePath, test),
            });
            showVbaTestRunOutcome(report);
        } catch (err) {
            const msg = errorMessage(err);
            log(`[runVbaTests] FAILED: ${msg}`);
            vscode.window.showErrorMessage(uiT('ui.commands.vbaTest.runFailedError', { error: msg }));
        } finally {
            if (resultsPanelRunning) {
                setVbaTestResultsRunning(filePath, false);
            }
        }
    }

    function vbaTestsPanelOptionsForProject(filePath: string): VbaTestsPanelOptions {
        return {
            getModel: () => vbaTestsPanelModel(filePath),
            onInstallSupport: async () => {
                await installVbaTestSupportModule(filePath);
            },
            onRunAll: async (request) => {
                await runVbaTestsForProject(filePath, { failFast: request.failFast });
            },
            onRunWithFilters: async (filters) => {
                await runVbaTestsForProject(filePath, vbaTestRunOptionsFromFilters(filters));
            },
            onRunSelected: async (selection) => {
                await runSelectedVbaTestsForProject(filePath, selection);
            },
            onRunCurrentModule: async (request) => {
                await runCurrentModuleVbaTestsForProject(filePath, request.failFast);
            },
            onRunCurrentTest: async (request) => {
                await runCurrentTestForProject(filePath, request.failFast);
            },
            onRerunFailed: async (request) => {
                await rerunFailedVbaTestsForProject(filePath, request.failFast);
            },
            onDidChangeProjectTree: explorer.onDidChangeTreeData,
        };
    }

    function openVbaTestsForProject(filePath: string): void {
        openVbaTestsPanel(context, filePath, vbaTestsPanelOptionsForProject(filePath));
    }

    async function vbaTestsPanelModel(filePath: string): Promise<VbaTestsPanelModel> {
        const [support, runtime, discovery] = await Promise.all([
            vbaTestSupportStatus(filePath),
            checkOfficeComAvailability(process.platform, officeHostForPath(filePath) ?? 'excel'),
            vbaTestsDiscoveryStatus(filePath),
        ]);
        const lastFailed = lastFailedRunForProject(filePath);
        return {
            filePath,
            projectName: path.basename(filePath),
            support,
            runtime,
            discovery,
            lastFailed: lastFailed
                ? {
                    count: lastFailed.testIds.length,
                    tests: lastFailed.tests,
                }
                : undefined,
        };
    }

    async function vbaTestsDiscoveryStatus(filePath: string): Promise<VbaTestsPanelModel['discovery']> {
        try {
            const discovery = await discoverProjectVbaTests(bridge, filePath);
            const tags = summarizeVbaTestTags(discovery.tests);
            const taggedTests = discovery.tests.filter((test) => test.metadata.tags.length > 0).length;
            return {
                totalTests: discovery.tests.length,
                taggedTests,
                untaggedTests: Math.max(0, discovery.tests.length - taggedTests),
                tags,
                tests: discovery.tests.map((test) => ({
                    id: test.id,
                    qualifiedName: test.qualifiedName,
                    moduleName: test.moduleName,
                    procedureName: test.procedureName,
                    line: test.line,
                    tags: test.metadata.tags,
                })),
            };
        } catch (err) {
            const error = errorMessage(err);
            return {
                totalTests: 0,
                taggedTests: 0,
                untaggedTests: 0,
                tags: [],
                tests: [],
                error,
            };
        }
    }

    function vbaTestRunOptionsFromFilters(filters: VbaTestsRunFilterRequest): VbaTestRunOptions {
        const selection: VbaTestSelectionOptions = {};
        if (filters.includeTags.length > 0) {
            selection.includeTags = filters.includeTags;
        }
        if (filters.excludeTags.length > 0) {
            selection.excludeTags = filters.excludeTags;
        }
        return {
            selection,
            failFast: filters.failFast,
        };
    }

    async function runSelectedVbaTestsForProject(
        filePath: string,
        request: VbaTestsRunSelectedRequest,
    ): Promise<void> {
        if (request.testIds.length === 0) {
            void vscode.window.showInformationMessage(
                uiT('ui.commands.vbaTest.selectAtLeastOne', { name: path.basename(filePath) }),
            );
            return;
        }
        await runVbaTestsForProject(filePath, {
            selection: {
                testIds: request.testIds,
            },
            failFast: request.failFast,
        });
    }

    async function vbaTestSupportStatus(filePath: string): Promise<VbaTestSupportStatusModel> {
        return getVbaTestSupportStatus(bridge, filePath);
    }

    function showVbaTestRunOutcome(report: VbaTestRunReport): void {
        const summary = summarizeVbaTestRun(report);
        const label = path.basename(report.filePath);
        if (summary.total === 0) {
            const selectionDescription = describeVbaTestSelection(report.discovery.selection);
            if (selectionDescription && report.discovery.unfilteredTestCount > 0) {
                void vscode.window.showInformationMessage(
                    uiT('ui.commands.vbaTest.noTestsMatched', { selection: selectionDescription, label }),
                );
                return;
            }
            void vscode.window.showInformationMessage(
                uiT('ui.commands.vbaTest.noTestsDiscovered', { label }),
            );
            return;
        }
        if (summary.failed > 0 || summary.xpass > 0 || summary.timeout > 0 || summary.hostError > 0) {
            void vscode.window.showWarningMessage(
                uiT('ui.commands.vbaTest.finishedWithFailures', {
                    label,
                    failed: summary.failed,
                    timeout: summary.timeout,
                    hostError: summary.hostError,
                    xpass: summary.xpass,
                    passed: summary.passed,
                    skipped: summary.skipped,
                }),
            );
            return;
        }
        if (summary.skipped > 0) {
            void vscode.window.showWarningMessage(
                uiT('ui.commands.vbaTest.discoveredButSkipped', { label, skipped: summary.skipped }),
            );
            return;
        }
        void vscode.window.showInformationMessage(
            uiT('ui.commands.vbaTest.allPassed', { label, passed: summary.passed }),
        );
    }

    async function installVbaTestSupportModule(filePath: string): Promise<boolean> {
        const existing = await findVbaTestSupportModule(bridge, filePath);
        if (existing && existing.type !== 'standard') {
            void vscode.window.showErrorMessage(
                uiT('ui.commands.vbaTest.supportExistsWrongType', {
                    moduleName: XLIDE_ASSERT_MODULE_NAME,
                    type: existing.type,
                }),
            );
            return false;
        }
        const projectName = path.basename(filePath);
        if (existing) {
            const current = await bridge.call<{ source: string }>(
                'readModule',
                { path: filePath, module: existing.name },
            );
            if (
                normalizeVbaTestSupportModuleSource(current.source) ===
                normalizeVbaTestSupportModuleSource(XLIDE_ASSERT_MODULE_SOURCE)
            ) {
                void vscode.window.showInformationMessage(
                    uiT('ui.commands.vbaTest.supportAlreadyInstalled', {
                        moduleName: XLIDE_ASSERT_MODULE_NAME,
                        projectName,
                    }),
                );
                return false;
            }
            const updateBtn = uiT('ui.commands.vbaTest.updateButton');
            const choice = await vscode.window.showWarningMessage(
                uiT('ui.commands.vbaTest.confirmUpdateSupport', {
                    moduleName: XLIDE_ASSERT_MODULE_NAME,
                    projectName,
                }),
                { modal: true },
                updateBtn,
            );
            if (choice !== updateBtn) {
                return false;
            }
        }

        await writeProjectModule(deps, {
            filePath,
            moduleName: XLIDE_ASSERT_MODULE_NAME,
            source: XLIDE_ASSERT_MODULE_SOURCE,
            kind: 'standard',
        });
        const summaryText = logChangeSummary(log, 'installVbaTestSupport', {
            operation: existing ? 'Update VBA test support module' : 'Install VBA test support module',
            changed: [XLIDE_ASSERT_MODULE_NAME],
        });
        recordWriteAudit({
            command: 'xlide.installVbaTestSupport',
            operation: 'write-module',
            outcome: 'succeeded',
            projectPath: filePath,
            moduleName: XLIDE_ASSERT_MODULE_NAME,
            summary: summaryText,
        });
        void vscode.window.showInformationMessage(
            existing
                ? uiT('ui.commands.vbaTest.supportUpdatedInfo', {
                    moduleName: XLIDE_ASSERT_MODULE_NAME,
                    projectName,
                })
                : uiT('ui.commands.vbaTest.supportInstalledInfo', {
                    moduleName: XLIDE_ASSERT_MODULE_NAME,
                    projectName,
                }),
        );
        return true;
    }

    async function runCurrentModuleVbaTestsForProject(filePath: string, failFast = false): Promise<void> {
        const active = await activeVbaTestEditorContext(filePath);
        if (!active) {
            return;
        }
        await runVbaTestsForProject(filePath, {
            selection: { moduleName: active.moduleName },
            failFast,
        });
    }

    async function runCurrentTestForProject(filePath: string, failFast = false): Promise<void> {
        const active = await activeVbaTestEditorContext(filePath);
        if (!active) {
            return;
        }
        const procedureName = procedureNameAtCursor(active.editor);
        if (!procedureName) {
            vscode.window.showWarningMessage(uiT('ui.commands.vbaTest.cursorNotInProcedure'));
            return;
        }
        await runVbaTestsForProject(filePath, {
            selection: {
                moduleName: active.moduleName,
                procedureName,
            },
            failFast,
        });
    }

    async function activeVbaTestEditorContext(expectedProjectPath?: string): Promise<{
        editor: vscode.TextEditor;
        projectPath: string;
        moduleName: string;
    } | undefined> {
        const editor = activeLocalVbaEditor();
        if (!editor) {
            vscode.window.showWarningMessage(uiT('ui.commands.vbaTest.openLocalModuleForTests'));
            return undefined;
        }
        let projectPath: string;
        let moduleName: string;
        try {
            ({ projectPath, moduleName } = decodeModuleUri(editor.document.uri));
        } catch {
            // isLocalXlideDocument verifies the scheme but not the *.bas module
            // shape decodeModuleUri requires, so guard against a non-module URI.
            vscode.window.showWarningMessage(uiT('ui.commands.vbaTest.openLocalModuleForTests'));
            return undefined;
        }
        if (expectedProjectPath && !sameProjectPath(projectPath, expectedProjectPath)) {
            vscode.window.showWarningMessage(
                uiT('ui.commands.vbaTest.openModuleFromTargetProject', {
                    projectName: path.basename(expectedProjectPath),
                }),
            );
            return undefined;
        }
        if (editor.document.isDirty) {
            const saved = await editor.document.save();
            if (!saved) {
                vscode.window.showWarningMessage(uiT('ui.commands.vbaTest.saveBeforeRunningTests'));
                return undefined;
            }
        }
        return { editor, projectPath, moduleName };
    }

    return [
        // Open the project-scoped VBA tests GUI.
        registerXlideCommand('xlide.runVbaTests', async (node: XlideNode) => {
            const filePath = resolveProjectPath(node);
            if (!filePath) {
                vscode.window.showWarningMessage(uiT('ui.commands.vbaTest.noFileSelected'));
                return;
            }
            await bridge.call('ensureProjectAccess', { path: filePath });
            openVbaTestsForProject(filePath);
        }),
        // Run a single discovered VBA test procedure (invoked by the CodeLens `Run test` lens).
        registerXlideCommand(
            'xlide.runSingleVbaTest',
            async (filePath?: string, moduleName?: string, procedureName?: string) => {
                if (!filePath || !moduleName || !procedureName) {
                    vscode.window.showWarningMessage(uiT('ui.commands.vbaTest.noFileSelected'));
                    return;
                }
                const dirtyDoc = vscode.workspace.textDocuments.find((doc) => {
                    if (!doc.isDirty || doc.isClosed) {
                        return false;
                    }
                    try {
                        const decoded = decodeModuleUri(doc.uri);
                        return sameProjectPath(decoded.projectPath, filePath)
                            && decoded.moduleName.toLowerCase() === moduleName.toLowerCase();
                    } catch {
                        return false;
                    }
                });
                if (dirtyDoc) {
                    const saved = await dirtyDoc.save();
                    if (!saved) {
                        vscode.window.showWarningMessage(uiT('ui.commands.vbaTest.saveBeforeRunningTests'));
                        return;
                    }
                }
                await bridge.call('ensureProjectAccess', { path: filePath });
                await runVbaTestsForProject(filePath, {
                    selection: { moduleName, procedureName },
                    failFast: false,
                });
            },
        ),
        onDidChangeSelectedTargetProject((nextFilePath) => {
            if (!nextFilePath || !hasOpenVbaTestsPanels()) {
                return;
            }
            void retargetOpenVbaTestsPanel(
                nextFilePath,
                vbaTestsPanelOptionsForProject(nextFilePath),
            ).catch((err) => {
                log(`[targetSwitch] VBA Unit Tests refresh skipped: ${errorMessage(err)}`);
            });
        }),
    ];
}
