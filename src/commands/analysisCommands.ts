import * as vscode from 'vscode';
import * as path from 'path';
import {
    decodeModuleUri,
    XLIDE_SCHEME,
} from '../xlideFileSystem';
import { applyOpenDocumentSources } from '../vbaOpenDocuments';
import {
    analyzeProject,
    summarizeProjectAnalysisProblems,
    projectProblemsForModule,
    type ProjectAnalysisProblem,
    type ProjectAnalysisResult,
} from '../vbaProjectWideAnalysis';
import {
    hasOpenProjectAnalysisPanels,
    openProjectAnalysisResults,
    retargetOpenProjectAnalysis,
    setOpenProjectAnalysisRunningForRetarget,
    type ProjectAnalysisResultsOptions,
    type ProjectAnalysisSuppressScope,
} from '../projectAnalysisWebview';
import { analyzeVbaModuleSource } from '../vbaModuleAnalysis';
import { formatDiagnosticRuleLabel } from '../analyzer';
import { hostObjectModelForTokens, hostTokenForFileName } from '../analyzer/host/hostRegistry';
import { hostTokensForProject } from '../analyzer/host/hostLibraries';
import { containerAppNameForPath } from '../macroContainerUi';
import { effectiveProjectAnalysisSettings } from '../projectAnalysisSettings';
import { lineStartOffsets } from '../vbaSourceScan';
import type { VbaSymbolIndex } from '../vbaSymbolIndex';
import { moduleKindFromType } from '../vbaNavigation';
import {
    buildLiveVbaProjectIndexAsync,
    projectAnalysisOptionsForModule,
    projectProcedureSignatures,
} from '../vbaProjectAnalysis';
import { resolveDiagnosticCodeActions } from '../analyzer';
import { registerXlideCommand } from '../xlideCommandRegistration';
import type { XlideNode } from '../projectExplorer';
import { suppressionTargetForProblem } from '../vbaAnalysisSuppression';
import { errorMessage } from '../util/errors';
import { VBA_CODE_FENCE } from '../languageIds';
import {
    resolveProjectPath,
    showAnalysisSourceDocument,
    statusMessage,
    type CommandDeps,
    outputLogger,
    openModuleDocument,
} from './shared';
import { workspaceEditFor } from '../vbaWorkspaceEdit';
import {
    buildProjectReferenceMap,
    formatProjectReferenceMap,
    languageIdForReferenceMapFormat,
    type ReferenceMapFormat,
} from '../projectReferenceMap';
import { buildModuleDependencyGraph, formatDependencyGraphMermaid } from '../vbaCallGraph';
import {
    hasOpenModuleDependencyGraphPanels,
    openModuleDependencyGraph,
    retargetOpenModuleDependencyGraph,
    type ModuleDependencyGraphOptions,
} from '../moduleDependencyGraphWebview';
import {
    analyzeProjectComplexity,
    findModulesMissingOptionExplicit,
} from '../vbaProjectComplexity';
import { ensureOptionExplicit } from '../vbaCodeGenerators';
import {
    hasOpenProjectHealthPanels,
    openProjectHealthInspector,
    retargetOpenProjectHealth,
    type ProjectHealthInspectorOptions,
} from '../projectHealthWebview';
import { buildObjectBrowserModel } from '../vbaObjectBrowserCore';
import {
    hasOpenObjectBrowserWebview,
    openObjectBrowserWebview,
    refreshOpenObjectBrowserWebview,
} from '../vbaObjectBrowserWebview';
import { onDidChangeSelectedTargetProject } from '../projectTarget';
import { refreshProjectState, writeProjectModule } from '../projectModuleOperations';
import { moduleLocationOfDocument } from '../vbaDocumentLocation';
import { moduleIdentityKey, sameProjectPath } from '../projectIdentity';
import { uiT } from '../uiI18n';
import '../uiI18nCommandsCatalog';

function copilotAnalysisPrompt(
    filePath: string,
    problem: ProjectAnalysisProblem,
    source: string,
): string {
    const lines = source.split(/\r\n|\r|\n/);
    const zeroBasedLine = Math.max(0, problem.line - 1);
    const start = Math.max(0, zeroBasedLine - 6);
    const end = Math.min(lines.length, zeroBasedLine + 7);
    const excerpt = lines
        .slice(start, end)
        .map((line, index) => `${String(start + index + 1).padStart(4, ' ')}: ${line}`)
        .join('\n');
    const rule = problem.code
        ? `${problem.code}${problem.ruleTitle ? ` (${problem.ruleTitle})` : ''}`
        : problem.ruleTitle ?? 'unknown rule';
    return [
        `Please help me understand and fix this ${containerAppNameForPath(filePath)} VBA analysis finding from XLIDE.`,
        '',
        `File: ${path.basename(filePath)}`,
        `Module: ${problem.moduleName} (${problem.moduleType})`,
        `Location: ${problem.line}:${problem.column}`,
        `Severity: ${problem.severity}`,
        `Rule: ${rule}`,
        `Evidence: ${problem.diagnosticKind ?? 'unknown'}`,
        `Message: ${problem.message}`,
        '',
        'Relevant VBA source:',
        VBA_CODE_FENCE,
        excerpt,
        '```',
        '',
        'Please explain whether the finding is valid, what VBA rule or behavior is involved, and the smallest code change that would fix it.',
    ].join('\n');
}

// Single live-module analysis pipeline shared by the analyze-current-module
// command and the support bundle so the analyzeVbaModuleSource inputs
// cannot drift between the two surfaces.
export async function analyzeOpenModule(
    vbaIndex: VbaSymbolIndex,
    projectPath: string,
    moduleName: string,
    source: string,
) {
    const modules = applyOpenDocumentSources(
        await vbaIndex.getAllModules(projectPath),
        projectPath,
    );
    const current = modules.find(
        (mod) => mod.moduleName.toLowerCase() === moduleName.toLowerCase(),
    );
    const moduleKind = moduleKindFromType(current?.type);
    const moduleType = current?.type ?? 'standard';
    const project = await buildLiveVbaProjectIndexAsync(modules, {
        moduleName,
        moduleKind,
        source,
    });
    const projectOptions = projectAnalysisOptionsForModule(
        project,
        moduleName,
        projectProcedureSignatures(project),
    );
    const analysisSettings = await effectiveProjectAnalysisSettings(projectPath);
    const result = analyzeVbaModuleSource({
        source,
        moduleName,
        moduleType,
        moduleKind,
        documentType: current?.documentType,
        severityOverrides: analysisSettings.ruleSeverityOverrides,
        ...projectOptions,
        host: hostTokenForFileName(projectPath),
        // getAllModules above has already fetched the reference list, so a
        // project that references another application is analyzed against
        // both object models.
        hostModel: hostObjectModelForTokens(hostTokensForProject(
            hostTokenForFileName(projectPath),
            vbaIndex.projectReferences(projectPath),
        )),
        workbookSheets: vbaIndex.projectSheets(projectPath),
    });
    return { modules, current, moduleType, result };
}

export function registerAnalysisCommands(deps: CommandDeps): vscode.Disposable[] {
    const { context, bridge, out, vbaIndex } = deps;

    const log = outputLogger(out);

    let analysisSourceOpenQueue: Promise<void> = Promise.resolve();
    let analysisSourceOpenSequence = 0;

    async function openProjectAnalysisProblem(
        filePath: string,
        problem: ProjectAnalysisProblem,
        _analysisPanelColumn?: vscode.ViewColumn,
    ): Promise<void> {
        await queueAnalysisSourceOpen(() => openProjectAnalysisProblemNow(
            filePath,
            problem,
        ));
    }

    async function openProjectAnalysisProblemNow(
        filePath: string,
        problem: ProjectAnalysisProblem,
    ): Promise<void> {
        const doc = await openModuleDocument(filePath, problem.moduleName);
        const editor = await showAnalysisSourceDocument(doc);
        const line = Math.max(0, problem.line - 1);
        const startColumn = Math.max(0, problem.column - 1);
        const endColumn = Math.max(startColumn + 1, problem.endColumn - 1);
        const start = new vscode.Position(line, startColumn);
        const end = new vscode.Position(line, endColumn);
        const range = new vscode.Range(start, end);
        editor.selection = new vscode.Selection(start, end);
        editor.revealRange(range, vscode.TextEditorRevealType.InCenter);
    }

    function analysisSourceDrifted(doc: vscode.TextDocument, problem: ProjectAnalysisProblem): boolean {
        if (problem.documentVersion !== undefined && doc.version !== problem.documentVersion) {
            vscode.window.showWarningMessage(uiT('ui.commands.analysis.moduleChangedWarning'));
            return true;
        }
        return false;
    }

    async function suppressProjectAnalysisProblem(
        filePath: string,
        problem: ProjectAnalysisProblem,
        scope: ProjectAnalysisSuppressScope,
        _analysisPanelColumn?: vscode.ViewColumn,
    ): Promise<void> {
        const doc = await openModuleDocument(filePath, problem.moduleName);
        if (analysisSourceDrifted(doc, problem)) {
            return;
        }
        const source = doc.getText();
        const starts = lineStartOffsets(source);
        const problemOffset = Math.max(
            0,
            (starts[Math.max(0, problem.line - 1)] ?? 0) + Math.max(0, problem.column - 1),
        );
        const localizedScope = scope === 'block'
            ? uiT('ui.commands.analysis.scope.block')
            : scope === 'member'
                ? uiT('ui.commands.analysis.scope.member')
                : uiT('ui.commands.analysis.scope.module');
        if (!problem.suppressionScopes.includes(scope)) {
            throw new Error(
                uiT('ui.commands.analysis.ignoreScopeInvalid', {
                    scope: localizedScope,
                    finding: problem.code
                        ? formatDiagnosticRuleLabel(problem.code)
                        : uiT('ui.commands.analysis.thisFindingFallback'),
                }),
            );
        }
        const target = suppressionTargetForProblem(source, starts, problemOffset, scope);
        const code = (problem.code ?? 'all').trim() || 'all';
        const eol = doc.eol === vscode.EndOfLine.CRLF ? '\r\n' : '\n';
        const edit = new vscode.WorkspaceEdit();

        if (target.kind === 'block') {
            edit.insert(doc.uri, new vscode.Position(target.endLine + 1, 0), `' @xlide-analysis-enable-block ${code}${eol}`);
            edit.insert(doc.uri, new vscode.Position(target.startLine, 0), `' @xlide-analysis-disable-block ${code}${eol}`);
        } else if (target.kind === 'member') {
            edit.insert(doc.uri, new vscode.Position(target.startLine, 0), `' @xlide-analysis-disable-next-member ${code}${eol}`);
        } else {
            edit.insert(doc.uri, new vscode.Position(target.startLine, 0), `' @xlide-analysis-disable-file ${code}${eol}`);
        }

        const applied = await vscode.workspace.applyEdit(edit);
        if (!applied) {
            throw new Error(uiT('ui.commands.analysis.ignoreEditRejected'));
        }
        const editor = await showAnalysisSourceDocument(doc);
        const position = new vscode.Position(target.startLine, 0);
        editor.selection = new vscode.Selection(position, position);
        editor.revealRange(new vscode.Range(position, position), vscode.TextEditorRevealType.InCenterIfOutsideViewport);
        // The directive is visible in the editor at the revealed cursor position.
        statusMessage(
            uiT('ui.commands.analysis.addedIgnoreDirectiveStatus', {
                scope: localizedScope,
                code: problem.code ? formatDiagnosticRuleLabel(problem.code) : code,
            }),
        );
    }

    async function askCopilotAboutProjectAnalysisProblem(
        filePath: string,
        problem: ProjectAnalysisProblem,
        analysisPanelColumn?: vscode.ViewColumn,
    ): Promise<void> {
        const doc = await openModuleDocument(filePath, problem.moduleName);
        await openProjectAnalysisProblem(filePath, problem, analysisPanelColumn);
        const prompt = copilotAnalysisPrompt(filePath, problem, doc.getText());
        try {
            await vscode.commands.executeCommand('workbench.action.chat.open', { query: prompt });
        } catch {
            await vscode.env.clipboard.writeText(prompt);
            vscode.window.showWarningMessage(uiT('ui.commands.analysis.chatUnavailableCopiedPrompt'));
        }
    }

    async function quickFixProjectAnalysisProblem(
        filePath: string,
        problem: ProjectAnalysisProblem,
        _analysisPanelColumn?: vscode.ViewColumn,
        fixIndex = 0,
    ): Promise<boolean> {
        if (!problem.code) {
            return false;
        }

        const doc = await openModuleDocument(filePath, problem.moduleName);
        if (analysisSourceDrifted(doc, problem)) {
            return false;
        }
        const source = doc.getText();
        const starts = lineStartOffsets(source);
        const lineStart = starts[Math.max(0, problem.line - 1)] ?? 0;
        const span = {
            start: lineStart + Math.max(0, problem.column - 1),
            end: lineStart + Math.max(0, problem.endColumn - 1),
        };
        const fixes = resolveDiagnosticCodeActions(source, {
            code: problem.code,
            message: problem.message,
            span,
            expectedClose: problem.expectedClose,
            insertLine: problem.insertLine,
            expectedCloseReplacementSpan: problem.expectedCloseReplacementSpan,
            expectedCloseReplacementText: problem.expectedCloseReplacementText,
            data: problem.data,
            includeSuppressionAction: false,
        });
        const fix = fixes[fixIndex] ?? fixes[0];
        if (!fix || fix.edits.length === 0) {
            return false;
        }

        const applied = await vscode.workspace.applyEdit(workspaceEditFor(doc, fix.edits));
        if (!applied) {
            return false;
        }

        const editor = await showAnalysisSourceDocument(doc);
        const firstEdit = fix.edits[0];
        const position = doc.positionAt(firstEdit.span.start);
        editor.selection = new vscode.Selection(position, position);
        editor.revealRange(new vscode.Range(position, position), vscode.TextEditorRevealType.InCenterIfOutsideViewport);
        return true;
    }

    function projectAnalysisOptionsForProject(
        filePath: string,
        onRefreshResult?: () => Promise<ProjectAnalysisResult>,
    ): ProjectAnalysisResultsOptions {
        return {
            onOpenProblem: (problem, analysisPanelColumn) =>
                openProjectAnalysisProblem(filePath, problem, analysisPanelColumn),
            onQuickFixProblem: (problem, analysisPanelColumn, fixIndex) =>
                quickFixProjectAnalysisProblem(filePath, problem, analysisPanelColumn, fixIndex),
            onSuppressProblem: (problem, scope, analysisPanelColumn) =>
                suppressProjectAnalysisProblem(filePath, problem, scope, analysisPanelColumn),
            onAskCopilot: (problem, analysisPanelColumn) =>
                askCopilotAboutProjectAnalysisProblem(filePath, problem, analysisPanelColumn),
            onRefreshResult,
        };
    }

    function showProjectAnalysisResults(
        result: ProjectAnalysisResult,
        onRefreshResult?: () => Promise<ProjectAnalysisResult>,
    ): void {
        openProjectAnalysisResults(
            context,
            result,
            projectAnalysisOptionsForProject(result.filePath, onRefreshResult),
        );
    }

    async function loadDependencyGraphForProject(filePath: string) {
        const projectName = path.basename(filePath);
        const modules = applyOpenDocumentSources(
            await vbaIndex.getAllModules(filePath),
            filePath,
        );
        const graph = buildModuleDependencyGraph(
            modules.map((m) => ({
                project: projectName,
                module: m.moduleName,
                source: m.source,
            })),
        );
        return { projectName, graph, mermaid: formatDependencyGraphMermaid(graph) };
    }

    function dependencyGraphOptionsForProject(filePath: string): ModuleDependencyGraphOptions {
        return {
            onOpenModule: async (moduleName) => {
                const doc = await openModuleDocument(filePath, moduleName);
                await showAnalysisSourceDocument(doc);
            },
            onRefresh: async () => {
                const { graph, mermaid } = await loadDependencyGraphForProject(filePath);
                return { graph, mermaid };
            },
        };
    }

    async function loadProjectHealthForProject(filePath: string) {
        const projectName = path.basename(filePath);
        const modules = applyOpenDocumentSources(
            await vbaIndex.getAllModules(filePath),
            filePath,
        );
        const inputs = modules.map((m) => ({
            project: projectName,
            module: m.moduleName,
            source: m.source,
        }));
        return {
            projectName,
            procedures: analyzeProjectComplexity(inputs),
            missingOptionExplicit: findModulesMissingOptionExplicit(inputs),
        };
    }

    function projectHealthOptionsForProject(filePath: string): ProjectHealthInspectorOptions {
        return {
            onOpenProcedure: async (moduleName, line) => {
                const doc = await openModuleDocument(filePath, moduleName);
                const editor = await showAnalysisSourceDocument(doc);
                const zeroLine = Math.max(0, Math.min(doc.lineCount - 1, line - 1));
                const pos = new vscode.Position(zeroLine, 0);
                editor.selection = new vscode.Selection(pos, pos);
                editor.revealRange(new vscode.Range(pos, pos), vscode.TextEditorRevealType.InCenter);
            },
            onFixOptionExplicit: async (moduleNames) => {
                const targets = new Set(moduleNames.map((n) => moduleIdentityKey(n)));
                const modules = applyOpenDocumentSources(
                    await vbaIndex.getAllModules(filePath),
                    filePath,
                );
                let fixed = 0;
                let failed = 0;
                let wroteDisk = false;
                for (const mod of modules) {
                    if (targets.size > 0 && !targets.has(moduleIdentityKey(mod.moduleName))) {
                        continue;
                    }
                    const updated = ensureOptionExplicit(mod.source);
                    if (!updated.changed) {
                        continue;
                    }
                    try {
                        const openDoc = vscode.workspace.textDocuments.find((doc) => {
                            if (doc.isClosed) { return false; }
                            const loc = moduleLocationOfDocument(doc);
                            return loc !== undefined
                                && sameProjectPath(loc.projectPath, filePath)
                                && moduleIdentityKey(loc.moduleName) === moduleIdentityKey(mod.moduleName);
                        });
                        if (openDoc?.isDirty) {
                            const docText = openDoc.getText();
                            const docUpdated = ensureOptionExplicit(docText);
                            if (docUpdated.changed) {
                                const edit = new vscode.WorkspaceEdit();
                                edit.replace(
                                    openDoc.uri,
                                    new vscode.Range(
                                        openDoc.positionAt(0),
                                        openDoc.positionAt(docText.length),
                                    ),
                                    docUpdated.source,
                                );
                                if (!(await vscode.workspace.applyEdit(edit))) {
                                    throw new Error('editor edit declined');
                                }
                            }
                            fixed++;
                            continue;
                        }
                        await writeProjectModule(
                            deps,
                            { filePath, moduleName: mod.moduleName, source: updated.source },
                            { refreshProjectState: false },
                        );
                        wroteDisk = true;
                        fixed++;
                    } catch (err) {
                        failed++;
                        log(`[projectHealth] Option Explicit fix failed for ${mod.moduleName}: ${errorMessage(err)}`);
                    }
                }
                if (wroteDisk) {
                    refreshProjectState(deps, filePath);
                }
                return { fixed, failed };
            },
            onRefresh: async () => {
                const { procedures, missingOptionExplicit } = await loadProjectHealthForProject(filePath);
                return { procedures, missingOptionExplicit };
            },
        };
    }

    async function loadObjectBrowserForProject(filePath: string | undefined) {
        if (!filePath) {
            return buildObjectBrowserModel({});
        }
        const modules = applyOpenDocumentSources(
            await vbaIndex.getAllModules(filePath),
            filePath,
        );
        return buildObjectBrowserModel({
            projectLabel: path.basename(filePath),
            projectHost: hostTokenForFileName(filePath),
            modules: modules.map((m) => ({
                name: m.moduleName,
                kind: moduleKindFromType(m.type),
                source: m.source,
            })),
        });
    }

    function objectBrowserCallbacksForProject(filePath: string | undefined) {
        return {
            onRefresh: () => loadObjectBrowserForProject(filePath),
            onGoToSymbol: filePath
                ? async (moduleName: string, line: number) => {
                    const doc = await openModuleDocument(filePath, moduleName);
                    const editor = await showAnalysisSourceDocument(doc);
                    const zeroLine = Math.max(0, Math.min(doc.lineCount - 1, line));
                    const pos = new vscode.Position(zeroLine, 0);
                    editor.selection = new vscode.Selection(pos, pos);
                    editor.revealRange(new vscode.Range(pos, pos), vscode.TextEditorRevealType.InCenter);
                }
                : undefined,
        };
    }

    let targetSwitchSeq = 0;
    let retargetAnalysisCts: vscode.CancellationTokenSource | undefined;

    const targetProjectSub = onDidChangeSelectedTargetProject((nextFilePath) => {
        const seq = ++targetSwitchSeq;
        retargetAnalysisCts?.cancel();
        retargetAnalysisCts?.dispose();
        retargetAnalysisCts = undefined;

        if (!nextFilePath) {
            return;
        }

        if (hasOpenModuleDependencyGraphPanels()) {
            void loadDependencyGraphForProject(nextFilePath)
                .then(async (loaded) => {
                    if (seq !== targetSwitchSeq) { return; }
                    await retargetOpenModuleDependencyGraph(
                        {
                            filePath: nextFilePath,
                            projectName: loaded.projectName,
                            graph: loaded.graph,
                            mermaid: loaded.mermaid,
                        },
                        dependencyGraphOptionsForProject(nextFilePath),
                    );
                })
                .catch((err) => {
                    log(`[targetSwitch] Dependency Graph refresh skipped: ${errorMessage(err)}`);
                });
        }

        if (hasOpenProjectHealthPanels()) {
            void loadProjectHealthForProject(nextFilePath)
                .then(async (loaded) => {
                    if (seq !== targetSwitchSeq) { return; }
                    await retargetOpenProjectHealth(
                        {
                            filePath: nextFilePath,
                            projectName: loaded.projectName,
                            procedures: loaded.procedures,
                            missingOptionExplicit: loaded.missingOptionExplicit,
                        },
                        projectHealthOptionsForProject(nextFilePath),
                    );
                })
                .catch((err) => {
                    log(`[targetSwitch] Project Health refresh skipped: ${errorMessage(err)}`);
                });
        }

        if (hasOpenObjectBrowserWebview()) {
            void loadObjectBrowserForProject(nextFilePath)
                .then(async (model) => {
                    if (seq !== targetSwitchSeq) { return; }
                    await refreshOpenObjectBrowserWebview(
                        model,
                        objectBrowserCallbacksForProject(nextFilePath),
                    );
                })
                .catch((err) => {
                    log(`[targetSwitch] Object Browser refresh skipped: ${errorMessage(err)}`);
                });
        }

        if (hasOpenProjectAnalysisPanels()) {
            const cts = new vscode.CancellationTokenSource();
            retargetAnalysisCts = cts;
            setOpenProjectAnalysisRunningForRetarget(nextFilePath, true);
            void analyzeProject(bridge, nextFilePath, { token: cts.token })
                .then(async (result) => {
                    if (cts.token.isCancellationRequested || seq !== targetSwitchSeq) { return; }
                    await retargetOpenProjectAnalysis(
                        result,
                        projectAnalysisOptionsForProject(
                            nextFilePath,
                            () => analyzeProject(bridge, nextFilePath),
                        ),
                    );
                })
                .catch((err) => {
                    if (!(err instanceof vscode.CancellationError)) {
                        log(`[targetSwitch] Project Analysis refresh skipped: ${errorMessage(err)}`);
                    }
                })
                .finally(() => {
                    if (retargetAnalysisCts === cts) {
                        retargetAnalysisCts = undefined;
                    }
                    cts.dispose();
                    if (seq === targetSwitchSeq) {
                        setOpenProjectAnalysisRunningForRetarget(nextFilePath, false);
                    }
                });
        }
    });

    async function queueAnalysisSourceOpen(operation: () => Promise<void>): Promise<void> {
        const sequence = ++analysisSourceOpenSequence;
        const run = analysisSourceOpenQueue
            .catch(() => undefined)
            .then(async () => {
                if (sequence !== analysisSourceOpenSequence) {
                    return;
                }
                await operation();
            });
        analysisSourceOpenQueue = run;
        await run;
    }

    async function currentModuleAnalysisResult(document: vscode.TextDocument): Promise<ProjectAnalysisResult> {
        const { projectPath, moduleName } = decodeModuleUri(document.uri);
        const source = document.getText();
        // Capture the version alongside the source snapshot the problems are
        // computed from, so mutating actions can detect later edits (drift).
        const documentVersion = document.version;
        const { moduleType, result } = await analyzeOpenModule(vbaIndex, projectPath, moduleName, source);
        const byPosition = (a: ProjectAnalysisProblem, b: ProjectAnalysisProblem) => {
            if (a.line !== b.line) { return a.line - b.line; }
            return a.column - b.column;
        };
        const stampVersion = (p: ProjectAnalysisProblem): ProjectAnalysisProblem => ({ ...p, documentVersion });
        const problems = projectProblemsForModule(
            moduleName,
            moduleType,
            source,
            result.diagnostics,
        ).sort(byPosition).map(stampVersion);
        const suppressedProblems = projectProblemsForModule(
            moduleName,
            moduleType,
            source,
            result.suppressedDiagnostics,
            { suppressed: true },
        ).sort(byPosition).map(stampVersion);
        const errorCount = problems.filter((p) => p.severity === 'error').length;
        const warningCount = problems.filter((p) => p.severity === 'warning').length;
        const summary = summarizeProjectAnalysisProblems(problems, suppressedProblems.length);
        return {
            filePath: projectPath,
            moduleCount: 1,
            problems,
            suppressedProblems,
            errorCount,
            warningCount,
            summary,
        };
    }

    async function analyzeActiveModule(): Promise<void> {
        const editor = vscode.window.activeTextEditor;
        if (!editor || editor.document.uri.scheme !== XLIDE_SCHEME) {
            vscode.window.showWarningMessage(uiT('ui.commands.analysis.openModuleToAnalyzeCurrent'));
            return;
        }

        const documentUri = editor.document.uri;
        const { moduleName } = decodeModuleUri(documentUri);
        const analysisResult = await currentModuleAnalysisResult(editor.document);
        const { problems, errorCount, warningCount } = analysisResult;

        // Re-resolve the document fresh on each refresh (rather than capturing the
        // possibly-disposed editor) so the long-lived analysis panel re-analyzes the
        // current content and survives the original editor being closed.
        showProjectAnalysisResults(analysisResult, async () =>
            currentModuleAnalysisResult(await vscode.workspace.openTextDocument(documentUri)));
        // The results panel just opened with these exact counts; a popup toast
        // on top of it is pure noise. A transient status-bar line suffices.
        statusMessage(problems.length === 0
            ? uiT('ui.commands.analysis.modulePassedStatus', { moduleName })
            : uiT('ui.commands.analysis.moduleProblemsStatus', { moduleName, errorCount, warningCount }));
    }

    return [
        // Validate the project's VBA project structure
        registerXlideCommand('xlide.validateProject', async (node: XlideNode) => {
            const filePath = resolveProjectPath(node);
            if (!filePath) {
                vscode.window.showWarningMessage(uiT('ui.commands.analysis.noFileToValidate'));
                return;
            }
            const name = path.basename(filePath);
            await vscode.window.withProgress(
                {
                    location: vscode.ProgressLocation.Notification,
                    title: uiT('ui.commands.analysis.validatingProgress', { name }),
                    cancellable: false,
                },
                async () => {
                    const res = await bridge.call<{ issues: string[] }>('validateProject', { path: filePath });
                    const issues = res.issues ?? [];
                    if (issues.length === 0) {
                        log(`[validate] "${name}": no issues`);
                        statusMessage(uiT('ui.commands.analysis.validationPassedStatus', { name }));
                        return;
                    }
                    log(`[validate] "${name}": ${issues.length} issue(s):`);
                    for (const issue of issues) {
                        log(`[validate]   - ${issue}`);
                    }
                    void vscode.window.showWarningMessage(
                        uiT('ui.commands.analysis.validationIssuesWarning', { name, count: issues.length }),
                    );
                },
            );
        }, { get errorPrefix() { return uiT('ui.commands.analysis.validationErrorPrefix'); }, logTag: 'validate', log }),

        // Analyze the active VBA module using the same source text the editor shows.
        registerXlideCommand('xlide.analyzeCurrentModule', () => analyzeActiveModule(), {
            get errorPrefix() { return uiT('ui.commands.analysis.analyzeCurrentModuleErrorPrefix'); },
            logTag: 'analyzeCurrentModule',
            log,
        }),

        // Analyze every VBA module in the project and show a navigable results panel.
        registerXlideCommand('xlide.analyzeProject', async (node: XlideNode) => {
            const filePath = resolveProjectPath(node);
            if (!filePath) {
                vscode.window.showWarningMessage(uiT('ui.commands.analysis.noFileToAnalyze'));
                return;
            }
            const name = path.basename(filePath);
            await vscode.window.withProgress(
                {
                    location: vscode.ProgressLocation.Notification,
                    title: uiT('ui.commands.analysis.analyzingProgress', { name }),
                    cancellable: true,
                },
                async (progress, token) => {
                    try {
                        const result = await analyzeProject(bridge, filePath, {
                            token,
                            progress: (message) => progress.report({ message }),
                        });
                        showProjectAnalysisResults(result, () => analyzeProject(bridge, filePath));
                        // The results panel just opened with these exact counts;
                        // no popup toast on top of it.
                        statusMessage(result.problems.length === 0
                            ? uiT('ui.commands.analysis.projectPassedStatus', {
                                name,
                                moduleCount: result.moduleCount,
                            })
                            : uiT('ui.commands.analysis.projectProblemsStatus', {
                                name,
                                errorCount: result.errorCount,
                                warningCount: result.warningCount,
                            }));
                    } catch (err) {
                        const msg = errorMessage(err);
                        if (err instanceof vscode.CancellationError) {
                            log(`[analyzeProject] Canceled: ${name}`);
                            return;
                        }
                        log(`[analyzeProject] FAILED: ${msg}`);
                        vscode.window.showErrorMessage(uiT('ui.commands.analysis.analysisFailedError', { error: msg }));
                    }
                },
            );
        }),

        // Export a module-to-module reference map in Markdown, Mermaid, JSON, or CSV.
        registerXlideCommand('xlide.exportReferenceMap', async (node?: XlideNode) => {
            const filePath = resolveProjectPath(node);
            if (!filePath) {
                vscode.window.showWarningMessage(uiT('ui.commands.analysis.noFileForReferenceMap'));
                return;
            }
            const formatChoices: Array<vscode.QuickPickItem & { format: ReferenceMapFormat }> = [
                {
                    label: uiT('ui.commands.analysis.referenceMapFormatMarkdown'),
                    description: uiT('ui.commands.analysis.referenceMapFormatMarkdownDesc'),
                    format: 'markdown',
                },
                {
                    label: uiT('ui.commands.analysis.referenceMapFormatMermaid'),
                    description: uiT('ui.commands.analysis.referenceMapFormatMermaidDesc'),
                    format: 'mermaid',
                },
                {
                    label: uiT('ui.commands.analysis.referenceMapFormatJson'),
                    description: uiT('ui.commands.analysis.referenceMapFormatJsonDesc'),
                    format: 'json',
                },
                {
                    label: uiT('ui.commands.analysis.referenceMapFormatCsv'),
                    description: uiT('ui.commands.analysis.referenceMapFormatCsvDesc'),
                    format: 'csv',
                },
            ];
            const picked = await vscode.window.showQuickPick(formatChoices, {
                title: uiT('ui.commands.analysis.exportReferenceMapPickerTitle'),
                placeHolder: uiT('ui.commands.analysis.exportReferenceMapPickerPlaceholder'),
            });
            if (!picked) { return; }

            const projectName = path.basename(filePath);
            const modules = applyOpenDocumentSources(
                await vbaIndex.getAllModules(filePath),
                filePath,
            );
            const map = buildProjectReferenceMap(projectName, modules);
            const content = formatProjectReferenceMap(map, picked.format);
            const doc = await vscode.workspace.openTextDocument({
                content,
                language: languageIdForReferenceMapFormat(picked.format),
            });
            await vscode.window.showTextDocument(doc, { preview: false });
            statusMessage(uiT('ui.commands.analysis.exportedReferenceMapStatus', {
                name: projectName,
                format: picked.label,
                edgeCount: map.edges.length,
            }));
        }, {
            get errorPrefix() { return uiT('ui.commands.analysis.exportReferenceMapErrorPrefix'); },
            logTag: 'exportReferenceMap',
            log,
        }),

        // Interactive Module Dependency Graph (layered & circular SVG with Tarjan cycle detection).
        registerXlideCommand('xlide.openModuleDependencyGraph', async (node?: XlideNode) => {
            const filePath = resolveProjectPath(node);
            if (!filePath) {
                vscode.window.showWarningMessage(uiT('ui.commands.analysis.noFileForDependencyGraph'));
                return;
            }
            const initial = await loadDependencyGraphForProject(filePath);
            openModuleDependencyGraph(
                context,
                {
                    filePath,
                    projectName: initial.projectName,
                    graph: initial.graph,
                    mermaid: initial.mermaid,
                },
                dependencyGraphOptionsForProject(filePath),
            );
        }, {
            get errorPrefix() { return uiT('ui.commands.analysis.dependencyGraphErrorPrefix'); },
            logTag: 'openModuleDependencyGraph',
            log,
        }),

        // Interactive Project Health & Complexity Inspector with one-click Option Explicit fix.
        registerXlideCommand('xlide.openProjectHealth', async (node?: XlideNode) => {
            const filePath = resolveProjectPath(node);
            if (!filePath) {
                vscode.window.showWarningMessage(uiT('ui.commands.analysis.noFileForProjectHealth'));
                return;
            }
            const initial = await loadProjectHealthForProject(filePath);
            openProjectHealthInspector(
                context,
                {
                    filePath,
                    projectName: initial.projectName,
                    procedures: initial.procedures,
                    missingOptionExplicit: initial.missingOptionExplicit,
                },
                projectHealthOptionsForProject(filePath),
            );
        }, {
            get errorPrefix() { return uiT('ui.commands.analysis.projectHealthErrorPrefix'); },
            logTag: 'openProjectHealth',
            log,
        }),

        // Interactive VBA Object Browser (active project + VBA runtime + Office/VB6/Scripting libraries).
        registerXlideCommand('xlide.openObjectBrowser', async (node?: XlideNode) => {
            const filePath = resolveProjectPath(node);
            const initial = await loadObjectBrowserForProject(filePath);
            await openObjectBrowserWebview({
                context,
                model: initial,
                ...objectBrowserCallbacksForProject(filePath),
            });
        }, {
            get errorPrefix() { return uiT('ui.commands.analysis.objectBrowserErrorPrefix'); },
            logTag: 'openObjectBrowser',
            log,
        }),

        new vscode.Disposable(() => {
            targetProjectSub.dispose();
            retargetAnalysisCts?.cancel();
            retargetAnalysisCts?.dispose();
            retargetAnalysisCts = undefined;
        }),
    ];
}
