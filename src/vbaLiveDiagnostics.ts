import type { ReferencedProjectSurface } from './analyzer/symbols/referencedProjects';
import { isAnalysisWorkerTimeoutError } from './analysisWorkerErrors';
// Live VBA diagnostics engine: runs the analyzer's module analysis on open,
// (debounced) on every edit, and when another module of the project changes.
// Local/full pass scheduling and generation
// tracking live in DiagnosticScheduler; the engine adds a TTL'd
// analysis-settings cache and per-project settings-sidecar
// FileSystemWatcher lifecycle.
//
// Extracted verbatim from vbaLanguageProviders.ts (audit #21).

import * as vscode from 'vscode';
import * as path from 'path';
import {
    XLIDE_SCHEME,
    isVbaDocument,
    moduleIdentityKey,
    projectIdentityKey,
} from './xlideFileSystem';
import {
    analysisSourceForDocument,
    looseModuleMetadataForDocument,
    moduleLocationOfDocument,
    moduleNameFromDocument,
} from './vbaDocumentIdentity';
import { moduleKindFromType } from './vbaProjectAnalysis';
import { onDidChangeLinkedExportFolders } from './linkedExportFolderLocator';
import { onDidChangeVb6Projects } from './vb6ProjectLocator';
import {
    diagnosticMetadataForCode,
    diagnosticSourceForCode,
    DiagnosticSeverity as RuleSeverity,
    EventHandlerDocumentType,
    type ModuleSymbolKind,
} from './analyzer';
import { analyzeVbaModuleSource } from './vbaModuleAnalysis';
import { hostTokenForFileName } from './analyzer/host/hostRegistry';
import { referencedHostTokens } from './analyzer/host/hostLibraries';
import { referencedProjectNames } from './vba/vbaProjectReferences';
import {
    projectAnalysisOptionsForModule,
    projectProcedureSignatures,
    type VbaProjectAnalysisOptions,
} from './vbaProjectAnalysis';
import { VbaProjectIndexService } from './vbaProjectIndexService';
import type { AnalysisWorker } from './vbaProjectWideAnalysis';
import {
    isAnalysisRuleTracked,
} from './analysisSettingsCore';
import {
    effectiveProjectAnalysisSettings,
    type EffectiveProjectAnalysisSettings,
} from './projectAnalysisSettings';
import { startPerformanceTrace } from './performanceTrace';
import { isProjectSettingsError, settingsPathForProject } from './projectSettings';
import {
    validateXlideGlobalSettingsFromConfig,
    xlideAnalysisIgnoreFilesOutsideTreeFromConfig,
    xlideDiagnosticsEnabledFromConfig,
    type XlideGlobalSettingsProblem,
} from './globalSettings';
import { errorMessage } from './util/errors';
import { logAnalysisFailures } from './analysisFailureLog';
import type { WorkbookSheetInfo } from './analyzer/symbols/sheetChanges';
import { visibleDiagnosticsForActiveLine } from './vbaActiveLineDiagnostics';
import {
    XLIDE_DIAGNOSTIC_DATA,
    type XlideDiagnosticWithData,
} from './xlideDiagnosticData';

/** A module as a log line names it: `Book.xlsm/Module1.bas`, or a loose file with its folder. */
function moduleLabel(uri: vscode.Uri): string {
    return uri.path.split('/').filter(Boolean).slice(-2).join('/');
}

function projectContextKey(projectPath: string): string {
    return projectIdentityKey(path.resolve(projectPath));
}

const DIAGNOSTIC_OPEN_LOCAL_DELAY_MS = 25;
const DIAGNOSTIC_OPEN_FULL_DELAY_MS = 150;
const DIAGNOSTIC_EDIT_LOCAL_DELAY_MS = 90;
const DIAGNOSTIC_EDIT_FULL_DELAY_MS = 450;
// After another module of the project changed. Long enough that a burst of
// writes - an agent writing several modules, a sync import - is analyzed once,
// short enough to read as immediate.
const DIAGNOSTIC_PROJECT_CHANGE_DELAY_MS = 300;
// Above this size the edit-time full pass backs off proportionally (see
// editScheduleDelaysFor), with the debounce capped at 2s. Analysis and worker
// queue time are additional latency. Only
// applies when analysis runs in-host. Worker edits keep a flat fast cadence;
// the full pass also yields to the current early pass before dispatch.
const DIAGNOSTIC_LARGE_MODULE_LINES = 8000;
const DIAGNOSTIC_EDIT_FULL_DELAY_MAX_MS = 2000;
// While the project has not yet reported a module's kind (backend starting on
// first open), kind-sensitive analysis is deferred and retried instead of
// guessing 'standard' - which floods class modules with bogus Me/Friend errors.
const FULL_PASS_METADATA_RETRY_MS = 750;
const FULL_PASS_METADATA_RETRY_MAX = 40;
const DIAGNOSTIC_ANALYSIS_SETTINGS_CACHE_TTL_MS = 2_000;

type DiagnosticPassKind = 'local' | 'full';

interface DiagnosticScheduleDelays {
    /** Undefined skips the local pass entirely (a scheduled full pass covers it). */
    localDelayMs?: number;
    fullDelayMs?: number;
}

/**
 * Owns the per-document debounce timers and generation counters for the
 * local/full diagnostic passes. Scheduling bumps the document's generation
 * (invalidating in-flight runs) and re-arms both pass timers; a completed
 * full pass suppresses publishing a stale local pass of the same generation.
 */
/**
 * Edit-time pass delays, scaled to document size. The full analysis pass costs
 * roughly linear time in module size (about 1s at ~24k lines even after the
 * analyzer optimizations), so on very large modules it is paced further behind
 * the typing burst instead of contending with it on every 450ms pause. The
 * local pass uses a separate worker for all severities when supplied. Without it local
 * still runs the complete analyzer. document.lineCount is O(1).
 */
export function editScheduleDelaysFor(
    document: vscode.TextDocument,
    offThreadHealthy: boolean,
    earlyPassHealthy = false,
): DiagnosticScheduleDelays {
    if (offThreadHealthy) {
        // Passes run on the worker thread: no extension-host contention, so
        // even huge modules keep the flat fast cadence.
        return { localDelayMs: DIAGNOSTIC_EDIT_LOCAL_DELAY_MS, fullDelayMs: DIAGNOSTIC_EDIT_FULL_DELAY_MS };
    }
    const lines = document.lineCount;
    const fullDelayMs = lines > DIAGNOSTIC_LARGE_MODULE_LINES
        ? Math.min(
            DIAGNOSTIC_EDIT_FULL_DELAY_MAX_MS,
            DIAGNOSTIC_EDIT_FULL_DELAY_MS + Math.floor((lines - DIAGNOSTIC_LARGE_MODULE_LINES) / 8),
        )
        : DIAGNOSTIC_EDIT_FULL_DELAY_MS;
    // The in-host local pass is a full module analysis, not just structure, so
    // on a large module it blocks the extension host for hundreds of ms. With
    // no worker to absorb that: project documents drop the local pass (the
    // paced full pass above covers them - running both would block the host
    // twice for one result), and loose .bas documents - which never get a full
    // pass - keep a local pass paced to the same backoff.
    const localDelayMs = (earlyPassHealthy && document.uri.scheme === XLIDE_SCHEME) || lines <= DIAGNOSTIC_LARGE_MODULE_LINES
        ? DIAGNOSTIC_EDIT_LOCAL_DELAY_MS
        : document.uri.scheme === XLIDE_SCHEME
            ? undefined
            : fullDelayMs;
    return { localDelayMs, fullDelayMs };
}

class DiagnosticScheduler {
    private readonly _localTimers = new Map<string, ReturnType<typeof setTimeout>>();
    private readonly _fullTimers = new Map<string, ReturnType<typeof setTimeout>>();
    private readonly _generations = new Map<string, number>();
    private readonly _completedFullGenerations = new Map<string, number>();

    constructor(
        private readonly _runPass: (
            document: vscode.TextDocument,
            generation: number,
            pass: DiagnosticPassKind,
        ) => void,
        private readonly _offThreadHealthy: () => boolean = () => false,
        private readonly _earlyPassHealthy: () => boolean = () => false,
    ) {}

    schedule(
        document: vscode.TextDocument,
        delays?: DiagnosticScheduleDelays,
    ): void {
        if (!isVbaDocument(document)) { return; }
        delays ??= editScheduleDelaysFor(document, this._offThreadHealthy(), this._earlyPassHealthy());
        const key = document.uri.toString();
        const generation = this._nextGeneration(key);
        this._clearTimer(this._localTimers, key);
        this._clearTimer(this._fullTimers, key);
        if (delays.localDelayMs !== undefined) {
            this._localTimers.set(key, setTimeout(() => {
                this._localTimers.delete(key);
                this._runPass(document, generation, 'local');
            }, delays.localDelayMs));
        }
        if (document.uri.scheme === XLIDE_SCHEME && delays.fullDelayMs !== undefined) {
            this._fullTimers.set(key, setTimeout(() => {
                this._fullTimers.delete(key);
                this._runPass(document, generation, 'full');
            }, delays.fullDelayMs));
        }
    }

    /** Cancels pending passes and invalidates in-flight runs (document closed). */
    cancel(key: string): void {
        this._clearTimer(this._localTimers, key);
        this._clearTimer(this._fullTimers, key);
        this._generations.delete(key);
        this._completedFullGenerations.delete(key);
    }

    dispose(): void {
        for (const timer of this._localTimers.values()) { clearTimeout(timer); }
        for (const timer of this._fullTimers.values()) { clearTimeout(timer); }
        this._localTimers.clear();
        this._fullTimers.clear();
        this._generations.clear();
        this._completedFullGenerations.clear();
    }

    isCurrentRun(
        document: vscode.TextDocument,
        key: string,
        generation: number,
        documentVersion: number,
    ): boolean {
        return this._generations.get(key) === generation &&
            document.version === documentVersion &&
            vscode.workspace.textDocuments.includes(document);
    }

    /**
     * Whether a current run's diagnostics may be published: a local pass is
     * dropped once the same generation's full pass completed; a full pass
     * records its completion.
     */
    shouldPublish(key: string, generation: number, pass: DiagnosticPassKind): boolean {
        if (pass === 'local' && this._completedFullGenerations.get(key) === generation) {
            return false;
        }
        if (pass === 'full') {
            this._completedFullGenerations.set(key, generation);
        }
        return true;
    }

    private _nextGeneration(key: string): number {
        const next = (this._generations.get(key) ?? 0) + 1;
        this._generations.set(key, next);
        this._completedFullGenerations.delete(key);
        return next;
    }

    private _clearTimer(
        timers: Map<string, ReturnType<typeof setTimeout>>,
        key: string,
    ): void {
        const existing = timers.get(key);
        if (existing) {
            clearTimeout(existing);
            timers.delete(key);
        }
    }
}

/**
 * Lazily creates one FileSystemWatcher per project settings sidecar the
 * first time a module of that project is analyzed, notifies the engine when
 * the sidecar changes, and prunes watchers for projects that no longer have
 * open XLIDE documents.
 */
class ProjectSettingsWatcherRegistry implements vscode.Disposable {
    private readonly _watchers = new Map<string, vscode.Disposable[]>();

    constructor(
        private readonly _onSettingsChanged: (projectPath: string) => void,
    ) {}

    ensure(projectPath: string): void {
        const key = projectContextKey(projectPath);
        if (this._watchers.has(key)) {
            return;
        }
        const settingsPath = settingsPathForProject(projectPath);
        const watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(
            path.dirname(settingsPath),
            path.basename(settingsPath),
        ));
        const rerun = () => this._onSettingsChanged(projectPath);
        this._watchers.set(key, [
            watcher.onDidCreate(rerun),
            watcher.onDidChange(rerun),
            watcher.onDidDelete(rerun),
            watcher,
        ]);
    }

    prune(): void {
        const openProjectKeys = new Set<string>();
        for (const document of vscode.workspace.textDocuments) {
            const location = moduleLocationOfDocument(document);
            if (location) {
                openProjectKeys.add(projectContextKey(location.projectPath));
            }
        }
        for (const [key, disposables] of this._watchers) {
            if (openProjectKeys.has(key)) {
                continue;
            }
            disposables.forEach((disposable) => disposable.dispose());
            this._watchers.delete(key);
        }
    }

    dispose(): void {
        for (const disposables of this._watchers.values()) {
            disposables.forEach((disposable) => disposable.dispose());
        }
        this._watchers.clear();
    }
}

/**
 * Live diagnostics: structural block-balance (analyzeVbaStructure) plus the analyzer's
 * high-confidence semantic rules (analyzeModule) - unterminated strings,
 * duplicate procedures/declarations, assignment to a constant, and a
 * configurable Option Explicit reminder. Runs on open and (debounced) on every
 * edit so problems surface while typing, the way a real IDE does, and again
 * when another module of the project changes, since its calls resolve against
 * the others. No save and
 * no project round-trip required - everything is computed from the editor text.
 */
export function registerVbaDiagnostics(
    context: vscode.ExtensionContext,
    projectIndexService: VbaProjectIndexService,
    workerClient?: AnalysisWorker,
    errorWorker?: AnalysisWorker,
): { refreshAll: () => void } {
    const collection = vscode.languages.createDiagnosticCollection('vba');
    const scheduler = new DiagnosticScheduler(
        (document, generation, pass) => runPass(document, generation, pass),
        () => workerClient?.available === true,
        () => errorWorker?.available === true,
    );
    // Last-known project metadata per document, learned from successful full
    // passes. Local passes reuse it so they never analyze a class module under
    // a guessed 'standard' kind (the Me/Friend false-error flood); until the
    // kind is known, passes publish nothing and the deferred full pass leads.
    const moduleMetaByDoc = new Map<string, {
        moduleType?: string;
        moduleKind?: ModuleSymbolKind;
        documentType?: EventHandlerDocumentType;
        designerClass?: string;
    }>();
    // The applications each project references, learned from the passes that
    // read the project. A reference decides which object models the module is
    // analyzed against, so a local pass - which has no project record - reuses
    // what the last full pass found rather than analyzing as if the project
    // referenced nothing and reporting every cross-application line.
    const referencedHostsByProject = new Map<string, readonly string[]>();
    // The workbook's sheets, kept the same way so a local pass checks
    // `ThisWorkbook.Sheets("x")` as the full pass does.
    const workbookSheetsByProject = new Map<string, readonly WorkbookSheetInfo[] | undefined>();
    // The names of the libraries each project references; absent until read.
    const referencedLibrariesByProject = new Map<string, readonly string[]>();
    // Which of them are other VBA projects.
    const referencedProjectsByProject = new Map<string, readonly string[]>();
    // Each project's own name, read with its references.
    const projectNameByProject = new Map<string, string | undefined>();
    // What the referenced VBA projects XLIDE could read offer each project.
    const referencedProjectSurfacesByProject = new Map<string, readonly ReferencedProjectSurface[] | undefined>();
    const fullPassMetadataRetries = new Map<string, number>();
    const fullPassMetadataRetryTimers = new Map<string, ReturnType<typeof setTimeout>>();
    const settingsWatchers = new ProjectSettingsWatcherRegistry((projectPath) => {
        invalidateAnalysisSettingsForProject(projectPath);
        rerunProjectDocuments(projectPath);
    });
    const analysisSettingsCache = new Map<string, {
        loadedAt: number;
        promise: Promise<EffectiveProjectAnalysisSettings>;
    }>();

    const projectKey = (projectPath: string): string => projectContextKey(projectPath);

    const severityToVscode = (s: RuleSeverity): vscode.DiagnosticSeverity => {
        switch (s) {
            case 'error': return vscode.DiagnosticSeverity.Error;
            case 'warning': return vscode.DiagnosticSeverity.Warning;
            case 'information': return vscode.DiagnosticSeverity.Information;
        }
    };

    // Hold "still-typing" syntax errors (e.g. an `If` with no `Then` yet) on the
    // line the cursor is on, matching the VBE which only validates a line once you
    // leave it. Diagnostics are cached unfiltered so the suppression can be
    // re-applied on cursor moves / editor switches without re-running analysis.
    const heldWhileTyping = new WeakSet<vscode.Diagnostic>();
    const lastDiagnostics = new Map<string, {
        uri: vscode.Uri;
        version: number;
        diagnostics: vscode.Diagnostic[];
    }>();
    const lastSuppressedLine = new Map<string, number | undefined>();
    const lastEarlyDiagnostics = new Map<string, {
        uri: vscode.Uri;
        version: number;
        diagnostics: vscode.Diagnostic[];
        completeGeneration?: number;
    }>();

    const usesEarlyDiagnosticPass = (document: vscode.TextDocument, pass: DiagnosticPassKind): boolean =>
        pass === 'local' && errorWorker !== undefined && document.uri.scheme === XLIDE_SCHEME;

    const activeSuppressedLine = (uri: vscode.Uri): number | undefined => {
        const editor = vscode.window.activeTextEditor;
        if (!editor || editor.document.uri.toString() !== uri.toString()) {
            return undefined;
        }
        return editor.selection.active.line;
    };

    const filterForActiveLine = (
        uri: vscode.Uri,
        diagnostics: vscode.Diagnostic[],
    ): vscode.Diagnostic[] =>
        visibleDiagnosticsForActiveLine(
            diagnostics,
            activeSuppressedLine(uri),
            (d) => heldWhileTyping.has(d),
        );

    const combinedDiagnostics = (uri: vscode.Uri): vscode.Diagnostic[] => {
        const key = uri.toString();
        const full = lastDiagnostics.get(key);
        const errors = lastEarlyDiagnostics.get(key);
        if (!errors || (full && errors.version < full.version)) { return full?.diagnostics ?? []; }
        if (errors.completeGeneration !== undefined) { return errors.diagnostics; }
        return [
            ...(full?.diagnostics ?? []).filter(d => diagnosticMetadataForCode(String(d.code)) === undefined
                && !errors.diagnostics.some(early => String(early.code) === String(d.code))),
            ...errors.diagnostics,
        ];
    };

    const refreshPublished = (uri: vscode.Uri): void => {
        lastSuppressedLine.set(uri.toString(), activeSuppressedLine(uri));
        collection.set(uri, filterForActiveLine(uri, combinedDiagnostics(uri)));
    };

    const publish = (uri: vscode.Uri, version: number, diagnostics: vscode.Diagnostic[], earlyPass = false, completeGeneration?: number): void => {
        const key = uri.toString();
        if (earlyPass) {
            lastEarlyDiagnostics.set(key, { uri, version, diagnostics, completeGeneration });
        } else {
            lastDiagnostics.set(key, { uri, version, diagnostics });
            // A current full pass also supersedes early results for unchanged text:
            // project references can change without bumping document.version.
            if ((lastEarlyDiagnostics.get(key)?.version ?? version) <= version) {
                lastEarlyDiagnostics.delete(key);
            }
        }
        refreshPublished(uri);
    };

    const run = (
        document: vscode.TextDocument,
        delays: DiagnosticScheduleDelays = { localDelayMs: 0, fullDelayMs: 0 },
    ): void => {
        scheduler.schedule(document, delays);
    };

    const earlyRuns = new Map<string, { version: number; settled: Promise<void> }>();

    const runPass = (
        document: vscode.TextDocument,
        generation: number,
        pass: DiagnosticPassKind,
    ): void => {
        const documentVersion = document.version;
        const trace = startPerformanceTrace(`liveDiagnostics.${pass}`, document.uri.scheme);
        const key = document.uri.toString();
        const work = (async () => {
            // Let the current early pass publish all severities before starting
            // the full pass on the same edit, avoiding competing scans.
            const early = earlyRuns.get(key);
            if (pass === 'full' && early?.version === documentVersion) {
                await early.settled;
                if (!scheduler.isCurrentRun(document, key, generation, documentVersion)) { return; }
            }
            const completed = lastEarlyDiagnostics.get(key);
            if (pass === 'full' && completed?.completeGeneration === generation && completed.version === documentVersion
                && scheduler.isCurrentRun(document, key, generation, documentVersion)) {
                // The early worker already analyzed all rules with the current
                // project/settings context. A new scheduler generation still
                // runs after external changes, even when the text is unchanged.
                scheduler.shouldPublish(key, generation, pass);
                // Promote completed early diagnostics into lastDiagnostics so
                // subsequent tab switches see this version as already analyzed.
                lastDiagnostics.set(key, {
                    uri: completed.uri,
                    version: completed.version,
                    diagnostics: completed.diagnostics,
                });
                return;
            }
            await runPassAsync(document, generation, pass);
        })().then(() => {
            trace.end('ok', document.uri.scheme);
        }, (err) => {
            trace.end('failed', document.uri.scheme);
            if (!isVbaDocument(document)) {
                return;
            }
            const key = document.uri.toString();
            if (!scheduler.isCurrentRun(document, key, generation, documentVersion)) {
                return;
            }
            // Gate with shouldPublish too: a failed local pass must not overwrite a
            // successful full pass of the same generation that already published.
            if (!scheduler.shouldPublish(key, generation, pass)) {
                return;
            }
            if (usesEarlyDiagnosticPass(document, pass)) { return; } // Full pass still reports failures.
            publish(document.uri, documentVersion, [diagnosticForAnalysisRunError(document, err)]);
        });
        if (usesEarlyDiagnosticPass(document, pass)) {
            const entry = { version: documentVersion, settled: work };
            earlyRuns.set(key, entry);
            void work.finally(() => { if (earlyRuns.get(key) === entry) { earlyRuns.delete(key); } });
        }
    };

    const diagnosticForAnalysisRunError = (
        document: vscode.TextDocument,
        err: unknown,
    ): vscode.Diagnostic => {
        const firstLine = document.lineCount > 0 ? document.lineAt(0).text : '';
        const range = new vscode.Range(0, 0, 0, Math.min(firstLine.length, 1));
        const settingsError = isProjectSettingsError(err);
        const message = settingsError
            ? `${err.message} Fix or delete the project settings sidecar.`
            : `XLIDE diagnostics failed: ${errorMessage(err)}`;
        const diagnostic = new vscode.Diagnostic(
            range,
            message,
            vscode.DiagnosticSeverity.Error,
        );
        diagnostic.source = settingsError ? 'XLIDE/settings' : 'XLIDE';
        diagnostic.code = settingsError ? 'project-settings-invalid' : 'diagnostics-failed';
        return diagnostic;
    };

    const diagnosticsForGlobalSettingsProblems = (
        document: vscode.TextDocument,
        problems: readonly XlideGlobalSettingsProblem[],
    ): vscode.Diagnostic[] => {
        const firstLine = document.lineCount > 0 ? document.lineAt(0).text : '';
        const range = new vscode.Range(0, 0, 0, Math.min(firstLine.length, 1));
        return problems.map((problem) => {
            const diagnostic = new vscode.Diagnostic(
                range,
                `${problem.message} XLIDE is using a safe default; update it in VS Code settings.`,
                vscode.DiagnosticSeverity.Warning,
            );
            diagnostic.source = 'XLIDE/settings';
            diagnostic.code = 'global-setting-invalid';
            return diagnostic;
        });
    };

    const invalidateAnalysisSettingsForProject = (projectPath: string | undefined): void => {
        if (!projectPath) {
            analysisSettingsCache.clear();
            return;
        }
        analysisSettingsCache.delete(projectKey(projectPath));
    };

    const analysisSettingsForDiagnostics = (
        projectPath: string | undefined,
    ): Promise<EffectiveProjectAnalysisSettings> => {
        if (!projectPath) {
            return effectiveProjectAnalysisSettings(undefined);
        }
        const key = projectKey(projectPath);
        const cached = analysisSettingsCache.get(key);
        if (cached && Date.now() - cached.loadedAt < DIAGNOSTIC_ANALYSIS_SETTINGS_CACHE_TTL_MS) {
            return cached.promise;
        }
        const promise = effectiveProjectAnalysisSettings(projectPath).catch((err) => {
            if (analysisSettingsCache.get(key)?.promise === promise) {
                analysisSettingsCache.delete(key);
            }
            throw err;
        });
        analysisSettingsCache.set(key, { loadedAt: Date.now(), promise });
        return promise;
    };

    const runPassAsync = async (
        document: vscode.TextDocument,
        generation: number,
        pass: DiagnosticPassKind,
    ): Promise<void> => {
        if (!isVbaDocument(document)) { return; }
        const key = document.uri.toString();
        const documentVersion = document.version;
        const earlyPass = usesEarlyDiagnosticPass(document, pass);
        const selectedWorker = earlyPass ? errorWorker : workerClient;
        const config = vscode.workspace.getConfiguration('xlide');
        const settingsDiagnostics = diagnosticsForGlobalSettingsProblems(
            document,
            validateXlideGlobalSettingsFromConfig(config),
        );
        // Route through publish()/cache cleanup so the held-diagnostics cache
        // stays in lockstep with the collection; otherwise a later cursor move
        // or editor switch would re-publish diagnostics that should be gone.
        const publishNothingForDocument = (): void => {
            if (!scheduler.isCurrentRun(document, key, generation, documentVersion)) {
                return;
            }
            if (settingsDiagnostics.length > 0) {
                lastEarlyDiagnostics.delete(key);
                publish(document.uri, documentVersion, settingsDiagnostics);
            } else {
                collection.delete(document.uri);
                lastDiagnostics.delete(key);
                lastEarlyDiagnostics.delete(key);
                lastSuppressedLine.delete(key);
            }
        };
        if (!xlideDiagnosticsEnabledFromConfig(config).value) {
            publishNothingForDocument();
            return;
        }
        const text = analysisSourceForDocument(document);

        const moduleName = moduleNameFromDocument(document);
        let projectPath: string | undefined;
        let moduleType: string | undefined;
        let moduleKind: ModuleSymbolKind | undefined;
        let documentType: EventHandlerDocumentType | undefined;
        // The class the module's designer makes it: its members are the
        // module's own, so they must be in scope here as they are in the
        // project analyzer, or the two surfaces disagree on the same code.
        let designerClass: string | undefined;
        let projectOptions: VbaProjectAnalysisOptions = {};
        let projectRecord: Awaited<ReturnType<VbaProjectIndexService['contextForProject']>> | undefined;
        // A loose document (a file on disk no project claims) has no project to
        // ask, so it is read from its own extension and `Attribute VB_*`
        // header. Analyzing every such file as a standard module reported `Me`
        // and a document's event handlers against correct code (issue #73). A
        // project module and a VB6 project's file both have a project to ask.
        const location = moduleLocationOfDocument(document);
        // A file no project claims is outside the XLIDE tree - typically an
        // exported copy of a module the tree already analyzes, whose findings
        // would repeat in the Problems panel. Skipped unless the user asks for
        // standalone analysis.
        if (!location && xlideAnalysisIgnoreFilesOutsideTreeFromConfig(config).value) {
            publishNothingForDocument();
            return;
        }
        let moduleMetadataKnown = location === undefined;
        if (!location) {
            const loose = looseModuleMetadataForDocument(document);
            moduleType = loose.moduleType;
            moduleKind = moduleKindFromType(loose.moduleType);
            documentType = loose.documentType;
        }
        if (location) {
            try {
                projectPath = location.projectPath;
                settingsWatchers.ensure(projectPath);
                if (pass === 'full' || selectedWorker?.available === true) {
                    const diagnosticProject = await projectIndexService.contextForProject(projectPath);
                    projectRecord = diagnosticProject;
                    referencedHostsByProject.set(
                        projectKey(projectPath),
                        referencedHostTokens(
                            hostTokenForFileName(projectPath),
                            diagnosticProject.references,
                        ),
                    );
                    workbookSheetsByProject.set(projectKey(projectPath), diagnosticProject.sheets);
                    // Every project references VBA, so an empty list was not read.
                    if (diagnosticProject.references.length > 0) {
                        referencedLibrariesByProject.set(projectKey(projectPath), diagnosticProject.references.map((reference) => reference.name));
                        referencedProjectsByProject.set(projectKey(projectPath), referencedProjectNames(diagnosticProject.references));
                        projectNameByProject.set(projectKey(projectPath), diagnosticProject.projectName);
                        referencedProjectSurfacesByProject.set(projectKey(projectPath), diagnosticProject.referencedProjects);
                    } else {
                        referencedLibrariesByProject.delete(projectKey(projectPath));
                        referencedProjectsByProject.delete(projectKey(projectPath));
                        projectNameByProject.delete(projectKey(projectPath));
                        referencedProjectSurfacesByProject.delete(projectKey(projectPath));
                    }
                    const current = diagnosticProject.moduleMetadata.get(moduleIdentityKey(moduleName));
                    if (current) {
                        moduleMetadataKnown = true;
                        moduleType = current.moduleType;
                        moduleKind = current.moduleKind;
                        documentType = current.documentType;
                        designerClass = current.designerClass;
                        moduleMetaByDoc.set(key, { moduleType, moduleKind, documentType, designerClass });
                    }
                } else {
                    const cached = moduleMetaByDoc.get(key);
                    if (cached) {
                        moduleMetadataKnown = true;
                        moduleType = cached.moduleType;
                        moduleKind = cached.moduleKind;
                        documentType = cached.documentType;
                        designerClass = cached.designerClass;
                    }
                }
            } catch {
                projectOptions = {};
            }
        }
        if (!moduleMetadataKnown) {
            // The project has not reported this module's kind yet (typically
            // the project has not been indexed yet on first open). Analyzing
            // with a guessed 'standard' kind floods class modules with bogus
            // "'Me' is only valid in a class..." errors until a later pass
            // corrects them - publish nothing and retry the full pass instead.
            if (pass === 'full' && scheduler.isCurrentRun(document, key, generation, documentVersion)) {
                const retries = fullPassMetadataRetries.get(key) ?? 0;
                if (retries < FULL_PASS_METADATA_RETRY_MAX) {
                    fullPassMetadataRetries.set(key, retries + 1);
                    const prev = fullPassMetadataRetryTimers.get(key);
                    if (prev) { clearTimeout(prev); }
                    const timer = setTimeout(() => {
                        fullPassMetadataRetryTimers.delete(key);
                        run(document);
                    }, FULL_PASS_METADATA_RETRY_MS);
                    (timer as unknown as { unref?: () => void }).unref?.();
                    fullPassMetadataRetryTimers.set(key, timer);
                }
            }
            return;
        }
        fullPassMetadataRetries.delete(key);

        const analysisSettings = await analysisSettingsForDiagnostics(projectPath);
        if (!scheduler.isCurrentRun(document, key, generation, documentVersion)) { return; }
        const activeEditor = vscode.window.activeTextEditor;
        // Early results without a worker are retained unfiltered; when the
        // early worker runs the full rule set (desktop), the full pass skips
        // for the same generation, so pass the active incomplete-expression
        // offset here too.
        const activeIncompleteExpressionOffset = (!earlyPass || selectedWorker?.available === true)
            && activeEditor?.document === document
            ? document.offsetAt(activeEditor.selection.active)
            : undefined;

        // The independent early worker publishes every severity while the full
        // worker is busy. Both reuse the shared analyzer/rule code.
        if (selectedWorker?.available && (!projectPath || projectRecord)) {
            try {
                // Standalone exports do not need a project seed, but their
                // analysis still belongs on the worker rather than the host.
                const record = projectRecord;
                const wbKey = projectPath ? projectKey(projectPath) : undefined;
                const crossGeneration = record?.crossModuleGeneration(moduleName);
                if (record && wbKey !== undefined && crossGeneration !== undefined) {
                    selectedWorker.ensureSeeded(wbKey, crossGeneration, () => record.modules.map((m) => ({
                        moduleName: m.moduleName,
                        source: m.source,
                        type: m.type,
                        documentType: m.documentType,
                        implicitMembers: m.implicitMembers,
                        predeclaredId: m.predeclaredId,
                        designerClass: m.designerClass,
                    })), record.conditionalConstants);
                }
                const workerResult = await selectedWorker.analyze({
                    errorsOnly: false,
                    latestOnly: true,
                    docKey: key,
                    projectKey: wbKey,
                    generation: crossGeneration,
                    source: text,
                    moduleName,
                    moduleType,
                    moduleKind,
                    documentType,
                    severityOverrides: analysisSettings.ruleSeverityOverrides,
                    activeIncompleteExpressionOffset,
                    host: projectPath ? hostTokenForFileName(projectPath) : undefined,
                    referencedHosts: wbKey ? referencedHostsByProject.get(wbKey) : undefined,
                    referencedLibraries: wbKey ? referencedLibrariesByProject.get(wbKey) : undefined,
                    referencedProjects: wbKey ? referencedProjectsByProject.get(wbKey) : undefined,
                    projectName: wbKey ? projectNameByProject.get(wbKey) : undefined,
                    referencedProjectSurfaces: wbKey ? referencedProjectSurfacesByProject.get(wbKey) : undefined,
                    designerClass,
                    workbookSheets: wbKey ? workbookSheetsByProject.get(wbKey) : undefined,
                });
                if (!scheduler.isCurrentRun(document, key, generation, documentVersion)) { return; }
                const diagnostics = diagnosticsFromModuleAnalysis(
                    document,
                    workerResult,
                    analysisSettings.untrackedRules,
                    settingsDiagnostics,
                );
                publishDiagnosticsIfCurrent(document, key, generation, documentVersion, pass, diagnostics, !workerResult.analysisFailures?.length);
                return;
            } catch (err) {
                if (err instanceof Error && err.name === 'AnalysisSnapshotSuperseded') { return; }
                if (isAnalysisWorkerTimeoutError(err)) { throw err; }
                // Worker unavailable or died mid-request: fall through to the
                // in-host pass, which produces identical results.
            }
        }

        // A failed or superseded worker request must not analyze an obsolete snapshot.
        if (!scheduler.isCurrentRun(document, key, generation, documentVersion)) { return; }
        // Project facts are only consumed by the synchronous fallback. Building
        // them for healthy worker passes duplicates expensive whole-project work
        // on the editor host before dispatching the off-thread analysis.
        if (projectRecord) {
            projectRecord.projectProcedures ??= projectProcedureSignatures(projectRecord.project);
            projectOptions = projectAnalysisOptionsForModule(
                projectRecord.project, moduleName, projectRecord.projectProcedures,
            );
        }
        const moduleAnalysis = analyzeVbaModuleSource({
            errorsOnly: false,
            source: text,
            moduleName,
            moduleType,
            moduleKind,
            documentType,
            severityOverrides: analysisSettings.ruleSeverityOverrides,
            ...projectOptions,
            activeIncompleteExpressionOffset,
            host: projectPath ? hostTokenForFileName(projectPath) : undefined,
            referencedHosts: projectPath
                ? referencedHostsByProject.get(projectKey(projectPath))
                : undefined,
            referencedLibraries: projectPath ? referencedLibrariesByProject.get(projectKey(projectPath)) : undefined,
            referencedProjects: projectPath ? referencedProjectsByProject.get(projectKey(projectPath)) : undefined,
            projectName: projectPath ? projectNameByProject.get(projectKey(projectPath)) : undefined,
            referencedProjectSurfaces: projectPath ? referencedProjectSurfacesByProject.get(projectKey(projectPath)) : undefined,
            designerClass,
            workbookSheets: projectPath ? workbookSheetsByProject.get(projectKey(projectPath)) : undefined,
        });
        const diagnostics = diagnosticsFromModuleAnalysis(
            document,
            moduleAnalysis,
            analysisSettings.untrackedRules,
            settingsDiagnostics,
        );
        publishDiagnosticsIfCurrent(document, key, generation, documentVersion, pass, diagnostics, !moduleAnalysis.analysisFailures?.length);
    };

    const diagnosticsFromModuleAnalysis = (
        document: vscode.TextDocument,
        moduleAnalysis: Pick<ReturnType<typeof analyzeVbaModuleSource>, 'diagnostics' | 'analysisFailures'>,
        untrackedRules: readonly string[],
        settingsDiagnostics: readonly vscode.Diagnostic[],
    ): vscode.Diagnostic[] => {
        logAnalysisFailures(moduleLabel(document.uri), moduleAnalysis.analysisFailures);
        const diagnostics: vscode.Diagnostic[] = [...settingsDiagnostics];
        for (const d of moduleAnalysis.diagnostics) {
            if (!isAnalysisRuleTracked(d.code, untrackedRules)) {
                continue;
            }
            const diag = new vscode.Diagnostic(
                new vscode.Range(
                    document.positionAt(d.span.start),
                    document.positionAt(d.span.end),
                ),
                d.message,
                severityToVscode(d.severity),
            );
            diag.source = diagnosticSourceForCode(d.code);
            if (d.code) {
                diag.code = d.code;
            }
            if (d.data) {
                (diag as XlideDiagnosticWithData)[XLIDE_DIAGNOSTIC_DATA] = d.data;
            }
            const meta = d.code ? diagnosticMetadataForCode(d.code) : undefined;
            // Tag syntax-category findings so they can be held on the active line
            // (e.g. an `If` with no `Then` yet) until the cursor leaves the line.
            if (meta?.category === 'syntax') {
                heldWhileTyping.add(diag);
            }
            // Dead code fades rather than underlines.
            if (meta?.tag === 'unnecessary') {
                diag.tags = [vscode.DiagnosticTag.Unnecessary];
            }
            diagnostics.push(diag);
        }
        return diagnostics;
    };

    const publishDiagnosticsIfCurrent = (
        document: vscode.TextDocument,
        key: string,
        generation: number,
        documentVersion: number,
        pass: DiagnosticPassKind,
        diagnostics: vscode.Diagnostic[],
        complete = true,
    ): void => {
        if (!scheduler.isCurrentRun(document, key, generation, documentVersion)) {
            return;
        }
        if (!usesEarlyDiagnosticPass(document, pass) && !scheduler.shouldPublish(key, generation, pass)) {
            return;
        }
        publish(document.uri, documentVersion, diagnostics, usesEarlyDiagnosticPass(document, pass), complete ? generation : undefined);
    };

    /** The open modules of a project - of every project for an empty path - but `except`. */
    const openProjectDocuments = (projectPath: string, except?: string): vscode.TextDocument[] => {
        const key = projectPath ? projectKey(projectPath) : undefined;
        const exceptKey = except === undefined ? undefined : moduleIdentityKey(except);
        return vscode.workspace.textDocuments.filter((document) => {
            const location = moduleLocationOfDocument(document);
            return location !== undefined
                && (key === undefined || projectKey(location.projectPath) === key)
                && moduleIdentityKey(location.moduleName) !== exceptKey;
        });
    };

    const rerunProjectDocuments = (projectPath: string): void => {
        openProjectDocuments(projectPath).forEach((document) => run(document));
    };

    context.subscriptions.push(
        collection,
        scheduler,
        {
            dispose: () => {
                for (const timer of fullPassMetadataRetryTimers.values()) { clearTimeout(timer); }
                fullPassMetadataRetryTimers.clear();
                referencedHostsByProject.clear();
                workbookSheetsByProject.clear();
                referencedLibrariesByProject.clear();
                referencedProjectsByProject.clear();
                projectNameByProject.clear();
                referencedProjectSurfacesByProject.clear();
                analysisSettingsCache.clear();
            },
        },
        // Another module was written, created, renamed or removed, or saved
        // from its editor. What it defines is what the other modules' calls
        // resolve against, so they are analyzed again: a module an agent just
        // created used to stay "not defined" in the module calling it until
        // that module's own editor was touched. Only the full pass - their
        // own text did not change - but a VB6 project's file has none, and its
        // local pass is its analysis.
        projectIndexService.onDidChangeProject(({ projectPath, moduleName }) => {
            for (const document of openProjectDocuments(projectPath, moduleName)) {
                scheduler.schedule(document, document.uri.scheme === XLIDE_SCHEME
                    ? { fullDelayMs: DIAGNOSTIC_PROJECT_CHANGE_DELAY_MS }
                    : { localDelayMs: DIAGNOSTIC_PROJECT_CHANGE_DELAY_MS });
            }
        }),
        // A VB6 or linked export-folder map that just loaded or changed can
        // move a file from "loose module" to "member of a project", which
        // changes its analysis: rerun every open file on disk.
        onDidChangeVb6Projects(() => {
            for (const document of vscode.workspace.textDocuments) {
                if (document.uri.scheme === 'file' && isVbaDocument(document)) {
                    scheduler.schedule(document);
                }
            }
        }),
        onDidChangeLinkedExportFolders(() => {
            for (const document of vscode.workspace.textDocuments) {
                if (document.uri.scheme === 'file' && isVbaDocument(document)) {
                    scheduler.schedule(document);
                }
            }
        }),
        vscode.workspace.onDidOpenTextDocument((document) => scheduler.schedule(document, {
            localDelayMs: DIAGNOSTIC_OPEN_LOCAL_DELAY_MS,
            fullDelayMs: DIAGNOSTIC_OPEN_FULL_DELAY_MS,
        })),
        vscode.workspace.onDidChangeTextDocument((e) => {
            if (e.contentChanges.length === 0) {
                return;
            }
            scheduler.schedule(e.document);
        }),
        vscode.window.onDidChangeActiveTextEditor(() => {
            const editor = vscode.window.activeTextEditor;
            // Re-apply current-line suppression for every cached document: the doc
            // we left should reveal its held diagnostics, and the doc we entered
            // should hide them on its cursor line.
            for (const entry of new Map([...lastDiagnostics, ...lastEarlyDiagnostics]).values()) {
                const key = entry.uri.toString();
                const line = activeSuppressedLine(entry.uri);
                // Skip docs whose suppressed line did not change - i.e. every doc
                // that is neither the editor we left nor the one we entered - so we
                // avoid a needless Array.filter + collection.set re-ingest per doc.
                if (lastSuppressedLine.get(key) === line) {
                    continue;
                }
                lastSuppressedLine.set(key, line);
                refreshPublished(entry.uri);
            }
            if (editor) {
                const activeKey = editor.document.uri.toString();
                const fullFresh = lastDiagnostics.get(activeKey)?.version === editor.document.version;
                const earlyEntry = lastEarlyDiagnostics.get(activeKey);
                const earlyComplete = earlyEntry?.version === editor.document.version
                    && earlyEntry.completeGeneration !== undefined;
                if (!fullFresh && !earlyComplete) {
                    scheduler.schedule(editor.document, {
                        localDelayMs: DIAGNOSTIC_OPEN_LOCAL_DELAY_MS,
                        fullDelayMs: DIAGNOSTIC_OPEN_FULL_DELAY_MS,
                    });
                }
            }
        }),
        vscode.window.onDidChangeTextEditorSelection((e) => {
            const doc = e.textEditor.document;
            const entry = lastDiagnostics.get(doc.uri.toString());
            const syntax = lastEarlyDiagnostics.get(doc.uri.toString());
            // Re-apply suppression when the cursor line changes. Skip when an edit is
            // pending (version drift) - the debounced re-run will republish with
            // correct positions - or when the active line is unchanged.
            if (entry?.version !== doc.version && syntax?.version !== doc.version) {
                return;
            }
            const line = activeSuppressedLine(doc.uri);
            if (lastSuppressedLine.get(doc.uri.toString()) === line) {
                return;
            }
            lastSuppressedLine.set(doc.uri.toString(), line);
            refreshPublished(doc.uri);
        }),
        vscode.workspace.onDidCloseTextDocument((doc) => {
            scheduler.cancel(doc.uri.toString());
            collection.delete(doc.uri);
            lastDiagnostics.delete(doc.uri.toString());
            lastEarlyDiagnostics.delete(doc.uri.toString());
            lastSuppressedLine.delete(doc.uri.toString());
            moduleMetaByDoc.delete(doc.uri.toString());
            fullPassMetadataRetries.delete(doc.uri.toString());
            const retryTimer = fullPassMetadataRetryTimers.get(doc.uri.toString());
            if (retryTimer) {
                clearTimeout(retryTimer);
                fullPassMetadataRetryTimers.delete(doc.uri.toString());
            }
            workerClient?.forget(doc.uri.toString());
            errorWorker?.forget(doc.uri.toString());
            settingsWatchers.prune();
            const closedLocation = moduleLocationOfDocument(doc);
            if (closedLocation) {
                const closedKey = projectKey(closedLocation.projectPath);
                const stillOpen = vscode.workspace.textDocuments.some((openDoc) => {
                    if (openDoc === doc) { return false; }
                    const openLocation = moduleLocationOfDocument(openDoc);
                    return openLocation !== undefined && projectKey(openLocation.projectPath) === closedKey;
                });
                if (!stillOpen) {
                    referencedHostsByProject.delete(closedKey);
                    workbookSheetsByProject.delete(closedKey);
                    referencedLibrariesByProject.delete(closedKey);
                    referencedProjectsByProject.delete(closedKey);
                    projectNameByProject.delete(closedKey);
                    referencedProjectSurfacesByProject.delete(closedKey);
                    analysisSettingsCache.delete(closedKey);
                }
            }
        }),
        vscode.workspace.onDidChangeConfiguration((e) => {
            if (e.affectsConfiguration('xlide.diagnostics') ||
                e.affectsConfiguration('xlide.analysis')) {
                invalidateAnalysisSettingsForProject(undefined);
                vscode.workspace.textDocuments.forEach((document) => run(document));
            }
        }),
        settingsWatchers,
    );
    vscode.workspace.textDocuments.forEach((document) => scheduler.schedule(document, {
        localDelayMs: DIAGNOSTIC_OPEN_LOCAL_DELAY_MS,
        fullDelayMs: DIAGNOSTIC_OPEN_FULL_DELAY_MS,
    }));
    return {
        refreshAll: () => {
            vscode.workspace.textDocuments.forEach((document) => run(document));
        },
    };
}
