// Shared incremental per-project index (audit #22/#122/#49).
//
// Owns ONE long-lived ProjectIndex per project, built once from the symbol
// index and then kept current by folding in single-module deltas: open-editor
// text on access (per document version) and saved/index changes via
// VbaSymbolIndex.onDidChange. This replaces the per-consumer caches that each
// rebuilt the whole project index from scratch (navigation per open-document
// version, completion per document version, semantic tokens per 5s TTL).
//
// View semantics, reconciling the previously divergent consumers:
//  - 'live' (diagnostics, navigation reads, completion, semantic tokens):
//    a module whose latest source fails to index keeps its last successfully
//    indexed version in both the project and the byModule views, exactly like
//    the previous diagnostics context. Modules that have never indexed
//    successfully are absent, matching the previous fresh "live" builds.
//  - 'strict' (rename): the recorded per-module failure is rethrown, matching
//    buildVbaProjectIndexAsync without ignoreInvalidModules, which threw on
//    the first invalid module of a fresh build.
// The byModule views always carry the source text the project index actually
// parsed, so symbol spans resolved against them are self-consistent.

import type { ReferencedProjectSurface } from './analyzer/symbols/referencedProjects';
import * as vscode from 'vscode';
import * as path from 'path';
import { evictOldest } from './util/boundedMap';

const MAX_CACHED_PROJECT_RECORDS = 16;
import {
    XLIDE_SCHEME,
    moduleIdentityKey,
    projectIdentityKey,
} from './xlideFileSystem';
import { VbaSymbolIndex, type VbaModuleSymbols } from './vbaSymbolIndex';
import { parseProjectConditionalConstants } from './analyzer';
import type { VbaProjectReference } from './vba/vbaProjectReferences';
import type { WorkbookSheetInfo } from './analyzer/symbols/sheetChanges';
import { analysisSourceForDocument, moduleLocationOfDocument } from './vbaDocumentLocation';
import type {
    EventHandlerDocumentType,
    ModuleSymbolKind,
    ProjectIndex,
} from './analyzer';
import {
    buildLiveVbaProjectIndexAsync,
    moduleKindFromType,
    projectProcedureSignatures,
} from './vbaProjectAnalysis';

// Invalidation is event-driven (the symbol index fires onDidChange for module
// edits, adds, and removals), so the TTL is only a stale-context backstop.
const PROJECT_INDEX_CONTEXT_TTL_MS = 10 * 60_000;

export type VbaProjectViewMode = 'live' | 'strict';

export interface VbaProjectModuleMetadata {
    moduleName: string;
    moduleType?: string;
    moduleKind: ModuleSymbolKind;
    documentType?: EventHandlerDocumentType;
    /**
     * The class a designer makes the module: a VB6 designer's (`VB.Form`,
     * `VB.MDIForm`) or an Access design's (`Access.Form`). Absent for a UserForm.
     */
    designerClass?: string;
}

export interface VbaProjectContext {
    readonly projectPath: string;
    readonly project: ProjectIndex;
    /**
     * The type libraries the project references. A project that references
     * another application's library can name its types, so this decides
     * which object models the module is analyzed against.
     */
    readonly references: readonly VbaProjectReference[];
    /** The project's own name, which qualifies its types; undefined before it is read. */
    readonly projectName: string | undefined;
    /** What each referenced VBA project XLIDE could read offers this one; undefined before it is read. */
    readonly referencedProjects: readonly ReferencedProjectSurface[] | undefined;
    /** The workbook's sheets as saved; undefined for other files or before they are read. */
    readonly sheets: readonly WorkbookSheetInfo[] | undefined;
    /**
     * The project's conditional compilation arguments, raw as the VBE property
     * holds them (`Name = Value : Name = Value`): what `project` was built
     * with, for an analysis worker seeded from this context (issue #1319).
     */
    readonly conditionalConstants?: string;
    /** Module views whose source is the text the project index last parsed. */
    readonly modules: VbaModuleSymbols[];
    readonly byModule: Map<string, VbaModuleSymbols>;
    /** Metadata for every known module, including currently invalid ones. */
    readonly moduleMetadata: Map<string, VbaProjectModuleMetadata>;
    /** Consumer-memoized signatures; the service resets this on any change. */
    projectProcedures?: ReturnType<typeof projectProcedureSignatures>;
    readonly loadedAt: number;
    /**
     * Monotonic counter of module-source changes applied to this record,
     * excluding changes to `moduleName` itself. Consumers analyzing one module
     * use it to detect when any OTHER module's content moved (cross-module
     * context changed) - e.g. to invalidate incremental analysis state or
     * reseed an analysis worker. A record rebuilt for the same project starts
     * above every value an earlier one gave, so a rebuild moves it too.
     */
    /** Monotonic counter of all module-source changes applied to this record. */
    readonly generation?: number;
    crossModuleGeneration(moduleName: string): number;
}

/**
 * Advances with every change any record takes in, and each new record starts
 * above it. A rebuilt record used to count from zero again, so it could hand
 * out a generation the one it replaced had already given: the analysis
 * worker, which reseeds only when the generation moves, then went on
 * analyzing against the modules as they were before the rebuild - a module an
 * agent had just created stayed "not defined" in the module that calls it.
 */
let generationClock = 0;

class ProjectRecord implements VbaProjectContext {
    references: readonly VbaProjectReference[] = [];
    projectName: string | undefined;
    referencedProjects: readonly ReferencedProjectSurface[] | undefined;
    sheets: readonly WorkbookSheetInfo[] | undefined;
    conditionalConstants: string | undefined;
    readonly byModule = new Map<string, VbaModuleSymbols>();
    readonly moduleMetadata = new Map<string, VbaProjectModuleMetadata>();
    /** moduleKey -> error from the most recent failed module apply. */
    readonly invalidModules = new Map<string, unknown>();
    readonly appliedDocumentVersions = new Map<string, number>();
    projectProcedures?: ReturnType<typeof projectProcedureSignatures>;
    loadedAt = Date.now();
    private readonly _generationBase = ++generationClock;
    private _changeCounter = 0;
    private readonly _changesByModule = new Map<string, number>();

    constructor(
        readonly projectPath: string,
        readonly project: ProjectIndex,
    ) {}

    get modules(): VbaModuleSymbols[] {
        return [...this.byModule.values()];
    }

    /** Folds one module source into the project, tracking views and validity. */
    applyModule(
        moduleName: string,
        source: string,
        metadata: {
            moduleType?: string;
            documentType?: EventHandlerDocumentType;
            designerClass?: string;
            implicitMembers?: VbaModuleSymbols['implicitMembers'];
            predeclaredId?: boolean;
        },
    ): void {
        const moduleKey = moduleIdentityKey(moduleName);
        const previous = this.moduleMetadata.get(moduleKey);
        // What the host read BESIDE the text - a form's controls, the
        // default-instance attribute - is not in the text, so new text alone
        // says nothing about it. Folding in an open editor used to forget
        // both: the form's controls left `Me.` the moment its code was open.
        const known = this.byModule.get(moduleKey);
        const implicitMembers = metadata.implicitMembers ?? known?.implicitMembers;
        const predeclaredId = metadata.predeclaredId ?? known?.predeclaredId;
        const moduleType = metadata.moduleType ?? previous?.moduleType;
        const meta: VbaProjectModuleMetadata = {
            moduleName,
            moduleType,
            moduleKind: moduleKindFromType(moduleType),
            documentType: metadata.documentType ?? previous?.documentType,
            designerClass: metadata.designerClass ?? previous?.designerClass,
        };
        this.moduleMetadata.set(moduleKey, meta);
        this._recordChange(moduleName);
        try {
            this.project.setModule({
                moduleName,
                moduleKind: meta.moduleKind,
                source,
                implicitMembers,
                predeclaredId,
                designerClass: meta.designerClass,
                documentType: meta.documentType,
            });
        } catch (err) {
            // Keep the previous indexed version while the latest source is
            // parser-recovered/incomplete; remember the failure so strict
            // consumers (rename) surface it the way a fresh strict build did.
            this.invalidModules.set(moduleKey, err);
            this.markChanged();
            return;
        }
        this.invalidModules.delete(moduleKey);
        this.byModule.set(moduleKey, {
            moduleName,
            source,
            type: meta.moduleType,
            documentType: meta.documentType,
            implicitMembers,
            predeclaredId,
            designerClass: meta.designerClass,
            filePath: known?.filePath,
        });
        this.markChanged();
    }

    markChanged(): void {
        this.projectProcedures = undefined;
        this.loadedAt = Date.now();
    }

    get generation(): number {
        return this._generationBase + this._changeCounter;
    }

    crossModuleGeneration(moduleName: string): number {
        return this._generationBase + this._changeCounter
            - (this._changesByModule.get(moduleIdentityKey(moduleName)) ?? 0);
    }

    private _recordChange(moduleName: string): void {
        generationClock += 1;
        this._changeCounter += 1;
        const key = moduleIdentityKey(moduleName);
        this._changesByModule.set(key, (this._changesByModule.get(key) ?? 0) + 1);
    }

    /** Throws the first recorded invalid-module error, in module-list order. */
    throwIfInvalid(): void {
        if (this.invalidModules.size === 0) {
            return;
        }
        for (const moduleKey of this.moduleMetadata.keys()) {
            if (this.invalidModules.has(moduleKey)) {
                throw this.invalidModules.get(moduleKey);
            }
        }
        throw [...this.invalidModules.values()][0];
    }
}

function projectKey(projectPath: string): string {
    return projectIdentityKey(path.resolve(projectPath));
}

/**
 * One long-lived incremental ProjectIndex per project, shared by diagnostics,
 * navigation, completion/hover/signature help, and semantic tokens.
 */
export class VbaProjectIndexService implements vscode.Disposable {
    private readonly _records = new Map<string, ProjectRecord>();
    private readonly _loads = new Map<string, Promise<ProjectRecord>>();
    private readonly _subscriptions: vscode.Disposable[];
    private readonly _onDidChangeProject = new vscode.EventEmitter<{ projectPath: string; moduleName?: string }>();

    /**
     * Fires once a project's modules changed - one module when it is named,
     * else the whole project; every project when the path is empty - and the
     * service already serves the new content. A module that calls into the
     * changed one is analyzed against it, so its findings are stale until
     * it is analyzed again.
     */
    readonly onDidChangeProject = this._onDidChangeProject.event;

    constructor(private readonly _index: VbaSymbolIndex) {
        this._subscriptions = [
            _index.onDidChange(({ projectPath, moduleName }) => {
                if (!(projectPath && moduleName && this._applyIndexModule(projectPath, moduleName))) {
                    this.invalidate(projectPath || undefined);
                }
                this._onDidChangeProject.fire({ projectPath, moduleName });
            }),
            vscode.workspace.onDidCloseTextDocument((document) => {
                if (!this._revertClosedDocument(document)) {
                    this._invalidateForDocument(document);
                }
            }),
        ];
    }

    /**
     * Returns the shared project context, folding in any open-document edits
     * first. 'strict' rethrows the latest indexing failure when any module's
     * current source is invalid; 'live' serves last-good content instead.
     */
    async contextForProject(
        projectPath: string,
        mode: VbaProjectViewMode = 'live',
    ): Promise<VbaProjectContext> {
        const record = await this._recordForProject(projectPath);
        this._applyOpenDocumentSources(projectPath, record);
        if (mode === 'strict') {
            record.throwIfInvalid();
        }
        return record;
    }

    /** Current cached project facts, with open-editor overlays, without loading from disk. */
    cachedContextForProject(projectPath: string): VbaProjectContext | undefined {
        const key = projectKey(projectPath);
        const record = this._records.get(key);
        if (!record) { return undefined; }
        if (Date.now() - record.loadedAt >= PROJECT_INDEX_CONTEXT_TTL_MS) {
            this._records.delete(key);
            return undefined;
        }
        this._records.delete(key);
        this._records.set(key, record);
        this._applyOpenDocumentSources(projectPath, record);
        return record;
    }

    invalidate(projectPath?: string): void {
        if (!projectPath) {
            this._records.clear();
            this._loads.clear();
            return;
        }
        const key = projectKey(projectPath);
        this._records.delete(key);
        this._loads.delete(key);
    }

    dispose(): void {
        for (const subscription of this._subscriptions) {
            subscription.dispose();
        }
        this._onDidChangeProject.dispose();
        this._records.clear();
        this._loads.clear();
    }

    private async _recordForProject(projectPath: string): Promise<ProjectRecord> {
        const key = projectKey(projectPath);
        const cached = this._records.get(key);
        if (cached && Date.now() - cached.loadedAt < PROJECT_INDEX_CONTEXT_TTL_MS) {
            this._records.delete(key);
            this._records.set(key, cached);
            return cached;
        }
        const existingLoad = this._loads.get(key);
        if (existingLoad) {
            return existingLoad;
        }
        const load = this._buildRecord(projectPath);
        this._loads.set(key, load);
        try {
            const record = await load;
            if (this._loads.get(key) === load) {
                this._records.delete(key);
                this._records.set(key, record);
                evictOldest(this._records, MAX_CACHED_PROJECT_RECORDS);
            }
            return record;
        } finally {
            if (this._loads.get(key) === load) {
                this._loads.delete(key);
            }
        }
    }

    private async _buildRecord(projectPath: string): Promise<ProjectRecord> {
        const modules = await this._index.getAllModules(projectPath);
        const conditionalConstants = this._index.projectConditionalConstants(projectPath);
        const invalid = new Map<string, unknown>();
        const project = await buildLiveVbaProjectIndexAsync(
            modules.map((mod) => ({
                moduleName: mod.moduleName,
                moduleKind: moduleKindFromType(mod.type),
                type: mod.type,
                documentType: mod.documentType,
                source: mod.source,
                implicitMembers: mod.implicitMembers,
                predeclaredId: mod.predeclaredId,
                designerClass: mod.designerClass,
            })),
            undefined,
            {
                onInvalidModule: (moduleName, error) =>
                    invalid.set(moduleIdentityKey(moduleName), error),
                // The project's own #If arguments, so a custom flag is decided
                // rather than leaving every arm of its chains live.
                conditionalCompilation: {
                    projectConstants: parseProjectConditionalConstants(conditionalConstants),
                },
            },
        );
        const record = new ProjectRecord(projectPath, project);
        record.references = this._index.projectReferences(projectPath);
        record.projectName = this._index.projectName(projectPath);
        record.referencedProjects = this._index.referencedProjects(projectPath);
        record.sheets = this._index.projectSheets(projectPath);
        record.conditionalConstants = conditionalConstants;
        for (const mod of modules) {
            const moduleKey = moduleIdentityKey(mod.moduleName);
            record.moduleMetadata.set(moduleKey, {
                moduleName: mod.moduleName,
                moduleType: mod.type,
                moduleKind: moduleKindFromType(mod.type),
                documentType: mod.documentType,
                designerClass: mod.designerClass,
            });
            if (invalid.has(moduleKey)) {
                record.invalidModules.set(moduleKey, invalid.get(moduleKey));
                continue;
            }
            record.byModule.set(moduleKey, {
                moduleName: mod.moduleName,
                source: mod.source,
                type: mod.type,
                documentType: mod.documentType,
                implicitMembers: mod.implicitMembers,
                predeclaredId: mod.predeclaredId,
                designerClass: mod.designerClass,
                filePath: mod.filePath,
            });
        }
        return record;
    }

    /**
     * Folds the editor text of every open module of the container (by
     * version): a project's virtual documents, or a VB6 project's own files.
     */
    private _applyOpenDocumentSources(projectPath: string, record: ProjectRecord): void {
        const key = projectKey(projectPath);
        for (const openDocument of vscode.workspace.textDocuments) {
            const location = moduleLocationOfDocument(openDocument);
            if (!location || projectKey(location.projectPath) !== key) {
                continue;
            }
            // An editor left open on a module the project no longer has -
            // renamed or deleted, by an agent, the tree or the VBE - is no
            // part of it. Folding it in kept the module alive for analysis, so
            // a call to it still resolved. Exception: a newly created linked
            // export file on disk is folded in so cross-module IntelliSense
            // works before its first import.
            if (!record.moduleMetadata.has(moduleIdentityKey(location.moduleName)) && !location.linkedExport) {
                continue;
            }
            const documentKey = openDocument.uri.toString();
            if (record.appliedDocumentVersions.get(documentKey) === openDocument.version) {
                continue;
            }
            record.applyModule(location.moduleName, analysisSourceForDocument(openDocument), {});
            record.appliedDocumentVersions.set(documentKey, openDocument.version);
        }
    }

    // Incrementally folds a single changed module into the cached record so a
    // save does not force a full-project rebuild. Returns false when the
    // update could not be applied and the caller must invalidate instead.
    private _applyIndexModule(projectPath: string, moduleName: string): boolean {
        const key = projectKey(projectPath);
        if (this._loads.has(key)) {
            return false;
        }
        const record = this._records.get(key);
        if (!record) {
            // Nothing cached, so there is nothing to refresh or invalidate.
            return true;
        }
        const mod = this._index.peekModule(projectPath, moduleName);
        if (!mod) {
            return false;
        }
        record.applyModule(mod.moduleName, mod.source, {
            moduleType: mod.type,
            documentType: mod.documentType,
            designerClass: mod.designerClass,
            implicitMembers: mod.implicitMembers,
            predeclaredId: mod.predeclaredId,
        });
        const modKey = moduleIdentityKey(mod.moduleName);
        for (const openDocument of vscode.workspace.textDocuments) {
            const loc = moduleLocationOfDocument(openDocument);
            if (loc && projectKey(loc.projectPath) === key && moduleIdentityKey(loc.moduleName) === modKey) {
                record.appliedDocumentVersions.delete(openDocument.uri.toString());
            }
        }
        return true;
    }

    // A closed editor reverts to the indexed module content. Fold that module
    // back in, as a save does, rather than rebuilding the project: VS Code
    // disposes closed documents late, and a rebuild then left the next `=`
    // menu without project facts. Returns false when the caller must
    // invalidate instead.
    private _revertClosedDocument(document: vscode.TextDocument): boolean {
        const location = moduleLocationOfDocument(document);
        if (!location) {
            return false;
        }
        const key = projectKey(location.projectPath);
        const moduleKey = moduleIdentityKey(location.moduleName);
        const record = this._records.get(key);
        // Nothing cached, or an editor on a module the project no longer has
        // (renamed or deleted), which was never folded in: nothing to revert.
        if (!record || !record.moduleMetadata.has(moduleKey)) {
            return true;
        }
        // An editor closed without edits leaves nothing to reparse, unless its
        // text failed to index and the failure must be cleared.
        const unchanged = !this._loads.has(key) && !record.invalidModules.has(moduleKey)
            && this._index.peekModule(location.projectPath, location.moduleName)?.source === record.byModule.get(moduleKey)?.source;
        if (!unchanged && !this._applyIndexModule(location.projectPath, location.moduleName)) {
            return false;
        }
        // A form's code and its .form markup are one module: a face still open
        // folds its text back in on the next access.
        for (const face of [document, ...vscode.workspace.textDocuments]) {
            const at = moduleLocationOfDocument(face);
            if (at && projectKey(at.projectPath) === key && moduleIdentityKey(at.moduleName) === moduleKey) {
                record.appliedDocumentVersions.delete(face.uri.toString());
            }
        }
        return true;
    }

    private _invalidateForDocument(document: vscode.TextDocument): void {
        const location = moduleLocationOfDocument(document);
        if (location) {
            this.invalidate(location.projectPath);
        } else if (document.uri.scheme === XLIDE_SCHEME) {
            // A virtual document whose URI no longer decodes: nothing says
            // which project it was, so every record is suspect.
            this._records.clear();
        }
    }
}
