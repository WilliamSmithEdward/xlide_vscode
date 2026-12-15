import type { ReferencedProjectSurface } from './analyzer/symbols/referencedProjects';
import * as vscode from 'vscode';
import { ProjectEngine } from './projectEngine';
import type { EventHandlerDocumentType } from './analyzer/completion/eventHandlers';
import { moduleIdentityKey, projectIdentityKey } from './xlideFileSystem';
import { startPerformanceTrace } from './performanceTrace';
import { yieldToExtensionHost } from './util/async';
import type { VbaProjectReference } from './vba/vbaProjectReferences';
import type { WorkbookSheetInfo } from './analyzer/symbols/sheetChanges';
import { evictOldest } from './util/boundedMap';

const MAX_CACHED_PROJECTS = 16;

export interface VbaModuleSymbols {
    moduleName: string;
    /** Cached module source. */
    source: string;
    /** Host module type from listModules (standard/class/document/userform). */
    type?: string;
    /** Excel document subtype from listModules when the bridge can prove it. */
    documentType?: EventHandlerDocumentType;
    /** A form's designer-declared controls, read from the designer storage. */
    implicitMembers?: { name: string; type: string }[];
    /**
     * True when the module carries `Attribute VB_PredeclaredId = True`, giving
     * it a default instance so its own name is usable as a value. Absent means
     * the attribute header was not read, never "no".
     */
    predeclaredId?: boolean;
    /** The project's conditional compilation arguments; same on every entry. */
    projectConditionalConstants?: string;
    /** The type libraries the project references; same on every entry. */
    projectReferences?: VbaProjectReference[];
    /** A VB6 designer's class (`VB.Form`, `VB.MDIForm`), absent for Office forms. */
    designerClass?: string;
    /** The module's own file when the container's modules are files (VB6). */
    filePath?: string;
}

interface CachedProject {
    /** moduleName -> module symbols */
    modules: Map<string, VbaModuleSymbols>;
    /** Cached project module list from the bridge. */
    moduleList?: VbaModuleEntry[];
    moduleListLoadedAt?: number;
    /**
     * The project's conditional compilation arguments, as the VBE stores them.
     * A project-level fact that arrives with the module read, since the engine
     * has the dir stream open at that point.
     */
    conditionalConstants?: string;
    /**
     * The type libraries the project references, which decide whether a name
     * from another application's object model means anything here. Arrives
     * with the module read for the same reason.
     */
    references?: VbaProjectReference[];
    /** The project's own name, which qualifies its types. Arrives with the module read. */
    projectName?: string;
    /** What each referenced VBA project XLIDE could read offers this one. Arrives with the module read. */
    referencedProjects?: readonly ReferencedProjectSurface[];
    /**
     * The workbook's sheets as saved, which say what `ThisWorkbook.Sheets(...)`
     * can reach. Arrives with the module read; absent for other files.
     */
    sheets?: WorkbookSheetInfo[];
}

interface VbaModuleEntry {
    name: string;
    type: string;
    documentType?: EventHandlerDocumentType;
    /** A form's designer-declared controls, from the engine's designer read. */
    implicitMembers?: { name: string; type: string }[];
    /**
     * True when the module carries `Attribute VB_PredeclaredId = True`, giving
     * it a default instance so its own name is usable as a value. Absent means
     * the attribute header was not read, never "no".
     */
    predeclaredId?: boolean;
    /** The project's conditional compilation arguments; same on every entry. */
    projectConditionalConstants?: string;
    /** The type libraries the project references; same on every entry. */
    projectReferences?: VbaProjectReference[];
    /** A VB6 designer's class (`VB.Form`, `VB.MDIForm`), absent for Office forms. */
    designerClass?: string;
    /** The module's own file when the container's modules are files (VB6). */
    filePath?: string;
}

interface VbaModuleSourceEntry extends VbaModuleEntry {
    source: string;
    /** The workbook's sheets as saved; on the first entry of an Excel read only. */
    projectSheets?: WorkbookSheetInfo[];
    /** The project's own name; same on every entry. */
    projectName?: string;
    /** The referenced VBA projects XLIDE could read; on the first entry only. */
    referencedProjects?: readonly ReferencedProjectSurface[];
}

const MODULE_LIST_CACHE_TTL_MS = 5_000;
const PROJECT_INDEX_YIELD_EVERY_MODULES = 8;

/**
 * Workbook-scoped VBA module source cache. Lazily loads modules on first
 * query; callers can invalidate single modules or whole projects after edits.
 */
export class VbaSymbolIndex implements vscode.Disposable {
    private _cache = new Map<string, CachedProject>();
    private _moduleReads = new Map<string, Promise<VbaModuleSymbols>>();
    private _moduleListReads = new Map<string, Promise<VbaModuleEntry[]>>();
    private _allModuleReads = new Map<string, Promise<VbaModuleSymbols[]>>();
    private _moduleGenerations = new Map<string, number>();
    private _emitter = new vscode.EventEmitter<{ projectPath: string; moduleName?: string }>();
    readonly onDidChange = this._emitter.event;

    constructor(private readonly _bridge: ProjectEngine) {}

    /** Invalidate one module (or the whole project when moduleName is omitted). */
    invalidate(projectPath: string, moduleName?: string): void {
        const key = projectIdentityKey(projectPath);
        const wb = this._cache.get(key);
        if (moduleName === undefined) {
            this._cache.delete(key);
            this.deleteProjectInflight(key);
        } else {
            const moduleKey = moduleIdentityKey(moduleName);
            wb?.modules.delete(moduleKey);
            const requestKey = this.moduleRequestKey(key, moduleKey);
            this.bumpModuleGeneration(requestKey);
            this._moduleReads.delete(requestKey);
            this._allModuleReads.delete(key);
        }
        this._emitter.fire({ projectPath, moduleName });
    }

    invalidateAll(): void {
        this._cache.clear();
        this._moduleReads.clear();
        this._moduleListReads.clear();
        this._allModuleReads.clear();
        this._moduleGenerations.clear();
        this._emitter.fire({ projectPath: '' });
    }

    /** Returns the cached source for a single module, loading on demand. */
    async getModule(projectPath: string, moduleName: string): Promise<VbaModuleSymbols> {
        const key = projectIdentityKey(projectPath);
        const wb = this.cachedProject(key);
        const moduleKey = moduleIdentityKey(moduleName);
        const cached = wb.modules.get(moduleKey);
        if (cached) { return cached; }

        const requestKey = this.moduleRequestKey(key, moduleKey);
        const existingRead = this._moduleReads.get(requestKey);
        if (existingRead) { return existingRead; }

        const generation = this.moduleGeneration(requestKey);
        const promise = (async () => {
            const result = await this._bridge.call<{ source: string }>(
                'readModule',
                { path: projectPath, module: moduleName },
            );
            const mod: VbaModuleSymbols = {
                moduleName,
                source: result.source,
            };
            if (this.moduleGeneration(requestKey) !== generation) {
                return wb.modules.get(moduleKey) ?? mod;
            }
            wb.modules.set(moduleKey, mod);
            return mod;
        })();
        this._moduleReads.set(requestKey, promise);
        promise.then(
            () => {
                if (this._moduleReads.get(requestKey) === promise) {
                    this._moduleReads.delete(requestKey);
                }
            },
            () => {
                if (this._moduleReads.get(requestKey) === promise) {
                    this._moduleReads.delete(requestKey);
                }
            },
        );
        return promise;
    }

    /**
     * The project's conditional compilation arguments, if a module read has
     * already fetched them. Empty until then, which leaves a custom `#If`
     * undecidable rather than guessing at it.
     */
    projectConditionalConstants(projectPath: string): string | undefined {
        return this.cachedProject(projectIdentityKey(projectPath)).conditionalConstants;
    }

    /**
     * The type libraries the project references, if a module read has already
     * fetched them. Empty until then, which leaves a cross-application name
     * unresolved rather than guessing that the reference is there.
     */
    projectReferences(projectPath: string): VbaProjectReference[] {
        return this.cachedProject(projectIdentityKey(projectPath)).references ?? [];
    }

    /** The project's own name, if a module read has already fetched it. */
    projectName(projectPath: string): string | undefined {
        return this.cachedProject(projectIdentityKey(projectPath)).projectName;
    }

    /** The referenced VBA projects a module read could read, if one has run. */
    referencedProjects(projectPath: string): readonly ReferencedProjectSurface[] | undefined {
        return this.cachedProject(projectIdentityKey(projectPath)).referencedProjects;
    }

    /**
     * The workbook's sheets, if a module read has already fetched them.
     * Undefined until then and for anything but a workbook, which leaves
     * sheet names and indexes unchecked.
     */
    projectSheets(projectPath: string): WorkbookSheetInfo[] | undefined {
        return this.cachedProject(projectIdentityKey(projectPath)).sheets;
    }

    /** Returns the cached source for every module in the project. */
    async getAllModules(projectPath: string): Promise<VbaModuleSymbols[]> {
        const key = projectIdentityKey(projectPath);
        const existingRead = this._allModuleReads.get(key);
        if (existingRead) { return existingRead; }

        const promise = (async () => {
            const trace = startPerformanceTrace('projectContext.getAllModules');
            try {
                const cached = this.cachedAllModules(key);
                if (cached) {
                    trace.end('ok', 'cached');
                    return cached;
                }
                const batch = await this.getAllModulesFromBatchRead(projectPath, key);
                trace.end('ok', 'batch');
                return batch;
            } catch (err) {
                trace.end('failed');
                throw err;
            }
        })();
        this._allModuleReads.set(key, promise);
        promise.then(
            () => {
                if (this._allModuleReads.get(key) === promise) {
                    this._allModuleReads.delete(key);
                }
            },
            () => {
                if (this._allModuleReads.get(key) === promise) {
                    this._allModuleReads.delete(key);
                }
            },
        );
        return promise;
    }

    /** Returns the cached module entry without triggering a load. */
    peekModule(projectPath: string, moduleName: string): VbaModuleSymbols | undefined {
        return this._cache
            .get(projectIdentityKey(projectPath))
            ?.modules.get(moduleIdentityKey(moduleName));
    }

    /**
     * Updates one cached module directly from an already-known source snapshot.
     * This avoids a bridge round-trip after saving a virtual VBA editor buffer.
     */
    updateModuleSource(
        projectPath: string,
        moduleName: string,
        source: string,
        metadata: { type?: string; documentType?: EventHandlerDocumentType } = {},
    ): VbaModuleSymbols {
        const key = projectIdentityKey(projectPath);
        const moduleKey = moduleIdentityKey(moduleName);
        const requestKey = this.moduleRequestKey(key, moduleKey);
        this.bumpModuleGeneration(requestKey);
        this._moduleReads.delete(requestKey);
        this._allModuleReads.delete(key);

        const wb = this.cachedProject(key);
        const existing = wb.modules.get(moduleKey);
        const mod: VbaModuleSymbols = {
            moduleName,
            source,
            type: metadata.type ?? existing?.type,
            documentType: metadata.documentType ?? existing?.documentType,
        };
        wb.modules.set(moduleKey, mod);
        this._emitter.fire({ projectPath, moduleName });
        return mod;
    }

    dispose(): void {
        this._cache.clear();
        this._moduleReads.clear();
        this._moduleListReads.clear();
        this._allModuleReads.clear();
        this._moduleGenerations.clear();
        this._emitter.dispose();
    }

    private cachedAllModules(projectKey: string): VbaModuleSymbols[] | undefined {
        const wb = this._cache.get(projectKey);
        const loadedAt = wb?.moduleListLoadedAt ?? 0;
        if (!wb?.moduleList || Date.now() - loadedAt >= MODULE_LIST_CACHE_TTL_MS) {
            return undefined;
        }
        const modules: VbaModuleSymbols[] = [];
        for (const entry of wb.moduleList) {
            const mod = wb.modules.get(moduleIdentityKey(entry.name));
            if (!mod) {
                return undefined;
            }
            mod.type = entry.type;
            mod.documentType = entry.documentType;
            mod.predeclaredId = entry.predeclaredId;
            mod.designerClass = entry.designerClass;
            modules.push(mod);
        }
        return modules;
    }

    private async getAllModulesFromBatchRead(
        projectPath: string,
        projectKey: string,
    ): Promise<VbaModuleSymbols[]> {
        const entries = await this._bridge.call<VbaModuleSourceEntry[]>(
            'readModules',
            { path: projectPath },
        );
        const wb = this.cachedProject(projectKey);
        wb.moduleList = entries.map(({ name, type, documentType, predeclaredId, designerClass }) =>
            ({ name, type, documentType, predeclaredId, designerClass }));
        wb.moduleListLoadedAt = Date.now();
        wb.conditionalConstants = entries.find((e) => e.projectConditionalConstants)
            ?.projectConditionalConstants;
        wb.references = entries.find((e) => e.projectReferences)?.projectReferences;
        wb.projectName = entries.find((e) => e.projectName)?.projectName;
        wb.referencedProjects = entries.find((e) => e.referencedProjects)?.referencedProjects;
        wb.sheets = entries.find((e) => e.projectSheets)?.projectSheets;
        const out: VbaModuleSymbols[] = [];
        for (const [index, entry] of entries.entries()) {
            const moduleKey = moduleIdentityKey(entry.name);
            const requestKey = this.moduleRequestKey(projectKey, moduleKey);
            const existing = wb.modules.get(moduleKey);
            if (existing && this.moduleGeneration(requestKey) > 0) {
                existing.type = entry.type;
                existing.documentType = entry.documentType;
                existing.implicitMembers = entry.implicitMembers;
                existing.predeclaredId = entry.predeclaredId;
                existing.designerClass = entry.designerClass;
                existing.filePath = entry.filePath;
                out.push(existing);
                if ((index + 1) % PROJECT_INDEX_YIELD_EVERY_MODULES === 0) {
                    await yieldToExtensionHost();
                }
                continue;
            }
            const mod: VbaModuleSymbols = {
                moduleName: entry.name,
                source: entry.source,
                type: entry.type,
                documentType: entry.documentType,
                implicitMembers: entry.implicitMembers,
                predeclaredId: entry.predeclaredId,
                designerClass: entry.designerClass,
                filePath: entry.filePath,
            };
            wb.modules.set(moduleKey, mod);
            out.push(mod);
            if ((index + 1) % PROJECT_INDEX_YIELD_EVERY_MODULES === 0) {
                await yieldToExtensionHost();
            }
        }
        return out;
    }

    private cachedProject(projectKey: string): CachedProject {
        let wb = this._cache.get(projectKey);
        if (wb) {
            this._cache.delete(projectKey);
            this._cache.set(projectKey, wb);
            return wb;
        }
        wb = { modules: new Map() };
        this._cache.set(projectKey, wb);
        evictOldest(this._cache, MAX_CACHED_PROJECTS);
        return wb;
    }

    private moduleRequestKey(projectKey: string, moduleKey: string): string {
        return `${projectKey}\n${moduleKey}`;
    }

    private moduleGeneration(requestKey: string): number {
        return this._moduleGenerations.get(requestKey) ?? 0;
    }

    private bumpModuleGeneration(requestKey: string): void {
        this._moduleGenerations.set(requestKey, this.moduleGeneration(requestKey) + 1);
    }

    private deleteProjectInflight(projectKey: string): void {
        const modulePrefix = `${projectKey}\n`;
        for (const key of this._moduleReads.keys()) {
            if (key.startsWith(modulePrefix)) {
                this._moduleReads.delete(key);
                this.bumpModuleGeneration(key);
            }
        }
        this._moduleListReads.delete(projectKey);
        this._allModuleReads.delete(projectKey);
    }
}
