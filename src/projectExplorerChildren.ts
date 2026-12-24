import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';
import * as vscode from 'vscode';
import { ProjectEngine } from './projectEngine';
import {
    defaultMemberVisibility,
    orderModuleMembers,
    type ModuleMemberEntry,
} from './moduleDisplay';
import type { XlideExplorerMemberSort } from './globalSettings';
import { isVb6ProjectPath } from './macroContainerUi';
import { findMacroContainerFiles, findPowerQueryXlsxFiles } from './macroContainerDiscovery';
import {
    isPowerQueryExcelPath,
    type PowerQueryProjectListing,
} from './vba/powerQuery/workbookPowerQuery';
import type { PowerQueryGroup } from './vba/powerQuery/dataMashup';
import { onDidUnlockVbaProject } from './projectPasswordPrompt';
import {
    fileNameForDisplay,
    projectNodeKey,
    type XlideNode,
} from './projectExplorerItems';

const PROTECTION_PROBE_IDLE_DELAY_MS = 2000;

/**
 * Manages cached Power Query listings and stable folder/group nodes for the
 * Project Explorer tree.
 */
export class PowerQueryTreeStore {
    private readonly _listingCache = new Map<string, PowerQueryProjectListing | null>();
    private readonly _listingLoads = new Map<string, Promise<PowerQueryProjectListing | undefined>>();
    private readonly _folderNodes = new Map<string, XlideNode>();
    private readonly _groupNodes = new Map<string, XlideNode>();

    constructor(
        private readonly _bridge: ProjectEngine,
        private readonly _getGeneration: () => number,
        private readonly _isDisposed: () => boolean,
    ) {}

    getCachedListing(filePath: string): PowerQueryProjectListing | null | undefined {
        return this._listingCache.get(projectNodeKey(filePath));
    }

    invalidate(filePath?: string): void {
        if (filePath) {
            const key = projectNodeKey(filePath);
            this._listingCache.delete(key);
            this._listingLoads.delete(key);
            return;
        }
        this._listingCache.clear();
        this._listingLoads.clear();
        this._folderNodes.clear();
        this._groupNodes.clear();
    }

    refreshWorkbook(filePath: string): void {
        const key = projectNodeKey(filePath);
        this._listingCache.delete(key);
        this._listingLoads.delete(key);
        this._folderNodes.delete(key);
        const groupPrefix = `${key}::`;
        for (const groupKey of this._groupNodes.keys()) {
            if (groupKey.startsWith(groupPrefix)) {
                this._groupNodes.delete(groupKey);
            }
        }
    }

    dispose(): void {
        this._listingCache.clear();
        this._listingLoads.clear();
        this._folderNodes.clear();
        this._groupNodes.clear();
    }

    async getListing(filePath: string): Promise<PowerQueryProjectListing | undefined> {
        if (!isPowerQueryExcelPath(filePath)) {
            return undefined;
        }
        const key = projectNodeKey(filePath);
        const cached = this._listingCache.get(key);
        if (cached !== undefined) {
            return cached ?? undefined;
        }
        const inFlight = this._listingLoads.get(key);
        if (inFlight) {
            return inFlight;
        }
        const generation = this._getGeneration();
        const load = this._bridge.call<PowerQueryProjectListing>('listPowerQueries', { path: filePath })
            .then((listing) => {
                if (this._isDisposed() || this._getGeneration() !== generation) {
                    return undefined;
                }
                if (listing && Array.isArray(listing.queries) && (listing.hasDataMashup || listing.queries.length > 0)) {
                    this._listingCache.set(key, listing);
                    return listing;
                }
                this._listingCache.set(key, null);
                return undefined;
            })
            .catch(() => undefined)
            .finally(() => {
                if (this._listingLoads.get(key) === load) {
                    this._listingLoads.delete(key);
                }
            });
        this._listingLoads.set(key, load);
        return load;
    }

    makeProjectFolderNode(filePath: string, itemCount: number): XlideNode {
        const projectKey = projectNodeKey(filePath);
        const pqFolder: XlideNode = {
            kind: 'pqFolder',
            label: uiT('ui.views.explorer.powerQueriesFolder'),
            filePath,
            itemCount,
        };
        this._folderNodes.set(projectKey, pqFolder);
        return pqFolder;
    }

    getParent(
        node: XlideNode,
        getProjectNode: (projectKey: string) => XlideNode | undefined,
    ): XlideNode | undefined {
        if (node.kind === 'pqFolder') {
            return getProjectNode(projectNodeKey(node.filePath));
        }
        if (node.kind === 'pqGroup') {
            const parentGroupId = node.pqGroup?.parentId;
            if (parentGroupId && parentGroupId !== node.pqGroupId) {
                const parentGroup = this._groupNodes.get(`${projectNodeKey(node.filePath)}::${parentGroupId}`);
                if (parentGroup) { return parentGroup; }
            }
            return this._folderNodes.get(projectNodeKey(node.filePath));
        }
        if (node.kind === 'pqQuery') {
            const gid = node.pqSummary?.groupId;
            if (gid) {
                const groupNode = this._groupNodes.get(`${projectNodeKey(node.filePath)}::${gid}`);
                if (groupNode) { return groupNode; }
            }
            return this._folderNodes.get(projectNodeKey(node.filePath));
        }
        return undefined;
    }

    async getFolderChildren(node: XlideNode): Promise<XlideNode[]> {
        const listing = await this.getListing(node.filePath);
        if (!listing) { return []; }
        const pKey = projectNodeKey(node.filePath);
        const groupIds = new Set(listing.groups.map((g) => g.id));
        const topLevelGroups = listing.groups
            .filter((g) => !g.parentId || g.parentId === g.id || !groupIds.has(g.parentId))
            .map((g) => this._makeGroupNode(node.filePath, pKey, g, listing));
        const ungrouped: XlideNode[] = listing.queries
            .filter((q) => !q.groupId || !groupIds.has(q.groupId))
            .map((q) => ({
                kind: 'pqQuery',
                label: q.name,
                filePath: node.filePath,
                pqQueryName: q.name,
                pqSummary: q,
            }));
        return [...topLevelGroups, ...ungrouped];
    }

    async getGroupChildren(node: XlideNode): Promise<XlideNode[]> {
        const listing = await this.getListing(node.filePath);
        if (!listing) { return []; }
        const pKey = projectNodeKey(node.filePath);
        const childGroups = listing.groups
            .filter((g) => g.parentId === node.pqGroupId && g.id !== node.pqGroupId)
            .map((g) => this._makeGroupNode(node.filePath, pKey, g, listing));
        const queries: XlideNode[] = listing.queries
            .filter((q) => q.groupId === node.pqGroupId)
            .map((q) => ({
                kind: 'pqQuery',
                label: q.name,
                filePath: node.filePath,
                pqQueryName: q.name,
                pqSummary: q,
            }));
        return [...childGroups, ...queries];
    }

    private _makeGroupNode(
        filePath: string,
        projectKey: string,
        g: PowerQueryGroup,
        listing: PowerQueryProjectListing,
    ): XlideNode {
        const childGroupCount = listing.groups.filter((child) => child.parentId === g.id && child.id !== g.id).length;
        const queryCount = listing.queries.filter((q) => q.groupId === g.id).length;
        const gNode: XlideNode = {
            kind: 'pqGroup',
            label: g.name,
            filePath,
            pqGroupId: g.id,
            pqGroup: g,
            itemCount: childGroupCount + queryCount,
        };
        this._groupNodes.set(`${projectKey}::${g.id}`, gNode);
        return gNode;
    }
}

/**
 * Lazily probes VBA project password-protection and digital-signature state
 * after tree expansion goes idle, stamping badges onto cached project nodes.
 */
export class ProtectionProbeController {
    private readonly _cache = new Map<string, { isPasswordProtected: boolean; isSigned: boolean; isAccessLocked?: boolean }>();
    private readonly _loads = new Map<string, Promise<void>>();
    private readonly _timers = new Map<string, ReturnType<typeof setTimeout>>();
    private readonly _unlockSubscription: vscode.Disposable | undefined;

    constructor(
        private readonly _bridge: ProjectEngine,
        private readonly _out: vscode.OutputChannel | undefined,
        private readonly _getProjectNode: (projectKey: string) => XlideNode | undefined,
        private readonly _onNodeUpdated: (node: XlideNode) => void,
        private readonly _isDisposed: () => boolean,
    ) {
        this._unlockSubscription = onDidUnlockVbaProject((filePath) => {
            const key = projectNodeKey(filePath);
            this._cache.delete(key);
            this._loads.delete(key); // Ignore an older in-flight locked probe.
            this.cancel(filePath);
            if (this._getProjectNode(key)) { void this._load(filePath); }
        });
    }

    schedule(filePath: string): void {
        if (this._isDisposed()) { return; }
        const key = projectNodeKey(filePath);
        if (this._cache.has(key) || this._loads.has(key)) {
            return;
        }
        if (this._timers.has(key)) {
            return;
        }
        const timer = setTimeout(() => {
            this._timers.delete(key);
            void this._load(filePath);
        }, PROTECTION_PROBE_IDLE_DELAY_MS);
        (timer as unknown as { unref?: () => void }).unref?.();
        this._timers.set(key, timer);
    }

    cancel(filePath: string): void {
        const key = projectNodeKey(filePath);
        const timer = this._timers.get(key);
        if (!timer) {
            return;
        }
        clearTimeout(timer);
        this._timers.delete(key);
    }

    clear(): void {
        this._cache.clear();
        this._loads.clear();
        this._clearTimers();
    }

    dispose(): void {
        this._loads.clear();
        this._unlockSubscription?.dispose();
        this._clearTimers();
    }

    private _clearTimers(): void {
        for (const timer of this._timers.values()) {
            clearTimeout(timer);
        }
        this._timers.clear();
    }

    private async _load(filePath: string): Promise<void> {
        if (this._isDisposed()) { return; }
        const key = projectNodeKey(filePath);
        if (this._cache.has(key)) { return; }
        const existing = this._loads.get(key);
        if (existing) {
            await existing;
            return;
        }
        // Register the owner before bridge work starts, including a synchronous
        // bridge failure that must clear this pending entry rather than leak it.
        const load: Promise<void> = Promise.resolve().then(async () => {
            if (this._isDisposed()) { return; }
            try {
                const info = await this._bridge.call<{ isPasswordProtected: boolean; isSigned: boolean; isAccessLocked?: boolean }>(
                    'getProtectionInfo',
                    { path: filePath },
                );
                if (this._loads.get(key) !== load) { return; }
                this._cache.set(key, info);
                const node = this._getProjectNode(key);
                if (node) {
                    node.isPasswordProtected = info.isPasswordProtected;
                    node.isAccessLocked = info.isAccessLocked;
                    node.isSigned = info.isSigned;
                    this._onNodeUpdated(node);
                }
            } catch (err) {
                if (this._loads.get(key) !== load) { return; }
                // Badge is best-effort; log the probe failure without surfacing it.
                this._out?.appendLine(`[projectExplorer] Protection probe failed for "${fileNameForDisplay(filePath)}": ${err}`);
            } finally {
                if (this._loads.get(key) === load) {
                    this._loads.delete(key);
                }
            }
        });
        this._loads.set(key, load);
        await load;
    }
}

export function buildLoadErrorNode(filePath: string, moduleName: string | undefined, err: unknown): XlideNode {
    return {
        kind: 'loadError',
        label: uiT('ui.views.explorer.loadFailedClickToRetry'),
        filePath,
        moduleName,
        errorMessage: String(err),
    };
}

/**
 * The row a project with no code gets. It is NOT a load failure: a
 * workbook saved as .xlsm before the first macro is written carries no
 * VBA project at all, and XLIDE read it perfectly well. Offering "click
 * to retry" there sent people looking for a problem that was not there.
 */
export function buildEmptyNode(filePath: string, hasVbaProject: boolean): XlideNode {
    return {
        kind: 'empty',
        label: hasVbaProject ? uiT('ui.views.explorer.noModulesYet') : uiT('ui.views.explorer.noVbaInFileYet'),
        filePath,
        hasVbaProject,
    };
}

export function buildSubNodes(
    subs: readonly ModuleMemberEntry[],
    filePath: string,
    moduleName: string,
    moduleType: string | undefined,
    memberSort: XlideExplorerMemberSort,
): XlideNode[] {
    const seen = new Map<string, number>();
    const nodes: XlideNode[] = orderModuleMembers(subs, memberSort).map((s) => {
        const qualifiedKey = `${s.kind} ${s.name}`;
        const occurrence = seen.get(qualifiedKey) ?? 0;
        seen.set(qualifiedKey, occurrence + 1);
        return {
            kind: 'sub' as const,
            label: s.name,
            memberKind: s.kind,
            memberVisibility: s.visibility ?? defaultMemberVisibility(s.kind),
            filePath,
            moduleName,
            line: s.line,
            occurrence,
        };
    });
    // A VB6 form, UserControl, or PropertyPage opens in the designer too,
    // drawn from its own header (roadmap_vb6_support.md, Slice 5).
    const vb6Designer = isVb6ProjectPath(filePath)
        && (moduleType === 'usercontrol' || moduleType === 'propertypage');
    // An Access form or report is a design first: it has one whether or
    // not Access has ever opened its code window.
    const accessDesign = moduleType === 'accessform' || moduleType === 'accessreport';
    if (moduleType === 'userform' || vb6Designer || accessDesign) {
        // The designer sits FIRST under its form, above the handlers - the
        // xlide vbide arrangement: the design comes before the code that
        // answers it, and a fixed position means the row never moves as
        // procedures are added and renamed.
        nodes.unshift({ kind: 'designer', label: uiT('ui.views.explorer.designerLabel'), filePath, moduleName });
    }
    return nodes;
}

export async function discoverProjectFileUris(
    isDisposed: () => boolean,
    isCurrent: () => boolean,
): Promise<vscode.Uri[] | undefined> {
    let uris = await findMacroContainerFiles();
    if (isDisposed() || !isCurrent()) { return undefined; }
    if (typeof findPowerQueryXlsxFiles === 'function') {
        try {
            const pqXlsxUris = await findPowerQueryXlsxFiles();
            if (isDisposed() || !isCurrent()) { return undefined; }
            if (pqXlsxUris.length > 0) {
                const seen = new Set(uris.map((u) => projectNodeKey(u.fsPath)));
                uris = [
                    ...uris,
                    ...pqXlsxUris.filter((u) => !seen.has(projectNodeKey(u.fsPath))),
                ].sort((left, right) => left.fsPath.localeCompare(right.fsPath));
            }
        } catch {
            // Best-effort .xlsx Power Query discovery
        }
    }
    if (isDisposed() || !isCurrent()) { return undefined; }
    return uris;
}
