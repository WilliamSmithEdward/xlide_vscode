import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';
import * as vscode from 'vscode';
import * as path from 'path';
import { ProjectEngine } from './projectEngine';
import { moduleIdentityKey, projectIdentityKey } from './xlideFileSystem';
import {
    compareVbaModulesForTreeOrder,
    defaultMemberVisibility,
    memberIconFileName,
    memberRowDescription,
    memberRowTooltip,
    memberThemeIconName,
    moduleThemeIconName,
    moduleTypeLabel,
    orderModuleMembers,
    type MemberVisibility,
    type ModuleMemberEntry,
} from './moduleDisplay';
import { buildFolderTree, folderPathChain, type FolderTree, type FolderTreeFolder } from './folderTree';
import type { XlideExplorerMemberSort, XlideExplorerView } from './globalSettings';
import { canAddVbaProjectTo, containerAppNameForPath, containerContextValue, isVb6ProjectPath } from './macroContainerUi';
import { findMacroContainerFiles, findPowerQueryXlsxFiles } from './macroContainerDiscovery';
import {
    isPowerQueryExcelPath,
    type PowerQueryProjectListing,
    type PowerQuerySummary,
} from './vba/powerQuery/workbookPowerQuery';
import type { PowerQueryGroup } from './vba/powerQuery/dataMashup';
import {
    hasPendingAgentReview,
    isPqAgentReviewKey,
    pendingAgentReviewModules,
    pqAgentReviewKey,
    pqQueryNameFromReviewKey,
} from './xlideAgentDiff';
import type { GitChangeMarksSource } from './gitChangeMarks';
import {
    AGENT_REVIEW_COLOR_ID,
    moduleDecorationUri,
    projectDecorationUri,
} from './agentReviewDecorations';
import { startPerformanceTrace } from './performanceTrace';
import { osPlatform } from './util/osPlatform';
import { ShapeRows, type ShapeRowContext } from './shapeRows';
import type { ShapeInfo } from './vba/shapes';
import { onDidUnlockVbaProject } from './projectPasswordPrompt';

export type XlideNodeKind = 'project' | 'folder' | 'module' | 'designer' | 'sub' | 'loadError' | 'empty'
    // The shape rows, drawn by ShapeRows (shapeRows.ts): a Shapes or Slides
    // folder, a slide or story, a shape, and the row an empty one shows.
    | 'shapes' | 'surface' | 'shape' | 'noShapes'
    // Power Query rows under Excel workbooks (.xlsx with DataMashup, .xlsm, .xlsb, .xlam, .xltm).
    | 'pqFolder' | 'pqGroup' | 'pqQuery';

export type { XlideExplorerView } from './globalSettings';

const PROTECTION_PROBE_IDLE_DELAY_MS = 2000;

export interface XlideNode {
    kind: XlideNodeKind;
    label: string;
    /** Absolute path to the .xlsm file. */
    filePath: string;
    /** Module name (for 'module' and 'sub' nodes). */
    moduleName?: string;
    /** Module type: 'standard' | 'class' | 'document' | 'userform' | 'accessform' | 'accessreport', or a VB6-only kind. */
    moduleType?: string;
    /**
     * The module's own file, when the container's modules are files (a VB6
     * project): opening the node opens this file, not a virtual document.
     */
    moduleFilePath?: string;
    /** 1-based line number of the procedure, Const, Enum or Type (for 'sub' nodes). */
    line?: number;
    /** Member kind (`Sub`, `Function`, `Property Get`, `Const`, `Enum`, `Type`) for 'sub' nodes. */
    memberKind?: string;
    /** Effective member visibility (`Public`, `Friend`, `Private`) for 'sub' nodes. */
    memberVisibility?: MemberVisibility;
    /**
     * sub only: which of the module's rows with this label it is, from 0.
     * Two share a label only while a duplicate procedure is being edited.
     */
    occurrence?: number;
    /**
     * The module's `@Folder` annotation, normalized; absent puts the module at
     * the project's root. Read on 'module' nodes, and the whole dotted path on
     * a 'folder' node - which is the annotation that makes that folder.
     */
    folder?: string;
    /** folder only: modules in this folder and every folder under it. */
    moduleCount?: number;
    /** Workbook only: VBA project carries a password lock. */
    isPasswordProtected?: boolean;
    /** Protected file is still waiting for session authorization. */
    isAccessLocked?: boolean;
    /** loadError only: the failure message shown in the tooltip. */
    errorMessage?: string;
    /**
     * empty only: whether the file holds a VBA project with nothing in it, as
     * opposed to holding none at all. Both list no modules; only the first can
     * take a new one, so the row says which it is.
     */
    hasVbaProject?: boolean;
    /** Workbook only: VBA project carries a digital signature. */
    isSigned?: boolean;
    /** module only: what a document module stands for (worksheet, workbook, chart, document). */
    documentType?: string;
    /** module only: the sheet the module stands for, when the workbook lists it; the row is named for it. */
    sheetName?: string;
    /** document module only: false when the module holds nothing beyond its header, which files its sheet with the bare ones. */
    hasCode?: boolean;
    /**
     * shapes only: a module's Shapes folder, a sheet row's Shapes folder
     * (surface), a presentation's Slides, a workbook's Sheets, or the folder
     * of its sheets with no module and no shapes (bareSheets).
     */
    shapeFolder?: 'module' | 'surface' | 'slides' | 'sheets' | 'bareSheets';
    /** surface and shape only: the sheet, slide or Word story, as the shape tools name it. */
    surface?: string;
    /** shape only: the shape as the file lists it. */
    shape?: ShapeInfo;
    /** shape only: its name, after the names of the groups it is in. */
    shapePath?: string[];
    /** surface and the sheets folder: how many rows are under it. */
    itemCount?: number;
    /** Power Query group id (for 'pqGroup' nodes). */
    pqGroupId?: string;
    /** Power Query query name (for 'pqQuery' nodes). */
    pqQueryName?: string;
    /** Power Query summary metadata (for 'pqQuery' nodes). */
    pqSummary?: PowerQuerySummary;
    /** Power Query group metadata (for 'pqGroup' nodes). */
    pqGroup?: PowerQueryGroup;
}

export class ProjectExplorer implements vscode.TreeDataProvider<XlideNode>, vscode.Disposable {
    private _emitter = new vscode.EventEmitter<XlideNode | undefined | null | void>();
    readonly onDidChangeTreeData = this._emitter.event;
    private readonly _rowsReplaced = new vscode.EventEmitter<{ filePath: string; moduleName: string } | undefined>();
    /**
     * Rows were drawn again from scratch, so a selection or a reveal made on
     * the old ones may be gone: one module's rows below it, or (undefined)
     * the whole tree's.
     */
    readonly onDidReplaceRows = this._rowsReplaced.event;


    // Stable node references required by treeView.reveal()
    // Every cache below is keyed by identity, never by a raw path: one file
    // reaches these under more than one spelling (uri.fsPath vs a decoded
    // xlide-vba:// path), and keying raw meant the same workbook landed in
    // two entries.
    private _projectNodes = new Map<string, XlideNode>(); // key: projectNodeKey
    private _moduleNodes = new Map<string, XlideNode>(); // key: moduleNodeKey
    private _projectModuleKeys = new Map<string, Set<string>>();
    private _projectRenderVersions = new Map<string, number>();
    private _moduleRenderVersions = new Map<string, number>();
    private _projectFilesCache: XlideNode[] | undefined;
    private _projectFilesLoad: Promise<XlideNode[]> | undefined;
    // listModules cache: avoids repeated bridge round-trips while the tree is
    // expanded.  Cleared on refresh() so edits always re-fetch.
    private _modulesListCache = new Map<string, XlideNode[]>();
    private _modulesListLoads = new Map<string, Promise<ModuleListing[]>>();
    private _moduleListVersions = new Map<string, number>();
    // A module cannot be revealed until its sheet/folder parent rows exist.
    private _projectRenderLoads = new Map<string, Promise<XlideNode[]>>();
    // Bumped on every refresh(). An in-flight load captured before a refresh must
    // not write its now-stale result into the freshly-cleared cache (which would
    // leave a just-added module invisible until the next refresh).
    private _generation = 0;
    private _disposed = false;
    private _subsListCache = new Map<string, ModuleMemberEntry[]>();
    private _subsListLoads = new Map<string, Promise<ModuleMemberEntry[]>>();
    private _subListVersions = new Map<string, number>();
    // The drawn sub/designer rows of a module, kept so reveal() can name one.
    private _subNodes = new Map<string, { nodes: XlideNode[]; byLabel: Map<string, XlideNode> }>();
    // Protection-state cache: {isPasswordProtected, isSigned} per projectNodeKey.
    // Loaded lazily after tree expansion has gone idle; cleared on refresh().
    private _protectionCache = new Map<string, { isPasswordProtected: boolean; isSigned: boolean; isAccessLocked?: boolean }>();
    private _protectionLoads = new Map<string, Promise<void>>();
    private _protectionTimers = new Map<string, ReturnType<typeof setTimeout>>();
    // Accordion: only one module node is expanded at a time.
    private _activeModuleKey: string | undefined;
    private _activeProjectKey: string | undefined;
    // Folder layout. The tree is derived from the module list, so it is cached
    // beside it and thrown away by the same refresh().
    private _view: XlideExplorerView = 'tree';
    private _memberSort: XlideExplorerMemberSort = 'code';
    private _folderNodes = new Map<string, XlideNode>(); // key: folderNodeKey
    private _folderRenderVersions = new Map<string, number>();
    private _folderTrees = new Map<string, {
        tree: FolderTree<XlideNode>;
        foldersByPath: Map<string, FolderTreeFolder<XlideNode>>;
    }>();
    // Folders the editor's own module opened, and the ones the user opened or
    // shut by hand, which outrank it until the attention genuinely moves.
    private _openFolderKeys = new Set<string>();
    private _manualFolderStates = new Map<string, boolean>();
    // The folders VS Code shows open, by whatever hand: a reveal's, the
    // user's, the editor's. A fold has to reach every one of them, not only
    // the ones the two sets above remember, or a folder a reveal opened after
    // they let go of it keeps its state through every redraw.
    private _expandedFolderKeys = new Set<string>();
    private _activeFolderChain: string[] = [];
    // What an open editor says a module's @Folder annotation is, which outranks
    // the listing until that editor closes. Survives refresh() on purpose.
    private _editorFolders = new Map<string, string | undefined>();
    private _editorHasCode = new Map<string, boolean>();

    // The view drawing this tree, for the reveal a row click asks for.
    private _treeView: vscode.TreeView<XlideNode> | undefined;
    // While a probe runs: the rows whose children VS Code asked for.
    private _childrenProbe: string[] | undefined;
    // The shape rows under worksheet and document modules and presentations.
    private readonly _shapes: ShapeRows;
    private readonly _unlockSubscription: vscode.Disposable | undefined;

    constructor(
        private readonly _bridge: ProjectEngine,
        private readonly _out?: vscode.OutputChannel,
        private readonly _gitMarks?: GitChangeMarksSource,
        private readonly _assetRoot?: vscode.Uri,
    ) {
        this._shapes = new ShapeRows(_bridge, (node) => this._emitter.fire(node), _out);
        this._unlockSubscription = onDidUnlockVbaProject(filePath => {
            const key = projectNodeKey(filePath);
            this._protectionCache.delete(key);
            this._protectionLoads.delete(key); // Ignore an older in-flight locked probe.
            this._cancelProtectionTimer(filePath);
            if (this._projectNodes.has(key)) { void this._loadProtection(filePath); }
        });
    }

    dispose(): void {
        if (this._disposed) { return; }
        this._disposed = true;
        this._generation++;
        this._projectFilesLoad = undefined;
        this._modulesListLoads.clear();
        this._projectRenderLoads.clear();
        this._subsListLoads.clear();
        this._protectionLoads.clear();
        this._pqListingCache.clear();
        this._pqListingLoads.clear();
        this._pqFolderNodes.clear();
        this._pqGroupNodes.clear();
        this._openFolderKeys.clear();
        this._manualFolderStates.clear();
        this._expandedFolderKeys.clear();
        this._shapes.dispose();
        this._unlockSubscription?.dispose();
        this._clearProtectionTimers();
        this._emitter.dispose();
        this._rowsReplaced.dispose();
    }

    /** The layout the tree draws: the flat module list, or the folder layout. */
    get view(): XlideExplorerView {
        return this._view;
    }

    /**
     * Switch layouts. The two draw the same modules in different places, so the
     * whole tree is rebuilt; the folders the editor opened are kept, so
     * switching to the folder layout lands on the module being edited.
     */
    setView(view: XlideExplorerView): void {
        if (this._view === view) { return; }
        this._view = view;
        this.refresh();
    }

    /** The order a module's members are listed in (issue #1341). */
    get memberSort(): XlideExplorerMemberSort {
        return this._memberSort;
    }

    /** Switch the member order, rebuilding the tree as a layout switch does. */
    setMemberSort(sort: XlideExplorerMemberSort): void {
        if (this._memberSort === sort) { return; }
        this._memberSort = sort;
        this.refresh();
    }

    /**
     * Read everything again. The render ids are kept: VS Code keeps the state
     * of a row whose id it already holds and applies the item's own state only
     * to an id it has not seen. Resetting them to 0 handed rows ids VS Code
     * could still hold from before, in whatever state they had then, so a
     * project the editor had just moved into came back folded.
     */
    refresh(): void {
        this._generation++;
        this._projectNodes.clear();
        this._moduleNodes.clear();
        this._projectModuleKeys.clear();
        this._folderNodes.clear();
        this._folderTrees.clear();
        this._projectFilesCache = undefined;
        this._projectFilesLoad = undefined;
        this._modulesListCache.clear();
        this._invalidatePqCache();
        this._modulesListLoads.clear();
        this._moduleListVersions.clear();
        this._projectRenderLoads.clear();
        this._subsListCache.clear();
        this._subsListLoads.clear();
        this._subListVersions.clear();
        this._subNodes.clear();
        this._protectionCache.clear();
        this._protectionLoads.clear();
        this._clearProtectionTimers();
        this._shapes.clear();
        this._emitter.fire();
        this._rowsReplaced.fire(undefined);
    }

    /**
     * Targeted refresh for a single workbook's Power Query nodes: invalidates
     * only that workbook's PQ listing cache without wiping workspace-wide VBA
     * caches or re-crawling all `.xlsx` files.
     */
    refreshPowerQueries(filePath: string): void {
        const key = projectNodeKey(filePath);
        this._pqListingCache.delete(key);
        this._pqListingLoads.delete(key);
        this._pqFolderNodes.delete(key);
        this._projectRenderLoads.delete(key);
        const groupPrefix = `${key}::`;
        for (const groupKey of this._pqGroupNodes.keys()) {
            if (groupKey.startsWith(groupPrefix)) {
                this._pqGroupNodes.delete(groupKey);
            }
        }
        const projectNode = this._projectNodes.get(key);
        if (projectNode) {
            this._emitter.fire(projectNode);
        } else {
            this.refresh();
        }
    }

    /**
     * A file changed, by a shape edit or a save from outside: its shapes are
     * read again when next shown, and the shape rows someone opened are
     * redrawn. A workbook's Sheets folder is redrawn when its sheets or shape
     * parts changed, and after XLIDE's own shape edit (shapesChanged), since
     * a sheet with its first shape, or without its last, moves within it.
     * Nothing else in the tree moves.
     */
    refreshShapes(filePath: string, options: { shapesChanged?: boolean } = {}): void {
        this._projectRenderLoads.delete(projectNodeKey(filePath));
        this._shapes.refresh(filePath, options);
    }

    /** The surface and shape a shape row, surface row or Shapes folder stands for. */
    shapeContextOf(node: XlideNode): ShapeRowContext | undefined {
        return this._shapes.contextOf(node);
    }

    /**
     * The surface a Shapes folder or surface row adds a shape to, reading the
     * file when the folder has never been opened.
     */
    shapeSurfaceOf(node: XlideNode): Promise<ShapeRowContext | undefined> {
        return this._shapes.surfaceOf(node);
    }

    /**
     * Refresh just the children of a single module node (i.e. its sub list)
     * without collapsing the tree or clearing other caches. If the module node
     * isn't loaded yet, this is a no-op.
     */
    refreshModuleSubs(filePath: string, moduleName: string): void {
        const key = moduleNodeKey(filePath, moduleName);
        this._invalidateSubListing(key);
        const node = this._moduleNodes.get(key);
        if (node) {
            this._emitter.fire(node);
            this._rowsReplaced.fire({ filePath, moduleName });
        }
    }

    /**
     * Redraw the rows that show whether an agent edit awaits review: the
     * module, and in the folder layout every folder it sits under. The project
     * row needs no redraw; its decoration follows the pending set by itself.
     *
     * Rows are fired without a new render id, so a folder the user has open
     * stays open.
     */
    refreshAgentReviewMarks(filePath: string, moduleName: string): void {
        if (isPqAgentReviewKey(moduleName)) {
            this.refreshPowerQueries(filePath);
            return;
        }
        const module = this.getModuleNode(filePath, moduleName);
        this.refreshModuleSubs(module?.filePath ?? filePath, module?.moduleName ?? moduleName);
        if (this._view !== 'folders' || !module?.folder) {
            return;
        }
        for (const step of folderPathChain(module.folder)) {
            const folder = this._folderNodes.get(folderNodeKey(module.filePath, step));
            if (folder) {
                this._emitter.fire(folder);
            }
        }
    }

    /**
     * Redraw every row of a project that carries a git mark: the modules,
     * whose `M`/`A` badges follow the marks, and the project row's count.
     * Fired without a new render id, so nothing the user has open closes.
     */
    refreshGitMarks(filePath: string): void {
        const project = projectIdentityKey(filePath);
        for (const key of this._projectModuleKeys.get(project) ?? []) {
            const node = this._moduleNodes.get(key);
            if (node) { this._emitter.fire(node); }
        }
        const projectNode = this._projectNodes.get(project);
        if (projectNode) {
            this._emitter.fire(projectNode);
        }
    }

    /** Whether any module under this folder, at any depth, awaits review. */
    private _folderHasPendingAgentReview(folder: XlideNode): boolean {
        const pending = pendingAgentReviewModules(folder.filePath);
        if (pending.length === 0) {
            return false;
        }
        const wanted = folderNodeKey(folder.filePath, folder.folder ?? '');
        // Pending identities and tree rows use the same normalized project/module
        // keys. Inspect only pending modules rather than every loaded project row.
        for (const moduleName of pending) {
            const module = this.getModuleNode(folder.filePath, moduleName);
            if (module?.folder && folderPathChain(module.folder)
                .some((step) => folderNodeKey(module.filePath, step) === wanted)) {
                return true;
            }
        }
        return false;
    }

    private readonly _pqListingCache = new Map<string, PowerQueryProjectListing | null>();
    private readonly _pqListingLoads = new Map<string, Promise<PowerQueryProjectListing | undefined>>();
    private readonly _pqFolderNodes = new Map<string, XlideNode>();
    private readonly _pqGroupNodes = new Map<string, XlideNode>();

    private _invalidatePqCache(filePath?: string): void {
        if (filePath) {
            const key = projectNodeKey(filePath);
            this._pqListingCache.delete(key);
            this._pqListingLoads.delete(key);
            return;
        }
        this._pqListingCache.clear();
        this._pqListingLoads.clear();
        this._pqFolderNodes.clear();
        this._pqGroupNodes.clear();
    }

    private async _getPowerQueryListing(filePath: string): Promise<PowerQueryProjectListing | undefined> {
        if (!isPowerQueryExcelPath(filePath)) {
            return undefined;
        }
        const key = projectNodeKey(filePath);
        const cached = this._pqListingCache.get(key);
        if (cached !== undefined) {
            return cached ?? undefined;
        }
        const inFlight = this._pqListingLoads.get(key);
        if (inFlight) {
            return inFlight;
        }
        const generation = this._generation;
        const load = this._bridge.call<PowerQueryProjectListing>('listPowerQueries', { path: filePath })
            .then((listing) => {
                if (this._disposed || this._generation !== generation) {
                    return undefined;
                }
                if (listing && Array.isArray(listing.queries) && (listing.hasDataMashup || listing.queries.length > 0)) {
                    this._pqListingCache.set(key, listing);
                    return listing;
                }
                this._pqListingCache.set(key, null);
                return undefined;
            })
            .catch(() => undefined)
            .finally(() => {
                if (this._pqListingLoads.get(key) === load) {
                    this._pqListingLoads.delete(key);
                }
            });
        this._pqListingLoads.set(key, load);
        return load;
    }

    /** Required by treeView.reveal() - walks xlsm -> (folder) -> module -> sub. */
    getParent(node: XlideNode): XlideNode | undefined {
        if (node.kind === 'pqFolder') {
            return this._projectNodes.get(projectNodeKey(node.filePath));
        }
        if (node.kind === 'pqGroup') {
            const parentGroupId = node.pqGroup?.parentId;
            if (parentGroupId && parentGroupId !== node.pqGroupId) {
                const parentGroup = this._pqGroupNodes.get(`${projectNodeKey(node.filePath)}::${parentGroupId}`);
                if (parentGroup) { return parentGroup; }
            }
            return this._pqFolderNodes.get(projectNodeKey(node.filePath));
        }
        if (node.kind === 'pqQuery') {
            const gid = node.pqSummary?.groupId;
            if (gid) {
                const groupNode = this._pqGroupNodes.get(`${projectNodeKey(node.filePath)}::${gid}`);
                if (groupNode) { return groupNode; }
            }
            return this._pqFolderNodes.get(projectNodeKey(node.filePath));
        }
        if (node.kind === 'folder') {
            const parent = parentFolderPath(node.folder ?? '');
            return parent
                ? this._folderNodes.get(folderNodeKey(node.filePath, parent))
                : this._projectNodes.get(projectNodeKey(node.filePath));
        }
        if (node.kind === 'module') {
            // A sheet's module sits under the workbook's Sheets folder,
            // whatever layout the other modules are in.
            const sheets = this._shapes.parentOf(node);
            if (sheets) {
                return sheets;
            }
            if (this._view === 'folders' && node.folder) {
                return this._folderNodes.get(folderNodeKey(node.filePath, node.folder));
            }
            return this._projectNodes.get(projectNodeKey(node.filePath));
        }
        if (node.kind === 'sub' || node.kind === 'designer') {
            return this._moduleNodes.get(moduleNodeKey(node.filePath, node.moduleName ?? ''));
        }
        if (node.kind === 'loadError' || node.kind === 'empty') {
            return node.moduleName
                ? this._moduleNodes.get(moduleNodeKey(node.filePath, node.moduleName))
                : this._projectNodes.get(projectNodeKey(node.filePath));
        }
        if (isShapeRow(node)) {
            return this._shapes.parentOf(node);
        }
        return undefined;
    }

    /**
     * Retry a failed project/module listing from its in-tree "click to retry"
     * placeholder. A transient failure (e.g. Excel briefly holding an exclusive
     * lock on the file during open/save) must never permanently brick the node:
     * VS Code caches resolved children until the node is re-fired, so without
     * this the tree would stay broken until a full refresh or window reload.
     */
    retryLoad(node: XlideNode): void {
        if (node.kind !== 'loadError') {
            return;
        }
        if (node.moduleName) {
            this.refreshModuleSubs(node.filePath, node.moduleName);
            return;
        }
        this._invalidateModuleListing(node.filePath);
        const project = this._projectNodes.get(projectNodeKey(node.filePath));
        if (project) {
            this._emitter.fire(project);
        } else {
            this._emitter.fire();
        }
    }

    private _loadErrorNode(filePath: string, moduleName: string | undefined, err: unknown): XlideNode {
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
    private _emptyNode(filePath: string, hasVbaProject: boolean): XlideNode {
        return {
            kind: 'empty',
            label: hasVbaProject ? uiT('ui.views.explorer.noModulesYet') : uiT('ui.views.explorer.noVbaInFileYet'),
            filePath,
            hasVbaProject,
        };
    }

    /**
     * Whether the tree lists the file as a project, from the listing it draws.
     * That listing is kept until the next refresh, so asking is cheap.
     */
    async listsProject(filePath: string): Promise<boolean> {
        const key = projectNodeKey(filePath);
        return (await this._getProjectFiles()).some((node) => projectNodeKey(node.filePath) === key);
    }

    /** Returns the cached module node, if the tree has loaded it. */
    getModuleNode(filePath: string, moduleName: string): XlideNode | undefined {
        return this._moduleNodes.get(moduleNodeKey(filePath, moduleName));
    }

    /**
     * A module's row, loading what the tree has not drawn yet to reach it:
     * the list of projects, and the project's modules and, in the folder
     * layout, its folders. reveal() can only walk up through rows that exist,
     * and a project nobody expanded has none. Undefined when no project in
     * the workspace holds the module.
     */
    async resolveModuleNode(filePath: string, moduleName: string): Promise<XlideNode | undefined> {
        if (this._disposed) { return undefined; }
        const projectKey = projectNodeKey(filePath);
        const pending = this._projectRenderLoads.get(projectKey);
        if (pending) {
            await pending;
            if (this._disposed || !this._modulesListCache.has(projectKey)) { return undefined; }
        }
        const cached = this.getModuleNode(filePath, moduleName);
        if (cached && this._modulesListCache.has(projectKey)
            && (this._view !== 'folders' || this._folderTrees.has(projectKey))) {
            return this._resolveModuleParent(filePath, moduleName);
        }
        const project = (await this._getProjectFiles())
            .find((node) => projectNodeKey(node.filePath) === projectNodeKey(filePath));
        if (!project) {
            return undefined;
        }
        await this._getChildren(project);
        return this._disposed || !this._modulesListCache.has(projectKey)
            ? undefined : this._resolveModuleParent(filePath, moduleName);
    }

    private async _resolveModuleParent(filePath: string, moduleName: string): Promise<XlideNode | undefined> {
        const module = this.getModuleNode(filePath, moduleName);
        const parent = module && this._shapes.parentOf(module);
        const sheets = parent?.shapeFolder === 'bareSheets' ? this._shapes.parentOf(parent) : parent;
        // Sheet modules can move into or out of the bare-sheets folder as code
        // changes. Classify before reveal walks the path; ordinary modules need no shapes read.
        if (module && (module.hasCode === false || parent?.shapeFolder === 'bareSheets') && sheets?.shapeFolder === 'sheets'
            && !this._shapes.moduleParentReady(module)) {
            await this._getChildren(sheets);
        }
        return this._disposed || !this._modulesListCache.has(projectNodeKey(filePath))
            ? undefined : this.getModuleNode(filePath, moduleName);
    }

    /** A procedure's row, listing the module's procedures if the tree has not. */
    async resolveProcedureNode(filePath: string, moduleName: string, label: string): Promise<XlideNode | undefined> {
        const module = await this.resolveModuleNode(filePath, moduleName);
        if (this._disposed || !module) {
            return undefined;
        }
        if (!this._subNodes.has(moduleNodeKey(filePath, moduleName))) {
            await this._getChildren(module);
        }
        return this._disposed ? undefined : this.getProcedureNode(filePath, moduleName, label);
    }

    /**
     * A row's identity: the same for every node object that draws it, and
     * unlike its TreeItem id, the same across the re-renders that fold it.
     */
    rowIdentity(node: XlideNode): string {
        switch (node.kind) {
            case 'project':
                return `project::${projectNodeKey(node.filePath)}`;
            case 'folder':
                return `folder::${folderNodeKey(node.filePath, node.folder ?? '')}`;
            case 'module':
                return `module::${moduleNodeKey(node.filePath, node.moduleName ?? '')}`;
            case 'shapes':
            case 'surface':
            case 'shape':
            case 'noShapes':
                // Its tree item id, which names the file, the surface and the
                // shape's place among groups.
                return `${node.kind}::${this._shapes.treeItem(node).id}`;
            case 'sub': {
                const memberKey = node.memberKind ? `${node.memberKind} ${node.label}` : node.label;
                return `sub::${moduleNodeKey(node.filePath, node.moduleName ?? '')}::${memberKey}`;
            }
            default:
                return `${node.kind}::${moduleNodeKey(node.filePath, node.moduleName ?? '')}::${node.label}`;
        }
    }

    /**
     * The row for one procedure, named the way the tree labels it ("Sub Post",
     * "Property Get Name"). Undefined until the module's procedures have been
     * listed, and while an unsaved rename has the editor and the container
     * calling the same procedure different things.
     */
    getProcedureNode(filePath: string, moduleName: string, label: string): XlideNode | undefined {
        return this._subNodes.get(moduleNodeKey(filePath, moduleName))?.byLabel.get(label.toLowerCase());
    }

    /**
     * Sibling row `offset` places below `node` in its module's rendered member
     * list, so cursor follow can scroll a few context rows into view instead of
     * pinning the active procedure to the very bottom pixel of the tree pane.
     */
    getProcedureLookahead(
        filePath: string,
        moduleName: string,
        node: XlideNode,
        offset = 8,
    ): XlideNode | undefined {
        const nodes = this._subNodes.get(moduleNodeKey(filePath, moduleName))?.nodes;
        if (!nodes || nodes.length === 0) {
            return undefined;
        }
        const index = nodes.indexOf(node);
        if (index < 0 || index + 1 >= nodes.length) {
            return undefined;
        }
        const candidate = nodes[Math.min(nodes.length - 1, index + offset)];
        return candidate !== node ? candidate : undefined;
    }

    /** The view that draws this tree; set once, right after it is created. */
    get selectedNode(): XlideNode | undefined { return this._treeView?.selection[0]; }

    attachTreeView(treeView: vscode.TreeView<XlideNode>): void {
        this._treeView = treeView;
    }

    /**
     * For tests and development only: puts the keyboard focus on a drawn row,
     * named as probeViewState names it, without selecting it, so `list.collapse`
     * folds that row as a click on its twistie does.
     */
    async focusRowForTest(description: string): Promise<boolean> {
        const node = [...this._projectNodes.values(), ...this._folderNodes.values(), ...this._moduleNodes.values()]
            .find((candidate) => describeNode(candidate) === description);
        if (!node || !this._treeView) { return false; }
        await this._treeView.reveal(node, { select: false, focus: true, expand: false });
        return true;
    }

    /**
     * For tests and development only: what the view shows. VS Code has no
     * call that says which rows are expanded, but a full redraw re-reads the
     * children of the expanded rows and no others, so this redraws and notes
     * whose children are asked for, until the asking stops.
     */
    async probeViewState(): Promise<{ expanded: string[]; selected: string[]; activeModule: string | undefined }> {
        const asked: string[] = [];
        this._childrenProbe = asked;
        this._emitter.fire();
        try {
            let seen = -1;
            for (let quiet = 0; quiet < 4;) {
                await new Promise((resolve) => setTimeout(resolve, 100));
                quiet = asked.length === seen ? quiet + 1 : 0;
                seen = asked.length;
            }
        } finally {
            this._childrenProbe = undefined;
        }
        const active = this._activeModuleKey === undefined ? undefined : this._moduleNodes.get(this._activeModuleKey);
        return {
            expanded: [...new Set(asked)].sort(),
            selected: (this._treeView?.selection ?? []).map(describeNode),
            activeModule: active ? describeNode(active) : undefined,
        };
    }

    /**
     * A module row was clicked: it becomes the module the tree keeps open, and
     * opens if it was folded. Following the editor does this for any other
     * module, but a click on the module already in front changes no editor,
     * so a row folded by hand stayed folded.
     */
    async expandModuleRow(node: XlideNode): Promise<void> {
        if (node.kind !== 'module' || !node.moduleName || !this._treeView) {
            return;
        }
        this.setActiveModule(node.filePath, node.moduleName);
        try {
            await this._treeView.reveal(node, { select: true, focus: false, expand: true });
        } catch {
            // The row went with a refresh; the next render draws it open.
        }
    }

    /**
     * Accordion-expand the given module and collapse all sibling module nodes
     * under the same project. Safe to call before the tree has loaded.
     */
    setActiveModule(filePath: string, moduleName: string): void {
        const key = moduleNodeKey(filePath, moduleName);
        if (this._activeModuleKey === key) { return; }
        const previousKey = this._activeModuleKey;
        const previousProjectKey = this._activeProjectKey;
        const nextProjectKey = projectNodeKey(filePath);
        this._activeModuleKey = key;
        this._activeProjectKey = nextProjectKey;
        this._refreshModuleExpansion(previousKey);
        this._refreshModuleExpansion(key);
        let refreshFromRoot = this._followFoldersTo(filePath, moduleName);
        if (previousProjectKey !== nextProjectKey) {
            this._refreshNonActiveProjectExpansions(nextProjectKey);
            // Only when actually switching away from a previously-active project
            // (not the first activation, which has nothing to collapse): bump the
            // now-active project's render id so it re-renders Expanded, then
            // refresh from the root so VS Code rebuilds the project list and
            // actually applies the new collapsed/expanded states. Firing the
            // individual project nodes above only refreshes them in place, which
            // does not reliably collapse an already-expanded project.
            if (previousProjectKey !== undefined) {
                this._projectRenderVersions.set(
                    nextProjectKey,
                    (this._projectRenderVersions.get(nextProjectKey) ?? 0) + 1,
                );
                refreshFromRoot = true;
            }
        }
        if (refreshFromRoot) {
            this._emitter.fire();
        }
    }

    /**
     * Folds a module unless it is the one the accordion keeps open. A reveal
     * still under way when the editor left the module opens it after the
     * accordion has moved on, and nothing else would fold it again.
     */
    foldModuleUnlessActive(filePath: string, moduleName: string): void {
        const key = moduleNodeKey(filePath, moduleName);
        if (key !== this._activeModuleKey) {
            this._refreshModuleExpansion(key, true);
        }
    }

    /** Collapse a module whose last editor tab closed, without folding its project. */
    clearActiveModule(filePath: string, moduleName: string): void {
        const key = moduleNodeKey(filePath, moduleName);
        if (this._activeModuleKey !== key) { return; }
        this._activeModuleKey = undefined;
        // An in-place refresh can retain the expanded row even with a new
        // render id. Re-read its parent's children so VS Code replaces the
        // row and applies Collapsed, without waiting for a full redraw.
        this._refreshModuleExpansion(key, true);
        this.collapseAllFolders();
    }

    /**
     * Open the folders on the way to the module being edited and fold the
     * project's others. A folder the user opened or shut by hand outranks this
     * until the attention genuinely moves, which is what a changed chain means:
     * moving between two modules of one folder leaves the tree alone.
     *
     * Returns whether the tree has to be rebuilt from the root, which is what
     * makes an already-expanded folder actually collapse.
     */
    private _followFoldersTo(filePath: string, moduleName: string): boolean {
        const module = this._moduleNodes.get(moduleNodeKey(filePath, moduleName));
        if (!module) {
            // The tree has not loaded this module, so its folder is unknown and
            // guessing "no folder" would fold the tree the editor is inside.
            return false;
        }
        const chain = folderPathChain(module.folder).map((step) => folderNodeKey(filePath, step));
        if (sameOrder(chain, this._activeFolderChain)) {
            return false;
        }
        const touched = new Set([
            ...this._openFolderKeys,
            ...this._manualFolderStates.keys(),
            ...this._expandedFolderKeys,
            ...chain,
        ]);
        this._activeFolderChain = chain;
        this._openFolderKeys = new Set(chain);
        this._expandedFolderKeys.clear();
        for (const key of chain) {
            this._expandedFolderKeys.add(key);
        }
        this._manualFolderStates.clear();
        return this._bumpFolderVersions(touched);
    }

    /** Whether a folder node renders expanded, by hand or by the editor. */
    private _folderIsOpen(node: XlideNode): boolean {
        const key = folderNodeKey(node.filePath, node.folder ?? '');
        return this._manualFolderStates.get(key) ?? this._openFolderKeys.has(key);
    }

    /** Returns the cached folder node, if the tree has drawn it. */
    getFolderNode(filePath: string, folder: string): XlideNode | undefined {
        return this._folderNodes.get(folderNodeKey(filePath, folder));
    }

    /**
     * Record a folder the user opened or shut themselves. It holds that state
     * until the editor moves to a module in a different folder.
     */
    notifyFolderExpansion(node: XlideNode, expanded: boolean): void {
        if (node.kind !== 'folder') { return; }
        this._manualFolderStates.set(folderNodeKey(node.filePath, node.folder ?? ''), expanded);
    }

    /**
     * What VS Code reports for a folder row, whoever opened or shut it. A
     * reveal under way when the tree let go of its folders (a tab switch
     * leaves no editor active for a moment, which folds everything) opens
     * them again in the view alone; noted here, the next move folds them.
     */
    noteFolderExpanded(node: XlideNode, expanded: boolean): void {
        if (node.kind !== 'folder') { return; }
        const key = folderNodeKey(node.filePath, node.folder ?? '');
        if (expanded) {
            this._expandedFolderKeys.add(key);
        } else {
            this._expandedFolderKeys.delete(key);
        }
    }

    /**
     * Fold every folder, in every project. The last editor closing leaves no
     * module for the tree to follow, so it goes back to its resting shape.
     */
    collapseAllFolders(): void {
        if (this._openFolderKeys.size === 0 && this._manualFolderStates.size === 0 && this._expandedFolderKeys.size === 0) { return; }
        const touched = new Set([...this._openFolderKeys, ...this._manualFolderStates.keys(), ...this._expandedFolderKeys]);
        this._activeFolderChain = [];
        this._openFolderKeys.clear();
        this._manualFolderStates.clear();
        this._expandedFolderKeys.clear();
        if (this._bumpFolderVersions(touched)) {
            this._emitter.fire();
        }
    }

    /** New render ids for the folders whose expansion changed. */
    private _bumpFolderVersions(keys: Iterable<string>): boolean {
        let any = false;
        for (const key of keys) {
            this._folderRenderVersions.set(key, (this._folderRenderVersions.get(key) ?? 0) + 1);
            any = true;
        }
        return any;
    }

    /**
     * Clears the forced-expand state for a project the user manually collapsed,
     * so a later refresh does not re-stamp it Expanded and spring it back open.
     */
    notifyProjectCollapsed(filePath: string): void {
        if (this._activeProjectKey === projectNodeKey(filePath)) {
            this._activeProjectKey = undefined;
        }
    }

    /**
     * Eagerly loads and caches the root xlsm nodes without waiting for the tree
     * to expand them. Returns the first node (if any) so callers can auto-reveal.
     */
    async warmProjectCache(): Promise<XlideNode | undefined> {
        const nodes = await this._getProjectFiles();
        return nodes[0];
    }

    getTreeItem(node: XlideNode): vscode.TreeItem {
        if (isShapeRow(node)) {
            return this._shapes.treeItem(node);
        }
        const isActiveModule =
            node.kind === 'module' &&
            moduleNodeKey(node.filePath, node.moduleName ?? '') === this._activeModuleKey;
        const isActiveProject =
            node.kind === 'project' &&
            projectNodeKey(node.filePath) === this._activeProjectKey;
        const isOpenFolder = node.kind === 'folder' && this._folderIsOpen(node);
        const item = new vscode.TreeItem(
            node.label,
            node.kind === 'sub' || node.kind === 'designer'
                || node.kind === 'loadError' || node.kind === 'empty'
                || node.kind === 'pqQuery'
                || (node.kind === 'pqGroup' && (node.itemCount ?? 0) === 0)
                ? vscode.TreeItemCollapsibleState.None
                : isActiveModule || isActiveProject || isOpenFolder
                    ? vscode.TreeItemCollapsibleState.Expanded
                    : vscode.TreeItemCollapsibleState.Collapsed,
        );

        if (node.kind === 'module') {
            const key = moduleNodeKey(node.filePath, node.moduleName ?? '');
            const version = this._moduleRenderVersions.get(key) ?? 0;
            item.id = `m::${key}::${version}`;
        } else if (node.kind === 'sub') {
            // Not the line, which every edit above the procedure moves: a new
            // id is a new row to VS Code, and the selection on the old one,
            // the caret's procedure, went with it on each save.
            const memberKey = node.memberKind ? `${node.memberKind} ${node.label}` : node.label;
            item.id = `s::${moduleNodeKey(node.filePath, node.moduleName ?? '')}::${memberKey}::${node.occurrence ?? 0}`;
        } else if (node.kind === 'designer') {
            item.id = `d::${moduleNodeKey(node.filePath, node.moduleName ?? '')}`;
        } else if (node.kind === 'project') {
            const key = projectNodeKey(node.filePath);
            const version = this._projectRenderVersions.get(key) ?? 0;
            item.id = `w::${key}::${version}`;
        } else if (node.kind === 'folder') {
            const key = folderNodeKey(node.filePath, node.folder ?? '');
            const version = this._folderRenderVersions.get(key) ?? 0;
            item.id = `f::${key}::${version}`;
        } else if (node.kind === 'pqFolder') {
            item.id = `pqf::${projectNodeKey(node.filePath)}`;
        } else if (node.kind === 'pqGroup') {
            item.id = `pqg::${projectNodeKey(node.filePath)}::${node.pqGroupId ?? node.label}`;
        } else if (node.kind === 'pqQuery') {
            item.id = `pqq::${projectNodeKey(node.filePath)}::${(node.pqQueryName ?? node.label).toLowerCase()}`;
        }

        switch (node.kind) {
            case 'project': {
                // A VB6 project is a manifest over files, and its icon says so.
                item.iconPath = new vscode.ThemeIcon(isVb6ProjectPath(node.filePath) ? 'project' : 'file-code');
                item.tooltip = node.filePath;
                if (!isVb6ProjectPath(node.filePath) && !/\.xlsx$/i.test(node.filePath)) {
                    this._scheduleProtectionLoad(node.filePath);
                }
                // Always carried, so the row can light up the moment an agent
                // edit lands in it without redrawing a tree the user has open.
                item.resourceUri = projectDecorationUri(node.filePath);
                const projectFolder = vscode.workspace.getWorkspaceFolder?.(vscode.Uri.file(node.filePath))
                    ?? vscode.workspace.workspaceFolders?.[0];
                item.description = path.relative(
                    projectFolder?.uri.fsPath ?? '',
                    path.dirname(node.filePath),
                ) || '';
                item.contextValue = containerContextValue(node.filePath);
                // Append protection/signature badges once known.
                const badges: string[] = [];
                const accessLocked = node.isAccessLocked !== false;
                if (node.isPasswordProtected) {
                    const state = accessLocked ? 'locked' : 'unlocked';
                    if (this._assetRoot) {
                        item.iconPath = {
                            light: vscode.Uri.joinPath(this._assetRoot, 'assets', 'icons', 'light', `file-code-${state}.svg`),
                            dark: vscode.Uri.joinPath(this._assetRoot, 'assets', 'icons', 'dark', `file-code-${state}.svg`),
                        };
                    }
                    badges.push(accessLocked ? uiT('ui.views.explorer.badgeLocked') : uiT('ui.views.explorer.badgeUnlockedSession'));
                }
                if (node.isSigned) { badges.push(uiT('ui.views.explorer.badgeSigned')); }
                if (badges.length > 0) {
                    const tag = `[${badges.join(', ')}]`;
                    item.description = item.description ? `${item.description}  ${tag}` : tag;
                    const tip = new vscode.MarkdownString();
                    if (typeof tip.appendText === 'function') {
                        tip.appendText(node.filePath);
                    } else {
                        tip.appendMarkdown(node.filePath);
                    }
                    if (node.isPasswordProtected) {
                        tip.appendMarkdown(
                            accessLocked
                                ? `\n\n$(lock) ${uiT('ui.views.explorer.tooltipProjectLocked')}`
                                : `\n\n$(unlock) ${uiT('ui.views.explorer.tooltipProjectUnlockedSession')}`,
                        );
                    }
                    if (node.isSigned) {
                        tip.appendMarkdown(`\n\n$(shield) ${uiT('ui.views.explorer.tooltipProjectSigned')}`);
                    }
                    tip.supportThemeIcons = true;
                    item.tooltip = tip;
                }
                break;
            }

            case 'folder': {
                item.contextValue = 'folder';
                // The annotation that makes the folder, so a nested one reads
                // as the whole path rather than just its last segment.
                item.tooltip = `@Folder("${node.folder}")`;
                const count = node.moduleCount === 1
                    ? uiT('ui.views.explorer.oneModule')
                    : uiT('ui.views.explorer.manyModules', { count: node.moduleCount });
                // A folder row gets no decoration URI: the `folder` theme icon
                // switches to the file-icon theme once a row has one. The
                // pending mark goes on the icon and the description instead.
                if (this._folderHasPendingAgentReview(node)) {
                    item.iconPath = new vscode.ThemeIcon('folder', new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID));
                    item.description = uiT('ui.views.explorer.withAgentEdit', { text: count });
                } else {
                    item.iconPath = new vscode.ThemeIcon('folder');
                    item.description = count;
                }
                break;
            }

            case 'module': {
                const typeDesc = node.moduleType !== undefined ? moduleTypeLabel(node.moduleType) : undefined;
                item.iconPath = new vscode.ThemeIcon(moduleThemeIconName(node.moduleType));
                item.description = typeDesc;
                item.contextValue = `module-${node.moduleType ?? 'standard'}`;
                if (hasPendingAgentReview(node.filePath, node.moduleName ?? '')) {
                    // An agent wrote this module and nobody has kept or
                    // reverted it yet. The decoration colours the name and
                    // badges it; the tinted icon and the description say the
                    // same thing to a theme that ignores decoration colours.
                    item.description = uiT('ui.views.explorer.withAgentEdit', { text: String(typeDesc) });
                    item.contextValue += '-agent-pending';
                    item.iconPath = new vscode.ThemeIcon(
                        moduleThemeIconName(node.moduleType),
                        new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID),
                    );
                    item.resourceUri = moduleDecorationUri(node.filePath, node.moduleName ?? '');
                    // Set, because a row with a resourceUri and no tooltip
                    // shows the URI on hover.
                    item.tooltip = uiT('ui.views.explorer.moduleAgentEditedTooltip', { label: node.label });
                } else {
                    // Changed since the last commit: the decoration badges the
                    // row `M` or `A` in the Explorer's colours. Asking for the
                    // marks is what schedules them the first time.
                    const change = this._gitMarks?.marksFor(node.filePath)
                        ?.byModule.get((node.moduleName ?? '').toLowerCase());
                    if (change) {
                        item.resourceUri = moduleDecorationUri(node.filePath, node.moduleName ?? '');
                        item.tooltip = change === 'modified'
                            ? uiT('ui.views.explorer.moduleGitModifiedTooltip', { label: node.label })
                            : uiT('ui.views.explorer.moduleGitAddedTooltip', { label: node.label });
                    }
                }
                item.command = {
                    command: 'xlide.openModule',
                    title: uiT('ui.views.explorer.openModuleTitle'),
                    arguments: [node],
                };
                break;
            }

            case 'designer':
                // The vbide's arrangement: the design face announces itself as
                // the form's first child, above the handlers.
                item.iconPath = new vscode.ThemeIcon('symbol-color');
                item.contextValue = 'designer';
                item.tooltip = uiT('ui.views.explorer.openDesignerTooltip', { moduleName: node.moduleName ?? '' });
                item.command = {
                    command: 'xlide.previewForm',
                    title: uiT('ui.views.explorer.openDesignerTitle'),
                    arguments: [node],
                };
                break;

            case 'sub': {
                // Distinct icons per kind (Sub, Function, Property, Const, Enum, Type)
                // and visibility (Public, Friend, Private), keeping names vertically
                // left-aligned (issues #1341, #1791, #1795).
                const kindOrLabel = node.memberKind ?? node.label;
                if (this._assetRoot) {
                    const iconFile = memberIconFileName(kindOrLabel, node.memberVisibility);
                    item.iconPath = {
                        light: vscode.Uri.joinPath(this._assetRoot, 'assets', 'icons', 'light', iconFile),
                        dark: vscode.Uri.joinPath(this._assetRoot, 'assets', 'icons', 'dark', iconFile),
                    };
                } else {
                    item.iconPath = new vscode.ThemeIcon(memberThemeIconName(kindOrLabel));
                }
                const desc = memberRowDescription(node.memberKind);
                if (desc) {
                    item.description = desc;
                }
                item.tooltip = memberRowTooltip(node.label, node.memberKind, node.memberVisibility, node.line);
                item.contextValue = 'sub';
                item.command = {
                    command: 'xlide.openModule',
                    title: uiT('ui.views.explorer.goToProcedureTitle'),
                    arguments: [node],
                };
                break;
            }

            case 'pqFolder': {
                const pqPending = pendingAgentReviewModules(node.filePath).some(isPqAgentReviewKey);
                item.iconPath = pqPending
                    ? new vscode.ThemeIcon('database', new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID))
                    : new vscode.ThemeIcon('database');
                item.contextValue = 'pqFolder';
                const count = node.itemCount ?? 0;
                const countLabel = count === 1
                    ? uiT('ui.views.explorer.oneQuery')
                    : uiT('ui.views.explorer.manyQueries', { count });
                item.description = pqPending ? uiT('ui.views.explorer.withAgentEdit', { text: countLabel }) : countLabel;
                item.tooltip = uiT('ui.views.explorer.powerQueriesInFileTooltip', { fileName: path.basename(node.filePath) });
                break;
            }

            case 'pqGroup': {
                const pendingPqNames = new Set(
                    pendingAgentReviewModules(node.filePath)
                        .filter(isPqAgentReviewKey)
                        .map((k) => pqQueryNameFromReviewKey(k).toLowerCase()),
                );
                const cachedListing = this._pqListingCache.get(projectNodeKey(node.filePath));
                const groupId = node.pqGroup?.id ?? node.pqGroupId;
                const groupHasPending = pendingPqNames.size > 0 && Boolean(groupId) && Boolean(
                    cachedListing?.queries.some(
                        (q) => q.groupId === groupId && pendingPqNames.has(q.name.toLowerCase()),
                    ),
                );
                item.iconPath = groupHasPending
                    ? new vscode.ThemeIcon('folder', new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID))
                    : new vscode.ThemeIcon('folder');
                item.contextValue = 'pqGroup';
                const count = node.itemCount ?? 0;
                const countLabel = count === 1
                    ? uiT('ui.views.explorer.oneQuery')
                    : uiT('ui.views.explorer.manyQueries', { count });
                item.description = groupHasPending ? uiT('ui.views.explorer.withAgentEdit', { text: countLabel }) : countLabel;
                item.tooltip = node.pqGroup?.description
                    ? uiT('ui.views.explorer.pqGroupWithDescTooltip', { label: node.label, description: node.pqGroup.description })
                    : uiT('ui.views.explorer.pqGroupTooltip', { label: node.label });
                break;
            }

            case 'pqQuery': {
                const s = node.pqSummary;
                const pqIconName = s?.isFunction ? 'symbol-function' : s?.isParameter ? 'symbol-constant' : 'table';
                const pqReviewKey = pqAgentReviewKey(node.pqQueryName ?? node.label);
                const hasPending = hasPendingAgentReview(node.filePath, pqReviewKey);
                item.iconPath = hasPending
                    ? new vscode.ThemeIcon(pqIconName, new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID))
                    : new vscode.ThemeIcon(pqIconName);
                item.contextValue = hasPending ? 'pqQuery-agent-pending' : 'pqQuery';
                const tags: string[] = [];
                if (s?.isParameter) { tags.push(uiT('ui.views.explorer.pqTagParameter')); }
                else if (s?.isFunction) { tags.push(uiT('ui.views.explorer.pqTagFunction')); }
                else if (s) {
                    tags.push(
                        s.stepCount === 1
                            ? uiT('ui.views.explorer.oneStep')
                            : uiT('ui.views.explorer.manySteps', { count: s.stepCount }),
                    );
                }
                if (s?.isPrivate) { tags.push(uiT('ui.views.explorer.pqTagPrivate')); }
                const baseDesc = tags.join(', ');
                item.description = hasPending
                    ? (baseDesc ? uiT('ui.views.explorer.withAgentEdit', { text: baseDesc }) : uiT('ui.views.explorer.agentEditOnly'))
                    : baseDesc;
                if (hasPending) {
                    item.resourceUri = moduleDecorationUri(node.filePath, pqReviewKey);
                }
                const tipLines = [uiT('ui.views.explorer.pqTooltipHeader', { label: node.label })];
                if (hasPending) {
                    tipLines.push('', uiT('ui.views.explorer.pqAgentEditedTooltip'));
                }
                if (s?.description) { tipLines.push(s.description); }
                if (s?.dependencies.length) {
                    tipLines.push(uiT('ui.views.explorer.pqDependsOnTooltip', { deps: s.dependencies.join(', ') }));
                }
                tipLines.push(uiT('ui.views.explorer.pqClickHintTooltip'));
                item.tooltip = tipLines.join('\n');
                item.command = {
                    command: 'xlide.pq.openCode',
                    title: uiT('ui.views.explorer.openPqCodeTitle'),
                    arguments: [node],
                };
                break;
            }

            case 'loadError':
                item.iconPath = new vscode.ThemeIcon('warning', new vscode.ThemeColor('problemsWarningIcon.foreground'));
                item.contextValue = 'loadError';
                item.tooltip = uiT('ui.views.explorer.loadErrorTooltip', {
                    error: node.errorMessage ?? uiT('ui.views.explorer.fileCouldNotBeRead'),
                    app: containerAppNameForPath(node.filePath),
                });
                item.command = {
                    command: 'xlide.retryExplorerLoad',
                    title: uiT('ui.views.explorer.retryTitle'),
                    arguments: [node],
                };
                break;

            case 'empty':
                // Nothing went wrong here, so nothing warns and nothing
                // offers a retry: the icon and the wording say the file is
                // empty, which is a state it is allowed to be in.
                item.iconPath = new vscode.ThemeIcon('info');
                item.contextValue = node.hasVbaProject ? 'emptyProject'
                    : canAddVbaProjectTo(node.filePath) ? 'noVbaProject' : 'noVbaProjectFixed';
                if (node.hasVbaProject) {
                    item.tooltip = uiT('ui.views.explorer.emptyProjectTooltip');
                } else if (osPlatform() === 'web' || !canAddVbaProjectTo(node.filePath)) {
                    // The browser cannot read the templates a project starts
                    // from, and a legacy file takes none from XLIDE.
                    item.tooltip = uiT('ui.views.explorer.noVbaProjectFixedTooltip', {
                        app: containerAppNameForPath(node.filePath),
                    });
                } else {
                    item.tooltip = uiT('ui.views.explorer.noVbaProjectAddableTooltip', {
                        app: containerAppNameForPath(node.filePath),
                    });
                    item.command = {
                        command: 'xlide.addVbaProject',
                        title: uiT('ui.views.explorer.addVbaProjectTitle'),
                        arguments: [node],
                    };
                }
                break;
        }

        return item;
    }

    async getChildren(node?: XlideNode): Promise<XlideNode[]> {
        if (node && this._childrenProbe) {
            this._childrenProbe.push(describeNode(node));
        }
        const trace = startPerformanceTrace('tree.getChildren', node?.kind ?? 'root');
        try {
            const result = await this._getChildren(node);
            trace.end('ok', node?.kind ?? 'root');
            return this._disposed ? [] : result;
        } catch (err) {
            trace.end('failed', node?.kind ?? 'root');
            throw err;
        }
    }

    private async _getChildren(node?: XlideNode): Promise<XlideNode[]> {
        if (this._disposed) { return []; }
        if (!node) {
            return this._getProjectFiles();
        }
        if (node.kind === 'project') {
            const projectKey = projectNodeKey(node.filePath);
            let render = this._projectRenderLoads.get(projectKey);
            if (!render) {
                render = this._getProjectChildren(this._projectNodes.get(projectKey) ?? node);
                this._projectRenderLoads.set(projectKey, render);
                const settled = (): void => {
                    if (this._projectRenderLoads.get(projectKey) === render) {
                        this._projectRenderLoads.delete(projectKey);
                    }
                };
                render.then(settled, settled);
            }
            return render;
        }
        if (node.kind === 'folder') {
            const folder = this._folderIn(node.filePath, node.folder ?? '');
            if (!folder) {
                return [];
            }
            return [...this._folderNodesOf(node.filePath, folder.folders), ...folder.modules];
        }
        if (node.kind === 'module') {
            const key = moduleNodeKey(node.filePath, node.moduleName!);
            const listed = this._projectModuleKeys.get(projectNodeKey(node.filePath));
            if (listed && !listed.has(key)) { return []; }
            const current = this._moduleNodes.get(key) ?? node;
            const subs = await this._getSubs(current.filePath, current.moduleName!, current.moduleType);
            // A worksheet's or Word document's shapes, above its procedures,
            // where a form's Designer row sits.
            const shapes = await this._shapes.moduleFolder(current);
            return shapes ? [shapes, ...subs] : subs;
        }
        if (node.kind === 'pqFolder') {
            const listing = await this._getPowerQueryListing(node.filePath);
            if (!listing) { return []; }
            const pKey = projectNodeKey(node.filePath);
            const groupIds = new Set(listing.groups.map((g) => g.id));
            const makeGroupNode = (g: PowerQueryGroup): XlideNode => {
                const childGroupCount = listing.groups.filter((child) => child.parentId === g.id && child.id !== g.id).length;
                const queryCount = listing.queries.filter((q) => q.groupId === g.id).length;
                const gNode: XlideNode = {
                    kind: 'pqGroup',
                    label: g.name,
                    filePath: node.filePath,
                    pqGroupId: g.id,
                    pqGroup: g,
                    itemCount: childGroupCount + queryCount,
                };
                this._pqGroupNodes.set(`${pKey}::${g.id}`, gNode);
                return gNode;
            };
            const topLevelGroups = listing.groups
                .filter((g) => !g.parentId || g.parentId === g.id || !groupIds.has(g.parentId))
                .map(makeGroupNode);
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
        if (node.kind === 'pqGroup') {
            const listing = await this._getPowerQueryListing(node.filePath);
            if (!listing) { return []; }
            const pKey = projectNodeKey(node.filePath);
            const childGroups: XlideNode[] = listing.groups
                .filter((g) => g.parentId === node.pqGroupId && g.id !== node.pqGroupId)
                .map((g) => {
                    const childGroupCount = listing.groups.filter((child) => child.parentId === g.id && child.id !== g.id).length;
                    const queryCount = listing.queries.filter((q) => q.groupId === g.id).length;
                    const gNode: XlideNode = {
                        kind: 'pqGroup',
                        label: g.name,
                        filePath: node.filePath,
                        pqGroupId: g.id,
                        pqGroup: g,
                        itemCount: childGroupCount + queryCount,
                    };
                    this._pqGroupNodes.set(`${pKey}::${g.id}`, gNode);
                    return gNode;
                });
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
        if (isShapeRow(node)) {
            return this._shapes.children(node, async () => (await this._getModules(node.filePath))
                .filter((m) => m.kind === 'module'));
        }
        return [];
    }

    private async _getProjectChildren(node: XlideNode): Promise<XlideNode[]> {
        const projectKey = projectNodeKey(node.filePath);
        const generation = this._generation;
        const version = this._moduleListVersions.get(projectKey) ?? 0;
        const stale = (): boolean => generation !== this._generation
            || version !== (this._moduleListVersions.get(projectKey) ?? 0);

        // .xlsx files hold Power Query only (no VBA project).
        if (/\.xlsx$/i.test(node.filePath)) {
            const pqListing = await this._getPowerQueryListing(node.filePath);
            if (this._disposed) { return []; }
            const pqFolder: XlideNode = {
                kind: 'pqFolder',
                label: uiT('ui.views.explorer.powerQueriesFolder'),
                filePath: node.filePath,
                itemCount: pqListing?.queries.length ?? 0,
            };
            this._pqFolderNodes.set(projectKey, pqFolder);
            return [pqFolder];
        }

        const modules = await this._getModules(node.filePath);
        if (this._disposed) { return []; }
        const failed = modules.some((m) => m.kind === 'loadError');
        // A presentation's slides, and a workbook's sheets, lead the
        // project's rows; a sheet's module is drawn under Sheets.
        const rows = failed ? { folders: [], modules } : await this._shapes.projectRows(node, modules);
        // Older renders join the current load before registering derived rows.
        if (stale()) { return this._getChildren(node); }

        const pqNodes: XlideNode[] = [];
        if (!failed && isPowerQueryExcelPath(node.filePath)) {
            const pqListing = await this._getPowerQueryListing(node.filePath);
            if (stale()) { return this._getChildren(node); }
            if (pqListing && pqListing.queries.length > 0) {
                const pqFolder: XlideNode = {
                    kind: 'pqFolder',
                    label: uiT('ui.views.explorer.powerQueriesFolder'),
                    filePath: node.filePath,
                    itemCount: pqListing.queries.length,
                };
                this._pqFolderNodes.set(projectKey, pqFolder);
                pqNodes.push(pqFolder);
            }
        }

        if (modules.length === 0) {
            const hasVbaProject = await this._hasVbaProject(node.filePath);
            if (stale()) { return this._getChildren(node); }
            return [...pqNodes, ...rows.folders, this._emptyNode(node.filePath, hasVbaProject)];
        }
        if (this._view !== 'folders' || failed) {
            return [...pqNodes, ...rows.folders, ...rows.modules];
        }
        const tree = this._folderTreeOf(node.filePath, rows.modules);
        return [...pqNodes, ...rows.folders, ...this._folderNodesOf(node.filePath, tree.folders), ...tree.modules];
    }

    /**
     * The project's folder layout, built once per module listing. Derived
     * state: refresh() clears it along with the listing it came from.
     */
    private _folderTreeOf(filePath: string, modules: XlideNode[]): FolderTree<XlideNode> {
        const key = projectNodeKey(filePath);
        let layout = this._folderTrees.get(key);
        if (!layout) {
            layout = { tree: buildFolderTree(modules), foldersByPath: new Map() };
            this._folderTrees.set(key, layout);
            this._registerFolderNodes(filePath, layout.tree.folders, layout.foldersByPath);
        }
        return layout.tree;
    }

    /**
     * A node for every folder in the project, not just the level being drawn.
     * reveal() walks a module up through folders whose parents may never have
     * been expanded, and one missing node breaks the whole walk.
     *
     * A folder that already has a node keeps it, so its expansion survives a
     * module moving in or out; only what the layout derives is refreshed.
     */
    private _registerFolderNodes(
        filePath: string,
        folders: readonly FolderTreeFolder<XlideNode>[],
        foldersByPath: Map<string, FolderTreeFolder<XlideNode>>,
    ): void {
        for (const folder of folders) {
            foldersByPath.set(folder.path, folder);
            const key = folderNodeKey(filePath, folder.path);
            const existing = this._folderNodes.get(key);
            if (!existing) {
                this._folderNodes.set(key, {
                    kind: 'folder',
                    label: folder.name,
                    filePath,
                    folder: folder.path,
                    moduleCount: folder.moduleCount,
                });
            } else if (existing.label !== folder.name || existing.moduleCount !== folder.moduleCount) {
                existing.label = folder.name;
                existing.moduleCount = folder.moduleCount;
                // A new render id, or VS Code redraws the row it already has
                // and the count stays at what it was.
                this._bumpFolderVersions([key]);
            }
            this._registerFolderNodes(filePath, folder.folders, foldersByPath);
        }
    }

    /**
     * Move a module because its `@Folder` annotation changed in the editor.
     * Held apart from the module listing, which is read from the container and
     * thrown away by every refresh(): what an open editor says outlives that,
     * and waiting for a save would leave the module in the folder its text has
     * just taken it out of.
     */
    setModuleFolder(filePath: string, moduleName: string, folder: string | undefined): void {
        const key = moduleNodeKey(filePath, moduleName);
        const next = folder || undefined;
        this._editorFolders.set(key, next);
        const node = this._moduleNodes.get(key);
        if (node?.folder === next) {
            // Either the tree already draws it there, or it has not listed the
            // module yet and will pick this up when it does.
            return;
        }
        if (node) { node.folder = next; }
        // The layout is derived from the listing: the folder the module left
        // may now be empty and the one it joined may be new, so it is rebuilt
        // rather than patched.
        this._folderTrees.delete(projectNodeKey(filePath));
        if (this._view === 'folders') {
            // The module being edited takes the open folders with it, or its
            // row would sit in a folder nobody opened.
            if (key === this._activeModuleKey) {
                this._followFoldersTo(filePath, moduleName);
            }
            this._emitter.fire();
            this._rowsReplaced.fire({ filePath, moduleName });
        }
    }

    /** Editor code presence outranks saved metadata until the editor closes. */
    setModuleCodePresence(filePath: string, moduleName: string, hasCode: boolean,
        options: { fromEditor?: boolean } = {}): void {
        if (this._disposed) { return; }
        const key = moduleNodeKey(filePath, moduleName);
        const node = this._moduleNodes.get(key);
        if (node && node.moduleType !== 'document') { return; }
        if (options.fromEditor !== false) { this._editorHasCode.set(key, hasCode); }
        const current = this._editorHasCode.get(key) ?? hasCode;
        if (!node || node.hasCode === current) { return; }
        node.hasCode = current;
        this._shapes.moduleCodeChanged(filePath);
        this._rowsReplaced.fire({ filePath, moduleName });
    }

    /**
     * The module's editor closed, so the container is the truth again - the
     * edit was either saved into it or thrown away. The listing was read
     * before either happened, so it is re-read rather than trusted.
     */
    forgetModuleFolder(filePath: string, moduleName: string): void {
        const key = moduleNodeKey(filePath, moduleName);
        const hadFolder = this._editorFolders.delete(key);
        const hadCode = this._editorHasCode.delete(key);
        if (!hadFolder && !hadCode) {
            return;
        }
        this._invalidateModuleListing(filePath);
        if (hadCode) { this._shapes.moduleCodeChanged(filePath); }
        this._emitter.fire();
    }

    /** Invalidates one project's modules without discarding unrelated loads. */
    private _invalidateModuleListing(filePath: string): void {
        const projectKey = projectNodeKey(filePath);
        this._invalidatePqCache(filePath);
        this._moduleListVersions.set(projectKey, (this._moduleListVersions.get(projectKey) ?? 0) + 1);
        this._modulesListCache.delete(projectKey);
        this._modulesListLoads.delete(projectKey);
        this._projectRenderLoads.delete(projectKey);
        this._folderTrees.delete(projectKey);
    }

    private _invalidateSubListing(key: string): void {
        this._subListVersions.set(key, (this._subListVersions.get(key) ?? 0) + 1);
        this._subsListCache.delete(key);
        this._subsListLoads.delete(key);
        this._subNodes.delete(key);
    }

    /** One folder in a project's layout, found by its dotted path. */
    private _folderIn(filePath: string, wanted: string): FolderTree<XlideNode> | undefined {
        const layout = this._folderTrees.get(projectNodeKey(filePath));
        if (!layout || !wanted) {
            return layout?.tree;
        }
        const folder = layout.foldersByPath.get(wanted);
        if (folder) {
            return folder;
        }
        // Preserve the path-chain normalization for a caller's noncanonical
        // path; drawn folder rows already carry the canonical path above.
        const normalized = folderPathChain(wanted).at(-1);
        return normalized === undefined ? layout.tree : layout.foldersByPath.get(normalized);
    }

    /** The stable nodes for a level of folders, in the order they are drawn. */
    private _folderNodesOf(
        filePath: string,
        folders: readonly FolderTreeFolder<XlideNode>[],
    ): XlideNode[] {
        return folders.map((folder) => this._folderNodes.get(folderNodeKey(filePath, folder.path))!);
    }

    private async _getProjectFiles(): Promise<XlideNode[]> {
        if (this._disposed) { return []; }
        if (this._projectFilesCache) {
            return this._projectFilesCache;
        }
        if (this._projectFilesLoad) {
            return this._projectFilesLoad;
        }
        const load: Promise<XlideNode[]> = this._loadProjectFiles(() => this._projectFilesLoad === load);
        this._projectFilesLoad = load;
        try {
            return await load;
        } finally {
            if (this._projectFilesLoad === load) {
                this._projectFilesLoad = undefined;
            }
        }
    }

    private async _loadProjectFiles(isCurrent: () => boolean): Promise<XlideNode[]> {
        let uris: Awaited<ReturnType<typeof findMacroContainerFiles>>;
        try {
            uris = await findMacroContainerFiles();
        } catch (err) {
            if (this._disposed) { return []; }
            if (!isCurrent()) {
                return this._getProjectFiles();
            }
            throw err;
        }
        if (this._disposed) { return []; }
        if (!isCurrent()) { return this._getProjectFiles(); }
        if (typeof findPowerQueryXlsxFiles === 'function') {
            try {
                const pqXlsxUris = await findPowerQueryXlsxFiles();
                if (this._disposed) { return []; }
                if (!isCurrent()) { return this._getProjectFiles(); }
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
        // Root discovery has its own lifetime: forgetting a module's folder
        // changes module data, but does not invalidate this pending root load.
        if (!isCurrent()) {
            return this._getProjectFiles();
        }
        const nodes = uris
            .map((uri) => {
                const projectKey = projectNodeKey(uri.fsPath);
                let node = this._projectNodes.get(projectKey);
                if (!node) {
                    node = { kind: 'project', label: fileNameForDisplay(uri.fsPath), filePath: uri.fsPath };
                    this._projectNodes.set(projectKey, node);
                }
                return node;
            });
        this._projectFilesCache = nodes;
        return nodes;
    }

    /**
     * Whether the file holds a VBA project at all, asked only when it listed
     * no modules - so it decides the wording of one row and nothing else.
     * Cheap: the container is already parsed and cached by the listing that
     * just ran, and this reads one part name out of it.
     *
     * A listing that succeeded makes this succeed too; if it somehow does
     * not, the row says the neutral thing rather than claiming the file is
     * empty of VBA.
     */
    private async _hasVbaProject(filePath: string): Promise<boolean> {
        try {
            const info = await this._bridge.call<{ hasVbaProject: boolean }>(
                'hasVbaProject', { path: filePath },
            );
            return info.hasVbaProject;
        } catch {
            return true;
        }
    }

    private async _getModules(filePath: string): Promise<XlideNode[]> {
        if (this._disposed) { return []; }
        this._cancelProtectionTimer(filePath);
        const cacheKey = projectNodeKey(filePath);
        const generation = this._generation;
        const version = this._moduleListVersions.get(cacheKey) ?? 0;
        const stale = (): boolean => generation !== this._generation
            || version !== (this._moduleListVersions.get(cacheKey) ?? 0);
        try {
            const cached = this._modulesListCache.get(cacheKey);
            if (cached) {
                this._scheduleProtectionLoad(filePath);
                return cached;
            }
            let load = this._modulesListLoads.get(cacheKey);
            if (!load) {
                load = this._bridge.call<ModuleListing[]>(
                    'listModules',
                    { path: filePath },
                ).then(modules => [...modules].sort(compareVbaModulesForTreeOrder));
                this._modulesListLoads.set(cacheKey, load);
                const settled = (): void => {
                    if (this._modulesListLoads.get(cacheKey) === load) {
                        this._modulesListLoads.delete(cacheKey);
                    }
                };
                load.then(settled, settled);
            }
            // Overlapping expansion and follow share the sorted load. Once one
            // caller builds the rows, the others reuse those rows as well.
            const modules = await load;
            if (this._disposed) { return []; }
            if (stale()) { return this._getModules(filePath); }
            const current = this._modulesListCache.get(cacheKey);
            if (current) {
                this._scheduleProtectionLoad(filePath);
                return current;
            }
            // Only the current listing can register or update stable nodes.
            const moduleKeys = new Set<string>();
            const nodes = modules
                .map((m) => {
                    const key = moduleNodeKey(filePath, m.name);
                    moduleKeys.add(key);
                    // An open editor's annotation outranks the container's,
                    // and is re-applied on every listing so a refresh does not
                    // snap the module back to where it was saved.
                    const folder = this._editorFolders.has(key)
                        ? this._editorFolders.get(key)
                        : (m.folder || undefined);
                    const hasCode = m.type === 'document' && this._editorHasCode.has(key)
                        ? this._editorHasCode.get(key) : m.hasCode;
                    let node = this._moduleNodes.get(key);
                    if (!node) {
                        node = {
                            kind: 'module',
                            label: m.name,
                            filePath,
                            moduleName: m.name,
                            moduleType: m.type,
                            ...(m.documentType ? { documentType: m.documentType } : {}),
                            ...(m.filePath ? { moduleFilePath: m.filePath } : {}),
                            ...(folder ? { folder } : {}),
                            ...(hasCode !== undefined ? { hasCode } : {}),
                        };
                        this._moduleNodes.set(key, node);
                    } else {
                        if (node.moduleType !== m.type || node.moduleName !== m.name || node.moduleFilePath !== m.filePath) {
                            this._invalidateSubListing(key);
                        }
                        node.label = m.name;
                        node.moduleName = m.name;
                        node.moduleType = m.type;
                        node.documentType = m.documentType;
                        node.moduleFilePath = m.filePath;
                        node.folder = folder;
                        node.hasCode = hasCode;
                    }
                    return node;
                });
            // Prune just this project's previous rows, without walking other
            // projects or replacing the stable nodes that still exist.
            for (const key of this._projectModuleKeys.get(cacheKey) ?? []) {
                if (!moduleKeys.has(key)) {
                    this._moduleNodes.delete(key);
                    this._invalidateSubListing(key);
                }
            }
            this._projectModuleKeys.set(cacheKey, moduleKeys);
            this._modulesListCache.set(cacheKey, nodes);
            this._scheduleProtectionLoad(filePath);
            return nodes;
        } catch (err) {
            if (this._disposed) { return []; }
            if (stale()) { return this._getModules(filePath); }
            vscode.window.showErrorMessage(uiT('ui.views.explorer.failedToListModules', {
                fileName: fileNameForDisplay(filePath),
                error: String(err),
            }));
            // Return a retry placeholder, never [] - VS Code caches resolved
            // children, so an empty result would leave the project permanently
            // empty after a transient failure (e.g. Excel holding the file).
            return [this._loadErrorNode(filePath, undefined, err)];
        }
    }

    /**
     * Lazily fetch the project's VBA protection/signature state and, once
     * known, stamp it onto the cached xlsm node and re-render so the tree item
     * shows the locked/signed badge. Best-effort: failures are ignored.
     */
    private async _loadProtection(filePath: string): Promise<void> {
        if (this._disposed) { return; }
        const key = projectNodeKey(filePath);
        if (this._protectionCache.has(key)) { return; }
        const existing = this._protectionLoads.get(key);
        if (existing) {
            await existing;
            return;
        }
        // Register the owner before bridge work starts, including a synchronous
        // bridge failure that must clear this pending entry rather than leak it.
        const load: Promise<void> = Promise.resolve().then(async () => {
            if (this._disposed) { return; }
            try {
                const info = await this._bridge.call<{ isPasswordProtected: boolean; isSigned: boolean; isAccessLocked?: boolean }>(
                    'getProtectionInfo',
                    { path: filePath },
                );
                if (this._protectionLoads.get(key) !== load) { return; }
                this._protectionCache.set(key, info);
                const node = this._projectNodes.get(key);
                if (node) {
                    node.isPasswordProtected = info.isPasswordProtected;
                    node.isAccessLocked = info.isAccessLocked;
                    node.isSigned = info.isSigned;
                    this._emitter.fire(node);
                }
            } catch (err) {
                if (this._protectionLoads.get(key) !== load) { return; }
                // Badge is best-effort; log the probe failure without surfacing it.
                this._out?.appendLine(`[projectExplorer] Protection probe failed for "${fileNameForDisplay(filePath)}": ${err}`);
            } finally {
                if (this._protectionLoads.get(key) === load) {
                    this._protectionLoads.delete(key);
                }
            }
        });
        this._protectionLoads.set(key, load);
        await load;
    }

    private async _getSubs(filePath: string, moduleName: string, moduleType?: string): Promise<XlideNode[]> {
        if (this._disposed) { return []; }
        this._cancelProtectionTimer(filePath);
        const cacheKey = moduleNodeKey(filePath, moduleName);
        const generation = this._generation;
        const version = this._subListVersions.get(cacheKey) ?? 0;
        const superseded = (): boolean => version !== (this._subListVersions.get(cacheKey) ?? 0);
        const currentRows = (): Promise<XlideNode[]> => {
            const module = this._moduleNodes.get(cacheKey);
            return module ? this._getSubs(filePath, module.moduleName!, module.moduleType) : Promise.resolve([]);
        };
        try {
            let subs = this._subsListCache.get(cacheKey);
            if (!subs) {
                let load = this._subsListLoads.get(cacheKey);
                if (!load) {
                    load = this._bridge.call<ModuleMemberEntry[]>(
                        'listSubs',
                        { path: filePath, module: moduleName, members: true },
                    );
                    this._subsListLoads.set(cacheKey, load);
                    load.then(
                        () => {
                            if (this._subsListLoads.get(cacheKey) === load) {
                                this._subsListLoads.delete(cacheKey);
                            }
                        },
                        () => {
                            if (this._subsListLoads.get(cacheKey) === load) {
                                this._subsListLoads.delete(cacheKey);
                            }
                        },
                    );
                }
                // Only cache when no refresh() raced this load to completion;
                // otherwise the stale sub list would poison the freshly-cleared
                // cache (mirrors the generation guard in _getModules).
                subs = await load;
                if (this._disposed) { return []; }
                if (this._generation !== generation) {
                    // The rows built below are as stale as the list they come
                    // from, so they are handed back for this render and not
                    // kept: keeping them would win over the re-fetch that the
                    // cleared list cache is about to make, permanently.
                    this._scheduleProtectionLoad(filePath);
                    return this._buildSubNodes(subs, filePath, moduleName, moduleType);
                }
                if (superseded()) { return currentRows(); }
                this._subsListCache.set(cacheKey, subs);
            }
            // Built once and kept: treeView.reveal() matches the element it is
            // given against the ones the tree drew, so a fresh object per
            // render would leave the caret's own procedure unfindable.
            let cached = this._subNodes.get(cacheKey);
            if (!cached) {
                const nodes = this._buildSubNodes(subs, filePath, moduleName, moduleType);
                const byLabel = new Map<string, XlideNode>();
                for (const node of nodes) {
                    if (node.kind !== 'sub') { continue; }
                    const lookupKey = (node.memberKind ? `${node.memberKind} ${node.label}` : node.label).toLowerCase();
                    // Match the first row, as the previous case-insensitive find did.
                    if (!byLabel.has(lookupKey)) { byLabel.set(lookupKey, node); }
                }
                cached = { nodes, byLabel };
                this._subNodes.set(cacheKey, cached);
            }
            this._scheduleProtectionLoad(filePath);
            return cached.nodes;
        } catch (err) {
            if (this._disposed) { return []; }
            if (superseded() && this._generation === generation) { return currentRows(); }
            if (this._generation !== generation) {
                return this._getSubs(filePath, moduleName, moduleType);
            }
            vscode.window.showErrorMessage(uiT('ui.views.explorer.failedToListProcedures', {
                moduleName,
                fileName: fileNameForDisplay(filePath),
                error: String(err),
            }));
            return [this._loadErrorNode(filePath, moduleName, err)];
        }
    }

    private _buildSubNodes(
        subs: readonly ModuleMemberEntry[],
        filePath: string,
        moduleName: string,
        moduleType: string | undefined,
    ): XlideNode[] {
        const seen = new Map<string, number>();
        const nodes: XlideNode[] = orderModuleMembers(subs, this._memberSort).map((s) => {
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

    private _refreshModuleExpansion(key: string | undefined, refreshParent = false): void {
        if (!key) { return; }
        this._moduleRenderVersions.set(key, (this._moduleRenderVersions.get(key) ?? 0) + 1);
        const node = this._moduleNodes.get(key);
        if (node) {
            this._emitter.fire(refreshParent ? this.getParent(node) : node);
        }
    }

    private _scheduleProtectionLoad(filePath: string): void {
        if (this._disposed) { return; }
        const key = projectNodeKey(filePath);
        if (this._protectionCache.has(key) || this._protectionLoads.has(key)) {
            return;
        }
        if (this._protectionTimers.has(key)) {
            return;
        }
        const timer = setTimeout(() => {
            this._protectionTimers.delete(key);
            void this._loadProtection(filePath);
        }, PROTECTION_PROBE_IDLE_DELAY_MS);
        (timer as unknown as { unref?: () => void }).unref?.();
        this._protectionTimers.set(key, timer);
    }

    private _cancelProtectionTimer(filePath: string): void {
        const key = projectNodeKey(filePath);
        const timer = this._protectionTimers.get(key);
        if (!timer) {
            return;
        }
        clearTimeout(timer);
        this._protectionTimers.delete(key);
    }

    private _clearProtectionTimers(): void {
        for (const timer of this._protectionTimers.values()) {
            clearTimeout(timer);
        }
        this._protectionTimers.clear();
    }

    private _refreshNonActiveProjectExpansions(activeProjectKey: string | undefined): void {
        for (const node of this._projectNodes.values()) {
            const key = projectNodeKey(node.filePath);
            if (key === activeProjectKey) {
                continue;
            }
            this._projectRenderVersions.set(key, (this._projectRenderVersions.get(key) ?? 0) + 1);
            this._emitter.fire(node);
        }
    }
}

/** What listModules gives the tree for each module. */
interface ModuleListing {
    name: string;
    type: string;
    documentType?: string;
    filePath?: string;
    folder?: string;
    hasCode?: boolean;
}

/** Whether ShapeRows draws the row. */
function isShapeRow(node: XlideNode): boolean {
    return node.kind === 'shapes' || node.kind === 'surface' || node.kind === 'shape' || node.kind === 'noShapes';
}

/** A row as a probe reports it: its kind, and the name it shows. */
function describeNode(node: XlideNode): string {
    const name = node.kind === 'project' ? fileNameForDisplay(node.filePath)
        : node.kind === 'folder' ? node.folder ?? node.label
            : node.kind === 'module' ? node.moduleName ?? node.label
                : node.label;
    return `${node.kind}:${name}`;
}

function fileNameForDisplay(filePath: string): string {
    return filePath.split(/[\\/]/).filter(Boolean).pop() ?? filePath;
}

/**
 * Every node key goes through the identity helpers, the way folderNodeKey
 * does. Using the raw path and name meant two strings naming one module
 * produced two keys: in a browser the tree's path comes from uri.fsPath
 * ('\Book.xlsm') while the active module's comes from decoding its
 * xlide-vba:// URI ('/Book.xlsm'), so the row never matched
 * _activeModuleKey and rendered collapsed. The raw name was a latent bug of
 * the same shape, since VBA module names are case-insensitive.
 *
 * Only ever used as a map key and as part of a TreeItem id, never parsed
 * back or shown.
 */
function moduleNodeKey(filePath: string, moduleName: string): string {
    return `${projectNodeKey(filePath)}::${moduleIdentityKey(moduleName)}`;
}

function projectNodeKey(filePath: string): string {
    return projectIdentityKey(filePath);
}

function folderNodeKey(filePath: string, folder: string): string {
    return `${projectNodeKey(filePath)}::${folder.toLowerCase()}`;
}

/** The folder one level out, or '' for a folder already at the project's root. */
function parentFolderPath(folder: string): string {
    const cut = folder.lastIndexOf('.');
    return cut === -1 ? '' : folder.slice(0, cut);
}

function sameOrder(left: readonly string[], right: readonly string[]): boolean {
    return left.length === right.length && left.every((value, i) => value === right[i]);
}
