import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';
import * as vscode from 'vscode';
import { ProjectEngine } from './projectEngine';
import { projectIdentityKey } from './xlideFileSystem';
import {
    compareVbaModulesForTreeOrder,
    type ModuleMemberEntry,
} from './moduleDisplay';
import { folderPathChain } from './folderTree';
import type { XlideExplorerMemberSort, XlideExplorerView } from './globalSettings';
import { isPowerQueryExcelPath } from './vba/powerQuery/workbookPowerQuery';
import {
    isPqAgentReviewKey,
    pendingAgentReviewModules,
} from './xlideAgentDiff';
import type { GitChangeMarksSource } from './gitChangeMarks';
import { startPerformanceTrace } from './performanceTrace';
import { ShapeRows, type ShapeRowContext } from './shapeRows';
import {
    buildProjectExplorerTreeItem,
    describeNode,
    fileNameForDisplay,
    folderNodeKey,
    isShapeRow,
    moduleNodeKey,
    projectNodeKey,
    rowIdentityOf,
    type ModuleListing,
    type XlideNode,
} from './projectExplorerItems';
import {
    buildEmptyNode,
    buildLoadErrorNode,
    buildSubNodes,
    discoverProjectFileUris,
    PowerQueryTreeStore,
    ProtectionProbeController,
} from './projectExplorerChildren';
import { ProjectExplorerFolderLayout } from './projectExplorerFolders';

export type { XlideExplorerView } from './globalSettings';
export type { XlideNode } from './projectExplorerItems';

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
    // expanded. Cleared on refresh() so edits always re-fetch.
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
    // Accordion: only one module node is expanded at a time.
    private _activeModuleKey: string | undefined;
    private _activeProjectKey: string | undefined;
    private _view: XlideExplorerView = 'tree';
    private _memberSort: XlideExplorerMemberSort = 'code';
    private readonly _folders = new ProjectExplorerFolderLayout();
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
    private readonly _pq: PowerQueryTreeStore;
    private readonly _protection: ProtectionProbeController;

    constructor(
        private readonly _bridge: ProjectEngine,
        _out?: vscode.OutputChannel,
        private readonly _gitMarks?: GitChangeMarksSource,
        private readonly _assetRoot?: vscode.Uri,
    ) {
        this._shapes = new ShapeRows(_bridge, (node) => this._emitter.fire(node), _out);
        this._pq = new PowerQueryTreeStore(_bridge, () => this._generation, () => this._disposed);
        this._protection = new ProtectionProbeController(
            _bridge,
            _out,
            (key) => this._projectNodes.get(key),
            (node) => this._emitter.fire(node),
            () => this._disposed,
        );
    }

    dispose(): void {
        if (this._disposed) { return; }
        this._disposed = true;
        this._generation++;
        this._projectFilesLoad = undefined;
        this._modulesListLoads.clear();
        this._projectRenderLoads.clear();
        this._subsListLoads.clear();
        this._pq.dispose();
        this._folders.dispose();
        this._shapes.dispose();
        this._protection.dispose();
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
        this._folders.clear();
        this._projectFilesCache = undefined;
        this._projectFilesLoad = undefined;
        this._modulesListCache.clear();
        this._pq.invalidate();
        this._modulesListLoads.clear();
        this._moduleListVersions.clear();
        this._projectRenderLoads.clear();
        this._subsListCache.clear();
        this._subsListLoads.clear();
        this._subListVersions.clear();
        this._subNodes.clear();
        this._protection.clear();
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
        this._pq.refreshWorkbook(filePath);
        this._projectRenderLoads.delete(key);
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
            const folder = this._folders.getFolderNode(module.filePath, step);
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

    /** Required by treeView.reveal() - walks xlsm -> (folder) -> module -> sub. */
    getParent(node: XlideNode): XlideNode | undefined {
        if (node.kind === 'pqFolder' || node.kind === 'pqGroup' || node.kind === 'pqQuery') {
            return this._pq.getParent(node, (key) => this._projectNodes.get(key));
        }
        if (node.kind === 'folder') {
            return this._folders.getParent(node, (key) => this._projectNodes.get(key));
        }
        if (node.kind === 'module') {
            // A sheet's module sits under the workbook's Sheets folder,
            // whatever layout the other modules are in.
            const sheets = this._shapes.parentOf(node);
            if (sheets) {
                return sheets;
            }
            if (this._view === 'folders' && node.folder) {
                return this._folders.getFolderNode(node.filePath, node.folder);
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
            && (this._view !== 'folders' || this._folders.hasTree(projectKey))) {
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
        return rowIdentityOf(node, this._shapes);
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
        const node = [...this._projectNodes.values(), ...this._folders.allNodes(), ...this._moduleNodes.values()]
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

    private _followFoldersTo(filePath: string, moduleName: string): boolean {
        const module = this._moduleNodes.get(moduleNodeKey(filePath, moduleName));
        if (!module) {
            // The tree has not loaded this module, so its folder is unknown and
            // guessing "no folder" would fold the tree the editor is inside.
            return false;
        }
        return this._folders.followTo(filePath, module.folder);
    }

    /** Returns the cached folder node, if the tree has drawn it. */
    getFolderNode(filePath: string, folder: string): XlideNode | undefined {
        return this._folders.getFolderNode(filePath, folder);
    }

    /**
     * Record a folder the user opened or shut themselves. It holds that state
     * until the editor moves to a module in a different folder.
     */
    notifyFolderExpansion(node: XlideNode, expanded: boolean): void {
        this._folders.notifyExpansion(node, expanded);
    }

    /**
     * What VS Code reports for a folder row, whoever opened or shut it. A
     * reveal under way when the tree let go of its folders (a tab switch
     * leaves no editor active for a moment, which folds everything) opens
     * them again in the view alone; noted here, the next move folds them.
     */
    noteFolderExpanded(node: XlideNode, expanded: boolean): void {
        this._folders.noteExpanded(node, expanded);
    }

    /**
     * Fold every folder, in every project. The last editor closing leaves no
     * module for the tree to follow, so it goes back to its resting shape.
     */
    collapseAllFolders(): void {
        if (this._folders.collapseAll()) {
            this._emitter.fire();
        }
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
        return buildProjectExplorerTreeItem(node, {
            activeModuleKey: this._activeModuleKey,
            activeProjectKey: this._activeProjectKey,
            assetRoot: this._assetRoot,
            gitMarks: this._gitMarks,
            shapes: this._shapes,
            isFolderOpen: (folder) => this._folders.isOpen(folder),
            moduleRenderVersion: (key) => this._moduleRenderVersions.get(key) ?? 0,
            projectRenderVersion: (key) => this._projectRenderVersions.get(key) ?? 0,
            folderRenderVersion: (filePath, folder) => this._folders.renderVersion(filePath, folder),
            folderHasPendingAgentReview: (folder) => this._folderHasPendingAgentReview(folder),
            cachedPqListing: (filePath) => this._pq.getCachedListing(filePath),
            scheduleProtectionLoad: (filePath) => this._protection.schedule(filePath),
        });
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
            const folder = this._folders.folderIn(node.filePath, node.folder ?? '');
            if (!folder) {
                return [];
            }
            return [...this._folders.folderNodesOf(node.filePath, folder.folders), ...folder.modules];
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
            return this._pq.getFolderChildren(node);
        }
        if (node.kind === 'pqGroup') {
            return this._pq.getGroupChildren(node);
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
            const pqListing = await this._pq.getListing(node.filePath);
            if (this._disposed) { return []; }
            return [this._pq.makeProjectFolderNode(node.filePath, pqListing?.queries.length ?? 0)];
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
            const pqListing = await this._pq.getListing(node.filePath);
            if (stale()) { return this._getChildren(node); }
            if (pqListing && pqListing.queries.length > 0) {
                pqNodes.push(this._pq.makeProjectFolderNode(node.filePath, pqListing.queries.length));
            }
        }

        if (modules.length === 0) {
            const hasVbaProject = await this._hasVbaProject(node.filePath);
            if (stale()) { return this._getChildren(node); }
            return [...pqNodes, ...rows.folders, buildEmptyNode(node.filePath, hasVbaProject)];
        }
        if (this._view !== 'folders' || failed) {
            return [...pqNodes, ...rows.folders, ...rows.modules];
        }
        const tree = this._folders.folderTreeOf(node.filePath, rows.modules);
        return [...pqNodes, ...rows.folders, ...this._folders.folderNodesOf(node.filePath, tree.folders), ...tree.modules];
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
        this._folders.deleteTree(projectNodeKey(filePath));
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
        this._pq.invalidate(filePath);
        this._moduleListVersions.set(projectKey, (this._moduleListVersions.get(projectKey) ?? 0) + 1);
        this._modulesListCache.delete(projectKey);
        this._modulesListLoads.delete(projectKey);
        this._projectRenderLoads.delete(projectKey);
        this._folders.deleteTree(projectKey);
    }

    private _invalidateSubListing(key: string): void {
        this._subListVersions.set(key, (this._subListVersions.get(key) ?? 0) + 1);
        this._subsListCache.delete(key);
        this._subsListLoads.delete(key);
        this._subNodes.delete(key);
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
        let uris: vscode.Uri[] | undefined;
        try {
            uris = await discoverProjectFileUris(() => this._disposed, isCurrent);
        } catch (err) {
            if (this._disposed) { return []; }
            if (!isCurrent()) {
                return this._getProjectFiles();
            }
            throw err;
        }
        if (this._disposed) { return []; }
        if (!uris) {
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
        this._protection.cancel(filePath);
        const cacheKey = projectNodeKey(filePath);
        const generation = this._generation;
        const version = this._moduleListVersions.get(cacheKey) ?? 0;
        const stale = (): boolean => generation !== this._generation
            || version !== (this._moduleListVersions.get(cacheKey) ?? 0);
        try {
            const cached = this._modulesListCache.get(cacheKey);
            if (cached) {
                this._protection.schedule(filePath);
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
                this._protection.schedule(filePath);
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
            this._protection.schedule(filePath);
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
            return [buildLoadErrorNode(filePath, undefined, err)];
        }
    }

    private async _getSubs(filePath: string, moduleName: string, moduleType?: string): Promise<XlideNode[]> {
        if (this._disposed) { return []; }
        this._protection.cancel(filePath);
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
                    this._protection.schedule(filePath);
                    return buildSubNodes(subs, filePath, moduleName, moduleType, this._memberSort);
                }
                if (superseded()) { return currentRows(); }
                this._subsListCache.set(cacheKey, subs);
            }
            // Built once and kept: treeView.reveal() matches the element it is
            // given against the ones the tree drew, so a fresh object per
            // render would leave the caret's own procedure unfindable.
            let cached = this._subNodes.get(cacheKey);
            if (!cached) {
                const nodes = buildSubNodes(subs, filePath, moduleName, moduleType, this._memberSort);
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
            this._protection.schedule(filePath);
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
            return [buildLoadErrorNode(filePath, moduleName, err)];
        }
    }

    private _refreshModuleExpansion(key: string | undefined, refreshParent = false): void {
        if (!key) { return; }
        this._moduleRenderVersions.set(key, (this._moduleRenderVersions.get(key) ?? 0) + 1);
        const node = this._moduleNodes.get(key);
        if (node) {
            this._emitter.fire(refreshParent ? this.getParent(node) : node);
        }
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
