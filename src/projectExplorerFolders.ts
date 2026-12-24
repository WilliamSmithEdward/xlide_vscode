import { buildFolderTree, folderPathChain, type FolderTree, type FolderTreeFolder } from './folderTree';
import {
    folderNodeKey,
    parentFolderPath,
    projectNodeKey,
    sameOrder,
    type XlideNode,
} from './projectExplorerItems';

/**
 * Manages `@Folder` hierarchy caches, stable folder nodes, and accordion/manual
 * folder expansion state for the Project Explorer tree.
 */
export class ProjectExplorerFolderLayout {
    private readonly _folderNodes = new Map<string, XlideNode>(); // key: folderNodeKey
    private readonly _folderRenderVersions = new Map<string, number>();
    private readonly _folderTrees = new Map<string, {
        tree: FolderTree<XlideNode>;
        foldersByPath: Map<string, FolderTreeFolder<XlideNode>>;
    }>();
    // Folders the editor's own module opened, and the ones the user opened or
    // shut by hand, which outrank it until the attention genuinely moves.
    private _openFolderKeys = new Set<string>();
    private readonly _manualFolderStates = new Map<string, boolean>();
    // The folders VS Code shows open, by whatever hand: a reveal's, the
    // user's, the editor's. A fold has to reach every one of them, not only
    // the ones the two sets above remember, or a folder a reveal opened after
    // they let go of it keeps its state through every redraw.
    private readonly _expandedFolderKeys = new Set<string>();
    private _activeFolderChain: string[] = [];

    clear(): void {
        this._folderNodes.clear();
        this._folderTrees.clear();
    }

    dispose(): void {
        this._openFolderKeys.clear();
        this._manualFolderStates.clear();
        this._expandedFolderKeys.clear();
    }

    allNodes(): IterableIterator<XlideNode> {
        return this._folderNodes.values();
    }

    hasTree(projectKey: string): boolean {
        return this._folderTrees.has(projectKey);
    }

    deleteTree(projectKey: string): void {
        this._folderTrees.delete(projectKey);
    }

    getFolderNode(filePath: string, folder: string): XlideNode | undefined {
        return this._folderNodes.get(folderNodeKey(filePath, folder));
    }

    getParent(
        node: XlideNode,
        getProjectNode: (projectKey: string) => XlideNode | undefined,
    ): XlideNode | undefined {
        const parent = parentFolderPath(node.folder ?? '');
        return parent
            ? this._folderNodes.get(folderNodeKey(node.filePath, parent))
            : getProjectNode(projectNodeKey(node.filePath));
    }

    renderVersion(filePath: string, folder: string): number {
        return this._folderRenderVersions.get(folderNodeKey(filePath, folder)) ?? 0;
    }

    /** Whether a folder node renders expanded, by hand or by the editor. */
    isOpen(node: XlideNode): boolean {
        const key = folderNodeKey(node.filePath, node.folder ?? '');
        return this._manualFolderStates.get(key) ?? this._openFolderKeys.has(key);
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
    followTo(filePath: string, folder: string | undefined): boolean {
        const chain = folderPathChain(folder).map((step) => folderNodeKey(filePath, step));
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

    /**
     * Record a folder the user opened or shut themselves. It holds that state
     * until the editor moves to a module in a different folder.
     */
    notifyExpansion(node: XlideNode, expanded: boolean): void {
        if (node.kind !== 'folder') { return; }
        this._manualFolderStates.set(folderNodeKey(node.filePath, node.folder ?? ''), expanded);
    }

    /**
     * What VS Code reports for a folder row, whoever opened or shut it. A
     * reveal under way when the tree let go of its folders (a tab switch
     * leaves no editor active for a moment, which folds everything) opens
     * them again in the view alone; noted here, the next move folds them.
     */
    noteExpanded(node: XlideNode, expanded: boolean): void {
        if (node.kind !== 'folder') { return; }
        const key = folderNodeKey(node.filePath, node.folder ?? '');
        if (expanded) {
            this._expandedFolderKeys.add(key);
        } else {
            this._expandedFolderKeys.delete(key);
        }
    }

    /**
     * Fold every folder, in every project. Returns true when any folder render
     * version changed and the tree should fire a redraw.
     */
    collapseAll(): boolean {
        if (this._openFolderKeys.size === 0 && this._manualFolderStates.size === 0 && this._expandedFolderKeys.size === 0) {
            return false;
        }
        const touched = new Set([...this._openFolderKeys, ...this._manualFolderStates.keys(), ...this._expandedFolderKeys]);
        this._activeFolderChain = [];
        this._openFolderKeys.clear();
        this._manualFolderStates.clear();
        this._expandedFolderKeys.clear();
        return this._bumpFolderVersions(touched);
    }

    /**
     * The project's folder layout, built once per module listing. Derived
     * state: refresh() clears it along with the listing it came from.
     */
    folderTreeOf(filePath: string, modules: XlideNode[]): FolderTree<XlideNode> {
        const key = projectNodeKey(filePath);
        let layout = this._folderTrees.get(key);
        if (!layout) {
            layout = { tree: buildFolderTree(modules), foldersByPath: new Map() };
            this._folderTrees.set(key, layout);
            this._registerFolderNodes(filePath, layout.tree.folders, layout.foldersByPath);
        }
        return layout.tree;
    }

    /** One folder in a project's layout, found by its dotted path. */
    folderIn(filePath: string, wanted: string): FolderTree<XlideNode> | undefined {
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
    folderNodesOf(
        filePath: string,
        folders: readonly FolderTreeFolder<XlideNode>[],
    ): XlideNode[] {
        return folders.map((folder) => this._folderNodes.get(folderNodeKey(filePath, folder.path))!);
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

    /** New render ids for the folders whose expansion changed. */
    private _bumpFolderVersions(keys: Iterable<string>): boolean {
        let any = false;
        for (const key of keys) {
            this._folderRenderVersions.set(key, (this._folderRenderVersions.get(key) ?? 0) + 1);
            any = true;
        }
        return any;
    }
}
