// Dedicated XLIDE Regions TreeView provider and region navigation/folding
// commands (`xlide.regions`, `xlide.foldAllRegions`, `xlide.unfoldAllRegions`,
// `xlide.goToRegion`, `xlide.surroundWithRegion`).

import './uiI18nViewsCatalog';
import './uiI18nCommandsCatalog';
import * as vscode from 'vscode';
import { onDidChangeUiLanguage, uiT } from './uiI18n';
import { debounce } from './util/debounce';
import { disposeAll } from './util/disposables';
import { moduleNameFromDocument } from './vbaDocumentIdentity';
import { revealOutlineSymbolInEditor } from './vbaOutlineView';
import {
    buildRegionTreeForDocuments,
    countRegionNodes,
    flattenRegionTree,
    minimumRegionIndent,
    regionLineCountText,
    regionNodeTooltip,
    type RegionDocumentInput,
    type RegionsViewScope,
    type VbaRegionTreeNode,
} from './vbaRegionsCore';
import { isVbaDocument } from './xlideFileSystem';

const EDIT_REFRESH_DEBOUNCE_MS = 150;

export class VbaRegionsProvider implements vscode.TreeDataProvider<VbaRegionTreeNode>, vscode.Disposable {
    private readonly _onDidChangeTreeData = new vscode.EventEmitter<VbaRegionTreeNode | undefined | void>();
    readonly onDidChangeTreeData = this._onDidChangeTreeData.event;

    private _treeView: vscode.TreeView<VbaRegionTreeNode> | undefined;
    private _scope: RegionsViewScope = 'active';
    private _roots: VbaRegionTreeNode[] = [];
    private _totalRegions = 0;
    private _activeDocumentUri: vscode.Uri | undefined;
    private _dirty = true;
    private readonly _disposables: vscode.Disposable[] = [];
    private readonly _scheduleRefresh: (() => void) & { cancel: () => void };

    constructor() {
        this._scheduleRefresh = debounce(() => {
            if (!this._treeView?.visible) {
                this._dirty = true;
                return;
            }
            this._rebuildAndFire();
        }, EDIT_REFRESH_DEBOUNCE_MS);
    }

    get scope(): RegionsViewScope {
        return this._scope;
    }

    setScope(scope: RegionsViewScope): void {
        if (this._scope === scope) {
            return;
        }
        this._scope = scope;
        void vscode.commands.executeCommand('setContext', 'xlide.regionsScope', scope);
        if (!this._treeView?.visible) {
            this._dirty = true;
            return;
        }
        this._rebuildAndFire();
    }

    toggleScope(): RegionsViewScope {
        const next: RegionsViewScope = this._scope === 'active' ? 'all' : 'active';
        this.setScope(next);
        return next;
    }

    refresh(): void {
        if (!this._treeView?.visible) {
            this._dirty = true;
            return;
        }
        this._rebuildAndFire();
    }

    attachTreeView(treeView: vscode.TreeView<VbaRegionTreeNode>): void {
        this._treeView = treeView;
        void vscode.commands.executeCommand('setContext', 'xlide.regionsScope', this._scope);

        this._disposables.push(
            treeView.onDidChangeVisibility((event) => {
                if (event.visible && this._dirty) {
                    this._rebuildAndFire();
                }
            }),
            vscode.window.onDidChangeActiveTextEditor(() => {
                this._scheduleRefresh.cancel();
                if (!this._treeView?.visible) {
                    this._dirty = true;
                    return;
                }
                this._rebuildAndFire();
            }),
            vscode.workspace.onDidOpenTextDocument((document) => {
                if (!isVbaDocument(document)) {
                    return;
                }
                if (!this._treeView?.visible) {
                    this._dirty = true;
                    return;
                }
                this._scheduleRefresh();
            }),
            vscode.workspace.onDidChangeTextDocument((event) => {
                if (event.contentChanges.length === 0 || !isVbaDocument(event.document)) {
                    return;
                }
                if (
                    this._scope === 'active' &&
                    this._activeDocumentUri &&
                    event.document.uri.toString() !== this._activeDocumentUri.toString()
                ) {
                    return;
                }
                if (!this._treeView?.visible) {
                    this._dirty = true;
                    return;
                }
                this._scheduleRefresh();
            }),
            vscode.workspace.onDidCloseTextDocument((document) => {
                if (!isVbaDocument(document)) {
                    return;
                }
                if (!this._treeView?.visible) {
                    this._dirty = true;
                    return;
                }
                this._rebuildAndFire();
            }),
            onDidChangeUiLanguage(() => {
                if (!this._treeView?.visible) {
                    this._dirty = true;
                    return;
                }
                this._rebuildAndFire();
            }),
        );

        if (treeView.visible) {
            this._rebuildAndFire();
        } else {
            this._dirty = true;
        }
    }

    getTreeItem(element: VbaRegionTreeNode): vscode.TreeItem {
        const collapsibleState = element.children.length > 0
            ? vscode.TreeItemCollapsibleState.Expanded
            : vscode.TreeItemCollapsibleState.None;

        const item = new vscode.TreeItem(element.label, collapsibleState);
        item.id = element.id;
        item.tooltip = regionNodeTooltip(element);

        if (element.kind === 'module') {
            const count = element.regionCount ?? countRegionNodes(element.children);
            item.description = count === 1
                ? uiT('ui.views.regions.summaryOne', { count })
                : uiT('ui.views.regions.summary', { count });
            item.iconPath = new vscode.ThemeIcon('file-code');
            item.contextValue = 'region-module';
            return item;
        }

        item.description = uiT('ui.views.regions.lineSpan', {
            start: element.startLine + 1,
            end: element.endLine + 1,
        });
        item.iconPath = new vscode.ThemeIcon('fold', new vscode.ThemeColor('symbolIcon.namespaceForeground'));
        item.contextValue = element.isActiveModule ? 'region-item-active' : 'region-item';
        item.command = {
            command: 'xlide.regions.revealRegion',
            title: uiT('ui.views.regions.goToRegionTitle'),
            arguments: [vscode.Uri.parse(element.documentUri), element.startLine],
        };
        return item;
    }

    getChildren(element?: VbaRegionTreeNode): VbaRegionTreeNode[] {
        if (!element) {
            if (this._dirty) {
                this._rebuild();
            }
            return this._roots;
        }
        return element.children;
    }

    getParent(element: VbaRegionTreeNode): VbaRegionTreeNode | undefined {
        return element.parent;
    }

    dispose(): void {
        this._scheduleRefresh.cancel();
        this._onDidChangeTreeData.dispose();
        disposeAll(this._disposables);
        this._disposables.length = 0;
    }

    private _rebuildAndFire(): void {
        this._rebuild();
        this._onDidChangeTreeData.fire();
    }

    private _rebuild(): void {
        this._dirty = false;
        const docs = collectOpenVbaRegionDocuments();
        const active = docs.find((doc) => doc.isActive);
        this._activeDocumentUri = active ? vscode.Uri.parse(active.uri) : undefined;
        const built = buildRegionTreeForDocuments(docs, this._scope, uiT('ui.views.regions.untitled'));
        this._roots = built.roots;
        this._totalRegions = built.totalRegions;
        this._updateViewChrome(active);
    }

    private _updateViewChrome(active: RegionDocumentInput | undefined): void {
        if (!this._treeView) {
            return;
        }
        this._treeView.badge = this._totalRegions > 0
            ? {
                value: this._totalRegions,
                tooltip: this._totalRegions === 1
                    ? uiT('ui.views.regions.summaryOne', { count: this._totalRegions })
                    : uiT('ui.views.regions.summary', { count: this._totalRegions }),
            }
            : undefined;

        if (this._scope === 'all') {
            this._treeView.description = uiT('ui.views.regions.scopeAllDescription');
            this._treeView.message = this._roots.length === 0
                ? uiT('ui.views.regions.emptyAllMessage')
                : undefined;
            return;
        }

        if (!active) {
            this._treeView.description = undefined;
            this._treeView.message = uiT('ui.views.regions.openModuleMessage');
            return;
        }
        this._treeView.description = active.moduleName;
        this._treeView.message = this._roots.length === 0
            ? uiT('ui.views.regions.emptyActiveMessage')
            : undefined;
    }
}

function collectOpenVbaRegionDocuments(): RegionDocumentInput[] {
    const activeEditor = vscode.window.activeTextEditor;
    const activeDoc = activeEditor && isVbaDocument(activeEditor.document)
        ? activeEditor.document
        : vscode.window.visibleTextEditors.find((ed) => isVbaDocument(ed.document))?.document;
    const activeUri = activeDoc?.uri.toString();

    const byUri = new Map<string, vscode.TextDocument>();
    for (const doc of vscode.workspace.textDocuments) {
        if (isVbaDocument(doc) && !doc.isClosed) {
            byUri.set(doc.uri.toString(), doc);
        }
    }
    if (activeDoc && !activeDoc.isClosed) {
        byUri.set(activeDoc.uri.toString(), activeDoc);
    }

    const out: RegionDocumentInput[] = [];
    for (const [uri, doc] of byUri) {
        out.push({
            uri,
            moduleName: moduleNameFromDocument(doc),
            text: doc.getText(),
            isActive: uri === activeUri,
        });
    }
    return out;
}

/** Jumps to the opening line of a VBA region and centers it if outside the viewport. */
export async function revealRegionInEditor(uri: vscode.Uri, startLine: number): Promise<void> {
    await revealOutlineSymbolInEditor(uri, startLine, 0, startLine, 0);
}

/** Folds all custom `'@Region` / `'#region` blocks in the active VBA editor. */
export async function runFoldAllVbaRegions(): Promise<void> {
    const editor = activeVbaEditorOrWarn();
    if (!editor) {
        return;
    }
    await vscode.commands.executeCommand('editor.foldAllMarkerRegions');
}

/** Unfolds all custom `'@Region` / `'#region` blocks in the active VBA editor. */
export async function runUnfoldAllVbaRegions(): Promise<void> {
    const editor = activeVbaEditorOrWarn();
    if (!editor) {
        return;
    }
    await vscode.commands.executeCommand('editor.unfoldAllMarkerRegions');
}

/** Toggles folding for a specific region row in the active editor. */
export async function runToggleFoldRegion(node?: VbaRegionTreeNode): Promise<void> {
    if (!node || node.kind !== 'region') {
        return;
    }
    const uri = vscode.Uri.parse(node.documentUri);
    await revealOutlineSymbolInEditor(uri, node.startLine, 0, node.startLine, 0);
    await vscode.commands.executeCommand('editor.toggleFold');
}

/** Opens a QuickPick listing all custom VBA regions across open modules and jumps to the picked region. */
export async function runGoToVbaRegion(): Promise<void> {
    const docs = collectOpenVbaRegionDocuments();
    const { roots } = buildRegionTreeForDocuments(docs, 'all', uiT('ui.views.regions.untitled'));
    const flat = flattenRegionTree(roots);
    if (flat.length === 0) {
        void vscode.window.showInformationMessage(uiT('ui.views.regions.noRegionsToJump'));
        return;
    }

    interface RegionPickItem extends vscode.QuickPickItem {
        readonly region: VbaRegionTreeNode;
    }
    const items: RegionPickItem[] = flat.map((region) => {
        const indent = region.depth > 0 ? `${'  '.repeat(Math.min(region.depth, 6))}` : '';
        return {
            label: `${indent}$(fold) ${region.label}`,
            description: `${region.moduleName} ${uiT('ui.views.regions.lineSpan', {
                start: region.startLine + 1,
                end: region.endLine + 1,
            })}`,
            detail: regionLineCountText(region.startLine, region.endLine),
            region,
        };
    });

    const picked = await vscode.window.showQuickPick(items, {
        placeHolder: uiT('ui.views.regions.quickPickPlaceholder'),
        matchOnDescription: true,
    });
    if (!picked) {
        return;
    }
    await revealRegionInEditor(vscode.Uri.parse(picked.region.documentUri), picked.region.startLine);
}

/** Wraps the active selection (or current line) in `'@Region <Name>` ... `'@End Region`. */
export async function runSurroundWithVbaRegion(): Promise<void> {
    const editor = activeVbaEditorOrWarn();
    if (!editor) {
        return;
    }

    const doc = editor.document;
    const sel = editor.selection;
    const startLine = sel.start.line;
    const endLine = sel.end.line > sel.start.line && sel.end.character === 0
        ? sel.end.line - 1
        : sel.end.line;

    const lines: string[] = [];
    for (let line = startLine; line <= endLine; line++) {
        lines.push(doc.lineAt(line).text);
    }

    const indent = minimumRegionIndent(lines);
    const eol = doc.eol === vscode.EndOfLine.CRLF ? '\r\n' : '\n';
    const replaceRange = new vscode.Range(
        startLine,
        0,
        endLine,
        doc.lineAt(endLine).text.length,
    );

    const snippet = new vscode.SnippetString();
    snippet.appendText(`${indent}'@Region `);
    snippet.appendPlaceholder('RegionName');
    snippet.appendText(`${eol}${lines.join(eol)}${eol}${indent}'@End Region`);
    await editor.insertSnippet(snippet, replaceRange);
}

/** Copies `{module}:{start}-{end}` for a region tree row to the clipboard. */
export async function runCopyRegionLocation(node?: VbaRegionTreeNode): Promise<void> {
    if (!node || node.kind !== 'region') {
        return;
    }
    const location = `${node.moduleName}:${node.startLine + 1}-${node.endLine + 1}`;
    await vscode.env.clipboard.writeText(location);
    void vscode.window.setStatusBarMessage(uiT('ui.views.regions.copiedLocation', { location }), 3000);
}

/** Copies the region's display label to the clipboard. */
export async function runCopyRegionName(node?: VbaRegionTreeNode): Promise<void> {
    if (!node || node.kind !== 'region') {
        return;
    }
    await vscode.env.clipboard.writeText(node.label);
    void vscode.window.setStatusBarMessage(uiT('ui.views.regions.copiedName', { name: node.label }), 3000);
}

function activeVbaEditorOrWarn(): vscode.TextEditor | undefined {
    const editor = vscode.window.activeTextEditor;
    if (!editor || !isVbaDocument(editor.document)) {
        void vscode.window.showWarningMessage(uiT('ui.commands.productivity.openModuleFirst'));
        return undefined;
    }
    return editor;
}
