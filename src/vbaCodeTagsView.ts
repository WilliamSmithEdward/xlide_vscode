// Dedicated XLIDE Code Tags TreeView provider and tag navigation/copy commands
// (`xlide.tags`, `xlide.tags.revealTag`, `xlide.tags.cycleGroupMode`,
// `xlide.tags.toggleScope`, `xlide.tags.refresh`, `xlide.tags.copyLocation`,
// `xlide.tags.copyText`).

import './uiI18nViewsCatalog';
import './uiI18nCommandsCatalog';
import * as vscode from 'vscode';
import { onDidChangeUiLanguage, uiT } from './uiI18n';
import { debounce } from './util/debounce';
import { disposeAll } from './util/disposables';
import { moduleNameFromDocument } from './vbaDocumentIdentity';
import { revealOutlineSymbolInEditor } from './vbaOutlineView';
import {
    buildCodeTagsTree,
    codeTagIcon,
    codeTagNodeTooltip,
    formatCodeTagBadge,
    type CodeTagDocumentInput,
    type CodeTagsGroupMode,
    type CodeTagsViewScope,
    type CodeTagTreeNode,
} from './vbaCodeTagsCore';
import { isVbaDocument } from './xlideFileSystem';

const EDIT_REFRESH_DEBOUNCE_MS = 150;
const GROUP_MODE_CYCLE: readonly CodeTagsGroupMode[] = ['tag', 'module', 'flat'];

export class VbaCodeTagsProvider implements vscode.TreeDataProvider<CodeTagTreeNode>, vscode.Disposable {
    private readonly _onDidChangeTreeData = new vscode.EventEmitter<CodeTagTreeNode | undefined | void>();
    readonly onDidChangeTreeData = this._onDidChangeTreeData.event;

    private _treeView: vscode.TreeView<CodeTagTreeNode> | undefined;
    private _scope: CodeTagsViewScope = 'active';
    private _groupMode: CodeTagsGroupMode = 'tag';
    private _roots: CodeTagTreeNode[] = [];
    private _totalTags = 0;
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

    get scope(): CodeTagsViewScope {
        return this._scope;
    }

    get groupMode(): CodeTagsGroupMode {
        return this._groupMode;
    }

    setScope(scope: CodeTagsViewScope): void {
        if (this._scope === scope) {
            return;
        }
        this._scope = scope;
        void vscode.commands.executeCommand('setContext', 'xlide.tagsScope', scope);
        if (!this._treeView?.visible) {
            this._dirty = true;
            return;
        }
        this._rebuildAndFire();
    }

    toggleScope(): CodeTagsViewScope {
        const next: CodeTagsViewScope = this._scope === 'active' ? 'all' : 'active';
        this.setScope(next);
        return next;
    }

    setGroupMode(mode: CodeTagsGroupMode): void {
        if (this._groupMode === mode) {
            return;
        }
        this._groupMode = mode;
        void vscode.commands.executeCommand('setContext', 'xlide.tagsGroupMode', mode);
        if (!this._treeView?.visible) {
            this._dirty = true;
            return;
        }
        this._rebuildAndFire();
    }

    cycleGroupMode(): CodeTagsGroupMode {
        const idx = GROUP_MODE_CYCLE.indexOf(this._groupMode);
        const next = GROUP_MODE_CYCLE[(idx + 1) % GROUP_MODE_CYCLE.length];
        this.setGroupMode(next);
        return next;
    }

    refresh(): void {
        if (!this._treeView?.visible) {
            this._dirty = true;
            return;
        }
        this._rebuildAndFire();
    }

    attachTreeView(treeView: vscode.TreeView<CodeTagTreeNode>): void {
        this._treeView = treeView;
        void vscode.commands.executeCommand('setContext', 'xlide.tagsScope', this._scope);
        void vscode.commands.executeCommand('setContext', 'xlide.tagsGroupMode', this._groupMode);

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

    getTreeItem(element: CodeTagTreeNode): vscode.TreeItem {
        const collapsibleState = element.children.length > 0
            ? vscode.TreeItemCollapsibleState.Expanded
            : vscode.TreeItemCollapsibleState.None;

        const item = new vscode.TreeItem(element.label, collapsibleState);
        item.id = element.id;
        item.tooltip = codeTagNodeTooltip(element);

        if (element.kind === 'item' && element.entry) {
            const entry = element.entry;
            const iconSpec = codeTagIcon(entry.tag);
            item.iconPath = iconSpec.colorId
                ? new vscode.ThemeIcon(iconSpec.icon, new vscode.ThemeColor(iconSpec.colorId))
                : new vscode.ThemeIcon(iconSpec.icon);
            item.description = this._itemDescription(entry);
            item.contextValue = 'tag-item';
            item.command = {
                command: 'xlide.tags.revealTag',
                title: uiT('ui.views.tags.goToTagTitle'),
                arguments: [vscode.Uri.parse(entry.documentUri), entry.line, entry.column],
            };
            return item;
        }

        const count = element.count ?? element.children.length;
        item.description = count === 1
            ? uiT('ui.views.tags.summaryOne', { count })
            : uiT('ui.views.tags.summary', { count });

        if (element.kind === 'module') {
            item.iconPath = new vscode.ThemeIcon('file-code');
            item.contextValue = 'tag-module';
        } else if (element.kind === 'category') {
            item.iconPath = new vscode.ThemeIcon('folder');
            item.contextValue = 'tag-category';
        } else if (element.kind === 'subcategory') {
            item.iconPath = new vscode.ThemeIcon('tag');
            item.contextValue = 'tag-subcategory';
        } else {
            const iconSpec = codeTagIcon(element.tag ?? element.label);
            item.iconPath = iconSpec.colorId
                ? new vscode.ThemeIcon(iconSpec.icon, new vscode.ThemeColor(iconSpec.colorId))
                : new vscode.ThemeIcon(iconSpec.icon);
            item.contextValue = 'tag-group';
        }
        return item;
    }

    getChildren(element?: CodeTagTreeNode): CodeTagTreeNode[] {
        if (!element) {
            if (this._dirty) {
                this._rebuild();
            }
            return this._roots;
        }
        return element.children;
    }

    getParent(element: CodeTagTreeNode): CodeTagTreeNode | undefined {
        return element.parent;
    }

    dispose(): void {
        this._scheduleRefresh.cancel();
        this._onDidChangeTreeData.dispose();
        disposeAll(this._disposables);
        this._disposables.length = 0;
    }

    private _itemDescription(entry: NonNullable<CodeTagTreeNode['entry']>): string {
        const line = entry.line + 1;
        const badge = formatCodeTagBadge(entry);
        if (this._groupMode === 'module') {
            return `${badge} · ${uiT('ui.views.tags.lineLabel', { line })}`;
        }
        if (this._groupMode === 'flat') {
            return this._scope === 'all'
                ? `${badge} · ${entry.moduleName}:${line}`
                : `${badge} · ${uiT('ui.views.tags.lineLabel', { line })}`;
        }
        return this._scope === 'all'
            ? `${entry.moduleName}:${line}`
            : uiT('ui.views.tags.lineLabel', { line });
    }

    private _groupModeLabel(): string {
        if (this._groupMode === 'module') {
            return uiT('ui.views.tags.groupModeModule');
        }
        if (this._groupMode === 'flat') {
            return uiT('ui.views.tags.groupModeFlat');
        }
        return uiT('ui.views.tags.groupModeTag');
    }

    private _rebuildAndFire(): void {
        this._rebuild();
        this._onDidChangeTreeData.fire();
    }

    private _rebuild(): void {
        this._dirty = false;
        const docs = collectOpenVbaTagDocuments();
        const active = docs.find((doc) => doc.isActive);
        this._activeDocumentUri = active ? vscode.Uri.parse(active.uri) : undefined;
        const built = buildCodeTagsTree(docs, {
            scope: this._scope,
            groupMode: this._groupMode,
        });
        this._roots = built.roots;
        this._totalTags = built.totalTags;
        this._updateViewChrome(active);
    }

    private _updateViewChrome(active: CodeTagDocumentInput | undefined): void {
        if (!this._treeView) {
            return;
        }
        this._treeView.badge = this._totalTags > 0
            ? {
                value: this._totalTags,
                tooltip: this._totalTags === 1
                    ? uiT('ui.views.tags.summaryOne', { count: this._totalTags })
                    : uiT('ui.views.tags.summary', { count: this._totalTags }),
            }
            : undefined;

        const groupLabel = this._groupModeLabel();
        if (this._scope === 'all') {
            this._treeView.description = `${uiT('ui.views.tags.scopeAllDescription')} · ${groupLabel}`;
            this._treeView.message = this._roots.length === 0
                ? uiT('ui.views.tags.emptyAllMessage')
                : undefined;
            return;
        }

        if (!active) {
            this._treeView.description = undefined;
            this._treeView.message = uiT('ui.views.tags.openModuleMessage');
            return;
        }
        this._treeView.description = `${active.moduleName} · ${groupLabel}`;
        this._treeView.message = this._roots.length === 0
            ? uiT('ui.views.tags.emptyActiveMessage')
            : undefined;
    }
}

function collectOpenVbaTagDocuments(): CodeTagDocumentInput[] {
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

    const out: CodeTagDocumentInput[] = [];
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

/** Jumps to the line and column of a code tag in its VBA module. */
export async function revealCodeTagInEditor(
    uri: vscode.Uri,
    line: number,
    column: number,
): Promise<void> {
    await revealOutlineSymbolInEditor(uri, line, column, line, column);
}

/** Copies `ModuleName:Line` to the clipboard for a tag item. */
export async function copyCodeTagLocation(node?: CodeTagTreeNode): Promise<void> {
    if (!node || node.kind !== 'item' || !node.entry) {
        return;
    }
    const location = `${node.entry.moduleName}:${node.entry.line + 1}`;
    await vscode.env.clipboard.writeText(location);
    vscode.window.setStatusBarMessage(
        uiT('ui.commands.tags.copiedLocation', { location }),
        3000,
    );
}

/** Copies the formatted tag badge and text to the clipboard. */
export async function copyCodeTagText(node?: CodeTagTreeNode): Promise<void> {
    if (!node || node.kind !== 'item' || !node.entry) {
        return;
    }
    const badge = formatCodeTagBadge(node.entry);
    const value = node.entry.text.length > 0 ? `${badge}: ${node.entry.text}` : badge;
    await vscode.env.clipboard.writeText(value);
    vscode.window.setStatusBarMessage(
        uiT('ui.commands.tags.copiedText', { badge }),
        3000,
    );
}
