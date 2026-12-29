// Dedicated XLIDE Outline TreeView provider.
//
// VS Code's built-in Outline view (DocumentSymbolProvider) only renders fixed
// SymbolKind integers and does not accept custom SVG icons or visibility badges.
// This provider backs the `xlide.outline` TreeView in the Explorer sidebar so
// active VBA modules show the exact same official-Codicon base glyphs, italic
// `fx` Functions, and green/amber/red padlock visibility overlays as the XLIDE
// Explorer tree across Excel, Word, PowerPoint, Access, VB6, and standalone
// VBA files.

import './uiI18nViewsCatalog';
import { disposeAll } from './util/disposables';
import { uiT } from './uiI18n';
import * as path from 'path';
import * as vscode from 'vscode';
import { isVbaDocument } from './xlideFileSystem';
import { decodePowerQueryUri, isPowerQueryDocument } from './powerQuery/pqFileSystem';
import { extractAppliedSteps } from './vba/powerQuery/sectionParser';
import {
    analysisSourceForDocument,
    moduleKindFromDocument,
    moduleNameFromDocument,
} from './vbaDocumentIdentity';
import { documentOutlineSymbolsForSource } from './vbaSymbolPresentation';
import {
    buildOutlineTree,
    findActiveOutlineNodeByLine,
    localizedPqStepCategory,
    outlineNodeTooltip,
    outlineSymbolIcon,
    type OutlineSortOrder,
    type VbaOutlineNode,
} from './vbaOutlineCore';
import { debounce } from './util/debounce';

const EDIT_REFRESH_DEBOUNCE_MS = 150;
/** Max child rows scrolled into view when an expanded member has many children or sits at the end. */
const EXPANDED_CHILD_SCROLL_CAP = 14;
/** Expanded members with at most this many children also scroll sibling lookahead below them. */
const COMPACT_EXPANDED_CHILDREN_LIMIT = 10;
/** Sibling rows revealed below the active item so it sits comfortably in the upper/middle viewport. */
const SIBLING_SCROLL_LOOKAHEAD = 10;

export class VbaOutlineProvider implements vscode.TreeDataProvider<VbaOutlineNode>, vscode.Disposable {
    private readonly _onDidChangeTreeData = new vscode.EventEmitter<VbaOutlineNode | undefined | void>();
    readonly onDidChangeTreeData = this._onDidChangeTreeData.event;

    private _treeView: vscode.TreeView<VbaOutlineNode> | undefined;
    private _sort: OutlineSortOrder = 'code';
    private _followCursor = true;
    private _autoExpandCollapse = true;

    private _activeDocumentUri: vscode.Uri | undefined;
    private _cachedKey: string | undefined;
    private _rootsVersion: number | undefined;
    private _roots: VbaOutlineNode[] = [];
    private _lastRevealedNodeId: string | undefined;
    private _activeExpandedNodeId: string | undefined;
    private readonly _expandedTopIds = new Set<string>();
    private readonly _collapsedRegionIds = new Set<string>();
    private readonly _nodeRenderVersions = new Map<string, number>();
    private _revealGeneration = 0;
    private _revealQueue: Promise<void> = Promise.resolve();
    private _dirty = true;
    private _disposed = false;

    private readonly _disposables: vscode.Disposable[] = [];
    private readonly _scheduleEditRefresh: (() => void) & { cancel: () => void };

    constructor(private readonly _assetRoot?: vscode.Uri) {
        const debounced = debounce(() => {
            if (!this._treeView?.visible) {
                this._dirty = true;
                return;
            }
            const editor = this._resolveTargetEditor();
            const prevRevealed = this._lastRevealedNodeId;
            this._refreshForEditor(editor, false);
            if (editor && this._followCursor && this._roots.length > 0) {
                const match = findActiveOutlineNodeByLine(this._roots, editor.selection.active.line);
                if (match && match.id !== prevRevealed) {
                    this._revealActiveCursor(editor);
                }
            }
        }, EDIT_REFRESH_DEBOUNCE_MS);
        this._scheduleEditRefresh = debounced;
    }

    get sortOrder(): OutlineSortOrder {
        return this._sort;
    }

    get followCursor(): boolean {
        return this._followCursor;
    }

    get autoExpandCollapse(): boolean {
        return this._autoExpandCollapse;
    }

    setSortOrder(sort: OutlineSortOrder): void {
        if (this._sort === sort) {
            return;
        }
        this._sort = sort;
        this._cachedKey = undefined;
        this._lastRevealedNodeId = undefined;
        if (!this._treeView?.visible) {
            this._dirty = true;
            return;
        }
        this._refreshForEditor(this._resolveTargetEditor(), true);
    }

    setFollowCursor(enabled: boolean): void {
        this._followCursor = enabled;
        if (!enabled) {
            this._activeExpandedNodeId = undefined;
            this._revealGeneration += 1;
            return;
        }
        if (this._treeView?.visible) {
            const editor = this._resolveTargetEditor();
            if (editor) {
                this._lastRevealedNodeId = undefined;
                this._revealActiveCursor(editor);
            }
        }
    }

    setAutoExpandCollapse(enabled: boolean): void {
        if (this._autoExpandCollapse === enabled) {
            return;
        }
        this._autoExpandCollapse = enabled;
        if (!enabled) {
            this._activeExpandedNodeId = undefined;
            return;
        }
        if (this._followCursor && this._treeView?.visible) {
            const editor = this._resolveTargetEditor();
            if (editor) {
                this._lastRevealedNodeId = undefined;
                this._revealActiveCursor(editor);
            }
        }
    }

    attachTreeView(treeView: vscode.TreeView<VbaOutlineNode>): void {
        this._treeView = treeView;

        this._disposables.push(
            treeView.onDidChangeVisibility((event) => {
                if (event.visible) {
                    const editor = this._resolveTargetEditor();
                    if (this._dirty) {
                        this._refreshForEditor(editor, true);
                    } else if (editor && this._followCursor) {
                        this._lastRevealedNodeId = undefined;
                        this._revealActiveCursor(editor);
                    }
                }
            }),
            treeView.onDidExpandElement((event) => {
                if (event.element.symbol.kind === 'region') {
                    this._collapsedRegionIds.delete(event.element.id);
                    return;
                }
                if (isAutoExpandableMember(event.element)) {
                    this._expandedTopIds.add(event.element.id);
                }
            }),
            treeView.onDidCollapseElement((event) => {
                if (event.element.symbol.kind === 'region') {
                    this._collapsedRegionIds.add(event.element.id);
                    return;
                }
                if (isAutoExpandableMember(event.element)) {
                    this._expandedTopIds.delete(event.element.id);
                    if (this._activeExpandedNodeId === event.element.id) {
                        this._activeExpandedNodeId = undefined;
                    }
                    if (this._lastRevealedNodeId === event.element.id) {
                        this._lastRevealedNodeId = undefined;
                    }
                }
            }),
            vscode.window.onDidChangeActiveTextEditor((editor) => {
                this._scheduleEditRefresh.cancel();
                const target = editor
                    ? (this._isSupportedOutlineDocument(editor.document) ? editor : undefined)
                    : this._findStillVisibleTrackedEditor();
                const sameTrackedDoc = !editor
                    && target !== undefined
                    && this._activeDocumentUri?.toString() === target.document.uri.toString();
                if (!sameTrackedDoc) {
                    this._lastRevealedNodeId = undefined;
                }
                if (!this._treeView?.visible) {
                    this._dirty = true;
                    return;
                }
                this._refreshForEditor(target, !sameTrackedDoc);
            }),
            vscode.workspace.onDidOpenTextDocument((document) => {
                if (!this._treeView?.visible) {
                    this._dirty = true;
                    return;
                }
                const active = vscode.window.activeTextEditor;
                if (active && active.document.uri.toString() === document.uri.toString() && this._isSupportedOutlineDocument(document)) {
                    this._lastRevealedNodeId = undefined;
                    this._refreshForEditor(active, true);
                }
            }),
            vscode.workspace.onDidChangeTextDocument((event) => {
                if (!this._activeDocumentUri) {
                    return;
                }
                if (event.document.uri.toString() !== this._activeDocumentUri.toString()) {
                    return;
                }
                if (event.contentChanges.length === 0) {
                    return;
                }
                if (!this._treeView?.visible) {
                    this._dirty = true;
                    return;
                }
                this._scheduleEditRefresh();
            }),
            vscode.workspace.onDidCloseTextDocument((document) => {
                if (this._activeDocumentUri?.toString() === document.uri.toString()) {
                    this._scheduleEditRefresh.cancel();
                    // setTextDocumentLanguage fires close+open for the same URI while the editor stays open.
                    const stillOpen = this._resolveTargetEditor();
                    if (stillOpen && stillOpen.document.uri.toString() === document.uri.toString()) {
                        this._cachedKey = undefined;
                        if (this._treeView?.visible) {
                            this._refreshForEditor(stillOpen, false);
                        } else {
                            this._dirty = true;
                        }
                        return;
                    }
                    this._activeDocumentUri = undefined;
                    this._cachedKey = undefined;
                    this._roots = [];
                    this._lastRevealedNodeId = undefined;
                    this._revealGeneration += 1;
                    this._resetExpansionState();
                    if (this._treeView?.visible) {
                        this._updateViewChrome(undefined);
                        this._onDidChangeTreeData.fire();
                    } else {
                        this._dirty = true;
                    }
                }
            }),
            vscode.window.onDidChangeTextEditorSelection((event) => {
                if (!this._followCursor || !this._treeView?.visible) {
                    return;
                }
                if (!this._activeDocumentUri) {
                    return;
                }
                if (event.textEditor.document.uri.toString() !== this._activeDocumentUri.toString()) {
                    return;
                }
                if (this._rootsVersion !== undefined && event.textEditor.document.version !== this._rootsVersion) {
                    return;
                }
                this._revealActiveCursor(event.textEditor);
            }),
        );

        if (treeView.visible) {
            this._refreshForEditor(this._resolveTargetEditor(), true);
        } else {
            this._dirty = true;
        }
    }

    refresh(): void {
        this._cachedKey = undefined;
        if (!this._treeView?.visible) {
            this._dirty = true;
            return;
        }
        this._refreshForEditor(this._resolveTargetEditor(), true);
    }

    getTreeItem(element: VbaOutlineNode): vscode.TreeItem {
        const isRegion = element.symbol.kind === 'region';
        const isAutoExpanded = !isRegion
            && isAutoExpandableMember(element)
            && element.children.length > 0
            && this._followCursor
            && this._autoExpandCollapse
            && element.id === this._activeExpandedNodeId;

        const collapsibleState = element.children.length === 0
            ? vscode.TreeItemCollapsibleState.None
            : isRegion
                ? (this._collapsedRegionIds.has(element.id)
                    ? vscode.TreeItemCollapsibleState.Collapsed
                    : vscode.TreeItemCollapsibleState.Expanded)
                : isAutoExpanded
                    ? vscode.TreeItemCollapsibleState.Expanded
                    : vscode.TreeItemCollapsibleState.Collapsed;

        const item = new vscode.TreeItem(element.symbol.name, collapsibleState);
        if (!isRegion && isAutoExpandableMember(element) && element.children.length > 0) {
            const version = this._nodeRenderVersions.get(element.id) ?? 0;
            item.id = version === 0 ? element.id : `${element.id}::v${version}`;
        } else {
            item.id = element.id;
        }
        item.description = element.symbol.detail;
        item.tooltip = outlineNodeTooltip(element);

        const iconSpec = outlineSymbolIcon(element.symbol);
        if (iconSpec.type === 'asset' && this._assetRoot) {
            item.iconPath = {
                light: vscode.Uri.joinPath(this._assetRoot, 'assets', 'icons', 'light', iconSpec.fileName),
                dark: vscode.Uri.joinPath(this._assetRoot, 'assets', 'icons', 'dark', iconSpec.fileName),
            };
        } else if (iconSpec.type === 'theme') {
            item.iconPath = iconSpec.colorId
                ? new vscode.ThemeIcon(iconSpec.icon, new vscode.ThemeColor(iconSpec.colorId))
                : new vscode.ThemeIcon(iconSpec.icon);
        } else {
            item.iconPath = new vscode.ThemeIcon('symbol-method');
        }

        if (this._activeDocumentUri) {
            item.command = {
                command: 'xlide.outline.revealSymbol',
                title: uiT('ui.views.outline.goToSymbolTitle'),
                arguments: [
                    this._activeDocumentUri,
                    element.nameLine,
                    element.nameCharacter,
                    element.nameEndLine,
                    element.nameEndCharacter,
                ],
            };
        }

        return item;
    }

    getChildren(element?: VbaOutlineNode): VbaOutlineNode[] {
        if (!element) {
            if (this._dirty) {
                this._rebuildForEditor(this._resolveTargetEditor());
            }
            return this._roots;
        }
        return element.children;
    }

    getParent(element: VbaOutlineNode): VbaOutlineNode | undefined {
        return element.parent;
    }

    dispose(): void {
        this._disposed = true;
        this._revealGeneration += 1;
        this._scheduleEditRefresh.cancel();
        this._onDidChangeTreeData.dispose();
        disposeAll(this._disposables);
        this._disposables.length = 0;
    }

    private _resetExpansionState(): void {
        this._activeExpandedNodeId = undefined;
        this._expandedTopIds.clear();
        this._collapsedRegionIds.clear();
        this._nodeRenderVersions.clear();
    }

    private _isSupportedOutlineDocument(doc: vscode.TextDocument): boolean {
        return isVbaDocument(doc) || isPowerQueryDocument(doc);
    }

    private _resolveTargetEditor(): vscode.TextEditor | undefined {
        const active = vscode.window.activeTextEditor;
        if (active) {
            return this._isSupportedOutlineDocument(active.document) ? active : undefined;
        }
        return this._findStillVisibleTrackedEditor();
    }

    private _findStillVisibleTrackedEditor(): vscode.TextEditor | undefined {
        if (!this._activeDocumentUri) {
            return vscode.window.visibleTextEditors.find((ed) => this._isSupportedOutlineDocument(ed.document));
        }
        const key = this._activeDocumentUri.toString();
        return vscode.window.visibleTextEditors.find(
            (ed) => ed.document.uri.toString() === key && this._isSupportedOutlineDocument(ed.document),
        );
    }

    private _rebuildForEditor(editor: vscode.TextEditor | undefined): boolean {
        this._dirty = false;
        if (!editor || !this._isSupportedOutlineDocument(editor.document)) {
            const changed = this._activeDocumentUri !== undefined || this._roots.length > 0;
            this._activeDocumentUri = undefined;
            this._cachedKey = undefined;
            this._roots = [];
            this._lastRevealedNodeId = undefined;
            this._revealGeneration += 1;
            this._resetExpansionState();
            this._updateViewChrome(undefined);
            return changed;
        }

        const document = editor.document;
        const previousUri = this._activeDocumentUri?.toString();
        const nextUri = document.uri.toString();
        const cacheKey = `${nextUri}@${document.version}:${this._sort}:${uiT('ui.views.outline.pqResultDetail', { category: '' })}:${uiT('ui.views.symbols.local')}:${uiT('ui.views.regions.untitled')}`;
        if (cacheKey === this._cachedKey) {
            this._updateViewChrome(document);
            return false;
        }

        if (previousUri !== nextUri) {
            this._resetExpansionState();
        }

        if (isPowerQueryDocument(document)) {
            const text = document.getText();
            const steps = extractAppliedSteps(text);
            const ordered = this._sort === 'name'
                ? [...steps].sort((a, b) => a.name.localeCompare(b.name))
                : this._sort === 'kind'
                    ? [...steps].sort((a, b) => a.category.localeCompare(b.category) || a.name.localeCompare(b.name))
                    : steps;
            const queryLabel = decodePowerQueryUri(document.uri)?.queryName ?? path.basename(document.fileName || document.uri.path);
            const roots: VbaOutlineNode[] = ordered.map((step, idx) => {
                const startPos = document.positionAt(step.startOffset);
                const endPos = document.positionAt(step.endOffset);
                const nameEndPos = document.positionAt(step.startOffset + step.rawName.length);
                const categoryLabel = localizedPqStepCategory(step.category);
                return {
                    id: `pq-step::${step.name}::${idx}`,
                    symbol: {
                        name: step.name,
                        detail: step.isResult
                            ? uiT('ui.views.outline.pqResultDetail', { category: categoryLabel })
                            : categoryLabel,
                        kind: step.isResult ? 'function' : 'localVariable',
                        moduleName: queryLabel,
                        nameSpan: { start: step.startOffset, end: step.startOffset + step.rawName.length },
                        fullSpan: { start: step.startOffset, end: step.endOffset },
                        children: [],
                    },
                    fullStartLine: startPos.line,
                    fullEndLine: endPos.line,
                    nameLine: startPos.line,
                    nameCharacter: startPos.character,
                    nameEndLine: nameEndPos.line,
                    nameEndCharacter: nameEndPos.character,
                    children: [],
                };
            });
            const sameStructure = previousUri === nextUri && outlineRootsEqual(this._roots, roots);
            this._activeDocumentUri = document.uri;
            this._cachedKey = cacheKey;
            this._roots = roots;
            this._pruneStaleExpansionIds();
            this._updateViewChrome(document);
            return !sameStructure;
        }

        const source = analysisSourceForDocument(document);
        const moduleName = moduleNameFromDocument(document);
        const moduleKind = moduleKindFromDocument(document);
        const symbols = documentOutlineSymbolsForSource(moduleName, moduleKind, source);
        const nextRoots = buildOutlineTree(symbols, source, this._sort);
        const sameStructure = previousUri === nextUri && outlineRootsEqual(this._roots, nextRoots);

        this._activeDocumentUri = document.uri;
        this._cachedKey = cacheKey;
        this._rootsVersion = document.version;
        this._roots = nextRoots;
        this._pruneStaleExpansionIds();
        this._updateViewChrome(document);
        return !sameStructure;
    }

    private _pruneStaleExpansionIds(): void {
        const liveIds = new Set<string>();
        const visit = (nodes: readonly VbaOutlineNode[]): void => {
            for (const node of nodes) {
                liveIds.add(node.id);
                if (node.children.length > 0) {
                    visit(node.children);
                }
            }
        };
        visit(this._roots);
        for (const id of this._expandedTopIds) {
            if (!liveIds.has(id)) {
                this._expandedTopIds.delete(id);
            }
        }
        for (const id of this._collapsedRegionIds) {
            if (!liveIds.has(id)) {
                this._collapsedRegionIds.delete(id);
            }
        }
        for (const id of this._nodeRenderVersions.keys()) {
            if (!liveIds.has(id)) {
                this._nodeRenderVersions.delete(id);
            }
        }
        if (this._activeExpandedNodeId && !liveIds.has(this._activeExpandedNodeId)) {
            this._activeExpandedNodeId = undefined;
        }
    }

    private _refreshForEditor(editor: vscode.TextEditor | undefined, revealCursor: boolean): void {
        const changed = this._rebuildForEditor(editor);
        if (changed) {
            this._onDidChangeTreeData.fire();
        }
        if (revealCursor && editor && this._followCursor && this._treeView?.visible) {
            this._revealActiveCursor(editor);
        }
    }

    private _updateViewChrome(document: vscode.TextDocument | undefined): void {
        if (!this._treeView) {
            return;
        }
        if (!document) {
            this._treeView.description = undefined;
            this._treeView.message = uiT('ui.views.outline.openDocumentMessage');
            return;
        }
        if (isPowerQueryDocument(document)) {
            const decoded = decodePowerQueryUri(document.uri);
            this._treeView.description = decoded?.queryName ?? path.basename(document.fileName || document.uri.path);
            this._treeView.message = this._roots.length === 0 ? uiT('ui.views.outline.noAppliedStepsMessage') : undefined;
            return;
        }
        this._treeView.description = moduleNameFromDocument(document);
        this._treeView.message = this._roots.length === 0 ? uiT('ui.views.outline.noSymbolsMessage') : undefined;
    }

    private _bumpNodeVersion(nodeId: string): void {
        this._nodeRenderVersions.set(nodeId, (this._nodeRenderVersions.get(nodeId) ?? 0) + 1);
    }

    private _revealActiveCursor(editor: vscode.TextEditor): void {
        if (!this._treeView?.visible || this._roots.length === 0) {
            return;
        }
        const activeLine = editor.selection.active.line;
        const match = findActiveOutlineNodeByLine(this._roots, activeLine);
        if (!match) {
            this._lastRevealedNodeId = undefined;
            return;
        }
        if (match.id === this._lastRevealedNodeId) {
            return;
        }
        this._lastRevealedNodeId = match.id;
        const siblings = match.parent ? match.parent.children : this._roots;
        const matchIndex = siblings.indexOf(match);

        const isRegionMatch = match.symbol.kind === 'region';
        const shouldExpand = !isRegionMatch && this._autoExpandCollapse && match.children.length > 0;
        if (this._autoExpandCollapse && !isRegionMatch) {
            let collapsedAny = false;
            const toCollapse = new Set<string>();
            if (this._activeExpandedNodeId && this._activeExpandedNodeId !== match.id) {
                toCollapse.add(this._activeExpandedNodeId);
            }
            for (const expandedId of this._expandedTopIds) {
                if (expandedId !== match.id) {
                    toCollapse.add(expandedId);
                }
            }
            for (const id of toCollapse) {
                this._expandedTopIds.delete(id);
                this._bumpNodeVersion(id);
                collapsedAny = true;
            }

            const nextExpandedId = shouldExpand ? match.id : undefined;
            this._activeExpandedNodeId = nextExpandedId;
            if (nextExpandedId) {
                this._expandedTopIds.add(nextExpandedId);
            }
            if (collapsedAny) {
                this._onDidChangeTreeData.fire();
            }
        }

        const generation = ++this._revealGeneration;
        const scrollTarget = this._scrollContextTarget(match, siblings, matchIndex, shouldExpand);
        this._revealQueue = this._revealQueue
            .then(() => this._performReveal(generation, match, shouldExpand, scrollTarget))
            .catch(() => undefined);
    }

    private _scrollContextTarget(
        match: VbaOutlineNode,
        siblings: readonly VbaOutlineNode[],
        matchIndex: number,
        shouldExpand: boolean,
    ): VbaOutlineNode | undefined {
        const hasFollowingSibling = matchIndex >= 0 && matchIndex + 1 < siblings.length;
        const followingSibling = hasFollowingSibling
            ? siblings[Math.min(siblings.length - 1, matchIndex + SIBLING_SCROLL_LOOKAHEAD)]
            : undefined;

        if (shouldExpand && match.children.length > 0) {
            if (followingSibling && followingSibling !== match && match.children.length <= COMPACT_EXPANDED_CHILDREN_LIMIT) {
                return followingSibling;
            }
            const tailIndex = Math.min(match.children.length - 1, EXPANDED_CHILD_SCROLL_CAP - 1);
            return match.children[tailIndex];
        }
        return followingSibling && followingSibling !== match ? followingSibling : undefined;
    }

    private async _performReveal(
        generation: number,
        match: VbaOutlineNode,
        shouldExpand: boolean,
        scrollTarget: VbaOutlineNode | undefined,
    ): Promise<void> {
        const stale = (): boolean => this._disposed || !this._treeView?.visible || generation !== this._revealGeneration;
        if (stale() || !this._treeView) {
            return;
        }
        try {
            await this._treeView.reveal(match, { select: true, focus: false, expand: shouldExpand });
            if (stale() || !scrollTarget) {
                return;
            }
            // VS Code's reveal() stops as soon as the target row touches the bottom
            // edge of the viewport, leaving expanded children (or upcoming siblings)
            // clipped below the fold. Revealing the tail child or lookahead sibling
            // scrolls those rows cleanly into view, then re-revealing match ensures
            // match stays selected and visible even in a short pane.
            await this._treeView.reveal(scrollTarget, { select: false, focus: false, expand: false });
            if (stale()) {
                return;
            }
            await this._treeView.reveal(match, { select: true, focus: false, expand: false });
        } catch {
            // Tree may have updated before reveal settled; safe to ignore.
        }
    }
}

function isAutoExpandableMember(node: VbaOutlineNode): boolean {
    if (node.symbol.kind === 'region') {
        return false;
    }
    return !node.parent || node.parent.symbol.kind === 'region';
}

function outlineNodesEqual(a: VbaOutlineNode, b: VbaOutlineNode): boolean {
    if (
        a.id !== b.id
        || a.symbol.name !== b.symbol.name
        || a.symbol.detail !== b.symbol.detail
        || a.symbol.kind !== b.symbol.kind
        || a.symbol.visibility !== b.symbol.visibility
        || a.fullStartLine !== b.fullStartLine
        || a.fullEndLine !== b.fullEndLine
        || a.nameLine !== b.nameLine
        || a.nameCharacter !== b.nameCharacter
        || a.nameEndLine !== b.nameEndLine
        || a.nameEndCharacter !== b.nameEndCharacter
        || a.children.length !== b.children.length
    ) {
        return false;
    }
    for (let i = 0; i < a.children.length; i++) {
        if (!outlineNodesEqual(a.children[i], b.children[i])) {
            return false;
        }
    }
    return true;
}

function outlineRootsEqual(left: readonly VbaOutlineNode[], right: readonly VbaOutlineNode[]): boolean {
    if (left.length !== right.length) {
        return false;
    }
    for (let i = 0; i < left.length; i++) {
        if (!outlineNodesEqual(left[i], right[i])) {
            return false;
        }
    }
    return true;
}

export async function revealOutlineSymbolInEditor(
    uri: vscode.Uri,
    startLine: number,
    startChar: number,
    endLine: number,
    endChar: number,
): Promise<void> {
    const start = new vscode.Position(startLine, startChar);
    const end = new vscode.Position(endLine, endChar);
    const range = new vscode.Range(start, end);

    const visible = vscode.window.visibleTextEditors.find(
        (ed) => ed.document.uri.toString() === uri.toString(),
    );
    const editor = visible
        ? await vscode.window.showTextDocument(visible.document, {
            viewColumn: visible.viewColumn,
            selection: range,
            preserveFocus: false,
        })
        : await vscode.window.showTextDocument(uri, {
            selection: range,
            preserveFocus: false,
        });

    editor.selection = new vscode.Selection(start, start);
    editor.revealRange(range, vscode.TextEditorRevealType.InCenterIfOutsideViewport);
}
