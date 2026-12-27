// Desktop inline Git blame controller for both plain VBA files on disk
// (`.bas`, `.cls`, `.frm`) and virtual `xlide-vba://` modules stored inside
// binary Office containers (`.xlsm`, `.xlsb`, `.docm`, `.pptm`, `.accdb`).

import './uiI18nCommandsCatalog';
import * as vscode from 'vscode';
import {
    GitUnavailableError,
    gitFileHistory,
    gitFileIsTracked,
    gitFileRef,
    type GitCommit,
} from './gitFileHistory';
import { gitModuleCompareDeps, type GitModuleCompareDeps } from './gitModuleCompare';
import { isVb6ProjectPath } from './macroContainerUi';
import type { ProjectEngine } from './projectEngine';
import { onDidChangeUiLanguage, uiT } from './uiI18n';
import { evictOldest } from './util/boundedMap';
import { debounce } from './util/debounce';
import { disposeAll } from './util/disposables';
import { errorMessage } from './util/errors';
import {
    alignLinesWithBaseBlame,
    computeHistoryBlameBaseline,
    formatBlameHint,
    formatBlameHover,
    parseGitBlamePorcelain,
    type BlameFormatLabels,
    type BlameReading,
    type HistoryCommitSnapshot,
} from './vbaGitBlameCore';
import { registerXlideCommand } from './xlideCommandRegistration';
import { XLIDE_SCHEME, decodeModuleUri, isVbaDocument } from './xlideFileSystem';

const MAX_VIRTUAL_BLAME_COMMITS = 30;
const REVISION_SNAPSHOT_CACHE_LIMIT = 60;
const EDIT_REALIGN_DEBOUNCE_MS = 180;

interface CachedBaseline {
    readonly headLines: readonly string[];
    readonly headRows: readonly import('./vbaGitBlameCore').BlameRow[];
    readonly truncatedHistory: boolean;
}

class VbaGitBlameController implements vscode.Disposable {
    private readonly _decorationType: vscode.TextEditorDecorationType;
    private readonly _enabledUris = new Set<string>();
    private readonly _baselines = new Map<string, CachedBaseline>();
    private readonly _revisionModuleCache = new Map<string, Map<string, string>>();
    private readonly _pendingLoads = new Map<string, number>();
    private _loadGeneration = 0;
    private readonly _disposables: vscode.Disposable[] = [];
    private readonly _scheduleRealign: (() => void) & { cancel: () => void };

    constructor(private readonly _deps: GitModuleCompareDeps) {
        this._decorationType = vscode.window.createTextEditorDecorationType({
            after: {
                color: new vscode.ThemeColor('editorCodeLens.foreground'),
                fontStyle: 'italic',
                margin: '0 0 0 2.5em',
            },
            rangeBehavior: vscode.DecorationRangeBehavior.ClosedOpen,
        });

        this._scheduleRealign = debounce(() => {
            this._reapplyAllVisible();
        }, EDIT_REALIGN_DEBOUNCE_MS);

        this._disposables.push(
            this._decorationType,
            vscode.window.onDidChangeActiveTextEditor((editor) => {
                this._updateActiveContext(editor);
                if (editor && this._enabledUris.has(editor.document.uri.toString())) {
                    this._applyToEditor(editor);
                }
            }),
            vscode.window.onDidChangeVisibleTextEditors((editors) => {
                for (const editor of editors) {
                    if (this._enabledUris.has(editor.document.uri.toString())) {
                        this._applyToEditor(editor);
                    }
                }
            }),
            vscode.workspace.onDidChangeTextDocument((event) => {
                if (event.contentChanges.length === 0) {
                    return;
                }
                const uriKey = event.document.uri.toString();
                if (!this._enabledUris.has(uriKey)) {
                    return;
                }
                this._scheduleRealign();
            }),
            vscode.workspace.onDidSaveTextDocument((document) => {
                const uriKey = document.uri.toString();
                if (!this._enabledUris.has(uriKey)) {
                    return;
                }
                this._baselines.delete(uriKey);
                void this._loadAndApply(document);
            }),
            vscode.workspace.onDidCloseTextDocument((document) => {
                const uriKey = document.uri.toString();
                this._enabledUris.delete(uriKey);
                this._baselines.delete(uriKey);
                this._pendingLoads.delete(uriKey);
                this._updateActiveContext(vscode.window.activeTextEditor);
            }),
            onDidChangeUiLanguage(() => {
                this._reapplyAllVisible();
            }),
        );

        this._updateActiveContext(vscode.window.activeTextEditor);
    }

    isEnabledFor(uri: vscode.Uri): boolean {
        return this._enabledUris.has(uri.toString());
    }

    async toggleForActiveEditor(): Promise<void> {
        const editor = vscode.window.activeTextEditor;
        if (!editor || !isVbaDocument(editor.document)) {
            void vscode.window.showWarningMessage(uiT('ui.commands.gitBlame.openVbaModule'));
            return;
        }
        const uriKey = editor.document.uri.toString();
        if (this._enabledUris.has(uriKey)) {
            this._enabledUris.delete(uriKey);
            this._baselines.delete(uriKey);
            this._pendingLoads.delete(uriKey);
            this._clearEditorsForUri(uriKey);
            this._updateActiveContext(vscode.window.activeTextEditor);
            vscode.window.setStatusBarMessage(uiT('ui.commands.gitBlame.disabled'), 2500);
            return;
        }

        this._enabledUris.add(uriKey);
        this._updateActiveContext(vscode.window.activeTextEditor);
        await this._loadAndApply(editor.document, true);
    }

    dispose(): void {
        this._scheduleRealign.cancel();
        this._enabledUris.clear();
        this._baselines.clear();
        this._revisionModuleCache.clear();
        this._pendingLoads.clear();
        disposeAll(this._disposables);
        this._disposables.length = 0;
    }

    private _labels(): BlameFormatLabels {
        return {
            uncommitted: uiT('ui.commands.gitBlame.uncommitted'),
            uncommittedHover: uiT('ui.commands.gitBlame.uncommittedHover'),
            commitLabel: uiT('ui.commands.gitBlame.commitLabel'),
            authorLabel: uiT('ui.commands.gitBlame.authorLabel'),
            dateLabel: uiT('ui.commands.gitBlame.dateLabel'),
            truncatedNote: uiT('ui.commands.gitBlame.truncatedHistoryNote', {
                limit: MAX_VIRTUAL_BLAME_COMMITS,
            }),
        };
    }

    private _updateActiveContext(editor: vscode.TextEditor | undefined): void {
        const active = Boolean(editor && this._enabledUris.has(editor.document.uri.toString()));
        void vscode.commands.executeCommand('setContext', 'xlide.gitBlameActive', active);
    }

    private _clearEditorsForUri(uriKey: string): void {
        for (const editor of vscode.window.visibleTextEditors) {
            if (editor.document.uri.toString() === uriKey) {
                editor.setDecorations(this._decorationType, []);
            }
        }
    }

    private _reapplyAllVisible(): void {
        for (const editor of vscode.window.visibleTextEditors) {
            if (this._enabledUris.has(editor.document.uri.toString())) {
                this._applyToEditor(editor);
            }
        }
    }

    private async _loadAndApply(document: vscode.TextDocument, announce = false): Promise<void> {
        const uriKey = document.uri.toString();
        const generation = ++this._loadGeneration;
        this._pendingLoads.set(uriKey, generation);

        const reading = await vscode.window.withProgress(
            {
                location: vscode.ProgressLocation.Window,
                title: uiT('ui.commands.gitBlame.loading'),
            },
            () => this._readBlameBaseline(document),
        );

        if (
            this._pendingLoads.get(uriKey) !== generation ||
            !this._enabledUris.has(uriKey) ||
            document.isClosed
        ) {
            return;
        }

        if (reading.kind !== 'ok') {
            this._enabledUris.delete(uriKey);
            this._baselines.delete(uriKey);
            this._clearEditorsForUri(uriKey);
            this._updateActiveContext(vscode.window.activeTextEditor);
            if (announce) {
                if (reading.kind === 'notInRepo') {
                    void vscode.window.showInformationMessage(uiT('ui.commands.gitBlame.notInRepo'));
                } else if (reading.kind === 'untracked') {
                    void vscode.window.showInformationMessage(uiT('ui.commands.gitBlame.untracked'));
                } else {
                    void vscode.window.showWarningMessage(
                        uiT('ui.commands.gitBlame.unavailable', { detail: reading.detail }),
                    );
                }
            }
            return;
        }

        this._baselines.set(uriKey, {
            headLines: reading.headLines,
            headRows: reading.headRows,
            truncatedHistory: Boolean(reading.truncatedHistory),
        });

        for (const editor of vscode.window.visibleTextEditors) {
            if (editor.document.uri.toString() === uriKey) {
                this._applyToEditor(editor);
            }
        }

        if (announce) {
            vscode.window.setStatusBarMessage(uiT('ui.commands.gitBlame.enabled'), 2500);
        }
    }

    private _applyToEditor(editor: vscode.TextEditor): void {
        const baseline = this._baselines.get(editor.document.uri.toString());
        if (!baseline) {
            return;
        }
        const rows = alignLinesWithBaseBlame(
            baseline.headLines,
            baseline.headRows,
            editor.document.getText(),
        );
        const labels = this._labels();
        const decorations: vscode.DecorationOptions[] = [];

        for (let lineIdx = 0; lineIdx < rows.length && lineIdx < editor.document.lineCount; lineIdx++) {
            const line = editor.document.lineAt(lineIdx);
            const row = rows[lineIdx];
            const hoverMarkdown = new vscode.MarkdownString(
                formatBlameHover(row, labels, { truncatedHistory: baseline.truncatedHistory }),
            );
            const hint = line.isEmptyOrWhitespace ? '' : formatBlameHint(row, labels);
            const endPos = line.range.end;
            decorations.push({
                range: new vscode.Range(endPos, endPos),
                hoverMessage: hoverMarkdown,
                renderOptions: hint
                    ? { after: { contentText: hint } }
                    : undefined,
            });
        }

        editor.setDecorations(this._decorationType, decorations);
    }

    private async _readBlameBaseline(document: vscode.TextDocument): Promise<BlameReading> {
        try {
            if (document.uri.scheme === XLIDE_SCHEME) {
                return await this._readVirtualModuleBlame(document.uri);
            }
            if (document.uri.scheme === 'file') {
                return await this._readDiskFileBlame(document.uri.fsPath);
            }
            return { kind: 'notInRepo' };
        } catch (err) {
            if (err instanceof GitUnavailableError) {
                return { kind: 'unavailable', detail: err.message };
            }
            return { kind: 'unavailable', detail: errorMessage(err) };
        }
    }

    private async _readDiskFileBlame(filePath: string): Promise<BlameReading> {
        const git = this._deps.git;
        const ref = await gitFileRef(filePath, git);
        if (!ref) {
            return { kind: 'notInRepo' };
        }
        if (!(await gitFileIsTracked(ref, git))) {
            return { kind: 'untracked' };
        }
        const result = await git.run(
            ['blame', '--porcelain', 'HEAD', '--', ref.relativePath],
            ref.root,
        );
        if (result.code !== 0) {
            const stderr = result.stderr.trim();
            if (/no such path|unknown revision|ambiguous argument/i.test(stderr)) {
                return { kind: 'untracked' };
            }
            return { kind: 'unavailable', detail: stderr || `git blame exited with code ${result.code}` };
        }
        const parsed = parseGitBlamePorcelain(result.stdout.toString('utf8'));
        return {
            kind: 'ok',
            headLines: parsed.lines,
            headRows: parsed.rows,
        };
    }

    private async _readVirtualModuleBlame(uri: vscode.Uri): Promise<BlameReading> {
        let projectPath: string;
        let moduleName: string;
        try {
            ({ projectPath, moduleName } = decodeModuleUri(uri));
        } catch {
            return { kind: 'notInRepo' };
        }

        // VB6 projects store their modules as plain files on disk; blame the file directly if possible.
        if (isVb6ProjectPath(projectPath)) {
            const current = await this._deps.currentModules(projectPath);
            const matched = current.find((mod) => mod.name.toLowerCase() === moduleName.toLowerCase());
            if (matched?.filePath) {
                return this._readDiskFileBlame(matched.filePath);
            }
        }

        const git = this._deps.git;
        const ref = await gitFileRef(projectPath, git);
        if (!ref) {
            return { kind: 'notInRepo' };
        }
        if (!(await gitFileIsTracked(ref, git))) {
            return { kind: 'untracked' };
        }

        const fetched = await gitFileHistory(ref, git, MAX_VIRTUAL_BLAME_COMMITS + 1);
        if (fetched.length === 0) {
            return { kind: 'untracked' };
        }

        const truncatedHistory = fetched.length > MAX_VIRTUAL_BLAME_COMMITS;
        const windowNewestFirst = truncatedHistory
            ? fetched.slice(0, MAX_VIRTUAL_BLAME_COMMITS)
            : fetched;
        const commitsOldestFirst = [...windowNewestFirst].reverse();
        const moduleKey = moduleName.toLowerCase();

        const snapshots: HistoryCommitSnapshot[] = [];
        for (const commit of commitsOldestFirst) {
            const modulesAtCommit = await this._cachedModulesAtRevision(projectPath, ref, commit);
            snapshots.push({
                commit,
                source: modulesAtCommit?.get(moduleKey),
            });
        }

        const baseline = computeHistoryBlameBaseline(snapshots);
        return {
            kind: 'ok',
            headLines: baseline.headLines,
            headRows: baseline.headRows,
            truncatedHistory,
        };
    }

    private async _cachedModulesAtRevision(
        projectPath: string,
        ref: { root: string; relativePath: string },
        commit: GitCommit,
    ): Promise<Map<string, string> | undefined> {
        const cacheKey = `${ref.root}|${ref.relativePath}|${commit.hash}`;
        const cached = this._revisionModuleCache.get(cacheKey);
        if (cached) {
            return cached;
        }
        const modules = await this._deps.modulesAtRevision(projectPath, ref, commit.hash);
        if (!modules) {
            return undefined;
        }
        const byLowerName = new Map<string, string>();
        for (const mod of modules) {
            byLowerName.set(mod.name.toLowerCase(), mod.source);
        }
        evictOldest(this._revisionModuleCache, REVISION_SNAPSHOT_CACHE_LIMIT);
        this._revisionModuleCache.set(cacheKey, byLowerName);
        return byLowerName;
    }
}

export function registerVbaGitBlameCommands(
    bridge: ProjectEngine,
    deps: GitModuleCompareDeps = gitModuleCompareDeps(bridge),
): vscode.Disposable[] {
    const controller = new VbaGitBlameController(deps);
    return [
        controller,
        registerXlideCommand('xlide.toggleGitBlame', () => controller.toggleForActiveEditor()),
    ];
}
