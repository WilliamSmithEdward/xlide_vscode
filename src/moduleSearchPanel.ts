import * as vscode from 'vscode';
import type { CommandDeps } from './commands/shared';
import type { XlideNode } from './projectExplorer';
import { encodeModuleUri, decodeModuleUri, XLIDE_SCHEME } from './xlideFileSystem';
import { moduleIdentityKey, projectIdentityKey } from './projectIdentity';
import { workspaceUriFor } from './util/workspaceUris';
import { errorMessage } from './util/errors';
import { readExtensionTextAsset } from './extensionAssets';
import { escapeAttr, escapeHtml, randomNonce, scriptJson } from './webview/html';
import { webviewHeadHtml } from './webview/page';
import { getStarfallCss } from './webview/starfallCss';
import { renderLocalizedWebviewTemplate } from './webview/templates';
import { moduleSearchChangePreview, moduleSearchPreviewer, moduleSearchReplacement, validateModuleSearchMatches,
    type ModuleSearchMatch, type ModuleSearchQuery } from './moduleSearchModel';
import { hasActiveUiMessages, onDidChangeUiLanguage, uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

const MAX_MATCHES = 5000;
const MAX_MODULE_LENGTH = 2_000_000;
const MAX_SEARCH_LENGTH = 20_000_000;

interface Hit {
    id: number;
    uri: vscode.Uri;
    project: string;
    projectLabel: string;
    module: string;
    source: string;
    match: ModuleSearchMatch;
}

function documentKey(uri: vscode.Uri): string {
    if (uri.scheme === XLIDE_SCHEME) {
        const { projectPath, moduleName, face } = decodeModuleUri(uri);
        return JSON.stringify([projectIdentityKey(projectPath), moduleIdentityKey(moduleName), face ?? 'code']);
    }
    return projectIdentityKey(uri.toString());
}
export interface PlannedModule { doc: vscode.TextDocument; source: string; edits: Array<{ hit: Hit; text: string }> }

/** Apply only after preview/confirmation; VS Code owns undo and normal save behavior. */
export async function applyModuleSearchPlan(plan: readonly PlannedModule[]): Promise<void> {
    const edit = new vscode.WorkspaceEdit();
    for (const module of plan) {
        if (module.doc.isClosed || module.doc.getText() !== module.source) {
            throw new Error(uiT('ui.webviews.moduleSearch.moduleChangedAfterPreview'));
        }
        for (const { hit, text } of module.edits) {
            edit.replace(module.doc.uri, new vscode.Range(module.doc.positionAt(hit.match.start), module.doc.positionAt(hit.match.end)), text);
        }
    }
    if (!await vscode.workspace.applyEdit(edit)) { throw new Error(uiT('ui.webviews.moduleSearch.applyFailed')); }
}

/** All filesystem identities come from the tree/engine, never from webview messages. */
export class ModuleSearchPanel implements vscode.Disposable {
    private readonly panel: vscode.WebviewPanel;
    private readonly disposables: vscode.Disposable[] = [];
    private generation = 0;
    private previewGeneration = 0;
    private requestId = 0;
    private pending?: { id: number; resolve(value: unknown): void; reject(error: Error): void; timer: ReturnType<typeof setTimeout> };
    private hits: Hit[] = [];
    private plan: PlannedModule[] = [];
    private query?: ModuleSearchQuery;
    private lastScope?: string;
    private lastErrors: string[] = [];
    private incomplete = false;
    private busy = false;
    private pendingLanguageRefresh = false;
    private disposed = false;

    constructor(private readonly deps: CommandDeps, private readonly origin?: XlideNode) {
        this.panel = vscode.window.createWebviewPanel('xlide.moduleSearch', uiT('ui.webviews.moduleSearch.panelTitle'),
            vscode.ViewColumn.Beside, { enableScripts: true, localResourceRoots: [], retainContextWhenHidden: true });
        this.panel.webview.html = renderModuleSearchHtml();
        this.disposables.push(
            this.panel.webview.onDidReceiveMessage(message => {
                void this.receive(message).catch(error => {
                    if (!this.disposed) { this.send({ type: 'error', text: errorMessage(error) }); }
                });
            }),
            this.panel.onDidDispose(() => this.dispose()),
            onDidChangeUiLanguage(() => this.refreshLanguage()),
        );
    }

    private refreshLanguage(): void {
        if (this.disposed) {
            return;
        }
        this.panel.title = uiT('ui.webviews.moduleSearch.panelTitle');
        if (this.busy) {
            this.pendingLanguageRefresh = true;
            return;
        }
        this.pendingLanguageRefresh = false;
        this.plan = [];
        this.previewGeneration++;
        this.panel.webview.html = renderModuleSearchHtml();
    }

    private send(message: object): void { if (!this.disposed) { void this.panel.webview.postMessage(message); } }

    private invalidate(): void {
        this.generation++;
        this.previewGeneration++;
        this.hits = [];
        this.plan = [];
        this.query = undefined;
        this.lastScope = undefined;
        this.lastErrors = [];
        this.busy = false;
        const pending = this.pending;
        this.pending = undefined;
        if (pending) { clearTimeout(pending.timer); pending.reject(new Error(uiT('ui.webviews.moduleSearch.searchCancelled'))); }
        this.send({ type: 'resetWorker' });
    }

    dispose(): void {
        if (this.disposed) { return; }
        this.disposed = true;
        this.invalidate();
        for (const disposable of this.disposables.splice(0)) { disposable.dispose(); }
        this.panel.dispose();
    }

    private async receive(message: unknown): Promise<void> {
        if (!message || typeof message !== 'object') { return; }
        const m = message as Record<string, unknown>;
        if (m.type === 'matched' && m.id === this.pending?.id) {
            const pending = this.pending!;
            this.pending = undefined;
            clearTimeout(pending.timer);
            if (typeof m.error === 'string') { pending.reject(new Error(m.error)); }
            else { pending.resolve(m.result); }
            return;
        }
        if (m.type === 'ready') {
            this.send({ type: 'scope', project: this.origin?.filePath ?? '', module: this.origin?.moduleName ?? '',
                projectAvailable: !!this.origin?.filePath, moduleAvailable: !!this.origin?.moduleName,
                selected: this.lastScope ?? (this.origin?.moduleName ? 'module' : this.origin?.filePath ? 'project' : 'all') });
            if (!this.busy && this.query) {
                this.send({ type: 'restoreQuery', query: this.query });
                if (this.hits.length > 0) {
                    const previewers = new Map<string, ReturnType<typeof moduleSearchPreviewer>>();
                    const rows = this.hits.map(hit => {
                        const key = `${hit.project}\0${hit.module}`;
                        let preview = previewers.get(key);
                        if (!preview) {
                            preview = moduleSearchPreviewer(hit.source);
                            previewers.set(key, preview);
                        }
                        return { id: hit.id, project: hit.projectLabel, projectPath: hit.project, module: hit.module, ...preview(hit.match) };
                    });
                    this.send({ type: 'results', rows });
                }
                this.send({ type: 'done', count: this.hits.length, incomplete: this.incomplete, errors: this.lastErrors });
            }
        } else if (m.type === 'invalidate') {
            this.invalidate();
        } else if (m.type === 'stop') {
            this.invalidate();
            this.send({ type: 'stopped' });
        } else if (m.type === 'replacementChanged') {
            this.plan = [];
            this.previewGeneration++;
        } else if (m.type === 'search') {
            await this.search(m);
        } else if (!this.busy && m.type === 'open' && Number.isInteger(m.id)) {
            const hit = this.hits.find(hit => hit.id === m.id);
            if (!hit) { return; }
            const doc = await vscode.workspace.openTextDocument(hit.uri);
            if (doc.getText() !== hit.source) { throw new Error(uiT('ui.webviews.moduleSearch.moduleChangedBeforeNavigate')); }
            const range = new vscode.Range(doc.positionAt(hit.match.start), doc.positionAt(hit.match.end));
            await vscode.window.showTextDocument(doc, { selection: range, preview: true });
        } else if (!this.busy && m.type === 'preview' && typeof m.replacement === 'string') {
            if (m.replacement.length > 100_000) { throw new Error(uiT('ui.webviews.moduleSearch.replacementTooLong')); }
            await this.preview(m.ids, m.replacement, m.all === true);
        } else if (!this.busy && m.type === 'apply') {
            await this.apply();
        }
    }

    private match(text: string, query: ModuleSearchQuery, limit: number): Promise<unknown> {
        return new Promise((resolve, reject) => {
            const id = ++this.requestId;
            const timer = setTimeout(() => {
                if (this.pending?.id !== id) { return; }
                this.pending = undefined;
                this.send({ type: 'resetWorker' });
                reject(new Error(uiT('ui.webviews.moduleSearch.matchTimeout')));
            }, 2000);
            this.pending = { id, resolve, reject, timer };
            this.send({ type: 'match', id, text, query, limit });
        });
    }

    private async search(message: Record<string, unknown>): Promise<void> {
        this.invalidate();
        const generation = this.generation;
        const current = () => generation === this.generation && !this.disposed;
        if (typeof message.pattern !== 'string' || !message.pattern || message.pattern.length > 1024) {
            throw new Error(uiT('ui.webviews.moduleSearch.invalidPatternLength'));
        }
        const query: ModuleSearchQuery = { pattern: message.pattern, regex: message.regex === true,
            matchCase: message.matchCase === true, wholeWord: message.wholeWord === true };
        const scope = message.scope;
        if (!['all', 'project', 'module'].includes(String(scope))) { throw new Error(uiT('ui.webviews.moduleSearch.chooseScope')); }
        const projects = (await this.deps.explorer.getChildren()).filter(
            node => node.kind === 'project' && !/\.xlsx$/i.test(node.filePath),
        );
        if (!current()) { return; }
        const originProjectKey = this.origin?.filePath ? projectIdentityKey(this.origin.filePath) : undefined;
        const targets = scope === 'all'
            ? projects
            : projects.filter(p => originProjectKey !== undefined && projectIdentityKey(p.filePath) === originProjectKey);
        if (!targets.length || (scope === 'module' && !this.origin?.moduleName)) { throw new Error(uiT('ui.webviews.moduleSearch.noMatchingTarget')); }
        this.query = query;
        this.lastScope = String(scope);
        this.busy = true;
        this.incomplete = false;
        this.send({ type: 'busy' });
        const errors: string[] = [];
        let length = 0;
        const openDocsByKey = new Map<string, vscode.TextDocument>();
        for (const doc of vscode.workspace.textDocuments) {
            try { openDocsByKey.set(documentKey(doc.uri), doc); } catch { /* ignore non-module URIs */ }
        }
        try {
            for (const project of targets) {
                if (!current() || this.hits.length >= MAX_MATCHES) { break; }
                try {
                    const modules = await this.deps.bridge.call<Array<{ name: string; filePath?: string }>>('listModules', { path: project.filePath });
                    for (const module of modules) {
                        if (!current()) { return; }
                        if (scope === 'module' && (!this.origin?.moduleName || moduleIdentityKey(module.name) !== moduleIdentityKey(this.origin.moduleName))) { continue; }
                        let uri = module.filePath ? workspaceUriFor(module.filePath) : encodeModuleUri(project.filePath, module.name);
                        const open = openDocsByKey.get(documentKey(uri));
                        if (open) { uri = open.uri; }
                        const source = open ? open.getText() : Buffer.from(module.filePath
                            ? await vscode.workspace.fs.readFile(uri) : await this.deps.fsProvider.readFile(uri)).toString('utf8');
                        if (!current()) { return; }
                        length += source.length;
                        if (source.length > MAX_MODULE_LENGTH || length > MAX_SEARCH_LENGTH) {
                            throw new Error(uiT('ui.webviews.moduleSearch.sizeLimitReached'));
                        }
                        const remaining = MAX_MATCHES - this.hits.length;
                        if (remaining <= 0) { this.incomplete = true; break; }
                        const response = await this.match(source, query, remaining) as { matches?: unknown; limitHit?: unknown };
                        if (!current()) { return; }
                        const matches = validateModuleSearchMatches(source, response?.matches, remaining);
                        if (response.limitHit === true) { this.incomplete = true; }
                        if (!matches.length) { continue; }
                        const preview = moduleSearchPreviewer(source);
                        const rows = matches.map(match => {
                            const hit: Hit = { id: this.hits.length, uri, project: project.filePath, projectLabel: project.label, module: module.name, source, match };
                            this.hits.push(hit);
                            return { id: hit.id, project: project.label, projectPath: project.filePath, module: module.name, ...preview(match) };
                        });
                        this.send({ type: 'results', rows });
                    }
                } catch (error) {
                    if (!current()) { return; }
                    this.incomplete = true;
                    errors.push(`${project.label}: ${errorMessage(error)}`);
                }
            }
            if (this.hits.length >= MAX_MATCHES) { this.incomplete = true; }
            if (current()) { this.lastErrors = errors; this.send({ type: 'done', count: this.hits.length, incomplete: this.incomplete, errors }); }
        } finally {
            if (current()) { this.busy = false; }
            if (this.pendingLanguageRefresh && !this.busy && !this.disposed) { this.refreshLanguage(); }
        }
    }

    private async preview(ids: unknown, replacement: string, all: boolean): Promise<void> {
        if (!this.query) { throw new Error(uiT('ui.webviews.moduleSearch.searchFirst')); }
        if (all && this.incomplete) { throw new Error(uiT('ui.webviews.moduleSearch.searchIncomplete')); }
        if (!all && (!Array.isArray(ids) || ids.length > MAX_MATCHES || !ids.every(Number.isInteger))) {
            throw new Error(uiT('ui.webviews.moduleSearch.selectMatches'));
        }
        const wanted = new Set(all ? this.hits.map(h => h.id) : ids as number[]);
        const hits = this.hits.filter(hit => wanted.has(hit.id));
        if (!hits.length || hits.length !== wanted.size) { throw new Error(uiT('ui.webviews.moduleSearch.selectCurrentMatches')); }
        const generation = this.generation;
        const previewGeneration = ++this.previewGeneration;
        this.busy = true;
        this.plan = [];
        try {
            const plan = new Map<string, PlannedModule>();
            const rows = [];
            let size = 0;
            for (const hit of hits) {
                const key = hit.uri.toString();
                let module = plan.get(key);
                if (!module) {
                    await this.deps.bridge.call('ensureProjectAccess', { path: hit.project });
                    const doc = await vscode.workspace.openTextDocument(hit.uri);
                    if (doc.getText() !== hit.source) {
                        throw new Error(uiT('ui.webviews.moduleSearch.namedModuleChanged', { moduleName: hit.module }));
                    }
                    module = { doc, source: hit.source, edits: [] };
                    plan.set(key, module);
                }
                if (generation !== this.generation || previewGeneration !== this.previewGeneration || !this.query) { return; }
                const text = moduleSearchReplacement(hit.source, hit.match, replacement, this.query.regex, MAX_SEARCH_LENGTH - size);
                size += text.length;
                if (size > MAX_SEARCH_LENGTH) { throw new Error(uiT('ui.webviews.moduleSearch.replacementSizeLimit')); }
                module.edits.push({ hit, text });
                rows.push({ id: hit.id, ...moduleSearchChangePreview(hit.source, hit.match, text) });
            }
            if (generation !== this.generation || previewGeneration !== this.previewGeneration) { return; }
            this.plan = [...plan.values()];
            this.send({ type: 'preview', rows, count: hits.length, modules: this.plan.length });
        } finally {
            if (generation === this.generation) { this.busy = false; this.send({ type: 'idle', hasPreview: this.plan.length > 0 }); }
            if (this.pendingLanguageRefresh && !this.busy && !this.disposed) { this.refreshLanguage(); }
        }
    }

    private async apply(): Promise<void> {
        if (!this.plan.length) { throw new Error(uiT('ui.webviews.moduleSearch.previewFirst')); }
        const plan = this.plan;
        const generation = this.generation;
        this.busy = true;
        try {
            const count = plan.reduce((sum, module) => sum + module.edits.length, 0);
            const confirmButton = uiT('ui.webviews.moduleSearch.confirmApplyButton');
            const answer = await vscode.window.showWarningMessage(
                uiT('ui.webviews.moduleSearch.confirmApplyMessage', { count, moduleCount: plan.length }),
                { modal: true },
                confirmButton,
            );
            if (answer !== confirmButton || generation !== this.generation || this.plan !== plan) { return; }
            await applyModuleSearchPlan(plan);
            this.invalidate();
            this.send({ type: 'applied', count });
        } finally {
            if (generation === this.generation) { this.busy = false; this.send({ type: 'idle', hasPreview: this.plan.length > 0 }); }
            if (this.pendingLanguageRefresh && !this.busy && !this.disposed) { this.refreshLanguage(); }
        }
    }
}

export function renderModuleSearchHtml(): string {
    const nonce = randomNonce();
    const worker = readExtensionTextAsset('assets/webview/moduleSearchWorker.js');
    const ui = localizeModuleSearchScript(readExtensionTextAsset('assets/webview/moduleSearch.js'));
    return renderLocalizedWebviewTemplate({
        assetRelativePath: 'assets/webview/moduleSearch.html',
        substitutions: { nonce },
        slots: {
            head: webviewHeadHtml(nonce, uiT('ui.webviews.moduleSearch.panelTitle'), { workerSrc: 'blob:' }),
            css: getStarfallCss(),
            worker: scriptJson(worker),
            script: ui,
        },
        transformLocalizedHtml: localizeModuleSearchHtml,
    });
}

function localizeModuleSearchHtml(html: string): string {
    if (!hasActiveUiMessages()) {
        return html;
    }
    const replacements: ReadonlyArray<readonly [string, string]> = [
        ['<title>XLIDE Find / Replace</title>', `<title>${escapeHtml(uiT('ui.webviews.moduleSearch.panelTitle'))}</title>`],
        ['<h1>Find / Replace in XLIDE</h1>', `<h1>${escapeHtml(uiT('ui.webviews.moduleSearch.heading'))}</h1>`],
        ['<label for="scope">Search in</label>', `<label for="scope">${escapeHtml(uiT('ui.webviews.moduleSearch.searchIn'))}</label>`],
        ['>All projects in the XLIDE tree</option>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.scopeAll'))}</option>`],
        ['>Selected project</option>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.scopeProject'))}</option>`],
        ['>Selected module</option>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.scopeModule'))}</option>`],
        ['placeholder="Find" aria-label="Find"', `placeholder="${escapeAttr(uiT('ui.webviews.moduleSearch.findPlaceholder'))}" aria-label="${escapeAttr(uiT('ui.webviews.moduleSearch.findPlaceholder'))}"`],
        ['<button id="search">Search</button>', `<button id="search">${escapeHtml(uiT('ui.webviews.moduleSearch.searchButton'))}</button>`],
        ['<button id="stop" disabled>Stop</button>', `<button id="stop" disabled>${escapeHtml(uiT('ui.webviews.moduleSearch.stopButton'))}</button>`],
        ['>Match case</label>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.matchCase'))}</label>`],
        ['>Whole word</label>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.wholeWord'))}</label>`],
        ['>Regular expression</label>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.regex'))}</label>`],
        ['placeholder="Replace with" aria-label="Replace with"', `placeholder="${escapeAttr(uiT('ui.webviews.moduleSearch.replaceWithPlaceholder'))}" aria-label="${escapeAttr(uiT('ui.webviews.moduleSearch.replaceWithPlaceholder'))}"`],
        ['>Select all</button>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.selectAll'))}</button>`],
        ['>Clear selection</button>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.clearSelection'))}</button>`],
        ['>Preview selected</button>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.previewSelected'))}</button>`],
        ['>Preview Replace All</button>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.previewReplaceAll'))}</button>`],
        ['>Apply preview</button>', `>${escapeHtml(uiT('ui.webviews.moduleSearch.applyPreview'))}</button>`],
        [
            '>Edits use normal Save / Auto Save settings. Use Undo to revert.</span>',
            `>${escapeHtml(uiT('ui.webviews.moduleSearch.saveHint'))}</span>`,
        ],
        [
            '>Includes unopened modules and unsaved editor text.</div>',
            `>${escapeHtml(uiT('ui.webviews.moduleSearch.initialStatus'))}</div>`,
        ],
        ['aria-label="Search results"', `aria-label="${escapeAttr(uiT('ui.webviews.moduleSearch.resultsAria'))}"`],
    ];
    let out = html;
    for (const [target, replacement] of replacements) {
        out = out.replace(target, () => replacement);
    }
    return out;
}

function localizeModuleSearchScript(js: string): string {
    if (!hasActiveUiMessages()) {
        return js;
    }
    const jsLiteral = (key: string): string => scriptJson(uiT(key));
    const replacements: ReadonlyArray<readonly [string, string]> = [
        [
            "const previewSelectedLabel = 'Preview selected'",
            `const previewSelectedLabel = ${jsLiteral('ui.webviews.moduleSearch.previewSelected')}`,
        ],
        ["'Search again to update results.'", jsLiteral('ui.webviews.moduleSearch.searchAgainStatus')],
        [": 'Selected project'", `: ${jsLiteral('ui.webviews.moduleSearch.scopeProject')}`],
        [": 'Selected module'", `: ${jsLiteral('ui.webviews.moduleSearch.scopeModule')}`],
        ["'Searching\u2026'", jsLiteral('ui.webviews.moduleSearch.searchingStatus')],
        ["'Preview replacement'", jsLiteral('ui.webviews.moduleSearch.previewOne')],
        ["['before', 'Before', '\u2212']", `['before', ${jsLiteral('ui.webviews.moduleSearch.before')}, '\u2212']`],
        ["['after', 'After', '+']", `['after', ${jsLiteral('ui.webviews.moduleSearch.after')}, '+']`],
        ["'(insertion point)' : '(deleted)'", `${jsLiteral('ui.webviews.moduleSearch.insertionPoint')} : ${jsLiteral('ui.webviews.moduleSearch.deleted')}`],
        ["'Surrounding context shortened.'", jsLiteral('ui.webviews.moduleSearch.contextShortened')],
        ["'Search stopped. Run Search to refresh.'", jsLiteral('ui.webviews.moduleSearch.stoppedStatus')],
    ];
    let out = js;
    for (const [target, replacement] of replacements) {
        out = out.replace(target, () => replacement);
    }
    return out;
}
