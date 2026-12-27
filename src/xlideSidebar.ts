import './uiI18nViewsCatalog';
import { safePostWebviewMessage } from './webview/panelRegistry';
import { getActiveUiLanguage, getActiveUiTextDirection, uiT } from './uiI18n';
import { workspaceFiles } from './util/workspaceFiles';
import { workspaceUriFor } from './util/workspaceUris';
import { findMacroContainerFiles, onDidChangeXlideIgnore } from './macroContainerDiscovery';
import { MACRO_CONTAINER_GLOB } from './macroContainerUi';
import * as path from 'path';
import * as vscode from 'vscode';
import {
    isProjectSettingsError,
    readProjectSettings,
    settingsPathForProject,
} from './projectSettings';
import { registerXlideCommand } from './xlideCommandRegistration';
import { sameProjectPath, XLIDE_SCHEME } from './xlideFileSystem';
import { resolveProjectTarget, SELECTED_PROJECT_STATE_KEY, storeSelectedProject } from './projectTarget';
import { AGENT_INSTRUCTIONS } from './agentInstructions';
import {
    setXlideGlobalSettingValue,
    xlideAgentMirrorMcpEditsFromConfig,
    xlideGlobalSettingManifest,
    xlideLanguageFromConfig,
} from './globalSettings';
import {
    buildXlideSidebarModel,
    type XlideSidebarActiveProject,
    type XlideSidebarCommand,
    type XlideSidebarNode,
    type XlideSidebarProjectChoice,
} from './xlideSidebarModel';
import { measurePerformance, startPerformanceTrace } from './performanceTrace';
import { escapeAttr, escapeHtml, randomNonce, scriptJson } from './webview/html';
import { webviewHeadHtml } from './webview/page';
import { sf, sfSlot } from './webview/sf';
import { getStarfallCss } from './webview/starfallCss';
import { errorMessage } from './util/errors';
import { fileExists } from './util/fs';
import { debounce } from './util/debounce';

interface XlideSidebarOptions {
    workspaceState?: vscode.Memento;
    /** Fired whenever the sidebar view is (re)shown, e.g. to lazy-start the backend. */
    onDidBecomeVisible?: () => void;
    /**
     * Whether this build mirrors the MCP server's edits, so the Agent
     * Instructions dialog offers the toggle. A browser has no port to listen on.
     */
    offersMcpEditMirror?: boolean;
}

/** What the page draws for the toggle: its state, or nothing where it is not offered. */
interface XlideSidebarPageOptions {
    mcpEditMirror?: boolean;
}

interface XlideSidebarRegistration {
    disposables: vscode.Disposable[];
    refresh(): void;
}

class XlideSidebarProvider implements vscode.WebviewViewProvider {
    private _view: vscode.WebviewView | undefined;
    private _refreshVersion = 0;
    private _selectedProjectPath: string | undefined;
    private _lastSelectionSource: XlideSidebarActiveProject['selectionSource'] | undefined;
    private _lastRenderedModelJson: string | undefined;
    private _projectFilesPromise: Promise<vscode.Uri[]> | undefined;

    constructor(private readonly _options: XlideSidebarOptions = {}) {
        this._selectedProjectPath = _options.workspaceState?.get<string>(SELECTED_WORKBOOK_KEY);
    }

    refresh(): void {
        void this._render().catch(() => { /* logged/traced in _render */ });
    }

    /** Drops the cached workspace project scan; the next render re-globs. */
    invalidateProjectFiles(): void {
        this._projectFilesPromise = undefined;
    }

    /**
     * An editor change only affects the model when an XLIDE editor became
     * active or the displayed project was derived from the active editor.
     */
    shouldRefreshForActiveEditorChange(editor: vscode.TextEditor | undefined): boolean {
        return editor?.document.uri.scheme === XLIDE_SCHEME ||
            this._lastSelectionSource === 'activeEditor';
    }

    private _renderDirty = false;

    resolveWebviewView(view: vscode.WebviewView): void {
        this._view = view;
        this._lastRenderedModelJson = undefined;
        this._renderDirty = false;
        view.webview.options = { enableScripts: true, localResourceRoots: [] };
        const msgSub = view.webview.onDidReceiveMessage((message: unknown) => {
            void this._handleMessage(message).catch(() => { /* prevent unhandled rejection */ });
        });
        const visSub = view.onDidChangeVisibility?.(() => {
            if (this._view === view && view.visible) {
                this._options.onDidBecomeVisible?.();
                if (this._renderDirty) {
                    this._renderDirty = false;
                    this.refresh();
                }
            }
        });
        view.onDidDispose?.(() => {
            msgSub?.dispose?.();
            visSub?.dispose?.();
            if (this._view === view) {
                this._view = undefined;
                this._renderDirty = false;
            }
        });
        this._options.onDidBecomeVisible?.();
        this.refresh();
    }

    private _projectFiles(): Promise<vscode.Uri[]> {
        this._projectFilesPromise ??= projectFiles();
        return this._projectFilesPromise;
    }

    private async _model(): Promise<XlideSidebarNode[]> {
        const projects = await this._projectFiles();
        const selectedProjectPath = await this._validSelectedProjectPath(projects);
        const activeProject = await activeProjectContext(projects, selectedProjectPath);
        this._lastSelectionSource = activeProject?.selectionSource;
        return buildXlideSidebarModel({
            projectChoices: projectChoices(projects),
            activeProject,
            language: xlideLanguageFromConfig(vscode.workspace.getConfiguration('xlide')).value,
        });
    }

    private async _render(): Promise<void> {
        const trace = startPerformanceTrace('sidebar.render');
        if (!this._view || this._view.visible === false) {
            this._renderDirty = Boolean(this._view);
            trace.end('ok', 'hidden');
            return;
        }
        this._renderDirty = false;
        const version = ++this._refreshVersion;
        try {
            const model = await this._model();
            if (version !== this._refreshVersion || !this._view) {
                trace.end('superseded');
                return;
            }
            const modelJson = `${getActiveUiLanguage()}:${getActiveUiTextDirection()}:${JSON.stringify(model)}`;
            if (modelJson === this._lastRenderedModelJson) {
                trace.end('ok', 'unchanged');
                return;
            }
            this._lastRenderedModelJson = modelJson;
            // The toggle's state is not part of the model: a model that changes
            // redraws the whole page, which would close the dialog under the
            // click that turned it. It is posted to the page instead.
            this._view.webview.html = renderXlideSidebarHtml(model, { mcpEditMirror: this._mcpEditMirror() });
            trace.end('ok', `${model.length} nodes`);
        } catch (err) {
            trace.end('failed');
            throw err;
        }
    }

    /** The mirroring setting, or undefined where this build does not offer it. */
    private _mcpEditMirror(): boolean | undefined {
        if (!this._options.offersMcpEditMirror) {
            return undefined;
        }
        return xlideAgentMirrorMcpEditsFromConfig(vscode.workspace.getConfiguration('xlide')).value;
    }

    /** Tells the page what the mirroring setting is now, and whether a change to it failed. */
    async postMcpEditMirror(failed = false): Promise<void> {
        const enabled = this._mcpEditMirror();
        if (enabled === undefined) {
            return;
        }
        await safePostWebviewMessage(this._view?.webview, { type: 'mcpEditMirror', enabled, failed });
    }

    private async _handleMessage(message: unknown): Promise<void> {
        if (!message || typeof message !== 'object') {
            return;
        }
        const payload = message as {
            type?: unknown;
            command?: unknown;
            arguments?: unknown;
            filePath?: unknown;
            language?: unknown;
            url?: unknown;
            enabled?: unknown;
        };
        if (payload.type === 'selectLanguage') {
            if (typeof payload.language === 'string') {
                await setXlideGlobalSettingValue(
                    vscode.workspace.getConfiguration('xlide'),
                    'language',
                    payload.language,
                );
            }
            return;
        }
        if (payload.type === 'selectProject') {
            await this._selectProject(typeof payload.filePath === 'string' ? payload.filePath : undefined);
            return;
        }
        // The same setting the settings page shows; the page hears back
        // through the configuration change, or here when the write failed.
        if (payload.type === 'setMcpEditMirror') {
            if (typeof payload.enabled !== 'boolean' || this._mcpEditMirror() === undefined) {
                return;
            }
            try {
                await setXlideGlobalSettingValue(vscode.workspace.getConfiguration('xlide'), 'agent.mirrorMcpEdits', payload.enabled);
            } catch {
                await this.postMcpEditMirror(true);
            }
            return;
        }
        // The dialog shows the same text, but what is copied is the host's own.
        if (payload.type === 'copyAgentInstructions') {
            let copied = true;
            try {
                await vscode.env.clipboard.writeText(AGENT_INSTRUCTIONS);
            } catch {
                copied = false;
            }
            await safePostWebviewMessage(this._view?.webview, { type: copied ? 'agentInstructionsCopied' : 'agentInstructionsCopyFailed' });
            return;
        }
        if (payload.type !== 'runCommand' || typeof payload.command !== 'string') {
            return;
        }
        // Trust-boundary hardening: the webview is a distinct security context, so
        // never forward an arbitrary command id from a postMessage payload. Only
        // XLIDE's own commands plus the settings command the sidebar model emits
        // (xlideSidebarModel.ts) are allowed.
        if (!payload.command.startsWith('xlide.') && payload.command !== 'workbench.action.openSettings') {
            return;
        }
        const args = Array.isArray(payload.arguments) ? payload.arguments : [];
        await vscode.commands.executeCommand(payload.command, ...args);
    }

    private async _selectProject(filePath: string | undefined): Promise<void> {
        const projects = await this._projectFiles();
        const project = filePath
            ? findProject(projects, filePath)
            : undefined;
        if (filePath && !project) {
            vscode.window.showWarningMessage(uiT('ui.views.sidebar.fileNoLongerAvailable'));
        }
        await this._setSelectedProjectPath(project?.fsPath);
        this.refresh();
    }

    private async _validSelectedProjectPath(projects: readonly vscode.Uri[]): Promise<string | undefined> {
        if (!this._selectedProjectPath) {
            return undefined;
        }
        const project = findProject(projects, this._selectedProjectPath);
        if (project) {
            return project.fsPath;
        }
        await this._setSelectedProjectPath(undefined);
        return undefined;
    }

    private async _setSelectedProjectPath(filePath: string | undefined): Promise<void> {
        this._selectedProjectPath = filePath;
        await storeSelectedProject(this._options.workspaceState, filePath);
    }
}

// The key itself lives with the ladder that reads it, so a keybinding
// resolving the target sees the same pick this sidebar wrote.
const SELECTED_WORKBOOK_KEY = SELECTED_PROJECT_STATE_KEY;

const NON_LANGUAGE_XLIDE_CONFIG_KEYS = Object.keys(xlideGlobalSettingManifest())
    .filter((key) => key !== 'xlide.language' && key !== 'xlide.agent.mirrorMcpEdits');

function registerXlideSidebar(options: XlideSidebarOptions = {}): XlideSidebarRegistration {
    const provider = new XlideSidebarProvider(options);
    // No retainContextWhenHidden: webview.html always carries the latest model,
    // so a re-shown sidebar rebuilds for free.
    const view = vscode.window.registerWebviewViewProvider('xlide.sidebar', provider);
    const scheduleRefresh = debounce(() => provider.refresh(), 200);
    const projectFilesChanged = () => {
        provider.invalidateProjectFiles();
        scheduleRefresh();
    };

    const disposables = [
        view,
        scheduleRefresh,
        vscode.workspace.onDidChangeConfiguration((event) => {
            if (!event.affectsConfiguration('xlide')) {
                return;
            }
            const mirrorChanged = event.affectsConfiguration('xlide.agent.mirrorMcpEdits');
            if (mirrorChanged) {
                void provider.postMcpEditMirror();
            }
            const languageChanged = event.affectsConfiguration('xlide.language');
            const otherXlideSettingChanged = (!languageChanged && !mirrorChanged)
                || NON_LANGUAGE_XLIDE_CONFIG_KEYS.some((key) => event.affectsConfiguration(key));
            if (otherXlideSettingChanged) {
                scheduleRefresh();
            }
        }),
        vscode.workspace.onDidChangeWorkspaceFolders(projectFilesChanged),
        vscode.window.onDidChangeActiveTextEditor((editor) => {
            if (provider.shouldRefreshForActiveEditorChange(editor)) {
                scheduleRefresh();
            }
        }),
        registerXlideCommand('xlide.openProjectSettings', async (settingsPath?: string) => {
            if (!settingsPath) {
                vscode.window.showWarningMessage(uiT('ui.views.sidebar.noSettingsFileAvailable'));
                return;
            }
            try {
                if (!(await fileExists(settingsPath))) {
                    // Another window may have created it in between; the
                    // loser of that race writes nothing and opens what won.
                    await workspaceFiles.createTextIfAbsent(settingsPath, '{}\n');
                }
                const document = await vscode.workspace.openTextDocument(workspaceUriFor(settingsPath));
                await vscode.window.showTextDocument(document, { preview: false });
            } catch (err) {
                const message = errorMessage(err);
                vscode.window.showErrorMessage(uiT('ui.views.sidebar.couldNotOpenFileSettings', { message }));
            }
        }),
        (() => {
            // The same glob discovery uses, so a project the tree lists is one the
            // sidebar notices arriving and leaving.
            const watcher = vscode.workspace.createFileSystemWatcher(MACRO_CONTAINER_GLOB);
            watcher.onDidCreate(projectFilesChanged);
            watcher.onDidDelete(projectFilesChanged);
            return watcher;
        })(),
        onDidChangeXlideIgnore(projectFilesChanged),
        (() => {
            const watcher = vscode.workspace.createFileSystemWatcher('**/*.xlide_settings.json');
            watcher.onDidCreate(scheduleRefresh);
            watcher.onDidChange(scheduleRefresh);
            watcher.onDidDelete(scheduleRefresh);
            return watcher;
        })(),
    ];

    return {
        disposables,
        refresh: () => provider.refresh(),
    };
}

async function projectFiles(): Promise<vscode.Uri[]> {
    return measurePerformance('sidebar.projectFiles', undefined, () => findMacroContainerFiles());
}

/**
 * The file the sidebar shows and its buttons act on. Resolved through the
 * shared ladder so a keybinding, which has no sidebar and no row to go on,
 * always lands on the same file as the Open button the user can see.
 */
async function activeProjectContext(
    projects: readonly vscode.Uri[],
    selectedProjectPath?: string,
): Promise<XlideSidebarActiveProject | undefined> {
    const target = await resolveProjectTarget({ projects, selectedProjectPath });
    return target ? sidebarProjectForPath(target.filePath, target.source) : undefined;
}

function projectChoices(projects: readonly vscode.Uri[]): XlideSidebarProjectChoice[] {
    return projects.map((uri) => ({
        label: vscode.workspace.asRelativePath(uri, false),
        filePath: uri.fsPath,
        description: uri.fsPath,
    }));
}

function findProject(projects: readonly vscode.Uri[], filePath: string): vscode.Uri | undefined {
    return projects.find((uri) => sameProjectPath(uri.fsPath, filePath));
}

async function sidebarProjectForPath(
    projectPath: string,
    selectionSource: XlideSidebarActiveProject['selectionSource'],
): Promise<XlideSidebarActiveProject> {
    const settingsPath = settingsPathForProject(projectPath);
    const base = {
        label: path.basename(projectPath),
        filePath: projectPath,
        settingsPath,
        selectionSource,
    };
    try {
        const exists = await fileExists(settingsPath);
        await readProjectSettings(projectPath);
        return {
            ...base,
            settingsState: exists ? 'valid' : 'missing',
        };
    } catch (err) {
        return {
            ...base,
            settingsState: 'invalid',
            settingsMessage: isProjectSettingsError(err)
                ? err.message
                : uiT('ui.views.sidebar.unableToReadProjectSettings', { message: errorMessage(err) }),
        };
    }
}


function renderXlideSidebarHtml(sections: readonly XlideSidebarNode[], page: XlideSidebarPageOptions = {}): string {
    const nonce = randomNonce();
    const sidebarI18nJson = scriptJson({
        copy: uiT('ui.views.sidebar.dialogCopy'),
        copied: uiT('ui.views.sidebar.dialogCopied'),
        copiedStatus: uiT('ui.views.sidebar.dialogCopiedStatus'),
        copyFailedStatus: uiT('ui.views.sidebar.dialogCopyFailedStatus'),
        settingChangeFailed: uiT('ui.views.sidebar.dialogSettingChangeFailed'),
    });
    const lang = escapeAttr(getActiveUiLanguage());
    const dir = getActiveUiTextDirection();
    return `<!DOCTYPE html>
<html lang="${lang}" dir="${dir}">
<head>
    ${webviewHeadHtml(nonce, 'XLIDE')}
    <style nonce="${nonce}">
${getStarfallCss('sidebar')}
    </style>
</head>
<body data-sf="${sf('xlide-sidebar-page')}">
    <main class="shell">
        ${sections.map((section) => renderSection(section, page)).join('')}
    </main>
    <script nonce="${nonce}">
        const vscode = acquireVsCodeApi();
        const sidebarI18n = ${sidebarI18nJson};
        document.getElementById('agent-instructions-text')?.setAttribute('dir', 'ltr');
        let ctrlMode = false;
        function setCtrlMode(next) {
            if (ctrlMode === next) {
                return;
            }
            ctrlMode = next;
            document.querySelectorAll('[data-ctrl-command-label]').forEach((button) => {
                button.textContent = ctrlMode ? button.dataset.ctrlCommandLabel : button.dataset.commandLabel;
                button.title = ctrlMode ? button.dataset.ctrlCommandTitle : button.dataset.commandTitle;
            });
        }
        document.addEventListener('keydown', (event) => {
            if (event.key === 'Control') {
                setCtrlMode(true);
            }
        });
        document.addEventListener('keyup', (event) => {
            if (event.key === 'Control') {
                setCtrlMode(false);
            }
        });
        document.addEventListener('mousemove', (event) => setCtrlMode(event.ctrlKey === true));
        window.addEventListener('blur', () => setCtrlMode(false));
        document.addEventListener('contextmenu', (event) => {
            event.preventDefault();
        });
        function closeSelects(except) {
            document.querySelectorAll('[data-select-menu]').forEach((menu) => {
                if (menu === except) {
                    return;
                }
                menu.hidden = true;
                menu.classList.remove('flipUp');
                menu.style.maxHeight = '';
                const button = document.querySelector('[data-select-toggle][aria-controls="' + menu.id + '"]');
                button?.setAttribute('aria-expanded', 'false');
            });
        }
        function positionSelectMenu(button, menu) {
            const rect = button.getBoundingClientRect();
            const spaceBelow = Math.max(0, window.innerHeight - rect.bottom - 12);
            const spaceAbove = Math.max(0, rect.top - 12);
            const flip = spaceBelow < 220 && spaceAbove > spaceBelow;
            menu.classList.toggle('flipUp', flip);
            menu.style.maxHeight = Math.max(96, Math.min(320, flip ? spaceAbove : spaceBelow)) + 'px';
        }
        window.addEventListener('resize', () => {
            document.querySelectorAll('[data-select-menu]:not([hidden])').forEach((menu) => {
                const button = document.querySelector('[data-select-toggle][aria-controls="' + menu.id + '"]');
                if (button) {
                    positionSelectMenu(button, menu);
                }
            });
        });
        function optionButtons(menu) {
            return Array.from(menu.querySelectorAll('[data-select-option]'));
        }
        function focusOption(menu, direction) {
            const options = optionButtons(menu);
            if (options.length === 0) {
                return;
            }
            const currentIndex = Math.max(0, options.indexOf(document.activeElement));
            const nextIndex = direction === 'previous'
                ? (currentIndex + options.length - 1) % options.length
                : (currentIndex + 1) % options.length;
            options[nextIndex].focus();
            options[nextIndex].scrollIntoView?.({ block: 'nearest' });
        }
        function selectOption(option) {
            if (option.dataset.selectId === 'project.targetProject') {
                vscode.postMessage({
                    type: 'selectProject',
                    filePath: option.dataset.selectValue || undefined
                });
            } else if (option.dataset.selectId === 'settings.language') {
                vscode.postMessage({
                    type: 'selectLanguage',
                    language: option.dataset.selectValue || 'en'
                });
            }
            closeSelects();
        }
        // The agent instructions dialog takes the focus until it closes.
        let openDialog = null;
        let dialogReturnFocus = null;
        function persistViewState() {
            vscode.setState?.({
                openDialogId: openDialog ? openDialog.id : null,
                scrollY: window.scrollY || 0,
            });
        }
        function dialogRing() {
            return Array.from(openDialog.querySelectorAll('button, input, textarea')).filter((one) => !one.disabled);
        }
        function showDialog(id) {
            const dialog = document.getElementById(id);
            if (!dialog) {
                return;
            }
            closeDialog(false);
            dialogReturnFocus = document.activeElement;
            openDialog = dialog;
            dialog.hidden = false;
            persistViewState();
            (dialog.querySelector('[data-dialog-focus]') ?? dialogRing()[0])?.focus();
        }
        function closeDialog(persist = true) {
            if (!openDialog) {
                return;
            }
            openDialog.hidden = true;
            openDialog = null;
            if (persist) {
                persistViewState();
            }
            dialogReturnFocus?.focus?.();
        }
        // Mousedown, not click: a drag that starts on the card and releases
        // over the backdrop is a missed text selection, not a request to close.
        document.querySelectorAll('[data-dialog]').forEach((dialog) => {
            dialog.addEventListener('mousedown', (event) => {
                if (event.target === dialog) {
                    closeDialog();
                }
            });
        });
        document.addEventListener('keydown', (event) => {
            if (!openDialog) {
                return;
            }
            if (event.key === 'Escape') {
                event.preventDefault();
                event.stopPropagation();
                closeDialog();
                return;
            }
            // The trap aria-modal claims: Tab cycles inside the card.
            if (event.key === 'Tab') {
                const ring = dialogRing();
                const first = ring[0];
                const last = ring[ring.length - 1];
                if (!first) {
                    event.preventDefault();
                    return;
                }
                const active = document.activeElement;
                const inside = openDialog.contains(active);
                if (event.shiftKey && (!inside || active === first)) {
                    event.preventDefault();
                    last.focus();
                } else if (!event.shiftKey && (!inside || active === last)) {
                    event.preventDefault();
                    first.focus();
                }
            }
        }, true);
        // The host copies its own text and says whether the clipboard took it.
        const agentCopy = document.querySelector('[data-agent-copy]');
        const agentStatus = document.getElementById('agent-instructions-status');
        let agentCopyTimer = undefined;
        window.addEventListener('message', (event) => {
            const type = event.data?.type;
            if (!agentCopy || (type !== 'agentInstructionsCopied' && type !== 'agentInstructionsCopyFailed')) {
                return;
            }
            const copied = type === 'agentInstructionsCopied';
            agentCopy.textContent = copied ? sidebarI18n.copied : sidebarI18n.copy;
            agentStatus.textContent = copied
                ? sidebarI18n.copiedStatus
                : sidebarI18n.copyFailedStatus;
            window.clearTimeout(agentCopyTimer);
            agentCopyTimer = window.setTimeout(() => {
                agentCopy.textContent = sidebarI18n.copy;
                agentStatus.textContent = '';
            }, copied ? 2000 : 6000);
        });
        // The mirroring toggle writes the setting through the host, and shows
        // the setting as the host reports it, wherever it was changed.
        const mcpMirror = document.querySelector('[data-mcp-mirror]');
        const mcpMirrorStatus = document.getElementById('agent-mcp-mirror-status');
        mcpMirror?.addEventListener('change', () => {
            mcpMirrorStatus.textContent = '';
            vscode.postMessage({ type: 'setMcpEditMirror', enabled: mcpMirror.checked });
        });
        window.addEventListener('message', (event) => {
            if (!mcpMirror || event.data?.type !== 'mcpEditMirror') {
                return;
            }
            mcpMirror.checked = event.data.enabled === true;
            mcpMirrorStatus.textContent = event.data.failed ? sidebarI18n.settingChangeFailed : '';
        });
        document.addEventListener('click', (event) => {
            const dialogOpen = event.target.closest?.('[data-dialog-open]');
            if (dialogOpen) {
                showDialog(dialogOpen.dataset.dialogOpen);
                return;
            }
            if (event.target.closest?.('[data-dialog-close]')) {
                closeDialog();
                return;
            }
            if (event.target.closest?.('[data-agent-copy]')) {
                vscode.postMessage({ type: 'copyAgentInstructions' });
                return;
            }
            const option = event.target.closest?.('[data-select-option]');
            if (option) {
                selectOption(option);
                return;
            }
            const toggle = event.target.closest?.('[data-select-toggle]');
            if (toggle) {
                const menu = document.getElementById(toggle.getAttribute('aria-controls'));
                if (!menu) {
                    return;
                }
                const open = menu.hidden;
                closeSelects(open ? menu : undefined);
                if (open) {
                    positionSelectMenu(toggle, menu);
                } else {
                    menu.classList.remove('flipUp');
                    menu.style.maxHeight = '';
                }
                menu.hidden = !open;
                toggle.setAttribute('aria-expanded', open ? 'true' : 'false');
                if (open) {
                    const initial = menu.querySelector('[aria-selected="true"]') ?? menu.querySelector('[data-select-option]');
                    initial?.focus();
                    initial?.scrollIntoView?.({ block: 'nearest' });
                }
                return;
            }
            const button = event.target.closest('[data-command]');
            if (!button) {
                closeSelects();
                return;
            }
            const payload = JSON.parse(button.dataset.command);
            const useCtrlCommand = event.ctrlKey && payload.ctrlCommand;
            vscode.postMessage({
                type: 'runCommand',
                command: useCtrlCommand ? payload.ctrlCommand : payload.command,
                arguments: useCtrlCommand ? payload.ctrlArguments || [] : payload.arguments || []
            });
        });
        document.addEventListener('keydown', (event) => {
            const toggle = event.target.closest?.('[data-select-toggle]');
            if (toggle && (event.key === 'Enter' || event.key === ' ' || event.key === 'ArrowDown')) {
                event.preventDefault();
                const menu = document.getElementById(toggle.getAttribute('aria-controls'));
                if (!menu) {
                    return;
                }
                closeSelects(menu);
                positionSelectMenu(toggle, menu);
                menu.hidden = false;
                toggle.setAttribute('aria-expanded', 'true');
                const initial = menu.querySelector('[aria-selected="true"]') ?? menu.querySelector('[data-select-option]');
                initial?.focus();
                initial?.scrollIntoView?.({ block: 'nearest' });
                return;
            }
            const option = event.target.closest?.('[data-select-option]');
            if (!option) {
                if (event.key === 'Escape') {
                    closeSelects();
                }
                return;
            }
            const menu = option.closest('[data-select-menu]');
            if (event.key === 'Enter' || event.key === ' ') {
                event.preventDefault();
                selectOption(option);
            } else if (event.key === 'ArrowDown') {
                event.preventDefault();
                focusOption(menu, 'next');
            } else if (event.key === 'ArrowUp') {
                event.preventDefault();
                focusOption(menu, 'previous');
            } else if (event.key === 'Home') {
                event.preventDefault();
                const options = optionButtons(menu);
                if (options.length > 0) {
                    options[0].focus();
                    options[0].scrollIntoView?.({ block: 'nearest' });
                }
            } else if (event.key === 'End') {
                event.preventDefault();
                const options = optionButtons(menu);
                if (options.length > 0) {
                    const last = options[options.length - 1];
                    last.focus();
                    last.scrollIntoView?.({ block: 'nearest' });
                }
            } else if (event.key === 'Escape') {
                event.preventDefault();
                closeSelects();
                const button = document.querySelector('[data-select-toggle][aria-controls="' + menu.id + '"]');
                button?.focus();
            }
        });
        const initialViewState = vscode.getState?.();
        if (initialViewState && typeof initialViewState === 'object') {
            const savedScrollY = typeof initialViewState.scrollY === 'number' ? initialViewState.scrollY : 0;
            const savedDialogId = typeof initialViewState.openDialogId === 'string' ? initialViewState.openDialogId : null;
            if (savedScrollY > 0) {
                window.scrollTo(0, savedScrollY);
            }
            if (savedDialogId) {
                showDialog(savedDialogId);
                if (savedScrollY > 0) {
                    window.scrollTo(0, savedScrollY);
                }
            }
        }
        window.addEventListener('scroll', persistViewState, { passive: true });
    </script>
</body>
</html>`;
}

function renderSection(section: XlideSidebarNode, page: XlideSidebarPageOptions): string {
    const children = section.children ?? [];
    const isActionSection = section.id === 'agenticAi' ||
        section.id === 'projectActions' ||
        section.id === 'settings' ||
        section.id === 'support';
    const sectionClass = children.some((child) => child.kind === 'select') ? 'section hasCustomSelect' : 'section';
    // A dialog sits beside its section, not inside it, so nothing clips it.
    const dialogs = children.some((node) => node.dialog === 'agentInstructions')
        ? renderAgentInstructionsDialog(page.mcpEditMirror)
        : '';
    return `<section class="${sectionClass}" data-sf="${sf('xlide-card')}" aria-label="${escapeAttr(section.label)}">
        <div class="sectionHeader" data-sf="${sfSlot<'xlide-card'>('@header')}">${escapeHtml(section.label)}</div>
        <div class="${isActionSection ? 'actionGrid' : 'sectionBody'}" data-sf="${sfSlot<'xlide-card'>('@body')}">
            ${children.length > 0
        ? children.map((node) => isActionSection && node.kind === 'action'
            ? renderActionNode(node)
            : renderSidebarNode(node)).join('')
        : `<div data-sf="${sf('xlide-empty')}">${escapeHtml(uiT('ui.views.sidebar.noItems'))}</div>`}
        </div>
    </section>${dialogs}`;
}

/**
 * The agent instructions dialog: what to do with them, then the text itself,
 * selectable but not editable, and a Copy button. The host copies its own
 * copy of the text; the webview only asks.
 *
 * Below the steps, where the MCP server is named, the toggle for mirroring
 * its edits into the tree, when this build offers it.
 */
function renderAgentInstructionsDialog(mcpEditMirror: boolean | undefined): string {
    const stepKeys = [
        'ui.views.sidebar.agentStep1',
        'ui.views.sidebar.agentStep2',
        'ui.views.sidebar.agentStep3',
        'ui.views.sidebar.agentStep4',
        'ui.views.sidebar.agentStep5',
        'ui.views.sidebar.agentStep6',
    ];
    const steps = stepKeys
        .map((key) => `<li>${escapeHtml(uiT(key)).replace(/`([^`]+)`/g, '<code>$1</code>')}</li>`)
        .join('');
    const mirror = mcpEditMirror === undefined ? '' : `
            <div class="agentMirror">
                <label class="agentMirrorToggle">
                    <input type="checkbox" data-mcp-mirror aria-describedby="agent-mcp-mirror-hint"${mcpEditMirror ? ' checked' : ''}>
                    <span>${escapeHtml(uiT('ui.views.sidebar.mcpEditMirrorLabel'))}</span>
                </label>
                <p class="agentMirrorHint" id="agent-mcp-mirror-hint">${escapeHtml(uiT('ui.views.sidebar.mcpEditMirrorHint'))}</p>
                <span class="agentStatus" id="agent-mcp-mirror-status" role="status"></span>
            </div>`;
    const closeLabel = uiT('ui.views.sidebar.dialogClose');
    return `<div class="dialogBackdrop" data-sf="${sf('xlide-dialog-backdrop')}" id="agent-instructions-dialog" data-dialog hidden>
        <div class="dialogCard" data-sf="${sf('xlide-dialog')}" role="dialog" aria-modal="true" aria-labelledby="agent-instructions-title" aria-describedby="agent-instructions-steps">
            <div class="dialogHead" data-sf="${sfSlot<'xlide-dialog'>('@header')}">
                <div class="dialogTitle" id="agent-instructions-title">${escapeHtml(uiT('ui.views.sidebar.agentDialogTitle'))}</div>
                <button class="dialogClose" data-sf="${sf('xlide-btn', 'ghost')}" type="button" data-dialog-close aria-label="${escapeAttr(closeLabel)}" title="${escapeAttr(uiT('ui.views.sidebar.dialogCloseEsc'))}">&times;</button>
            </div>
            <div class="dialogBody" data-sf="${sfSlot<'xlide-dialog'>('@body')}">
                <ol class="agentSteps" id="agent-instructions-steps">${steps}</ol>${mirror}
                <label class="agentTextLabel" for="agent-instructions-text">${escapeHtml(uiT('ui.views.sidebar.agentInstructionsForAgent'))}</label>
                <textarea class="agentText" data-sf="${sf('xlide-textarea')}" id="agent-instructions-text" readonly spellcheck="false">${escapeHtml(AGENT_INSTRUCTIONS)}</textarea>
                <div class="agentActions">
                    <button data-sf="${sf('xlide-btn', 'primary')}" type="button" data-agent-copy data-dialog-focus>${escapeHtml(uiT('ui.views.sidebar.dialogCopy'))}</button>
                    <button data-sf="${sf('xlide-btn', 'secondary')}" type="button" data-dialog-close>${escapeHtml(closeLabel)}</button>
                    <span class="agentStatus" id="agent-instructions-status" role="status"></span>
                </div>
            </div>
        </div>
    </div>`;
}

function renderSidebarNode(node: XlideSidebarNode): string {
    if (node.kind === 'select') {
        return renderSelectNode(node);
    }
    if (node.kind === 'action') {
        return renderButtonOnlyRow(node);
    }
    return renderRowNode(node);
}

function renderActionNode(node: XlideSidebarNode): string {
    if (node.dialog) {
        return `<button class="actionCard" data-sf="${sf('xlide-btn', 'secondary')}" type="button" data-dialog-open="${escapeAttr(dialogId(node.dialog))}" aria-haspopup="dialog" title="${escapeAttr(node.tooltip ?? node.label)}">
        <div class="label">${escapeHtml(node.label)}</div>
    </button>`;
    }
    if (!node.command && !node.disabled) {
        return renderRowNode(node);
    }
    const command = node.command && !node.disabled
        ? ` data-command="${commandAttr(node.command)}"`
        : ' disabled';
    return `<button class="actionCard" data-sf="${sf('xlide-btn', 'secondary')}"${command} title="${escapeAttr(node.tooltip ?? node.label)}">
        <div class="label">${escapeHtml(node.label)}</div>
        ${node.description ? `<div class="description">${escapeHtml(node.description)}</div>` : ''}
    </button>`;
}

function dialogId(dialog: NonNullable<XlideSidebarNode['dialog']>): string {
    switch (dialog) {
        case 'agentInstructions':
            return 'agent-instructions-dialog';
    }
}

function renderButtonOnlyRow(node: XlideSidebarNode): string {
    if (!node.command && !node.disabled) {
        return renderRowNode(node);
    }
    const command = node.command && !node.disabled
        ? ` data-command="${commandAttr(node.command)}"`
        : ' disabled';
    return `<div class="row noDotRow buttonOnlyRow" title="${escapeAttr(node.tooltip ?? node.label)}">
        <button data-sf="${sf('xlide-btn', 'secondary')}"${command}>${escapeHtml(node.label)}</button>
    </div>`;
}

function renderRowNode(node: XlideSidebarNode): string {
    const status = node.status ?? 'unknown';
    const showDot = false;
    const rowClass = showDot ? 'row' : 'row noDotRow';
    const commandTitle = node.command?.tooltip ?? node.command?.title ?? node.label;
    const command = node.command
        ? `<button data-sf="${sf('xlide-btn', 'secondary')}"${node.disabled ? ' disabled' : ` data-command="${commandAttr(node.command)}"`}${commandButtonStateAttrs(node.command, commandTitle)}>${escapeHtml(node.command.title)}</button>`
        : '';
    const isProjectPathDesc = node.id === 'project.targetProject' && node.status === 'pass';
    return `<div class="${rowClass}" title="${escapeAttr(node.tooltip ?? node.label)}">
        ${showDot ? `<span class="dot ${escapeAttr(status)}" aria-hidden="true"></span>` : ''}
        <div class="rowText">
            <div class="label">${escapeHtml(node.label)}</div>
            ${node.description ? `<div class="description${isProjectPathDesc ? ' ltrPath' : ''}">${escapeHtml(node.description)}</div>` : ''}
        </div>
        ${command}
    </div>`;
}

function commandButtonStateAttrs(command: XlideSidebarCommand, title: string): string {
    const base = ` title="${escapeAttr(title)}" data-command-label="${escapeAttr(command.title)}" data-command-title="${escapeAttr(title)}"`;
    if (!command.ctrlCommand || !command.ctrlTitle) {
        return base;
    }
    const ctrlTitle = command.ctrlTooltip ?? command.ctrlTitle;
    return `${base} data-ctrl-command-label="${escapeAttr(command.ctrlTitle)}" data-ctrl-command-title="${escapeAttr(ctrlTitle)}"`;
}

function renderSelectNode(node: XlideSidebarNode): string {
    const status = node.status ?? 'unknown';
    const options = node.options ?? [];
    const showDot = false;
    const rowClass = showDot ? 'row selectRow' : 'row selectRow noDotRow';
    const selectedValue = node.value ?? '';
    const selectedOption = options.find((option) => option.value === selectedValue);
    const selectedLabel = selectedOption?.label ?? node.description ?? node.label;
    const buttonTitle = node.id === 'settings.language'
        ? selectedLabel
        : (selectedOption?.description || selectedOption?.value || selectedLabel);
    const menuId = `select-menu-${slugId(node.id)}`;
    const isLanguageSelect = node.id === 'settings.language';
    const isTargetProjectPath = node.id === 'project.targetProject' && selectedValue !== '';
    const langCode = node.value || 'en';
    const langAttrs = isLanguageSelect
        ? ` lang="${escapeAttr(langCode)}"`
        : '';
    return `<div class="${rowClass}" title="${escapeAttr(node.tooltip ?? node.label)}">
        ${showDot ? `<span class="dot ${escapeAttr(status)}" aria-hidden="true"></span>` : ''}
        <div class="rowText">
            <div class="label">${escapeHtml(node.label)}</div>
            ${node.description ? `<div class="description${isTargetProjectPath ? ' ltrPath' : ''}"${langAttrs}>${escapeHtml(node.description)}</div>` : ''}
            <div class="customSelect"${isLanguageSelect ? ' dir="ltr"' : ''}>
                <button
                    class="selectButton"
                    type="button"
                    data-select-toggle
                    aria-haspopup="listbox"
                    aria-expanded="false"
                    aria-controls="${escapeAttr(menuId)}"
                    title="${escapeAttr(buttonTitle)}"
                >
                    <span class="selectButtonLabel${isTargetProjectPath ? ' ltrPath' : ''}"${langAttrs}>${escapeHtml(selectedLabel)}</span>
                    <span class="selectChevron" aria-hidden="true">&#9662;</span>
                </button>
                <div
                    class="selectMenu"
                    id="${escapeAttr(menuId)}"
                    role="listbox"
                    aria-label="${escapeAttr(node.label)}"
                    data-select-menu
                    hidden
                >
                    ${options.map((option) => renderSelectOption(node.id, option, selectedValue)).join('')}
                </div>
            </div>
        </div>
    </div>`;
}

function renderSelectOption(
    selectId: string,
    option: { label: string; value: string; description?: string },
    selectedValue: string,
): string {
    const selected = option.value === selectedValue;
    const optionTitle = selectId === 'settings.language'
        ? option.label
        : (option.description || option.value || option.label);
    const optionLangAttrs = selectId === 'settings.language'
        ? `\n        lang="${escapeAttr(option.value)}"`
        : '';
    return `<button
        class="selectOption"
        type="button"
        role="option"
        data-select-option
        data-select-id="${escapeAttr(selectId)}"
        data-select-value="${escapeAttr(option.value)}"${optionLangAttrs}
        aria-selected="${selected ? 'true' : 'false'}"
        title="${escapeAttr(optionTitle)}"
    >${escapeHtml(option.label)}</button>`;
}

function commandAttr(command: XlideSidebarCommand): string {
    return escapeAttr(JSON.stringify(command));
}

function slugId(value: string): string {
    return value.replace(/[^a-z0-9_-]/gi, '-');
}

export {
    XlideSidebarProvider,
    
    registerXlideSidebar,
    renderXlideSidebarHtml,
    
};
