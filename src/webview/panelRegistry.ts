import * as vscode from 'vscode';
import { projectIdentityKey } from '../xlideFileSystem';
import { errorMessage } from '../util/errors';
import { onDidChangeUiLanguage } from '../uiI18n';

export interface WebviewPanelRegistry<TEntry> {
    /** Returns the open entry for the project, if any. */
    get(filePath: string): TEntry | undefined;
    /** Stores the entry; the panel's dispose handler must call delete(filePath). */
    set(filePath: string, entry: TEntry): void;
    /** Moves an existing entry from oldFilePath to newFilePath when retargeted. */
    rekey(oldFilePath: string, newFilePath: string, entry: TEntry): void;
    delete(filePath: string): void;
    /** Number of open entries currently tracked. */
    size(): number;
    /** Iterates all currently open entries in the registry. */
    values(): IterableIterator<TEntry>;
}

/** Singleton-panel registry keyed by canonical project identity. */
export function createWebviewPanelRegistry<TEntry>(): WebviewPanelRegistry<TEntry> {
    const open = new Map<string, TEntry>();
    return {
        get: (filePath) => open.get(projectIdentityKey(filePath)),
        set: (filePath, entry) => {
            open.set(projectIdentityKey(filePath), entry);
        },
        rekey: (oldFilePath, newFilePath, entry) => {
            const oldKey = projectIdentityKey(oldFilePath);
            const newKey = projectIdentityKey(newFilePath);
            if (oldKey !== newKey && open.get(oldKey) === entry) {
                open.delete(oldKey);
            }
            open.set(newKey, entry);
        },
        delete: (filePath) => {
            open.delete(projectIdentityKey(filePath));
        },
        size: () => open.size,
        values: () => open.values(),
    };
}

/**
 * Picks which open panel entry to update when the sidebar Target File switches:
 * if a panel is already open for `nextFilePath`, refreshes that one; otherwise
 * retargets the currently visible panel (or the first open panel).
 */
export function pickPanelEntryForRetarget<TEntry extends { panel: vscode.WebviewPanel }>(
    registry: WebviewPanelRegistry<TEntry>,
    nextFilePath: string,
): TEntry | undefined {
    const exact = registry.get(nextFilePath);
    if (exact) {
        return exact;
    }
    const entries = [...registry.values()];
    if (entries.length === 0) {
        return undefined;
    }
    return entries.find((entry) => entry.panel.visible) ?? entries[0];
}

/**
 * Posts a message to a webview, swallowing errors when the webview was
 * disposed mid-flight. Returns `true` when delivered, `false` otherwise.
 */
export async function safePostWebviewMessage(webview: vscode.Webview | undefined, message: unknown): Promise<boolean> {
    if (!webview) {
        return false;
    }
    try {
        return await webview.postMessage(message);
    } catch {
        return false;
    }
}

export interface BridgeWebviewMessagesOptions<TMessage = unknown> {
    /** Serialize async message handlers through a Promise chain so messages never race. */
    serialized?: boolean;
    /** Optional predicate for messages that should run immediately without waiting on the serialized queue. */
    bypassQueue?: (message: TMessage) => boolean;
    /** Whether to post `{ type: 'error', error }` to the webview when handler throws (default true). */
    postError?: boolean;
    /** Optional hook invoked when handler throws. */
    onError?: (error: unknown) => Promise<void> | void;
}

/**
 * Subscribes the handler to webview messages and surfaces handler failures
 * to the webview as a { type: 'error', error } message.
 */
export function bridgeWebviewMessages<TMessage>(
    webview: vscode.Webview,
    handler: (message: TMessage) => Promise<void>,
    optionsOrOnError?: ((error: unknown) => Promise<void> | void) | BridgeWebviewMessagesOptions<TMessage>,
): vscode.Disposable {
    const options: BridgeWebviewMessagesOptions<TMessage> =
        typeof optionsOrOnError === 'function' ? { onError: optionsOrOnError } : (optionsOrOnError ?? {});
    const postError = options.postError !== false;
    let queue: Promise<void> = Promise.resolve();

    const execute = async (message: TMessage): Promise<void> => {
        try {
            await handler(message);
        } catch (err) {
            if (postError) {
                await safePostWebviewMessage(webview, { type: 'error', error: errorMessage(err) });
            }
            try {
                await options.onError?.(err);
            } catch {
                // Ignore secondary failure in caller's onError hook.
            }
        }
    };

    return webview.onDidReceiveMessage((message: TMessage) => {
        if (!options.serialized || options.bypassQueue?.(message)) {
            return execute(message);
        }
        const run = queue.then(() => execute(message));
        queue = run.catch(() => undefined);
        return run;
    });
}

export interface WebviewLanguageRefreshOptions {
    /** Return true while an operation is in flight and a full re-render should wait. */
    isBusy?: () => boolean;
}

export interface WebviewLanguageRefreshDisposable extends vscode.Disposable {
    /** Re-runs the deferred render if dirty, visible, and not busy. */
    flushIfDirty(): void;
}

/**
 * Refreshes a webview panel when the XLIDE UI language changes, deferring the
 * rebuild while the panel is hidden or busy until it becomes visible again.
 */
export function bindWebviewLanguageRefresh(
    panel: vscode.WebviewPanel,
    render: () => void,
    options?: WebviewLanguageRefreshOptions,
): WebviewLanguageRefreshDisposable {
    let disposed = false;
    let renderDirty = false;

    const trigger = (): void => {
        if (disposed) {
            return;
        }
        if (panel.visible === false || options?.isBusy?.()) {
            renderDirty = true;
            return;
        }
        renderDirty = false;
        render();
    };

    const flushIfDirty = (): void => {
        if (disposed || !renderDirty) {
            return;
        }
        if (panel.visible === false || options?.isBusy?.()) {
            return;
        }
        renderDirty = false;
        render();
    };

    const languageSub = onDidChangeUiLanguage(trigger);
    const viewStateSub = panel.onDidChangeViewState?.((event) => {
        if (event.webviewPanel.visible) {
            flushIfDirty();
        }
    });

    return {
        flushIfDirty,
        dispose: () => {
            if (disposed) {
                return;
            }
            disposed = true;
            renderDirty = false;
            languageSub.dispose();
            viewStateSub?.dispose();
        },
    };
}

export interface CreateXlideWebviewPanelOptions {
    /** Target editor column; defaults to `vscode.ViewColumn.Active`. */
    viewColumn?: vscode.ViewColumn;
    /** Keep the webview DOM alive when hidden; omitted unless explicitly set. */
    retainContextWhenHidden?: boolean;
}

/**
 * Creates a VS Code webview panel with XLIDE's standard sandbox defaults
 * (`enableScripts: true`, `localResourceRoots: []`, `ViewColumn.Active`).
 */
export function createXlideWebviewPanel(
    viewType: string,
    title: string,
    options: CreateXlideWebviewPanelOptions = {},
): vscode.WebviewPanel {
    const webviewOptions: vscode.WebviewPanelOptions & vscode.WebviewOptions = {
        enableScripts: true,
        localResourceRoots: [],
        ...(options.retainContextWhenHidden !== undefined
            ? { retainContextWhenHidden: options.retainContextWhenHidden }
            : {}),
    };
    return vscode.window.createWebviewPanel(
        viewType,
        title,
        options.viewColumn ?? vscode.ViewColumn.Active,
        webviewOptions,
    );
}

/**
 * Registers a panel in `subscriptions`, wires a single `onDidDispose` handler,
 * and splices the panel back out of `subscriptions` on dispose so closed panels
 * do not accumulate.
 */
export function registerOwnedPanel(
    subscriptions: vscode.Disposable[],
    panel: vscode.WebviewPanel,
    onDispose: () => void,
): vscode.Disposable {
    subscriptions.push(panel);
    return panel.onDidDispose(() => {
        try {
            onDispose();
        } finally {
            const idx = subscriptions.indexOf(panel);
            if (idx >= 0) {
                subscriptions.splice(idx, 1);
            }
        }
    });
}
