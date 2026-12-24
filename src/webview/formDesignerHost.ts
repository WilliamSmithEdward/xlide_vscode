// Shared custom-editor webview host plumbing for the MSForms and VB6 form
// designers: focus tracking, serialized single-lane edit queue, error-preserving
// render loop, echo-suppressed document-change debounce, standard message
// dispatch, and live UI language hot-reload.

import * as vscode from 'vscode';
import { errorMessage } from '../util/errors';
import { renderWebviewErrorPageHtml } from './page';
import { bridgeWebviewMessages } from './panelRegistry';
import type { DesignerMessage, GestureMessage } from '../vba/oforms/designerMessages';
import { setActiveFormDesigner, type FormLaunchTargetSource } from '../vbaFormLaunchTarget';
import { getActiveUiLanguage, getActiveUiTextDirection, getUiMessageSlice, onDidChangeUiLanguage } from '../uiI18n';
import '../uiI18nWebviewsCatalog';

export const FORM_DESIGNER_EDITOR_OPTIONS = {
    webviewOptions: { retainContextWhenHidden: true },
    supportsMultipleEditorsPerDocument: false,
} as const;

interface FormDesignerHostOptions {
    document: vscode.TextDocument;
    panel: vscode.WebviewPanel;
    resolveLaunchTarget: FormLaunchTargetSource;
    errorSubtitle: string;
    renderHtml: (text: string, selected?: string) => Promise<string>;
    onRendered?: (text: string) => void;
    onRenderError?: () => void;
    onDocumentChange: () => Promise<void>;
    onMarkupEdit: (text: string) => Promise<void>;
    onOpenHandler: (name: string, event: string) => Promise<void>;
    /** Run `openHandler` on the serialized edit queue when handler code lives in the same document. */
    queueOpenHandler?: boolean;
    onPaste?: (names: string[]) => Promise<void>;
    onRemoveMany?: (names: string[]) => Promise<void>;
    onGesture: (message: GestureMessage) => Promise<void>;
    onDispose?: (queue: Promise<void>) => void;
}

interface FormDesignerHost {
    readonly disposed: boolean;
    readonly lastRenderedText: string | null;
    enqueue: (work: () => Promise<void>) => void;
    render: (selected?: string) => Promise<void>;
    applyDocumentEdit: (range: vscode.Range, text: string, suppressEchoText: string | null) => Promise<boolean>;
    postMessage: (message: unknown) => void;
}

export function createFormDesignerHost(options: FormDesignerHostOptions): FormDesignerHost {
    const { document, panel, resolveLaunchTarget } = options;
    panel.webview.options = { enableScripts: true, localResourceRoots: [] };

    // This panel's identity, so its own focus claim is the only one it clears.
    const panelOwner = {};
    setActiveFormDesigner(panelOwner, panel.active ? resolveLaunchTarget : undefined);

    let disposed = false;
    let suppressEcho: string | null = null;
    let lastRenderedText: string | null = null;
    let showingErrorPage = false;
    let queue: Promise<void> = Promise.resolve();

    const postMessage = (message: unknown): void => {
        if (disposed) {
            return;
        }
        void panel.webview.postMessage(message).then(undefined, () => undefined);
    };

    const enqueue = (work: () => Promise<void>): Promise<void> => {
        const next = queue
            .then(async () => {
                if (disposed) {
                    return;
                }
                await work();
            })
            .catch((err) => {
                if (!disposed) {
                    void vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);
                }
            });
        queue = next;
        return next;
    };

    const render = async (selected?: string): Promise<void> => {
        if (disposed) {
            return;
        }
        const text = document.getText();
        try {
            const html = await options.renderHtml(text, selected);
            if (disposed) {
                return;
            }
            panel.webview.html = html;
            showingErrorPage = false;
            lastRenderedText = text;
            options.onRendered?.(text);
        } catch (err) {
            lastRenderedText = null;
            options.onRenderError?.();
            if (disposed) {
                return;
            }
            if (panel.webview.html && !showingErrorPage) {
                postMessage({ type: 'markupError', message: errorMessage(err) });
                return;
            }
            showingErrorPage = true;
            panel.webview.html = renderWebviewErrorPageHtml({
                title: 'XLIDE Form Designer Error',
                heading: 'XLIDE Could Not Render This Form',
                subtitle: options.errorSubtitle,
                error: errorMessage(err),
            });
        }
    };

    const applyDocumentEdit = async (
        range: vscode.Range,
        text: string,
        suppressEchoText: string | null,
    ): Promise<boolean> => {
        suppressEcho = suppressEchoText;
        const edit = new vscode.WorkspaceEdit();
        edit.replace(document.uri, range, text);
        const applied = await vscode.workspace.applyEdit(edit);
        if (!applied) {
            suppressEcho = null;
        }
        return applied;
    };

    let changeTimer: ReturnType<typeof setTimeout> | undefined;
    const changeListener = vscode.workspace.onDidChangeTextDocument((e) => {
        if (e.document !== document || e.contentChanges.length === 0) {
            return;
        }
        if (suppressEcho !== null && document.getText() === suppressEcho) {
            suppressEcho = null;
            return;
        }
        suppressEcho = null;
        if (changeTimer) {
            clearTimeout(changeTimer);
        }
        changeTimer = setTimeout(() => enqueue(options.onDocumentChange), 250);
    });

    const viewStateListener = panel.onDidChangeViewState((e) => {
        setActiveFormDesigner(panelOwner, e.webviewPanel.active ? resolveLaunchTarget : undefined);
    });

    const messageListener = bridgeWebviewMessages<DesignerMessage>(
        panel.webview,
        async (message) => {
            switch (message.type) {
                case 'openHandler':
                    if (options.queueOpenHandler) {
                        await enqueue(() => options.onOpenHandler(message.name, message.event));
                    } else {
                        await options.onOpenHandler(message.name, message.event);
                    }
                    break;
                case 'paste':
                    await enqueue(() =>
                        options.onPaste ? options.onPaste(message.names) : options.onGesture(message),
                    );
                    break;
                case 'removeMany':
                    await enqueue(() =>
                        options.onRemoveMany ? options.onRemoveMany(message.names) : options.onGesture(message),
                    );
                    break;
                case 'markupEdit':
                    await enqueue(() => options.onMarkupEdit(message.text));
                    break;
                case 'docUndo':
                    await enqueue(async () => {
                        await vscode.commands.executeCommand('undo');
                    });
                    break;
                case 'docRedo':
                    await enqueue(async () => {
                        await vscode.commands.executeCommand('redo');
                    });
                    break;
                case 'docSave':
                    await enqueue(async () => {
                        await vscode.workspace.save(document.uri);
                    });
                    break;
                default:
                    await enqueue(() => options.onGesture(message));
                    break;
            }
        },
        {
            serialized: true,
            bypassQueue: (message) => message.type === 'openHandler' && !options.queueOpenHandler,
            postError: false,
            onError: (err) => {
                if (!disposed) {
                    void vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);
                }
            },
        },
    );

    const languageListener = onDidChangeUiLanguage(() => {
        if (disposed) {
            return;
        }
        if (showingErrorPage) {
            void render();
            return;
        }
        postMessage({
            type: 'i18n',
            lang: getActiveUiLanguage(),
            dir: getActiveUiTextDirection(),
            ui: getUiMessageSlice('ui.webviews.formDesigner.'),
        });
    });

    panel.onDidDispose(() => {
        disposed = true;
        if (changeTimer) {
            clearTimeout(changeTimer);
        }
        changeListener.dispose();
        viewStateListener.dispose();
        messageListener.dispose();
        languageListener.dispose();
        setActiveFormDesigner(panelOwner, undefined);
        options.onDispose?.(queue);
    });

    return {
        get disposed() {
            return disposed;
        },
        get lastRenderedText() {
            return lastRenderedText;
        },
        enqueue,
        render,
        applyDocumentEdit,
        postMessage,
    };
}
