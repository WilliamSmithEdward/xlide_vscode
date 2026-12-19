// VS Code extension localization loader and first-run language picker popup.
// Uses `vscode.workspace.fs` (zero Node builtins) so it runs identically in
// VS Code desktop and VS Code Web, and never blocks startup, completion, or hover.

import * as vscode from 'vscode';
import { setAnalyzerMessages } from './analyzer';
import { setXlideGlobalSettingValue, xlideLanguageFromConfig } from './globalSettings';
import {
    DEFAULT_XLIDE_LANGUAGE,
    LOCALIZATION_ISSUES_URL,
    LOCALIZATION_POPUP_COPY,
    LOCALIZATION_README_URL,
    LOCALIZATION_WELCOME_DISMISSED_KEY,
    normalizeXlideLanguage,
    renderLanguagePickerHtml,
    type XlideLanguage,
} from './localizationCore';
import { registerXlideCommand } from './xlideCommandRegistration';

export interface XlideLocalizationOptions {
    context: vscode.ExtensionContext;
    onMessagesApplied?: (messages: Readonly<Record<string, string>> | null, language: XlideLanguage) => void;
    log?: (line: string) => void;
    /** Suppresses automatic first-run popup in automated test hosts when desired. */
    suppressAutoPopup?: boolean;
}

export interface XlideLocalizationController {
    readonly disposables: vscode.Disposable[];
    getLanguage(): XlideLanguage;
    applyLanguage(language: XlideLanguage): Promise<void>;
    openLanguagePicker(options?: { showDontShowAgain?: boolean }): void;
}

const localeCache = new Map<XlideLanguage, Readonly<Record<string, string>>>();
let activePopupPanel: vscode.WebviewPanel | undefined;

async function readLocaleCatalog(
    extensionUri: vscode.Uri,
    language: XlideLanguage,
    log?: (line: string) => void,
): Promise<Readonly<Record<string, string>> | null> {
    if (language === DEFAULT_XLIDE_LANGUAGE) {
        return null;
    }
    const cached = localeCache.get(language);
    if (cached) {
        return cached;
    }
    const localeUri = vscode.Uri.joinPath(extensionUri, 'locales', `${language}.json`);
    try {
        const bytes = await vscode.workspace.fs.readFile(localeUri);
        const text = new TextDecoder('utf-8').decode(bytes);
        const parsed: unknown = JSON.parse(text);
        if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
            log?.(`XLIDE: locale file ${language}.json is not a JSON object; falling back to English.`);
            return null;
        }
        const catalog: Record<string, string> = {};
        for (const [key, value] of Object.entries(parsed as Record<string, unknown>)) {
            if (typeof value === 'string' && value.length > 0) {
                catalog[key] = value;
            }
        }
        localeCache.set(language, catalog);
        return catalog;
    } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        log?.(`XLIDE: could not load locale file ${language}.json (${message}); falling back to English.`);
        return null;
    }
}

export function registerXlideLocalization(options: XlideLocalizationOptions): XlideLocalizationController {
    const { context, onMessagesApplied, log } = options;
    let currentLanguage: XlideLanguage = xlideLanguageFromConfig(vscode.workspace.getConfiguration('xlide')).value;
    let applyVersion = 0;

    async function applyLanguage(language: XlideLanguage): Promise<void> {
        const normalized = normalizeXlideLanguage(language);
        const version = ++applyVersion;
        const catalog = await readLocaleCatalog(context.extensionUri, normalized, log);
        if (version !== applyVersion) {
            return;
        }
        currentLanguage = normalized;
        setAnalyzerMessages(catalog);
        onMessagesApplied?.(catalog, normalized);
    }

    function openLanguagePicker(pickerOptions?: { showDontShowAgain?: boolean }): void {
        const showDontShowAgain = pickerOptions?.showDontShowAgain ?? true;
        if (activePopupPanel) {
            activePopupPanel.reveal(vscode.ViewColumn.Active);
            return;
        }
        const initialLanguage = xlideLanguageFromConfig(vscode.workspace.getConfiguration('xlide')).value;
        const initialDismissed = context.globalState.get<boolean>(LOCALIZATION_WELCOME_DISMISSED_KEY, false);
        const panel = vscode.window.createWebviewPanel(
            'xlide.languagePicker',
            LOCALIZATION_POPUP_COPY[initialLanguage].title,
            vscode.ViewColumn.Active,
            { enableScripts: true, retainContextWhenHidden: false },
        );
        activePopupPanel = panel;
        panel.webview.html = renderLanguagePickerHtml(initialLanguage, showDontShowAgain, initialDismissed);
        panel.onDidDispose(() => {
            if (activePopupPanel === panel) {
                activePopupPanel = undefined;
            }
        });
        panel.webview.onDidReceiveMessage(async (message: unknown) => {
            if (!message || typeof message !== 'object') {
                return;
            }
            const payload = message as {
                type?: unknown;
                language?: unknown;
                dontShowAgain?: unknown;
                url?: unknown;
            };
            if (payload.type === 'openExternal' && typeof payload.url === 'string') {
                if (payload.url === LOCALIZATION_README_URL || payload.url === LOCALIZATION_ISSUES_URL) {
                    void vscode.env.openExternal(vscode.Uri.parse(payload.url));
                }
                return;
            }
            if (payload.type === 'apply') {
                const nextLang = normalizeXlideLanguage(payload.language);
                if (typeof payload.dontShowAgain === 'boolean') {
                    await context.globalState.update(LOCALIZATION_WELCOME_DISMISSED_KEY, payload.dontShowAgain);
                }
                try {
                    await setXlideGlobalSettingValue(
                        vscode.workspace.getConfiguration('xlide'),
                        'language',
                        nextLang,
                    );
                } catch (err) {
                    log?.(`XLIDE: failed to persist xlide.language setting: ${err instanceof Error ? err.message : String(err)}`);
                }
                await applyLanguage(nextLang);
                panel.dispose();
                return;
            }
            if (payload.type === 'close') {
                if (typeof payload.dontShowAgain === 'boolean') {
                    await context.globalState.update(LOCALIZATION_WELCOME_DISMISSED_KEY, payload.dontShowAgain);
                }
                panel.dispose();
            }
        });
    }

    // Apply initial configured language asynchronously without blocking activation.
    if (currentLanguage !== DEFAULT_XLIDE_LANGUAGE) {
        void applyLanguage(currentLanguage);
    }

    // Show first-run language popup to all users at start unless dismissed.
    const alreadyDismissed = context.globalState.get<boolean>(LOCALIZATION_WELCOME_DISMISSED_KEY, false);
    const isTestMode = context.extensionMode === vscode.ExtensionMode.Test;
    if (!alreadyDismissed && !isTestMode && !options.suppressAutoPopup) {
        const timer = setTimeout(() => {
            openLanguagePicker({ showDontShowAgain: true });
        }, 0);
        if (typeof timer === 'object' && timer && 'unref' in timer && typeof timer.unref === 'function') {
            timer.unref();
        }
    }

    const disposables: vscode.Disposable[] = [
        vscode.workspace.onDidChangeConfiguration((event) => {
            if (!event.affectsConfiguration('xlide.language')) {
                return;
            }
            const next = xlideLanguageFromConfig(vscode.workspace.getConfiguration('xlide')).value;
            void applyLanguage(next);
        }),
        registerXlideCommand('xlide.selectLanguage', () => {
            openLanguagePicker({ showDontShowAgain: true });
        }),
        new vscode.Disposable(() => {
            activePopupPanel?.dispose();
            activePopupPanel = undefined;
        }),
    ];

    return {
        disposables,
        getLanguage: () => currentLanguage,
        applyLanguage,
        openLanguagePicker,
    };
}
