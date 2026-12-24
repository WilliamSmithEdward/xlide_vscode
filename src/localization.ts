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
    resolveInitialPopupLanguage,
    type XlideLanguage,
} from './localizationCore';
import './uiI18nCatalog';
import { notifyUiLanguageChanged, setUiMessages } from './uiI18n';
import { registerXlideCommand } from './xlideCommandRegistration';

export interface XlideLocalizationOptions {
    context: vscode.ExtensionContext;
    onMessagesApplied?: (
        analyzerMessages: Readonly<Record<string, string>> | null,
        language: XlideLanguage,
        uiMessages: Readonly<Record<string, string>> | null,
    ) => void;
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

const analyzerLocaleCache = new Map<XlideLanguage, Readonly<Record<string, string>>>();
const uiLocaleCache = new Map<XlideLanguage, Readonly<Record<string, string>>>();
let activePopupPanel: vscode.WebviewPanel | undefined;
let activePopupShowDontShowAgain = true;
let activePopupDontShowChecked = false;

/** Test-only helper to clear module-level locale file caches between isolated runs. */
export function __resetLocalizationCachesForTest(): void {
    analyzerLocaleCache.clear();
    uiLocaleCache.clear();
}

async function readJsonCatalogFile(
    uri: vscode.Uri,
    label: string,
    log?: (line: string) => void,
): Promise<Readonly<Record<string, string>> | null> {
    try {
        const bytes = await vscode.workspace.fs.readFile(uri);
        const text = new TextDecoder('utf-8').decode(bytes);
        const parsed: unknown = JSON.parse(text);
        if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
            log?.(`XLIDE: locale file ${label} is not a JSON object; falling back to English.`);
            return null;
        }
        const catalog: Record<string, string> = {};
        for (const [key, value] of Object.entries(parsed as Record<string, unknown>)) {
            if (typeof value === 'string' && value.length > 0) {
                catalog[key] = value;
            }
        }
        return Object.freeze(catalog);
    } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        log?.(`XLIDE: could not load locale file ${label} (${message}); falling back to English.`);
        return null;
    }
}

async function readAnalyzerLocaleCatalog(
    extensionUri: vscode.Uri,
    language: XlideLanguage,
    log?: (line: string) => void,
): Promise<Readonly<Record<string, string>> | null> {
    if (language === DEFAULT_XLIDE_LANGUAGE) {
        return null;
    }
    const cached = analyzerLocaleCache.get(language);
    if (cached) {
        return cached;
    }
    const uri = vscode.Uri.joinPath(extensionUri, 'locales', `${language}.json`);
    const catalog = await readJsonCatalogFile(uri, `${language}.json`, log);
    if (catalog) {
        analyzerLocaleCache.set(language, catalog);
    }
    return catalog;
}

async function readUiLocaleCatalog(
    extensionUri: vscode.Uri,
    language: XlideLanguage,
    log?: (line: string) => void,
): Promise<Readonly<Record<string, string>> | null> {
    if (language === DEFAULT_XLIDE_LANGUAGE) {
        return null;
    }
    const cached = uiLocaleCache.get(language);
    if (cached) {
        return cached;
    }
    const uri = vscode.Uri.joinPath(extensionUri, 'locales', `ui.${language}.json`);
    const catalog = await readJsonCatalogFile(uri, `ui.${language}.json`, log);
    if (catalog) {
        uiLocaleCache.set(language, catalog);
    }
    return catalog;
}

function explicitConfiguredLanguage(config: vscode.WorkspaceConfiguration): unknown {
    if (typeof config.inspect !== 'function') {
        return undefined;
    }
    const inspected = config.inspect<unknown>('language');
    return inspected?.globalValue ?? inspected?.workspaceValue ?? inspected?.workspaceFolderValue;
}

export function registerXlideLocalization(options: XlideLocalizationOptions): XlideLocalizationController {
    const { context, onMessagesApplied, log } = options;
    let currentLanguage: XlideLanguage = xlideLanguageFromConfig(vscode.workspace.getConfiguration('xlide')).value;
    let appliedLanguage: XlideLanguage | undefined =
        currentLanguage === DEFAULT_XLIDE_LANGUAGE ? DEFAULT_XLIDE_LANGUAGE : undefined;
    let inFlightTarget: XlideLanguage | undefined;
    let inFlightPromise: Promise<void> | undefined;
    let applyVersion = 0;

    function applyLanguage(language: XlideLanguage): Promise<void> {
        const normalized = normalizeXlideLanguage(language);
        if (inFlightPromise && inFlightTarget === normalized) {
            return inFlightPromise;
        }
        if (!inFlightPromise && appliedLanguage === normalized) {
            return Promise.resolve();
        }
        const version = ++applyVersion;
        inFlightTarget = normalized;
        const promise = (async () => {
            const [analyzerCatalog, uiCatalog] = await Promise.all([
                readAnalyzerLocaleCatalog(context.extensionUri, normalized, log),
                readUiLocaleCatalog(context.extensionUri, normalized, log),
            ]);
            if (version !== applyVersion) {
                return;
            }
            currentLanguage = normalized;
            appliedLanguage = normalized;
            setAnalyzerMessages(analyzerCatalog);
            setUiMessages(uiCatalog, normalized);
            if (activePopupPanel) {
                activePopupPanel.title = LOCALIZATION_POPUP_COPY[normalized].title;
                if (activePopupPanel.visible) {
                    void activePopupPanel.webview.postMessage({ type: 'setLanguage', language: normalized });
                } else {
                    activePopupPanel.webview.html = renderLanguagePickerHtml(
                        normalized,
                        activePopupShowDontShowAgain,
                        activePopupDontShowChecked,
                    );
                }
            }
            onMessagesApplied?.(analyzerCatalog, normalized, uiCatalog);
            notifyUiLanguageChanged();
        })().finally(() => {
            if (inFlightPromise === promise) {
                inFlightPromise = undefined;
                inFlightTarget = undefined;
            }
        });
        inFlightPromise = promise;
        return promise;
    }

    function openLanguagePicker(pickerOptions?: { showDontShowAgain?: boolean }): void {
        const showDontShowAgain = pickerOptions?.showDontShowAgain ?? true;
        if (activePopupPanel) {
            activePopupPanel.reveal(vscode.ViewColumn.Active);
            return;
        }
        const config = vscode.workspace.getConfiguration('xlide');
        const initialLanguage = resolveInitialPopupLanguage(
            explicitConfiguredLanguage(config),
            vscode.env.language,
        );
        const initialDismissed = context.globalState.get<boolean>(LOCALIZATION_WELCOME_DISMISSED_KEY, false);
        activePopupShowDontShowAgain = showDontShowAgain;
        activePopupDontShowChecked = initialDismissed;
        const panel = vscode.window.createWebviewPanel(
            'xlide.languagePicker',
            LOCALIZATION_POPUP_COPY[initialLanguage].title,
            vscode.ViewColumn.Active,
            { enableScripts: true, retainContextWhenHidden: false, localResourceRoots: [] },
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
            if (payload.type === 'dontShowChanged' && typeof payload.dontShowAgain === 'boolean') {
                activePopupDontShowChecked = payload.dontShowAgain;
                return;
            }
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
