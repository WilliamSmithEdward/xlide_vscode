// Pure, host-agnostic language metadata and UI copy for XLIDE localization.
// Kept free of `vscode` imports so settings schemas, sidebar models, and unit
// tests can import it directly.

import { escapeAttr, escapeHtml, randomNonce } from './webview/html';
import { webviewHeadHtml } from './webview/page';
import { WEBVIEW_BODY_CSS, xlideAccentPaletteCss } from './webview/styles';

export const XLIDE_LANGUAGE_VALUES = ['en', 'ja'] as const;
export type XlideLanguage = (typeof XLIDE_LANGUAGE_VALUES)[number];

export interface XlideLanguageOption {
    readonly code: XlideLanguage;
    readonly label: string;
    readonly nativeLabel: string;
}

export const XLIDE_LANGUAGE_OPTIONS: readonly XlideLanguageOption[] = [
    { code: 'en', label: 'English', nativeLabel: 'English' },
    { code: 'ja', label: 'Japanese', nativeLabel: '日本語 (Japanese)' },
];

export const DEFAULT_XLIDE_LANGUAGE: XlideLanguage = 'en';

export const LOCALIZATION_README_URL =
    'https://github.com/WilliamSmithEdward/xlide_vscode/blob/main/locales/README.md';
export const LOCALIZATION_ISSUES_URL =
    'https://github.com/WilliamSmithEdward/xlide_vscode/issues';

export const LOCALIZATION_WELCOME_DISMISSED_KEY = 'xlide.localization.welcomeDismissed';

export interface LocalizationPopupCopy {
    readonly title: string;
    readonly bannerBefore: string;
    readonly bannerLinkText: string;
    readonly bannerAfter: string;
    readonly languageLabel: string;
    readonly dontShowAgain: string;
    readonly applyButton: string;
    readonly closeButton: string;
    readonly disclaimerBefore: string;
    readonly disclaimerLinkText: string;
    readonly disclaimerAfter: string;
}

export const LOCALIZATION_POPUP_COPY: Readonly<Record<XlideLanguage, LocalizationPopupCopy>> = {
    en: {
        title: 'XLIDE Language',
        bannerBefore: 'XLIDE is now actively developing localization support! If you would like to contribute, please see ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Language',
        dontShowAgain: "Don't show this again",
        applyButton: 'Apply',
        closeButton: 'Close',
        disclaimerBefore: 'Non-English language has been fully AI generated. If you see something that is not correct please file an issue at ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    ja: {
        title: 'XLIDE の言語設定',
        bannerBefore: 'XLIDE では多言語対応を積極的に開発しています。翻訳へのご協力については ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: ' をご覧ください。',
        languageLabel: '言語',
        dontShowAgain: '次回から表示しない',
        applyButton: '適用',
        closeButton: '閉じる',
        disclaimerBefore: '英語以外の言語はすべて AI によって生成されています。誤りや不自然な表現を見つけた場合は、',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: ' に Issue を起票してください。',
    },
};

export function normalizeXlideLanguage(value: unknown): XlideLanguage {
    if (typeof value === 'string') {
        const lower = value.trim().toLowerCase().replace(/_/g, '-');
        if ((XLIDE_LANGUAGE_VALUES as readonly string[]).includes(lower)) {
            return lower as XlideLanguage;
        }
    }
    return DEFAULT_XLIDE_LANGUAGE;
}

const REGIONAL_LANGUAGE_ALIASES: Readonly<Record<string, string>> = {
    'zh': 'zh-cn',
    'zh-hans': 'zh-cn',
    'zh-sg': 'zh-cn',
    'zh-hant': 'zh-tw',
    'zh-hk': 'zh-tw',
    'zh-mo': 'zh-tw',
    'pt': 'pt-br',
    'pt-pt': 'pt-br',
};

/**
 * Detects the best available XLIDE language matching a VS Code / OS BCP-47
 * locale tag (such as `vscode.env.language`), falling back to `'en'` when no
 * shipped language pack matches.
 */
export function detectPreferredXlideLanguage(vscodeEnvLanguage: string | undefined): XlideLanguage {
    if (typeof vscodeEnvLanguage !== 'string') {
        return DEFAULT_XLIDE_LANGUAGE;
    }
    const normalized = vscodeEnvLanguage.trim().toLowerCase().replace(/_/g, '-');
    if (normalized.length === 0) {
        return DEFAULT_XLIDE_LANGUAGE;
    }
    const available = XLIDE_LANGUAGE_VALUES as readonly string[];
    if (available.includes(normalized)) {
        return normalized as XlideLanguage;
    }
    const aliased = REGIONAL_LANGUAGE_ALIASES[normalized];
    if (aliased && available.includes(aliased)) {
        return aliased as XlideLanguage;
    }
    const primary = normalized.split('-')[0];
    if (primary && available.includes(primary)) {
        return primary as XlideLanguage;
    }
    const primaryAliased = primary ? REGIONAL_LANGUAGE_ALIASES[primary] : undefined;
    if (primaryAliased && available.includes(primaryAliased)) {
        return primaryAliased as XlideLanguage;
    }
    return DEFAULT_XLIDE_LANGUAGE;
}

/**
 * Resolves the initial dropdown language for the startup language picker:
 * uses the user's explicitly configured `xlide.language` value when present,
 * otherwise detects `vscode.env.language`, falling back to `'en'`.
 */
export function resolveInitialPopupLanguage(
    explicitConfigured: unknown,
    vscodeEnvLanguage: string | undefined,
): XlideLanguage {
    if (typeof explicitConfigured === 'string' && explicitConfigured.trim().length > 0) {
        const lower = explicitConfigured.trim().toLowerCase().replace(/_/g, '-');
        if ((XLIDE_LANGUAGE_VALUES as readonly string[]).includes(lower)) {
            return lower as XlideLanguage;
        }
    }
    return detectPreferredXlideLanguage(vscodeEnvLanguage);
}

export function xlideLanguageOptionFor(code: XlideLanguage): XlideLanguageOption {
    return XLIDE_LANGUAGE_OPTIONS.find((option) => option.code === code) ?? XLIDE_LANGUAGE_OPTIONS[0];
}

export function renderLanguagePickerHtml(
    initialLanguage: XlideLanguage,
    showDontShowAgain: boolean,
    initialDismissed: boolean,
): string {
    const nonce = randomNonce();
    const copy = LOCALIZATION_POPUP_COPY[initialLanguage];
    const copyJson = JSON.stringify(LOCALIZATION_POPUP_COPY).replace(/</g, '\\u003c');
    const optionsHtml = XLIDE_LANGUAGE_OPTIONS.map((option) => (
        `<option value="${escapeAttr(option.code)}"${option.code === initialLanguage ? ' selected' : ''}>${escapeHtml(option.nativeLabel)}</option>`
    )).join('');

    return `<!DOCTYPE html>
<html lang="${escapeAttr(initialLanguage)}">
<head>
    ${webviewHeadHtml(nonce, copy.title)}
    <style nonce="${nonce}">
        ${WEBVIEW_BODY_CSS}
        ${xlideAccentPaletteCss}
        body {
            margin: 0;
            padding: 20px 24px;
            max-width: 560px;
            color: var(--vscode-foreground);
            background: var(--vscode-editor-background);
            font-family: var(--vscode-font-family);
            font-size: var(--vscode-font-size);
            line-height: 1.5;
        }
        h1 {
            margin: 0 0 12px;
            font-size: 1.35em;
            font-weight: 600;
        }
        .banner {
            margin: 0 0 18px;
            padding: 10px 12px;
            border-left: 3px solid var(--xlide-accent, var(--vscode-focusBorder));
            background: var(--vscode-textBlockQuote-background, rgba(127, 127, 127, 0.1));
            border-radius: 3px;
        }
        .field {
            margin: 0 0 16px;
        }
        .field label {
            display: block;
            margin-bottom: 6px;
            font-weight: 600;
        }
        select {
            width: 100%;
            max-width: 320px;
            padding: 6px 8px;
            border: 1px solid var(--vscode-dropdown-border, var(--vscode-input-border));
            border-radius: 3px;
            background: var(--vscode-dropdown-background);
            color: var(--vscode-dropdown-foreground);
            font: inherit;
        }
        select:focus {
            outline: 1px solid var(--vscode-focusBorder);
        }
        .checkboxRow {
            display: flex;
            align-items: center;
            gap: 8px;
            margin: 0 0 18px;
            cursor: pointer;
        }
        .checkboxRow input {
            margin: 0;
            width: 15px;
            height: 15px;
        }
        .actions {
            display: flex;
            gap: 8px;
            margin: 0 0 22px;
        }
        button {
            padding: 6px 14px;
            border: 1px solid transparent;
            border-radius: 3px;
            font: inherit;
            cursor: pointer;
        }
        button.primary {
            background: var(--vscode-button-background);
            color: var(--vscode-button-foreground);
        }
        button.primary:hover {
            background: var(--vscode-button-hoverBackground);
        }
        button.secondary {
            background: var(--vscode-button-secondaryBackground);
            color: var(--vscode-button-secondaryForeground);
        }
        button.secondary:hover {
            background: var(--vscode-button-secondaryHoverBackground);
        }
        .disclaimer {
            margin-top: 16px;
            padding-top: 12px;
            border-top: 1px solid var(--vscode-panel-border, rgba(127, 127, 127, 0.25));
            font-size: 0.9em;
            color: var(--vscode-descriptionForeground);
        }
        a {
            color: var(--vscode-textLink-foreground);
            text-decoration: none;
        }
        a:hover {
            text-decoration: underline;
        }
    </style>
</head>
<body>
    <h1 id="title">${escapeHtml(copy.title)}</h1>
    <div class="banner">
        <span id="bannerBefore">${escapeHtml(copy.bannerBefore)}</span><a id="bannerLink" href="${escapeAttr(LOCALIZATION_README_URL)}">${escapeHtml(copy.bannerLinkText)}</a><span id="bannerAfter">${escapeHtml(copy.bannerAfter)}</span>
    </div>
    <div class="field">
        <label id="languageLabel" for="languageSelect">${escapeHtml(copy.languageLabel)}</label>
        <select id="languageSelect">${optionsHtml}</select>
    </div>
    ${showDontShowAgain ? `
    <label class="checkboxRow">
        <input id="dontShowAgain" type="checkbox"${initialDismissed ? ' checked' : ''}>
        <span id="dontShowAgainLabel">${escapeHtml(copy.dontShowAgain)}</span>
    </label>` : ''}
    <div class="actions">
        <button id="applyBtn" class="primary" type="button">${escapeHtml(copy.applyButton)}</button>
        <button id="closeBtn" class="secondary" type="button">${escapeHtml(copy.closeButton)}</button>
    </div>
    <p class="disclaimer">
        <span id="disclaimerBefore">${escapeHtml(copy.disclaimerBefore)}</span><a id="disclaimerLink" href="${escapeAttr(LOCALIZATION_ISSUES_URL)}">${escapeHtml(copy.disclaimerLinkText)}</a><span id="disclaimerAfter">${escapeHtml(copy.disclaimerAfter)}</span>
    </p>
    <script nonce="${nonce}">
        const vscode = acquireVsCodeApi();
        const COPY = ${copyJson};
        const select = document.getElementById('languageSelect');
        const dontShowCheckbox = document.getElementById('dontShowAgain');

        function applyCopy(lang) {
            const c = COPY[lang] || COPY.en;
            document.documentElement.lang = lang;
            document.getElementById('title').textContent = c.title;
            document.getElementById('bannerBefore').textContent = c.bannerBefore;
            document.getElementById('bannerLink').textContent = c.bannerLinkText;
            document.getElementById('bannerAfter').textContent = c.bannerAfter;
            document.getElementById('languageLabel').textContent = c.languageLabel;
            const dontShowLabel = document.getElementById('dontShowAgainLabel');
            if (dontShowLabel) {
                dontShowLabel.textContent = c.dontShowAgain;
            }
            document.getElementById('applyBtn').textContent = c.applyButton;
            document.getElementById('closeBtn').textContent = c.closeButton;
            document.getElementById('disclaimerBefore').textContent = c.disclaimerBefore;
            document.getElementById('disclaimerLink').textContent = c.disclaimerLinkText;
            document.getElementById('disclaimerAfter').textContent = c.disclaimerAfter;
        }

        select.addEventListener('change', () => {
            applyCopy(select.value);
        });

        document.getElementById('applyBtn').addEventListener('click', () => {
            vscode.postMessage({
                type: 'apply',
                language: select.value,
                dontShowAgain: dontShowCheckbox ? dontShowCheckbox.checked : undefined,
            });
        });

        document.getElementById('closeBtn').addEventListener('click', () => {
            vscode.postMessage({
                type: 'close',
                dontShowAgain: dontShowCheckbox ? dontShowCheckbox.checked : undefined,
            });
        });

        document.getElementById('bannerLink').addEventListener('click', (event) => {
            event.preventDefault();
            vscode.postMessage({ type: 'openExternal', url: ${JSON.stringify(LOCALIZATION_README_URL)} });
        });

        document.getElementById('disclaimerLink').addEventListener('click', (event) => {
            event.preventDefault();
            vscode.postMessage({ type: 'openExternal', url: ${JSON.stringify(LOCALIZATION_ISSUES_URL)} });
        });
    </script>
</body>
</html>`;
}
