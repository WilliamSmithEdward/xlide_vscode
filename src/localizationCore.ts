// Pure, host-agnostic language metadata and UI copy for XLIDE localization.
// Kept free of `vscode` imports so settings schemas, sidebar models, and unit
// tests can import it directly.

import { escapeAttr, escapeHtml, randomNonce } from './webview/html';
import { webviewHeadHtml } from './webview/page';
import { WEBVIEW_BODY_CSS, xlideAccentPaletteCss } from './webview/styles';

export const XLIDE_LANGUAGE_VALUES = [
    'en',
    'ja',
    'de',
    'es',
    'fr',
    'pt-br',
    'zh-cn',
    'zh-tw',
    'ko',
    'it',
] as const;
export type XlideLanguage = (typeof XLIDE_LANGUAGE_VALUES)[number];

export interface XlideLanguageOption {
    readonly code: XlideLanguage;
    readonly label: string;
    readonly nativeLabel: string;
    readonly enumDescription: string;
}

export const XLIDE_LANGUAGE_OPTIONS: readonly XlideLanguageOption[] = [
    { code: 'en', label: 'English', nativeLabel: 'English', enumDescription: 'English' },
    { code: 'ja', label: 'Japanese', nativeLabel: '日本語 (Japanese)', enumDescription: '日本語 (Japanese) - AI generated' },
    { code: 'de', label: 'German', nativeLabel: 'Deutsch (German)', enumDescription: 'Deutsch (German) - AI generated' },
    { code: 'es', label: 'Spanish', nativeLabel: 'Español (Spanish)', enumDescription: 'Español (Spanish) - AI generated' },
    { code: 'fr', label: 'French', nativeLabel: 'Français (French)', enumDescription: 'Français (French) - AI generated' },
    { code: 'pt-br', label: 'Portuguese (Brazil)', nativeLabel: 'Português (Brasil)', enumDescription: 'Português (Brasil) - AI generated' },
    { code: 'zh-cn', label: 'Simplified Chinese', nativeLabel: '简体中文 (Simplified Chinese)', enumDescription: '简体中文 (Simplified Chinese) - AI generated' },
    { code: 'zh-tw', label: 'Traditional Chinese', nativeLabel: '繁體中文 (Traditional Chinese)', enumDescription: '繁體中文 (Traditional Chinese) - AI generated' },
    { code: 'ko', label: 'Korean', nativeLabel: '한국어 (Korean)', enumDescription: '한국어 (Korean) - AI generated' },
    { code: 'it', label: 'Italian', nativeLabel: 'Italiano (Italian)', enumDescription: 'Italiano (Italian) - AI generated' },
];

export const XLIDE_LANGUAGE_ENUM_DESCRIPTIONS: readonly string[] = XLIDE_LANGUAGE_OPTIONS.map((o) => o.enumDescription);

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
    de: {
        title: 'XLIDE-Sprache',
        bannerBefore: 'XLIDE entwickelt aktiv Unterstützung für mehrere Sprachen! Wenn Sie mitwirken möchten, lesen Sie bitte ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Sprache',
        dontShowAgain: 'Nicht mehr anzeigen',
        applyButton: 'Übernehmen',
        closeButton: 'Schließen',
        disclaimerBefore: 'Nicht-englische Übersetzungen wurden vollständig KI-generiert. Wenn Ihnen ein Fehler auffällt, melden Sie bitte ein Issue unter ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    es: {
        title: 'Idioma de XLIDE',
        bannerBefore: '¡XLIDE está desarrollando activamente soporte de localización! Si deseas contribuir, consulta ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Idioma',
        dontShowAgain: 'No volver a mostrar esto',
        applyButton: 'Aplicar',
        closeButton: 'Cerrar',
        disclaimerBefore: 'Los idiomas distintos del inglés han sido generados íntegramente por IA. Si observas algo incorrecto, abre un issue en ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    fr: {
        title: 'Langue de XLIDE',
        bannerBefore: 'XLIDE développe activement la prise en charge multilingue ! Si vous souhaitez contribuer, veuillez consulter ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Langue',
        dontShowAgain: 'Ne plus afficher ce message',
        applyButton: 'Appliquer',
        closeButton: 'Fermer',
        disclaimerBefore: 'Les traductions hors anglais ont été entièrement générées par IA. Si vous remarquez une erreur, veuillez ouvrir un ticket sur ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    'pt-br': {
        title: 'Idioma do XLIDE',
        bannerBefore: 'O XLIDE está desenvolvendo ativamente suporte a localização! Se você quiser contribuir, consulte ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Idioma',
        dontShowAgain: 'Não mostrar novamente',
        applyButton: 'Aplicar',
        closeButton: 'Fechar',
        disclaimerBefore: 'Os idiomas diferentes do inglês foram totalmente gerados por IA. Se você encontrar algo incorreto, abra uma issue em ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    'zh-cn': {
        title: 'XLIDE 语言设置',
        bannerBefore: 'XLIDE 正在积极开发多语言本地化支持！如果您愿意参与贡献，请参阅 ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '。',
        languageLabel: '语言',
        dontShowAgain: '不再显示此提示',
        applyButton: '应用',
        closeButton: '关闭',
        disclaimerBefore: '非英语语言包均由 AI 自动生成。如果您发现任何不准确之处，请在 ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: ' 提交 Issue。',
    },
    'zh-tw': {
        title: 'XLIDE 語言設定',
        bannerBefore: 'XLIDE 正在積極開發多語言在地化支援！如果您願意參與貢獻，請參閱 ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '。',
        languageLabel: '語言',
        dontShowAgain: '不再顯示此提示',
        applyButton: '套用',
        closeButton: '關閉',
        disclaimerBefore: '非英語語言包均由 AI 自動產生。如果您發現任何不準確之處，請在 ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: ' 提交 Issue。',
    },
    ko: {
        title: 'XLIDE 언어 설정',
        bannerBefore: 'XLIDE는 현재 다국어 현지화 지원을 활발히 개발하고 있습니다! 기여에 관심이 있으시다면 ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: ' 문서를 참고해 주세요.',
        languageLabel: '언어',
        dontShowAgain: '다시 표시하지 않음',
        applyButton: '적용',
        closeButton: '닫기',
        disclaimerBefore: '영어 이외의 언어는 모두 AI로 생성되었습니다. 어색하거나 잘못된 번역을 발견하시면 ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: ' 저장소에 Issue를 등록해 주세요.',
    },
    it: {
        title: 'Lingua di XLIDE',
        bannerBefore: 'XLIDE sta sviluppando attivamente il supporto per la localizzazione! Se desideri contribuire, consulta ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Lingua',
        dontShowAgain: 'Non mostrare più',
        applyButton: 'Applica',
        closeButton: 'Chiudi',
        disclaimerBefore: 'Le traduzioni non in inglese sono state interamente generate tramite IA. Se noti qualcosa di non corretto, apri una issue su ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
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
        :root {
            ${xlideAccentPaletteCss()}
        }
        *, *::before, *::after {
            box-sizing: border-box;
        }
        ${WEBVIEW_BODY_CSS}
        body {
            margin: 0;
            padding: 20px 24px;
            max-width: 600px;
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
            border-left: 3px solid var(--xlide-accent-border, var(--vscode-focusBorder));
            background: var(--vscode-textBlockQuote-background, rgba(127, 127, 127, 0.1));
            border-radius: 3px;
            overflow-wrap: anywhere;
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
            max-width: 360px;
            min-width: 0;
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
            align-items: flex-start;
            gap: 8px;
            margin: 0 0 18px;
            cursor: pointer;
        }
        .checkboxRow input {
            flex-shrink: 0;
            margin: 3px 0 0;
            width: 15px;
            height: 15px;
        }
        .actions {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            margin: 0 0 22px;
        }
        button {
            flex-shrink: 0;
            white-space: nowrap;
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
            overflow-wrap: anywhere;
        }
        a {
            color: var(--vscode-textLink-foreground);
            text-decoration: none;
            overflow-wrap: anywhere;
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
            document.title = c.title;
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
