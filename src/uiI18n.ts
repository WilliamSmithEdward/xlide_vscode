// Extension-layer localization runtime for `xlide_vscode`-specific UI surfaces
// (sidebar, webviews, tree/outline views, status bars, commands, notifications,
// quick picks, and code actions).
//
// Kept separate from `src/analyzer/i18n.ts` so the shared analyzer catalog and
// `locales/<lang>.json` packs remain 100% host-agnostic for `xlide_vbide`,
// while VS Code UI translations live in `locales/ui.<lang>.json`.
// Pure TypeScript with zero `vscode` and zero Node-builtin dependencies.

export type UiMessageParams = Readonly<Record<string, string | number | boolean | null | undefined>>;

export interface UiLocaleCatalogValidationIssue {
    kind: 'unknown-key' | 'placeholder-mismatch' | 'empty-template';
    key: string;
    missingPlaceholders?: string[];
    extraPlaceholders?: string[];
}

const PLACEHOLDER_RE = /\{([A-Za-z_][A-Za-z0-9_]*)\}/g;

const canonicalUiMessages = new Map<string, string>();
let activeUiOverrides: Map<string, string> | null = null;
let activeUiLanguage = 'en';

export type UiLanguageChangeListener = (language: string) => void;
const uiLanguageChangeListeners = new Set<UiLanguageChangeListener>();

/**
 * Subscribes to post-catalog-apply UI language changes. Fired by the extension
 * localization controller only after analyzer messages, UI messages, and worker
 * catalogs have all been updated for the new language.
 */
export function onDidChangeUiLanguage(listener: UiLanguageChangeListener): { dispose(): void } {
    uiLanguageChangeListeners.add(listener);
    return {
        dispose: () => {
            uiLanguageChangeListeners.delete(listener);
        },
    };
}

/** Fires all registered `onDidChangeUiLanguage` listeners for the active language. */
export function notifyUiLanguageChanged(): void {
    const lang = activeUiLanguage;
    for (const listener of [...uiLanguageChangeListeners]) {
        listener(lang);
    }
}

/**
 * Registers canonical English (`en`) UI templates from extension modules or
 * catalog slices without circular imports.
 */
export function registerCanonicalUiMessages(entries: Readonly<Record<string, string>>): void {
    for (const [key, template] of Object.entries(entries)) {
        canonicalUiMessages.set(key, template);
    }
}

/**
 * Injects a localized UI message catalog (or `null` to restore canonical English).
 * Any key omitted or empty in `catalog` automatically falls back to `en`.
 */
export function setUiMessages(catalog: Readonly<Record<string, string>> | null, language = 'en'): void {
    if (!catalog) {
        activeUiOverrides = null;
        activeUiLanguage = 'en';
        return;
    }
    const map = new Map<string, string>();
    for (const [key, value] of Object.entries(catalog)) {
        if (typeof value === 'string' && value.length > 0) {
            map.set(key, value);
        }
    }
    activeUiOverrides = map;
    activeUiLanguage = language;
}

/** Restores the default canonical English (`en`) UI catalog. */
export function resetUiMessages(): void {
    activeUiOverrides = null;
    activeUiLanguage = 'en';
}

const RTL_PRIMARY_SUBTAGS = new Set(['ar', 'arz', 'ur', 'fa', 'he']);

/** Returns `'rtl'` for right-to-left BCP-47 language codes (`ar`, `arz`, `ur`) and `'ltr'` otherwise. */
export function textDirectionForLanguage(code: string | undefined): 'ltr' | 'rtl' {
    if (typeof code !== 'string') {
        return 'ltr';
    }
    const normalized = code.trim().toLowerCase().replace(/_/g, '-');
    const primary = normalized.split('-')[0];
    return RTL_PRIMARY_SUBTAGS.has(normalized) || (primary !== undefined && RTL_PRIMARY_SUBTAGS.has(primary))
        ? 'rtl'
        : 'ltr';
}

/** Returns the BCP-47 language code currently active for extension UI surfaces (`'en'` by default). */
export function getActiveUiLanguage(): string {
    return activeUiLanguage;
}

/** Returns `'ltr'` or `'rtl'` for the currently active extension UI language. */
export function getActiveUiTextDirection(): 'ltr' | 'rtl' {
    return textDirectionForLanguage(activeUiLanguage);
}

/** Returns true when a non-English UI override catalog is currently active. */
export function hasActiveUiMessages(): boolean {
    return activeUiOverrides !== null;
}

/** Returns a snapshot of the canonical English (`en`) UI message catalog. */
export function getCanonicalUiMessages(): Readonly<Record<string, string>> {
    const out: Record<string, string> = {};
    for (const [key, value] of canonicalUiMessages) {
        out[key] = value;
    }
    return out;
}

/** Returns a snapshot of the effective UI message catalog (`en` merged with active overrides). */
export function getUiMessages(): Readonly<Record<string, string>> {
    const out = getCanonicalUiMessages() as Record<string, string>;
    if (activeUiOverrides) {
        for (const [key, value] of activeUiOverrides) {
            out[key] = value;
        }
    }
    return out;
}

/** Extracts the set of named `{placeholder}` identifiers in a UI message template. */
export function extractUiPlaceholders(template: string): Set<string> {
    const found = new Set<string>();
    PLACEHOLDER_RE.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = PLACEHOLDER_RE.exec(template)) !== null) {
        found.add(match[1]);
    }
    return found;
}

/**
 * Translates an extension UI message key using the active UI locale catalog
 * with per-key `en` fallback and named `{placeholder}` interpolation.
 */
export function uiT(key: string, params?: UiMessageParams): string {
    const template = activeUiOverrides?.get(key) ?? canonicalUiMessages.get(key) ?? key;
    if (!params) {
        return template;
    }
    return template.replace(PLACEHOLDER_RE, (whole, name: string) => (
        Object.prototype.hasOwnProperty.call(params, name) ? String(params[name]) : whole
    ));
}

/**
 * Returns a `{ [shortKey]: translatedText }` slice for all canonical UI keys
 * starting with `prefix` (for example `'ui.pqEditor.'`), suitable for passing
 * into webview client scripts via JSON.
 */
export function getUiMessageSlice(prefix: string): Record<string, string> {
    const out: Record<string, string> = {};
    for (const key of canonicalUiMessages.keys()) {
        if (key.startsWith(prefix)) {
            out[key.slice(prefix.length)] = uiT(key);
        }
    }
    return out;
}

/**
 * Validates an external `locales/ui.<lang>.json` catalog against canonical `en`:
 * flags unknown keys, empty templates, and any key whose `{placeholder}` set
 * differs from the canonical English template.
 */
export function validateUiLocaleCatalog(
    catalog: Readonly<Record<string, string>>,
): UiLocaleCatalogValidationIssue[] {
    const issues: UiLocaleCatalogValidationIssue[] = [];
    for (const [key, value] of Object.entries(catalog)) {
        const canonical = canonicalUiMessages.get(key);
        if (canonical === undefined) {
            issues.push({ kind: 'unknown-key', key });
            continue;
        }
        if (typeof value !== 'string' || value.trim().length === 0) {
            issues.push({ kind: 'empty-template', key });
            continue;
        }
        const expected = extractUiPlaceholders(canonical);
        const actual = extractUiPlaceholders(value);
        const missing = [...expected].filter((name) => !actual.has(name)).sort();
        const extra = [...actual].filter((name) => !expected.has(name)).sort();
        if (missing.length > 0 || extra.length > 0) {
            issues.push({
                kind: 'placeholder-mismatch',
                key,
                ...(missing.length > 0 ? { missingPlaceholders: missing } : {}),
                ...(extra.length > 0 ? { extraPlaceholders: extra } : {}),
            });
        }
    }
    return issues;
}
