import { readExtensionTextAsset } from '../extensionAssets';
import { getActiveUiLanguage, getActiveUiTextDirection, hasActiveUiMessages } from '../uiI18n';
import { escapeAttr } from './html';

/**
 * Fills a webview template/asset (assets/webview/*) loaded from disk at
 * runtime. Templates mark dynamic regions with {{placeholder}} tokens; every
 * token must have a substitution and every file is expected to end with a
 * single trailing newline (trimmed here so embedding a .css/.js body between
 * template lines reproduces the original inline layout byte for byte).
 *
 * Substitution values are inserted verbatim and never re-scanned, so model
 * JSON or user content containing '{{' cannot corrupt the output.
 */
export function renderWebviewTemplate(
    assetRelativePath: string,
    substitutions: Readonly<Record<string, string>>,
): string {
    const template = readExtensionTextAsset(assetRelativePath).replace(/\n$/, '');
    return template.replace(/\{\{([A-Za-z0-9]+)\}\}/g, (token, key: string) => {
        const value = substitutions[key];
        if (value === undefined) {
            throw new Error(`Webview template ${assetRelativePath}: no substitution for ${token}`);
        }
        return value;
    });
}

export interface LocalizedWebviewTemplateOptions {
    /** Extension-root-relative path to the HTML template asset. */
    assetRelativePath: string;
    /** Direct template substitutions that should be present before localization. */
    substitutions?: Readonly<Record<string, string>>;
    /**
     * Dynamic slots protected from localization string replacements (for example
     * head, css, js, or user-supplied HTML fragments). Keys are template
     * placeholder names (e.g. `head`, `css`, `js`).
     */
    slots?: Readonly<Record<string, string>>;
    /**
     * Exact HTML string replacements applied only when a non-English UI locale
     * is active (`hasActiveUiMessages()`).
     */
    localizedReplacements?: ReadonlyArray<readonly [string, string]>;
    /**
     * When true, each localized replacement uses `replaceAll`; defaults to
     * single `replace` to match panel templates that rely on ordered matches.
     */
    replaceAll?: boolean;
    /** Optional custom HTML transform applied only when a non-English locale is active. */
    transformLocalizedHtml?: (html: string) => string;
}

/**
 * Renders an HTML webview template with active language/direction attributes,
 * protected dynamic slots (so localized string replacements never corrupt CSS,
 * JS, or user data), and optional non-English static label replacements.
 */
export function renderLocalizedWebviewTemplate(options: LocalizedWebviewTemplateOptions): string {
    const protectedSubstitutions: Record<string, string> = { ...(options.substitutions ?? {}) };
    const slotValues: Record<string, string> = {};
    let slotIndex = 0;
    for (const [key, value] of Object.entries(options.slots ?? {})) {
        const token = `__XLIDE_SLOT_${slotIndex++}__`;
        protectedSubstitutions[key] = token;
        slotValues[token] = value;
    }

    let html = renderWebviewTemplate(options.assetRelativePath, protectedSubstitutions).replace(
        '<html lang="en">',
        () => `<html lang="${escapeAttr(getActiveUiLanguage())}" dir="${getActiveUiTextDirection()}">`,
    );

    if (hasActiveUiMessages()) {
        if (options.localizedReplacements) {
            for (const [target, replacement] of options.localizedReplacements) {
                html = options.replaceAll
                    ? html.replaceAll(target, () => replacement)
                    : html.replace(target, () => replacement);
            }
        }
        if (options.transformLocalizedHtml) {
            html = options.transformLocalizedHtml(html);
        }
    }

    if (slotIndex === 0) {
        return html;
    }
    return html.replace(/__XLIDE_SLOT_\d+__/g, (token) => (
        Object.prototype.hasOwnProperty.call(slotValues, token) ? slotValues[token] : token
    ));
}
