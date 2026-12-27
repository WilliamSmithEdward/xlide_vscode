import { readExtensionTextAsset } from '../extensionAssets';
import { getActiveUiLanguage, getActiveUiTextDirection, hasActiveUiMessages } from '../uiI18n';
import { escapeAttr, randomNonce } from './html';
import { WEBVIEW_TOAST_HTML, WEBVIEW_TOAST_SCRIPT, webviewHeadHtml, type WebviewHeadOptions } from './page';
import { getStarfallCss, starfallCssEntryForHtmlAsset, type XlideStarfallCssEntry } from './starfallCss';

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
    return html.replace(/__XLIDE_SLOT_\d+__/g, (token) =>
        Object.prototype.hasOwnProperty.call(slotValues, token) ? slotValues[token] : token,
    );
}

export interface StarfallWebviewHtmlOptions {
    /** Extension-root-relative path to the HTML template asset. */
    htmlAssetPath: string;
    /** Document title inserted into the shared CSP head block. */
    title: string;
    /** Optional split StarfallCSS entry name; inferred automatically from `htmlAssetPath` when omitted. */
    cssEntry?: XlideStarfallCssEntry;
    /** Optional CSP head overrides (e.g. workerSrc, imgSrc, allowScripts). */
    headOptions?: WebviewHeadOptions;
    /** Optional caller-supplied CSP nonce; defaults to randomNonce(). */
    nonce?: string;
    /** Extension-root-relative path to a JS asset rendered via renderWebviewTemplate. */
    jsAssetPath?: string;
    /** Substitutions passed to renderWebviewTemplate when jsAssetPath is set. */
    jsSubstitutions?: Readonly<Record<string, string>>;
    /** Pre-rendered JS string when the caller applies custom JS transformations. */
    js?: string;
    /** Template slot name for the rendered JS; defaults to 'js'. */
    jsSlotName?: string;
    /** Inject `assets/webview/common.js` into the `{{commonScript}}` slot when true or when the template references it. */
    includeCommonScript?: boolean;
    /** Direct template substitutions merged alongside `nonce`. */
    substitutions?: Readonly<Record<string, string>>;
    /** Protected dynamic slots merged alongside `head`, `css`, and `js`. */
    slots?: Readonly<Record<string, string>>;
    /** Exact HTML string replacements applied only when a non-English UI locale is active. */
    localizedReplacements?: ReadonlyArray<readonly [string, string]>;
    /** When true, each localized replacement uses `replaceAll`. */
    replaceAll?: boolean;
    /** Optional custom HTML transform applied only when a non-English locale is active. */
    transformLocalizedHtml?: (html: string) => string;
}

/**
 * Standard StarfallCSS webview renderer: generates a CSP nonce, builds the
 * shared head block, injects StarfallCSS, optionally loads the JS asset, and
 * delegates to `renderLocalizedWebviewTemplate`.
 */
export function renderStarfallWebviewHtml(options: StarfallWebviewHtmlOptions): string {
    const nonce = options.nonce ?? randomNonce();
    const resolvedJs =
        options.js !== undefined
            ? options.js
            : options.jsAssetPath !== undefined
              ? renderWebviewTemplate(options.jsAssetPath, options.jsSubstitutions ?? {})
              : undefined;
    const head = webviewHeadHtml(nonce, options.title, options.headOptions);
    const cssEntry = options.cssEntry ?? starfallCssEntryForHtmlAsset(options.htmlAssetPath);
    if (!cssEntry) {
        throw new Error(`No split StarfallCSS entry configured for webview template: ${options.htmlAssetPath}`);
    }
    const css = getStarfallCss(cssEntry);
    const callerSlots = options.slots ?? {};
    const htmlTemplate = readExtensionTextAsset(options.htmlAssetPath);
    const hasCallerSlot = (name: string): boolean => Object.prototype.hasOwnProperty.call(callerSlots, name);
    const shouldIncludeCommon =
        options.includeCommonScript === true ||
        (options.includeCommonScript !== false &&
            !hasCallerSlot('commonScript') &&
            htmlTemplate.includes('{{commonScript}}'));
    const commonScript = shouldIncludeCommon ? renderWebviewTemplate('assets/webview/common.js', {}) : undefined;
    const autoToastHtml =
        !hasCallerSlot('toastHtml') && htmlTemplate.includes('{{toastHtml}}') ? WEBVIEW_TOAST_HTML : undefined;
    const autoToastScript =
        !hasCallerSlot('toastScript') && htmlTemplate.includes('{{toastScript}}') ? WEBVIEW_TOAST_SCRIPT : undefined;
    const slots: Record<string, string> = {
        head,
        css,
        ...(commonScript !== undefined ? { commonScript } : {}),
        ...(autoToastHtml !== undefined ? { toastHtml: autoToastHtml } : {}),
        ...(autoToastScript !== undefined ? { toastScript: autoToastScript } : {}),
        ...(resolvedJs !== undefined ? { [options.jsSlotName ?? 'js']: resolvedJs } : {}),
        ...callerSlots,
    };
    return renderLocalizedWebviewTemplate({
        assetRelativePath: options.htmlAssetPath,
        substitutions: { nonce, ...(options.substitutions ?? {}) },
        slots,
        localizedReplacements: options.localizedReplacements,
        replaceAll: options.replaceAll,
        transformLocalizedHtml: options.transformLocalizedHtml,
    });
}
