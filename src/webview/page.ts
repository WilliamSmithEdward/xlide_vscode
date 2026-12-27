import { escapeAttr, escapeHtml, randomNonce } from './html';
import { sf, sfSlot } from './sf';
import { getStarfallCss } from './starfallCss';
import { getActiveUiLanguage, getActiveUiTextDirection } from '../uiI18n';

export interface WebviewHeadOptions {
    /** Include script-src 'nonce-...' (default true). */
    allowScripts?: boolean;
    /** Optional img-src policy (e.g. "data: blob:"). */
    imgSrc?: string;
    /** Optional worker-src policy (e.g. "blob:"). */
    workerSrc?: string;
    /** Override style-src policy; defaults to "'nonce-<nonce>'". */
    styleSrc?: string;
}

/** Charset/CSP/viewport/title head block shared by all XLIDE webviews. */
export function webviewHeadHtml(nonce: string, title: string, options: WebviewHeadOptions = {}): string {
    const directives = ["default-src 'none'"];
    if (options.imgSrc) {
        directives.push(`img-src ${options.imgSrc}`);
    }
    if (options.workerSrc) {
        directives.push(`worker-src ${options.workerSrc}`);
    }
    directives.push(`style-src ${options.styleSrc ?? `'nonce-${nonce}'`}`);
    if (options.allowScripts !== false) {
        directives.push(`script-src 'nonce-${nonce}'`);
    }
    return `<meta charset="UTF-8">
    <meta http-equiv="Content-Security-Policy" content="${directives.join('; ')};">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>${escapeHtml(title)}</title>`;
}

export interface WebviewMessagePageOptions {
    title: string;
    heading: string;
    subtitle?: string;
    /** Optional pre-escaped HTML body inserted below the subtitle. */
    bodyHtml?: string;
    help?: string;
}

/** Script-free status/message page shared by feature panels, styled with StarfallCSS. */
export function renderWebviewMessagePageHtml(options: WebviewMessagePageOptions): string {
    const nonce = randomNonce();
    const lines = [`<h1 data-sf="${sf('xlide-heading')}">${escapeHtml(options.heading)}</h1>`];
    if (options.subtitle !== undefined) {
        lines.push(`<div class="subtle" data-sf="${sf('xlide-subtle')}">${escapeHtml(options.subtitle)}</div>`);
    }
    if (options.bodyHtml) {
        lines.push(options.bodyHtml);
    }
    if (options.help) {
        lines.push(`<div class="help" data-sf="${sf('xlide-subtle')} mt:3">${escapeHtml(options.help)}</div>`);
    }
    return /* html */ `<!DOCTYPE html>
<html lang="${escapeAttr(getActiveUiLanguage())}" dir="${getActiveUiTextDirection()}">
<head>
    ${webviewHeadHtml(nonce, options.title, { allowScripts: false })}
    <style nonce="${nonce}">
${getStarfallCss('core')}
    </style>
</head>
<body data-sf="${sf('xlide-page')}">
    <main data-sf="${sf('xlide-main')}">
        ${lines.join('\n        ')}
    </main>
</body>
</html>`;
}

/** Script-free error page shared by the feature panels, styled with StarfallCSS. */
export function renderWebviewErrorPageHtml(options: {
    title: string;
    heading: string;
    subtitle: string;
    error: string;
    help?: string;
}): string {
    return renderWebviewMessagePageHtml({
        title: options.title,
        heading: options.heading,
        subtitle: options.subtitle,
        bodyHtml: `<div class="error" data-sf="${sf('xlide-error-box')}">${escapeHtml(options.error)}</div>`,
        help: options.help,
    });
}

export function statHtml(value: string | number, label: string): string {
    return `<div class="stat" data-sf="${sf('xlide-stat')}"><strong data-sf="${sfSlot<'xlide-stat'>('@value')}">${escapeHtml(String(value))}</strong><span data-sf="${sfSlot<'xlide-stat'>('@label')}">${escapeHtml(label)}</span></div>`;
}

export const WEBVIEW_TOAST_HTML = `<div class="toast" id="toast" data-sf="${sf('xlide-toast')}" role="status" aria-live="polite"></div>`;

/** In-webview toast helper; supports both legacy .visible and Starfall data-state="open". */
export const WEBVIEW_TOAST_SCRIPT = `const toast = document.getElementById('toast');
        let toastTimer;
        function showToast(message) {
            toast.textContent = message;
            toast.classList.add('visible');
            toast.setAttribute('data-state', 'open');
            clearTimeout(toastTimer);
            toastTimer = setTimeout(() => {
                toast.classList.remove('visible');
                toast.removeAttribute('data-state');
            }, 2600);
        }`;
