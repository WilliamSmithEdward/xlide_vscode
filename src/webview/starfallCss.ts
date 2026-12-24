import { readExtensionTextAsset } from '../extensionAssets';

/**
 * Returns the compiled StarfallCSS stylesheet for XLIDE webviews.
 * Loaded from disk on desktop and from the esbuild-inlined asset map on web,
 * preserving localResourceRoots: [] and nonce-pinned <style nonce="..."> CSP.
 */
export function getStarfallCss(): string {
    return readExtensionTextAsset('assets/webview/xlide.starfall.css');
}
