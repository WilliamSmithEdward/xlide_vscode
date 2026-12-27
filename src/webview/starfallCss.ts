import { readExtensionTextAsset } from '../extensionAssets';

/** Named minified, tree-shaken StarfallCSS bundle emitted per webview entry. */
export type XlideStarfallCssEntry =
    | 'core'
    | 'languagePicker'
    | 'globalSettings'
    | 'sidebar'
    | 'projectAnalysis'
    | 'moduleDependencyGraph'
    | 'projectHealth'
    | 'objectBrowser'
    | 'vbaTests'
    | 'vbaTestResults'
    | 'moduleSync'
    | 'moduleSearch'
    | 'shapeEditor'
    | 'pqEditor'
    | 'formDesigner';

const HTML_ASSET_TO_CSS_ENTRY: Readonly<Record<string, XlideStarfallCssEntry>> = {
    'assets/webview/globalSettings.html': 'globalSettings',
    'assets/webview/projectAnalysis.html': 'projectAnalysis',
    'assets/webview/moduleDependencyGraph.html': 'moduleDependencyGraph',
    'assets/webview/projectHealth.html': 'projectHealth',
    'assets/webview/objectBrowser.html': 'objectBrowser',
    'assets/webview/vbaTests.html': 'vbaTests',
    'assets/webview/vbaTestResults.html': 'vbaTestResults',
    'assets/webview/moduleSync.html': 'moduleSync',
    'assets/webview/moduleSearch.html': 'moduleSearch',
    'assets/webview/shapeEditor.html': 'shapeEditor',
    'assets/webview/pqEditor.html': 'pqEditor',
};

/** Maps a webview HTML template path to its dedicated split StarfallCSS entry. */
export function starfallCssEntryForHtmlAsset(htmlAssetPath: string): XlideStarfallCssEntry | undefined {
    return HTML_ASSET_TO_CSS_ENTRY[htmlAssetPath.replace(/\\/g, '/')];
}

/**
 * Returns the compiled StarfallCSS stylesheet for an XLIDE webview.
 * When `entry` is provided, loads that webview's minified, tree-shaken CSS
 * bundle (`assets/webview/css/<entry>.css`), cutting per-panel inline CSS size
 * by ~80-90% on both desktop and VS Code Web while preserving
 * `localResourceRoots: []` and nonce-pinned `<style nonce="...">` CSP.
 */
export function getStarfallCss(entry?: XlideStarfallCssEntry): string {
    if (entry) {
        return readExtensionTextAsset(`assets/webview/css/${entry}.css`);
    }
    return readExtensionTextAsset('assets/webview/xlide.starfall.css');
}
