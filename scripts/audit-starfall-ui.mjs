#!/usr/bin/env node
// Headless multi-theme (Dark+, Light+, High Contrast) + LTR/RTL computed-style
// audit for all 14 XLIDE StarfallCSS webview page templates using their actual
// shipped minified split CSS bundles (`assets/webview/css/<entry>.css`).
//
// Usage:
//   node scripts/audit-starfall-ui.mjs
//   node scripts/audit-starfall-ui.mjs --require-browser   # fail if no browser binary is found (CI)

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const COMPILED_CSS_PATH = path.join(ROOT, 'assets', 'webview', 'xlide.starfall.css');
const SPLIT_CSS_DIR = path.join(ROOT, 'assets', 'webview', 'css');
const CONTRAST_THEMES_PATH = path.join(ROOT, 'src', 'webview', 'starfall', 'contrast-themes.json');

const PAGE_ENTRIES = [
    { template: 'xlide-picker-page', entry: 'languagePicker' },
    { template: 'xlide-settings-page', entry: 'globalSettings' },
    { template: 'xlide-sidebar-page', entry: 'sidebar' },
    { template: 'xlide-analysis-page', entry: 'projectAnalysis' },
    { template: 'xlide-dep-graph-page', entry: 'moduleDependencyGraph' },
    { template: 'xlide-health-page', entry: 'projectHealth' },
    { template: 'xlide-object-browser-page', entry: 'objectBrowser' },
    { template: 'xlide-vba-tests-page', entry: 'vbaTests' },
    { template: 'xlide-test-results-page', entry: 'vbaTestResults' },
    { template: 'xlide-module-sync-page', entry: 'moduleSync' },
    { template: 'xlide-search-page', entry: 'moduleSearch' },
    { template: 'xlide-shape-page', entry: 'shapeEditor' },
    { template: 'xlide-pq-page', entry: 'pqEditor' },
    { template: 'xlide-form-designer-page', entry: 'formDesigner' },
];

const THEMES = JSON.parse(fs.readFileSync(CONTRAST_THEMES_PATH, 'utf8'));

function findBrowser() {
    const envBin = process.env.CHROME_BIN || process.env.PUPPETEER_EXECUTABLE_PATH;
    const candidates = [
        ...(envBin ? [envBin] : []),
        ...(process.platform === 'win32'
            ? [
                  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
                  'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
                  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
              ]
            : ['google-chrome-stable', 'google-chrome', 'chromium', 'chromium-browser', 'microsoft-edge']),
    ];
    for (const candidate of candidates) {
        if (path.isAbsolute(candidate)) {
            if (fs.existsSync(candidate)) {
                return candidate;
            }
        } else {
            try {
                execFileSync('which', [candidate], { stdio: 'ignore' });
                return candidate;
            } catch {
                // try next
            }
        }
    }
    return null;
}

function isTransparent(color) {
    return !color || color === 'transparent' || color === 'rgba(0, 0, 0, 0)';
}

function buildProbeHtml(cssByEntry, themeName, dir) {
    const vars = Object.entries(THEMES[themeName])
        .map(([k, v]) => `${k}: ${v};`)
        .join('\n');
    const serializedEntries = JSON.stringify(PAGE_ENTRIES).replace(/</g, '\\u003c');
    const serializedCssMap = JSON.stringify(cssByEntry).replace(/</g, '\\u003c');
    return `<!DOCTYPE html>
<html lang="${dir === 'rtl' ? 'ar' : 'en'}" dir="${dir}">
<head>
  <meta charset="UTF-8">
  <style>:root { ${vars} }</style>
  <style id="sf-entry-style"></style>
</head>
<body data-sf="xlide-page">
  <main data-sf="xlide-main">
    <h1 data-sf="xlide-heading">XLIDE StarfallCSS Audit (${themeName}, ${dir})</h1>
    <p data-sf="xlide-subtle">Theme token and layout verification surface.</p>
    <div data-sf="xlide-stat">
      <strong data-sf="@value">14</strong>
      <span data-sf="@label">Webview Templates</span>
    </div>
    <button type="button" data-sf="xlide-btn primary">Primary Action</button>
    <button type="button" data-sf="xlide-btn secondary">Secondary</button>
    <div data-sf="xlide-error-box">Sample error box</div>
    <div id="audit-out"></div>
  </main>
  <script>
    const entries = ${serializedEntries};
    const cssByEntry = ${serializedCssMap};
    const styleEl = document.getElementById('sf-entry-style');
    const results = [];
    for (const item of entries) {
      styleEl.textContent = cssByEntry[item.entry] || '';
      document.body.setAttribute('data-sf', item.template);
      void document.body.offsetWidth;
      const bodyStyle = getComputedStyle(document.body);
      const rootStyle = getComputedStyle(document.documentElement);
      results.push({
        template: item.template,
        entry: item.entry,
        bg: bodyStyle.backgroundColor,
        fg: bodyStyle.color,
        borderStrong: rootStyle.getPropertyValue('--sf-color-border-strong').trim(),
        overflow: document.documentElement.scrollWidth > window.innerWidth,
      });
    }
    document.getElementById('audit-out').textContent = JSON.stringify({
      theme: ${JSON.stringify(themeName)},
      dir: ${JSON.stringify(dir)},
      results,
    });
  </script>
</body>
</html>`;
}

function main() {
    const args = new Set(process.argv.slice(2));
    const requireBrowser = args.has('--require-browser') || process.env.CI === 'true';

    if (!fs.existsSync(COMPILED_CSS_PATH)) {
        console.error('Missing assets/webview/xlide.starfall.css. Run npm run build:starfall first.');
        process.exit(1);
    }
    const cssByEntry = {};
    for (const { entry } of PAGE_ENTRIES) {
        const entryPath = path.join(SPLIT_CSS_DIR, `${entry}.css`);
        if (!fs.existsSync(entryPath)) {
            console.error('Missing split StarfallCSS bundle %s. Run npm run build:starfall first.', entryPath);
            process.exit(1);
        }
        cssByEntry[entry] = fs.readFileSync(entryPath, 'utf8');
    }

    const browser = findBrowser();
    if (!browser) {
        if (requireBrowser) {
            console.error('No headless Chromium/Edge binary found (required by --require-browser / CI).');
            process.exit(1);
        }
        console.log('No headless Chromium/Edge binary found; skipping live computed-style probe.');
        return;
    }

    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlide-sf-audit-'));
    let failures = 0;
    let totalChecks = 0;
    try {
        for (const themeName of Object.keys(THEMES)) {
            for (const dir of ['ltr', 'rtl']) {
                const safeTheme = themeName
                    .replace(/[^a-z0-9]+/gi, '-')
                    .replace(/^-|-$/g, '')
                    .toLowerCase();
                const htmlPath = path.join(tmpDir, `${safeTheme}-${dir}.html`);
                fs.writeFileSync(htmlPath, buildProbeHtml(cssByEntry, themeName, dir), 'utf8');
                const dom = execFileSync(
                    browser,
                    [
                        '--headless=new',
                        '--disable-gpu',
                        '--disable-dev-shm-usage',
                        '--no-sandbox',
                        '--dump-dom',
                        pathToFileURL(htmlPath).href,
                    ],
                    { encoding: 'utf8', timeout: 30_000 },
                );
                const match = /<div id="audit-out">([^<]+)<\/div>/.exec(dom);
                if (!match) {
                    console.error('FAIL %s/%s: missing audit output', themeName, dir);
                    failures++;
                    continue;
                }
                const report = JSON.parse(match[1]);
                if (!Array.isArray(report.results) || report.results.length !== PAGE_ENTRIES.length) {
                    console.error('FAIL %s/%s: expected %d template results', themeName, dir, PAGE_ENTRIES.length);
                    failures++;
                    continue;
                }
                let comboFailures = 0;
                for (const item of report.results) {
                    totalChecks++;
                    if (item.overflow) {
                        console.error(
                            'FAIL %s/%s %s (%s.css): horizontal overflow detected',
                            themeName,
                            dir,
                            item.template,
                            item.entry,
                            item,
                        );
                        failures++;
                        comboFailures++;
                    } else if (isTransparent(item.bg)) {
                        console.error(
                            'FAIL %s/%s %s (%s.css): body background is transparent',
                            themeName,
                            dir,
                            item.template,
                            item.entry,
                            item,
                        );
                        failures++;
                        comboFailures++;
                    } else if (isTransparent(item.fg)) {
                        console.error(
                            'FAIL %s/%s %s (%s.css): body color is transparent',
                            themeName,
                            dir,
                            item.template,
                            item.entry,
                            item,
                        );
                        failures++;
                        comboFailures++;
                    } else if (item.borderStrong.toLowerCase() === '#cbd5e1') {
                        console.error(
                            'FAIL %s/%s %s (%s.css): unbridged Starfall default --sf-color-border-strong',
                            themeName,
                            dir,
                            item.template,
                            item.entry,
                            item,
                        );
                        failures++;
                        comboFailures++;
                    }
                }
                if (comboFailures === 0) {
                    console.log(
                        'PASS %s/%s: %d/%d split-bundle templates verified',
                        themeName,
                        dir,
                        report.results.length,
                        PAGE_ENTRIES.length,
                    );
                }
            }
        }
    } finally {
        fs.rmSync(tmpDir, { recursive: true, force: true });
    }
    console.log(
        'Audit summary: %d/%d checks passed across %d split-bundle templates.',
        totalChecks - failures,
        totalChecks,
        PAGE_ENTRIES.length,
    );
    if (failures > 0) {
        process.exit(1);
    }
}

main();
