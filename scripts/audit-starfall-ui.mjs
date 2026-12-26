#!/usr/bin/env node
// Headless multi-theme (Dark+, Light+, High Contrast) + LTR/RTL computed-style
// audit for all 13 XLIDE StarfallCSS webview page templates.
//
// Usage: node scripts/audit-starfall-ui.mjs

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const COMPILED_CSS_PATH = path.join(ROOT, 'assets', 'webview', 'xlide.starfall.css');

const PAGE_TEMPLATES = [
    'xlide-picker-page',
    'xlide-settings-page',
    'xlide-sidebar-page',
    'xlide-analysis-page',
    'xlide-dep-graph-page',
    'xlide-health-page',
    'xlide-vba-tests-page',
    'xlide-test-results-page',
    'xlide-module-sync-page',
    'xlide-search-page',
    'xlide-shape-page',
    'xlide-pq-page',
    'xlide-form-designer-page',
];

const THEMES = {
    dark: {
        '--vscode-editor-background': '#1e1e1e',
        '--vscode-foreground': '#cccccc',
        '--vscode-editor-foreground': '#cccccc',
        '--vscode-descriptionForeground': '#9d9d9d',
        '--vscode-sideBar-background': '#252526',
        '--vscode-panel-border': '#3c3c3c',
        '--vscode-button-foreground': '#ffffff',
    },
    light: {
        '--vscode-editor-background': '#ffffff',
        '--vscode-foreground': '#333333',
        '--vscode-editor-foreground': '#333333',
        '--vscode-descriptionForeground': '#616161',
        '--vscode-sideBar-background': '#f3f3f3',
        '--vscode-panel-border': '#d4d4d4',
        '--vscode-button-foreground': '#ffffff',
    },
    highContrast: {
        '--vscode-editor-background': '#000000',
        '--vscode-foreground': '#ffffff',
        '--vscode-editor-foreground': '#ffffff',
        '--vscode-descriptionForeground': '#f38518',
        '--vscode-sideBar-background': '#000000',
        '--vscode-panel-border': '#6fc3df',
        '--vscode-button-foreground': '#ffffff',
    },
};

function findBrowser() {
    const candidates =
        process.platform === 'win32'
            ? [
                  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
                  'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
                  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
              ]
            : ['chromium', 'chromium-browser', 'google-chrome', 'microsoft-edge'];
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

function buildProbeHtml(css, themeName, dir) {
    const vars = Object.entries(THEMES[themeName])
        .map(([k, v]) => `${k}: ${v};`)
        .join('\n');
    return `<!DOCTYPE html>
<html lang="${dir === 'rtl' ? 'ar' : 'en'}" dir="${dir}">
<head>
  <meta charset="UTF-8">
  <style>
    :root { ${vars} }
    ${css}
  </style>
</head>
<body data-sf="xlide-page">
  <main data-sf="xlide-main">
    <h1 data-sf="xlide-heading">XLIDE StarfallCSS Audit (${themeName}, ${dir})</h1>
    <p data-sf="xlide-subtle">Theme token and layout verification surface.</p>
    <div data-sf="xlide-stat">
      <strong data-sf="@value">11</strong>
      <span data-sf="@label">Webview Templates</span>
    </div>
    <button type="button">Primary Action</button>
    <button type="button" class="secondary">Secondary</button>
    <div data-sf="xlide-error-box">Sample error box</div>
    <div id="audit-out"></div>
  </main>
  <script>
    const templates = ${JSON.stringify(PAGE_TEMPLATES)};
    const results = [];
    for (const template of templates) {
      document.body.setAttribute('data-sf', template);
      void document.body.offsetWidth;
      const bodyStyle = getComputedStyle(document.body);
      results.push({
        template,
        bg: bodyStyle.backgroundColor,
        fg: bodyStyle.color,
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
    if (!fs.existsSync(COMPILED_CSS_PATH)) {
        console.error('Missing assets/webview/xlide.starfall.css. Run npm run build:starfall first.');
        process.exit(1);
    }
    const css = fs.readFileSync(COMPILED_CSS_PATH, 'utf8');
    const browser = findBrowser();
    if (!browser) {
        console.log('No headless Chromium/Edge binary found; skipping live computed-style probe.');
        return;
    }
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlide-sf-audit-'));
    let failures = 0;
    let totalChecks = 0;
    try {
        for (const themeName of Object.keys(THEMES)) {
            for (const dir of ['ltr', 'rtl']) {
                const htmlPath = path.join(tmpDir, `${themeName}-${dir}.html`);
                fs.writeFileSync(htmlPath, buildProbeHtml(css, themeName, dir), 'utf8');
                const dom = execFileSync(
                    browser,
                    [
                        '--headless=new',
                        '--disable-gpu',
                        '--no-sandbox',
                        '--dump-dom',
                        `file://${htmlPath.replace(/\\/g, '/')}`,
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
                if (!Array.isArray(report.results) || report.results.length !== PAGE_TEMPLATES.length) {
                    console.error('FAIL %s/%s: expected %d template results', themeName, dir, PAGE_TEMPLATES.length);
                    failures++;
                    continue;
                }
                let comboFailures = 0;
                for (const item of report.results) {
                    totalChecks++;
                    if (item.overflow) {
                        console.error(
                            'FAIL %s/%s %s: horizontal overflow detected',
                            themeName,
                            dir,
                            item.template,
                            item,
                        );
                        failures++;
                        comboFailures++;
                    } else if (isTransparent(item.bg)) {
                        console.error(
                            'FAIL %s/%s %s: body background is transparent',
                            themeName,
                            dir,
                            item.template,
                            item,
                        );
                        failures++;
                        comboFailures++;
                    } else if (isTransparent(item.fg)) {
                        console.error('FAIL %s/%s %s: body color is transparent', themeName, dir, item.template, item);
                        failures++;
                        comboFailures++;
                    }
                }
                if (comboFailures === 0) {
                    console.log(
                        'PASS %s/%s: %d/%d templates verified',
                        themeName,
                        dir,
                        report.results.length,
                        PAGE_TEMPLATES.length,
                    );
                }
            }
        }
    } finally {
        fs.rmSync(tmpDir, { recursive: true, force: true });
    }
    console.log(
        'Audit summary: %d/%d checks passed across %d templates.',
        totalChecks - failures,
        totalChecks,
        PAGE_TEMPLATES.length,
    );
    if (failures > 0) {
        process.exit(1);
    }
}

main();
