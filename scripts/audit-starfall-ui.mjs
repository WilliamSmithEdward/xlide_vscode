#!/usr/bin/env node
// Headless multi-theme (Dark+, Light+, High Contrast) + LTR/RTL computed-style
// audit for XLIDE StarfallCSS webviews.
//
// Usage: node scripts/audit-starfall-ui.mjs

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const COMPILED_CSS_PATH = path.join(ROOT, 'assets', 'webview', 'xlide.starfall.css');

const THEMES = {
  dark: {
    '--vscode-editor-background': '#1e1e1e',
    '--vscode-foreground': '#cccccc',
    '--vscode-descriptionForeground': '#9d9d9d',
    '--vscode-sideBar-background': '#252526',
    '--vscode-panel-border': '#3c3c3c',
    '--vscode-button-foreground': '#ffffff',
  },
  light: {
    '--vscode-editor-background': '#ffffff',
    '--vscode-foreground': '#333333',
    '--vscode-descriptionForeground': '#616161',
    '--vscode-sideBar-background': '#f3f3f3',
    '--vscode-panel-border': '#d4d4d4',
    '--vscode-button-foreground': '#ffffff',
  },
  highContrast: {
    '--vscode-editor-background': '#000000',
    '--vscode-foreground': '#ffffff',
    '--vscode-descriptionForeground': '#f38518',
    '--vscode-sideBar-background': '#000000',
    '--vscode-panel-border': '#6fc3df',
    '--vscode-button-foreground': '#ffffff',
  },
};

function findBrowser() {
  const candidates = process.platform === 'win32'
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
    <div data-sf="xlide-card">
      <button data-sf="xlide-btn">Primary Action</button>
      <button data-sf="xlide-btn:secondary">Secondary</button>
      <span data-sf="xlide-badge:info">Info</span>
      <span data-sf="xlide-badge:warn">Warn</span>
      <span data-sf="xlide-badge:error">Error</span>
    </div>
    <div data-sf="xlide-error-box">Sample error box</div>
    <div id="audit-out"></div>
  </main>
  <script>
    const bodyStyle = getComputedStyle(document.body);
    const btn = document.querySelector('[data-sf="xlide-btn"]');
    const btnStyle = getComputedStyle(btn);
    const overflow = document.documentElement.scrollWidth > window.innerWidth;
    document.getElementById('audit-out').textContent = JSON.stringify({
      theme: ${JSON.stringify(themeName)},
      dir: ${JSON.stringify(dir)},
      bg: bodyStyle.backgroundColor,
      fg: bodyStyle.color,
      btnBg: btnStyle.backgroundColor,
      btnMinHeight: btnStyle.minHeight,
      overflow,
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
  try {
    for (const themeName of Object.keys(THEMES)) {
      for (const dir of ['ltr', 'rtl']) {
        const htmlPath = path.join(tmpDir, `${themeName}-${dir}.html`);
        fs.writeFileSync(htmlPath, buildProbeHtml(css, themeName, dir), 'utf8');
        const dom = execFileSync(
          browser,
          ['--headless=new', '--disable-gpu', '--no-sandbox', '--dump-dom', `file://${htmlPath.replace(/\\/g, '/')}`],
          { encoding: 'utf8', timeout: 30_000 },
        );
        const match = /<div id="audit-out">([^<]+)<\/div>/.exec(dom);
        if (!match) {
          console.error(`FAIL ${themeName}/${dir}: missing audit output`);
          failures++;
          continue;
        }
        const report = JSON.parse(match[1]);
        if (report.overflow) {
          console.error(`FAIL ${themeName}/${dir}: horizontal overflow detected`, report);
          failures++;
        } else if (!report.bg || report.bg === 'rgba(0, 0, 0, 0)') {
          console.error(`FAIL ${themeName}/${dir}: body background did not resolve`, report);
          failures++;
        } else {
          console.log(`PASS ${themeName}/${dir}: bg=${report.bg} fg=${report.fg} btnBg=${report.btnBg}`);
        }
      }
    }
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
  if (failures > 0) {
    process.exit(1);
  }
}

main();
