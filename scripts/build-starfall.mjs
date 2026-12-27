#!/usr/bin/env node
// Compiles src/webview/starfall/index.sf.css into:
//   - assets/webview/xlide.starfall.css (master reference stylesheet)
//   - assets/webview/css/<entry>.css (minified, tree-shaken per-webview bundles
//     configured via starfall.config.json `entries`, loaded on Desktop from disk
//     and on VS Code Web from webBuild.js's inlined asset map)
//   - src/webview/starfall-env.d.ts (strict exported TypeScript definitions)
//
// Usage:
//   node scripts/build-starfall.mjs          # build master + split CSS + types
//   node scripts/build-starfall.mjs --check  # verify committed CSS & types are up to date
//   node scripts/build-starfall.mjs --watch  # watch .sf.css and webview sources

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';
import { analyzeCssBudget, compileStarfall, generateStrictStarfallTypes } from 'starfallcss';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const STARFALL_DIR = path.join(ROOT, 'src', 'webview', 'starfall');
const ENTRY_FILE = path.join(STARFALL_DIR, 'index.sf.css');
const CONFIG_FILE = path.join(ROOT, 'starfall.config.json');
const OUT_CSS = path.join(ROOT, 'assets', 'webview', 'xlide.starfall.css');
const OUT_TYPES = path.join(ROOT, 'src', 'webview', 'starfall-env.d.ts');

const SCAN_DIRS = [path.join(ROOT, 'src'), path.join(ROOT, 'assets', 'webview')];
const SCAN_EXTS = new Set(['.ts', '.html', '.js']);

function collectContentFiles(dir, out = []) {
    if (!fs.existsSync(dir)) {
        return out;
    }
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) {
            if (entry.name === 'starfall' || entry.name === 'node_modules' || entry.name === 'css') {
                continue;
            }
            collectContentFiles(full, out);
        } else if (entry.isFile() && SCAN_EXTS.has(path.extname(entry.name))) {
            out.push(full);
        }
    }
    return out;
}

function readContentSources(paths = SCAN_DIRS) {
    const files = [];
    for (const item of paths) {
        const resolved = path.isAbsolute(item) ? item : path.resolve(ROOT, item);
        if (!fs.existsSync(resolved)) {
            continue;
        }
        const stat = fs.statSync(resolved);
        if (stat.isDirectory()) {
            collectContentFiles(resolved, files);
        } else if (stat.isFile()) {
            files.push(resolved);
        }
    }
    files.sort((a, b) => a.localeCompare(b));
    return files.map((file) => fs.readFileSync(file, 'utf8'));
}

function resolveStarfallImport(specifier) {
    const resolved = path.resolve(STARFALL_DIR, specifier);
    if (!fs.existsSync(resolved)) {
        return null;
    }
    return fs.readFileSync(resolved, 'utf8');
}

function readStarfallConfig() {
    if (!fs.existsSync(CONFIG_FILE)) {
        return {};
    }
    return JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf8'));
}

function readContrastThemes(config) {
    let themes = {};
    if (typeof config.contrastThemesFile === 'string' && config.contrastThemesFile.trim()) {
        const themesPath = path.resolve(ROOT, config.contrastThemesFile);
        if (fs.existsSync(themesPath)) {
            themes = JSON.parse(fs.readFileSync(themesPath, 'utf8'));
        }
    }
    if (config.contrastThemes && typeof config.contrastThemes === 'object') {
        themes = { ...themes, ...config.contrastThemes };
    }
    return Object.keys(themes).length > 0 ? themes : undefined;
}

function assertCleanCompile(label, result) {
    const errors = (result.diagnostics ?? []).filter((d) => d.level === 'error');
    if (errors.length > 0) {
        const details = errors.map((d) => `${d.code ?? 'error'}: ${d.message}`).join('\n');
        throw new Error(`StarfallCSS compilation failed (${label}):\n${details}`);
    }
    const blockingWarnings = (result.diagnostics ?? []).filter(
        (d) =>
            d.code === 'SF_TEMPLATE_CONTRAST' ||
            d.code === 'SF_CONTRAST_FAILURE' ||
            d.code === 'SF_UNEXPANDED_SYNTAX' ||
            d.code === 'SF_SUBCLASS_BLOCK_SHADOW' ||
            d.code === 'SF_DROPPED_STATE_HOOK',
    );
    if (blockingWarnings.length > 0) {
        const details = blockingWarnings.map((d) => `${d.code}: ${d.message}`).join('\n');
        throw new Error(`StarfallCSS diagnostic audit failed (${label}):\n${details}`);
    }
}

export function compileXlideStarfall({ watch = false } = {}) {
    const source = fs.readFileSync(ENTRY_FILE, 'utf8');
    const content = readContentSources();
    const config = readStarfallConfig();
    const contrastThemes = readContrastThemes(config);

    const sharedOptions = {
        file: path.relative(ROOT, ENTRY_FILE),
        imports: resolveStarfallImport,
        includeDefaultDarkTheme: config.includeDefaultDarkTheme ?? false,
        includeHiddenReset: config.includeHiddenReset ?? true,
        includeFocusReset: config.includeFocusReset ?? true,
        includeScriptLineHeight: config.includeScriptLineHeight ?? true,
        includeInterpolateSize: config.includeInterpolateSize ?? true,
        autoMotionReduce: config.autoMotionReduce ?? true,
        rtlSelector: config.rtlSelector ?? 'attr',
        ...(watch ? { sourceMap: 'inline' } : {}),
    };

    const masterResult = compileStarfall(source, {
        ...sharedOptions,
        content,
        contrastThemes,
        contrastPairs: config.contrastPairs,
        contrastIgnoreSelectors: config.contrastIgnoreSelectors,
    });
    assertCleanCompile('master', masterResult);

    const css = `/* Generated by scripts/build-starfall.mjs from src/webview/starfall/*.sf.css. Do not edit by hand. */\n${masterResult.css.trimEnd()}\n`;
    const normalizedCss = css.replace(/\r\n/g, '\n');
    const gzipBytes = zlib.gzipSync(normalizedCss).length;
    const budget = analyzeCssBudget(normalizedCss, {
        limits: config.budget,
        gzipBytes,
        file: path.relative(ROOT, OUT_CSS),
    });
    if (!budget.ok) {
        const details = budget.violations.map((v) => v.message).join('\n');
        throw new Error(`StarfallCSS budget exceeded (master):\n${details}`);
    }

    const entries = [];
    for (const entry of config.entries ?? []) {
        const entryContent = readContentSources(entry.content ?? SCAN_DIRS);
        const entryResult = compileStarfall(source, {
            ...sharedOptions,
            content: entryContent,
            minify: entry.minify ?? false,
            treeShakeTemplates: entry.treeShakeTemplates ?? false,
            safelist: entry.safelist,
        });
        assertCleanCompile(`entry:${entry.name ?? entry.out}`, entryResult);

        const outPath = path.resolve(ROOT, entry.out);
        const header = entry.minify
            ? ''
            : `/* Generated by scripts/build-starfall.mjs (${entry.name ?? entry.out}). Do not edit by hand. */\n`;
        const entryCss = entry.minify
            ? entryResult.css.replace(/\r\n/g, '\n')
            : `${header}${entryResult.css.trimEnd()}\n`.replace(/\r\n/g, '\n');
        const entryGzip = zlib.gzipSync(entryCss).length;
        const entryBudget = analyzeCssBudget(entryCss, {
            limits: entry.budget,
            gzipBytes: entryGzip,
            file: entry.out,
        });
        if (!entryBudget.ok) {
            const details = entryBudget.violations.map((v) => v.message).join('\n');
            throw new Error(`StarfallCSS budget exceeded (${entry.name ?? entry.out}):\n${details}`);
        }
        entries.push({
            name: entry.name ?? path.basename(entry.out, '.css'),
            outRel: entry.out,
            outPath,
            css: entryCss,
            budget: entryBudget,
        });
    }

    const typegen = generateStrictStarfallTypes(source, {
        imports: resolveStarfallImport,
        augmentHelper: config.augmentHelper,
        augmentJsx: config.augmentJsx,
    });
    const dts = `${typegen.dts.trimEnd()}\n`.replace(/\r\n/g, '\n');
    return { css: normalizedCss, dts, budget, entries };
}

function readTextIfPresent(filePath) {
    try {
        return fs.readFileSync(filePath, 'utf8').replace(/\r\n/g, '\n');
    } catch (error) {
        if (error && error.code === 'ENOENT') {
            return null;
        }
        throw error;
    }
}

function writeIfChanged(filePath, content) {
    fs.mkdirSync(path.dirname(filePath), { recursive: true });
    const existing = readTextIfPresent(filePath);
    if (existing === content) {
        return false;
    }
    fs.writeFileSync(filePath, content, 'utf8');
    return true;
}

function isUpToDate(filePath, content) {
    return readTextIfPresent(filePath) === content;
}

function runBuild({ check = false, watch = false } = {}) {
    const { css, dts, budget, entries } = compileXlideStarfall({ watch });
    if (check) {
        const stale = [];
        if (!isUpToDate(OUT_CSS, css)) {
            stale.push('assets/webview/xlide.starfall.css');
        }
        if (!isUpToDate(OUT_TYPES, dts)) {
            stale.push('src/webview/starfall-env.d.ts');
        }
        for (const entry of entries) {
            if (!isUpToDate(entry.outPath, entry.css)) {
                stale.push(entry.outRel);
            }
        }
        if (stale.length > 0) {
            console.error(`StarfallCSS outputs are out of date (${stale.join(', ')}). Run: npm run build:starfall`);
            process.exit(1);
        }
        console.log(
            `StarfallCSS outputs are up to date (master + ${entries.length} minified split entries + strict types).`,
        );
        return;
    }
    writeIfChanged(OUT_CSS, css);
    writeIfChanged(OUT_TYPES, dts);
    for (const entry of entries) {
        writeIfChanged(entry.outPath, entry.css);
    }
    const maxEntryKb = entries.reduce((max, e) => Math.max(max, e.budget.rawKb), 0);
    const minEntryKb = entries.reduce((min, e) => Math.min(min, e.budget.rawKb), Infinity);
    console.log(
        `Built ${path.relative(ROOT, OUT_CSS)} (${budget.rawKb} KB raw, ${budget.gzipKb} KB gzip, templates ${budget.layerSummary.templateAndSlotPct}% / utilities ${budget.layerSummary.utilityPct}%) + ${entries.length} split entries (${minEntryKb}..${maxEntryKb} KB minified)`,
    );
}

function runWatch() {
    runBuild({ watch: true });
    let timer;
    const trigger = () => {
        clearTimeout(timer);
        timer = setTimeout(() => {
            try {
                runBuild({ watch: true });
            } catch (err) {
                console.error(err instanceof Error ? err.message : String(err));
            }
        }, 120);
    };
    const watchers = [
        fs.watch(STARFALL_DIR, { recursive: true }, trigger),
        fs.watch(path.join(ROOT, 'assets', 'webview'), { recursive: false }, (_event, name) => {
            if (name && name !== 'xlide.starfall.css' && /\.(html|js)$/i.test(name)) {
                trigger();
            }
        }),
    ];
    console.log('[starfall] watching src/webview/starfall and assets/webview...');
    process.on('SIGINT', () => {
        for (const watcher of watchers) {
            watcher.close();
        }
        process.exit(0);
    });
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
    const args = new Set(process.argv.slice(2));
    if (args.has('--watch')) {
        runWatch();
    } else {
        runBuild({ check: args.has('--check') });
    }
}
