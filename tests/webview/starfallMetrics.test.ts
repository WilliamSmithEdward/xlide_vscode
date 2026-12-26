import { describe, expect, it } from 'vitest';
import * as fs from 'node:fs';
import * as path from 'node:path';
import * as zlib from 'node:zlib';
import {
	analyzeCssBudget,
	auditStarfallDuplicates,
	lintCascadeShadowing,
	lintLayoutSafety,
	lintStarfallSource,
	parseStarfall,
	tokenToCssVarName,
	type StarfallBudgetLimits,
	type StarfallLintConfig,
} from 'starfallcss';

const ROOT = path.resolve(__dirname, '../..');
const STARFALL_DIR = path.join(ROOT, 'src', 'webview', 'starfall');
const ENTRY_FILE = path.join(STARFALL_DIR, 'index.sf.css');
const CONFIG_FILE = path.join(ROOT, 'starfall.config.json');
const COMPILED_CSS = path.join(ROOT, 'assets', 'webview', 'xlide.starfall.css');

function listSfFiles(dir: string): string[] {
	const out: string[] = [];
	for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
		const full = path.join(dir, entry.name);
		if (entry.isDirectory()) {
			out.push(...listSfFiles(full));
		} else if (entry.isFile() && entry.name.endsWith('.sf.css')) {
			out.push(full);
		}
	}
	return out.sort((a, b) => a.localeCompare(b));
}

function resolveImport(specifier: string): string | null {
	const resolved = path.resolve(STARFALL_DIR, specifier);
	return fs.existsSync(resolved) ? fs.readFileSync(resolved, 'utf8') : null;
}

describe('StarfallCSS 1.6.0 architecture, config, and metrics', () => {
	const sfFiles = listSfFiles(STARFALL_DIR);
	const config = JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf8')) as {
		budget?: StarfallBudgetLimits;
		lint?: StarfallLintConfig;
	};
	const entryAst = parseStarfall(fs.readFileSync(ENTRY_FILE, 'utf8'), {
		file: path.relative(ROOT, ENTRY_FILE),
		imports: resolveImport,
	});

	it('passes starfall.config.json strict source lint across every .sf.css module', () => {
		expect(sfFiles.length).toBeGreaterThanOrEqual(3);
		const findings: string[] = [];
		for (const file of sfFiles) {
			const rel = path.relative(ROOT, file).replace(/\\/g, '/');
			const diags = lintStarfallSource(fs.readFileSync(file, 'utf8'), rel, config.lint ?? {});
			for (const d of diags) {
				findings.push(`${rel}:${d.line ?? 0} [${d.code}] ${d.message}`);
			}
		}
		expect(findings).toEqual([]);
	});

	it('passes StarfallCSS 1.6.0 duplicate, cascade-shadowing, and layout-safety audits', () => {
		const audit = auditStarfallDuplicates(entryAst);
		expect(audit.macroMatches).toEqual([]);
		expect(audit.duplicateBlocks).toEqual([]);
		expect(lintCascadeShadowing(entryAst)).toEqual([]);
		expect(lintLayoutSafety(entryAst)).toEqual([]);
	});

	it('references every custom token declared in tokens.sf.css in at least one .sf.css module', () => {
		const tokensPath = path.join(STARFALL_DIR, 'tokens.sf.css');
		const tokensSource = fs.readFileSync(tokensPath, 'utf8');
		const declaredTokens = new Set<string>();
		for (const line of tokensSource.split(/\r?\n/)) {
			const match = /^\s*([a-z][a-z0-9.-]*)\s*:/.exec(line);
			if (match) {
				declaredTokens.add(match[1]);
			}
		}
		expect(declaredTokens.size).toBeGreaterThan(0);

		const consumerSources = sfFiles
			.filter((file) => path.basename(file) !== 'tokens.sf.css')
			.map((file) => fs.readFileSync(file, 'utf8'))
			.join('\n');

		const escapeRegExp = (value: string) => value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
		const unusedTokens = [...declaredTokens].filter((token) => {
			const cssVar = tokenToCssVarName(token);
			const usesVar = new RegExp(`var\\(${escapeRegExp(cssVar)}(?=[),\\s])`).test(consumerSources);
			const usesDollar = new RegExp(`\\$${escapeRegExp(token)}(?![a-zA-Z0-9_.-])`).test(consumerSources);
			return !usesVar && !usesDollar;
		});
		expect(unusedTokens, `Unused tokens in tokens.sf.css: ${unusedTokens.join(', ')}`).toEqual([]);
	});

	it('references every @template declared in src/webview/starfall/*.sf.css via @use/extends or data-sf', () => {
		const sfSources = sfFiles.map((file) => ({
			file,
			source: fs.readFileSync(file, 'utf8'),
		}));
		const declaredTemplates = new Set<string>();
		for (const { source } of sfSources) {
			for (const match of source.matchAll(/@template\s+([a-zA-Z0-9_-]+)/g)) {
				declaredTemplates.add(match[1]);
			}
		}
		expect(declaredTemplates.size).toBeGreaterThan(0);

		const allSfSource = sfSources.map((entry) => entry.source).join('\n');
		function listMarkupSources(dir: string, out: string[] = []): string[] {
			if (!fs.existsSync(dir)) {
				return out;
			}
			for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
				const full = path.join(dir, entry.name);
				if (entry.isDirectory()) {
					if (entry.name === 'starfall' || entry.name === 'node_modules') {
						continue;
					}
					listMarkupSources(full, out);
				} else if (
					entry.isFile() &&
					/\.(ts|html|js)$/i.test(entry.name) &&
					entry.name !== 'starfall-env.d.ts'
				) {
					out.push(full);
				}
			}
			return out;
		}

		const markupSource = [
			...listMarkupSources(path.join(ROOT, 'src')),
			...listMarkupSources(path.join(ROOT, 'assets', 'webview')),
		]
			.map((file) => fs.readFileSync(file, 'utf8'))
			.join('\n');

		const unusedTemplates = [...declaredTemplates].filter((name) => {
			const usedInSf = new RegExp(`(?:@use|extends)\\s+${name}(?=[\\s;,{])`).test(allSfSource);
			const usedInMarkup = new RegExp(`data-sf\\s*=\\s*["'\`][^"'\`]*\\b${name}\\b`).test(markupSource);
			return !usedInSf && !usedInMarkup;
		});

		expect(
			unusedTemplates,
			`Unused Starfall templates in src/webview/starfall/*.sf.css: ${unusedTemplates.join(', ')}`,
		).toEqual([]);
	});

	it('compiles assets/webview/xlide.starfall.css with the 8-tier Starfall layer declaration', () => {
		expect(fs.existsSync(COMPILED_CSS)).toBe(true);
		const css = fs.readFileSync(COMPILED_CSS, 'utf8');
		expect(css).toContain(
			'@layer sf.reset, sf.tokens, sf.templates, sf.slots, sf.variants, sf.utilities, sf.states, sf.overrides;',
		);
		expect(css).toContain('--sf-color-bg:');
		expect(css).toContain('--sf-color-accent-bg:');
		expect(css).toContain('[data-sf~="xlide-dep-graph-page"]');
		expect(css).toContain('[data-sf~="xlide-health-page"]');
	});

	it('stays within starfall.config.json CSS budget ceilings', () => {
		expect(config.budget).toBeDefined();
		const css = fs.readFileSync(COMPILED_CSS, 'utf8');
		const gzipBytes = zlib.gzipSync(css).length;
		const report = analyzeCssBudget(css, {
			limits: config.budget,
			gzipBytes,
			file: path.relative(ROOT, COMPILED_CSS).replace(/\\/g, '/'),
		});
		expect(report.violations).toEqual([]);
		expect(report.ok).toBe(true);
		expect(report.ruleCount).toBeGreaterThan(0);
		expect(report.selectorCount).toBeGreaterThan(0);
	});

	it('has zero adjacent duplicate-selector property clobbers from @include macro expansion', () => {
		const css = fs.readFileSync(COMPILED_CSS, 'utf8').replace(/\r\n/g, '\n');
		const re = /^ {2}(\[data-sf~="[^"]+"\][^{]*)\{\n([\s\S]*?)\n {2}\}/gm;
		const blocks: Array<{ sel: string; props: Array<[string, string]> }> = [];
		let match: RegExpExecArray | null;
		while ((match = re.exec(css))) {
			const sel = match[1].trim();
			const props = match[2]
				.split('\n')
				.map((line) => line.trim())
				.filter((line) => line.includes(':'))
				.map((line): [string, string] => {
					const idx = line.indexOf(':');
					return [line.slice(0, idx).trim(), line.slice(idx + 1).replace(/;$/, '').trim()];
				});
			blocks.push({ sel, props });
		}

		const clobbers: string[] = [];
		for (let i = 0; i < blocks.length; i++) {
			const current = blocks[i];
			for (let j = i + 1; j < blocks.length && blocks[j].sel === current.sel; j++) {
				const laterMap = new Map(blocks[j].props);
				for (const [prop, val] of current.props) {
					if (laterMap.has(prop) && laterMap.get(prop) !== val) {
						clobbers.push(`${current.sel}: ${prop}: ${val} clobbered by ${laterMap.get(prop)}`);
					}
					if (prop.startsWith('border-') && prop !== 'border-radius' && laterMap.has('border')) {
						clobbers.push(`${current.sel}: ${prop}: ${val} clobbered by border: ${laterMap.get('border')}`);
					}
					if (prop.startsWith('font-') && laterMap.has('font')) {
						clobbers.push(`${current.sel}: ${prop}: ${val} clobbered by font: ${laterMap.get('font')}`);
					}
				}
			}
		}
		expect(clobbers).toEqual([]);
	});

	it('preserves webview alignment and layout invariants across repaired webviews', () => {
		const css = fs.readFileSync(COMPILED_CSS, 'utf8');
		const moduleSyncHtml = fs.readFileSync(path.join(ROOT, 'assets', 'webview', 'moduleSync.html'), 'utf8');
		const formDesignerJs = fs.readFileSync(path.join(ROOT, 'assets', 'webview', 'formDesigner.js'), 'utf8');

		expect(moduleSyncHtml).toMatch(/<div class="field folderField">[\s\S]*?id="folderValue"[\s\S]*?id="chooseFolder"[\s\S]*?id="folderSource"[\s\S]*?<\/div>/);
		expect(css).toContain('[data-sf~="xlide-module-sync-page"] .folderField');
		expect(css).toContain('grid-template-columns: subgrid;');
		expect(css).toContain('[data-sf~="xlide-settings-page"] .cardHeader');
		expect(css).toContain('flex-wrap: nowrap;');
		expect(css).toContain('.preview-tools input:not([type="checkbox"])');
		expect(css).toContain('[data-sf~="xlide-sidebar-page"] .actionGrid > .row');
		expect(css).toContain('[data-sf~="xlide-vba-tests-page"] .statusGrid .sectionHeader');
		expect(css).toContain('[data-sf~="xlide-shape-page"] .colorRow .check');
		expect(css).toContain('[data-sf~="xlide-form-designer-page"] #propsBody:empty');
		expect(css).toContain('[data-sf~="xlide-form-designer-page"] #zoomShow:empty');
		expect(formDesignerJs).toContain('syncZoomShow');
	});
});
