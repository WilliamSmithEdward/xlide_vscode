import { describe, expect, it } from 'vitest';
import * as fs from 'node:fs';
import * as path from 'node:path';
import * as zlib from 'node:zlib';
import {
	analyzeCssBudget,
	auditMarkupDuplicates,
	auditStarfallDuplicates,
	auditTokenization,
	auditZIndexStacking,
	compileStarfall,
	generateStrictStarfallTypes,
	lintCascadeShadowing,
	lintContainerOpacity,
	lintLayoutSafety,
	lintNoInlineStyles,
	lintStarfallSource,
	lintUnusedCssSelectors,
	parseStarfall,
	tokenToCssVarName,
	type StarfallBudgetLimits,
	type StarfallContrastPair,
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
		} else if (entry.isFile() && /\.(ts|html|js)$/i.test(entry.name) && entry.name !== 'starfall-env.d.ts') {
			out.push(full);
		}
	}
	return out;
}

describe('StarfallCSS 1.8.3 architecture, config, and metrics', () => {
	const sfFiles = listSfFiles(STARFALL_DIR);
	const config = JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf8')) as {
		augmentHelper?: boolean;
		augmentJsx?: boolean;
		includeDefaultDarkTheme?: boolean;
		includeHiddenReset?: boolean;
		includeFocusReset?: boolean;
		includeScriptLineHeight?: boolean;
		autoMotionReduce?: boolean;
		rtlSelector?: 'dir-pseudo' | 'attr' | 'both';
		contrastThemesFile?: string;
		contrastPairs?: StarfallContrastPair[];
		budget?: StarfallBudgetLimits;
		lint?: StarfallLintConfig;
	};
	const entryAst = parseStarfall(fs.readFileSync(ENTRY_FILE, 'utf8'), {
		file: path.relative(ROOT, ENTRY_FILE),
		imports: resolveImport,
	});
	const markupContents = [
		...listMarkupSources(path.join(ROOT, 'src')),
		...listMarkupSources(path.join(ROOT, 'assets', 'webview')),
	].map((file) => fs.readFileSync(file, 'utf8'));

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

	it('passes StarfallCSS 1.8.3 duplicate, cascade-shadowing, layout-safety, opacity, inline-style, token, z-index, markup-duplicate, and unused-selector audits', () => {
		const audit = auditStarfallDuplicates(entryAst);
		expect(audit.macroMatches).toEqual([]);
		expect(audit.duplicateBlocks).toEqual([]);
		expect(lintCascadeShadowing(entryAst)).toEqual([]);
		expect(lintLayoutSafety(entryAst, config.lint?.layoutSafety ?? true)).toEqual([]);
		expect(lintContainerOpacity(entryAst, config.lint?.noContainerOpacity ?? true)).toEqual([]);
		const templateSources = sfFiles.map((file) => ({
			file: path.relative(ROOT, file).replace(/\\/g, '/'),
			content: fs.readFileSync(file, 'utf8'),
		}));
		expect(lintUnusedCssSelectors(templateSources, markupContents, config.lint?.unusedCssSelectors ?? true)).toEqual([]);
		const inlineStyleFindings: string[] = [];
		for (const file of [
			...listMarkupSources(path.join(ROOT, 'src')),
			...listMarkupSources(path.join(ROOT, 'assets', 'webview')),
		]) {
			const rel = path.relative(ROOT, file).replace(/\\/g, '/');
			for (const d of lintNoInlineStyles(fs.readFileSync(file, 'utf8'), rel, config.lint?.noInlineStyles ?? true)) {
				inlineStyleFindings.push(`${rel}:${d.line ?? 0} [${d.code}] ${d.message}`);
			}
		}
		expect(inlineStyleFindings).toEqual([]);
		const zAudit = auditZIndexStacking(entryAst);
		expect(zAudit.rawCount).toBe(0);
		expect(zAudit.keywordCount).toBeGreaterThanOrEqual(0);
		expect(zAudit.collisions).toEqual([]);
		const markupAudit = auditMarkupDuplicates(
			[
				...listMarkupSources(path.join(ROOT, 'src')),
				...listMarkupSources(path.join(ROOT, 'assets', 'webview')),
			].map((file) => ({
				file: path.relative(ROOT, file).replace(/\\/g, '/'),
				content: fs.readFileSync(file, 'utf8'),
			})),
		);
		expect(markupAudit.groups).toEqual([]);
		const nonCanvasTemplates = templateSources.filter(
			(t) => !t.file.endsWith('/tokens.sf.css') && !t.file.endsWith('/index.sf.css') && !t.file.endsWith('/formDesignerCanvas.sf.css'),
		);
		const tokenAudit = auditTokenization(entryAst, nonCanvasTemplates);
		expect(tokenAudit.findings.filter((f) => f.exact)).toEqual([]);
	});

	it('passes multi-theme WCAG AA contrast audit across Dark+, Light+, High Contrast Dark, and High Contrast Light', () => {
		expect(config.contrastThemesFile).toBe('src/webview/starfall/contrast-themes.json');
		const themesPath = path.resolve(ROOT, config.contrastThemesFile!);
		const contrastThemes = JSON.parse(fs.readFileSync(themesPath, 'utf8')) as Record<string, Record<string, string>>;
		expect(Object.keys(contrastThemes)).toEqual(
			expect.arrayContaining(['Dark+', 'Light+', 'High Contrast Dark', 'High Contrast Light']),
		);

		const result = compileStarfall(fs.readFileSync(ENTRY_FILE, 'utf8'), {
			file: path.relative(ROOT, ENTRY_FILE),
			content: markupContents,
			imports: resolveImport,
			includeDefaultDarkTheme: config.includeDefaultDarkTheme ?? false,
			includeHiddenReset: config.includeHiddenReset ?? true,
			includeFocusReset: config.includeFocusReset ?? true,
			includeScriptLineHeight: config.includeScriptLineHeight ?? true,
			autoMotionReduce: config.autoMotionReduce ?? true,
			rtlSelector: config.rtlSelector ?? 'attr',
			contrastThemes,
			contrastPairs: config.contrastPairs,
		});
		expect(result.diagnostics).toEqual([]);
	});

	it('enforces @interface contracts (including min-height: 0), starfall:ui extensions, and strict types', () => {
		expect(Object.keys(entryAst.interfaces ?? {})).toEqual(
			expect.arrayContaining([
				'xlide-stat-contract',
				'xlide-overlay-contract',
				'xlide-interactive-contract',
				'xlide-dialog-contract',
				'xlide-tab-contract',
				'xlide-selectable-contract',
			]),
		);
		const macrosSource = fs.readFileSync(path.join(STARFALL_DIR, 'macros.sf.css'), 'utf8');
		const primitivesSource = fs.readFileSync(path.join(STARFALL_DIR, 'primitives.sf.css'), 'utf8');
		expect(primitivesSource).toContain('@import "starfall:ui";');
		expect(primitivesSource).toContain('@template xlide-btn extends ui-btn');
		expect(primitivesSource).toContain('@template xlide-badge extends ui-badge');
		expect(primitivesSource).toContain('@template xlide-input extends ui-input');
		expect(primitivesSource).toContain('@template xlide-select extends ui-input');
		expect(primitivesSource).toContain('@template xlide-textarea extends ui-textarea');
		expect(primitivesSource).toContain('@template xlide-card extends ui-card');
		expect(primitivesSource).toContain('@template xlide-dialog extends ui-dialog');
		expect(primitivesSource).toContain('@template xlide-toast implements xlide-overlay-contract');
		expect(macrosSource).toContain('@require min-height: 0 on @slot body;');
		for (const file of sfFiles) {
			expect(fs.readFileSync(file, 'utf8'), `${path.basename(file)} should use @container rather than @media`).not.toMatch(/@media\b/);
		}
		const dts = fs.readFileSync(path.join(ROOT, 'src', 'webview', 'starfall-env.d.ts'), 'utf8').replace(/\r\n/g, '\n');
		expect(config.augmentJsx).toBe(false);
		expect(dts).toContain("declare module 'starfallcss/helper'");
		expect(dts).toContain('interface SfHelperRegistry');
		expect(dts).not.toContain('namespace React');
		expect(dts).not.toContain('namespace svelteHTML');
		const regeneratedDts = generateStrictStarfallTypes(fs.readFileSync(ENTRY_FILE, 'utf8'), {
			imports: resolveImport,
			augmentHelper: config.augmentHelper,
			augmentJsx: config.augmentJsx,
		}).dts.replace(/\r\n/g, '\n');
		expect(dts).toBe(regeneratedDts);
		expect(primitivesSource).not.toContain('--sf-color-primary:');
		const sfHelperSource = fs.readFileSync(path.join(ROOT, 'src', 'webview', 'sf.ts'), 'utf8');
		expect(sfHelperSource).toContain("from 'starfallcss/helper'");
		const vscodeignore = fs.readFileSync(path.join(ROOT, '.vscodeignore'), 'utf8');
		expect(vscodeignore).toContain('assets/webview/xlide.starfall.css');
		const abstractNames = ['xlide-webview-page', 'xlide-inspector-page', 'xlide-pq-preview', 'xlide-form-canvas'];
		const css = fs.readFileSync(COMPILED_CSS, 'utf8');
		for (const name of abstractNames) {
			expect(entryAst.templates[name]?.isAbstract).toBe(true);
			expect(css).not.toContain(`[data-sf~="${name}"]`);
		}
		expect(css).toContain(':where(button, input, select, textarea, a, summary, [tabindex]):focus-visible');
	});

	it('references every custom token declared in tokens.sf.css in a .sf.css module or sf.reset', () => {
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
		const compiledCss = fs.readFileSync(COMPILED_CSS, 'utf8');
		const resetLayer = compiledCss.slice(0, compiledCss.indexOf('@layer sf.tokens'));

		const escapeRegExp = (value: string) => value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
		const unusedTokens = [...declaredTokens].filter((token) => {
			const cssVar = tokenToCssVarName(token);
			const usesVar = new RegExp(`var\\(${escapeRegExp(cssVar)}(?=[),\\s])`).test(consumerSources);
			const usesDollar = new RegExp(`\\$${escapeRegExp(token)}(?![a-zA-Z0-9_.-])`).test(consumerSources);
			const usedInReset = new RegExp(`var\\(${escapeRegExp(cssVar)}(?=[),\\s])`).test(resetLayer);
			return !usesVar && !usesDollar && !usedInReset;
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
			for (const match of source.matchAll(/@(?:abstract\s+)?template\s+([a-zA-Z0-9_-]+)/g)) {
				declaredTemplates.add(match[1]);
			}
		}
		expect(declaredTemplates.size).toBeGreaterThan(0);

		const allSfSource = sfSources.map((entry) => entry.source).join('\n');
		const markupSource = markupContents.join('\n');

		const unusedTemplates = [...declaredTemplates].filter((name) => {
			const usedInSf = new RegExp(`(?:@use|extends)\\s+${name}(?=[\\s;,{])`).test(allSfSource);
			const usedInMarkup = new RegExp(`data-sf\\s*=\\s*["'\`][^"'\`]*\\b${name}\\b`).test(markupSource)
				|| new RegExp(`\\bsf\\(\\s*["'\`]${name}["'\`]`).test(markupSource);
			return !usedInSf && !usedInMarkup;
		});

		expect(
			unusedTemplates,
			`Unused Starfall templates in src/webview/starfall/*.sf.css: ${unusedTemplates.join(', ')}`,
		).toEqual([]);
	});

	it('uses typed sf()/sfSlot() helpers for every data-sf attribute emitted from src/ TypeScript', () => {
		const rawLiterals: string[] = [];
		for (const file of listMarkupSources(path.join(ROOT, 'src'))) {
			if (!file.endsWith('.ts') || file.includes(`${path.sep}test${path.sep}`)) {
				continue;
			}
			const rel = path.relative(ROOT, file).replace(/\\/g, '/');
			if (rel === 'src/webview/sf.ts') {
				continue;
			}
			const lines = fs.readFileSync(file, 'utf8').split(/\r?\n/);
			lines.forEach((line, idx) => {
				if (/data-sf="/.test(line) && !/data-sf="\$\{/.test(line)) {
					rawLiterals.push(`${rel}:${idx + 1}: ${line.trim()}`);
				}
			});
		}
		expect(rawLiterals).toEqual([]);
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
		expect(css).toContain('[data-sf~="xlide-object-browser-page"]');
		expect(css).toContain('interpolate-size: allow-keywords');
	});

	it('emits minified, tree-shaken per-webview split CSS entries within per-entry budgets', () => {
		const rawConfig = JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf8')) as {
			entries?: Array<{ name: string; out: string; minify?: boolean; budget?: StarfallBudgetLimits }>;
		};
		const entries = rawConfig.entries ?? [];
		expect(entries.length).toBeGreaterThanOrEqual(15);

		const masterSize = fs.statSync(COMPILED_CSS).size;
		for (const entry of entries) {
			const entryPath = path.resolve(ROOT, entry.out);
			expect(fs.existsSync(entryPath), `missing split CSS entry ${entry.out}`).toBe(true);
			const css = fs.readFileSync(entryPath, 'utf8');
			expect(css.length, `${entry.out} should be significantly smaller than master CSS`).toBeLessThan(masterSize * 0.5);
			const gzipBytes = zlib.gzipSync(css).length;
			const report = analyzeCssBudget(css, {
				limits: entry.budget,
				gzipBytes,
				file: entry.out,
			});
			expect(report.violations, `${entry.out} budget violations`).toEqual([]);
			expect(report.ok, `${entry.out} budget`).toBe(true);
		}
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
		expect(report.layerSummary.utilityPct).toBeLessThanOrEqual(config.budget?.maxUtilityPct ?? 5);
		expect(report.layerSummary.templateAndSlotPct).toBeGreaterThan(80);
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
