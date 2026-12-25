import { describe, expect, it } from 'vitest';
import * as fs from 'node:fs';
import * as path from 'node:path';
import {
	auditStarfallDuplicates,
	lintCascadeShadowing,
	lintLayoutSafety,
	lintStarfallSource,
	parseStarfall,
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

describe('StarfallCSS 1.5.0 architecture, config, and metrics', () => {
	const sfFiles = listSfFiles(STARFALL_DIR);
	const config = JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf8')) as {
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

	it('passes StarfallCSS 1.5.0 duplicate, cascade-shadowing, and layout-safety audits', () => {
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
			const match = /^\s*([a-z][a-z0-9-]*)\s*:/.exec(line);
			if (match) {
				declaredTokens.add(match[1]);
			}
		}
		expect(declaredTokens.size).toBeGreaterThan(0);

		const consumerSources = sfFiles
			.filter((file) => path.basename(file) !== 'tokens.sf.css')
			.map((file) => fs.readFileSync(file, 'utf8'))
			.join('\n');

		const unusedTokens = [...declaredTokens].filter(
			(token) => !new RegExp(`var\\(--sf-${token}(?=[),\\s])`).test(consumerSources),
		);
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
	});
});
