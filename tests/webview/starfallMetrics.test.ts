import { describe, expect, it } from 'vitest';
import * as fs from 'node:fs';
import * as path from 'node:path';

const ROOT = path.resolve(__dirname, '../..');
const STARFALL_DIR = path.join(ROOT, 'src', 'webview', 'starfall');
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

describe('StarfallCSS architecture and metrics', () => {
	const sfFiles = listSfFiles(STARFALL_DIR);

	it('keeps every .sf.css source module under 1,000 lines', () => {
		expect(sfFiles.length).toBeGreaterThanOrEqual(3);
		for (const file of sfFiles) {
			const lines = fs.readFileSync(file, 'utf8').split(/\r?\n/).length;
			expect(lines, `${path.relative(ROOT, file)} has ${lines} lines`).toBeLessThan(1000);
		}
	});

	it('isolates var(--vscode-*) references to tokens.sf.css only', () => {
		for (const file of sfFiles) {
			if (path.basename(file) === 'tokens.sf.css') {
				continue;
			}
			const source = fs.readFileSync(file, 'utf8');
			expect(source, `${path.relative(ROOT, file)} must consume Starfall tokens, not raw var(--vscode-*)`).not.toMatch(
				/var\(--vscode-/,
			);
		}
	});

	it('contains zero !important declarations in .sf.css modules', () => {
		for (const file of sfFiles) {
			const source = fs.readFileSync(file, 'utf8');
			expect(source, `${path.relative(ROOT, file)} must not use !important`).not.toMatch(/!important\b/i);
		}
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
