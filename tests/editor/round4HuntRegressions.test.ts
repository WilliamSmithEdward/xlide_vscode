import * as fs from 'fs';
import * as path from 'path';
import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', () => ({
	EventEmitter: class {
		event = () => ({ dispose() {} });
		fire(): void {}
		dispose(): void {}
	},
}));

import { isPathInside } from '../../src/util/fs';
import { LinkedExportDriftTracker } from '../../src/linkedExportSync';
import { esc, renderFormSceneHtml, type FormScene } from '../../src/vba/oforms/preview';

const MINIMAL_SCENE: FormScene = {
	form: {
		name: 'TestForm',
		caption: 'TestForm',
		widthPt: '200',
		heightPt: '120',
		backCss: '#f0f0f0',
		foreCss: '#000000',
		borderCss: '',
		pictureCss: '',
		fontCss: 'font-family:Tahoma,sans-serif;font-size:8.25pt;',
		scrollBars: 0,
		zoom: 100,
		menus: [],
	},
	controls: [],
	pictures: {},
	toolbox: [],
};

describe('round 4 hunt regressions', () => {
	describe('isPathInside', () => {
		it('accepts nested paths and rejects sibling prefixes', () => {
			const root = path.resolve('repo-root');
			expect(isPathInside(root, path.join(root, 'sub', 'Module1.bas'))).toBe(true);
			expect(isPathInside(root, `${root}2${path.sep}Module1.bas`)).toBe(false);
		});

		it('handles root directories with trailing separator', () => {
			const root = path.parse(path.resolve('.')).root;
			expect(isPathInside(root, path.join(root, 'Module1.bas'))).toBe(true);
			expect(isPathInside(root, root)).toBe(true);
		});

		it('matches Windows paths case-insensitively', () => {
			if (process.platform !== 'win32') { return; }
			expect(isPathInside('c:\\Projects\\Book', 'C:\\PROJECTS\\BOOK\\src\\Mod1.bas')).toBe(true);
			expect(isPathInside('C:\\Projects\\Book', 'c:\\projects\\book2\\Mod1.bas')).toBe(false);
		});
	});

	describe('LinkedExportDriftTracker.hasBaseline', () => {
		it('tracks whether a baseline has been recorded without clobbering existing baselines', () => {
			const tracker = new LinkedExportDriftTracker();
			const projectPath = path.resolve('book.xlsm');
			expect(tracker.hasBaseline(projectPath, 'Module1')).toBe(false);

			tracker.recordBaseline(projectPath, 'Module1', 'Sub Original()\nEnd Sub\n');
			expect(tracker.hasBaseline(projectPath, 'Module1')).toBe(true);
			expect(tracker.hasExternalDrift(
				projectPath,
				'Module1',
				'Sub ModifiedInVbe()\nEnd Sub\n',
				'Sub ModifiedOnDisk()\nEnd Sub\n',
			)).toBe(true);
		});
	});

	describe('form preview security hardening', () => {
		it('escapes single quotes in esc()', () => {
			expect(esc(`O'Brien "quoted" <tag> &`)).toBe('O&#39;Brien &quot;quoted&quot; &lt;tag&gt; &amp;');
		});

		it('emits a nonce-based CSP and escapes </script> in identity and formName', () => {
			const payload = `</script><img src=x onerror=alert(1)>`;
			const html = renderFormSceneHtml(MINIMAL_SCENE, {
				formName: `Frm${payload}`,
				interactive: true,
				identity: { project: `C:\\wb${payload}.xlsm`, module: `Mod${payload}` },
				properties: {},
			});

			const cspMatch = html.match(
				/<meta http-equiv="Content-Security-Policy" content="[^"]*script-src 'nonce-([0-9a-f]{32})';"/,
			);
			expect(cspMatch).not.toBeNull();
			const nonce = cspMatch![1];

			const scriptTags = [...html.matchAll(/<script\b([^>]*)>/g)];
			const executableScripts = scriptTags.filter((m) => !m[1].includes('type="application/json"'));
			expect(executableScripts.length).toBe(2);
			for (const tag of executableScripts) {
				expect(tag[1]).toContain(`nonce="${nonce}"`);
			}

			expect(html).not.toContain(`Frm</script>`);
			expect(html).not.toContain(`wb</script>`);
			expect(html).not.toContain(`Mod</script>`);
			expect(html).toContain('\\u003c/script>');
		});
	});

	describe('shapeEditor.js macro preservation and a11y', () => {
		it('maps macro names case-insensitively to canonical option values and clears aria-describedby', () => {
			const scriptPath = path.resolve(__dirname, '..', '..', 'assets', 'webview', 'shapeEditor.js');
			const script = fs.readFileSync(scriptPath, 'utf8');
			expect(script).toContain('const known = new Map();');
			expect(script).toContain('const canonical = known.get(selected.toLowerCase());');
			expect(script).toContain("target.removeAttribute('aria-describedby');");
		});
	});
});
