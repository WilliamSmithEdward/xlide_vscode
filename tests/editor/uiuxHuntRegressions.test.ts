import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { vbaProcedureRanges } from '../../src/vbaProcedureAtLine';
import { WEBVIEW_TOAST_HTML } from '../../src/webview/page';

describe('UI/UX, perf, and QoL hunt regressions', () => {
	it('recognizes VBA/VB6 procedures with type-declaration suffixes in vbaProcedureRanges', () => {
		const source = [
			'Option Explicit',
			'',
			'Public Function FormatLabel$(ByVal v As Variant)',
			'    FormatLabel$ = CStr(v)',
			'End Function',
			'',
			'Private Property Get TotalCount%()',
			'    TotalCount% = 42',
			'End Property',
		].join('\n');
		const ranges = vbaProcedureRanges(source);
		expect(ranges.map((r) => `${r.kind} ${r.name}`)).toEqual([
			'Function FormatLabel$',
			'Property Get TotalCount%',
		]);
	});

	it('keeps search worker error ids dynamic, clamps analysis menus, and marks webview toasts as live regions', () => {
		const root = path.resolve(__dirname, '../..');
		const searchJs = fs.readFileSync(path.join(root, 'assets/webview/moduleSearch.js'), 'utf8');
		expect(searchJs).toContain('activeMatchId = data.id;');
		expect(searchJs).toContain('id: activeMatchId');
		expect(searchJs).toContain('if (!busy && count === 0 && !complete) { return; }');

		const analysisJs = fs.readFileSync(path.join(root, 'assets/webview/projectAnalysis.js'), 'utf8');
		expect(analysisJs).toContain('document.createDocumentFragment()');
		expect(analysisJs).toContain('Math.max(8, Math.min(x, window.innerWidth - rect.width - 8))');

		const globalSettingsHtml = fs.readFileSync(path.join(root, 'assets/webview/globalSettings.html'), 'utf8');
		expect(globalSettingsHtml).toContain('role="status" aria-live="polite"');
		expect(WEBVIEW_TOAST_HTML).toContain('role="status" aria-live="polite"');
	});
});
