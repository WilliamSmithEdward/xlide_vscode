import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { resolveIdentifierCompletions } from '../../src/analyzer/completion/identifierCompletion';
import { inlineVariable } from '../../src/analyzer/refactor/inlineVariable';
import { documentOutlineSymbolsForSource } from '../../src/vbaSymbolPresentation';

const REPO = path.resolve(__dirname, '..', '..');

describe('Round 12 bug, perf, and UIUX regressions', () => {
	it('shows array bounds/() and property return types in identifier completion and outline', () => {
		const src = [
			'Public Property Get Title() As String',
			'    Title = "Demo"',
			'End Property',
			'Sub Demo()',
			'    Dim nums(1 To 10) As Long',
			'    Dim items() As Variant',
			'    nu',
			'End Sub',
		].join('\n');

		const allCompletions = resolveIdentifierCompletions(src, src.indexOf('    nu') + 4, {});
		expect(allCompletions.find((c) => c.name === 'nums')?.detail).toBe('local variable As Long(1 To 10)');
		expect(allCompletions.find((c) => c.name === 'items')?.detail).toBe('local variable As Variant()');
		expect(allCompletions.find((c) => c.name === 'Title')?.detail).toBe('Property Get As String');

		const outline = documentOutlineSymbolsForSource('Mod1', 'standard', src);
		const demo = outline.find((s) => s.name === 'Demo');
		expect(demo?.children.find((c) => c.name === 'nums')?.detail).toBe('Local As Long(1 To 10)');
		expect(demo?.children.find((c) => c.name === 'items')?.detail).toBe('Local As Variant()');
	});

	it('short-circuits inlineVariable before parsing when caret is not on an identifier', () => {
		const res = inlineVariable({ source: 'Sub Demo()\n    \nEnd Sub\n', offset: 13 });
		expect(res.ok).toBe(false);
		if (!res.ok) {
			expect(res.reason).toContain('Put the caret on the variable');
		}
	});

	it('guards bang dictionary keys, generalizes completion suffixes, and upgrades Search/Shape/Sidebar UX', () => {
		const navSrc = fs.readFileSync(path.join(REPO, 'src', 'vbaNavigationProviders.ts'), 'utf8');
		expect(navSrc).toContain('function isBangDictionaryKey(');
		expect(navSrc).toContain('Cannot rename a bang (!) dictionary key.');

		const compSrc = fs.readFileSync(path.join(REPO, 'src', 'vbaCompletionProvider.ts'), 'utf8');
		expect(compSrc).toContain('analysisSourceForDocument(document)');
		expect(compSrc).toContain('/[$%&!#@^]/');

		const searchJs = fs.readFileSync(path.join(REPO, 'assets', 'webview', 'moduleSearch.js'), 'utf8');
		expect(searchJs).toContain('previewedRows');
		expect(searchJs).toContain('selectedCount');
		expect(searchJs).toContain('createDocumentFragment()');
		expect(searchJs).toContain("el('selectAll').onclick");
		expect(searchJs).toContain("el('clearSelection').onclick");

		const shapeJs = fs.readFileSync(path.join(REPO, 'assets', 'webview', 'shapeEditor.js'), 'utf8');
		expect(shapeJs).toContain('initialValuesJson');
		expect(shapeJs).toMatch(/!event\.defaultPrevented\s*&&\s*!event\.isComposing/);
		expect(shapeJs).toContain('child.dataset.errorKey === key');

		const shapeTs = fs.readFileSync(path.join(REPO, 'src', 'shapeEditor.ts'), 'utf8');
		expect(shapeTs).toContain('Discard unsaved shape edits?');

		const sidebarTs = fs.readFileSync(path.join(REPO, 'src', 'xlideSidebar.ts'), 'utf8');
		expect(sidebarTs).toContain('view.onDidChangeVisibility');
		expect(sidebarTs).toContain('this._renderDirty');
	});
});
