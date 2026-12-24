import { describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import { analyzeModule } from '../../src/analyzer/diagnostics/analyzeModule';
import { calleeKeepsArgument } from '../../src/analyzer/diagnostics/calleeArguments';
import { analyzeModuleRulesIncremental } from '../../src/analyzer/diagnostics/incrementalRules';
import { analyzeMFormula } from '../../src/powerQuery/mLanguage';
import { buildLetFormula } from '../../src/vba/powerQuery/sectionParser';
import {
	buildAccessMacroLaunchScript,
	buildHostOpenScript,
	buildPowerPointMacroLaunchScript,
	buildWordMacroLaunchScript,
} from '../../src/officeHostLauncher';

const SRC = path.join(__dirname, '..', '..', 'src');

describe('Round 15 analyzer, Power Query, and multi-host regressions', () => {
	it('calleeArguments: handles deeply nested If blocks linearly without exponential blowup', () => {
		const depth = 22;
		const lines: string[] = ['Sub Deep(ByRef x As Long)'];
		for (let i = 0; i < depth; i++) {
			lines.push(`If x > ${i} Then`);
		}
		lines.push('Debug.Print x');
		for (let i = 0; i < depth; i++) {
			lines.push('End If');
		}
		lines.push('End Sub');
		const source = lines.join('\n');

		const start = Date.now();
		const keeps = calleeKeepsArgument(source);
		expect(keeps('Deep', 0)).toBe(true);
		// With the old O(2^22) bug this took tens of seconds; linear should be < 500ms.
		expect(Date.now() - start).toBeLessThan(1000);
	});

	it('deletedObjects: does not leak closed/deleted object state across If/Else or Select Case arms', () => {
		const source = [
			'Option Explicit',
			'Sub TestBranches(flag As Boolean, mode As Long)',
			'    Dim wb As Workbook',
			'    Set wb = ActiveWorkbook',
			'    If flag Then',
			'        wb.Close False',
			'    Else',
			'        Debug.Print wb.Name',
			'    End If',
			'    Select Case mode',
			'        Case 1',
			'            wb.Close False',
			'        Case 2',
			'            Debug.Print wb.Name',
			'    End Select',
			'End Sub',
		].join('\n');

		const diags = analyzeModule(source, { moduleName: 'M', moduleKind: 'standard' });
		expect(diags.filter((d) => d.code === 'objectUsedAfterDelete')).toEqual([]);
	});

	it('arrays: does not leak ReDim shape across If/Else arms or retain stale shape after conditional ReDim', () => {
		const source = [
			'Option Explicit',
			'Sub TestRedimBranches(is2D As Boolean, cond As Boolean)',
			'    Dim a() As Long',
			'    If is2D Then',
			'        ReDim a(1 To 2, 1 To 5)',
			'    Else',
			'        ReDim a(1 To 4)',
			'        ReDim Preserve a(1 To 10)',
			'    End If',
			'    Dim b() As Long',
			'    ReDim b(1 To 2, 1 To 5)',
			'    If cond Then',
			'        ReDim b(1 To 3, 1 To 5)',
			'    End If',
			'    ReDim Preserve b(1 To 3, 1 To 6)',
			'End Sub',
		].join('\n');

		const diags = analyzeModule(source, { moduleName: 'M', moduleKind: 'standard' });
		expect(diags.filter((d) => d.code === 'redimPreserveDimensionChange')).toEqual([]);
	});

	it('incrementalRules: lazily computes effectText without breaking incremental invalidation', () => {
		const v1 = [
			'Option Explicit',
			'Function Alpha() As Long',
			'    Alpha = 1',
			'End Function',
			'Sub Beta()',
			'    Dim x As Long',
			'    x = Alpha()',
			'    Debug.Print x',
			'End Sub',
		].join('\n');
		const v2 = v1.replace('Debug.Print x', 'Debug.Print x\n    Debug.Print "hi"');

		const first = analyzeModuleRulesIncremental(v1, { moduleName: 'M', moduleKind: 'standard' }, undefined, []);
		const second = analyzeModuleRulesIncremental(v2, { moduleName: 'M', moduleKind: 'standard' }, first.state, []);
		expect(second.mode).toBe('incremental');
		expect(second.diagnostics.filter((d) => d.severity === 'error')).toEqual([]);
	});

	it('mLanguage: does not flag bracketed dotted column names as pq-unknown-stdlib-member', () => {
		const formula = [
			'let',
			'    Source = #table({"Order.ID", "File.Name", "Date.Created"}, {{1, "a.csv", #date(2026, 1, 1)}}),',
			'    Filtered = Table.SelectRows(Source, each [Order.ID] > 0 and [File.Name] <> "" and [Date.Created] <> null)',
			'in',
			'    Filtered',
		].join('\r\n');

		const diags = analyzeMFormula(formula);
		expect(diags.filter((d) => d.code === 'pq-unknown-stdlib-member')).toEqual([]);
	});

	it('sectionParser: buildLetFormula puts comma on new line when step ends with a // line comment', () => {
		const formula = buildLetFormula([
			{ name: 'Source', expression: '#table({"A"}, {{1}}) // seed table' },
			{ name: 'Final', expression: 'Table.SelectRows(Source, each [A] > 0)' },
		], 'Final');

		expect(formula).toContain('#table({"A"}, {{1}}) // seed table\r\n    ,');
		const diags = analyzeMFormula(formula);
		expect(diags.filter((d) => d.severity === 'error')).toEqual([]);
	});

	it('mLanguageProviders: fixes completion ranges and self-cyclic @ quick fix', () => {
		const src = fs.readFileSync(path.join(SRC, 'powerQuery', 'mLanguageProviders.ts'), 'utf8');
		expect(src).toContain('cloneWithRange(memberItems, replaceRange)');
		expect(src).toContain('cloneWithRange(staticCatalog.intrinsicItems, replaceRange)');
		expect(src).toContain('const quotedMatch = /#"[^"]*$/.exec(linePrefix);');
		expect(src).toContain("code === 'pq-cyclic-step' && diag.message.includes(\"without '@\")");
	});

	it('pqEditorWebview: preserves resultStepName and tracks fxDirty separately from dirty', () => {
		const src = fs.readFileSync(path.join(SRC, 'powerQuery', 'pqEditorWebview.ts'), 'utf8');
		const js = fs.readFileSync(path.join(SRC, '..', 'assets', 'webview', 'pqEditor.js'), 'utf8');
		expect(src).toContain('buildLetFormula(steps, resultStepName)');
		expect(js).toContain('let fxDirty = false;');
		expect(js).toContain('{ ignoreFx: true }');
	});

	it('officeHostLauncher & officeWriteCoordinator: Access path fallback and 4-host F5 foregrounding parity', () => {
		const wordScript = buildWordMacroLaunchScript('C:\\Docs\\Report.docm', 'Module1.Main');
		const pptScript = buildPowerPointMacroLaunchScript('C:\\Decks\\Deck.pptm', 'Module1.Main');
		const accessMacroScript = buildAccessMacroLaunchScript('C:\\Data\\App.accdb', 'Main');
		const accessOpenScript = buildHostOpenScript({
			host: 'access',
			filePath: 'C:\\Data\\App.accdb',
			attachToRunning: true,
			readOnly: false,
		});

		expect(wordScript).toContain('SetForegroundWindow');
		expect(pptScript).toContain('SetForegroundWindow');
		expect(accessMacroScript).toContain('SetForegroundWindow');
		expect(accessMacroScript).toContain('Test-XlideOtherLocalFile');
		expect(accessOpenScript).toContain('Test-XlideOtherLocalFile');

		const coordSrc = fs.readFileSync(path.join(SRC, 'officeWriteCoordinator.ts'), 'utf8');
		expect(coordSrc).toContain('[IO.Path]::GetFileName($open) -ieq $targetName');
	});
});
