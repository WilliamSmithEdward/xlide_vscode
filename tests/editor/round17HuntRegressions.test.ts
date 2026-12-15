import { describe, expect, it, vi } from 'vitest';
vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());
import { renameIdentifierInMExpression, extractQueryDependencies } from '../../src/vba/powerQuery/sectionParser';
import { analyzeMFormula, findMIdentifierOccurrences } from '../../src/powerQuery/mLanguage';
import { swapAdjacentSteps } from '../../src/powerQuery/pqEditorWebview';
import { shapeEditorModel, shapeEditFromForm } from '../../src/shapeEditorModel';
import { readModulesFromBuffer } from '../../src/vba/projectService';
import { ZipArchive } from '../../src/vba/zip';
import { ProjectIndex } from '../../src/analyzer';
import { collectSymbolReferences, type NavigationModule } from '../../src/vbaReferenceResolution';
import { moduleIdentityKey } from '../../src/xlideFileSystem';

describe('Round 17 bug, perf, QoL, and UI/UX hunt regressions', () => {
	it('preserves multi-word bracketed M field names like [Order Date] during rename and dependency analysis', () => {
		const expr = [
			'let',
			'    Date = #date(2026, 1, 1),',
			'    Source = #table({"Order Date", "Ship Date"}, {{Date, Date}}),',
			'    Rec = [Order Date = [Ship Date], Line Total = Source],',
			'    Picked = Table.SelectColumns(Source, {"Order Date"}),',
			'    Ref = Source[[Order Date], [Line Total]]',
			'in',
			'    Rec',
		].join('\n');

		const renamedDate = renameIdentifierInMExpression(expr, 'Date', 'OrderDay');
		expect(renamedDate).toContain('[Order Date = [Ship Date], Line Total = Source]');
		expect(renamedDate).toContain('Source[[Order Date], [Line Total]]');
		expect(renamedDate).toContain('{{OrderDay, OrderDay}}');

		const renamedSource = renameIdentifierInMExpression(expr, 'Source', 'RawData');
		expect(renamedSource).toContain('[Order Date = [Ship Date], Line Total = RawData]');

		const deps = extractQueryDependencies(
			'Table.AddColumn(Src, "X", each [Order Date] & [Line Total])',
			'Self',
			['Date', 'Total', 'Src'],
		);
		expect(deps).toEqual(['Src']);

		const occs = findMIdentifierOccurrences(expr, 'Date');
		// Only `Date = #date(...)` and `{{Date, Date}}` (3 occurrences), never `[Order Date]` or `[Ship Date]`.
		expect(occs).toHaveLength(3);

		const diags = analyzeMFormula(expr);
		expect(diags.filter((d) => d.code === 'pq-cyclic-step')).toHaveLength(0);
	});

	it('blocks swapAdjacentSteps when step B depends on step A and step A does not depend on predecessor', () => {
		const steps = [
			{ name: 'Source', expression: '#table({"Price"}, {{10}})' },
			{ name: 'TaxRate', expression: '0.08' },
			{ name: 'WithTax', expression: 'Table.AddColumn(Source, "Tax", each [Price] * TaxRate)' },
		];
		expect(swapAdjacentSteps(steps, 1)).toBe(false);
		expect(steps.map((s) => s.name)).toEqual(['Source', 'TaxRate', 'WithTax']);
	});

	it('lets Shape Editor set #000000 font color on style-colored shapes without redundant style resets', () => {
		const model = shapeEditorModel({
			host: 'excel',
			mode: 'edit',
			surface: 'Sheet1',
			shape: {
				name: 'Box1',
				kind: 'shape',
				preset: 'rect',
				text: 'Hello',
				left: 10,
				top: 10,
				width: 100,
				height: 40,
			},
		}, []);
		const initial = model.values;
		expect(initial.fontColorFromStyle).toBe(true);
		expect(initial.fontColor).toBe('#000000');

		// Leaving style color checked emits no edit.
		const unchanged = shapeEditFromForm(model, { ...initial });
		expect(unchanged.errors).toEqual({});
		expect(unchanged.edit).toBeUndefined();

		// Unchecking style color while keeping #000000 emits explicit black font color.
		const black = shapeEditFromForm(model, { ...initial, fontColorFromStyle: false, fontColor: '#000000' });
		expect(black.errors).toEqual({});
		expect(black.edit?.font?.color).toBe('#000000');
	});

	it('returns an empty module list from readModulesFromBuffer when a macro-enabled container has no VBA project yet', () => {
		const zip = new ZipArchive();
		zip.write('[Content_Types].xml', Buffer.from('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'));
		zip.write('xl/workbook.xml', Buffer.from('<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>'));
		expect(readModulesFromBuffer(zip.toBytes(), false, 'C:\\test\\NoMacrosYet.xlsm')).toEqual([]);
	});

	it('does not fall through to bare local variables for member-access or bang expressions in collectSymbolReferences', () => {
		const mod1Source = [
			'Option Explicit',
			'Public Sub Foo()',
			'End Sub',
			'Public Sub Test(ws As Object, rs As Object)',
			'    Dim Name As String',
			'    Dim x As Long',
			'    Dim Foo As Long',
			'    Name = ws.Name',
			'    x = rs!x',
			'    Module1.Foo',
			'    Foo = 1',
			'End Sub',
		].join('\n');
		const project = new ProjectIndex();
		project.setModule({ moduleName: 'Module1', moduleKind: 'standard', source: mod1Source });
		const mod: NavigationModule = {
			moduleName: 'Module1',
			type: 'standard',
			source: mod1Source,
			uri: { toString: () => 'xlide-vba:///test.xlsm/Module1.bas' } as NavigationModule['uri'],
		};
		const byModule = new Map([[moduleIdentityKey('Module1'), mod]]);

		// Cursor on `.Name` in `ws.Name`: must NOT resolve to local `Name`.
		const dotNamePos = mod1Source.indexOf('ws.Name') + 3;
		const dotRes = collectSymbolReferences(
			byModule,
			project,
			[mod],
			mod1Source,
			'Module1',
			mod,
			'Name',
			dotNamePos + 4,
			dotNamePos,
			true,
		);
		expect(dotRes.hasSymbol).toBe(false);
		expect(dotRes.references).toHaveLength(0);

		// Cursor on `!x` in `rs!x`: must NOT resolve to local `x`.
		const bangPos = mod1Source.indexOf('rs!x') + 3;
		const bangRes = collectSymbolReferences(
			byModule,
			project,
			[mod],
			mod1Source,
			'Module1',
			mod,
			'x',
			bangPos + 1,
			bangPos,
			true,
		);
		expect(bangRes.hasSymbol).toBe(false);
		expect(bangRes.references).toHaveLength(0);

		// Cursor on `Module1.Foo`: must NOT merge the unrelated local `Dim Foo As Long` / `Foo = 1`.
		const modFooPos = mod1Source.indexOf('Module1.Foo') + 8;
		const modFooRes = collectSymbolReferences(
			byModule,
			project,
			[mod],
			mod1Source,
			'Module1',
			mod,
			'Foo',
			modFooPos + 3,
			modFooPos,
			true,
		);
		const localFooOffset = mod1Source.indexOf('Foo = 1');
		expect(modFooRes.references.some((r) => r.start === localFooOffset)).toBe(false);
	});
});
