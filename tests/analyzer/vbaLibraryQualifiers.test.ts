// The VBA library's own enums and modules, against its type library.
//
// VBA reads `VbMsgBoxResult.vbYes`, `ColorConstants.vbRed`, `Strings.Left(...)`
// and `Constants.vbCrLf` - measured in Excel 2026-09-18 - and Option Explicit
// called every one of those qualifiers an undeclared variable, where it already
// knew host enums (`XlAxisType.xlCategory`) the same way. The fixture is VBE7.DLL
// read with pythoncom: the model has to match it name for name and value for
// value, so a constant the reference lists but VBA does not have
// (vbUseCompareOption) stays out, and one it has (vbFormMDIForm) stays in.

import { readFileSync } from 'fs';
import { describe, expect, it } from 'vitest';
import {
	resolveRuntimeConstant,
	resolveVbaLibraryQualifier,
	VBA_RUNTIME_CONSTANTS,
} from '../../src/analyzer/runtime/vbaRuntime';
import { analyzeModule, resolveMemberCompletions } from '../../src/analyzer';
import { hostObjectModelForToken } from '../../src/analyzer/host/hostRegistry';
import { getAccessObjectModel } from '../../src/analyzer/host/accessObjectModel';
import { getExcelObjectModel } from '../../src/analyzer/host/excelObjectModel';
import { getPowerPointObjectModel } from '../../src/analyzer/host/powerpointObjectModel';
import { getWordObjectModel } from '../../src/analyzer/host/wordObjectModel';

interface TypeLibrary {
	enums: Record<string, Record<string, number>>;
	constantModules: Record<string, Record<string, number | string>>;
	functionModules: string[];
}

const library = JSON.parse(readFileSync('tests/fixtures/vbaTypeLibrary.json', 'utf8')) as TypeLibrary;
const lowerNames = (names: Iterable<string>): string[] => [...names].map((name) => name.toLowerCase()).sort();

describe('the VBA runtime constants, against the VBA type library', () => {
	it('has every enum member, with its value and its enum', () => {
		const wrong: string[] = [];
		for (const [enumName, members] of Object.entries(library.enums)) {
			for (const [name, value] of Object.entries(members)) {
				const constant = resolveRuntimeConstant(name);
				if (constant?.value !== value || constant.type !== enumName) {
					wrong.push(`${enumName}.${name}: ${JSON.stringify(constant)}`);
				}
			}
		}
		expect(wrong).toEqual([]);
	});

	it('has every constant of the modules of constants, in its module', () => {
		const wrong: string[] = [];
		for (const [moduleName, members] of Object.entries(library.constantModules)) {
			for (const [name, value] of Object.entries(members)) {
				const constant = resolveRuntimeConstant(name);
				const valueDiffers = typeof value === 'number' && constant?.value !== value;
				if (!constant || constant.module !== moduleName || valueDiffers) {
					wrong.push(`${moduleName}.${name}: ${JSON.stringify(constant)}`);
				}
			}
		}
		expect(wrong).toEqual([]);
	});

	it('puts no constant in a VBA enum the type library does not', () => {
		const claimed = VBA_RUNTIME_CONSTANTS
			.filter((constant) => constant.type && constant.type in library.enums)
			.filter((constant) => !lowerNames(Object.keys(library.enums[constant.type!])).includes(constant.name.toLowerCase()))
			.map((constant) => `${constant.type}.${constant.name}`);
		expect(claimed).toEqual([]);
		// The reference lists it; VBA reads it as an undeclared name.
		expect(resolveRuntimeConstant('vbUseCompareOption')).toBeUndefined();
	});

	it('knows every enum and module as a qualifier, holding exactly its constants', () => {
		for (const [name, members] of [...Object.entries(library.enums), ...Object.entries(library.constantModules)]) {
			const qualifier = resolveVbaLibraryQualifier(name);
			expect(lowerNames((qualifier?.constants ?? []).map((constant) => constant.name)), name)
				.toEqual(lowerNames(Object.keys(members)));
		}
		for (const name of library.functionModules) {
			expect(resolveVbaLibraryQualifier(name), name).toEqual({ name });
		}
	});
});

describe('a VBA enum or module as a qualifier', () => {
	const analyze = (lines: string[]): string[] => analyzeModule(
		['Option Explicit', 'Sub T()', '    Dim v As Variant', ...lines.map((line) => `    ${line}`), '    Debug.Print v', 'End Sub', ''].join('\n'),
		{ host: 'excel', knownIdentifiers: new Set<string>() },
	).map((diagnostic) => `${diagnostic.code}: ${diagnostic.message}`);

	it('reads the qualified forms VBA reads', () => {
		expect(analyze([
			'v = VbMsgBoxResult.vbYes',
			'v = VbMsgBoxStyle.vbYesNo',
			'v = FormShowConstants.vbModal',
			'v = VBA.VbMsgBoxResult.vbYes',
			'v = ColorConstants.vbRed',
			'v = KeyCodeConstants.vbKeyReturn',
			'v = SystemColorConstants.vbScrollBars',
			'v = Strings.Left("abc", 1)',
			'v = DateTime.Now',
			'v = Math.Abs(-1)',
		])).toEqual([]);
	});

	it("reads Constants as VBA's module in Excel, which has a Constants enum of its own", () => {
		expect(analyze(['v = Constants.vbCrLf'])).toEqual([]);
	});

	it('reports a member the enum does not have, as the VBE does', () => {
		expect(analyze(['v = VbMsgBoxResult.vbBogus'])).toEqual([
			"member-not-found: Method or data member not found: 'VbMsgBoxResult.vbBogus'.",
		]);
	});

	it('reports vbUseCompareOption, which VBA does not define', () => {
		expect(analyze(['v = vbUseCompareOption'])).toEqual([
			"undeclared-variable: Variable not defined: 'vbUseCompareOption'. Declare it before using it, or remove Option Explicit.",
		]);
	});

	it('offers an enum its own constants after the dot', () => {
		const source = 'Sub T()\n    v = VbMsgBoxResult.\nEnd Sub\n';
		const members = resolveMemberCompletions(source, source.indexOf('VbMsgBoxResult.') + 15, {} as never)
			.map((item) => item.name);
		expect(members.sort()).toEqual(['vbAbort', 'vbCancel', 'vbIgnore', 'vbNo', 'vbOK', 'vbRetry', 'vbYes']);
	});

	it('offers member completion and chaining after VBA. and VBA function modules', () => {
		const dotNames = (expr: string): string[] => {
			const source = `Sub T()\n    v = ${expr}\nEnd Sub\n`;
			return resolveMemberCompletions(source, source.indexOf(expr) + expr.length, {}).map((item) => item.name);
		};

		const vbaRoot = dotNames('VBA.');
		expect(vbaRoot).toEqual(expect.arrayContaining(['Left', 'MsgBox', 'Strings', 'DateTime', 'Constants', 'VbMsgBoxResult', 'Err', 'Debug', 'vbCrLf']));
		expect(dotNames('VBA.Strings.')).toEqual(expect.arrayContaining(['Left', 'Trim', 'Replace', 'Split']));
		expect(dotNames('Strings.')).toEqual(expect.arrayContaining(['Left', 'Trim', 'Replace', 'Split']));
		expect(dotNames('DateTime.')).toEqual(expect.arrayContaining(['Now', 'DateAdd', 'DateDiff']));
		expect(dotNames('Math.')).toEqual(expect.arrayContaining(['Abs', 'Sqr', 'Round']));
		expect(dotNames('VBA.Err.')).toEqual(expect.arrayContaining(['Number', 'Description', 'Raise', 'Clear']));
		expect(dotNames('VBA.Debug.')).toEqual(expect.arrayContaining(['Print', 'Assert']));
		expect(dotNames('VBA.VbMsgBoxResult.')).toEqual(expect.arrayContaining(['vbYes', 'vbNo', 'vbOK']));
	});

	it.each([
		['excel', getExcelObjectModel(), 'Excel.', ['Application', 'ActiveSheet', 'XlHAlign', 'xlHAlignCenter'], 'Excel.XlHAlign.', 'xlHAlignCenter'],
		['word', getWordObjectModel(), 'Word.', ['Application', 'ActiveDocument', 'WdColor'], 'Word.WdColor.', 'wdColorRed'],
		['powerpoint', getPowerPointObjectModel(), 'PowerPoint.', ['Application', 'ActivePresentation', 'PpSlideLayout'], 'PowerPoint.PpSlideLayout.', 'ppLayoutBlank'],
		['access', getAccessObjectModel(), 'Access.', ['Application', 'DoCmd', 'AcObjectType'], 'Access.AcObjectType.', 'acTable'],
	] as const)('offers host and Office library member completion and enum chaining on %s', (_host, model, rootExpr, expectedRoot, enumExpr, expectedConst) => {
		const namesAt = (expr: string): string[] => {
			const source = `Sub T()\n    v = ${expr}\nEnd Sub\n`;
			return resolveMemberCompletions(source, source.indexOf(expr) + expr.length, { model }).map((item) => item.name);
		};
		expect(namesAt(rootExpr)).toEqual(expect.arrayContaining([...expectedRoot]));
		expect(namesAt(enumExpr)).toContain(expectedConst);
		expect(namesAt('Office.')).toEqual(expect.arrayContaining(['MsoTriState', 'msoTrue']));
		expect(namesAt('Office.MsoTriState.')).toEqual(expect.arrayContaining(['msoTrue', 'msoFalse']));
	});

	it('lets local variables and project modules shadow library qualifier surfaces', () => {
		const shadowedVar = 'Sub T()\n    Dim Strings As Workbook\n    v = Strings.\nEnd Sub\n';
		const varMembers = resolveMemberCompletions(shadowedVar, shadowedVar.indexOf('Strings.') + 8, {}).map((item) => item.name);
		expect(varMembers).toEqual(expect.arrayContaining(['Worksheets', 'Sheets', 'Save', 'Close']));
		expect(varMembers).not.toContain('Trim');

		const shadowedModule = 'Sub T()\n    v = Excel.\nEnd Sub\n';
		const modMembers = resolveMemberCompletions(shadowedModule, shadowedModule.indexOf('Excel.') + 6, {
			projectClassMembers: [{
				name: 'Excel',
				kind: 'standardModule',
				members: [{ name: 'CustomHelper', kind: 'method' }],
			}],
		}).map((item) => item.name);
		expect(modMembers).toEqual(['CustomHelper']);
	});

	it('keeps library-qualifier diagnostics single-reported without member-not-found duplicates', () => {
		expect(analyze(['v = VBA.Nosuch'])).toHaveLength(1);
		expect(analyze(['v = VBA.Strings.Nosuch'])).toHaveLength(1);
		expect(analyze(['v = VBA.VbMsgBoxResult.vbBogus'])).toHaveLength(1);
		expect(analyze(['VBA.Err.LastDllError = 5'])).toHaveLength(1);
		for (const host of ['excel', 'word', 'powerpoint', 'access'] as const) {
			const qualifier = host === 'powerpoint' ? 'PowerPoint' : host[0].toUpperCase() + host.slice(1);
			const diags = analyzeModule(
				`Option Explicit\nSub T()\n    Dim v As Variant\n    v = ${qualifier}.Nosuch\n    Debug.Print v\nEnd Sub\n`,
				{ host, hostModel: hostObjectModelForToken(host), knownIdentifiers: new Set<string>() },
			);
			expect(diags.filter((d) => d.code === 'member-not-found'), host).toHaveLength(1);
		}
	});

	it('offers VBA.Collection and VBA.ErrObject members across all four Office hosts while respecting shadows', () => {
		for (const model of [getExcelObjectModel(), getWordObjectModel(), getPowerPointObjectModel(), getAccessObjectModel()]) {
			const colSrc = 'Sub T()\n    Dim c As Collection\n    c.\nEnd Sub\n';
			const colMembers = resolveMemberCompletions(colSrc, colSrc.indexOf('c.') + 2, { model }).map((m) => m.name);
			expect(colMembers).toEqual(['Add', 'Count', 'Item', 'Remove']);

			const vbaColSrc = 'Sub T()\n    Dim c As VBA.Collection\n    c.\nEnd Sub\n';
			const vbaColMembers = resolveMemberCompletions(vbaColSrc, vbaColSrc.indexOf('c.') + 2, { model }).map((m) => m.name);
			expect(vbaColMembers).toEqual(['Add', 'Count', 'Item', 'Remove']);

			const errSrc = 'Sub T()\n    Dim e As VBA.ErrObject\n    e.\nEnd Sub\n';
			const errMembers = resolveMemberCompletions(errSrc, errSrc.indexOf('e.') + 2, { model }).map((m) => m.name);
			expect(errMembers).toEqual(expect.arrayContaining(['Clear', 'Description', 'Number', 'Raise', 'Source']));
		}

		// Bare `Collection.` is not a global singleton receiver.
		const bareCol = 'Sub T()\n    Collection.\nEnd Sub\n';
		expect(resolveMemberCompletions(bareCol, bareCol.indexOf('Collection.') + 11, {})).toEqual([]);

		// A project class named Collection still shadows VBA.Collection.
		const shadowed = 'Sub T()\n    Dim c As Collection\n    c.\nEnd Sub\n';
		const custom = resolveMemberCompletions(shadowed, shadowed.indexOf('c.') + 2, {
			projectClassMembers: [{
				name: 'Collection',
				kind: 'class',
				members: [{ name: 'CustomPush', kind: 'method' }],
			}],
		}).map((m) => m.name);
		expect(custom).toEqual(['CustomPush']);

		// Dollar-suffixed VBA string functions resolve after library dots.
		const dollarSrc = 'Sub T()\n    s = VBA.Left$\nEnd Sub\n';
		expect(resolveMemberCompletions(dollarSrc, dollarSrc.indexOf('Left$') + 5, {}).map((m) => m.name)).toEqual(['Left$']);
	});
});
