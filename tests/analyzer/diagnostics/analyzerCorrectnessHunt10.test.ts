import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { getAccessObjectModel } from '../../../src/analyzer/host/accessObjectModel';
import { getExcelObjectModel } from '../../../src/analyzer/host/excelObjectModel';
import { getPowerPointObjectModel } from '../../../src/analyzer/host/powerpointObjectModel';
import { getWordObjectModel } from '../../../src/analyzer/host/wordObjectModel';
import { ProjectIndex } from '../../../src/analyzer/symbols/projectIndex';

function codes(source: string, opts: Parameters<typeof analyzeModule>[1] = {}): string[] {
	return analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard', ...opts }).map((d) => d.code);
}

describe('VBE oracle hunt (round 10) analyzer correctness regressions', () => {
	it('flags UDT/Class/Array field comparisons in If/ElseIf/While/Do/Select instead of skipping them as assignments', () => {
		const source = [
			'Option Explicit',
			'Private Type Inner',
			'    x As Long',
			'End Type',
			'Private Type Outer',
			'    a As Inner',
			'    arr(1 To 3) As Long',
			'End Type',
			'Sub Test()',
			'    Dim t As Outer',
			'    If t.a = 1 Then Debug.Print 1',
			'    If t.arr = 1 Then Debug.Print 2',
			'End Sub',
		].join('\n');
		const diags = analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard' });
		const nonScalar = diags.filter((d) => d.code === 'non-scalar-binary-operand');
		expect(nonScalar).toHaveLength(2);
	});

	it('does not report byref-argument-type-mismatch for parenthesized ByVal copy or after nested call commas', () => {
		const source = [
			'Option Explicit',
			'Private Type T',
			'    v As Long',
			'End Type',
			'Sub Take(x As Variant)',
			'End Sub',
			'Function Add(a As Long, b As Long) As Long',
			'    Add = a + b',
			'End Function',
			'Sub Take3(a As Long, b As Long, c As Long)',
			'End Sub',
			'Sub Test()',
			'    Dim t As T',
			'    Take (t.v)',
			'    Take3 Add(1, 2), t.v, 3',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('byref-argument-type-mismatch');
	});

	it('recognizes Exit Sub inside If nested in For in omittedArguments CalleeReader', () => {
		const source = [
			'Option Explicit',
			'Sub Callee(Optional x As Variant)',
			'    Dim i As Long',
			'    For i = 1 To 1',
			'        If IsMissing(x) Then Exit Sub',
			'    Next i',
			'    Dim y As Long',
			'    y = x + 1',
			'End Sub',
			'Sub Caller()',
			'    Callee',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('variant-value-misuse');
	});

	it('treats empty arr() as a whole-array ByRef argument rather than an unallocated element access', () => {
		const source = [
			'Option Explicit',
			'Sub FillArray(a() As Long)',
			'    ReDim a(1 To 3)',
			'End Sub',
			'Sub Test()',
			'    Dim arr() As Long',
			'    FillArray arr()',
			'    Debug.Print arr(1)',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('unallocated-dynamic-array-access');
	});

	it('emits valid Dim parts() As String syntax in declareVariable quick fix for array types', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    parts = Split("a,b", ",")',
			'End Sub',
		].join('\n');
		const diags = analyzeModule(source, {
			moduleName: 'Module1',
			moduleKind: 'standard',
			knownIdentifiers: new Set(),
		});
		const undeclared = diags.find((d) => d.code === 'undeclared-variable');
		expect(undeclared).toBeDefined();
		const editText = (undeclared?.data as { declareVariable?: { edit?: { newText?: string } } })?.declareVariable?.edit?.newText;
		expect(editText).toContain('Dim parts() As String');
		expect(editText).not.toContain('As String()');
	});

	it('reports member-access-outside-with for unqualified .Member inside expressions', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim x As Long',
			'    x = .Count',
			'    Debug.Print .Count',
			'End Sub',
		].join('\n');
		const diags = analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard' });
		const outsideWith = diags.filter((d) => d.code === 'member-access-outside-with');
		expect(outsideWith.length).toBeGreaterThanOrEqual(2);
	});

	it('expects Property Let (not Property Set) when implementing a Public Enum interface variable', () => {
		const ifaceSource = [
			'Option Explicit',
			'Public Mode As VbCompareMethod',
		].join('\n');
		const implSource = [
			'Option Explicit',
			'Implements IFoo',
			'Private mMode As VbCompareMethod',
			'Private Property Get IFoo_Mode() As VbCompareMethod',
			'    IFoo_Mode = mMode',
			'End Property',
			'Private Property Let IFoo_Mode(ByVal RHS As VbCompareMethod)',
			'    mMode = RHS',
			'End Property',
		].join('\n');
		const index = new ProjectIndex();
		index.setModule({ moduleName: 'IFoo', moduleKind: 'class', source: ifaceSource });
		index.setModule({ moduleName: 'CFoo', moduleKind: 'class', source: implSource });
		const diags = analyzeModule(implSource, {
			moduleName: 'CFoo',
			moduleKind: 'class',
			projectClassMembers: index.projectClassMembers(),
		});
		expect(diags.map((d) => d.code)).not.toContain('implements-member-missing');
		expect(diags.map((d) => d.code)).not.toContain('implements-signature-mismatch');
	});

	it('checks Access Report section events via FormControlInfo.eventClass and Access WithEvents host types', () => {
		const reportSource = [
			'Option Explicit',
			'Private Sub Detail_Format(ByVal Cancel As Integer, FormatCount As Integer)',
			'    Debug.Print FormatCount',
			'End Sub',
		].join('\n');
		const reportDiags = analyzeModule(reportSource, {
			moduleName: 'Report_Sales',
			moduleKind: 'userform',
			designerClass: 'Access.Report',
			hostModel: getAccessObjectModel(),
			implicitMembers: [{ name: 'Detail', type: 'Section', eventClass: 'Access._SectionInReport' }],
		});
		expect(reportDiags.map((d) => d.code)).toContain('event-handler-signature');

		const withEventsSource = [
			'Option Explicit',
			'Private WithEvents btn As Access.CommandButton',
			'Private Sub btn_Click(ByVal x As Long)',
			'    Debug.Print x',
			'End Sub',
		].join('\n');
		const withEventsDiags = analyzeModule(withEventsSource, {
			moduleName: 'CButton',
			moduleKind: 'class',
			hostModel: getAccessObjectModel(),
		});
		expect(withEventsDiags.map((d) => d.code)).toContain('event-handler-signature');
	});

	it('flags nonexistent host library-qualified members across Word, PowerPoint, Access, and Excel', () => {
		expect(
			codes('Option Explicit\nSub Test()\n    Dim x As Variant\n    x = Word.Nosuch\nEnd Sub', {
				hostModel: getWordObjectModel(),
			}),
		).toContain('member-not-found');
		expect(
			codes('Option Explicit\nSub Test()\n    Dim x As Variant\n    x = PowerPoint.Nosuch\nEnd Sub', {
				hostModel: getPowerPointObjectModel(),
			}),
		).toContain('member-not-found');
		expect(
			codes('Option Explicit\nSub Test()\n    Dim x As Variant\n    x = Access.Nosuch\nEnd Sub', {
				hostModel: getAccessObjectModel(),
			}),
		).toContain('member-not-found');
		expect(
			codes('Option Explicit\nSub Test()\n    Dim x As Variant\n    x = Excel.Nosuch\nEnd Sub', {
				hostModel: getExcelObjectModel(),
			}),
		).toContain('member-not-found');
	});

	it('flags unreferenced MSForms constants when referencedLibraries excludes MSForms', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim x As Long',
			'    x = fmBackStyleOpaque',
			'End Sub',
		].join('\n');
		expect(
			codes(source, {
				hostModel: getAccessObjectModel(),
				knownIdentifiers: new Set(),
				referencedLibraries: ['VBA', 'Access', 'stdole', 'DAO'],
			}),
		).toContain('undeclared-variable');
		expect(
			codes(source, {
				hostModel: getExcelObjectModel(),
				knownIdentifiers: new Set(),
				referencedLibraries: ['VBA', 'Excel', 'stdole', 'Office', 'MSForms'],
			}),
		).not.toContain('undeclared-variable');
	});
});
