import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { getExcelObjectModel } from '../../../src/analyzer/host/excelObjectModel';
import { ProjectIndex } from '../../../src/analyzer/symbols/projectIndex';

function codes(source: string, opts: Parameters<typeof analyzeModule>[1] = {}): string[] {
	return analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard', ...opts }).map((d) => d.code);
}

describe('VBE oracle hunt (round 9) analyzer correctness regressions', () => {
	it('allows VBA and host Enums as For loop counters', () => {
		const source = [
			'Option Explicit',
			'Sub TestEnumForCounter()',
			'    Dim r As VbMsgBoxResult',
			'    For r = vbOK To vbCancel',
			'    Next r',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('for-counter-type');
	});

	it('coerces non-zero float and integer literals assigned to Boolean to True (-1) in straightLineValues', () => {
		const floatSrc = [
			'Option Explicit',
			'Sub TestBooleanFloat()',
			'    Dim b As Boolean',
			'    b = 0.2',
			'    If b Then',
			'        Debug.Print "runs"',
			'    Else',
			'        Dim x As Long',
			'        x = 1 / 0',
			'    End If',
			'End Sub',
		].join('\n');
		expect(codes(floatSrc)).not.toContain('division-by-zero');

		const intSrc = [
			'Option Explicit',
			'Sub TestBooleanInt()',
			'    Dim b As Boolean',
			'    b = 2',
			'    If b = 2 Then',
			'        Dim x As Long',
			'        x = 1 / 0',
			'    End If',
			'End Sub',
		].join('\n');
		expect(codes(intSrc)).not.toContain('division-by-zero');
	});

	it('does not flag Do...Loop While footer after CVErr reassignment or ElseIf after If IsError(v)', () => {
		const doLoop = [
			'Option Explicit',
			'Sub TestDoLoopFooterErrorValue()',
			'    Dim v As Variant',
			'    v = CVErr(2042)',
			'    Do',
			'        v = 1',
			'    Loop While v = 0',
			'End Sub',
		].join('\n');
		expect(codes(doLoop)).not.toContain('variant-value-misuse');

		const elseIf = [
			'Option Explicit',
			'Sub TestElseIfAfterIsError()',
			'    Dim v As Variant',
			'    v = CVErr(2042)',
			'    If IsError(v) Then',
			'        Debug.Print "error"',
			'    ElseIf v = 1 Then',
			'        Debug.Print "one"',
			'    End If',
			'End Sub',
		].join('\n');
		expect(codes(elseIf)).not.toContain('variant-value-misuse');
	});

	it('recognizes parenthesized Not (c Is Nothing) guard in single-line If', () => {
		const source = [
			'Option Explicit',
			'Sub TestGuard()',
			'    Dim c As Collection',
			'    If Not (c Is Nothing) Then Debug.Print c.Count Else Debug.Print 0',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('object-variable-not-set');
	});

	it('types Excel ActiveWindow.Parent as Workbook and accepts Boolean False on Zoom and Underline', () => {
		const winParent = [
			'Option Explicit',
			'Sub Test()',
			'    Dim wb As Workbook',
			'    Set wb = ActiveWindow.Parent',
			'End Sub',
		].join('\n');
		expect(codes(winParent)).not.toContain('assignment-object-type-mismatch');

		const boolProp = [
			'Option Explicit',
			'Sub Test()',
			'    Dim fit As Boolean',
			'    fit = False',
			'    ActiveWindow.Zoom = fit',
			'    Range("A1").Font.Underline = fit',
			'End Sub',
		].join('\n');
		expect(codes(boolProp)).not.toContain('host-property-value-out-of-range');
	});

	it('accepts structured Excel Table references with escaped quotes and parens in Formula strings', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Range("A1").Formula = "=SUM(Table1[Order \'#])"',
			'    Range("A2").Formula = "=SUM(Table1[1) Sales])"',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('formula-string-unparsed');
	});

	it('reports member-not-found on ThisWorkbook.Charts.NotAMember and removes bogus object returns on scalar Excel properties', () => {
		expect(codes('Option Explicit\nSub Test()\n    Dim v As Variant\n    v = ThisWorkbook.Charts.NotAMember\nEnd Sub'))
			.toContain('member-not-found');
		const excel = getExcelObjectModel();
		expect(excel.types['Excel.SparklineGroup']?.members.find((m) => m.name === 'DateRange')?.returns).toBeUndefined();
		expect(excel.types['Excel.PivotItem']?.members.find((m) => m.name === 'ParentShowDetail')?.returns).toBeUndefined();
		expect(excel.types['Excel.IconCriterion']?.members.find((m) => m.name === 'Icon')?.returns).toBeUndefined();
	});

	it('allows reading a ParamArray Property Get without parentheses', () => {
		const index = new ProjectIndex();
		index.setModule({
			moduleName: 'Class1',
			moduleKind: 'class',
			source: [
				'Option Explicit',
				'Public Property Get Items(ParamArray args() As Variant) As Long',
				'    Items = 1',
				'End Property',
			].join('\n'),
		});
		const modSrc = [
			'Option Explicit',
			'Public Sub Test()',
			'    Dim c As New Class1',
			'    Dim x As Long',
			'    x = c.Items',
			'End Sub',
		].join('\n');
		index.setModule({ moduleName: 'Module1', moduleKind: 'standard', source: modSrc });
		expect(codes(modSrc, { projectClassMembers: index.projectClassMembers() })).not.toContain('argument-count');
	});

	it('reports undeclared variable used before implicit ReDim under Option Explicit', () => {
		const source = [
			'Option Explicit',
			'Public Sub Test()',
			'    x(1) = 10',
			'    ReDim x(1 To 3) As Long',
			'End Sub',
		].join('\n');
		expect(codes(source, { knownIdentifiers: new Set() })).toContain('undeclared-variable');
	});

	it('does not flag Open Access Read, Go To label, RaiseEvent, or TypeOf Is before same-named Dim', () => {
		expect(codes('Option Explicit\nSub Test()\n    Open "C:\\t.txt" For Binary Access Read As #1\n    Close #1\n    Dim Access As Long\n    Access = 1\nEnd Sub'))
			.not.toContain('undeclared-variable');
		expect(codes('Option Explicit\nSub Test()\n    Go To Done\n    Dim Done As Long\nDone:\nEnd Sub'))
			.not.toContain('undeclared-variable');
		expect(codes('Option Explicit\nSub Test(ByVal o As Object)\n    If TypeOf o Is Collection Then\n    End If\n    Dim Collection As Long\n    Collection = 1\nEnd Sub'))
			.not.toContain('undeclared-variable');
		expect(codes('Option Explicit\nPublic Event Ev()\nPublic Sub Test()\n    RaiseEvent Ev\n    Dim Ev As Long\n    Ev = 1\nEnd Sub', { moduleName: 'Class1', moduleKind: 'class' }))
			.not.toContain('duplicate-declaration');
	});

	it('reports invalid VBA./Excel. members in If headers and Const values, and bare VBA in Const/Enum', () => {
		expect(codes('Option Explicit\nConst K = VBA.Nope\n')).toContain('member-not-found');
		expect(codes('Option Explicit\nSub Test()\n    If VBA.Nope Then\n    End If\nEnd Sub')).toContain('member-not-found');
		expect(codes('Option Explicit\nSub Test()\n    If Excel.Nope Then\n    End If\nEnd Sub')).toContain('member-not-found');
		expect(codes('Option Explicit\nConst K = VBA\n', { knownIdentifiers: new Set() })).toContain('undeclared-variable');
		expect(codes('Option Explicit\nPublic Enum E\n    eA = VBA\nEnd Enum\n', { knownIdentifiers: new Set() })).toContain('undeclared-variable');
	});
});
