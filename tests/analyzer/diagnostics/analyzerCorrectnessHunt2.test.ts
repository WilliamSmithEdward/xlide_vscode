// Diagnostics tests: round-2 oracle-verified analyzer correctness hunt
// (measured in Excel 16.0 build 20625.20174 via syntax_corpus/oracle/run_vbe_oracle.mjs).

import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';
import { buildVbaProjectIndex, projectAnalysisOptionsForModule, projectProcedureSignatures } from '../../../src/vbaProjectAnalysis';
import { EXCEL_OBJECT_MODEL } from '../../../src/analyzer/host/excelObjectModel';
import { WORD_OBJECT_MODEL } from '../../../src/analyzer/host/wordObjectModel';
import { POWERPOINT_OBJECT_MODEL } from '../../../src/analyzer/host/powerpointObjectModel';
import { ACCESS_OBJECT_MODEL } from '../../../src/analyzer/host/accessObjectModel';
import { VB6_OBJECT_MODEL } from '../../../src/analyzer/host/vb6ObjectModel';
import type { HostObjectModel } from '../../../src/analyzer/host/excelObjectModel';

function errorCodes(source: string, hostModel?: HostObjectModel): string[] {
	const { diagnostics } = analyzeVbaModuleSource({
		source,
		moduleName: 'Module1',
		moduleKind: 'standard',
		hostModel,
	});
	return diagnostics.filter((d) => d.severity === 'error').map((d) => d.code);
}

function projectErrorCodes(
	modules: Array<{ moduleName: string; type: 'standard' | 'class'; source: string }>,
	targetName = 'Module1',
	hostModel?: HostObjectModel,
): string[] {
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	const target = modules.find((m) => m.moduleName === targetName)!;
	const { diagnostics } = analyzeVbaModuleSource({
		source: target.source,
		moduleName: target.moduleName,
		moduleKind: target.type,
		hostModel,
		...projectAnalysisOptionsForModule(project, target.moduleName, procedures),
	} as never);
	return diagnostics.filter((d) => d.severity === 'error').map((d) => d.code);
}

describe('round-2 oracle-verified false positives removed', () => {
	it('does not treat generic Object locals as 1-based Collections and clears stale Collection aliases', () => {
		const objLoop = [
			'Option Explicit',
			'Sub Demo(ByVal re As Object, ByVal s As String)',
			'    Dim matches As Object',
			'    Set matches = re.Execute(s)',
			'    Dim i As Long',
			'    For i = 0 To matches.Count - 1',
			'        Debug.Print matches(i)',
			'    Next i',
			'End Sub',
		].join('\n');
		expect(errorCodes(objLoop)).toEqual([]);

		const aliasSrc = [
			'Option Explicit',
			'Private Sub AddItems(ByVal col As Collection)',
			'    col.Add 1',
			'End Sub',
			'Sub Demo()',
			'    Dim c1 As New Collection',
			'    Dim c2 As Collection',
			'    Set c2 = c1',
			'    AddItems c2',
			'    MsgBox c1(1)',
			'End Sub',
		].join('\n');
		expect(errorCodes(aliasSrc)).toEqual([]);
	});

	it('forgets With Dictionary subjects on single-line If and nested blocks', () => {
		const dictSrc = [
			'Option Explicit',
			'Sub Demo(ByVal flag As Boolean)',
			'    Dim d As Object',
			'    Set d = CreateObject("Scripting.Dictionary")',
			'    With d',
			'        If flag Then .Add "a", 1',
			'        .Remove "a"',
			'    End With',
			'End Sub',
		].join('\n');
		expect(errorCodes(dictSrc)).toEqual([]);
	});

	it('handles function calls before ^, Currency /, NPer with omitted fv, Option Compare Text Like, and DateAdd Long.Min', () => {
		const src = [
			'Option Explicit',
			'Option Compare Text',
			'Const X = 900000000000000@ / 0.5',
			'Sub Demo()',
			'    Dim x As Double, d As Date, ok As Boolean',
			'    x = Abs(-4) ^ 0.5',
			'    x = Cos(0) ^ -1',
			'    x = 900000000000000@ / 0.5',
			'    x = NPer(0.5, -100, 250, , 1)',
			'    ok = "b" Like "[a-Z]"',
			'    d = DateAdd("s", -2147483648#, #1/1/2000#)',
			'End Sub',
		].join('\n');
		expect(errorCodes(src)).toEqual([]);
	});

	it('handles WorksheetFunction.Match wildcards, sheet-name comparisons, quoted sheet formulas, and bang VBA/Excel members', () => {
		const src = [
			'Option Explicit',
			'Sub Demo(ByVal rs As Object)',
			'    Dim pos As Variant',
			'    pos = Application.WorksheetFunction.Match("a*", Array("apple", "banana"), 0)',
			'    Debug.Print Worksheets(1).Name = ""',
			'    MsgBox ActiveSheet.Name = "History"',
			'    Range("A1").Formula = "=\'Sales (2025\'!A1"',
			'    Debug.Print rs!VBA.Value',
			'    Debug.Print rs!Excel.Value',
			'End Sub',
		].join('\n');
		expect(errorCodes(src, EXCEL_OBJECT_MODEL)).toEqual([]);
	});

	it('allows single-line If Variant-array assignments, valid AddressOf forms, literals, locked-array guards, and obj.TypeOf Is', () => {
		const src = [
			'Option Explicit',
			'Public Sub Cb()',
			'End Sub',
			'Private Sub Take(ByVal fn As LongPtr)',
			'End Sub',
			'Private Sub Take2(ByVal flag As Boolean, ByVal fn As LongPtr)',
			'End Sub',
			'Private Sub Zap(ByRef v As Long, ByRef arr() As Long)',
			'    ReDim arr(5)',
			'End Sub',
			'Sub Demo(ByVal c As Collection, ByVal obj As Object, ByVal x As Long)',
			'    Dim v As Variant, w As Variant',
			'    v = Array(1, 2)',
			'    If True Then w = v',
			'    If True Then v = 5',
			'    If True Then Take AddressOf Cb',
			'    Take fn:=AddressOf Cb',
			'    With c',
			'        .Add AddressOf Cb',
			'    End With',
			'    Take2 x = 1, AddressOf Cb',
			'    Dim d As Date, f As Single, s As String',
			'    d = #2000-Jan-15#',
			'    f = 3.4028234E+38!',
			'    s = 3000000000&(1 + 2)',
			'    Dim a() As Long, elem As Variant, b(1) As Long',
			'    ReDim a(1)',
			'    For Each elem In a',
			'        If elem = 0 Then Exit For',
			'        ReDim a(5)',
			'    Next elem',
			'    Zap a(0) + b(0), a',
			'    If obj.TypeOf Is Nothing Then Exit Sub',
			'End Sub',
		].join('\n');
		expect(errorCodes(src)).toEqual([]);
	});

	it('does not let a same-named project class shadow library-qualified WithEvents Excel.Application', () => {
		const codes = projectErrorCodes([
			{ moduleName: 'Application', type: 'class', source: 'Option Explicit\nPublic Event SheetChange(ByVal x As Long)\n' },
			{ moduleName: 'Class2', type: 'class', source: 'Option Explicit\nPrivate WithEvents app As Excel.Application\nPrivate Sub app_SheetChange(ByVal Sh As Object, ByVal Target As Range)\nEnd Sub\n' },
		], 'Class2', EXCEL_OBJECT_MODEL);
		expect(codes).toEqual([]);
	});
});

describe('round-2 oracle-verified VBE errors now caught', () => {
	it('catches integer-division Long overflow, class AddressOf, labeled/Select Is Nothing, and unary minus on parenthesized array', () => {
		expect(errorCodes('Option Explicit\nSub Demo()\n    Dim x As Double\n    x = (100000# \\ 1#) * 100000&\nEnd Sub\n')).toContain('arithmetic-overflow');

		expect(projectErrorCodes([
			{ moduleName: 'Class1', type: 'class', source: 'Option Explicit\nPublic Sub Cb()\nEnd Sub\nPrivate Sub Take(ByVal fn As LongPtr)\nEnd Sub\nPublic Sub Test()\n    Take AddressOf Cb\nEnd Sub\n' },
		], 'Class1')).toContain('addressof-misuse');

		expect(errorCodes('Option Explicit\nSub Demo()\n    Dim n As Long\n10  If n Is Nothing Then Exit Sub\nEnd Sub\n')).toContain('is-operator-non-object');
		expect(errorCodes('Option Explicit\nSub Demo()\n    Dim n As Long\n    Select Case n Is Nothing\n    End Select\nEnd Sub\n')).toContain('is-operator-non-object');
		expect(errorCodes('Option Explicit\nSub Demo()\n    Dim a(2) As Long, x As Long\n    x = -(a)\nEnd Sub\n')).toContain('non-scalar-binary-operand');
	});

	it('behaves consistently across Excel, Word, PowerPoint, Access, and VB6 hosts', () => {
		const hosts: Array<[string, HostObjectModel]> = [
			['Excel', EXCEL_OBJECT_MODEL],
			['Word', WORD_OBJECT_MODEL],
			['PowerPoint', POWERPOINT_OBJECT_MODEL],
			['Access', ACCESS_OBJECT_MODEL],
			['VB6', VB6_OBJECT_MODEL],
		];
		const src = [
			'Option Explicit',
			'Sub Demo()',
			'    Dim n As Long, a(2) As Long, x As Long',
			'10  If n Is Nothing Then Exit Sub',
			'    x = -(a)',
			'End Sub',
		].join('\n');
		for (const [label, model] of hosts) {
			const codes = errorCodes(src, model);
			expect(codes, label).toContain('is-operator-non-object');
			expect(codes, label).toContain('non-scalar-binary-operand');
		}
	});
});
