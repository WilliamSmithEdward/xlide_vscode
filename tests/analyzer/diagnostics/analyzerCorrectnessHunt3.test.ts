// Diagnostics tests: round-3 oracle-verified analyzer correctness hunt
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

describe('round-3 oracle-verified false positives removed', () => {
	it('allows FSO CreateTextFile(p, False), dynamic OpenTextFile Create, and single-line If Else DeleteFile', () => {
		const fsoCreate = [
			'Option Explicit',
			'Sub Demo(ByVal createIfMissing As Boolean)',
			'    Dim fso As Object, ts As Object, p As String',
			'    Set fso = CreateObject("Scripting.FileSystemObject")',
			'    Set ts = fso.CreateTextFile("C:\\temp\\brand_new.txt", False)',
			'    p = "C:\\temp\\log.txt"',
			'    If fso.FileExists(p) Then fso.DeleteFile p',
			'    Set ts = fso.OpenTextFile(p, 8, createIfMissing)',
			'End Sub',
		].join('\n');
		expect(errorCodes(fsoCreate)).toEqual([]);

		const fsoElse = [
			'Option Explicit',
			'Sub Demo()',
			'    Dim fso As Object, p As String',
			'    Set fso = CreateObject("Scripting.FileSystemObject")',
			'    p = "C:\\temp\\a.txt"',
			'    fso.CreateTextFile p',
			'    If fso.FileExists(p) Then MsgBox "exists" Else fso.DeleteFile p',
			'    fso.GetFile p',
			'End Sub',
		].join('\n');
		expect(errorCodes(fsoElse)).toEqual([]);
	});

	it('allows late-bound 0-arg Collection property indexing, write-only Let/indexed Let, and bang-qualified names', () => {
		const cls = [
			'Option Explicit',
			'Public Property Get Items() As Collection',
			'    Set Items = New Collection',
			'    Items.Add "hello"',
			'End Property',
			'Public Property Let Val(ByVal v As Long)',
			'End Property',
			'Public Property Let Cell(ByVal idx As Long, ByVal v As Long)',
			'End Property',
		].join('\n');
		const mod = [
			'Option Explicit',
			'Sub Demo(ByVal rs As Object)',
			'    Dim o As Object, c As Collection, s As String',
			'    Set o = New Class1',
			'    s = o.Items(1)',
			'    Let o.Val = 5',
			'    o.Cell(1) = 5',
			'    MsgBox rs!c.Value',
			'End Sub',
		].join('\n');
		expect(projectErrorCodes([
			{ moduleName: 'Class1', type: 'class', source: cls },
			{ moduleName: 'Module1', type: 'standard', source: mod },
		])).toEqual([]);
	});

	it('allows Access RunSQL SELECT INTO, bracketed apostrophe identifiers, and bracketed INSERT columns', () => {
		const src = [
			'Option Explicit',
			'Sub Demo()',
			'    Dim v As Variant',
			'    DoCmd.RunSQL "SELECT * INTO BackupT1 FROM T1"',
			'    v = DLookup("ID", "T1", "[Owner\'s ID] = 5")',
			'    CurrentDb.Execute "INSERT INTO T1 ([Price (USD)]) VALUES (10)"',
			'End Sub',
		].join('\n');
		expect(errorCodes(src, ACCESS_OBJECT_MODEL)).toEqual([]);
	});

	it('handles deletedObjects single-line If rebinds and deletedSettings single-line If On Error Resume Next', () => {
		const delObj = [
			'Option Explicit',
			'Private Sub Rebind(ByRef s As Shape)',
			'    Set s = ActiveSheet.Shapes(2)',
			'End Sub',
			'Sub Demo(ByVal recreate As Boolean)',
			'    Dim s As Shape',
			'    Set s = ActiveSheet.Shapes(1)',
			'    s.Delete',
			'    If recreate Then Set s = ActiveSheet.Shapes(2)',
			'    If recreate Then MsgBox s.Name',
			'    s.Delete',
			'    Rebind s:=s',
			'    MsgBox s.Name',
			'End Sub',
		].join('\n');
		expect(errorCodes(delObj, EXCEL_OBJECT_MODEL)).toEqual([]);

		const delSet = [
			'Option Explicit',
			'Sub Demo()',
			'    If True Then On Error Resume Next',
			'    DeleteSetting "App", "Sec", "Key"',
			'    DeleteSetting "App", "Sec", "Key"',
			'End Sub',
		].join('\n');
		expect(errorCodes(delSet)).toEqual([]);
	});

	it('handles loop early exit before out-of-bounds, stepped loop singleLineIfTail, and conditional singleLineIfTail in walkEnteringBlocks', () => {
		const src = [
			'Option Explicit',
			'Sub Demo(ByVal flag As Boolean)',
			'    Dim a(1 To 5) As Long, i As Long',
			'    For i = 1 To 10',
			'        a(i) = i',
			'        If i = 5 Then Exit For',
			'    Next i',
			'    i = 1',
			'    If flag Then a(1) = 1: i = 0',
			'    Do While i <= 5',
			'        a(i) = 1',
			'        i = i + 1',
			'    Loop',
			'    Dim c As New Collection, o As Object',
			'    c.Add New Collection',
			'    If flag Then a(1) = 1: c.Add 123, Before:=1',
			'    Set o = c(1)',
			'End Sub',
		].join('\n');
		expect(errorCodes(src)).toEqual([]);
	});

	it('handles nested ByRef mutations in Debug.Print/Collection/GoTo, IsEmpty(Long), CByte(CVErr(10)), With class init, c.Value(), and conditionValues header lookup', () => {
		const mut = 'Option Explicit\nPrivate Function Mutate(ByRef x As Long) As Boolean\n    x = 2\n    Mutate = True\nEnd Function\n';
		expect(errorCodes(mut + 'Sub Demo()\n    Dim d As Long, r As Double\n    d = 0\n    Debug.Print Mutate(d)\n    r = 10 / d\nEnd Sub\n'), 'Debug.Print Mutate(d)').toEqual([]);
		expect(errorCodes(mut + 'Sub Demo()\n    Dim d As Long, r As Double, k As New Collection\n    d = 0\n    k.Add Mutate(d)\n    r = 10 / d\nEnd Sub\n'), 'k.Add Mutate(d)').toEqual([]);
		expect(errorCodes(mut + 'Sub Demo()\n    Dim d As Long, r As Double\n    d = 0\n    If Mutate(d) Then GoTo Done\n    Exit Sub\nDone:\n    r = 10 / d\nEnd Sub\n'), 'If Mutate(d) Then GoTo Done').toEqual([]);
		expect(errorCodes('Option Explicit\nSub Demo()\n    Dim v As Variant, n As Long, d As Long, r As Double\n    d = 0\n    n = v\n    If IsEmpty(n) Then\n        r = 10 / d\n    End If\nEnd Sub\n'), 'IsEmpty(Long)').toEqual([]);
		expect(errorCodes('Option Explicit\nSub Demo()\n    Dim b As Byte, v As Variant\n    b = CByte(CVErr(10))\n    If v Then\n    End If\n    v = Array(1, 2)\nEnd Sub\n'), 'CByte(CVErr(10)) & conditionValues').toEqual([]);

		const cls = [
			'Option Explicit',
			'Public M As Collection',
			'Public Property Get Value() As Long',
			'    Value = 1',
			'End Property',
		].join('\n');
		const caller = [
			'Option Explicit',
			'Sub Demo()',
			'    Dim c As New Class1, x As Long',
			'    With c',
			'        Set .M = New Collection',
			'    End With',
			'    c.M.Add 1',
			'    x = c.Value()',
			'End Sub',
		].join('\n');
		expect(projectErrorCodes([
			{ moduleName: 'Class1', type: 'class', source: cls },
			{ moduleName: 'Module1', type: 'standard', source: caller },
		])).toEqual([]);
	});
});

describe('round-3 oracle-verified VBE runtime errors now caught', () => {
	it('catches ElseIf and Loop While on CVErr(2042) across Excel, Word, PowerPoint, Access, and VB6', () => {
		const hosts: Array<[string, HostObjectModel]> = [
			['Excel', EXCEL_OBJECT_MODEL],
			['Word', WORD_OBJECT_MODEL],
			['PowerPoint', POWERPOINT_OBJECT_MODEL],
			['Access', ACCESS_OBJECT_MODEL],
			['VB6', VB6_OBJECT_MODEL],
		];
		const src = [
			'Option Explicit',
			'Sub Demo(ByVal flag As Boolean)',
			'    Dim v As Variant',
			'    v = CVErr(2042)',
			'    If flag Then',
			'    ElseIf v Then',
			'    End If',
			'    Do',
			'    Loop While v',
			'End Sub',
		].join('\n');
		for (const [label, model] of hosts) {
			const codes = errorCodes(src, model);
			expect(codes.filter((c) => c === 'variant-value-misuse').length, label).toBe(2);
		}
	});
});
