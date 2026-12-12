// Diagnostics tests: round-4 oracle-verified analyzer correctness hunt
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

function errorCodes(source: string, opts?: { hostModel?: HostObjectModel; referencedLibraries?: readonly string[]; moduleKind?: 'standard' | 'class' }): string[] {
	const { diagnostics } = analyzeVbaModuleSource({
		source,
		moduleName: 'Module1',
		moduleKind: opts?.moduleKind ?? 'standard',
		hostModel: opts?.hostModel,
		referencedLibraries: opts?.referencedLibraries,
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

describe('round-4 oracle-verified false positives removed', () => {
	it('ignores inactive #If False Enum/Type members, DefInt, ElseIf, and missing-reference declarations', () => {
		const enumSrc = [
			'Option Explicit',
			'Enum Flags',
			'#If False Then',
			'    Foo = 1',
			'#End If',
			'    Bar = 2',
			'End Enum',
			'Public Sub Foo()',
			'End Sub',
		].join('\n');
		expect(errorCodes(enumSrc)).toEqual([]);

		const typeSrc = [
			'Option Explicit',
			'Type MyStruct',
			'#If Win64 Then',
			'    hWnd As LongPtr',
			'#Else',
			'    hWnd As Long',
			'#End If',
			'End Type',
			'Sub Demo()',
			'    Dim s As MyStruct',
			'    s.hWnd = 0',
			'End Sub',
		].join('\n');
		expect(errorCodes(typeSrc)).toEqual([]);

		const defSrc = [
			'#If False Then',
			'DefInt A-Z',
			'#End If',
			'Sub Demo()',
			'    i = 40000',
			'End Sub',
		].join('\n');
		expect(errorCodes(defSrc)).toEqual([]);

		const elseIfSrc = [
			'Option Explicit',
			'Sub Demo(ByVal flag As Boolean)',
			'    Dim n As Long',
			'    If flag Then',
			'#If False Then',
			'    ElseIf n Is Nothing Then',
			'#End If',
			'    End If',
			'End Sub',
		].join('\n');
		expect(errorCodes(elseIfSrc)).toEqual([]);

		const refSrc = [
			'#Const EARLY_BIND = False',
			'Option Explicit',
			'Sub Demo(ByVal rs As Object)',
			'#If EARLY_BIND Then',
			'    Dim d As Scripting.Dictionary',
			'    Dim wd As Word.Application',
			'#End If',
			'    Dim Dictionary As String',
			'    Name "a" As Dictionary',
			'    Debug.Print rs!Word.Value',
			'End Sub',
		].join('\n');
		expect(errorCodes(refSrc, { hostModel: EXCEL_OBJECT_MODEL, referencedLibraries: ['Excel'] })).toEqual([]);
	});

	it('handles UDT named ByRef args, nested single-line If guards, single-line If ReDim, and UBound dimension suffix', () => {
		const src = [
			'Option Explicit',
			'Type T',
			'    a As Long',
			'    o As Collection',
			'    dyn() As Long',
			'    arr(1 To 5) As Long',
			'End Type',
			'Private Sub Init(ByRef target As Collection, ByRef num As Long)',
			'    Set target = New Collection',
			'    num = 5',
			'End Sub',
			'Sub Demo(ByVal ok As Boolean)',
			'    Dim t As T, t2 As T, x As Double, n As Long',
			'    Init target:=t.o, num:=t.a',
			'    t.o.Add 1',
			'    x = 1 / t.a',
			'    If ok Then If Not t2.o Is Nothing Then t2.o.Add 1',
			'    If ok Then ReDim t.dyn(1 To 5)',
			'    n = UBound(t.arr, 1&)',
			'End Sub',
		].join('\n');
		expect(errorCodes(src)).toEqual([]);
	});

	it('handles indexed module variables, bang-accessed module properties, and line-continued RaiseEvent', () => {
		expect(projectErrorCodes([
			{ moduleName: 'MyClass', type: 'class', source: 'Option Explicit\nPublic Sub DoWork()\nEnd Sub\n' },
			{ moduleName: 'ModHelper', type: 'standard', source: 'Option Explicit\nPublic Items(1 To 5) As MyClass\nPublic Property Get ActiveForm() As Object\n    Set ActiveForm = Nothing\nEnd Property\n' },
			{ moduleName: 'Module1', type: 'standard', source: 'Option Explicit\nSub Demo()\n    ModHelper.Items(1).DoWork\n    ActiveForm!txtName.SetFocus\nEnd Sub\n' },
		])).toEqual([]);

		const raiseSrc = [
			'Option Explicit',
			'Public Event Changed(ByVal a As Long, ByVal b As Long)',
			'Public Sub Fire()',
			'    RaiseEvent Changed _',
			'        (1, 2)',
			'End Sub',
		].join('\n');
		expect(errorCodes(raiseSrc, { moduleKind: 'class' })).toEqual([]);
	});

	it('allows Declare params named Lib/Alias, named args matching failing Declares, Print member/Else, LongLong param suffix, mutually exclusive Type, bang Me, and Debug.Print obj.Then;', () => {
		const src = [
			'Option Explicit',
			'Private Declare PtrSafe Sub Foo Lib "kernel32" (ByVal Lib As Long, ByVal Alias As String)',
			'Private Declare PtrSafe Sub Bad Lib "" ()',
			'#If CUSTOM_FLAG Then',
			'    Type Pair',
			'        a As Long',
			'    End Type',
			'#Else',
			'    Type Pair',
			'        b As String',
			'    End Type',
			'#End If',
			'Private Sub Other(ByVal Bad As Long)',
			'End Sub',
			'Private Sub TakeLL(x^)',
			'End Sub',
			'Sub Demo(ByVal x As Boolean, ByVal obj As Object, ByVal rs As Object)',
			'    Other Bad:=1',
			'    If obj.Print Then Exit Sub',
			'    If x Then Debug.Print "a" Else Seek #1, 1',
			'    If x Then Debug.Print "a" Else Write #1, "b"',
			'    Debug.Print obj.Then; "x"',
			'    Debug.Print rs!Me',
			'End Sub',
		].join('\n');
		expect(errorCodes(src)).toEqual([]);
	});
});

describe('round-4 oracle-verified VBE compile errors now caught', () => {
	it('catches With Me and If Me Is Nothing in standard modules across Excel, Word, PowerPoint, Access, and VB6', () => {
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
			'    With Me',
			'    End With',
			'    If Me Is Nothing Then',
			'    End If',
			'End Sub',
		].join('\n');
		for (const [label, model] of hosts) {
			const codes = errorCodes(src, { hostModel: model });
			expect(codes.filter((c) => c === 'me-outside-object-module').length, label).toBe(2);
		}
	});
});
