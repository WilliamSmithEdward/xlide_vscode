// Diagnostics tests: oracle-verified analyzer correctness hunt (false positives
// on valid VBA and false negatives on VBE compile errors, each measured in
// Excel 16.0 build 20625.20174 via syntax_corpus/oracle/run_vbe_oracle.mjs).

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

describe('oracle-verified false positives removed', () => {
	it('allows zero-arg Property Get with empty () while keeping indexed Long() rejected', () => {
		const cls = [
			'Option Explicit',
			'Public Property Get Name() As String',
			'    Name = "ok"',
			'End Property',
			'Public Property Get Values() As Long()',
			'    Dim a(1 To 2) As Long',
			'    Values = a',
			'End Property',
		].join('\n');
		expect(projectErrorCodes([
			{ moduleName: 'Class1', type: 'class', source: cls },
			{ moduleName: 'Module1', type: 'standard', source: 'Option Explicit\nSub Main()\n    Dim c As New Class1, s As String\n    s = c.Name()\nEnd Sub\n' },
		])).toEqual([]);
		expect(projectErrorCodes([
			{ moduleName: 'Class1', type: 'class', source: cls },
			{ moduleName: 'Module1', type: 'standard', source: 'Option Explicit\nSub Main()\n    Dim c As New Class1, x As Long\n    x = c.Values(1)\nEnd Sub\n' },
		])).toContain('argument-count');
	});

	it('allows UDT field assignment inside single-line If whose condition contains =', () => {
		const source = [
			'Option Explicit',
			'Type Inner',
			'    v As Long',
			'End Type',
			'Type Outer',
			'    a As Inner',
			'    b As Inner',
			'End Type',
			'Sub Main()',
			'    Dim o As Outer, x As Long',
			'    x = 1',
			'    If x = 1 Then o.a = o.b',
			'End Sub',
		].join('\n');
		expect(errorCodes(source)).toEqual([]);
	});

	it('allows line continuation before procedure name and Property Get/Let via DefType or qualified enum', () => {
		const cont = [
			'Option Explicit',
			'Public Sub _',
			'    Bar()',
			'End Sub',
		].join('\n');
		expect(errorCodes(cont)).toEqual([]);

		const prop = [
			'Option Explicit',
			'DefLng A-Z',
			'Public Property Get Size() As Long',
			'    Size = 1',
			'End Property',
			'Public Property Let Size(ByVal v)',
			'End Property',
			'Public Property Get Align() As Excel.XlHAlign',
			'    Align = xlHAlignLeft',
			'End Property',
			'Public Property Let Align(ByVal v As XlHAlign)',
			'End Property',
		].join('\n');
		expect(errorCodes(prop)).toEqual([]);
	});

	it('scopes qualified type variable-shadow check to module and enclosing procedure', () => {
		const source = [
			'Option Explicit',
			'Sub A()',
			'    Dim ADODB As Object',
			'End Sub',
			'Sub B()',
			'    Dim cn As ADODB.Connection',
			'End Sub',
		].join('\n');
		expect(errorCodes(source)).toEqual([]);
	});

	it('allows mutually exclusive #If/#Else DefType statements and suffixed ReDim under Option Explicit', () => {
		const deftype = [
			'#If CUSTOM_FLAG Then',
			'    DefLng A-Z',
			'#Else',
			'    DefStr A-Z',
			'#End If',
		].join('\n');
		expect(errorCodes(deftype)).toEqual([]);

		const redim = [
			'Option Explicit',
			'Sub Main()',
			'    ReDim s$(1 To 3)',
			'    s(1) = "a"',
			'End Sub',
		].join('\n');
		expect(errorCodes(redim)).toEqual([]);
	});

	it('allows Like after parameterless functions, member names matching locals, and bang-accessed members', () => {
		const likeSrc = [
			'Option Explicit',
			'Private Function GetText() As String',
			'    GetText = "abc"',
			'End Function',
			'Sub Main()',
			'    Dim ok As Boolean',
			'    ok = GetText Like "a*"',
			'    If CurDir Like "*" Then',
			'    End If',
			'End Sub',
		].join('\n');
		expect(errorCodes(likeSrc)).toEqual([]);

		const memberSrc = [
			'Option Explicit',
			'Sub Main(ByVal obj As Object, ByVal dict As Object)',
			'    Dim Value As Long',
			'    obj.Value = "abc"',
			'    If obj.Value = "abc" Then',
			'    End If',
			'    Dim Text As String',
			'    Text = "abc"',
			'    Dim x As Variant',
			'    x = obj.Text - 1',
			'    x = dict!Union(1)',
			'End Sub',
		].join('\n');
		expect(errorCodes(memberSrc)).toEqual([]);
	});

	it('allows keyword member names in If conditions, Option Base 0 ReDim Preserve, Erase forms, spaced/suffixed labels, and guarded ElseIf', () => {
		const ifKw = [
			'Option Explicit',
			'Sub Test(ByVal d As Object)',
			'    If d.Then > 0 Then',
			'        Debug.Print 1',
			'    End If',
			'    If d.Else Then',
			'        Debug.Print 2',
			'    End If',
			'End Sub',
		].join('\n');
		expect(errorCodes(ifKw)).toEqual([]);

		const redimPreserve = [
			'Option Explicit',
			'Sub Main()',
			'    Dim a() As Long',
			'    ReDim a(0 To 2, 1 To 3)',
			'    ReDim Preserve a(2, 1 To 5)',
			'End Sub',
		].join('\n');
		expect(errorCodes(redimPreserve)).toEqual([]);

		const eraseSrc = [
			'Option Explicit',
			'Type Box',
			'    Items() As Long',
			'End Type',
			'Sub Main()',
			'    Dim b(1 To 5) As Box',
			'    Dim a&()',
			'    ReDim a&(1 To 3)',
			'    Erase a&',
			'    Erase b(1 + 1).Items',
			'    With b(1)',
			'        Erase .Items',
			'    End With',
			'End Sub',
		].join('\n');
		expect(errorCodes(eraseSrc)).toEqual([]);

		const labelsSrc = [
			'Option Explicit',
			'Sub Main()',
			'    On Error GoTo Handler',
			'    Exit Sub',
			'Handler :',
			'    Debug.Print 1',
			'End Sub',
		].join('\n');
		const { diagnostics } = analyzeVbaModuleSource({ source: labelsSrc, moduleName: 'Module1', moduleKind: 'standard' });
		expect(diagnostics.map((d) => d.code)).not.toContain('unreachable-code');

		const elseIfSrc = [
			'Option Explicit',
			'Sub Main()',
			'    Dim c As Collection',
			'    If c Is Nothing Then',
			'        Debug.Print "empty"',
			'    ElseIf c.Count > 0 Then',
			'        Debug.Print c.Count',
			'    End If',
			'End Sub',
		].join('\n');
		expect(errorCodes(elseIfSrc)).toEqual([]);
	});
});

describe('oracle-verified VBE compile errors now caught', () => {
	it('catches positional + named duplicate arguments and parameter shadowing Function/Property Get name', () => {
		expect(errorCodes([
			'Option Explicit',
			'Private Sub OneOpt(ByVal a As Long, Optional ByVal b As Long)',
			'End Sub',
			'Sub Main()',
			'    OneOpt 1, a:=2',
			'End Sub',
		].join('\n'))).toContain('argument-count');

		expect(errorCodes([
			'Option Explicit',
			'Private Function Foo(ByVal Foo As Long) As Long',
			'End Function',
		].join('\n'))).toContain('duplicate-declaration');
	});

	it('catches Implements procedure-kind mismatch and Set targeting Enum, UDT, or DefLng variables', () => {
		expect(projectErrorCodes([
			{ moduleName: 'IFoo', type: 'class', source: 'Option Explicit\nPublic Sub DoWork(ByVal x As Long)\nEnd Sub\n' },
			{ moduleName: 'CFoo', type: 'class', source: 'Option Explicit\nImplements IFoo\nPrivate Function IFoo_DoWork(ByVal x As Long) As Long\nEnd Function\n' },
		], 'CFoo')).toContain('implements-member-signature');

		expect(errorCodes('Option Explicit\nEnum Color\n    Red = 1\nEnd Enum\nSub Main()\n    Dim c As Color\n    Set c = New Collection\nEnd Sub\n')).toContain('set-requires-object');
		expect(errorCodes('Option Explicit\nType Point\n    X As Long\nEnd Type\nSub Main()\n    Dim p As Point\n    Set p = New Collection\nEnd Sub\n')).toContain('set-requires-object');
		expect(errorCodes('Option Explicit\nDefLng A-Z\nSub Main()\n    Dim n\n    Set n = New Collection\nEnd Sub\n')).toContain('set-requires-object');
	});

	it('catches single-line If invalid Exit / unqualified dot, block-header syntax/property/UDT/ParamArray errors, and Mid$((s))', () => {
		expect(errorCodes('Option Explicit\nSub Main()\n    If True Then Exit Function\nEnd Sub\n')).toContain('exit-wrong-proc');
		expect(errorCodes('Option Explicit\nSub Main()\n    If True Then Exit For\nEnd Sub\n')).toContain('exit-outside-block');
		expect(errorCodes('Option Explicit\nSub Main()\n    If True Then .Add 1\nEnd Sub\n')).toContain('member-access-outside-with');
		expect(errorCodes('Option Explicit\nSub Main()\n    Dim s As String\n    Mid$((s), 1, 1) = "x"\nEnd Sub\n')).toContain('malformed-statement');
		expect(errorCodes('Option Explicit\nSub Main()\n    If () Then\n    End If\nEnd Sub\n')).toContain('malformed-statement');
		expect(errorCodes('Option Explicit\nSub Main(ByVal o As Object)\n    If TypeOf (o) Is Collection Then\n    End If\nEnd Sub\n')).toContain('invalid-expression-syntax');
		expect(errorCodes('Option Explicit\nSub Main()\n    With New Collection()\n    End With\nEnd Sub\n')).toContain('invalid-expression-syntax');
		expect(errorCodes('Option Explicit\nType Box\n    n As Long\nEnd Type\nSub Main()\n    Dim b As Box\n    If b.n.Foo = 1 Then\n    End If\nEnd Sub\n')).toContain('scalar-member-access');
		expect(errorCodes('Option Explicit\nPrivate Function G(ByRef v As Variant) As Boolean\n    G = True\nEnd Function\nPrivate Sub F(ParamArray p() As Variant)\n    If G(p) Then\n    End If\nEnd Sub\n')).toContain('invalid-paramarray-use');
		expect(errorCodes('Option Explicit\nPrivate Sub F(ParamArray p() As Variant)\n    Dim a() As Long\n    ReDim a(1), p(3)\nEnd Sub\n')).toContain('invalid-paramarray-use');
		expect(projectErrorCodes([
			{ moduleName: 'Class1', type: 'class', source: 'Option Explicit\nPublic Property Let WriteOnly(ByVal v As Long)\nEnd Property\n' },
			{ moduleName: 'Module1', type: 'standard', source: 'Option Explicit\nSub Main()\n    Dim c As New Class1\n    If c.WriteOnly = 1 Then\n    End If\nEnd Sub\n' },
		])).toContain('invalid-property-use');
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
			'Private Sub OneOpt(ByVal a As Long, Optional ByVal b As Long)',
			'End Sub',
			'Sub Main()',
			'    OneOpt 1, a:=2',
			'    If True Then Exit Function',
			'End Sub',
		].join('\n');
		for (const [label, model] of hosts) {
			const codes = errorCodes(src, model);
			expect(codes, label).toContain('argument-count');
			expect(codes, label).toContain('exit-wrong-proc');
		}
	});
});
