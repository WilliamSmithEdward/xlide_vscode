import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { getAccessObjectModel } from '../../../src/analyzer/host/accessObjectModel';
import { getWordObjectModel } from '../../../src/analyzer/host/wordObjectModel';
import { ProjectIndex } from '../../../src/analyzer/symbols/projectIndex';

function codes(source: string, opts: Parameters<typeof analyzeModule>[1] = {}): string[] {
	return analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard', ...opts }).map((d) => d.code);
}

describe('VBE oracle hunt (round 12) analyzer correctness regressions', () => {
	it('allows colon-separated parameterless procedure headers like Sub Bar: End Sub', () => {
		const source = 'Option Explicit\nSub Bar: End Sub\n';
		expect(codes(source)).not.toContain('invalid-procedure-header');
	});

	it('skips inactive #If False Enum members when computing auto-incremented Enum constants', () => {
		const source = [
			'Option Explicit',
			'Enum E',
			'    First = 1',
			'#If False Then',
			'    Dead = 100000',
			'#End If',
			'    Second',
			'End Enum',
			'Sub Test()',
			'    Dim s As String * Second',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('fixed-length-string-size');
	});

	it('coerces As Boolean Const declarations to -1/0 during integer constant folding', () => {
		const source = [
			'Option Explicit',
			'Const B As Boolean = 1',
			'Const N = -B',
			'Sub Test()',
			'    Dim s As String * N',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('fixed-length-string-size');
	});

	it('parses O-less octal literals (&0, &10) in conditional compilation and integer constants', () => {
		const source = [
			'Option Explicit',
			'Const N = &10',
			'Sub Test()',
			'    Dim s As String * N',
			'#If &0 Then',
			'    Dim bad As String * -1',
			'#End If',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('fixed-length-string-size');
	});

	it('allows Enum/local Const shadowing Timer/Rnd and allows CStr/CLngPtr in Optional defaults', () => {
		const source = [
			'Option Explicit',
			'Enum Timing',
			'    Timer = 10',
			'End Enum',
			'Const K1 As Long = Timer',
			'Sub Test(Optional ByVal s As String = CStr(1), Optional ByVal p As LongPtr = CLngPtr(0))',
			'    Const Rnd As Long = 5',
			'    Const K2 As Long = Rnd',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('const-value-not-constant');
		expect(codes(source)).not.toContain('parameter-default-not-constant');
	});

	it('flags Enum member constant expressions that overflow Long (2147483647 + 1)', () => {
		const source = [
			'Option Explicit',
			'Enum E2',
			'    C = 2147483647 + 1',
			'End Enum',
		].join('\n');
		expect(codes(source)).toContain('const-overflow');
	});

	it('flags ParamArray typed with a type-declaration suffix or module DefType', () => {
		expect(codes('Option Explicit\nSub Foo(ParamArray x%())\nEnd Sub\n')).toContain('paramarray-non-variant');
		expect(codes('Option Explicit\nDefLng A-Z\nSub Bar(ParamArray x())\nEnd Sub\n')).toContain('paramarray-non-variant');
	});

	it('does not flag Erase/ReDim inside With a(1) when a() is an array of Collection/Object/Variant', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim a() As Collection',
			'    ReDim a(1 To 2)',
			'    Set a(1) = New Collection',
			'    a(1).Add 42',
			'    With a(1)',
			'        Erase a',
			'        Debug.Print .Item(1)',
			'    End With',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('array-temporarily-locked');
	});

	it('does not mis-parse chained left-associative ^ (10 ^ 0 ^ -1) as 0 ^ -1', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim d As Double',
			'    d = 10 ^ 0 ^ -1',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('runtime-argument-value');
	});

	it('does not flag Select Case v on CVErr when the first Case matches CVErr before literal Cases', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim v As Variant',
			'    v = CVErr(2042)',
			'    Select Case v',
			'        Case CVErr(2042)',
			'            Debug.Print 1',
			'        Case 1',
			'            Debug.Print 2',
			'    End Select',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('variant-value-misuse');
	});

	it('detects Null propagation through unary + (+Null) and Like ("a" Like Null)', () => {
		expect(codes('Option Explicit\nSub Test()\n    Dim n As Long\n    n = +Null\nEnd Sub\n')).toContain('assignment-type-mismatch');
		expect(codes('Option Explicit\nSub Test()\n    Dim b As Boolean\n    b = ("a" Like Null)\nEnd Sub\n')).toContain('assignment-type-mismatch');
	});

	it('forwards Option Compare Text into likeReachesBadList so "x" Like "[Z-a]" reports Error 93', () => {
		const source = [
			'Option Explicit',
			'Option Compare Text',
			'Sub Test()',
			'    Dim b As Boolean',
			'    b = ("x" Like "[Z-a]")',
			'End Sub',
		].join('\n');
		expect(codes(source)).toContain('runtime-argument-value');
	});

	it('accepts library-qualified equivalent types in Implements signatures (VBA.Collection vs Collection)', () => {
		const ifaceSource = 'Option Explicit\nPublic Function Items(ByVal c As VBA.Collection) As VBA.Collection\nEnd Function\n';
		const implSource = 'Option Explicit\nImplements IFoo\nPrivate Function IFoo_Items(ByVal c As Collection) As Collection\nEnd Function\n';
		const index = new ProjectIndex();
		index.setModule({ moduleName: 'IFoo', moduleKind: 'class', source: ifaceSource });
		index.setModule({ moduleName: 'CFoo', moduleKind: 'class', source: implSource });
		const diags = analyzeModule(implSource, {
			moduleName: 'CFoo',
			moduleKind: 'class',
			projectClassMembers: index.projectClassMembers(),
		});
		expect(diags.map((d) => d.code)).not.toContain('implements-signature-mismatch');
	});

	it('checks missing required arguments on parameterized Word/Access properties returning Variant/String', () => {
		expect(
			codes('Option Explicit\nSub Test()\n    Dim v As Variant\n    v = ActiveDocument.Range.Information\nEnd Sub\n', {
				hostModel: getWordObjectModel(),
			}),
		).toContain('argument-count');
		expect(
			codes('Option Explicit\nSub Test()\n    Dim s As String\n    s = Application.Options.DefaultFilePath\nEnd Sub\n', {
				hostModel: getWordObjectModel(),
			}),
		).toContain('argument-count');
		expect(
			codes('Option Explicit\nSub Test()\n    Dim s As String\n    s = Modules(0).Lines\nEnd Sub\n', {
				hostModel: getAccessObjectModel(),
			}),
		).toContain('argument-count');
	});

	it('does not treat a Variant initialized by a single-line If condition as Empty in its Then branch', () => {
		const source = [
			'Option Explicit',
			'Sub TakeObj(ByVal o As Collection)',
			'End Sub',
			'Function TryInit(ByRef outVal As Variant) As Boolean',
			'    Set outVal = New Collection',
			'    TryInit = True',
			'End Function',
			'Sub Test()',
			'    Dim v As Variant',
			'    If TryInit(v) Then TakeObj v',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('argument-type-mismatch');
	});

	it('respects If Not m Is Nothing guards on untouched module-level object variables and local shadowing of Nothing functions', () => {
		const guardedSrc = [
			'Option Explicit',
			'Private m_col As Collection',
			'Public Sub SafeCheck()',
			'    If Not m_col Is Nothing Then',
			'        Debug.Print m_col.Count',
			'    End If',
			'End Sub',
		].join('\n');
		expect(codes(guardedSrc)).not.toContain('object-variable-not-set');

		const shadowSrc = [
			'Option Explicit',
			'Function Item() As Collection',
			'End Function',
			'Public Sub Caller()',
			'    Dim Item As New Collection',
			'    Debug.Print Item.Count',
			'End Sub',
		].join('\n');
		expect(codes(shadowSrc)).not.toContain('object-variable-not-set');
	});
});
