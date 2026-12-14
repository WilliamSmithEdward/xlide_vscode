import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { getAccessObjectModel } from '../../../src/analyzer/host/accessObjectModel';

function codes(source: string, opts: Parameters<typeof analyzeModule>[1] = {}): string[] {
	return analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard', ...opts }).map((d) => d.code);
}

describe('VBE oracle hunt (round 7) analyzer correctness regressions', () => {
	it('widens Long op Single to Double instead of Single (no false overflow)', () => {
		const source = [
			'Option Explicit',
			'Const BIG = 2& * 3E+38!',
			'Sub Main()',
			'    Dim x As Double',
			'    x = 2& * 3E+38!',
			'End Sub',
		].join('\n');
		const found = codes(source);
		expect(found).not.toContain('const-overflow');
		expect(found).not.toContain('arithmetic-overflow');
	});

	it('respects tighter-binding operators after zero/fractional divisor atoms', () => {
		const source = [
			'Option Explicit',
			'Sub Main()',
			'    Dim a As Double, b As Long, c As Long, d As Double',
			'    a = 10 / 0 ^ 0',
			'    b = 10 \\ 0.4 * 10',
			'    c = 10 Mod 0.4 * 10',
			'    d = 10 / (1 - 1) ^ 0',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('division-by-zero');
	});

	it('reports overflow on CByte of a negative Date serial instead of wrapping modulo 256', () => {
		const source = [
			'Option Explicit',
			'Sub Main()',
			'    Dim b As Byte',
			'    b = CByte(#12/29/1899#)',
			'End Sub',
		].join('\n');
		expect(codes(source)).toContain('arithmetic-overflow');
	});

	it('parses hex literals with leading zeros <= &HFFFF as signed 16-bit Integer', () => {
		const source = [
			'Option Explicit',
			'Sub Main()',
			'    Dim i As Integer',
			'    i = &H0FFFF',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('arithmetic-overflow');
	});

	it('rejects non-Optional default values, ByVal ParamArray, and bounded array parameters', () => {
		expect(codes('Option Explicit\nPublic Sub S1(ByVal x As Long = 1)\nEnd Sub')).toContain('parameter-default-type-mismatch');
		expect(codes('Option Explicit\nPublic Sub S2(ByVal ParamArray args() As Variant)\nEnd Sub')).toContain('array-parameter-form');
		expect(codes('Option Explicit\nPublic Sub S3(a(1 To 5) As Long)\nEnd Sub')).toContain('array-parameter-form');
	});

	it('rejects Property Let/Set index mismatches without Property Get and array final Property Set parameter', () => {
		const mismatch = [
			'Option Explicit',
			'Public Property Let Pair(ByVal i As Long, ByVal v As Variant)',
			'End Property',
			'Public Property Set Pair(ByVal v As Object)',
			'End Property',
		].join('\n');
		expect(codes(mismatch)).toContain('property-accessor-signature-mismatch');

		const arraySet = [
			'Option Explicit',
			'Public Property Set ArrSet(v() As Object)',
			'End Property',
		].join('\n');
		expect(codes(arraySet)).toContain('property-set-scalar-value');
	});

	it('validates Declare parameters for ByVal arrays, required-after-Optional, and duplicate names', () => {
		expect(codes('Option Explicit\nPublic Declare PtrSafe Sub Api1 Lib "kernel32" (ByVal a() As Long)')).toContain('array-parameter-form');
		expect(codes('Option Explicit\nPublic Declare PtrSafe Sub Api2 Lib "kernel32" (Optional ByVal x As Long = 0, ByVal y As Long)')).toContain('required-param-after-optional');
		expect(codes('Option Explicit\nPublic Declare PtrSafe Sub Api3 Lib "kernel32" (ByVal x As Long, ByVal x As Long)')).toContain('duplicate-declaration');
	});

	it('checks named argument target for AddressOf in 64-bit VBA instead of positional slot', () => {
		const okSource = [
			'Option Explicit',
			'Public Sub Cb()',
			'End Sub',
			'Public Sub Take2(ByVal a As Long, ByVal b As LongPtr)',
			'End Sub',
			'Public Sub Test()',
			'    Take2 b:=AddressOf Cb, a:=1',
			'End Sub',
		].join('\n');
		expect(codes(okSource)).not.toContain('addressof-misuse');

		const badSource = [
			'Option Explicit',
			'Public Sub Cb()',
			'End Sub',
			'Public Sub Take2(ByVal a As Long, ByVal b As LongPtr)',
			'End Sub',
			'Public Sub Test()',
			'    Take2 b:=1, a:=AddressOf Cb',
			'End Sub',
		].join('\n');
		expect(codes(badSource)).toContain('addressof-misuse');
	});

	it('rejects For Each over scalar Enum or UDT variables', () => {
		const enumSrc = [
			'Option Explicit',
			'Enum Color',
			'    Red = 1',
			'End Enum',
			'Sub Test()',
			'    Dim v As Variant, c As Color',
			'    For Each v In c',
			'    Next v',
			'End Sub',
		].join('\n');
		expect(codes(enumSrc)).toContain('for-each-source-type');

		const udtSrc = [
			'Option Explicit',
			'Type Pair',
			'    A As Long',
			'End Type',
			'Sub Test()',
			'    Dim v As Variant, p As Pair',
			'    For Each v In p',
			'    Next v',
			'End Sub',
		].join('\n');
		expect(codes(udtSrc)).toContain('for-each-source-type');
	});

	it('accepts Open statements whose path is a contextual mode keyword or member', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim Output As String',
			'    Output = "C:\\temp\\test.dat"',
			'    Open Output As #1',
			'    Close #1',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('open-missing-for-mode');
	});

	it('does not report false unboundedRecursion when a local array shadows a Sub', () => {
		const source = [
			'Option Explicit',
			'Sub Foo()',
			'    Dim Bar(1 To 3) As Long',
			'    Dim x As Long',
			'    x = Bar(1)',
			'End Sub',
			'Sub Bar()',
			'    Foo',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('unbounded-recursion');
	});

	it('does not treat Close <expr> as bare Close or Close #n + 1 as Close #n', () => {
		const exprClose = [
			'Option Explicit',
			'Sub Test()',
			'    Open "C:\\temp\\a.txt" For Output As #1',
			'    Open "C:\\temp\\b.txt" For Output As #2',
			'    Close 1 + 1',
			'    Print #1, "still open"',
			'    Close #1',
			'End Sub',
		].join('\n');
		expect(codes(exprClose)).not.toContain('file-used-after-close');

		const hashExprClose = [
			'Option Explicit',
			'Sub Test()',
			'    Dim n As Integer',
			'    n = 1',
			'    Open "C:\\temp\\a.txt" For Output As #n',
			'    Open "C:\\temp\\b.txt" For Output As #2',
			'    Close #n + 1',
			'    Print #n, "still open"',
			'    Close #n',
			'End Sub',
		].join('\n');
		expect(codes(hashExprClose)).not.toContain('file-used-after-close');
	});

	it('types Access CodeContextObject as Object so Set f = CodeContextObject compiles without mismatch', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim f As Form',
			'    Set f = CodeContextObject',
			'End Sub',
		].join('\n');
		expect(codes(source, { hostModel: getAccessObjectModel() })).not.toContain('assignment-object-type-mismatch');
	});
});
