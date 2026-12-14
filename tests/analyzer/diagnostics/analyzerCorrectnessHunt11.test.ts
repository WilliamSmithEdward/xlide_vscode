import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { getAccessObjectModel } from '../../../src/analyzer/host/accessObjectModel';
import { getPowerPointObjectModel } from '../../../src/analyzer/host/powerpointObjectModel';
import { getWordObjectModel } from '../../../src/analyzer/host/wordObjectModel';

function codes(source: string, opts: Parameters<typeof analyzeModule>[1] = {}): string[] {
	return analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard', ...opts }).map((d) => d.code);
}

describe('VBE oracle hunt (round 11) analyzer correctness regressions', () => {
	it('collects line numbers on block openers, block closers, and local declarations', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim i As Long',
			'    GoTo 10',
			'10  For i = 1 To 3',
			'        If i = 2 Then GoTo 20',
			'20  Next i',
			'    GoTo 30',
			'30  Dim x As Long',
			'    x = 1',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('undefined-label');
	});

	it('flags Property Set final value parameters with type suffix, Enum, or UDT types', () => {
		const suffixSrc = [
			'Option Explicit',
			'Property Set P1(ByVal v&)',
			'End Property',
		].join('\n');
		expect(codes(suffixSrc)).toContain('property-set-scalar-value');

		const enumSrc = [
			'Option Explicit',
			'Enum MyEnum',
			'    eA = 1',
			'End Enum',
			'Property Set P2(ByVal v As MyEnum)',
			'End Property',
		].join('\n');
		expect(codes(enumSrc)).toContain('property-set-scalar-value');

		const udtSrc = [
			'Option Explicit',
			'Type MyRec',
			'    x As Long',
			'End Type',
			'Property Set P3(ByRef v As MyRec)',
			'End Property',
		].join('\n');
		expect(codes(udtSrc)).toContain('property-set-scalar-value');
	});

	it('flags Declare parameters combining a type-declaration character with an As clause', () => {
		const source = [
			'Option Explicit',
			'Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms& As Long)',
			'Sub Test()',
			'End Sub',
		].join('\n');
		expect(codes(source)).toContain('type-declaration-character-as-clause');
	});

	it('evaluates bitwise And and Not on numeric operands in conditionValue without inverting branches', () => {
		const source = [
			'Option Explicit',
			'Sub TestBitwiseConditions()',
			'    Dim flags As Long',
			'    Dim c As Collection',
			'    flags = 2',
			'    If flags And 1 Then',
			'    Else',
			'        Set c = New Collection',
			'    End If',
			'    Debug.Print c.Count',
			'    Dim c2 As Collection',
			'    flags = 1',
			'    If Not flags Then',
			'        Set c2 = New Collection',
			'    End If',
			'    Debug.Print c2.Count',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('object-variable-not-set');
	});

	it('respects & precedence over comparison operators in expressions', () => {
		const source = [
			'Option Explicit',
			'Sub TestConcatComparison()',
			'    Dim n As Long',
			'    n = 1',
			'    If "a" & n = "a1" Then Debug.Print "ok"',
			'    If "a1" = n & "a" Then Debug.Print "ok"',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('string-arithmetic-coercion');
	});

	it('allows String + String concatenation assigned into numeric variables', () => {
		const source = [
			'Option Explicit',
			'Sub TestStringPlusIntoNumeric()',
			'    Dim n As Long',
			'    Dim d As Double',
			'    n = "-" + "5"',
			'    n = "&H" + "10"',
			'    d = "1" + "." + "5"',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('string-arithmetic-coercion');
	});

	it('allows CByte on Variant locals holding CVErr(0..255) and hex CVErr(&H10)', () => {
		const source = [
			'Option Explicit',
			'Sub TestCByteSmallCvErr()',
			'    Dim v As Variant',
			'    Dim b As Byte',
			'    v = CVErr(10)',
			'    b = CByte(v)',
			'    b = CByte(CVErr(&H10))',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('variant-value-misuse');
	});

	it('does not falsely flag Empty after For Each or in a loop when reassigned before use', () => {
		const source = [
			'Option Explicit',
			'Sub TestEmptyAfterEachAndLoop()',
			'    Dim c As New Collection',
			'    Dim v As Variant',
			'    For Each v In c',
			'    Next v',
			'    If True Then',
			'        Set v = New Collection',
			'        If v Is Nothing Then Exit Sub',
			'    End If',
			'    Dim v2 As Variant',
			'    Dim i As Long',
			'    For i = 1 To 2',
			'        If i = 2 Then',
			'            If v2 Is Nothing Then Exit Sub',
			'        End If',
			'        Set v2 = New Collection',
			'    Next i',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('variant-value-misuse');
	});

	it('rejects unary-signed scalar literals in Set assignments to Variant targets', () => {
		const source = [
			'Option Explicit',
			'Sub TestSetNeg()',
			'    Dim v As Variant',
			'    Set v = -5',
			'End Sub',
		].join('\n');
		expect(codes(source)).toContain('set-requires-object');
	});

	it('does not round fractional NPV/IRR/MIRR rates in (-1.5, -0.5) to -1', () => {
		const source = [
			'Option Explicit',
			'Sub TestFinancialRates()',
			'    Dim cf(0 To 2) As Double',
			'    cf(0) = -100: cf(1) = 60: cf(2) = 60',
			'    Dim a As Double, b As Double, c As Double',
			'    a = NPV(-0.8, cf)',
			'    b = IRR(cf, -0.8)',
			'    c = MIRR(cf, -0.8, 0.1)',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('runtime-argument-value');
	});

	it('allows negative enum indices on Word.Styles and Word.Borders', () => {
		const source = [
			'Option Explicit',
			'Sub TestWordNegativeIndices()',
			'    Dim s As Style',
			'    Set s = ActiveDocument.Styles(-1)',
			'    Dim b As Border',
			'    Set b = ActiveDocument.Paragraphs(1).Borders(-1)',
			'End Sub',
		].join('\n');
		expect(codes(source, { hostModel: getWordObjectModel() })).not.toContain('host-argument-out-of-range');
	});

	it('does not flag file-number-zero on Close #arr(1, 0) or arithmetic file number expressions like #0 + 1', () => {
		const source = [
			'Option Explicit',
			'Sub TestFileNumberExpressions()',
			'    Dim arr(1 To 1, 0 To 0) As Integer',
			'    arr(1, 0) = FreeFile',
			'    Open "test.tmp" For Output As #arr(1, 0)',
			'    Close #arr(1, 0)',
			'    Open "test.tmp" For Output As #0 + 1',
			'    Print #0 + 1, "ok"',
			'    Close 0 + 1',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('file-number-zero');
	});

	it('validates CLngPtr arity and extra positional arguments before named arguments', () => {
		const clngPtrSrc = [
			'Option Explicit',
			'Sub TestCLngPtr()',
			'    Dim p As LongPtr',
			'    p = CLngPtr()',
			'End Sub',
		].join('\n');
		expect(codes(clngPtrSrc)).toContain('argument-count');

		const extraPosSrc = [
			'Option Explicit',
			'Sub Helper(Optional ByVal a As Long = 0, Optional ByVal b As Long = 0)',
			'End Sub',
			'Sub TestExtraPos()',
			'    Helper 1, , 3, b:=2',
			'End Sub',
		].join('\n');
		expect(codes(extraPosSrc)).toContain('argument-count');
	});

	it('flags Set to parameterless read-only scalar host properties across Word, PowerPoint, and Access', () => {
		const source = [
			'Option Explicit',
			'Sub TestSetReadOnly()',
			'    Set Application.Version = Nothing',
			'End Sub',
		].join('\n');
		expect(codes(source, { hostModel: getWordObjectModel() })).toContain('readonly-member-assignment');
		expect(codes(source, { hostModel: getPowerPointObjectModel() })).toContain('readonly-member-assignment');
		expect(codes(source, { hostModel: getAccessObjectModel() })).toContain('readonly-member-assignment');
	});
});
