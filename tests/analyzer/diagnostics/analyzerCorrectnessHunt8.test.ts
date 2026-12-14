import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { ProjectIndex } from '../../../src/analyzer/symbols/projectIndex';

function codes(source: string, opts: Parameters<typeof analyzeModule>[1] = {}): string[] {
	return analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard', ...opts }).map((d) => d.code);
}

describe('VBE oracle hunt (round 8) analyzer correctness regressions', () => {
	it('reports missing required arguments on InStr and InStrB despite leading Optional Start', () => {
		expect(codes('Option Explicit\nSub Main()\n    Dim n As Long\n    n = InStr()\nEnd Sub')).toContain('argument-count');
		expect(codes('Option Explicit\nSub Main()\n    Dim n As Long\n    n = InStr("abc")\nEnd Sub')).toContain('argument-count');
		expect(codes('Option Explicit\nSub Main()\n    Dim n As Long\n    n = InStrB("abc")\nEnd Sub')).toContain('argument-count');
	});

	it('handles module-qualified Const (allowed) and Variant (rejected) for ByRef parameters', () => {
		const constSrc = [
			'Option Explicit',
			'Public Const K As Integer = 5',
			'Private Sub TakeLong(ByRef x As Long)',
			'End Sub',
			'Public Sub Main()',
			'    TakeLong Module1.K',
			'End Sub',
		].join('\n');
		expect(codes(constSrc)).not.toContain('byref-argument-type-mismatch');

		const varSrc = [
			'Option Explicit',
			'Public V As Variant',
			'Private Sub TakeLong(ByRef x As Long)',
			'End Sub',
			'Public Sub Main()',
			'    TakeLong Module1.V',
			'End Sub',
		].join('\n');
		expect(codes(varSrc)).toContain('byref-argument-type-mismatch');
	});

	it('validates arity, bounds, and conversion checks on String, VBA.String, VBA.Chr$, ChrW$, and Hex$', () => {
		expect(codes('Option Explicit\nSub Main()\n    Dim s As String\n    s = String(5)\nEnd Sub')).toContain('argument-count');
		expect(codes('Option Explicit\nSub Main()\n    Dim s As String\n    s = VBA.String(5)\nEnd Sub')).toContain('argument-count');
		expect(codes('Option Explicit\nSub Main()\n    Dim s As String\n    s = VBA.Chr$()\nEnd Sub')).toContain('argument-count');
		expect(codes('Option Explicit\nSub Main()\n    Dim s As String\n    s = ChrW$(65536)\nEnd Sub')).toContain('runtime-argument-value');
		expect(codes('Option Explicit\nSub Main()\n    Dim s As String\n    s = Hex$("abc")\nEnd Sub')).toContain('runtime-conversion-value');
	});

	it('reports Null error on String$(5, Null) while allowing Variant String(5, Null)', () => {
		expect(codes('Option Explicit\nSub Main()\n    Dim s As String\n    s = String$(5, Null)\nEnd Sub')).toContain('argument-type-mismatch');
		expect(codes('Option Explicit\nSub Main()\n    Dim v As Variant\n    v = String(5, Null)\nEnd Sub')).not.toContain('argument-type-mismatch');
	});

	it('treats vbNullString as empty string in Asc, String, and Environ bounds checks', () => {
		expect(codes('Option Explicit\nSub Main()\n    Dim n As Long\n    n = Asc(vbNullString)\nEnd Sub')).toContain('runtime-argument-value');
		expect(codes('Option Explicit\nSub Main()\n    Dim s As String\n    s = String(3, vbNullString)\nEnd Sub')).toContain('runtime-argument-value');
		expect(codes('Option Explicit\nSub Main()\n    Dim s As String\n    s = Environ(vbNullString)\nEnd Sub')).toContain('runtime-argument-value');
	});

	it('does not flag CallByName VbLet on a read-only Property Get returning an object', () => {
		const index = new ProjectIndex();
		index.setModule({
			moduleName: 'Class1',
			moduleKind: 'class',
			source: [
				'Option Explicit',
				'Public Property Get Target() As Range',
				'    Set Target = Sheet1.Range("A1")',
				'End Property',
			].join('\n'),
		});
		const modSrc = [
			'Option Explicit',
			'Public Sub Main()',
			'    Dim c As New Class1',
			'    CallByName c, "Target", VbLet, 5',
			'End Sub',
		].join('\n');
		index.setModule({ moduleName: 'Module1', moduleKind: 'standard', source: modSrc });
		const found = codes(modSrc, {
			projectClassMembers: index.projectClassMembers(),
		});
		expect(found).not.toContain('runtime-member-not-found');
	});

	it('does not flag underscores inside continued comments or after Else Rem', () => {
		const continued = [
			'Option Explicit',
			'Sub Test()',
			"    ' comment continued _",
			'    not code _ still a comment',
			'End Sub',
		].join('\n');
		expect(codes(continued)).not.toContain('invalid-line-continuation');

		const elseRem = [
			'Option Explicit',
			'Sub Test()',
			'    Dim x As Long',
			'    If True Then x = 1 Else Rem a _ b',
			'End Sub',
		].join('\n');
		expect(codes(elseRem)).not.toContain('invalid-line-continuation');
	});

	it('does not flag bang access rs!ws(0) or rs!Item(0) as objectDefaultValue', () => {
		const index = new ProjectIndex();
		index.setModule({ moduleName: 'Class1', moduleKind: 'class', source: 'Option Explicit\nPublic X As Long\n' });
		const modSrc = [
			'Option Explicit',
			'Public Sub TestBang(ByVal rs As Object)',
			'    Dim ws As Worksheet',
			'    Dim Item As Class1',
			'    Dim v As Variant',
			'    v = rs!ws(0)',
			'    v = rs!Item(0)',
			'End Sub',
		].join('\n');
		index.setModule({ moduleName: 'Module1', moduleKind: 'standard', source: modSrc });
		const found = codes(modSrc, {
			projectClassMembers: index.projectClassMembers(),
		});
		expect(found).not.toContain('object-default-value');
	});

	it('rejects Public WithEvents in class modules and allows Const / LongLong->LongPtr in RaiseEvent', () => {
		expect(codes('Option Explicit\nPublic WithEvents App As Excel.Application', { moduleName: 'Class1', moduleKind: 'class' }))
			.toContain('withevents-declaration');

		const raiseOk = [
			'Option Explicit',
			'Public Event Done(n As Long)',
			'Public Event PtrEvent(p As LongPtr)',
			'Public Sub RunTest()',
			'    Const K As Integer = 1',
			'    Dim x As LongLong',
			'    RaiseEvent Done(K)',
			'    RaiseEvent PtrEvent(x)',
			'End Sub',
		].join('\n');
		expect(codes(raiseOk, { moduleName: 'Class1', moduleKind: 'class' })).not.toContain('byref-argument-type-mismatch');
	});

	it('validates event handlers when a project Event name contains an underscore', () => {
		const index = new ProjectIndex();
		index.setModule({ moduleName: 'Emitter', moduleKind: 'class', source: 'Option Explicit\nPublic Event Before_Save(ByVal x As Long)\n' });
		const listenerSrc = [
			'Option Explicit',
			'Private WithEvents src As Emitter',
			'Private Sub src_Before_Save(ByVal x As String)',
			'    Dim y As String',
			'    y = x',
			'End Sub',
		].join('\n');
		index.setModule({ moduleName: 'Listener', moduleKind: 'class', source: listenerSrc });
		const found = codes(listenerSrc, {
			moduleName: 'Listener',
			moduleKind: 'class',
			projectClassMembers: index.projectClassMembers(),
		});
		expect(found).toContain('event-handler-signature');
	});

	it('rejects Set v = scalarVar on Variant and Set e = Nothing on host/VBA enums', () => {
		expect(codes('Option Explicit\nSub Test()\n    Dim v As Variant, n As Long\n    Set v = n\nEnd Sub')).toContain('set-requires-object');
		expect(codes('Option Explicit\nSub Test()\n    Dim c As XlCalculation\n    Set c = Nothing\nEnd Sub')).toContain('set-requires-object');
		expect(codes('Option Explicit\nSub Test()\n    Dim r As VbMsgBoxResult\n    Set r = Nothing\nEnd Sub')).toContain('set-requires-object');
	});

	it('uses Variant ordering for #Const numeric vs string comparisons in #If', () => {
		const source = [
			'Option Explicit',
			'#Const N = 1',
			'#Const S = "1"',
			'Sub Test()',
			'#If N = S Then',
			'    Dim a As Long',
			'    a = 1 / 0',
			'#Else',
			'    Dim b As Long',
			'    b = 1',
			'#End If',
			'End Sub',
		].join('\n');
		// N = S is False (Variant numeric < Variant string), so the #If arm is inactive.
		expect(codes(source)).not.toContain('division-by-zero');
	});
});
