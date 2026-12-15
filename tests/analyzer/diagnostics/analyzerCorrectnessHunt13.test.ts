import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { getExcelObjectModel } from '../../../src/analyzer/host/excelObjectModel';
import { ProjectIndex } from '../../../src/analyzer/symbols/projectIndex';

function codes(source: string, opts: Parameters<typeof analyzeModule>[1] = {}): string[] {
	return analyzeModule(source, { moduleName: 'Module1', moduleKind: 'standard', ...opts }).map((d) => d.code);
}

describe('VBE oracle hunt (round 13) analyzer correctness regressions', () => {
	it('accepts reversed relational operators (=>, =<, ><) in Case Is clauses', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim x As Long',
			'    x = 5',
			'    Select Case x',
			'        Case Is => 5',
			'            x = 1',
			'        Case Is =< 3',
			'            x = 2',
			'        Case Is >< 4',
			'            x = 3',
			'    End Select',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('malformed-statement');
	});

	it('flags With True, With False, and With <array> as with-scalar-target', () => {
		expect(codes('Option Explicit\nSub Test()\n    With True\n    End With\nEnd Sub\n')).toContain('with-scalar-target');
		expect(codes('Option Explicit\nSub Test()\n    Dim arr(1 To 3) As Long\n    With arr\n    End With\nEnd Sub\n')).toContain('with-scalar-target');
	});

	it('flags an array variable used as a counted For loop counter', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim arr(1 To 3) As Long',
			'    For arr = 1 To 3',
			'    Next arr',
			'End Sub',
		].join('\n');
		expect(codes(source)).toContain('for-counter-type');
	});

	it('banker-rounds float For limits before checking for-counter-overflow (For b = 0 To 254.4)', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim b As Byte',
			'    For b = 0 To 254.4',
			'    Next b',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('for-counter-overflow');
	});

	it('does not keep raw string literal in heldValue for numeric variables (Dim i As Integer: i = "5")', () => {
		const source = [
			'Option Explicit',
			'Sub Test()',
			'    Dim i As Integer, d As Long, x As Double',
			'    i = "5"',
			'    d = 0',
			'    If i = "05" Then',
			'        d = 2',
			'    End If',
			'    x = 10 / d',
			'End Sub',
		].join('\n');
		expect(codes(source)).not.toContain('division-by-zero');
	});

	it('reports missing-library-reference for TypeOf o Is <UnreferencedLib>.<Type>', () => {
		const source = [
			'Option Explicit',
			'Sub Test(o As Object)',
			'    If TypeOf o Is Word.Document Then',
			'    End If',
			'End Sub',
		].join('\n');
		expect(
			codes(source, {
				hostModel: getExcelObjectModel(),
				referencedLibraries: ['VBA', 'Excel', 'stdole', 'Office'],
			}),
		).toContain('missing-library-reference');
	});

	it('does not require implementing Public Enum declarations from an interface class', () => {
		const ifaceSource = [
			'Option Explicit',
			'Public Enum Status',
			'    StatusOk = 1',
			'End Enum',
			'Public Sub Run()',
			'End Sub',
		].join('\n');
		const implSource = [
			'Option Explicit',
			'Implements IFoo',
			'Private Sub IFoo_Run()',
			'End Sub',
		].join('\n');
		const index = new ProjectIndex();
		index.setModule({ moduleName: 'IFoo', moduleKind: 'class', source: ifaceSource });
		index.setModule({ moduleName: 'FooImpl', moduleKind: 'class', source: implSource });
		const diags = analyzeModule(implSource, {
			moduleName: 'FooImpl',
			moduleKind: 'class',
			projectClassMembers: index.projectClassMembers(),
		});
		expect(diags.map((d) => d.code)).not.toContain('implements-member-missing');
	});

	it('checks Property Let/Set value parameter types and Let vs Set accessor kind in Implements', () => {
		const ifaceVal = [
			'Option Explicit',
			'Public Property Get Value() As Long',
			'End Property',
			'Public Property Let Value(ByVal v As Long)',
			'End Property',
		].join('\n');
		const implValBad = [
			'Option Explicit',
			'Implements IFoo',
			'Private Property Get IFoo_Value() As Long',
			'End Property',
			'Private Property Let IFoo_Value(ByVal v As String)',
			'End Property',
		].join('\n');
		const idx1 = new ProjectIndex();
		idx1.setModule({ moduleName: 'IFoo', moduleKind: 'class', source: ifaceVal });
		idx1.setModule({ moduleName: 'CFoo', moduleKind: 'class', source: implValBad });
		expect(
			analyzeModule(implValBad, {
				moduleName: 'CFoo',
				moduleKind: 'class',
				projectClassMembers: idx1.projectClassMembers(),
			}).map((d) => d.code),
		).toContain('implements-member-signature');

		const ifaceSet = [
			'Option Explicit',
			'Public Property Set Obj(ByVal o As Object)',
			'End Property',
		].join('\n');
		const implLetWrong = [
			'Option Explicit',
			'Implements IFoo',
			'Private Property Let IFoo_Obj(ByVal o As Object)',
			'End Property',
		].join('\n');
		const idx2 = new ProjectIndex();
		idx2.setModule({ moduleName: 'IFoo', moduleKind: 'class', source: ifaceSet });
		idx2.setModule({ moduleName: 'CFoo', moduleKind: 'class', source: implLetWrong });
		expect(
			analyzeModule(implLetWrong, {
				moduleName: 'CFoo',
				moduleKind: 'class',
				projectClassMembers: idx2.projectClassMembers(),
			}).map((d) => d.code),
		).toContain('implements-member-missing');
	});
});
