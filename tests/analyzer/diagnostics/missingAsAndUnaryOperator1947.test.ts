// Issues #1947 and #1948:
// - #1947: `As` (and `As New`) with nothing after it in Dim, Static, Private/Public,
//   Const, ReDim, Type fields, parameters, Function/Property Get return types,
//   Declare, and Event declarations.
// - #1948: a non-unary binary operator directly following `+`, `-`, or `Not`
//   (`n = 1 + * 2`, `n = - * 2`, `n = Not * 2`, etc.) across statements,
//   block headers, Const values, array bounds, and Optional defaults.

import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';

const HOSTS = ['excel', 'word', 'powerpoint', 'access'] as const;

function errors(source: string, host: (typeof HOSTS)[number] = 'excel', moduleType: 'standard' | 'class' = 'standard') {
	return analyzeVbaModuleSource({
		source,
		moduleName: 'TestMod',
		moduleType,
		host,
		knownIdentifiers: new Set<string>(),
	}).diagnostics.filter((d) => d.severity === 'error');
}

function inSub(...lines: string[]): string {
	return [
		'Option Explicit',
		'Public Sub Main()',
		'    Dim n As Long',
		'    Dim o As Object',
		...lines.map((line) => `    ${line}`),
		'End Sub',
		'',
	].join('\n');
}

describe('issue #1947: missing type name after As / As New', () => {
	it.each([
		['Dim x As', inSub('Dim x As'), 'As', 'Expected: New or type name'],
		["Dim x As ' note", inSub("Dim x As ' note"), 'As', 'Expected: New or type name'],
		['Dim x As New', inSub('Dim x As New'), 'New', 'Expected: type name'],
		['Dim x As, y As Long', inSub('Dim x As, y As Long'), 'As', 'Expected: New or type name'],
		['Dim x() As', inSub('Dim x() As'), 'As', 'Expected: New or type name'],
		['Static x As', inSub('Static x As'), 'As', 'Expected: New or type name'],
		['Static x As New', inSub('Static x As New'), 'New', 'Expected: type name'],
		['Const K As', inSub('Const K As'), 'As', 'Expected: type name'],
		['ReDim x(1) As', inSub('Dim x() As Long', 'ReDim x(1) As'), 'As', 'Expected: New or type name'],
		['ReDim Preserve x(1) As', inSub('Dim x() As Long', 'ReDim Preserve x(1) As'), 'As', 'Expected: New or type name'],
		['ReDim x(1) As New', inSub('Dim x() As Object', 'ReDim x(1) As New'), 'New', 'Expected: type name'],
		['ReDim x(1) As, y(1) As Long', inSub('Dim x() As Long, y() As Long', 'ReDim x(1) As, y(1) As Long'), 'As', 'Expected: New or type name'],
		['If True Then ReDim x(1) As', inSub('Dim x() As Long', 'If True Then ReDim x(1) As'), 'As', 'Expected: New or type name'],
		['Private x As (module)', 'Option Explicit\nPrivate x As\n', 'As', 'Expected: New or type name'],
		['Private x As New (module)', 'Option Explicit\nPrivate x As New\n', 'New', 'Expected: type name'],
		['Type field x As', 'Option Explicit\nPrivate Type T\n    x As\nEnd Type\n', 'As', 'Expected: type name'],
		['Type field As As', 'Option Explicit\nPrivate Type T\n    As As\nEnd Type\n', 'As', 'Expected: type name'],
		['Private Sub A(x As)', 'Option Explicit\nPrivate Sub A(x As)\nEnd Sub\n', 'As', 'Expected: type name'],
		['Private Sub A(x As, y As Long)', 'Option Explicit\nPrivate Sub A(x As, y As Long)\nEnd Sub\n', 'As', 'Expected: type name'],
		['Private Sub A(Optional x As = 1)', 'Option Explicit\nPrivate Sub A(Optional x As = 1)\nEnd Sub\n', '=', 'Expected: type name'],
		['Private Function A() As', 'Option Explicit\nPrivate Function A() As\n    A = 1\nEnd Function\n', 'As', 'Expected: type name'],
		['Private Function A As', 'Option Explicit\nPrivate Function A As\n    A = 1\nEnd Function\n', 'As', 'Expected: type name'],
		['Private Function A() As : single-line', 'Option Explicit\nPrivate Function A() As : A = 1: End Function\n', 'As', 'Expected: type name'],
		['Private Property Get A() As', 'Option Explicit\nPrivate Property Get A() As\n    A = 1\nEnd Property\n', 'As', 'Expected: type name'],
		['Private Declare PtrSafe Function ... () As', 'Option Explicit\nPrivate Declare PtrSafe Function A Lib "a" () As\n', 'As', 'Expected: type name'],
		['Private Declare PtrSafe Sub ... (x As)', 'Option Explicit\nPrivate Declare PtrSafe Sub A Lib "a" (x As)\n', 'As', 'Expected: type name'],
	])('reports %s as unexpected-declaration-token', (_label, source, expectedToken, expectedError) => {
		const hits = errors(source).filter((d) => d.code === 'unexpected-declaration-token');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe(expectedToken);
		expect(hits[0].message).toContain(expectedError);
	});

	it('reports Event parameters with missing As type in class modules', () => {
		const source = 'Option Explicit\nPublic Event Changed(x As)\n';
		const hits = errors(source, 'excel', 'class').filter((d) => d.code === 'unexpected-declaration-token');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe('As');
	});

	it.each(HOSTS)('reports missing As types consistently on %s', (host) => {
		for (const source of [
			inSub('Dim x As'),
			inSub('Dim x As New'),
			inSub('Dim x() As Long', 'ReDim x(1) As'),
			'Option Explicit\nPrivate Sub A(x As)\nEnd Sub\n',
			'Option Explicit\nPrivate Function A() As\n    A = 1\nEnd Function\n',
			'Option Explicit\nPrivate Declare PtrSafe Function A Lib "a" () As\n',
		]) {
			const hits = errors(source, host).filter((d) => d.code === 'unexpected-declaration-token');
			expect(hits, `${host}: ${source}`).toHaveLength(1);
		}
	});

	it('keeps valid As clauses, As Any, continued lines, Open As #1, and inactive #If arms quiet', () => {
		const valid = [
			'Option Explicit',
			'Private Declare PtrSafe Sub ExtApi Lib "a" (ByVal x As Any)',
			'Private Type Rec',
			'    As As Long',
			'    Buf(1 To 4) As String * 8',
			'End Type',
			'Private Function SingleLine() As Long: SingleLine = 1: End Function',
			'Private Function ArrRet() As Long()',
			'    Dim r(1 To 2) As Long',
			'    ArrRet = r',
			'End Function',
			'Private Sub Helper(ByVal x As Long, Optional y As Variant = 1)',
			'    Dim a As _',
			'        Long',
			'    Dim b As [Long]',
			'    Dim c As New Collection',
			'    Dim arr() As Long',
			'    ReDim arr(1 To 3) As Long',
			'    Open "f.txt" For Input As #1',
			'    Close #1',
			'#If False Then',
			'    Dim dead As',
			'    ReDim arr(1) As',
			'#End If',
			'    Debug.Print x, y, a, b, c.Count, arr(1)',
			'End Sub',
			'',
		].join('\n');
		for (const host of HOSTS) {
			expect(errors(valid, host), host).toEqual([]);
		}
	});

	it('keeps ReDim on a member named As quiet', () => {
		const source = inSub('Set o = Nothing', 'ReDim o.As(1)');
		expect(errors(source).filter((d) => d.code === 'unexpected-declaration-token')).toEqual([]);
	});
});

describe('issue #1948: non-unary binary operator directly after +, -, or Not', () => {
	it.each([
		['n = 1 + * 2', '*'],
		['n = 1 - * 2', '*'],
		['n = 1 + / 2', '/'],
		['n = 1 - \\ 2', '\\'],
		['n = 1 + ^ 2', '^'],
		['n = 1 + & 2', '&'],
		['n = 1 + Mod 2', 'Mod'],
		['n = 1 + And 2', 'And'],
		['n = 1 + = 2', '='],
		['n = - * 2', '*'],
		['n = + / 2', '/'],
		['n = Not * 2', '*'],
		['n = Not And 2', 'And'],
		['n = Not = 2', '='],
		['n = 1 + - * 2', '*'],
		['Debug.Print 1 + * 2', '*'],
		['If 1 + * 2 Then n = 1', '*'],
		['Do While 1 + * 2: Loop', '*'],
		['Dim arr() As Long: ReDim arr(1 + * 2)', '*'],
	])('reports %s as invalid-expression-syntax on %s', (line, expectedToken) => {
		const source = inSub(line);
		const hits = errors(source).filter((d) => d.code === 'invalid-expression-syntax');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe(expectedToken);
		expect(hits[0].message).toContain(`'${expectedToken}' has nothing before it.`);
	});

	it.each([
		['procedure Const', inSub('Const K As Long = 1 + * 2'), 'Syntax error'],
		['module Const', 'Option Explicit\nPrivate Const K As Long = 1 + * 2\n', 'Expected: expression'],
		['procedure Dim bound', inSub('Dim a(1 + * 2) As Long'), 'Syntax error'],
		['module Dim bound', 'Option Explicit\nPrivate a(1 + * 2) As Long\n', 'Expected: expression'],
		['Optional default', 'Option Explicit\nPrivate Sub F(Optional x As Long = 1 + * 2)\nEnd Sub\n', 'Expected: expression'],
	])('reports 1 + * 2 in %s as unexpected-declaration-token', (_label, source, expectedError) => {
		const hits = errors(source).filter((d) => d.code === 'unexpected-declaration-token');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe('*');
		expect(hits[0].message).toContain("'*' has nothing before it.");
		expect(hits[0].message).toContain(expectedError);
	});

	it.each(HOSTS)('reports operator after +, -, or Not consistently on %s', (host) => {
		for (const line of ['n = 1 + * 2', 'n = - * 2', 'n = Not * 2', 'If 1 + * 2 Then n = 1']) {
			const hits = errors(inSub(line), host).filter((d) => d.code === 'invalid-expression-syntax');
			expect(hits, `${host}: ${line}`).toHaveLength(1);
		}
	});

	it('keeps valid unary chains, hex/octal literals, members named Not/Is, type suffixes, Case arms, and inactive #If quiet', () => {
		const valid = [
			'Option Explicit',
			'Private Enum Ops',
			'    [Not] = 1',
			'End Enum',
			'Public Sub Main(ByVal o As Object)',
			'    Dim n As Long',
			'    Dim total&',
			'    n = 1 * + 2',
			'    n = 1 + - 2',
			'    n = - - 1',
			'    n = + + 1',
			'    n = Not Not 1',
			'    n = Not - 1',
			'    n = - Not 1',
			'    n = 1 + &H10',
			'    n = - &O7',
			'    n = Not &H1',
			'    o.Not = 1',
			'    o!Not = 1',
			'    If o.Not = 1 Then n = o.Not * 2',
			'    If Not o.Is Then n = 1',
			'    n = [Not] * 2',
			'    total& = 2',
			'    Debug.Print total& + 1, n',
			'    Select Case n',
			'        Case = 3',
			'        Case -1',
			'        Case Is > -1',
			'    End Select',
			'#If False Then',
			'    n = 1 + * 2',
			'    n = Not * 2',
			'#End If',
			'End Sub',
			'',
		].join('\n');
		for (const host of HOSTS) {
			expect(errors(valid, host), host).toEqual([]);
		}
	});
});
