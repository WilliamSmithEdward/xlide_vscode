// Issues #1947 and #1948:
// - #1947: `As` (and `As New`) with nothing after it in Dim, Static, Private/Public,
//   Const, ReDim, Type fields, parameters, Function/Property Get return types,
//   Declare, and Event declarations.
// - #1948: a non-unary binary operator directly following `+`, `-`, or `Not`
//   (`n = 1 + * 2`, `n = - * 2`, `n = Not * 2`, etc.) across statements,
//   block headers, Const values, array bounds, and Optional defaults.

import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';
import {
	buildVbaProjectIndex,
	effectiveModuleKind,
	projectAnalysisOptionsForModule,
	projectProcedureSignatures,
	type VbaProjectModuleInput,
} from '../../../src/vbaProjectAnalysis';

const HOSTS = ['excel', 'word', 'powerpoint', 'access'] as const;

interface OracleCase {
	id: string;
	expected: 'accepted' | 'rejected';
	host?: (typeof HOSTS)[number];
	modules: { name: string; type?: string; source: string }[];
}

const ORACLE_CORPUS: { cases: OracleCase[] } = JSON.parse(
	readFileSync(join(process.cwd(), 'syntax_corpus', 'oracle', 'vbe_oracle_cases.json'), 'utf8'),
);
const ORACLE_1947_CASES = ORACLE_CORPUS.cases.filter((one) => one.id.startsWith('issue1947_'));
const ORACLE_1947B_CASES = ORACLE_CORPUS.cases.filter((one) => one.id.startsWith('issue1947b_'));
const lf = (text: string) => text.split('\r\n').join('\n');

function errors(source: string, host: (typeof HOSTS)[number] = 'excel', moduleType: 'standard' | 'class' = 'standard') {
	return analyzeVbaModuleSource({
		source,
		moduleName: 'TestMod',
		moduleType,
		moduleKind: moduleType,
		host,
		knownIdentifiers: new Set<string>(),
	}).diagnostics.filter((d) => d.severity === 'error');
}

function oracleCaseErrors(one: OracleCase, transform: (s: string) => string = (s) => s) {
	const modules: VbaProjectModuleInput[] = one.modules.map((mod) => ({
		moduleName: mod.name,
		type: mod.type,
		source: transform(mod.source),
	}));
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	const host = one.host ?? 'excel';
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source,
		moduleName: mod.moduleName,
		moduleKind: effectiveModuleKind(mod),
		host,
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
	}).diagnostics.filter((d) => d.severity === 'error'));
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

describe('four-host VBE oracle verification (issue1947_* fixtures)', () => {
	it('covers all 116 measured four-host fixtures', () => {
		expect(ORACLE_1947_CASES).toHaveLength(116);
	});

	it.each(ORACLE_1947_CASES.map((one) => [one.id, one] as const))(
		'%s matches the measured VBE outcome on CRLF and LF',
		(_id, one) => {
			const [{ source }] = one.modules;
			const host = one.host ?? 'excel';
			expect(errors(source, host).length > 0).toBe(one.expected === 'rejected');
			expect(errors(lf(source), host).length > 0).toBe(one.expected === 'rejected');
		},
	);
});

describe('adjacent declaration and expression syntax opportunities (VBE oracle verified)', () => {
	it.each([
		['Dim x As VBA.', inSub('Dim x As VBA.'), '.', 'Syntax error'],
		['Dim x As New VBA.', inSub('Dim x As New VBA.'), '.', 'Syntax error'],
		['Private x As VBA. (module)', 'Option Explicit\nPrivate x As VBA.\n', '.', 'Expected: identifier'],
		['Private Sub A(x As VBA.)', 'Option Explicit\nPrivate Sub A(x As VBA.)\nEnd Sub\n', '.', 'Expected: identifier'],
		['Private Function A() As VBA.', 'Option Explicit\nPrivate Function A() As VBA.\nEnd Function\n', '.', 'Expected: identifier'],
		['Private Property Get A() As VBA.', 'Option Explicit\nPrivate Property Get A() As VBA.\nEnd Property\n', '.', 'Expected: identifier'],
		['Private Type T / x As VBA.', 'Option Explicit\nPrivate Type T\n    x As VBA.\nEnd Type\n', '.', 'Expected: identifier'],
		['Private Declare PtrSafe Function ... () As VBA.', 'Option Explicit\nPrivate Declare PtrSafe Function A Lib "kernel32" () As VBA.\n', '.', 'Expected: identifier'],
	])('reports trailing dot in qualified As type: %s', (_label, source, expectedToken, expectedError) => {
		const hits = errors(source).filter((d) => d.code === 'unexpected-declaration-token');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe(expectedToken);
		expect(hits[0].message).toContain(expectedError);
	});

	it.each([
		['Function A() As Long junk', 'Option Explicit\nPrivate Function A() As Long junk\n    A = 1\nEnd Function\n', 'junk'],
		['Property Get A() As Long junk', 'Option Explicit\nPrivate Property Get A() As Long junk\n    A = 1\nEnd Property\n', 'junk'],
		['Declare Function () As Long junk', 'Option Explicit\nPrivate Declare PtrSafe Function A Lib "kernel32" () As Long junk\n', 'junk'],
		['Function A() As Long() junk', 'Option Explicit\nPrivate Function A() As Long() junk\nEnd Function\n', 'junk'],
		['Property Get A() As Long() junk', 'Option Explicit\nPrivate Property Get A() As Long() junk\nEnd Property\n', 'junk'],
		['ReDim x(1) As Long junk', inSub('Dim x() As Long', 'ReDim x(1) As Long junk'), 'junk'],
		['ReDim x(1) As String * 10 junk', inSub('Dim x() As String * 10', 'ReDim x(1) As String * 10 junk'), 'junk'],
		['ReDim multi-target junk', inSub('Dim a() As Long, b() As Long', 'ReDim a(1) As Long junk, b(1) As Long'), 'junk'],
	])('reports trailing token after complete return/ReDim type: %s', (_label, source, expectedToken) => {
		const all = errors(source);
		const hits = all.filter((d) => d.code === 'unexpected-declaration-token');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe(expectedToken);
		// ReDim x(1) As Long junk must not misreport a concatenated 'Longjunk' type change.
		expect(all.filter((d) => d.code === 'redim-type-change')).toEqual([]);
	});

	it.each([
		['Set o = New', inSub('Set o = New'), 'New', "'New' has nothing after it."],
		['If New Then', inSub('If New Then', 'End If'), 'New', "'New' has nothing after it."],
		['Set o = New 123', inSub('Set o = New 123'), '123', "New takes a class name, and '123' is none."],
		['Set o = New (Collection)', inSub('Set o = New (Collection)'), '(', "New takes a class name, and '(' is none."],
		['If TypeOf Then n = 1', inSub('If TypeOf Then n = 1'), 'TypeOf', "'TypeOf' has nothing after it."],
		['If TypeOf o Then n = 1', inSub('If TypeOf o Then n = 1'), 'TypeOf', "TypeOf requires 'Is <class>'"],
		['If TypeOf o And True Then n = 1', inSub('If TypeOf o And True Then n = 1'), 'TypeOf', "TypeOf requires 'Is <class>'"],
		['If (TypeOf o) Then n = 1', inSub('If (TypeOf o) Then n = 1'), 'TypeOf', "TypeOf requires 'Is <class>'"],
		['ElseIf TypeOf o Then', inSub('If False Then', '    n = 0', 'ElseIf TypeOf o Then', '    n = 1', 'End If'), 'TypeOf', "TypeOf requires 'Is <class>'"],
		['If TypeOf o Is 123 Then n = 1', inSub('If TypeOf o Is 123 Then n = 1'), '123', "TypeOf ... Is takes a class or interface name, and '123' is none."],
		['If TypeOf o Is (Object) Then n = 1', inSub('If TypeOf o Is (Object) Then n = 1'), '(', "TypeOf ... Is takes a class or interface name, and '(' is none."],
		['If TypeOf o Is VBA. Then n = 1', inSub('If TypeOf o Is VBA. Then n = 1'), '.', "'.' has nothing after it."],
	])('reports malformed New/TypeOf expression: %s', (_label, source, expectedToken, expectedSnippet) => {
		const hits = errors(source).filter((d) => d.code === 'invalid-expression-syntax');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe(expectedToken);
		expect(hits[0].message).toContain(expectedSnippet);
	});

	it.each([
		['Call Take(AddressOf)', 'Option Explicit\nPrivate Sub Take(ByVal p As LongPtr)\nEnd Sub\nPublic Sub Main()\n    Call Take(AddressOf)\nEnd Sub\n', 'AddressOf', "'AddressOf' has nothing after it."],
		['n = AddressOf', inSub('n = AddressOf'), 'AddressOf', "'AddressOf' has nothing after it."],
		['Call Take(AddressOf 123)', 'Option Explicit\nPrivate Sub Take(ByVal p As LongPtr)\nEnd Sub\nPublic Sub Main()\n    Call Take(AddressOf 123)\nEnd Sub\n', 'AddressOf 123', "AddressOf takes a standard-module procedure name, and '123' is none."],
	])('reports incomplete AddressOf expression: %s', (_label, source, expectedText, expectedSnippet) => {
		const hits = errors(source).filter((d) => d.code === 'addressof-misuse');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe(expectedText);
		expect(hits[0].message).toContain(expectedSnippet);
	});

	it.each([
		['Enum A = 1 +', 'Option Explicit\nPrivate Enum E\n    A = 1 +\nEnd Enum\n', '+', "'+' has nothing after it."],
		['Enum A = 1 + * 2', 'Option Explicit\nPrivate Enum E\n    A = 1 + * 2\nEnd Enum\n', '*', "'*' has nothing before it."],
		['Enum A = Not * 2', 'Option Explicit\nPrivate Enum E\n    A = Not * 2\nEnd Enum\n', '*', "'*' has nothing before it."],
		['Enum A = * 2', 'Option Explicit\nPrivate Enum E\n    A = * 2\nEnd Enum\n', '*', "'*' has nothing before it."],
		['Enum A =', 'Option Explicit\nPrivate Enum E\n    A =\nEnd Enum\n', '=', "'=' has nothing after it."],
	])('reports incomplete Enum member expression: %s', (_label, source, expectedToken, expectedSnippet) => {
		const hits = errors(source).filter((d) => d.code === 'unexpected-declaration-token');
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe(expectedToken);
		expect(hits[0].message).toContain(expectedSnippet);
		expect(hits[0].message).toContain('Expected: expression');
	});

	it('keeps named arguments New:= / TypeOf:= / AddressOf:=, member names, array returns, and valid TypeOf/Enum forms quiet across all four hosts', () => {
		const valid = [
			'Option Explicit',
			'Private Enum E',
			'    A = -1',
			'    B = +2',
			'    C = Not 1',
			'    D = &H10',
			'    F = A Or D',
			'    G = 1 + -2',
			'End Enum',
			'Private Declare PtrSafe Function ExtArr Lib "kernel32" () As Long()',
			'Private Function ArrFn() As Long()',
			'    Dim r(1) As Long',
			'    ArrFn = r',
			'End Function',
			'Private Property Get ArrProp() As Long()',
			'    Dim r(1) As Long',
			'    ArrProp = r',
			'End Property',
			'Private Function SingleLine() As Long: SingleLine = 1: End Function',
			'Private Function Pick(ByVal flag As Boolean) As Object',
			'    Set Pick = Nothing',
			'End Function',
			'Public Sub Main(ByVal o As Object)',
			'    Dim a(1) As Object, s() As String * 10, col() As New VBA.Collection, n As Long',
			'    ReDim s(1) As String * 10',
			'    ReDim col(1) As New VBA.Collection',
			'    n = o.New',
			'    n = o!New',
			'    n = o.AddressOf',
			'    n = o!AddressOf',
			'    n = o.TypeOf',
			'    n = o!TypeOf',
			'    o.Run New:=1, TypeOf:=2, AddressOf:=3',
			'    If New Collection Is Nothing Then n = 1',
			'    If TypeOf o Is VBA.Collection Then n = 2',
			'    If TypeOf o.Is Is Object Then n = 3',
			'    If TypeOf o!Is Is Object Then n = 4',
			'    If TypeOf o.And Is Object Then n = 5',
			'    If TypeOf a(0) Is Object Then n = 6',
			'    If TypeOf Pick(o Is Nothing) Is Object Then n = 7',
			'    If (TypeOf o Is Object) Then n = 8',
			'    If Not TypeOf o Is Object Or TypeOf o Is VBA.Collection Then n = 9',
			'    Debug.Print n, E.G, ArrFn()(0), ArrProp()(0), SingleLine()',
			'End Sub',
			'',
		].join('\n');
		for (const host of HOSTS) {
			expect(errors(valid, host), host).toEqual([]);
		}
	});
});

describe('four-host VBE oracle verification (issue1947b_* extended Buckets 1-4)', () => {
	it('covers all 156 measured four-host extended fixtures', () => {
		expect(ORACLE_1947B_CASES).toHaveLength(156);
	});

	it.each(ORACLE_1947B_CASES.map((one) => [one.id, one] as const))(
		'%s matches the measured VBE outcome on CRLF and LF',
		(_id, one) => {
			expect(oracleCaseErrors(one).length > 0).toBe(one.expected === 'rejected');
			expect(oracleCaseErrors(one, lf).length > 0).toBe(one.expected === 'rejected');
		},
	);
});

describe('extended declaration, signature, statement, and value-paren syntax (Buckets 1-4)', () => {
	it.each([
		['Sub A() junk', 'Option Explicit\nPrivate Sub A() junk\nEnd Sub\n', 'standard', 'unexpected-declaration-token', 'junk'],
		['Function A() junk', 'Option Explicit\nPrivate Function A() junk\nEnd Function\n', 'standard', 'unexpected-declaration-token', 'junk'],
		['Property Let A(v As Long) junk', 'Option Explicit\nPrivate Property Let A(v As Long) junk\nEnd Property\n', 'class', 'unexpected-declaration-token', 'junk'],
		['Property Set A(v As Object) junk', 'Option Explicit\nPrivate Property Set A(v As Object) junk\nEnd Property\n', 'class', 'unexpected-declaration-token', 'junk'],
		['Declare Sub () junk', 'Option Explicit\nPrivate Declare PtrSafe Sub A Lib "k" () junk\n', 'standard', 'unexpected-declaration-token', 'junk'],
		['Declare Function () junk', 'Option Explicit\nPrivate Declare PtrSafe Function A Lib "k" () junk\n', 'standard', 'unexpected-declaration-token', 'junk'],
		['Event E(x As Long) junk', 'Option Explicit\nPublic Event E(x As Long) junk\n', 'class', 'unexpected-declaration-token', 'junk'],
		['Type T junk', 'Option Explicit\nPrivate Type T junk\n    x As Long\nEnd Type\n', 'standard', 'unexpected-declaration-token', 'junk'],
		['Enum E junk', 'Option Explicit\nPrivate Enum E junk\n    A = 1\nEnd Enum\n', 'standard', 'unexpected-declaration-token', 'junk'],
		['Enum A = 1 2', 'Option Explicit\nPrivate Enum E\n    A = 1 2\nEnd Enum\n', 'standard', 'unexpected-declaration-token', '2'],
		['Implements empty', 'Option Explicit\nImplements\n', 'class', 'unexpected-declaration-token', 'Implements'],
		['Implements VBA.', 'Option Explicit\nImplements VBA.\n', 'class', 'unexpected-declaration-token', '.'],
		['Implements 123', 'Option Explicit\nImplements 123\n', 'class', 'unexpected-declaration-token', '123'],
		['Implements Collection junk', 'Option Explicit\nImplements Collection junk\n', 'class', 'unexpected-declaration-token', 'junk'],
		['Declare Lib empty', 'Option Explicit\nPrivate Declare PtrSafe Sub A Lib\n', 'standard', 'invalid-proc-header', 'Lib'],
		['Dim empty', inSub('Dim'), 'standard', 'unexpected-declaration-token', 'Dim'],
		['Static empty', inSub('Static'), 'standard', 'unexpected-declaration-token', 'Static'],
		['Const empty', inSub('Const'), 'standard', 'unexpected-declaration-token', 'Const'],
		['Private WithEvents empty', 'Option Explicit\nPrivate WithEvents\n', 'class', 'unexpected-declaration-token', 'WithEvents'],
		['ReDim empty', inSub('ReDim'), 'standard', 'unexpected-declaration-token', 'ReDim'],
		['ReDim Preserve empty', inSub('ReDim Preserve'), 'standard', 'unexpected-declaration-token', 'Preserve'],
		['Dim trailing comma', inSub('Dim x As Long,'), 'standard', 'unexpected-declaration-token', ','],
		['Dim leading comma', inSub('Dim , x As Long'), 'standard', 'unexpected-declaration-token', ','],
		['Dim double comma', inSub('Dim x As Long, , y As Long'), 'standard', 'unexpected-declaration-token', ','],
		['ReDim trailing comma', inSub('Dim a() As Long', 'ReDim a(1),'), 'standard', 'unexpected-declaration-token', ','],
		['ReDim leading comma', inSub('Dim a() As Long', 'ReDim , a(1)'), 'standard', 'unexpected-declaration-token', ','],
		['Dim b(To 5) As Long', inSub('Dim b(To 5) As Long'), 'standard', 'unexpected-declaration-token', 'To'],
		['Dim b(1, ) As Long', inSub('Dim b(1, ) As Long'), 'standard', 'unexpected-declaration-token', ','],
		['Dim b(, 1) As Long', inSub('Dim b(, 1) As Long'), 'standard', 'unexpected-declaration-token', ','],
		['Sub A(x As Long,)', 'Option Explicit\nPrivate Sub A(x As Long,)\nEnd Sub\n', 'standard', 'unexpected-declaration-token', ','],
		['Sub A(, x As Long)', 'Option Explicit\nPrivate Sub A(, x As Long)\nEnd Sub\n', 'standard', 'unexpected-declaration-token', ','],
		['Sub A(x As Long, , y As Long)', 'Option Explicit\nPrivate Sub A(x As Long, , y As Long)\nEnd Sub\n', 'standard', 'unexpected-declaration-token', ','],
		['Sub A(ByVal)', 'Option Explicit\nPrivate Sub A(ByVal)\nEnd Sub\n', 'standard', 'unexpected-declaration-token', 'ByVal'],
		['Sub A(Optional)', 'Option Explicit\nPrivate Sub A(Optional)\nEnd Sub\n', 'standard', 'unexpected-declaration-token', 'Optional'],
		['Set empty', inSub('Set'), 'standard', 'malformed-statement', 'Set'],
		['Set o (no =)', inSub('Set o'), 'standard', 'malformed-statement', 'Set o'],
		['Call empty', inSub('Call'), 'standard', 'malformed-statement', 'Call'],
		['Call 123', inSub('Call 123'), 'standard', 'malformed-statement', '123'],
		['Erase empty', inSub('Erase'), 'standard', 'malformed-statement', 'Erase'],
		['Erase a,', inSub('Dim a(1) As Long', 'Erase a,'), 'standard', 'malformed-statement', ','],
		['GoTo empty', inSub('GoTo'), 'standard', 'malformed-statement', 'GoTo'],
		['GoSub empty', inSub('GoSub'), 'standard', 'malformed-statement', 'GoSub'],
		['On Error empty', inSub('On Error'), 'standard', 'malformed-statement', 'Error'],
		['Exit empty', inSub('Exit'), 'standard', 'malformed-statement', 'Exit'],
		['RaiseEvent empty (class)', 'Option Explicit\nPublic Event E()\nPublic Sub Main()\n    RaiseEvent\nEnd Sub\n', 'class', 'malformed-statement', 'RaiseEvent'],
		['Open For Input As (empty)', inSub('Open "f" For Input As'), 'standard', 'open-missing-for', 'Open'],
		['Case 1,', inSub('Select Case n', 'Case 1,', 'End Select'), 'standard', 'malformed-statement', ','],
		['Case , 1', inSub('Select Case n', 'Case , 1', 'End Select'), 'standard', 'malformed-statement', ','],
		['n = (1, 2)', inSub('n = (1, 2)'), 'standard', 'invalid-expression-syntax', ','],
		['Debug.Print (1, 2)', inSub('Debug.Print (1, 2)'), 'standard', 'invalid-expression-syntax', ','],
		['If (1, 2) Then', inSub('If (1, 2) Then n = 1'), 'standard', 'invalid-expression-syntax', ','],
	])('reports %s with %s on %s', (_label, source, kind, expectedCode, expectedText) => {
		const hits = errors(source, 'excel', kind).filter((d) => d.code === expectedCode);
		expect(hits).toHaveLength(1);
		expect(source.slice(hits[0].span.start, hits[0].span.end)).toBe(expectedText);
	});
});
