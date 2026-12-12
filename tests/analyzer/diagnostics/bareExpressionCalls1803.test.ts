// Diagnostics tests: bare (parenless) procedure calls inside expressions
// (issue #1803 and surrounding expression-value surface).

import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer';
import { EXCEL_OBJECT_MODEL } from '../../../src/analyzer/host/excelObjectModel';
import { WORD_OBJECT_MODEL } from '../../../src/analyzer/host/wordObjectModel';
import { POWERPOINT_OBJECT_MODEL } from '../../../src/analyzer/host/powerpointObjectModel';
import { ACCESS_OBJECT_MODEL } from '../../../src/analyzer/host/accessObjectModel';
import { VB6_OBJECT_MODEL } from '../../../src/analyzer/host/vb6ObjectModel';
import { analyzeProjectModule } from './helpers';

const HOST_MODELS = {
	excel: EXCEL_OBJECT_MODEL,
	word: WORD_OBJECT_MODEL,
	powerpoint: POWERPOINT_OBJECT_MODEL,
	access: ACCESS_OBJECT_MODEL,
	vb6: VB6_OBJECT_MODEL,
} as const;

const TEST_FN = [
	'Private Function TestFunction(myVar As String) As String',
	'    TestFunction = myVar',
	'End Function',
].join('\n');

function errors(decls: string, body: string, opts?: {
	moduleName?: string;
	moduleKind?: 'standard' | 'class' | 'document' | 'userform';
	host?: 'excel' | 'word' | 'powerpoint' | 'access' | 'vb6';
	extraModules?: Array<{ moduleName: string; source: string; type?: 'standard' | 'class' | 'document' | 'userform' }>;
}): string[] {
	const moduleName = opts?.moduleName ?? 'Module1';
	const src = `Option Explicit\n${decls}\nPublic Sub MySub()\n    ${body}\nEnd Sub\n`;
	if (opts?.extraModules) {
		return analyzeProjectModule(
			src,
			[{ moduleName, source: src, type: opts.moduleKind }, ...opts.extraModules],
			moduleName,
		).filter((d) => d.severity === 'error').map((d) => d.code);
	}
	return analyzeModule(src, {
		moduleName,
		moduleKind: opts?.moduleKind ?? 'standard',
		hostModel: opts?.host ? HOST_MODELS[opts.host] : undefined,
	}).filter((d) => d.severity === 'error').map((d) => d.code);
}

describe('bare parenless calls inside expressions (issue #1803)', () => {
	it('reports argument-count on the issue #1803 repro and all expression forms', () => {
		const other = 'Private Sub Other(ByVal v As Variant)\nEnd Sub\n';
		const cases = [
			'MsgBox TestFunction',
			'MsgBox TestFunction, vbInformation',
			'Debug.Print TestFunction',
			'Debug.Print TestFunction;',
			'Dim x As String\n    x = TestFunction',
			'Dim x As Variant\n    Set x = TestFunction',
			'Dim arr(1) As String\n    arr(0) = TestFunction',
			'If TestFunction = "" Then\n    End If',
			'If TestFunction Then\n    End If',
			'If False Then\n    ElseIf TestFunction = "" Then\n    End If',
			'MsgBox TestFunction = ""',
			'Debug.Print TestFunction = ""',
			'Call Other(TestFunction)',
			'Other TestFunction',
			'Select Case TestFunction\n        Case "a"\n    End Select',
			'Dim i As Long\n    For i = 1 To TestFunction\n    Next i',
			'Dim i As Long\n    For i = TestFunction To 10\n    Next i',
			'Dim i As Long\n    For i = 1 To 10 Step TestFunction\n    Next i',
			'While TestFunction = ""\n    Wend',
			'Do Until TestFunction = ""\n    Loop',
			'Dim arr() As String\n    ReDim arr(TestFunction)',
			'MsgBox Module1.TestFunction',
		];
		for (const body of cases) {
			const hits = errors(`${TEST_FN}\n${other}`, body);
			expect(hits.filter((c) => c === 'argument-count'), body).toEqual(['argument-count']);
		}
	});

	it('reports argument-count on bare Me.TestFunction across class, document, and userform modules without duplicates', () => {
		for (const moduleKind of ['class', 'document', 'userform'] as const) {
			const hits = errors(TEST_FN, 'MsgBox Me.TestFunction', { moduleName: 'FormOrClass', moduleKind });
			expect(hits, moduleKind).toEqual(['argument-count']);
		}
		// Project class module must also report exactly once (no duplicate with propertyUse).
		const classSrc = `Option Explicit\n${TEST_FN}\nPublic Sub MySub()\n    MsgBox Me.TestFunction\nEnd Sub\n`;
		const projectHits = analyzeProjectModule(
			classSrc,
			[{ moduleName: 'Class1', source: classSrc, type: 'class' }],
			'Class1',
			{ moduleKind: 'class' },
		).filter((d) => d.severity === 'error' && d.code === 'argument-count');
		expect(projectHits).toHaveLength(1);
	});

	it('reports argument-count on cross-module qualified bare calls even when two modules share a name', () => {
		const modA = 'Option Explicit\nPublic Function Helper(ByVal x As Long) As Long\n    Helper = x\nEnd Function\n';
		const modB = 'Option Explicit\nPublic Function Helper(ByVal x As Long) As Long\n    Helper = x\nEnd Function\n';
		const hits = errors('', 'MsgBox ModA.Helper', {
			extraModules: [
				{ moduleName: 'ModA', source: modA },
				{ moduleName: 'ModB', source: modB },
			],
		});
		expect(hits).toEqual(['argument-count']);
	});

	it('reports argument-count on Property Get (even when Property Let follows it) and Declare Function', () => {
		const propWithLet = [
			'Private Property Get Item(ByVal idx As Long) As String',
			'    Item = CStr(idx)',
			'End Property',
			'Private Property Let Item(ByVal idx As Long, ByVal v As String)',
			'End Property',
		].join('\n');
		expect(errors(propWithLet, 'MsgBox Item')).toEqual(['argument-count']);
		expect(errors(propWithLet, 'Debug.Print Item')).toEqual(['argument-count']);

		const declFn = 'Private Declare PtrSafe Function ApiCalc Lib "kernel32" (ByVal n As Long) As Long';
		expect(errors(declFn, 'MsgBox ApiCalc')).toEqual(['argument-count']);
	});

	it('reports argument-count on bare Collection.Item reads in expressions while keeping Collection.Count quiet', () => {
		expect(errors('', 'Dim c As New Collection\n    MsgBox c.Item')).toEqual(['argument-count']);
		expect(errors('', 'Dim c As New Collection\n    Dim v As Variant\n    v = c.Item')).toEqual(['argument-count']);
		expect(errors('', 'Dim c As New Collection\n    MsgBox c.Count')).toEqual([]);
	});

	it('reports sub-used-as-value on bare Sub and class Sub calls in non-assignment expressions', () => {
		const helperSub = 'Private Sub HelperSub()\nEnd Sub\n';
		for (const body of ['MsgBox HelperSub', 'Debug.Print HelperSub', 'If HelperSub = 1 Then\n    End If']) {
			expect(errors(helperSub, body), body).toEqual(['sub-used-as-value']);
		}

		const cls = 'Option Explicit\nPublic Sub DoWork()\nEnd Sub\n';
		for (const body of ['Dim c As New Class1\n    MsgBox c.DoWork', 'Dim c As New Class1\n    Debug.Print c.DoWork']) {
			const hits = errors('', body, { extraModules: [{ moduleName: 'Class1', source: cls, type: 'class' }] });
			expect(hits, body).toEqual(['sub-used-as-value']);
		}
	});

	it('works consistently across Excel, Word, PowerPoint, Access, and VB6', () => {
		for (const host of ['excel', 'word', 'powerpoint', 'access', 'vb6'] as const) {
			expect(errors(TEST_FN, 'MsgBox TestFunction', { host }), host).toEqual(['argument-count']);
		}
	});

	it('stays quiet on non-call contexts, optional parameters, shadowing, and produces no duplicate on statement calls', () => {
		const takePtr = 'Private Sub TakePtr(ByVal p As LongPtr)\nEnd Sub\n';
		const namedTarget = 'Private Sub Foo(Optional ByVal TestFunction As Long = 0)\nEnd Sub\n';
		const optionalFn = 'Private Function OptFn(Optional ByVal x As String = "") As String\n    OptFn = x\nEnd Function\n';

		// Return-value assignment inside the function itself stays quiet.
		expect(errors(TEST_FN, 'MsgBox TestFunction("ok")')).toEqual([]);
		// AddressOf takes address, not value (never argument-count).
		expect(errors(`${TEST_FN}\n${takePtr}`, 'TakePtr AddressOf TestFunction').filter((c) => c === 'argument-count')).toEqual([]);
		expect(errors(`${TEST_FN}\n${takePtr}`, 'TakePtr AddressOf Module1.TestFunction').filter((c) => c === 'argument-count')).toEqual([]);
		// Named-argument label is not a call.
		expect(errors(`${TEST_FN}\n${namedTarget}`, 'Foo TestFunction:=1')).toEqual([]);
		// Shadowed local variable hides the procedure.
		expect(errors(TEST_FN, 'Dim TestFunction As String\n    MsgBox TestFunction')).toEqual([]);
		// Optional-only function takes zero arguments cleanly.
		expect(errors(optionalFn, 'MsgBox OptFn')).toEqual([]);
		// Statement calls still report exactly one argument-count (no duplicate with callArity).
		expect(errors(TEST_FN, 'TestFunction')).toEqual(['argument-count']);
		expect(errors(TEST_FN, 'Call TestFunction')).toEqual(['argument-count']);
		expect(errors(TEST_FN, 'Module1.TestFunction')).toEqual(['argument-count']);
		expect(errors(TEST_FN, 'If True Then TestFunction')).toEqual(['argument-count']);
	});
});
