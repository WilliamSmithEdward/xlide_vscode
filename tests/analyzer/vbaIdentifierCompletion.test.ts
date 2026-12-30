import { describe, it, expect } from 'vitest';
import {
	callableCompletionShouldInsertParens,
	getHostGlobals,
	ProjectIndex,
	resolveIdentifierCompletions,
	IdentifierCompletionContext,
} from '../../src/analyzer';
import { getWordObjectModel } from '../../src/analyzer/host/wordObjectModel';
import { getExcelObjectModel } from '../../src/analyzer/host/excelObjectModel';
import { getPowerPointObjectModel } from '../../src/analyzer/host/powerpointObjectModel';
import { getAccessObjectModel } from '../../src/analyzer/host/accessObjectModel';
import type { HostObjectModel } from '../../src/analyzer/host/excelObjectModel';
import type { OfficeHostApp } from '../../src/officeHostApps';

/** Offset just after `marker` in `src`. */
function at(src: string, marker: string): number {
	const idx = src.indexOf(marker);
	if (idx < 0) {
		throw new Error(`marker not found: ${marker}`);
	}
	return idx + marker.length;
}

function names(
	src: string,
	marker: string,
	ctx: IdentifierCompletionContext = {},
): string[] {
	return resolveIdentifierCompletions(src, at(src, marker), ctx).map((c) => c.name);
}

describe('host globals (canonical casing)', () => {
	it('exposes canonical-cased global identifiers', () => {
		const got = getHostGlobals().map((g) => g.name);
		expect(got).toContain('ThisWorkbook');
		expect(got).toContain('ActiveSheet');
		expect(got).toContain('Application');
		expect(got).toContain('ActiveWorkbook');
		expect(got).toContain('Selection');
		expect(got).toContain('ActiveCell');
	});
});

describe('identifier completion - host globals', () => {
	it('offers globals at an empty statement position', () => {
		const src = 'Sub Test()\n    \nEnd Sub\n';
		const got = names(src, '    ');
		expect(got).toContain('ThisWorkbook');
		expect(got).toContain('ActiveSheet');
		expect(got).toContain('Application');
	});

	it('filters globals by the typed prefix', () => {
		const src = 'Sub Test()\n    Th\nEnd Sub\n';
		const got = names(src, '    Th');
		expect(got).toContain('ThisWorkbook');
		expect(got).not.toContain('Application');
	});

	it('is case-insensitive on the typed prefix', () => {
		const src = 'Sub Test()\n    activ\nEnd Sub\n';
		const got = names(src, '    activ');
		expect(got).toContain('ActiveSheet');
		expect(got).toContain('ActiveWorkbook');
		expect(got).toContain('ActiveCell');
	});

	it('offers globals on the right-hand side of an assignment', () => {
		const src = 'Sub Test()\n    Set x = Th\nEnd Sub\n';
		const got = names(src, '= Th');
		expect(got).toContain('ThisWorkbook');
	});
});

describe('identifier completion - after a finished word', () => {
	const prelude = 'Sub Helper()\nEnd Sub\nSub Demo()\nDim total As Long\n';

	it.each([
		'Call ',
		'If ',
		'If ok And ',
		'MsgBox ',
		'Debug.Print ',
		'x = total ',
		'For i = 1 To ',
		'x = 1: Call ',
		'If ok Then Call ',
		'Call _\n    ',
		'Call _\r\n    ',
		'Const enabled = Not ',
		'Const enabled = (True And ',
		'Dim values(1 To ',
		'ReDim values(n ',
		'Call total$ ',
		'If x Is ',
		'If y Is selected ',
		'If TypeOf x Is Range And y Is selected ',
		'Const limit = (True) And ',
	])('offers the general list after %j', (line) => {
		const got = names(`${prelude}${line}\nEnd Sub\n`, `\n${line}`);
		expect(got).toEqual(expect.arrayContaining(['total', 'Helper', 'MsgBox', 'ActiveSheet']));
	});

	it.each([
		['Call He', ['Helper']],
		['MsgBox to', ['total']],
		['Call _\n    He', ['Helper']],
		['If To', ['total']],
	])('still filters by the word touching the cursor in %j', (line, expected) => {
		const got = names(`${prelude}${line}\nEnd Sub\n`, `\n${line}`);
		expect(got).toEqual(expect.arrayContaining(expected));
		expect(got).not.toContain('MsgBox');
	});

	it.each([
		'Const enabled = True ',
		'Sub Test(Optional enabled As Boolean = True ',
		'Sub Test(Optional enabled As Boolean = (True And ',
	])('offers the general list after the finished word of a value in %j', (line) => {
		const src = `Sub Helper()\nEnd Sub\n${line}`;
		expect(names(src, line)).toEqual(expect.arrayContaining(['Helper', 'MsgBox', 'ActiveSheet']));
	});

	it('reads the word ending at the cursor, not the rest of the line', () => {
		const src = `${prelude}Call Helper\nEnd Sub\n`;
		expect(names(src, '\nCall ')).toEqual(expect.arrayContaining(['total', 'Helper']));
		expect(names(src, '\nCall He')).toContain('Helper');
		expect(names(src, '\nCall He')).not.toContain('total');
	});

	it.each([
		'Dim first ',
		'Dim first, second ',
		'If ok Then Dim first ',
		'Const a = 1, b ',
		'ReDim Preserve ',
		'ReDim values ',
		'ReDim Preserve values ',
		'ReDim values(10), total ',
		'Dim values(1 To n), others ',
		'Sub Test(Optional a As Long = 1, b ',
		'Const limit ',
		'Static kept ',
		'Dim WithEvents source ',
		'Property Get Value ',
		'Sub Test(ByVal value ',
		'Dim t As Long ',
		'Dim r As Excel.Range ',
		'Set c = New Collection ',
		'Set c = New VBA.Collection ',
		'GoTo ',
		'GoTo Done ',
		'GoSub Done ',
		'Resume ',
		'Resume Next ',
		'On Error GoTo Done ',
		'If ok Then GoTo Done ',
		'10 Dim first ',
		'Dim first$ ',
		'Dim first$, second& ',
		'Event ',
		'Event Changed ',
		'Implements ',
		'Implements Shape ',
		'If TypeOf x Is Range ',
		'If Not TypeOf x.Item(1) Is Excel.Range ',
	])('keeps the list empty after the finished name in %j', (line) => {
		expect(names(`${prelude}${line}\nEnd Sub\n`, `\n${line}`)).toEqual([]);
	});

	const hosts: Record<OfficeHostApp, [() => HostObjectModel, string]> = {
		excel: [getExcelObjectModel, 'ActiveSheet'],
		word: [getWordObjectModel, 'ActiveDocument'],
		powerpoint: [getPowerPointObjectModel, 'ActivePresentation'],
		access: [getAccessObjectModel, 'DoCmd'],
	};
	it.each(Object.entries(hosts))('offers the %s list after a word and a space', (_host, [model, global]) => {
		for (const line of ['Call ', 'If ', 'MsgBox ']) {
			const got = names(`${prelude}${line}\nEnd Sub\n`, `\n${line}`, { model: model() });
			expect(got).toEqual(expect.arrayContaining(['total', 'Helper', global]));
		}
	});
});

describe('identifier completion - code names', () => {
	it('offers worksheet/document code names', () => {
		const src = 'Sub Test()\n    She\nEnd Sub\n';
		const ctx = { codeNames: ['Sheet1', 'Sheet3', 'MySheet'] };
		const got = names(src, '    She', ctx);
		expect(got).toContain('Sheet1');
		expect(got).toContain('Sheet3');
		expect(got).not.toContain('MySheet');
	});

	it('does not duplicate ThisWorkbook between globals and code names', () => {
		const src = 'Sub Test()\n    This\nEnd Sub\n';
		const ctx = { codeNames: ['ThisWorkbook'] };
		const got = names(src, '    This', ctx);
		expect(got.filter((n) => n.toLowerCase() === 'thisworkbook')).toHaveLength(1);
	});

	it('labels a code name with its document host type (issue #28)', () => {
		const src = 'Sub Test()\n    This\nEnd Sub\n';
		const excel = resolveIdentifierCompletions(src, at(src, '    This'), {
			codeNames: ['ThisWorkbook'],
			codeNameTypes: { thisworkbook: 'Excel.Workbook' },
		});
		const project = excel.find(
			(item) => item.name === 'ThisWorkbook' && item.kind === 'codeName',
		);
		expect(project?.detail).toBe('Workbook object');

		const word = resolveIdentifierCompletions(src, at(src, '    This'), {
			codeNames: ['ThisDocument'],
			codeNameTypes: { thisdocument: 'Word.Document' },
			model: getWordObjectModel(),
		});
		expect(word.find((item) => item.name === 'ThisDocument')?.detail).toBe('Document object');
	});

	it('keeps the Worksheet label when no code-name types are known', () => {
		const src = 'Sub Test()\n    She\nEnd Sub\n';
		const got = resolveIdentifierCompletions(src, at(src, '    She'), {
			codeNames: ['Sheet1'],
		});
		expect(got.find((item) => item.name === 'Sheet1')?.detail).toBe('Worksheet object');
	});

	it('offers standard module names as module-qualified receivers', () => {
		const project = new ProjectIndex();
		const src = 'Sub Test()\n    Fin\nEnd Sub\n';
		project.setModule({ moduleName: 'Caller', moduleKind: 'standard', source: src });
		project.setModule({
			moduleName: 'Finance',
			moduleKind: 'standard',
			source: [
				"''' <summary>Finance helper module.</summary>",
				'',
				'Public Function InvoiceTotal() As Currency',
				'End Function',
			].join('\n'),
		});

		const got = resolveIdentifierCompletions(src, at(src, '    Fin'), {
			projectMemberSurfaces: project.projectMemberSurfaces('Caller'),
			includeGlobals: false,
			includeRuntime: false,
		});
		const finance = got.find((item) => item.name === 'Finance');
		expect(finance?.kind).toBe('module');
		expect(finance?.detail).toBe('Standard module');
		expect(finance?.documentation).toContain('Finance helper module.');
	});
});

describe('identifier completion - in-scope declarations', () => {
	it('offers Boolean literals as value completions in expression positions', () => {
		const src = 'Sub Test()\n    AreEqual True, Fa\nEnd Sub\n';
		const got = resolveIdentifierCompletions(src, at(src, 'Fa'));
		const falseItem = got.find((item) => item.name === 'False');

		expect(names('Sub Test()\n    AreEqual True, \nEnd Sub\n', 'True, ')).toEqual(
			expect.arrayContaining(['True', 'False']),
		);
		expect(falseItem?.kind).toBe('value');
		expect(falseItem?.detail).toBe('Boolean literal');
		expect(got.map((item) => item.name)).not.toContain('True');
	});

	it('offers locals, parameters and module variables', () => {
		const src =
			'Public gCount As Long\n' +
			'Sub Test(ByVal arg As String)\n' +
			'    Dim ws As Worksheet\n' +
			'    w\n' +
			'End Sub\n';
		const got = names(src, '    w');
		expect(got).toContain('ws');
		const all = names(src, '    w'.replace('w', ''));
		expect(all).toContain('gCount');
		expect(all).toContain('arg');
		expect(all).toContain('ws');
	});

	it('offers other procedures in the module', () => {
		const src =
			'Sub Helper()\nEnd Sub\n' +
			'Sub Test()\n    Hel\nEnd Sub\n';
		const got = names(src, '    Hel');
		expect(got).toContain('Helper');
	});

	it('offers same-module Declare callables with full declaration details', () => {
		const src =
			'Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal Milliseconds As LongPtr)\n' +
			'Sub Test()\n    Sle\nEnd Sub\n';
		const got = resolveIdentifierCompletions(src, at(src, '    Sle'));
		const item = got.find((c) => c.name === 'Sleep');

		expect(item?.kind).toBe('procedure');
		expect(item?.detail).toBe(
			'Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal Milliseconds As LongPtr)',
		);
	});

	it('offers exported procedures from other standard modules', () => {
		const src = 'Sub Test()\n    my\nEnd Sub\n';
		const got = resolveIdentifierCompletions(src, at(src, '    my'), {
			moduleName: 'Module2',
			projectProcedures: [
				{
					name: 'mySub',
					moduleName: 'TestModule123',
					kind: 'sub',
					params: [],
				},
				{
					name: 'myFunction',
					moduleName: 'TestModule123',
					kind: 'function',
					params: [],
					returnType: 'String',
					doc: {
						summary: 'Returns a test value.',
						params: [],
						source: 'inline',
					},
				},
			],
		});

		expect(got.find((c) => c.name === 'mySub')?.detail).toBe(
			'Sub mySub() in TestModule123',
		);
		expect(got.find((c) => c.name === 'myFunction')?.detail).toBe(
			'Function myFunction() As String in TestModule123',
		);
		expect(got.find((c) => c.name === 'myFunction')?.documentation).toContain(
			'Returns a test value.',
		);
	});

	it('offers exported project globals, enums, and enum members from other modules', () => {
		const project = new ProjectIndex();
		const src = 'Sub Test()\n    Sh\nEnd Sub\n';
		project.setModule({ moduleName: 'Caller', moduleKind: 'standard', source: src });
		project.setModule({
			moduleName: 'Globals',
			moduleKind: 'standard',
			source: [
				'Public SharedValue As Long',
				'Public Enum SharedMode',
				'    SharedOnly',
				'End Enum',
				'Private Enum HiddenMode',
				'    SharedHidden',
				'End Enum',
			].join('\n'),
		});

		const got = resolveIdentifierCompletions(src, at(src, '    Sh'), {
			moduleName: 'Caller',
			projectSymbols: project.visibleIdentifierSymbols('Caller').filter(
				(symbol) => symbol.moduleName !== 'Caller',
			),
			includeGlobals: false,
			includeRuntime: false,
		});
		const gotNames = got.map((item) => item.name);
		expect(gotNames).toContain('SharedValue');
		expect(gotNames).toContain('SharedMode');
		expect(gotNames).toContain('SharedOnly');
		expect(gotNames).not.toContain('SharedHidden');
		expect(got.find((item) => item.name === 'SharedOnly')?.detail).toBe(
			'SharedMode member',
		);
	});

	it('includes inline documentation for documented procedures', () => {
		const src =
			"''' <summary>Calculates the invoice total after tax.</summary>\n" +
			"''' <param name=\"Subtotal\">The pre-tax invoice amount.</param>\n" +
			"''' <returns>The subtotal plus calculated tax.</returns>\n" +
			'Public Function InvoiceTotal(ByVal Subtotal As Currency) As Currency\n' +
			'End Function\n' +
			'Sub Test()\n    invoi\nEnd Sub\n';
		const got = resolveIdentifierCompletions(src, at(src, '    invoi'));
		const item = got.find((c) => c.name === 'InvoiceTotal');
		expect(item?.documentation).toContain('Calculates the invoice total after tax.');
		expect(item?.documentation).toContain('`Subtotal`: The pre-tax invoice amount.');
		expect(item?.documentation).toContain('**Returns:** The subtotal plus calculated tax.');
	});

	it('treats the enclosing Function name as its return variable', () => {
		const src =
			'Function myFunction() As String\n' +
			'    my\n' +
			'End Function\n';
		const got = resolveIdentifierCompletions(src, at(src, '    my'));
		const item = got.find((c) => c.name === 'myFunction');

		expect(item?.kind).toBe('variable');
		expect(item?.detail).toBe('Function return As String');
	});

	it('still treats other Function names as callable procedures', () => {
		const src =
			'Function Helper() As String\n' +
			'End Function\n' +
			'Function myFunction() As String\n' +
			'    Hel\n' +
			'End Function\n';
		const got = resolveIdentifierCompletions(src, at(src, '    Hel'));
		const item = got.find((c) => c.name === 'Helper');

		expect(item?.kind).toBe('procedure');
	});

	it('offers enum members by bare name', () => {
		const src =
			'Public Enum Color\n    Red\n    Green\nEnd Enum\n' +
			'Sub Test()\n    Gr\nEnd Sub\n';
		const got = names(src, '    Gr');
		expect(got).toContain('Green');
	});

	it('does not leak locals from another procedure', () => {
		const src =
			'Sub A()\n    Dim onlyInA As Long\nEnd Sub\n' +
			'Sub B()\n    o\nEnd Sub\n';
		const got = names(src, 'Sub B()\n    o');
		expect(got).not.toContain('onlyInA');
	});
});

describe('callable completion insertion contexts', () => {
	it('does not add parens for standalone VBA call statements', () => {
		const src = 'Sub T()\n    mySu\nEnd Sub\n';
		expect(callableCompletionShouldInsertParens(src, at(src, '    mySu'))).toBe(false);
	});

	it('does not carry expression context from the previous statement', () => {
		const src =
			'Sub mySub()\nEnd Sub\n' +
			'Function T() As String\n' +
			'    T = "hello world!"\n' +
			'    mySub\n' +
			'End Function\n';
		expect(callableCompletionShouldInsertParens(src, at(src, '    mySub'))).toBe(false);
	});

	it('adds parens for explicit Call statements', () => {
		const src = 'Sub T()\n    Call mySu\nEnd Sub\n';
		expect(callableCompletionShouldInsertParens(src, at(src, 'Call mySu'))).toBe(true);
	});

	it('adds parens for explicit Call member statements', () => {
		const src = 'Sub T()\n    Call Application.Calc\nEnd Sub\n';
		expect(callableCompletionShouldInsertParens(src, at(src, 'Application.Calc'))).toBe(true);
	});

	it('adds parens for expression contexts', () => {
		const src = 'Sub T()\n    value = Lef\nEnd Sub\n';
		expect(callableCompletionShouldInsertParens(src, at(src, '= Lef'))).toBe(true);
	});

	it('does not add parens for standalone member call statements', () => {
		const src = 'Sub T()\n    Application.Calc\nEnd Sub\n';
		expect(callableCompletionShouldInsertParens(src, at(src, 'Application.Calc'))).toBe(
			false,
		);
	});

	it('does not add parens for standalone leading-dot member call statements', () => {
		const src = 'Sub T()\n    With p\n        .Sav\n    End With\nEnd Sub\n';
		expect(callableCompletionShouldInsertParens(src, at(src, '.Sav'))).toBe(false);
	});

	it('adds parens for leading-dot member completions in expression contexts', () => {
		const src = 'Sub T()\n    With rng\n        Set next = .Off\n    End With\nEnd Sub\n';
		expect(callableCompletionShouldInsertParens(src, at(src, '.Off'))).toBe(true);
	});
});

describe('identifier completion - suppressed positions', () => {
	it('returns nothing after a member-access dot', () => {
		const src = 'Sub Test()\n    ws.Ra\nEnd Sub\n';
		expect(names(src, 'ws.Ra')).toEqual([]);
	});

	it('returns nothing in a type position (after As)', () => {
		const src = 'Sub Test()\n    Dim ws As Wor\nEnd Sub\n';
		expect(names(src, 'As Wor')).toEqual([]);
	});

	it('returns nothing in a declaration-name position (after Dim)', () => {
		const src = 'Sub Test()\n    Dim ne\nEnd Sub\n';
		expect(names(src, 'Dim ne')).toEqual([]);
	});

	it('does not offer Boolean literals while naming a declaration', () => {
		const src = 'Sub Test()\n    Dim Fa\nEnd Sub\n';
		expect(names(src, 'Dim Fa')).not.toContain('False');
	});

	it('does not offer Boolean literals at a blank statement start', () => {
		const src = 'Sub Test()\n    \nEnd Sub\n';
		expect(names(src, '    ')).not.toContain('True');
		expect(names(src, '    ')).not.toContain('False');
	});

	it('returns nothing after Public/Private', () => {
		const src = 'Sub Test()\nEnd Sub\nPublic gv';
		expect(names(src, 'Public gv')).toEqual([]);
	});

	it('can be told to omit host globals', () => {
		const src = 'Sub Test()\n    Th\nEnd Sub\n';
		const got = names(src, '    Th', { includeGlobals: false });
		expect(got).not.toContain('ThisWorkbook');
	});
});

describe('identifier completion - special literals and Me (#1944)', () => {
	it('offers Empty, Null, Nothing, True, and False with value metadata and docs', () => {
		const src = 'Sub Test(ByVal a As Variant)\n    If a = \nEnd Sub\n';
		const got = resolveIdentifierCompletions(src, at(src, 'If a = '));
		const byName = new Map(got.map((item) => [item.name, item]));

		expect(byName.get('Empty')).toMatchObject({
			name: 'Empty',
			kind: 'value',
			detail: 'Uninitialized Variant literal',
		});
		expect(byName.get('Empty')?.documentation).toContain('uninitialized Variant');

		expect(byName.get('Null')).toMatchObject({
			name: 'Null',
			kind: 'value',
			detail: 'Null Variant literal',
		});
		expect(byName.get('Null')?.documentation).toContain('IsNull()');

		expect(byName.get('Nothing')).toMatchObject({
			name: 'Nothing',
			kind: 'value',
			detail: 'Unset object reference literal',
		});
		expect(byName.get('Nothing')?.documentation).toContain('Is Nothing');

		expect(byName.get('True')?.kind).toBe('value');
		expect(byName.get('False')?.kind).toBe('value');
	});

	it.each([
		['SomeMethod Em', 'Empty'],
		['SomeMethod Nu', 'Null'],
		['SomeMethod No', 'Nothing'],
		['SomeMethod Tr', 'True'],
		['SomeMethod Fa', 'False'],
		['If a = em', 'Empty'],
		['If a <> nu', 'Null'],
		['Set obj = No', 'Nothing'],
		['Let a = Em', 'Empty'],
		['Dim x As Variant: x = Em', 'Empty'],
		['If obj Is No', 'Nothing'],
		['If Not obj Is No', 'Nothing'],
		['If TypeOf x Is Range And y Is No', 'Nothing'],
		['If a And Tr', 'True'],
		['If a Xor Fa', 'False'],
		['If a Eqv Tr', 'True'],
		['If a Imp Fa', 'False'],
		['If a Like Em', 'Empty'],
		['x = a Mod Em', 'Empty'],
		['SomeMethod(Em', 'Empty'],
		['SomeMethod(a, Nu', 'Null'],
		['SomeMethod a, No', 'Nothing'],
		['SomeMethod expression:=Em', 'Empty'],
		['obj.SomeMethod Em', 'Empty'],
		['Me.SomeMethod Em', 'Empty'],
		['ThisWorkbook.Sheets(1).SomeMethod Em', 'Empty'],
		['.SomeMethod Em', 'Empty'],
		['Debug.Print Em', 'Empty'],
		['Debug.Print a; Em', 'Empty'],
		['MsgBox Em', 'Empty'],
		['If ok Then SomeMethod Em', 'Empty'],
		['If ok Then x = 1 Else SomeMethod Em', 'Empty'],
		['10 SomeMethod Em', 'Empty'],
		['SomeMethod _\n    Em', 'Empty'],
		['a = _\n    Em', 'Empty'],
		['Select Case Em', 'Empty'],
		['Case Em', 'Empty'],
		['Case Is = Em', 'Empty'],
		['Do While Tr', 'True'],
		['Loop Until Fa', 'False'],
		['For i = 1 To Em', 'Empty'],
		['For i = 1 To 10 Step Em', 'Empty'],
		['#If Tr', 'True'],
		['Const C = Em', 'Empty'],
		['Sub Foo(Optional expression As Variant = Em', 'Empty'],
		['Sub Foo(Optional arr() As Variant = Em', 'Empty'],
	])('offers %s -> %s in expression and argument positions', (line, expected) => {
		const isHeader = /^(Sub|Const)\b/.test(line);
		const src = isHeader
			? `${line}\n`
			: `Sub SomeMethod(ByVal expression As Variant)\nEnd Sub\nSub Test()\n    ${line}\nEnd Sub\n`;
		const got = names(src, line);
		expect(got).toContain(expected);
	});

	it.each([
		['    Em', 'Empty'],
		['    Tr', 'True'],
		['    No', 'Nothing'],
		['a = 1: Em', 'Empty'],
		['If ok Then Em', 'Empty'],
		['If ok Then x = 1 Else Em', 'Empty'],
		['Case Else Em', 'Empty'],
		['Dim Em', 'Empty'],
		['Dim a, Em', 'Empty'],
		['Const Em', 'Empty'],
		['Const a = 1, Em', 'Empty'],
		['Sub Foo(Em', 'Empty'],
		['Sub Foo(ByVal Em', 'Empty'],
		['Sub Foo(Optional a As Variant = Empty, Em', 'Empty'],
		['Public Sub Em', 'Empty'],
		['ReDim Em', 'Empty'],
		['ReDim Preserve Em', 'Empty'],
		['Dim x As Em', 'Empty'],
		['Set x = New No', 'Nothing'],
		['If TypeOf obj Is No', 'Nothing'],
		['Call Em', 'Empty'],
		['Call obj.Run Em', 'Empty'],
		['GoTo Em', 'Empty'],
		['GoSub Em', 'Empty'],
		['Resume Em', 'Empty'],
		['On Error GoTo Em', 'Empty'],
		['obj.Em', 'Empty'],
		['rs!Em', 'Empty'],
		['If a Em', 'Empty'],
		['x = a Em', 'Empty'],
		['SomeMethod a Em', 'Empty'],
		['SomeMethod(a) Em', 'Empty'],
		['For i = 1 Em', 'Empty'],
		['For Each x Em', 'Empty'],
		['Case Is No', 'Nothing'],
		['Set No', 'Nothing'],
		['With No', 'Nothing'],
		['Debug Em', 'Empty'],
		['Me Em', 'Empty'],
		['SomeMethod\n    Em', 'Empty'],
		['a =\n    Em', 'Empty'],
	])('does not offer %s -> %s outside value-expression positions', (line, forbidden) => {
		const isHeader = /^(Public\s+Sub|Sub)\b/.test(line);
		const src = isHeader
			? `${line}\n`
			: `Sub SomeMethod(ByVal expression As Variant)\nEnd Sub\nSub Test()\n    ${line}\nEnd Sub\n`;
		const got = names(src, line);
		expect(got).not.toContain(forbidden);
	});

	it.each([
		['Excel worksheet', { moduleKind: 'document' as const, moduleName: 'Sheet1', meType: 'Excel.Worksheet', model: getExcelObjectModel() }, 'Worksheet object'],
		['Excel workbook', { moduleKind: 'document' as const, moduleName: 'ThisWorkbook', meType: 'Excel.Workbook', model: getExcelObjectModel() }, 'Workbook object'],
		['Word document', { moduleKind: 'document' as const, moduleName: 'ThisDocument', meType: 'Word.Document', model: getWordObjectModel() }, 'Document object'],
		['PowerPoint class', { moduleKind: 'class' as const, moduleName: 'SlideHelper', model: getPowerPointObjectModel() }, 'SlideHelper object'],
		['PowerPoint UserForm', { moduleKind: 'userform' as const, moduleName: 'UserForm1', meType: 'MSForms.UserForm', model: getPowerPointObjectModel() }, 'UserForm object'],
		['Access form', { moduleKind: 'userform' as const, moduleName: 'Form_Orders', meType: 'Access.Form', model: getAccessObjectModel() }, 'Form object'],
		['Access report', { moduleKind: 'userform' as const, moduleName: 'Report_Sales', meType: 'Access.Report', model: getAccessObjectModel() }, 'Report object'],
	])('offers Me in %s modules across statement start and expression contexts', (_label, ctx, expectedDetail) => {
		for (const line of ['    M', '    SomeMethod M', '    Set x = M', '    With M', '    If obj Is M']) {
			const src = `Sub Test()\n${line}\nEnd Sub\n`;
			const got = resolveIdentifierCompletions(src, at(src, line), ctx);
			const me = got.find((item) => item.name === 'Me');
			expect(me, line).toMatchObject({
				name: 'Me',
				kind: 'global',
				detail: expectedDetail,
				callable: false,
			});
		}
	});

	it('omits Me in standard modules and suppressed positions', () => {
		const standardSrc = 'Sub Test()\n    M\nEnd Sub\n';
		expect(names(standardSrc, '    M', { moduleKind: 'standard', moduleName: 'Module1' })).not.toContain('Me');
		expect(names(standardSrc, '    M')).not.toContain('Me');

		const classCtx = { moduleKind: 'class' as const, moduleName: 'Account' };
		for (const line of ['Dim M', 'Dim a, M', 'Sub Foo(M', 'Sub Foo(ByVal M', 'Dim x As M', 'Set x = New M', 'If TypeOf x Is M', 'GoTo M', 'Implements M', 'obj.M', 'rs!M']) {
			const src = line.startsWith('Sub ') ? `${line}\n` : `Sub Test()\n    ${line}\nEnd Sub\n`;
			expect(names(src, line, classCtx), line).not.toContain('Me');
		}
	});

	it('offers built-in compiler constants and module #Const declarations inside #If/#ElseIf/#Const expressions', () => {
		const src = '#Const DEBUG_BUILD = 1\n#If \n#End If\n';
		const got = resolveIdentifierCompletions(src, at(src, '#If '));
		const byName = new Map(got.map((item) => [item.name, item]));
		for (const name of ['VBA7', 'VBA6', 'Win64', 'Win32', 'Win16', 'Mac', 'DEBUG_BUILD', 'True', 'False', 'Empty', 'Null']) {
			expect(byName.has(name), name).toBe(true);
		}
		expect(byName.get('VBA7')?.kind).toBe('constant');
		expect(byName.get('VBA7')?.detail).toBe('VBA compiler constant');
		expect(byName.get('DEBUG_BUILD')?.detail).toBe('Module #Const');
		expect(byName.has('Nothing')).toBe(false);
		expect(byName.has('MsgBox')).toBe(false);
		expect(byName.has('ThisWorkbook')).toBe(false);

		const filtered = names('#If VBA7 And Win\n', 'And Win');
		expect(filtered).toEqual(['Win64', 'Win32', 'Win16']);
		expect(names('#Const FLAG = Win\n', '= Win')).toEqual(['Win64', 'Win32', 'Win16']);
		expect(names('#Const NEW_FLAG', 'NEW_FLAG')).toEqual([]);
	});

	it('suppresses bare identifiers in TypeOf ... Is and Implements type positions', () => {
		expect(names('Sub T()\n    If TypeOf ctrl Is Ra\nEnd Sub\n', 'Is Ra')).toEqual([]);
		expect(names('Implements I', 'Implements I')).toEqual([]);
	});

	it('offers bare VBA and host library qualifiers across all 4 Office hosts and respects local shadowing', () => {
		const cases = [
			['Excel', getExcelObjectModel()],
			['Word', getWordObjectModel()],
			['PowerPoint', getPowerPointObjectModel()],
			['Access', getAccessObjectModel()],
		] as const;
		for (const [libName, model] of cases) {
			const src = `Sub Test()\n    ${libName.slice(0, 2)}\nEnd Sub\n`;
			const got = resolveIdentifierCompletions(src, at(src, libName.slice(0, 2)), { model });
			expect(got.find((item) => item.name === libName)).toMatchObject({
				name: libName,
				kind: 'library',
				callable: false,
			});
		}

		const vbaSrc = 'Sub Test()\n    VB\nEnd Sub\n';
		expect(resolveIdentifierCompletions(vbaSrc, at(vbaSrc, 'VB')).find((item) => item.name === 'VBA')).toMatchObject({
			name: 'VBA',
			kind: 'library',
			callable: false,
		});

		const shadowedSrc = 'Sub Test()\n    Dim Excel As Long\n    Ex\nEnd Sub\n';
		expect(resolveIdentifierCompletions(shadowedSrc, at(shadowedSrc, '    Ex')).find((item) => item.name === 'Excel')?.kind).toBe('variable');
	});
});
