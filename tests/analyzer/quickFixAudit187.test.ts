// Quick fixes whose result the VBE refused (issues #1722 to #1725, found by
// the quick-fix audit in xlide_vbide#187):
//
// - #1722: "Add Set to object assignment" put Set at the start of the line,
//   before `If ... Then` or a line number.
// - #1723: the two fixes that add parentheses to a call put the `)` after a
//   line continuation.
// - #1724: "Insert 'End Sub'", 'End Type' and 'End Enum' went to the end of
//   the module, after the code that follows the block.
// - #1725: "Split declaration initializer" wrote an object assignment without
//   Set.
//
// tests/fixtures/quickFixes/audit187.json holds each module before its fix
// and as the fix leaves it. Both were compiled in Excel, Word, PowerPoint
// and Access 16.0 (build 20625.20142) through the VBE oracle: every "before"
// is refused and every "after" compiles. They are the issue1722_* to
// issue1725_* cases there.

import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { resolveDiagnosticCodeActions, type VbaDiagnosticCodeAction, type VbaTextEdit } from '../../src/analyzer';
import { analyzeVbaModuleSource } from '../../src/vbaModuleAnalysis';

interface Audited {
	id: string;
	issue: number;
	code: string;
	title: string;
	before: string;
	after: string;
}

const AUDITED: Audited[] = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'quickFixes', 'audit187.json'), 'utf8'));

function applyEdits(source: string, edits: readonly VbaTextEdit[]): string {
	return [...edits].sort((a, b) => b.span.start - a.span.start)
		.reduce((next, edit) => next.slice(0, edit.span.start) + edit.newText + next.slice(edit.span.end), source);
}

/** The fixes offered for the first finding of `code` in the module. */
function fixes(source: string, code: string): VbaDiagnosticCodeAction[] {
	const result = analyzeVbaModuleSource({ source, moduleName: 'XlideOracleModule', moduleType: 'standard' });
	const diagnostic = result.diagnostics.find((d) => d.code === code);
	expect(diagnostic, `${code} is reported`).toBeDefined();
	return resolveDiagnosticCodeActions(source, { ...diagnostic!, code });
}

/** The module after the first fix for `code`, or undefined when none is offered. */
function fixed(source: string, code: string): string | undefined {
	const [action] = fixes(source, code);
	return action && applyEdits(source, action.edits);
}

const lf = (text: string) => text.split('\r\n').join('\n');
const procedure = (...body: string[]) => ['Option Explicit', 'Public Sub Main()', '    Dim c As Collection', '    Dim n As Long', ...body.map((line) => `    ${line}`), 'End Sub', ''].join('\n');

describe('quick fixes leave code the VBE compiles (issues #1722 to #1725)', () => {
	it('holds a case for each of the four issues', () => {
		expect([...new Set(AUDITED.map((one) => one.issue))].sort()).toEqual([1722, 1723, 1724, 1725]);
	});

	describe.each(AUDITED)('#$issue $id', ({ code, title, before, after }) => {
		it.each([['CRLF', before, after], ['LF', lf(before), lf(after)]])('writes the measured result, %s', (_eol, source, expected) => {
			const [action] = fixes(source, code);
			expect(action?.title).toBe(title);
			expect(applyEdits(source, action.edits)).toBe(expected);
		});

		it('reports no error in the result, which the VBE compiles', () => {
			const result = analyzeVbaModuleSource({ source: after, moduleName: 'XlideOracleModule', moduleType: 'standard' });
			expect(result.diagnostics.filter((d) => d.severity === 'error').map((d) => d.code)).toEqual([]);
		});
	});

	it('reads the statement after a one-line If\'s Else as a statement, not as a Print list', () => {
		// The #1722 result `If x Then Debug.Print 1 Else Set c = ...` was
		// reported: 'Set' is a statement keyword and cannot stand where a value goes.
		for (const line of ['If False Then Debug.Print 1 Else Set c = New Collection', 'If False Then Debug.Print 1 Else Let n = 2',
			'If False Then Debug.Print 1 Else Call Beep', 'If False Then Debug.Print Else Set c = Nothing', 'If False Then Debug.Print 1; 2 Else Set c = Nothing']) {
			const result = analyzeVbaModuleSource({ source: procedure(line), moduleName: 'M', moduleType: 'standard' });
			expect(result.diagnostics.filter((d) => d.severity === 'error').map((d) => d.code), line).toEqual([]);
		}
		// A statement keyword inside the Print list itself is still refused.
		const result = analyzeVbaModuleSource({ source: procedure('If False Then Debug.Print Set Else n = 2'), moduleName: 'M', moduleType: 'standard' });
		expect(result.diagnostics.map((d) => d.code)).toContain('reserved-keyword-in-expression');
	});

	describe('Set (#1722)', () => {
		it('takes Set away again from inside a one-line If', () => {
			expect(fixed(procedure('If True Then Set n = 5'), 'set-requires-object')).toBe(procedure('If True Then n = 5'));
		});

		it('keeps the indentation of a numbered line', () => {
			const source = ['Option Explicit', 'Public Sub Main()', '    Dim c As Collection', '10      c = New Collection', 'End Sub', ''].join('\n');
			expect(fixed(source, 'set-required')).toBe(source.replace('10      c =', '10      Set c ='));
		});

		it('reads a colon inside a string as text', () => {
			const source = ['Option Explicit', 'Public Sub Main()', '    Dim c As Collection', '    If "a:b" <> "" Then c = New Collection', 'End Sub', ''].join('\n');
			expect(fixed(source, 'set-required')).toBe(source.replace('Then c =', 'Then Set c ='));
		});
	});

	describe('parentheses (#1723)', () => {
		const withHelpers = (...body: string[]) => ['Option Explicit', 'Private Sub Helper(ByVal a As Long, ByVal b As Long)', 'End Sub',
			'Private Function Twice(ByVal a As Long, Optional ByVal b As Long) As Long', 'End Function',
			'Public Sub Main()', '    Dim n As Long', ...body.map((line) => `    ${line}`), 'End Sub', ''].join('\n');

		it('still closes on the one line where there is no continuation', () => {
			expect(fixed(withHelpers('Call Helper 1, 2'), 'call-requires-parens')).toBe(withHelpers('Call Helper(1, 2)'));
			expect(fixed(withHelpers("n = Twice 3 ' three"), 'expression-call-requires-parens')).toBe(withHelpers("n = Twice(3) ' three"));
		});

		it('closes before the colon when another statement follows on the line', () => {
			// Issue #1726: the fix reads the statement, not the line.
			expect(fixed(withHelpers('Call Helper 1, 2: Debug.Print 3'), 'call-requires-parens')).toBe(withHelpers('Call Helper(1, 2): Debug.Print 3'));
		});

		it('does not run on into the next statement', () => {
			const source = withHelpers('Call Helper 1, _', '    2', 'Debug.Print 3');
			expect(fixed(source, 'call-requires-parens')).toBe(withHelpers('Call Helper(1, _', '    2)', 'Debug.Print 3'));
		});
	});

	describe('closers (#1724)', () => {
		const module = (...lines: string[]) => ['Option Explicit', ...lines, ''].join('\n');

		it('closes each of two unclosed procedures where it ends', () => {
			const source = module('Sub A()', '    Debug.Print 1', 'Sub B()', '    Debug.Print 2');
			const afterFirst = fixed(source, 'missing-block-closer')!;
			expect(afterFirst).toBe(module('Sub A()', '    Debug.Print 1', 'End Sub', 'Sub B()', '    Debug.Print 2'));
			expect(fixed(afterFirst, 'missing-block-closer')).toBe(module('Sub A()', '    Debug.Print 1', 'End Sub', 'Sub B()', '    Debug.Print 2', 'End Sub'));
		});

		it('still closes the last procedure at the end of the module', () => {
			expect(fixed(module('Public Function Last() As Long', '    Last = 1'), 'missing-block-closer'))
				.toBe(module('Public Function Last() As Long', '    Last = 1', 'End Function'));
		});

		it('reads a field named like a keyword as a member of the Type', () => {
			expect(fixed(module('Private Type Odd', '    Next As Long', '    Type As Long', 'Private total As Long'), 'missing-block-closer'))
				.toBe(module('Private Type Odd', '    Next As Long', '    Type As Long', 'End Type', 'Private total As Long'));
		});

		it('closes a Type or an Enum with nothing after it at the end of the module', () => {
			expect(fixed(module('Private Enum Colour', '    Red'), 'missing-block-closer')).toBe(module('Private Enum Colour', '    Red', 'End Enum'));
		});

		it('still closes a module-level #If at the end of the module', () => {
			expect(fixed(module('#If VBA7 Then', 'Private total As Long', '', 'Public Sub Main()', 'End Sub'), 'missing-block-closer'))
				.toBe(module('#If VBA7 Then', 'Private total As Long', '', 'Public Sub Main()', 'End Sub', '#End If'));
		});
	});

	describe('split initializer (#1725)', () => {
		const split = (line: string) => fixed(['Option Explicit', 'Public Sub Main()', `    ${line}`, 'End Sub', ''].join('\n'), 'dim-initializer')
			?.split('\n').slice(2, -2).map((text) => text.trim());

		it('writes Set for an object and none for a value', () => {
			expect(split('Dim ws As Worksheet = ActiveSheet')).toEqual(['Dim ws As Worksheet', 'Set ws = ActiveSheet']);
			expect(split('Dim r As Excel.Range = Nothing')).toEqual(['Dim r As Excel.Range', 'Set r = Nothing']);
			expect(split('Dim v As Variant = Nothing')).toEqual(['Dim v As Variant', 'Set v = Nothing']);
			expect(split('Dim s As String = "a:b"')).toEqual(['Dim s As String', 's = "a:b"']);
			expect(split('Dim d As Date = #1/1/2020#')).toEqual(['Dim d As Date', 'd = #1/1/2020#']);
			expect(split('Dim k As XlDirection = xlUp')).toEqual(['Dim k As XlDirection', 'k = xlUp']);
		});

		it('writes no Set for a type it cannot tell from an Enum or a Type', () => {
			// A type of another module: set-required judges the line after the split.
			expect(split('Dim w As Widget = MakeWidget()')).toEqual(['Dim w As Widget', 'w = MakeWidget()']);
			expect(split('Dim w As Widget = New Widget')).toEqual(['Dim w As Widget', 'Set w = New Widget']);
		});
	});
});
