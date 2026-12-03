// Issue #1726: five findings that disagreed with the VBE, met in the
// quick-fix audit (xlide_vbide#187).
//
// 1. A call that needs parentheses inside a one-line If was argument-count,
//    not the parentheses rule, so no fix was offered.
// 2. `If Twice 3 > 2 Then` and `If True Then Beep()` were not reported.
// 3. `End Function` closing a Sub was a warning; the VBE refuses it,
//    "Expected End Sub". A Property takes any procedure closer.
// 4. A variable declared in both arms of #If and never used was reported as
//    assigned and never read.
// 5. "Declare ... in this procedure" on a one-line procedure put the Dim at
//    module level.
//
// tests/fixtures/quickFixes/issue1726.json holds each module, what the VBE
// says of it, and the module as its fix leaves it. All were compiled in
// Excel, Word, PowerPoint and Access 16.0 (build 20625.20142) through the
// VBE oracle, and the four hosts agree on every one: the issue1726_* cases.

import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { resolveDiagnosticCodeActions, type VbaTextEdit } from '../../src/analyzer';
import { analyzeVbaModuleSource } from '../../src/vbaModuleAnalysis';

interface Measured {
	id: string;
	/** The finding expected, or '' where the module compiles and none is. */
	code: string;
	severity?: string;
	/** `accepted`, or the VBE's compile error. */
	vbe: string;
	title?: string;
	before: string;
	after?: string;
}

const MEASURED: Measured[] = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'quickFixes', 'issue1726.json'), 'utf8'));

function applyEdits(source: string, edits: readonly VbaTextEdit[]): string {
	return [...edits].sort((a, b) => b.span.start - a.span.start)
		.reduce((next, edit) => next.slice(0, edit.span.start) + edit.newText + next.slice(edit.span.end), source);
}

function analyze(source: string) {
	return analyzeVbaModuleSource({ source, moduleName: 'XlideOracleModule', moduleType: 'standard', knownIdentifiers: new Set<string>() }).diagnostics;
}

const errorCodes = (source: string) => analyze(source).filter((d) => d.severity === 'error').map((d) => d.code);
const lf = (text: string) => text.split('\r\n').join('\n');
const byId = (id: string) => MEASURED.find((one) => one.id === id)!;

describe('findings that agree with the VBE (issue #1726)', () => {
	describe.each(MEASURED)('$id', ({ code, severity, vbe, title, before, after }) => {
		it(`reports an error exactly where the VBE refuses the module (${vbe})`, () => {
			expect(errorCodes(before).length > 0).toBe(vbe !== 'accepted');
			expect(errorCodes(lf(before)).length > 0).toBe(vbe !== 'accepted');
		});

		if (code) {
			it(`reports ${code}`, () => {
				const found = analyze(before).find((d) => d.code === code);
				expect(found?.severity).toBe(severity);
			});
		}

		if (after !== undefined) {
			it.each([['CRLF', before, after], ['LF', lf(before), lf(after)]])('offers a fix whose result the VBE compiles, %s', (_eol, source, expected) => {
				const diagnostic = analyze(source).find((d) => d.code === code)!;
				const [action] = resolveDiagnosticCodeActions(source, { ...diagnostic, code });
				expect(action?.title).toBe(title);
				expect(applyEdits(source, action.edits)).toBe(expected);
				expect(errorCodes(expected)).toEqual([]);
			});
		}
	});

	it('reports a call that needs parentheses as that rule alone', () => {
		// argument-count used to stand in for it inside a one-line If, and to
		// say "Argument not optional" beside it on a line of its own.
		for (const id of ['if_call_noparens', 'if_else_call_noparens', 'colon_call_noparens']) {
			expect(errorCodes(byId(id).before), id).toEqual(['call-requires-parens']);
		}
		for (const id of ['if_expr_noparens', 'if_else_expr_noparens', 'if_condition_noparens', 'while_condition_noparens']) {
			expect(errorCodes(byId(id).before), id).toEqual(['expression-call-requires-parens']);
		}
	});

	it('offers no fix for a condition, where the argument list has no certain end', () => {
		// `If Twice 3 > 2 Then` may mean Twice(3) > 2 or Twice(3 > 2).
		for (const id of ['if_condition_noparens', 'elseif_condition_noparens', 'do_while_condition_noparens', 'loop_until_condition_noparens']) {
			const { before } = byId(id);
			const diagnostic = analyze(before).find((d) => d.code === 'expression-call-requires-parens')!;
			expect(resolveDiagnosticCodeActions(before, { ...diagnostic, code: 'expression-call-requires-parens' }), id).toEqual([]);
		}
	});

	it('says which closer the VBE expects, and keeps a Property\'s as a warning', () => {
		const message = (id: string) => analyze(byId(id).before).find((d) => d.code === 'mismatched-end-keyword')!.message;
		expect(message('sub_end_function')).toContain('This is a VBE compile error: Expected End Sub.');
		expect(message('function_end_property')).toContain('This is a VBE compile error: Expected End Function.');
		expect(message('property_end_sub')).not.toContain('compile error');
	});

	it('reports a name declared in both arms of #If and never used as unused', () => {
		const codes = analyze(byId('ppif_both_arms_unused').before).map((d) => d.code);
		expect(codes).toContain('unused-variable');
		expect(codes).not.toContain('variable-never-read');
		// Assigned in the arm that compiles, it is still never read.
		const assigned = ['Option Explicit', 'Public Sub Main()', '#If VBA7 Then', '    Dim spare As LongPtr', '#Else', '    Dim spare As Long', '#End If', '    spare = 1', 'End Sub', ''].join('\n');
		expect(analyze(assigned).map((d) => d.code)).toContain('variable-never-read');
		// The same at module level.
		const moduleLevel = ['Option Explicit', '#If VBA7 Then', 'Private spare As LongPtr', '#Else', 'Private spare As Long', '#End If', ''].join('\n');
		expect(analyze(moduleLevel).map((d) => d.code)).toContain('unused-variable');
		expect(analyze(moduleLevel).map((d) => d.code)).not.toContain('variable-never-read');
	});

	it('still puts the Dim on a line of its own where the body starts on one', () => {
		const source = ['Option Explicit', 'Public Sub Main()', '    total = 5', 'End Sub', ''].join('\n');
		const diagnostic = analyze(source).find((d) => d.code === 'undeclared-variable')!;
		const [action] = resolveDiagnosticCodeActions(source, { ...diagnostic, code: 'undeclared-variable' });
		expect(applyEdits(source, action.edits)).toBe(['Option Explicit', 'Public Sub Main()', '    Dim total As Long', '    total = 5', 'End Sub', ''].join('\n'));
	});

	it('leaves a block header inside an inactive #If arm alone', () => {
		const source = ['Option Explicit', 'Private Function Twice(ByVal a As Long) As Long', 'End Function', 'Public Sub Main()',
			'#If Mac Then', '    If Twice 3 > 2 Then', '    End If', '#End If', 'End Sub', ''].join('\n');
		expect(errorCodes(source)).toEqual([]);
	});
});
