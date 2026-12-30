// Diagnostics tests: the dead-code rules - unused-variable,
// variable-never-read, unused-procedure, unreachable-code and unused-label.
//
// Each is a fact about the module text. The tests pin what is reported and,
// at greater length, what is left alone: a mention the rule cannot see
// through (ByRef, a string, a host-called handler) must keep it quiet.

import { describe, expect, it } from 'vitest';
import { analyzeModule, filterDiagnosticsWithSuppressions, resolveDiagnosticCodeActions } from '../../../src/analyzer';
import { attachedCommentsStart, extractLeadingDoc, extractModuleHeaderDoc } from '../../../src/analyzer/docs/docComment';
import { byCode, expectDiagnostic, expectDiagnostics, spanText } from '../../helpers/diagnostics';
import { analyzeProjectModule } from './helpers';

function hits(src: string, code: string, opts: Parameters<typeof analyzeModule>[1] = {}) {
	return byCode(analyzeModule(src, opts), code);
}

function wrap(...body: string[]): string {
	return `Option Explicit\nSub T()\n${body.map((line) => `    ${line}`).join('\n')}\nEnd Sub\n`;
}

describe('analyzeModule - unused-variable', () => {
	it('flags a local nothing mentions, at its name, as information', () => {
		const src = wrap('Dim x As Long', 'Dim y As Long', 'y = 1', 'Debug.Print y');
		const found = expectDiagnostic(src, analyzeModule(src), 'unused-variable', {
			severity: 'information',
			span: 'x',
			message: "Local variable 'x' is declared but never used.",
		});
		expect(found.data?.removeDeclaration?.variableName).toBe('x');
	});

	it('offers to remove the whole line when the declaration stands alone on it', () => {
		const src = wrap('Dim x As Long', 'Debug.Print 1');
		const [found] = hits(src, 'unused-variable');
		const edit = found.data?.removeDeclaration?.edit;
		expect(edit).toBeDefined();
		expect(src.slice(edit!.span.start, edit!.span.end)).toBe('    Dim x As Long\n');
		expect(edit!.newText).toBe('');
		const actions = resolveDiagnosticCodeActions(src, { code: 'unused-variable', message: found.message, span: found.span, data: found.data });
		expect(actions.map((action) => action.title)).toContain("Remove unused declaration of 'x'");
	});

	it('removes only its own name from a Dim list', () => {
		const src = wrap('Dim a As Long, b As Long, c As Long', 'a = 1: c = a', 'Debug.Print c');
		const [found] = hits(src, 'unused-variable');
		expect(spanText(src, found)).toBe('b');
		const edit = found.data?.removeDeclaration?.edit;
		expect(src.slice(edit!.span.start, edit!.span.end)).toBe('b As Long, ');
		const last = wrap('Dim a As Long, b As Long', 'a = 1', 'Debug.Print a');
		const [lastFound] = hits(last, 'unused-variable');
		const lastEdit = lastFound.data?.removeDeclaration?.edit;
		expect(last.slice(lastEdit!.span.start, lastEdit!.span.end)).toBe(', b As Long');
	});

	it("removes a module variable's doc comment with it, and leaves a local's comment alone", () => {
		// Left behind, the comment documented the declaration that came next -
		// here a Sub, whose parameter the doc comment check then reported.
		const src = [
			'Option Explicit',
			"''' <summary>Rows read so far.</summary>",
			'Private m_rows As Collection',
			'Public Sub Go(ByVal sheet As Object)',
			"    ''' kept",
			'    Dim unused As Long',
			'    Debug.Print sheet.Name',
			'End Sub',
			'',
		].join('\n');
		const [moduleLevel, local] = hits(src, 'unused-variable');
		const edit = (found: typeof moduleLevel) => found.data!.removeDeclaration!.edit;
		expect(src.slice(edit(moduleLevel).span.start, edit(moduleLevel).span.end))
			.toBe("''' <summary>Rows read so far.</summary>\nPrivate m_rows As Collection\n");
		expect(src.slice(edit(local).span.start, edit(local).span.end)).toBe('    Dim unused As Long\n');
	});

	it('offers no removal when the declaration shares its line with a statement', () => {
		const src = wrap('Dim x As Long: Debug.Print 1');
		const [found] = hits(src, 'unused-variable');
		expect(found.data?.removeDeclaration).toBeUndefined();
	});

	it('flags module-private variables and constants, but not Public ones', () => {
		const src = [
			'Option Explicit',
			'Private m_count As Long',
			'Dim m_name As String',
			'Const LIMIT As Long = 10',
			'Private Const OTHER As Long = 11',
			'Public g_visible As Long',
			'Public Const SHARED As Long = 1',
			'Sub T()',
			'    Debug.Print OTHER',
			'End Sub',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src), 'unused-variable', [
			{ span: 'm_count', message: "Module-level variable 'm_count' is declared but never used." },
			{ span: 'm_name' },
			{ span: 'LIMIT', message: "Constant 'LIMIT' is declared but never used." },
		]);
	});

	it('flags a Static local and a local Const', () => {
		const src = wrap('Static calls As Long', 'Const RATE As Double = 0.5', 'Debug.Print 1');
		expectDiagnostics(src, analyzeModule(src), 'unused-variable', [{ span: 'calls' }, { span: 'RATE' }]);
	});

	it('stays quiet for a local read anywhere, in any position', () => {
		const src = wrap(
			'Dim a As Long, b As Long, c As Object, d(1 To 3) As Long, e As Long, f As Long',
			'Helper a',
			'If b > 1 Then Debug.Print 1',
			'Set c = Nothing',
			'Debug.Print c.Name',
			'd(1) = 2',
			'For e = 1 To 3: Next',
			'Debug.Print f',
		);
		expect(hits(src, 'unused-variable')).toHaveLength(0);
	});

	it('stays quiet when the only mention is inside an inactive #If arm', () => {
		const src = wrap('Dim x As Long', '#If False Then', 'Debug.Print x', '#End If');
		expect(hits(src, 'unused-variable')).toHaveLength(0);
	});

	it('does not count a member name or a named argument as a mention', () => {
		const src = wrap('Dim Name As String', 'Debug.Print obj.Name', 'Foo Name:=1');
		expectDiagnostic(src, analyzeModule(src), 'unused-variable', { span: 'Name' });
	});

	it('does not let a shadowing local count as a use of the module variable', () => {
		const src = [
			'Option Explicit',
			'Private total As Long',
			'Sub A()',
			'    Dim total As Long',
			'    total = 1',
			'    Debug.Print total',
			'End Sub',
			'Sub B(total As Long)',
			'    Debug.Print total',
			'End Sub',
		].join('\n');
		expectDiagnostic(src, analyzeModule(src), 'unused-variable', { span: 'total' });
	});

	it('skips WithEvents variables and declarations in inactive #If arms', () => {
		const src = [
			'Option Explicit',
			'Private WithEvents app As Application',
			'#If False Then',
			'Private gone As Long',
			'#End If',
			'Sub T()',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unused-variable', { moduleKind: 'class' })).toHaveLength(0);
	});

	it('skips a variable with a member attribute', () => {
		const src = [
			'Private m_default As Long',
			'Attribute m_default.VB_VarUserMemId = 0',
			'Sub T()',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unused-variable', { moduleKind: 'class' })).toHaveLength(0);
	});
});

describe('analyzeModule - variable-never-read', () => {
	it('flags a local that is only ever assigned', () => {
		const src = wrap('Dim x As Long', 'x = 1', 'x = 2');
		expectDiagnostic(src, analyzeModule(src), 'variable-never-read', {
			severity: 'information',
			span: 'x',
			message: "Variable 'x' is assigned but its value is never read.",
		});
		expect(hits(src, 'unused-variable')).toHaveLength(0);
	});

	it('flags a Set-only object variable and a module variable written by every procedure', () => {
		const src = [
			'Option Explicit',
			'Private last As String',
			'Sub A()',
			'    Dim o As Object',
			'    Set o = CreateObject("Scripting.Dictionary")',
			'    last = "a"',
			'End Sub',
			'Sub B()',
			'    last = "b"',
			'End Sub',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src), 'variable-never-read', [{ span: 'last' }, { span: 'o' }]);
	});

	it('treats x = x + 1, ReDim Preserve, a For counter and a ByRef pass as reads', () => {
		const src = wrap(
			'Dim a As Long, b() As Long, i As Long, c As Long, d As String',
			'a = a + 1',
			'ReDim b(1)',
			'ReDim Preserve b(2)',
			'For i = 1 To 3: Next',
			'Fill c',
			'Mid(d, 1, 1) = "x"',
		);
		expect(hits(src, 'variable-never-read')).toHaveLength(0);
	});

	it('treats an element write and a member write as reads of the variable', () => {
		const src = wrap('Dim arr(3) As Long, o As Object', 'arr(1) = 1', 'Set o = Nothing', 'o.Value = 2');
		expect(hits(src, 'variable-never-read')).toHaveLength(0);
	});

	it('never reports a constant as never read', () => {
		const src = wrap('Const A As Long = 1', 'Debug.Print 2');
		expect(hits(src, 'variable-never-read')).toHaveLength(0);
	});
});

describe('analyzeModule - unused-procedure', () => {
	it('flags a Private Sub, Function and Property nothing names', () => {
		const src = [
			'Option Explicit',
			'Private Sub Helper()',
			'End Sub',
			'Private Function Twice(n As Long) As Long',
			'    Twice = n * 2',
			'End Function',
			'Private Property Get Secret() As Long',
			'End Property',
			'Public Sub Main()',
			'End Sub',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src), 'unused-procedure', [
			{ severity: 'information', span: 'Helper', message: "Private Sub 'Helper' is never called." },
			{ span: 'Twice', message: "Private Function 'Twice' is never called." },
			{ span: 'Secret', message: "Private Property 'Secret' is never used." },
		]);
	});

	it('stays quiet for a Private procedure the module names anywhere', () => {
		const src = [
			'Private Sub A()',
			'End Sub',
			'Private Function B() As Long',
			'End Function',
			'Private Sub C()',
			'End Sub',
			'Private Sub D()',
			'End Sub',
			'Public Sub Main()',
			'    A',
			'    Debug.Print B()',
			'    Application.OnTime Now, "C"',
			'    Dim p As LongPtr: p = AddressOf D',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unused-procedure')).toHaveLength(0);
	});

	it('stays quiet when another module names the procedure in a string', () => {
		const target = 'Private Sub Refresh()\nEnd Sub\n';
		const caller = 'Sub Go()\n    Application.Run "Sheet1.Refresh"\nEnd Sub\n';
		const diags = analyzeProjectModule(target, [
			{ moduleName: 'Sheet1', source: target, type: 'document' },
			{ moduleName: 'Caller', source: caller },
		], 'Sheet1');
		expect(byCode(diags, 'unused-procedure')).toHaveLength(0);
		const alone = analyzeProjectModule(target, [
			{ moduleName: 'Sheet1', source: target, type: 'document' },
			{ moduleName: 'Caller', source: 'Sub Go()\nEnd Sub\n' },
		], 'Sheet1');
		expect(byCode(alone, 'unused-procedure')).toHaveLength(1);
	});

	it('never reports Public procedures', () => {
		const src = 'Public Sub Macro1()\nEnd Sub\nSub Macro2()\nEnd Sub\n';
		expect(hits(src, 'unused-procedure')).toHaveLength(0);
	});

	it('never reports event handlers, interface members or Auto_ macros', () => {
		const sheet = 'Private Sub Worksheet_Change(ByVal Target As Range)\nEnd Sub\n';
		expect(hits(sheet, 'unused-procedure', { moduleKind: 'document' })).toHaveLength(0);
		const cls = 'Implements IFoo\nPrivate Sub Class_Initialize()\nEnd Sub\nPrivate Sub IFoo_Bar()\nEnd Sub\n';
		expect(hits(cls, 'unused-procedure', { moduleKind: 'class' })).toHaveLength(0);
		const form = 'Private Sub OkButton_Click()\nEnd Sub\nPrivate Sub UserForm_Initialize()\nEnd Sub\n';
		expect(hits(form, 'unused-procedure', { moduleKind: 'userform' })).toHaveLength(0);
		const auto = 'Private Sub Auto_Open()\nEnd Sub\n';
		expect(hits(auto, 'unused-procedure')).toHaveLength(0);
	});

	it('still reports an underscore-named Private Sub in a standard module', () => {
		const src = 'Private Sub Get_Data()\nEnd Sub\n';
		expectDiagnostic(src, analyzeModule(src), 'unused-procedure', { span: 'Get_Data' });
	});

	it('never reports a procedure carrying a member attribute', () => {
		const src = 'Private Sub Hot()\nAttribute Hot.VB_ProcData.VB_Invoke_Func = "h\\n14"\nEnd Sub\n';
		expect(hits(src, 'unused-procedure')).toHaveLength(0);
	});

	it("never reports a Private procedure annotated with Rubberduck's '@EntryPoint", () => {
		const src = [
			'Option Explicit',
			'',
			"'@EntryPoint",
			"'@Description \"Procedure's description.\"",
			'Private Sub RunProcedure(ByVal control As Object)',
			'    Debug.Print TypeName(control)',
			'End Sub',
			'',
			"' @entrypoint(\"Ribbon callback\")",
			'Private Function GetLabel(ByVal control As Object) As String',
			'    GetLabel = TypeName(control)',
			'End Function',
			'',
			"'@ENTRYPOINT",
			"''' <summary>Exposed via CallByName.</summary>",
			'Private Property Get EntryProp() As Long',
			'    EntryProp = 1',
			'End Property',
			'',
			'Private Sub StillUnused()',
			'End Sub',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src), 'unused-procedure', [
			{ span: 'StillUnused', message: "Private Sub 'StillUnused' is never called." },
		]);
	});

	it("does not let '@EntryPoint cross a declaration, doc comment triple-apostrophe, or prefix match", () => {
		const src = [
			"'@EntryPoint",
			'Option Explicit',
			'Private Sub AfterOption()',
			'End Sub',
			'',
			"'''@EntryPoint",
			'Private Sub InDocComment()',
			'End Sub',
			'',
			"'@EntryPointExtra",
			'Private Sub PrefixOnly()',
			'End Sub',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src), 'unused-procedure', [
			{ span: 'AfterOption' },
			{ span: 'InDocComment' },
			{ span: 'PrefixOnly' },
		]);
	});

	it("never reports Private procedures with '@ExcelHotkey, '@DefaultMember, or '@Enumerator", () => {
		const src = [
			'Option Explicit',
			'',
			"'@ExcelHotkey(\"D\")",
			'Private Sub HotkeyMacro()',
			'End Sub',
			'',
			"'@DefaultMember",
			'Private Property Get Item(ByVal i As Long) As Variant',
			'    Item = i',
			'End Property',
			'',
			"'@Enumerator",
			'Private Function NewEnum() As Object',
			'    Set NewEnum = Nothing',
			'End Function',
		].join('\n');
		expect(hits(src, 'unused-procedure', { moduleKind: 'class' })).toHaveLength(0);
	});

	it("offers a quick fix to mark an unused Private procedure as '@EntryPoint", () => {
		const src = [
			'Option Explicit',
			'',
			'Private Sub RibbonCallback(ByVal control As Object)',
			'    Debug.Print TypeName(control)',
			'End Sub',
		].join('\n');
		const [found] = hits(src, 'unused-procedure');
		expect(found).toBeDefined();
		const actions = resolveDiagnosticCodeActions(src, {
			code: 'unused-procedure',
			message: found.message,
			span: found.span,
			data: found.data,
			includeSuppressionAction: true,
		});
		const mark = actions.find((a) => a.title === "Mark 'RibbonCallback' as '@EntryPoint");
		expect(mark).toBeDefined();
		const edit = mark!.edits[0];
		const updated = src.slice(0, edit.span.start) + edit.newText + src.slice(edit.span.end);
		expect(updated).toContain("'@EntryPoint\nPrivate Sub RibbonCallback");
		expect(hits(updated, 'unused-procedure')).toHaveLength(0);
	});

	it("honors Rubberduck '@Ignore and '@IgnoreModule without warning on unknown inspection names", () => {
		const src = [
			'Option Explicit',
			'',
			"'@Ignore ProcedureNotUsed, UseMeaningfulName",
			"'@Description \"Ribbon callback\"",
			'Private Sub IgnoredProc()',
			'End Sub',
			'',
			'Public Sub Main()',
			"    '@Ignore VariableNotUsed",
			'    Dim unusedLocal As Long',
			"    '@Ignore UseMeaningfulName",
			'    Dim stillUnused As Long',
			'End Sub',
		].join('\n');
		const filtered = filterDiagnosticsWithSuppressions(src, analyzeModule(src));
		const all = [...filtered.diagnostics, ...filtered.directiveDiagnostics];
		expect(byCode(all, 'unused-procedure')).toHaveLength(0);
		expect(byCode(all, 'analysis-suppression-directive')).toHaveLength(0);
		expectDiagnostics(src, all, 'unused-variable', [{ span: 'stillUnused' }]);

		const modIgnored = [
			"'@IgnoreModule ProcedureNotUsed, ImplicitByRefModifier",
			'Option Explicit',
			'Private Sub HelperA()',
			'End Sub',
			'Private Sub HelperB()',
			'End Sub',
		].join('\n');
		const modFiltered = filterDiagnosticsWithSuppressions(modIgnored, analyzeModule(modIgnored));
		const modAll = [...modFiltered.diagnostics, ...modFiltered.directiveDiagnostics];
		expect(byCode(modAll, 'unused-procedure')).toHaveLength(0);
		expect(byCode(modAll, 'analysis-suppression-directive')).toHaveLength(0);
	});

	it("attaches ''' doc comments and attachedCommentsStart across Rubberduck member annotations, not '@Folder", () => {
		const src = [
			"''' <summary>Module doc.</summary>",
			"'@Folder(\"App.Ribbon\")",
			'Option Explicit',
			'',
			"''' <summary>Runs the callback.</summary>",
			"'@EntryPoint",
			"'@Description \"Procedure's description.\"",
			'Private Sub RunProcedure()',
			'End Sub',
		].join('\n');
		expect(extractModuleHeaderDoc(src)?.summary).toBe('Module doc.');
		const procOffset = src.indexOf('Private Sub RunProcedure');
		expect(extractLeadingDoc(src, procOffset)?.summary).toBe('Runs the callback.');
		expect(attachedCommentsStart(src, procOffset)).toBe(src.indexOf("''' <summary>Runs the callback.</summary>"));
	});
});

describe('analyzeModule - unreachable-code', () => {
	it('flags the statements after Exit Sub up to the next label', () => {
		const src = [
			'Sub T()',
			'    On Error GoTo Fail',
			'    Debug.Print 1',
			'    Exit Sub',
			'    Debug.Print 2',
			'    Debug.Print 3',
			'Fail:',
			'    Resume Next',
			'End Sub',
		].join('\n');
		const found = expectDiagnostic(src, analyzeModule(src), 'unreachable-code', {
			severity: 'information',
			span: 'Debug.Print 2\n    Debug.Print 3',
			message: "Unreachable code after 'Exit Sub'.",
		});
		const edit = found.data?.removeUnreachableCode?.edit;
		expect(src.slice(edit!.span.start, edit!.span.end)).toBe('    Debug.Print 2\n    Debug.Print 3\n');
	});

	// A declaration is not run but names the variable for the whole procedure:
	// each body below runs in Excel 16.0 (issue #466, measured 2026-10-02).
	it('leaves a Dim, Static or Const out of what the fix deletes', () => {
		const body = (...lines: string[]): string => `Option Explicit\nPublic Function Main() As Variant\n${lines.map((line) => `    ${line}`).join('\n')}\nEnd Function\n`;
		expect(byCode(analyzeModule(body('GoTo Inside', 'Dim i As Long', 'For i = 1 To 2', 'Inside:', 'Next', 'Main = 1')), 'unreachable-code')).toEqual([]);
		const src = body('GoTo L', 'Main = 2', 'Const K = 3', 'Static s As Long', 'Main = 4', 'L:', 'Main = K + s');
		const found = byCode(analyzeModule(src), 'unreachable-code');
		expect(found.map((diag) => spanText(src, diag))).toEqual(['Main = 2', 'Main = 4']);
		for (const diag of found) {
			const edit = diag.data?.removeUnreachableCode?.edit;
			expect(src.slice(edit!.span.start, edit!.span.end)).toMatch(/^ {4}Main = [24]\n$/);
		}
		// A same-line declaration survives; a dead block containing one cannot be deleted.
		for (const lines of [
			['GoTo L', 'Dim k As Long: k = 9', 'L:', 'k = k + 1', 'Main = k'],
			['GoTo L', 'If True Then', '    Dim j As Long', 'End If', 'L:', 'j = 4', 'Main = j'],
		]) {
			const dead = byCode(analyzeModule(body(...lines)), 'unreachable-code');
			expect(dead, lines.join(' / ')).toHaveLength(1);
			const edit = dead[0].data?.removeUnreachableCode?.edit;
			if (lines[1].startsWith('Dim ')) {
				expect(edit).toBeDefined();
				const source = body(...lines);
				expect(source.slice(edit!.span.start, edit!.span.end)).toBe(': k = 9');
				expect(source.slice(0, edit!.span.start) + edit!.newText + source.slice(edit!.span.end))
					.toBe(body(...lines.map(line => line.replace(': k = 9', ''))));
			} else { expect(edit).toBeUndefined(); }
		}
	});

	it('flags after GoTo, Resume, End, Return, Exit Do and Exit For', () => {
		const src = [
			'Sub T()',
			'    Do',
			'        Exit Do',
			'        a = 1',
			'    Loop',
			'    For i = 1 To 2',
			'        Exit For',
			'        b = 1',
			'    Next',
			'    If x Then',
			'        GoTo Done',
			'        c = 1',
			'    ElseIf y Then',
			'        End',
			'        d = 1',
			'    Else',
			'        Resume Next',
			'        e = 1',
			'    End If',
			'    GoSub Sub1',
			'Done:',
			'    Exit Sub',
			'Sub1:',
			'    Return',
			'    f = 1',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unreachable-code').map((d) => spanText(src, d))).toEqual(['a = 1', 'b = 1', 'c = 1', 'd = 1', 'e = 1', 'f = 1']);
	});

	it('stays quiet across a Case arm, a line number and a #If', () => {
		const src = [
			'Sub T()',
			'    Select Case x',
			'        Case 1: Exit Sub',
			'        Case 2: Debug.Print 2',
			'    End Select',
			'    Exit Sub',
			'10  Debug.Print 3',
			'    Exit Sub',
			'#If DEBUGGING Then',
			'    Debug.Print 4',
			'#End If',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unreachable-code')).toHaveLength(0);
	});

	it('does not treat a single-line If with Exit as unconditional', () => {
		const src = wrap('If x Then Exit Sub', 'Debug.Print 1');
		expect(hits(src, 'unreachable-code')).toHaveLength(0);
	});

	it('flags a whole block that follows an exit, unless a label inside it can be reached', () => {
		const dead = [
			'Sub T()',
			'    Exit Sub',
			'    If x Then',
			'        y = 1',
			'    End If',
			'End Sub',
		].join('\n');
		expectDiagnostic(dead, analyzeModule(dead), 'unreachable-code', { span: 'If x Then\n        y = 1\n    End If' });
		const reached = [
			'Sub T()',
			'    GoTo Inside',
			'    If x Then',
			'Inside:',
			'        y = 1',
			'    End If',
			'End Sub',
		].join('\n');
		expect(hits(reached, 'unreachable-code')).toHaveLength(0);
	});

	it('stays quiet for Exit Sub as the last statement of a block or a procedure', () => {
		const src = wrap('If x Then', '    Exit Sub', 'End If', 'Debug.Print 1', 'Exit Sub');
		expect(hits(src, 'unreachable-code')).toHaveLength(0);
	});

	it('reads what a single-line If runs after a colon as conditional (MS-VBAL 5.4.2.9)', () => {
		// Every statement to the end of the line is in the If's Then or Else
		// list, so the Exit runs only with that branch.
		const cases = [
			wrap('If x Then y = 1: Exit Sub', 'Debug.Print 1'),
			wrap('If x Then: Exit Sub', 'Debug.Print 1'),
			wrap('If x Then y = 1 Else y = 2: Exit Sub', 'Debug.Print 1'),
			wrap('If x Then y = 1: Exit Sub Else y = 3', 'Debug.Print 1'),
			wrap('If x Then y = 1: GoTo Done', 'Debug.Print 1', 'Done:'),
			// As a user reported it.
			'Public Function ACCT(ByVal conn As Object) As Variant\n' +
			'    If conn Is Nothing Then ACCT = CVErr(xlErrNA): Exit Function\n' +
			'    ACCT = conn.Execute("select 1").Fields(0).Value\n' +
			'End Function\n',
		];
		for (const src of cases) {
			expect(hits(src, 'unreachable-code'), src).toHaveLength(0);
		}
	});

	it('still flags code after an Exit Sub on the line below If x Then:', () => {
		// `If x Then:` is a whole single-line If, so the Exit Sub under it runs every time.
		const src = wrap('If x Then:', 'Exit Sub', 'Debug.Print 1');
		expectDiagnostic(src, analyzeModule(src), 'unreachable-code', { span: 'Debug.Print 1' });
	});

	it('closes the block If at a one-word EndIf, which the VBE reads as End If (issue #88)', () => {
		const src = wrap('Dim x As Long', 'If x = 1 Then', '    Exit Sub', 'EndIf', 'x = 2');
		expect(hits(src, 'unreachable-code')).toHaveLength(0);
	});
});

describe('analyzeModule - unused-label', () => {
	function applyEdit(source: string, edit: { span: { start: number; end: number }; newText: string }): string {
		return source.slice(0, edit.span.start) + edit.newText + source.slice(edit.span.end);
	}

	it('flags a lingering named label as information with an unnecessary quick fix', () => {
		const src = [
			'Option Explicit',
			'Private Sub Test()',
			'    Dim ThisItem As Double',
			'    ThisItem = 3.14',
			'    If ThisItem > 0 Then',
			'        Exit Sub',
			'    End If',
			'Done:',
			'End Sub',
			'',
		].join('\n');
		const found = expectDiagnostic(src, analyzeModule(src), 'unused-label', {
			severity: 'information',
			span: 'Done:',
			message: "Label 'Done' is declared but never used.",
		});
		expect(found.data?.removeLabel?.labelName).toBe('Done');
		const actions = resolveDiagnosticCodeActions(src, {
			code: 'unused-label',
			message: found.message,
			span: found.span,
			data: found.data,
			includeSuppressionAction: true,
		});
		const remove = actions.find((action) => action.title === "Remove unused label 'Done'");
		expect(remove).toBeDefined();
		expect(remove!.isPreferred).toBe(true);
		const updated = applyEdit(src, remove!.edits[0]);
		expect(updated).not.toContain('Done:');
		expect(hits(updated, 'unused-label')).toHaveLength(0);
	});

	it('removes only the label when it shares a line with a statement, comment, or line number', () => {
		const sameLineStmt = 'Sub T()\n    Done: Exit Sub\nEnd Sub\n';
		const [stmtDiag] = hits(sameLineStmt, 'unused-label');
		expect(spanText(sameLineStmt, stmtDiag)).toBe('Done:');
		expect(applyEdit(sameLineStmt, stmtDiag.data!.removeLabel!.edit)).toBe('Sub T()\n    Exit Sub\nEnd Sub\n');

		const sameLineComment = "Sub T()\nDone: ' cleanup\nEnd Sub\n";
		const [commentDiag] = hits(sameLineComment, 'unused-label');
		expect(applyEdit(sameLineComment, commentDiag.data!.removeLabel!.edit)).toBe("Sub T()\n' cleanup\nEnd Sub\n");

		const numberedOnly = 'Sub T()\n10 Done:\nEnd Sub\n';
		const [numOnlyDiag] = hits(numberedOnly, 'unused-label');
		expect(spanText(numberedOnly, numOnlyDiag)).toBe('Done:');
		expect(applyEdit(numberedOnly, numOnlyDiag.data!.removeLabel!.edit)).toBe('Sub T()\n10\nEnd Sub\n');

		const numberedStmt = 'Sub T()\n10 Done: Exit Sub\nEnd Sub\n';
		const [numStmtDiag] = hits(numberedStmt, 'unused-label');
		expect(spanText(numberedStmt, numStmtDiag)).toBe('Done:');
		expect(applyEdit(numberedStmt, numStmtDiag.data!.removeLabel!.edit)).toBe('Sub T()\n10 Exit Sub\nEnd Sub\n');

		const suffixed = 'Sub T()\nL1$:\nEnd Sub\n';
		const [suffixDiag] = hits(suffixed, 'unused-label');
		expect(spanText(suffixed, suffixDiag)).toBe('L1$:');
		expect(applyEdit(suffixed, suffixDiag.data!.removeLabel!.edit)).toBe('Sub T()\nEnd Sub\n');

		const crlfStandalone = 'Sub T()\r\n    Done:\r\nEnd Sub\r\n';
		const [crlfDiag] = hits(crlfStandalone, 'unused-label');
		expect(applyEdit(crlfStandalone, crlfDiag.data!.removeLabel!.edit)).toBe('Sub T()\r\nEnd Sub\r\n');
	});

	it('offers no quick fix when a label line ends directly in a line continuation', () => {
		const src = 'Sub T()\nDone: _\n    Exit Sub\nEnd Sub\n';
		const [found] = hits(src, 'unused-label');
		expect(found).toBeDefined();
		expect(found.data?.removeLabel).toBeUndefined();
	});

	it('stays quiet for every VBA branch and error-handler reference form', () => {
		const src = [
			'Option Explicit',
			'Sub T(ByVal n As Long)',
			'    On Error GoTo ErrHandler',
			'    On Local Error GoTo LocalErr',
			'    If n = 1 Then GoTo SingleIf',
			'    If n = 2 Then GoTo IfThen Else GoTo IfElse',
			'    If n = 3 Then On n GoTo MultiA, MultiB',
			'    If n = 4 Then Debug.Print n: GoTo ColonTail',
			'    GoSub SubRoutine',
			'    On n GoTo JumpA, JumpB',
			'    On n GoSub SubA, SubB',
			'    GoTo caseInsensitive',
			'    GoTo Suffixed$',
			'    Exit Sub',
			'ErrHandler:',
			'    Resume ResumeTarget',
			'LocalErr:',
			'SingleIf:',
			'IfThen:',
			'IfElse:',
			'MultiA:',
			'MultiB:',
			'ColonTail:',
			'SubRoutine:',
			'    Return',
			'JumpA:',
			'JumpB:',
			'SubA:',
			'SubB:',
			'CaseInsensitive:',
			'Suffixed$:',
			'ResumeTarget:',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unused-label')).toHaveLength(0);
	});

	it('ignores numeric line numbers even when unreferenced, while still checking named labels on numbered lines', () => {
		const numberedOnly = [
			'Option Explicit',
			'Sub T()',
			'10  Debug.Print 1',
			'20  Debug.Print 2',
			'30:',
			'End Sub',
		].join('\n');
		expect(hits(numberedOnly, 'unused-label')).toHaveLength(0);

		const mixed = [
			'Option Explicit',
			'Sub T()',
			'    GoTo 10',
			'10 UnusedName: Debug.Print 1',
			'End Sub',
		].join('\n');
		expectDiagnostics(mixed, analyzeModule(mixed), 'unused-label', [
			{ span: 'UnusedName:', message: "Label 'UnusedName' is declared but never used." },
		]);
	});

	it('isolates label usage per procedure', () => {
		const src = [
			'Sub A()',
			'    GoTo Done',
			'Done:',
			'End Sub',
			'Sub B()',
			'Done:',
			'End Sub',
		].join('\n');
		const found = hits(src, 'unused-label');
		expect(found).toHaveLength(1);
		expect(found[0].span.start).toBeGreaterThan(src.indexOf('Sub B()'));
	});

	it('handles #If branches without false positives on cross-platform targets', () => {
		const usedInInactive = [
			'Sub T()',
			'#If Mac Then',
			'    GoTo Done',
			'#End If',
			'Done:',
			'End Sub',
		].join('\n');
		expect(hits(usedInInactive, 'unused-label')).toHaveLength(0);

		const declaredInInactive = [
			'Sub T()',
			'#If False Then',
			'InactiveOnly:',
			'#End If',
			'End Sub',
		].join('\n');
		expect(hits(declaredInInactive, 'unused-label')).toHaveLength(0);

		const mutuallyExclusive = [
			'Sub T()',
			'#If Win64 Then',
			'Done:',
			'#Else',
			'    GoTo Done',
			'#End If',
			'End Sub',
		].join('\n');
		expectDiagnostics(mutuallyExclusive, analyzeModule(mutuallyExclusive), 'unused-label', [
			{ span: 'Done:' },
		]);
	});

	it('supports XLIDE suppression directives, Rubberduck LineLabelNotUsed, and severity override off', () => {
		const src = [
			'Option Explicit',
			'Sub T()',
			"    ' @xlide-analysis-disable-next-line unused-label",
			'First:',
			"    '@Ignore LineLabelNotUsed",
			'Second:',
			'Third:',
			'End Sub',
		].join('\n');
		const filtered = filterDiagnosticsWithSuppressions(src, analyzeModule(src));
		expect(filtered.directiveDiagnostics).toHaveLength(0);
		expectDiagnostics(src, filtered.diagnostics, 'unused-label', [{ span: 'Third:' }]);

		const modIgnored = [
			"'@IgnoreModule LineLabelNotUsed",
			'Option Explicit',
			'Sub T()',
			'Done:',
			'End Sub',
		].join('\n');
		const modFiltered = filterDiagnosticsWithSuppressions(modIgnored, analyzeModule(modIgnored));
		expect(byCode(modFiltered.diagnostics, 'unused-label')).toHaveLength(0);

		expect(hits(src, 'unused-label', { severityOverrides: { 'unused-label': 'off' } })).toHaveLength(0);
	});
});

describe('analyzeModule - unused-parameter', () => {
	it('flags an unreferenced parameter in Function, Sub, Optional, and ParamArray procedures as information', () => {
		const src = [
			'Option Explicit',
			'Public Function Test(p1 As Long, p2 As Long) As Variant',
			'    Test = DoSomething(p1)',
			'End Function',
			'Private Sub Work(ByVal usedArg As String, Optional ByVal spare As Long = 0, ParamArray rest() As Variant)',
			'    Debug.Print usedArg',
			'End Sub',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src), 'unused-parameter', [
			{ span: 'p2', severity: 'information', message: "Parameter 'p2' is declared but never used." },
			{ span: 'spare', severity: 'information', message: "Parameter 'spare' is declared but never used." },
			{ span: 'rest', severity: 'information', message: "Parameter 'rest' is declared but never used." },
		]);
	});

	it('does not count member access or named argument labels as parameter uses', () => {
		const src = [
			'Option Explicit',
			'Sub Demo(Name As String, Target As Object)',
			'    Debug.Print Target.Name',
			'    Helper Name:="ok"',
			'End Sub',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src), 'unused-parameter', [{ span: 'Name' }]);
	});

	it('counts ByRef writes, reads, array indexing, and inactive #If arm references as uses', () => {
		const src = [
			'Option Explicit',
			'Sub Fill(ByRef outVal As Long, ByRef outObj As Object, arr() As Long, ByVal macOnly As Long)',
			'    outVal = 42',
			'    Set outObj = Nothing',
			'    arr(0) = 1',
			'#If False Then',
			'    Debug.Print macOnly',
			'#End If',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unused-parameter')).toHaveLength(0);
	});

	it('does not treat a restated #If alternative procedure header as a body use', () => {
		const unusedInAlt = [
			'Option Explicit',
			'#If VBA7 Then',
			'Public Sub ApiWrap(ByVal ptr As LongPtr, ByVal unusedFlag As Long)',
			'#Else',
			'Public Sub ApiWrap(ByVal ptr As Long, ByVal unusedFlag As Long)',
			'#End If',
			'    Debug.Print ptr',
			'End Sub',
		].join('\n');
		expectDiagnostics(unusedInAlt, analyzeModule(unusedInAlt), 'unused-parameter', [
			{ span: 'unusedFlag' },
		]);
	});

	it('skips Declare statements, empty procedures, comment-only stubs, and Err.Raise-only stubs', () => {
		const src = [
			'Option Explicit',
			'Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)',
			'Public Sub EmptyStub(ByVal x As Long)',
			'End Sub',
			'Public Sub CommentOnlyStub(ByVal y As Long)',
			"    ' TODO: implement",
			'End Sub',
			'Public Sub RaiseStub(ByVal z As Long)',
			'    Err.Raise 445, , "Not implemented"',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unused-parameter')).toHaveLength(0);
	});

	it('skips interface modules, Implements members, WithEvents handlers, and host or form control events', () => {
		const ifaceSrc = [
			'Option Explicit',
			'Public Sub Execute(ByVal payload As String)',
			'    Debug.Print "contract default"',
			'End Sub',
		].join('\n');
		expect(
			hits(ifaceSrc, 'unused-parameter', {
				moduleName: 'ICommand',
				moduleKind: 'class',
				implementedInterfaces: new Set(['icommand']),
			}),
		).toHaveLength(0);

		const classSrc = [
			'Option Explicit',
			'Implements ICommand',
			'Private WithEvents mApp As Application',
			'Private Sub ICommand_Execute(ByVal payload As String)',
			'    Debug.Print "handled"',
			'End Sub',
			'Private Sub mApp_SheetActivate(ByVal Sh As Object)',
			'    Debug.Print "activated"',
			'End Sub',
			'Private Sub Process_Order(ByVal orderId As Long, ByVal unusedTag As String)',
			'    Debug.Print orderId',
			'End Sub',
		].join('\n');
		expectDiagnostics(classSrc, analyzeModule(classSrc, { moduleKind: 'class' }), 'unused-parameter', [
			{ span: 'unusedTag' },
		]);

		const docAndFormSrc = [
			'Option Explicit',
			'Private Sub Worksheet_Change(ByVal Target As Range)',
			'    Debug.Print "changed"',
			'End Sub',
			'Private Sub CommandButton1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)',
			'    Debug.Print KeyCode',
			'End Sub',
		].join('\n');
		expect(hits(docAndFormSrc, 'unused-parameter', { moduleKind: 'userform' })).toHaveLength(0);
		expect(hits(docAndFormSrc, 'unused-parameter', { moduleKind: 'document' })).toHaveLength(0);

		// Access Forms, Access Reports, and VB6 designer forms/controls (often class-typed)
		const accessFormSrc = [
			'Option Explicit',
			'Private Sub Form_Open(Cancel As Integer)',
			'    Debug.Print "open"',
			'End Sub',
			'Private Sub Report_NoData(Cancel As Integer)',
			'    Debug.Print "nodata"',
			'End Sub',
			'Private Sub Detail_Format(Cancel As Integer, FormatCount As Integer)',
			'    Debug.Print "format"',
			'End Sub',
			'Private Sub txtCustomer_BeforeUpdate(Cancel As Integer)',
			'    Debug.Print "before update"',
			'End Sub',
		].join('\n');
		expect(
			hits(accessFormSrc, 'unused-parameter', {
				moduleName: 'Form_Customers',
				moduleKind: 'class',
				designerClass: 'Access.Form',
				implicitMembers: [{ name: 'txtCustomer', type: 'Access.TextBox' }],
			}),
		).toHaveLength(0);
		// Even without designerClass, Form_/Report_/Detail_ handlers and explicit implicitMembers stay quiet.
		expect(
			hits(accessFormSrc, 'unused-parameter', {
				moduleKind: 'class',
				implicitMembers: [{ name: 'txtCustomer', type: 'Access.TextBox' }],
			}),
		).toHaveLength(0);
	});

	it('flags dead assignments to ByVal parameters as variable-never-read, while leaving ByRef writes quiet', () => {
		const src = [
			'Option Explicit',
			'Public Sub Mutate(ByVal deadVal As Long, ByVal readAfter As Long, ByVal readInRhs As Long, ByRef outRef As Long, implicitRef As Long)',
			'    deadVal = 1',
			'    readAfter = 2',
			'    Debug.Print readAfter',
			'    readInRhs = readInRhs + 1',
			'    outRef = 3',
			'    implicitRef = 4',
			'End Sub',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src), 'variable-never-read', [
			{
				span: 'deadVal',
				severity: 'information',
				message: "ByVal parameter 'deadVal' is assigned but its value is never read.",
			},
		]);
		expect(hits(src, 'unused-parameter')).toHaveLength(0);
	});

	it('skips AddressOf callbacks, @EntryPoint procedures, and Office RibbonX callbacks', () => {
		const src = [
			'Option Explicit',
			'Public Sub StartEnum()',
			'    EnumWindows AddressOf EnumWindowsProc, 0',
			'End Sub',
			'Public Function EnumWindowsProc(ByVal hwnd As LongPtr, ByVal lParam As LongPtr) As Long',
			'    Debug.Print hwnd',
			'    EnumWindowsProc = 1',
			'End Function',
			"'@EntryPoint",
			'Public Sub ExternalCallback(ByVal arg1 As Variant)',
			'    Debug.Print "invoked"',
			'End Sub',
			'Public Sub OnRibbonClick(ByVal control As IRibbonControl)',
			'    Debug.Print "clicked"',
			'End Sub',
			'Public Sub OnRibbonLoad(ByVal ribbon As Office.IRibbonUI)',
			'    Debug.Print "loaded"',
			'End Sub',
		].join('\n');
		expect(hits(src, 'unused-parameter')).toHaveLength(0);
	});

	it('skips paired Property index parameters used by a sibling accessor, while flagging unused value or universally unused index parameters', () => {
		const src = [
			'Option Explicit',
			'Private m_grid(1 To 10, 1 To 10) As Variant',
			'Private m_lastRow As Long',
			'Public Property Get Cell(ByVal row As Long, ByVal col As Long) As Variant',
			'    Cell = m_grid(row, col)',
			'End Property',
			'Public Property Let Cell(ByVal row As Long, ByVal col As Long, ByVal rhs As Variant)',
			'    m_lastRow = row',
			'    m_grid(row, 1) = rhs',
			'End Property',
			'Public Property Get Orphan(ByVal idx As Long, ByVal neverUsed As Long) As Long',
			'    Orphan = idx',
			'End Property',
			'Public Property Let Orphan(ByVal idx As Long, ByVal neverUsed As Long, ByVal val As Long)',
			'    m_lastRow = idx',
			'End Property',
		].join('\n');
		expectDiagnostics(src, analyzeModule(src, { moduleKind: 'class' }), 'unused-parameter', [
			{ span: 'neverUsed' },
			{ span: 'neverUsed' },
			{ span: 'val' },
		]);
	});

	it('honors Rubberduck ParameterNotUsed, XLIDE directives on multi-line headers, and severity override off', () => {
		const src = [
			'Option Explicit',
			"'@Ignore ParameterNotUsed",
			'Public Sub IgnoredSingle(ByVal a As Long)',
			'    Debug.Print 1',
			'End Sub',
			"'@Ignore ParameterNotUsed",
			'Public Sub IgnoredMulti( _',
			'    ByVal a As Long, _',
			'    ByVal b As Long)',
			'    Debug.Print a',
			'End Sub',
			"' @xlide-analysis-disable-next-line unused-parameter",
			'Public Sub IgnoredDirective(ByVal c As Long)',
			'    Debug.Print 1',
			'End Sub',
			'Public Sub Reported(ByVal d As Long)',
			'    Debug.Print 1',
			'End Sub',
		].join('\n');
		const filtered = filterDiagnosticsWithSuppressions(src, analyzeModule(src));
		expect(filtered.directiveDiagnostics).toHaveLength(0);
		expectDiagnostics(src, filtered.diagnostics, 'unused-parameter', [{ span: 'd' }]);

		const modIgnored = [
			"'@IgnoreModule ParameterNotUsed",
			'Option Explicit',
			'Public Sub Reported(ByVal d As Long)',
			'    Debug.Print 1',
			'End Sub',
		].join('\n');
		const modFiltered = filterDiagnosticsWithSuppressions(modIgnored, analyzeModule(modIgnored));
		expect(byCode(modFiltered.diagnostics, 'unused-parameter')).toHaveLength(0);

		expect(hits(src, 'unused-parameter', { severityOverrides: { 'unused-parameter': 'off' } })).toHaveLength(0);
	});
});
