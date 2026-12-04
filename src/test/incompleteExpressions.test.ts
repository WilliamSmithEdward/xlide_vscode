// An expression with a part missing, in a real VS Code (issue #1732): each
// line the VBE refuses is reported on its operator, the lines it compiles are
// not, and a finding goes when the line is finished.
// tests/analyzer/diagnostics/incompleteExpression1732.test.ts has the
// measured cases.

import * as assert from 'node:assert/strict';
import * as vscode from 'vscode';
import { activate, closeAllEditors, open, until, writeModule } from './support';

const errorsOf = (document: vscode.TextDocument) => vscode.languages.getDiagnostics(document.uri)
	.filter((one) => one.severity === vscode.DiagnosticSeverity.Error)
	.sort((a, b) => a.range.start.compareTo(b.range.start));

suite('Incomplete expressions', () => {
	suiteSetup(async () => {
		await activate();
	});

	teardown(async () => {
		await closeAllEditors();
	});

	test('an operator with no operand is reported where it stands (#1732)', async () => {
		const lines = [
			'Option Explicit',
			'Private Const K As Long = 1 +',
			'Public Sub Main()',
			'    Dim n As Long, i As Long',
			'    Debug.Print 1 +',
			'    n = 1 -',
			'    If n > Then n = 1',
			'    n = (1 *)',
			'    n = Abs(1 +)',
			'    For i = 1 + To 3',
			'    Next',
			'    Do',
			'    Loop Until n >',
			'    n = -1 + (+2)',
			'    If n = -1 GoTo Done',
			'    Select Case n',
			'    Case = 3',
			'    End Select',
			'Done:',
			'End Sub',
		];
		const document = await open(await writeModule('IncompleteExpressions', [...lines, ''].join('\r\n')));
		const expected = [
			[1, '+', 'unexpected-declaration-token'], [4, '+', 'invalid-expression-syntax'], [5, '-', 'invalid-expression-syntax'],
			[6, '>', 'invalid-expression-syntax'], [7, '*', 'invalid-expression-syntax'], [8, '+', 'invalid-expression-syntax'],
			[9, '+', 'invalid-expression-syntax'], [12, '>', 'invalid-expression-syntax'],
		];
		const found = await until(
			() => (errorsOf(document).length >= expected.length ? errorsOf(document) : undefined),
			'each incomplete line should be reported',
		);
		assert.deepEqual(found.map((one) => [one.range.start.line, document.getText(one.range), one.code]), expected);
	});

	test('the finding goes when the line is finished (#1732)', async () => {
		const lines = ['Option Explicit', 'Public Sub Main()', '    Dim n As Long', '    n = 1 +', 'End Sub'];
		const document = await open(await writeModule('IncompleteTyping', [...lines, ''].join('\r\n')));
		const found = await until(() => errorsOf(document)[0], 'the trailing + should be reported');
		assert.equal(found.code, 'invalid-expression-syntax');
		assert.equal(document.getText(found.range), '+');
		const edit = new vscode.WorkspaceEdit();
		edit.insert(document.uri, new vscode.Position(3, lines[3].length), ' 2');
		assert.ok(await vscode.workspace.applyEdit(edit), 'the edit should apply');
		await until(() => (errorsOf(document).length === 0 ? true : undefined), 'the finding should clear once the line is whole');
	});
});
