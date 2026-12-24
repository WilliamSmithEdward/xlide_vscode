// Quick fixes applied in a real VS Code (issues #1722 to #1725): the fix is
// taken from the code action the editor is given, applied as the editor
// applies it, and the module is read back. Each result here is one the VBE
// compiles; tests/analyzer/quickFixAudit187.test.ts has the measured cases.

import * as assert from 'node:assert/strict';
import * as vscode from 'vscode';
import { activate, closeAllEditors, open, until, writeModule } from './support';

const HELPERS = [
	'Private Sub Helper(ByVal a As Long, ByVal b As Long)',
	'End Sub',
];

/** Applies the titled fix for the first finding of `code` and returns the module's text. */
async function applyFix(moduleName: string, lines: string[], code: string, title: string): Promise<string> {
	const document = await open(await writeModule(moduleName, [...lines, ''].join('\r\n')));
	const diagnostic = await until(
		() => vscode.languages.getDiagnostics(document.uri).find((one) => one.code === code),
		`${code} should be reported`,
	);
	const actions = await vscode.commands.executeCommand<vscode.CodeAction[]>(
		'vscode.executeCodeActionProvider', document.uri, diagnostic.range, vscode.CodeActionKind.QuickFix.value,
	) ?? [];
	const fix = actions.find((one) => one.title === title);
	assert.ok(fix?.edit, `quick fixes offered: ${actions.map((one) => one.title).join(', ')}`);
	assert.ok(await vscode.workspace.applyEdit(fix.edit), 'the edit should apply');
	await until(
		() => vscode.languages.getDiagnostics(document.uri).every((one) => one.code !== code) || undefined,
		`${code} should clear once the fix is applied`,
	);
	return document.getText();
}

suite('Quick fix results', () => {
	suiteSetup(async () => {
		await activate();
	});

	teardown(async () => {
		await closeAllEditors();
	});

	test('Add Set goes before the assignment inside a one-line If (#1722)', async () => {
		const text = await applyFix('QuickFixSet', [
			'Option Explicit',
			'Public Sub Main()',
			'    Dim c As Collection',
			'    If True Then c = New Collection',
			'End Sub',
		], 'set-required', 'Add Set to object assignment');
		assert.equal(text.split('\r\n')[3], '    If True Then Set c = New Collection');
	});

	test('Add parentheses closes after a continued argument list (#1723)', async () => {
		const text = await applyFix('QuickFixParens', [
			'Option Explicit',
			...HELPERS,
			'Public Sub Main()',
			'    Call Helper 1, _',
			'        2',
			'End Sub',
		], 'call-requires-parens', 'Add parentheses to Call argument list');
		assert.deepEqual(text.split('\r\n').slice(4, 6), ['    Call Helper(1, _', '        2)']);
	});

	test("Insert 'End Sub' closes the procedure before the next one (#1724)", async () => {
		const text = await applyFix('QuickFixCloser', [
			'Option Explicit',
			'Public Sub Main()',
			'    Debug.Print 1',
			'',
			'Public Sub Other()',
			'    Debug.Print 2',
			'End Sub',
		], 'missing-block-closer', "Insert 'End Sub'");
		assert.deepEqual(text.split('\r\n').slice(1, 7), [
			'Public Sub Main()', '    Debug.Print 1', 'End Sub', '', 'Public Sub Other()', '    Debug.Print 2',
		]);
	});

	test('Split declaration initializer writes Set for an object (#1725)', async () => {
		const text = await applyFix('QuickFixSplit', [
			'Option Explicit',
			'Public Sub Main()',
			'    Dim c As Collection = New Collection',
			'    Debug.Print c.Count',
			'End Sub',
		], 'dim-initializer', 'Split declaration initializer');
		assert.deepEqual(text.split('\r\n').slice(2, 4), ['    Dim c As Collection', '    Set c = New Collection']);
		assert.deepEqual(
			vscode.languages.getDiagnostics(vscode.window.activeTextEditor!.document.uri).filter((one) => one.code === 'set-required'), [],
			'the result needs no second fix',
		);
	});

	test('Add parentheses is offered for a Call inside a one-line If (#1726)', async () => {
		const text = await applyFix('QuickFixIfCall', [
			'Option Explicit',
			...HELPERS,
			'Public Sub Main()',
			'    If True Then Call Helper 1, 2',
			'End Sub',
		], 'call-requires-parens', 'Add parentheses to Call argument list');
		assert.equal(text.split('\r\n')[4], '    If True Then Call Helper(1, 2)');
		assert.deepEqual(
			vscode.languages.getDiagnostics(vscode.window.activeTextEditor!.document.uri)
				.filter((one) => one.severity === vscode.DiagnosticSeverity.Error).map((one) => one.code), [],
			'nothing else is reported on the line',
		);
	});

	test('a Sub closed with End Function is an error, and the fix swaps the closer (#1726)', async () => {
		const lines = ['Option Explicit', 'Public Sub Main()', '    Debug.Print 1', 'End Function'];
		const document = await open(await writeModule('QuickFixCloserWord', [...lines, ''].join('\r\n')));
		const diagnostic = await until(
			() => vscode.languages.getDiagnostics(document.uri).find((one) => one.code === 'mismatched-end-keyword'),
			'the wrong closer should be reported',
		);
		assert.equal(diagnostic.severity, vscode.DiagnosticSeverity.Error);
		assert.match(diagnostic.message, /This is a VBE compile error: Expected End Sub\./);
		await closeAllEditors();
		const text = await applyFix('QuickFixCloserWord', lines, 'mismatched-end-keyword', "Replace 'End Function' with 'End Sub'");
		assert.equal(text.split('\r\n')[3], 'End Sub');
	});

	test('Declare variable stays inside a procedure written on one line (#1726)', async () => {
		const text = await applyFix('QuickFixOneLine', [
			'Option Explicit',
			'Public Sub Main(): oneLineTotal = 5: Debug.Print oneLineTotal: End Sub',
		], 'undeclared-variable', "Declare 'oneLineTotal' As Long in this procedure");
		assert.equal(text.split('\r\n')[1], 'Public Sub Main(): Dim oneLineTotal As Long: oneLineTotal = 5: Debug.Print oneLineTotal: End Sub');
	});
});
