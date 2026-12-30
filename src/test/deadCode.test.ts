// The dead-code rules through live diagnostics in a real VS Code: the
// findings arrive as Information with the Unnecessary tag, and the quick fix
// the rule attaches is offered where the finding is.

import * as assert from 'node:assert/strict';
import * as vscode from 'vscode';
import { activate, closeAllEditors, open, until, writeModule } from './support';

suite('Dead code diagnostics', () => {
	suiteSetup(async () => {
		await activate();
	});

	teardown(async () => {
		await closeAllEditors();
	});

	test('reports an unused variable, an unused parameter, an uncalled Private Sub, unreachable code and an unused label as faded information', async () => {
		const uri = await writeModule('DeadProbe', [
			'Option Explicit',
			'',
			'Private Sub Helper()',
			'End Sub',
			'',
			'Public Sub Main(ByVal unusedParam As Long)',
			'    Dim unused As Long',
			'    Exit Sub',
			'    Debug.Print 1',
			'Done:',
			'End Sub',
			'',
		].join('\r\n'));
		const document = await open(uri);

		const diagnostics = await until(() => {
			const found = vscode.languages.getDiagnostics(document.uri)
				.filter((d) => typeof d.code === 'string' && ['unused-variable', 'unused-parameter', 'unused-procedure', 'unreachable-code', 'unused-label'].includes(d.code));
			return found.length === 5 ? found : undefined;
		}, 'the five dead-code findings should be published');

		for (const diagnostic of diagnostics) {
			assert.equal(diagnostic.severity, vscode.DiagnosticSeverity.Information, String(diagnostic.code));
			assert.deepEqual(diagnostic.tags, [vscode.DiagnosticTag.Unnecessary], String(diagnostic.code));
		}
		const byCode = new Map(diagnostics.map((d) => [d.code as string, d]));
		assert.equal(document.getText(byCode.get('unused-variable')!.range), 'unused');
		assert.equal(document.getText(byCode.get('unused-parameter')!.range), 'unusedParam');
		assert.equal(document.getText(byCode.get('unused-procedure')!.range), 'Helper');
		assert.equal(document.getText(byCode.get('unreachable-code')!.range), 'Debug.Print 1');
		assert.equal(document.getText(byCode.get('unused-label')!.range), 'Done:');

		const actions = await vscode.commands.executeCommand<vscode.CodeAction[]>(
			'vscode.executeCodeActionProvider', document.uri, byCode.get('unused-variable')!.range,
		) ?? [];
		assert.ok(
			actions.some((action) => action.title === "Remove unused declaration of 'unused'"),
			`quick fixes offered: ${actions.map((action) => action.title).join(', ')}`,
		);
	});
});
