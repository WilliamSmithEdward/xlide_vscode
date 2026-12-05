// Issue #1748: hover shows each parameter as the declaration wrote it,
// ByVal or ByRef included, in the declaring module and in every other.

import { describe, expect, it } from 'vitest';
import { resolveHover } from '../../src/analyzer/hover/resolveHover';
import { resolveSignatureHelp, type SignatureHelpContext } from '../../src/analyzer/signature/signatureHelp';
import { buildVbaProjectIndex, projectEditorSymbolContextForModule } from '../../src/vbaProjectAnalysis';

const M = [
	'Option Explicit',
	'Public Sub Fill(ByRef total As Long, ByVal label As String, Optional ByVal scale As Double = 1.5, ParamArray rest() As Variant)',
	'End Sub',
	'',
	'Private Function Plain(count As Long, names() As String) As Boolean',
	'End Function',
	'',
	'Public Sub Caller()',
	'    Dim n As Long',
	'    Fill n, "x"',
	'    Debug.Print Plain(1, Array())',
	'End Sub',
	'',
	'Public Property Let Size(ByVal value As Long)',
	'End Property',
	'',
	'Public Declare PtrSafe Function Beeper Lib "kernel32" Alias "Beep" (ByVal freq As Long, ByVal ms As Long) As Long',
	'',
].join('\n');

const N = [
	'Option Explicit',
	'Public Sub Elsewhere()',
	'    Dim n As Long',
	'    Fill n, "y"',
	'End Sub',
	'',
].join('\n');

// As the editor builds it: the procedures of the other modules.
function contextFor(moduleName: string, source: string): SignatureHelpContext {
	const project = buildVbaProjectIndex([{ moduleName: 'M', source: M }, { moduleName: 'N', source: N }]);
	const editor = projectEditorSymbolContextForModule(project, moduleName);
	return { ...editor.analysisOptions, projectProcedures: editor.externalProjectProcedures, moduleName, moduleSource: source } as SignatureHelpContext;
}

const FILL = 'Sub Fill(ByRef total As Long, ByVal label As String, [ByVal scale As Double = 1.5], ParamArray rest() As Variant)';

describe('hover on a procedure shows how each parameter is passed (issue #1748)', () => {
	it('in the declaring module, on the declaration and on a call', () => {
		const ctx = contextFor('M', M);
		expect(resolveHover(M, M.indexOf('Fill(') + 1, ctx)?.signature).toBe(FILL);
		expect(resolveHover(M, M.indexOf('Fill n') + 1, ctx)?.signature).toBe(FILL);
	});

	it('in another module, the same line', () => {
		expect(resolveHover(N, N.indexOf('Fill n') + 1, contextFor('N', N))?.signature).toBe(FILL);
	});

	it('writes no keyword where the declaration wrote none, and keeps an array parameter\'s ()', () => {
		const ctx = contextFor('M', M);
		const expected = 'Function Plain(count As Long, names() As String) As Boolean';
		expect(resolveHover(M, M.indexOf('Plain(count') + 1, ctx)?.signature).toBe(expected);
		expect(resolveHover(M, M.indexOf('Plain(1') + 1, ctx)?.signature).toBe(expected);
	});

	it('on a Property and a Declare', () => {
		const ctx = contextFor('M', M);
		expect(resolveHover(M, M.indexOf('Size(') + 1, ctx)?.signature).toBe('Property Let Size(ByVal value As Long)');
		expect(resolveHover(M, M.indexOf('Beeper') + 1, ctx)?.signature)
			.toBe('Declare PtrSafe Function Beeper Lib "kernel32" Alias "Beep" (ByVal freq As Long, ByVal ms As Long) As Long');
	});

	it('leaves the call tip as the VBE writes it, with no ByVal or ByRef', () => {
		const source = N.replace('Fill n, "y"', 'Fill n, ');
		const help = resolveSignatureHelp(source, source.indexOf('Fill n, ') + 'Fill n, '.length, contextFor('N', source));
		expect(help?.label).toBe('Fill(total As Long, label As String, [scale As Double = 1.5], ParamArray rest() As Variant)');
	});
});
