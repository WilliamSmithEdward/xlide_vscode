import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { filterDiagnosticsWithSuppressions } from '../../../src/analyzer/diagnostics/analysisSuppressions';
import { resolveDiagnosticCodeActions } from '../../../src/analyzer/codeActions/diagnosticCodeActions';
import { XLIDE_ASSERT_MODULE_SOURCE } from '../../../src/vbaTestSupportModule';

function emptyStringDiagnostics(source: string) {
	return analyzeModule(source).filter((diag) => diag.code === 'empty-string-literal');
}

describe('empty-string-literal rule', () => {
	it('flags empty string literals in assignments, comparisons, arguments, and Optional defaults', () => {
		const source = [
			'Option Explicit',
			'Public Sub Demo(Optional ByVal Message As String = "")',
			'    Dim s As String',
			'    s = ""',
			'    If s = "" Then',
			'        s = Replace(s, "x", "")',
			'    End If',
			'End Sub',
		].join('\n');

		const diags = emptyStringDiagnostics(source);
		expect(diags).toHaveLength(4);
		for (const diag of diags) {
			expect(diag.severity).toBe('information');
			expect(source.slice(diag.span.start, diag.span.end)).toBe('""');
		}
	});

	it('offers a preferred quick fix replacing "" with vbNullString', () => {
		const source = [
			'Option Explicit',
			'Public Sub Demo()',
			'    Dim s As String',
			'    s = ""',
			'End Sub',
		].join('\n');

		const [diag] = emptyStringDiagnostics(source);
		expect(diag).toBeDefined();
		const actions = resolveDiagnosticCodeActions(source, diag);
		const fix = actions.find((action) => action.title === 'Replace "" with vbNullString');
		expect(fix).toBeDefined();
		expect(fix?.isPreferred).toBe(true);
		expect(fix?.edits).toEqual([{ span: diag.span, newText: 'vbNullString' }]);
	});

	it('ignores non-empty strings, escaped quotes inside strings, Attribute lines, and preprocessor directives', () => {
		const source = [
			'Attribute VB_Name = "Demo"',
			'Attribute VB_Description = ""',
			'#Const FLAG = ""',
			'#If FLAG = "" Then',
			'Option Explicit',
			'Public Sub Demo()',
			'    Dim s As String',
			'    s = "hello ""world"""',
			'    s = """"',
			'    s = vbNullString',
			'End Sub',
			'#End If',
		].join('\n');

		expect(emptyStringDiagnostics(source)).toEqual([]);
	});

	it('ignores StrPtr(""), Declare statements, and arguments to Declared external APIs', () => {
		const source = [
			'Option Explicit',
			'Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal cls As String, Optional ByVal title As String = "") As LongPtr',
			'Private Declare PtrSafe Sub ExternalLog Lib "custom.dll" (ByVal msg As String)',
			'Public Sub Demo()',
			'    Dim p As LongPtr',
			'    p = StrPtr("")',
			'    p = VBA.StrPtr("")',
			'    p = FindWindow("", "Caption")',
			'    ExternalLog ""',
			'End Sub',
		].join('\n');

		expect(emptyStringDiagnostics(source)).toEqual([]);
	});

	it('ignores empty string literals inside inactive #If arms', () => {
		const source = [
			'Option Explicit',
			'Public Sub Demo()',
			'    Dim s As String',
			'    #If False Then',
			'        s = ""',
			'    #End If',
			'    s = vbNullString',
			'End Sub',
		].join('\n');

		expect(emptyStringDiagnostics(source)).toEqual([]);
	});

	it('honors XLIDE directives, Rubberduck @Ignore EmptyStringLiteral, and severity override off', () => {
		const lineSuppressed = [
			'Option Explicit',
			'Public Sub Demo()',
			'    Dim s As String',
			"    '@Ignore EmptyStringLiteral",
			'    s = ""',
			"    ' @xlide-analysis-disable-next-line empty-string-literal",
			'    s = ""',
			'    s = ""',
			'End Sub',
		].join('\n');
		const filtered = filterDiagnosticsWithSuppressions(lineSuppressed, analyzeModule(lineSuppressed));
		expect(filtered.directiveDiagnostics).toHaveLength(0);
		expect(filtered.diagnostics.filter((diag) => diag.code === 'empty-string-literal')).toHaveLength(1);

		const moduleSuppressed = [
			"'@IgnoreModule EmptyStringLiteral",
			'Option Explicit',
			'Public Sub Demo()',
			'    Dim s As String',
			'    s = ""',
			'End Sub',
		].join('\n');
		const modFiltered = filterDiagnosticsWithSuppressions(moduleSuppressed, analyzeModule(moduleSuppressed));
		expect(modFiltered.diagnostics.filter((diag) => diag.code === 'empty-string-literal')).toHaveLength(0);

		expect(
			analyzeModule(lineSuppressed, { severityOverrides: { 'empty-string-literal': 'off' } })
				.filter((diag) => diag.code === 'empty-string-literal'),
		).toHaveLength(0);
	});

	it('reports zero empty-string-literal findings on bundled XlideAssert', () => {
		expect(emptyStringDiagnostics(XLIDE_ASSERT_MODULE_SOURCE)).toEqual([]);
	});
});
