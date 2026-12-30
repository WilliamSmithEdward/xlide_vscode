import { describe, expect, it } from 'vitest';
import {
	analyzeModule,
	resolveDiagnosticCodeActions,
	resolveHover,
	hoverMayResolveAt,
} from '../../src/analyzer';
import { extractLeadingDoc, extractModuleHeaderDoc } from '../../src/analyzer/docs/docComment';
import { discoverVbaTestsFromModule } from '../../src/vbaTestRunner';
import { resolveCommentAnnotationCompletions } from '../../src/analyzer/annotations/commentAnnotations';
import { byCode } from '../helpers/diagnostics';

describe('Rubberduck annotations — fallback docs, hover, quick fixes, tests, and completion', () => {
	it("uses '@Description, '@VariableDescription, and '@ModuleDescription as fallback docs when no ''' doc exists", () => {
		const src = [
			"'@ModuleDescription(\"Ribbon callback handlers.\")",
			'Option Explicit',
			'',
			"'@VariableDescription(\"Cached ribbon UI reference.\")",
			'Private m_ribbon As Object',
			'',
			"'@EntryPoint",
			"'@Description \"Runs the selected report.\"",
			'Private Sub RunProcedure(ByVal control As Object)',
			'    Debug.Print TypeName(m_ribbon), TypeName(control)',
			'End Sub',
			'',
			"''' <summary>XML doc wins.</summary>",
			"'@Description(\"Ignored when XML doc is present.\")",
			'Public Sub WithXmlDoc()',
			'End Sub',
		].join('\n');

		expect(extractModuleHeaderDoc(src)?.summary).toBe('Ribbon callback handlers.');
		expect(extractLeadingDoc(src, src.indexOf('Private m_ribbon'))?.summary).toBe('Cached ribbon UI reference.');
		expect(extractLeadingDoc(src, src.indexOf('Private Sub RunProcedure'))?.summary).toBe('Runs the selected report.');
		expect(extractLeadingDoc(src, src.indexOf('Public Sub WithXmlDoc'))?.summary).toBe('XML doc wins.');

		// Fallback '@Description never triggers XML doc comment warnings.
		const diags = analyzeModule(src);
		expect(diags.filter((d) => d.code?.startsWith('doc-'))).toHaveLength(0);
	});

	it('resolves hover cards on recognized Rubberduck annotations and XLIDE directives', () => {
		const src = [
			"'@Folder(\"App.Ribbon\")",
			'Option Explicit',
			'',
			"'@EntryPoint",
			"'@Description \"Runs the report.\"",
			"' @xlide-analysis-disable-next-line unused-procedure",
			"'''@EntryPoint",
			"'@UnknownThing",
			'Private Sub RunProcedure()',
			'End Sub',
		].join('\n');

		const folderOffset = src.indexOf('@Folder') + 2;
		expect(hoverMayResolveAt(src, folderOffset)).toBe(true);
		const folderHover = resolveHover(src, folderOffset);
		expect(folderHover?.signature).toBe("'@Folder");
		expect(folderHover?.documentation).toContain('Folders view');

		const entryOffset = src.indexOf('@EntryPoint') + 3;
		const entryHover = resolveHover(src, entryOffset);
		expect(entryHover?.signature).toBe("'@EntryPoint");
		expect(entryHover?.documentation).toContain('unused-procedure');

		const xlideOffset = src.indexOf('@xlide-analysis-disable-next-line') + 5;
		const xlideHover = resolveHover(src, xlideOffset);
		expect(xlideHover?.signature).toBe("'@xlide-analysis-disable-next-line");

		// Triple-apostrophe doc comments and unknown @tags do not hover as annotations.
		const docOffset = src.indexOf("'''@EntryPoint") + 5;
		expect(resolveHover(src, docOffset)).toBeUndefined();
		const unknownOffset = src.indexOf('@UnknownThing') + 3;
		expect(resolveHover(src, unknownOffset)).toBeUndefined();
	});

	it("offers both Mark as '@EntryPoint and Remove unused procedure quick fixes on unused-procedure", () => {
		const src = [
			'Option Explicit',
			'',
			"''' <summary>Obsolete helper.</summary>",
			"'@Description(\"Old helper.\")",
			'Private Sub OldHelper()',
			'    Debug.Print 1',
			'End Sub',
			'',
			'Public Sub Main()',
			'End Sub',
			'',
		].join('\n');

		const [found] = byCode(analyzeModule(src), 'unused-procedure');
		expect(found).toBeDefined();
		const actions = resolveDiagnosticCodeActions(src, {
			code: 'unused-procedure',
			message: found.message,
			span: found.span,
			data: found.data,
			includeSuppressionAction: true,
		});
		const titles = actions.map((a) => a.title);
		expect(titles).toContain("Mark 'OldHelper' as '@EntryPoint");
		expect(titles).toContain("Remove unused procedure 'OldHelper'");

		const remove = actions.find((a) => a.title === "Remove unused procedure 'OldHelper'")!;
		const edit = remove.edits[0];
		const after = src.slice(0, edit.span.start) + edit.newText + src.slice(edit.span.end);
		expect(after).not.toContain('OldHelper');
		expect(after).not.toContain('Obsolete helper');
		expect(after).not.toContain('Old helper');
		expect(after).toContain('Public Sub Main()');
	});

	it('keeps Private test and lifecycle procedures quiet for unused-procedure', () => {
		const src = [
			"'@TestModule",
			'Option Explicit',
			'',
			"'@ModuleInitialize",
			'Private Sub ModuleSetup()',
			'End Sub',
			'',
			"'@TestInitialize",
			'Private Sub TestSetup()',
			'End Sub',
			'',
			"'@TestMethod",
			'Private Sub SomeTest()',
			'End Sub',
		].join('\n');
		expect(byCode(analyzeModule(src), 'unused-procedure')).toHaveLength(0);
	});

	it("discovers Rubberduck '@TestMethod and '@IgnoreTest tests in vbaTestRunner", () => {
		const src = [
			"'@TestModule",
			'Option Explicit',
			'',
			"'@TestMethod(\"Billing\")",
			'Public Sub TestInvoiceTotal()',
			'End Sub',
			'',
			"'@TestMethod",
			"'@IgnoreTest(\"Needs fixture\")",
			'Public Sub TestSkipped()',
			'End Sub',
			'',
			"'@IgnoreTest(\"Not a test on its own\")",
			'Public Sub NotATest()',
			'End Sub',
		].join('\n');

		const tests = discoverVbaTestsFromModule({ name: 'BillingTests', type: 'standard', source: src });
		expect(tests.map((t) => t.procedureName)).toEqual(['TestInvoiceTotal', 'TestSkipped']);
		expect(tests[0].metadata.tags).toEqual(['Billing']);
		expect(tests[0].metadata.skipReason).toBeUndefined();
		expect(tests[1].metadata.skipReason).toBe('Needs fixture');
	});

	it("completes Rubberduck annotations on '@ and inspection names after '@Ignore ", () => {
		const atAll = resolveCommentAnnotationCompletions("'@", 2);
		const labels = atAll.map((c) => c.label);
		expect(labels).toContain('@xlide-test');
		expect(labels).toContain('@EntryPoint');
		expect(labels).toContain('@Folder');
		expect(labels).toContain('@Description');
		expect(labels).toContain('@Ignore');
		expect(labels).toContain('@TestMethod');
		expect(labels).toContain('@xlide-analysis-disable-next-line');

		const filtered = resolveCommentAnnotationCompletions("'@En", 4);
		expect(filtered.map((c) => c.label)).toEqual(['@EntryPoint', '@Enumerator', '@End Region']);

		const regionCompletions = resolveCommentAnnotationCompletions("'@Reg", 5);
		expect(regionCompletions.map((c) => c.label)).toEqual(['@Region']);

		const hashCompletions = resolveCommentAnnotationCompletions("'#", 2);
		expect(hashCompletions.map((c) => c.label)).toEqual(['#region', '#endregion']);

		const regionSrc = [
			"'@Region Helpers",
			"'#region Nested",
			'Rem @EndRegion',
			"'#end region",
			"'@End Region",
		].join('\n');
		expect(resolveHover(regionSrc, regionSrc.indexOf('@Region') + 2)?.signature).toBe("'@Region");
		expect(resolveHover(regionSrc, regionSrc.indexOf('#region') + 2)?.signature).toBe("'#region");
		expect(resolveHover(regionSrc, regionSrc.indexOf('@EndRegion') + 3)?.signature).toBe('Rem @End Region');
		expect(resolveHover(regionSrc, regionSrc.indexOf('#end region') + 5)?.signature).toBe("'#endregion");
		expect(resolveHover(regionSrc, regionSrc.indexOf('@End Region') + 6)?.signature).toBe("'@End Region");

		const ignoreNames = resolveCommentAnnotationCompletions("'@Ignore ", 9);
		expect(ignoreNames.map((c) => c.label)).toContain('ProcedureNotUsed');
		expect(ignoreNames.map((c) => c.label)).toContain('ParameterNotUsed');
		expect(ignoreNames.map((c) => c.label)).toContain('VariableNotUsed');

		const secondIgnore = resolveCommentAnnotationCompletions("'@Ignore ProcedureNotUsed, Var", 30);
		expect(secondIgnore.map((c) => c.label)).toEqual(['VariableNotUsed']);
	});
});
