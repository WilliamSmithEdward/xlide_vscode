import { describe, expect, it } from 'vitest';
import {
	alignAsKeywordsInSource,
	analyzeModule,
	applyVbaTextEdits,
	buildModuleSymbols,
	displayWidth,
	formatVbaModule,
	ProjectIndex,
	resolveDiagnosticCodeActions,
	resolveMemberCompletions,
} from '../../src/analyzer';

function byCode(source: string, code: string, opts?: Parameters<typeof analyzeModule>[1]) {
	return analyzeModule(source, opts).filter((diag) => diag.code === code);
}

describe('xlide_vbide parity (#489, #497, #502, #468/#505)', () => {
	describe('#489 pasted Attribute VB_* diagnostic and removal quick fixes', () => {
		it('does not flag valid leading header, procedure, or module-variable attributes', () => {
			const src = [
				'Attribute VB_Name = "MyClass"',
				'Attribute VB_GlobalNameSpace = False',
				'Attribute VB_Creatable = False',
				'Attribute VB_PredeclaredId = True',
				'Attribute VB_Exposed = True',
				'Option Explicit',
				'Public DefaultVal As Long',
				'Attribute DefaultVal.VB_VarUserMemId = 0',
				'',
				'Public Property Get Item(ByVal i As Long) As Variant',
				'Attribute Item.VB_UserMemId = 0',
				'    Item = i',
				'End Property',
				'',
				'Public Property Get NewEnum() As IUnknown',
				'Attribute NewEnum.VB_UserMemId = -4',
				'    Set NewEnum = Nothing',
				'End Property',
				'',
			].join('\n');

			expect(byCode(src, 'pasted-attribute')).toHaveLength(0);
		});

		it('flags Attribute VB_* lines pasted after Option Explicit or inside procedure bodies', () => {
			const src = [
				'Option Explicit',
				'Attribute VB_Name = "PastedModule"',
				'Public Sub Run()',
				'    Attribute VB_PredeclaredId = True',
				'    Debug.Print 1',
				'Attribute Run.VB_UserMemId = 0',
				'End Sub',
				'',
			].join('\n');

			const hits = byCode(src, 'pasted-attribute');
			expect(hits).toHaveLength(3);
			expect(hits.map((h) => src.slice(h.span.start, h.span.end))).toEqual([
				'Attribute VB_Name = "PastedModule"',
				'Attribute VB_PredeclaredId = True',
				'Attribute Run.VB_UserMemId = 0',
			]);
		});

		it('offers single-line removal fix when one pasted Attribute line exists', () => {
			const src = [
				'Option Explicit',
				'Attribute VB_Exposed = True',
				'Public Sub Demo()',
				'End Sub',
				'',
			].join('\n');

			const [diag] = byCode(src, 'pasted-attribute');
			expect(diag).toBeDefined();

			const actions = resolveDiagnosticCodeActions(src, diag);
			expect(actions.map((a) => a.title)).toEqual(['Remove pasted Attribute line']);
			expect(actions[0].isPreferred).toBe(true);

			const updated = applyVbaTextEdits(src, actions[0].edits);
			expect(updated).toBe(['Option Explicit', 'Public Sub Demo()', 'End Sub', ''].join('\n'));
			expect(byCode(updated, 'pasted-attribute')).toHaveLength(0);
		});

		it('offers both single-line and remove-all fixes when multiple pasted Attribute lines exist', () => {
			const src = [
				'Attribute VB_Name = "KeepHeader"',
				'Option Explicit',
				'Attribute VB_PredeclaredId = True',
				'Attribute VB_Exposed = True',
				'Public Sub Demo()',
				'    Attribute VB_Name = "Inner"',
				'End Sub',
				'',
			].join('\n');

			const hits = byCode(src, 'pasted-attribute');
			expect(hits).toHaveLength(3);

			const actions = resolveDiagnosticCodeActions(src, hits[0]);
			expect(actions.map((a) => a.title)).toEqual([
				'Remove pasted Attribute line',
				'Remove all pasted Attribute lines',
			]);
			expect(actions[0].isPreferred).toBe(true);
			expect(actions[1].isPreferred).toBe(false);

			const removedAll = applyVbaTextEdits(src, actions[1].edits);
			expect(removedAll).toBe([
				'Attribute VB_Name = "KeepHeader"',
				'Option Explicit',
				'Public Sub Demo()',
				'End Sub',
				'',
			].join('\n'));
			expect(byCode(removedAll, 'pasted-attribute')).toHaveLength(0);
		});
	});

	describe('#497 VB_UserMemId / VB_VarUserMemId / @DefaultMember / @Enumerator forwarding', () => {
		it('marks defaultMember and enumerator from exported VB_UserMemId and VB_VarUserMemId attributes', () => {
			const classSrc = [
				'Option Explicit',
				'Private mItems As Collection',
				'Public Value As String',
				'Attribute Value.VB_VarUserMemId = 0',
				'Public Property Get NewEnum() As IUnknown',
				'Attribute NewEnum.VB_UserMemId = -4',
				'    Set NewEnum = mItems.[_NewEnum]',
				'End Property',
				'',
			].join('\n');

			const index = new ProjectIndex();
			index.setModule({ moduleName: 'Bag', moduleKind: 'class', source: classSrc });

			const surface = index.projectClassMembers().find((m) => m.name === 'Bag');
			expect(surface).toBeDefined();
			expect(surface?.members.find((m) => m.name === 'Value')?.defaultMember).toBe(true);
			expect(surface?.members.find((m) => m.name === 'NewEnum')?.enumerator).toBe(true);

			const caller = 'Sub T()\n    Dim b As Bag\n    b.\nEnd Sub\n';
			const dotOffset = caller.indexOf('b.') + 2;
			const completions = resolveMemberCompletions(caller, dotOffset, {
				moduleName: 'Caller',
				projectClassMembers: index.projectClassMembers(),
			});
			expect(completions.find((c) => c.name === 'Value')?.defaultMember).toBe(true);
			expect(completions.find((c) => c.name === 'NewEnum')?.enumerator).toBe(true);
		});

		it('forwards @DefaultMember and @Enumerator annotations into symbols, member surfaces, completions, and For Each checks', () => {
			const classSrc = [
				'Option Explicit',
				'Private mItems As Collection',
				'\'@DefaultMember',
				'Public Property Get Item(ByVal idx As Long) As String',
				'    Item = CStr(idx)',
				'End Property',
				'\'@Enumerator',
				'Public Function NewEnum() As IUnknown',
				'    Set NewEnum = mItems.[_NewEnum]',
				'End Function',
				'',
			].join('\n');

			const symbols = buildModuleSymbols('AnnotatedBag', 'class', classSrc);
			const itemSym = symbols.root.children?.find((s) => s.name === 'Item');
			const enumSym = symbols.root.children?.find((s) => s.name === 'NewEnum');
			expect(itemSym?.attributes?.some((a) => a.name === 'VB_UserMemId' && a.valueRaw === '0')).toBe(true);
			expect(enumSym?.attributes?.some((a) => a.name === 'VB_UserMemId' && a.valueRaw === '-4')).toBe(true);

			const index = new ProjectIndex();
			index.setModule({ moduleName: 'AnnotatedBag', moduleKind: 'class', source: classSrc });

			const surface = index.projectClassMembers().find((m) => m.name === 'AnnotatedBag');
			expect(surface?.members.find((m) => m.name === 'Item')?.defaultMember).toBe(true);
			expect(surface?.members.find((m) => m.name === 'NewEnum')?.enumerator).toBe(true);

			const caller = [
				'Option Explicit',
				'Sub Walk()',
				'    Dim bag As AnnotatedBag',
				'    Dim v As Variant',
				'    Set bag = New AnnotatedBag',
				'    For Each v In bag',
				'    Next v',
				'End Sub',
				'',
			].join('\n');
			const diagnostics = analyzeModule(caller, {
				moduleName: 'Caller',
				projectClassMembers: index.projectClassMembers(),
			});
			expect(diagnostics.filter((d) => d.code === 'object-default-value')).toHaveLength(0);
		});
	});

	describe('#502 preferred Declare quick fix for For and For Each loop variables', () => {
		it('offers preferred Declare As Long for undeclared numeric For loop variable', () => {
			const src = [
				'Option Explicit',
				'Sub CountUp()',
				'    For i = 1 To 10',
				'        Debug.Print i',
				'    Next i',
				'End Sub',
				'',
			].join('\n');

			const hits = byCode(src, 'undeclared-variable', { knownIdentifiers: new Set() });
			const loopDiag = hits.find((d) => src.slice(d.span.start, d.span.end) === 'i');
			expect(loopDiag).toBeDefined();

			const actions = resolveDiagnosticCodeActions(src, loopDiag!);
			expect(actions).toHaveLength(1);
			expect(actions[0].title).toBe("Declare 'i' As Long in this procedure");
			expect(actions[0].isPreferred).toBe(true);

			const updated = applyVbaTextEdits(src, actions[0].edits);
			expect(updated).toContain('    Dim i As Long\n    For i = 1 To 10');
		});

		it('infers Double for floating-point For loop bounds/step and supports contextual keyword loop variables', () => {
			const floatSrc = [
				'Option Explicit',
				'Sub StepFloat()',
				'    For x = 0 To 1 Step 0.5',
				'        Debug.Print x',
				'    Next x',
				'End Sub',
				'',
			].join('\n');

			const floatHits = byCode(floatSrc, 'undeclared-variable', { knownIdentifiers: new Set() });
			const xDiag = floatHits.find((d) => floatSrc.slice(d.span.start, d.span.end) === 'x');
			expect(xDiag).toBeDefined();
			const floatActions = resolveDiagnosticCodeActions(floatSrc, xDiag!);
			expect(floatActions).toHaveLength(1);
			expect(floatActions[0].title).toBe("Declare 'x' As Double in this procedure");
			expect(floatActions[0].isPreferred).toBe(true);

			const kwSrc = [
				'Option Explicit',
				'Sub WalkBase()',
				'    For base = 1 To 10',
				'        Debug.Print base',
				'    Next base',
				'End Sub',
				'',
			].join('\n');
			const kwHits = byCode(kwSrc, 'undeclared-variable', { knownIdentifiers: new Set() });
			const baseDiag = kwHits.find((d) => kwSrc.slice(d.span.start, d.span.end) === 'base');
			expect(baseDiag).toBeDefined();
			const kwActions = resolveDiagnosticCodeActions(kwSrc, baseDiag!);
			expect(kwActions).toHaveLength(1);
			expect(kwActions[0].title).toBe("Declare 'base' As Long in this procedure");
			expect(kwActions[0].isPreferred).toBe(true);
		});

		it('offers preferred Declare As Variant for undeclared For Each over Collection', () => {
			const src = [
				'Option Explicit',
				'Sub WalkCol()',
				'    Dim col As Collection',
				'    For Each item In col',
				'        Debug.Print item',
				'    Next item',
				'End Sub',
				'',
			].join('\n');

			const hits = byCode(src, 'undeclared-variable', { knownIdentifiers: new Set() });
			const loopDiag = hits.find((d) => src.slice(d.span.start, d.span.end) === 'item');
			expect(loopDiag).toBeDefined();

			const actions = resolveDiagnosticCodeActions(src, loopDiag!);
			expect(actions).toHaveLength(1);
			expect(actions[0].title).toBe("Declare 'item' As Variant in this procedure");
			expect(actions[0].isPreferred).toBe(true);

			const updated = applyVbaTextEdits(src, actions[0].edits);
			expect(updated).toContain('    Dim col As Collection\n    Dim item As Variant\n    For Each item In col');
		});

		it('infers element type for undeclared For Each over a typed host collection', () => {
			const src = [
				'Option Explicit',
				'Sub WalkCells()',
				'    Dim rng As Range',
				'    For Each cell In rng',
				'        Debug.Print cell.Address',
				'    Next cell',
				'End Sub',
				'',
			].join('\n');

			const hits = byCode(src, 'undeclared-variable', { knownIdentifiers: new Set() });
			const loopDiag = hits.find((d) => src.slice(d.span.start, d.span.end) === 'cell');
			expect(loopDiag).toBeDefined();

			const actions = resolveDiagnosticCodeActions(src, loopDiag!);
			expect(actions).toHaveLength(1);
			expect(actions[0].title).toBe("Declare 'cell' As Range in this procedure");
			expect(actions[0].isPreferred).toBe(true);

			const wbSrc = [
				'Option Explicit',
				'Sub WalkBooks()',
				'    For Each wb In Workbooks',
				'        Debug.Print wb.Name',
				'    Next wb',
				'End Sub',
				'',
			].join('\n');
			const wbHits = byCode(wbSrc, 'undeclared-variable', { knownIdentifiers: new Set() });
			const wbDiag = wbHits.find((d) => wbSrc.slice(d.span.start, d.span.end) === 'wb');
			expect(wbDiag).toBeDefined();
			const wbActions = resolveDiagnosticCodeActions(wbSrc, wbDiag!);
			expect(wbActions).toHaveLength(1);
			expect(wbActions[0].title).toBe("Declare 'wb' As Workbook in this procedure");
			expect(wbActions[0].isPreferred).toBe(true);
		});
	});

	describe('#468/#505 East-Asian-width-aware Align As keywords', () => {
		it('computes visual displayWidth accurately for ASCII, CJK, Hangul, fullwidth, halfwidth, combining, and surrogate pairs', () => {
			expect(displayWidth('abc')).toBe(3);
			expect(displayWidth('売上')).toBe(4);
			expect(displayWidth('ひらがな')).toBe(8);
			expect(displayWidth('カタカナ')).toBe(8);
			expect(displayWidth('한글')).toBe(4);
			expect(displayWidth('ＡＢ')).toBe(4);
			expect(displayWidth('ｶﾀ')).toBe(2);
			expect(displayWidth('e\u0301')).toBe(1);
			expect(displayWidth('\u{20000}')).toBe(2);
		});

		it('aligns As keywords across consecutive declarations using visual display width', () => {
			const input = [
				'Sub Calc()',
				'    Dim 売上 As Double',
				'    Dim count As Long',
				'    Dim i As Integer',
				'End Sub',
				'',
			].join('\n');

			const aligned = alignAsKeywordsInSource(input);
			const lines = aligned.split('\n');
			const asColumns = lines.slice(1, 4).map((line) => {
				const idx = line.indexOf('As ');
				return displayWidth(line.slice(0, idx));
			});
			expect(asColumns[0]).toBe(asColumns[1]);
			expect(asColumns[1]).toBe(asColumns[2]);
			expect(lines[1]).toBe('    Dim 売上  As Double');
			expect(lines[2]).toBe('    Dim count As Long');
			expect(lines[3]).toBe('    Dim i     As Integer');
		});

		it('integrates with formatVbaModule when alignAsKeywords is enabled and leaves untouched when disabled', () => {
			const src = [
				'Private Const 税率 As Double = 0.1',
				'Private total As Currency',
				'Public arr(1, 2) As Long',
				'',
				'Public Sub Demo()',
				'Static 合計 As Long',
				'Dim x As Long',
				'Dim a As Long, b As String',
				'End Sub',
				'',
			].join('\n');

			const withoutAlign = formatVbaModule(src, { tabSize: 4, insertSpaces: true });
			expect(withoutAlign.text).toBeDefined();
			expect(withoutAlign.text).toContain('Private total As Currency');

			const withAlign = formatVbaModule(src, {
				tabSize: 4,
				insertSpaces: true,
				alignAsKeywords: true,
			});
			expect(withAlign.refusal).toBeUndefined();
			expect(withAlign.text).toBeDefined();

			const lines = withAlign.text!.split('\n');
			// Module-level declaration group aligned by visual width.
			const modCols = lines.slice(0, 3).map((l) => displayWidth(l.slice(0, l.indexOf('As '))));
			expect(modCols[0]).toBe(modCols[1]);
			expect(modCols[1]).toBe(modCols[2]);

			// Procedure-level Static + Dim aligned, multi-declarator line left untouched.
			const procCols = lines.slice(5, 7).map((l) => displayWidth(l.slice(0, l.indexOf('As '))));
			expect(procCols[0]).toBe(procCols[1]);
			expect(lines[7]).toBe('    Dim a As Long, b As String');
		});
	});
});
