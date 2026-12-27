import { describe, expect, it } from 'vitest';
import { resolveKeywordCompletions } from '../../src/analyzer/completion/keywordCompletion';
import { extractLeadingDoc } from '../../src/analyzer/docs/docComment';
import {
    alignAsClauses,
    ensureOptionExplicit,
    generateClassProperties,
    isFullWidthCodePoint,
    visualColumnAt,
    wrapProcedureInErrorHandler,
} from '../../src/vbaCodeGenerators';
import {
    buildProcedureDocComment,
    generateProcedureDocCommentEdit,
    parseProcedureAtLine,
} from '../../src/vbaDocCommentGenerator';
import {
    getModuleTemplates,
    parseCustomModuleTemplates,
    renderCustomModuleTemplate,
    renderModuleTemplate,
    sanitizeModuleName,
} from '../../src/vbaModuleTemplates';

describe('vbaDocCommentGenerator', () => {
    it('generates XML doc comments for multi-line Unicode functions and parses back via extractLeadingDoc', () => {
        const source = [
            'Option Explicit',
            '',
            'Static Public Function 合計計算( _',
            '    ByVal x As Long, _',
            '    Optional ByVal label As String = "a,b", _',
            '    ParamArray extra() As Variant _',
            ') As String',
            '    合計計算 = CStr(x)',
            'End Function',
        ].join('\n');

        const edit = generateProcedureDocCommentEdit(source, 5);
        expect(edit.ok).toBe(true);
        if (!edit.ok) return;

        expect(edit.procedureName).toBe('合計計算');
        expect(edit.text).toBe(
            [
                "''' <summary>Describe 合計計算.</summary>",
                "''' <param name=\"x\">The x value (Long).</param>",
                "''' <param name=\"label\">The label value (String, Optional).</param>",
                "''' <param name=\"extra\">The extra value (Variant, ParamArray).</param>",
                "''' <returns>The return value (String).</returns>",
                '',
            ].join('\n'),
        );

        const updated = source.slice(0, edit.insertOffset) + edit.text + source.slice(edit.insertOffset);
        const declOffset = updated.indexOf('Static Public Function');
        const parsedDoc = extractLeadingDoc(updated, declOffset);
        expect(parsedDoc?.summary).toBe('Describe 合計計算.');
        expect(parsedDoc?.params.map((p) => p.name)).toEqual(['x', 'label', 'extra']);
        expect(parsedDoc?.returns).toBe('The return value (String).');

        // Re-running on the updated source detects existing XML doc comment.
        const second = generateProcedureDocCommentEdit(updated, 10);
        expect(second).toEqual({ ok: false, reason: 'already-documented' });
    });

    it('omits <returns> for Sub, Property Let, and Property Set, and includes it for Property Get', () => {
        const source = [
            'Public Sub DoWork(ByVal n As Long)',
            'End Sub',
            'Public Property Get Item() As Object',
            'End Property',
            'Public Property Set Item(ByVal value As Object)',
            'End Property',
            'Public Property Let Title(ByVal value As String)',
            'End Property',
        ].join('\n');

        const subEdit = generateProcedureDocCommentEdit(source, 1);
        expect(subEdit.ok && subEdit.text).not.toContain('<returns>');

        const getEdit = generateProcedureDocCommentEdit(source, 3);
        expect(getEdit.ok && getEdit.text).toContain("''' <returns>The return value (Object).</returns>");

        const setEdit = generateProcedureDocCommentEdit(source, 5);
        expect(setEdit.ok && setEdit.text).not.toContain('<returns>');

        const letEdit = generateProcedureDocCommentEdit(source, 7);
        expect(letEdit.ok && letEdit.text).not.toContain('<returns>');
    });

    it('integrates transparently through @EntryPoint and @xlide-test directives and supports custom labels', () => {
        const withDirective = [
            "'@EntryPoint",
            "'@xlide-test",
            'Public Sub RunReport()',
            'End Sub',
        ].join('\n');

        const edit = generateProcedureDocCommentEdit(withDirective, 3, {
            summary: (name) => `Runs ${name}.`,
        });
        expect(edit.ok).toBe(true);
        if (!edit.ok) return;
        expect(edit.insertOffset).toBe(0);
        expect(edit.text).toBe("''' <summary>Runs RunReport.</summary>\n");

        const updated = edit.text + withDirective;
        expect(generateProcedureDocCommentEdit(updated, 4)).toEqual({
            ok: false,
            reason: 'already-documented',
        });

        // Outside any procedure returns no-procedure.
        expect(generateProcedureDocCommentEdit('Option Explicit\nDim x As Long\n', 2)).toEqual({
            ok: false,
            reason: 'no-procedure',
        });
    });

    it('parses Thai combining-mark identifiers via parseProcedureAtLine and buildProcedureDocComment', () => {
        const lines = ['Global Function คำนวณ(ByVal จำนวน As Long) As Double', 'End Function'];
        const parsed = parseProcedureAtLine(lines, 1);
        expect(parsed).not.toBeNull();
        expect(parsed?.name).toBe('คำนวณ');
        expect(parsed?.params[0]?.name).toBe('จำนวน');
        expect(buildProcedureDocComment(parsed!, '\n')).toContain('<param name="จำนวน">');
    });
});

describe('vbaCodeGenerators: error handler, properties, Option Explicit', () => {
    it('wraps a procedure in an error handler, rewriting only code Exit statements and honoring custom indent', () => {
        const source = [
            'Public Function 処理(ByVal x As Long) As Long',
            '\tIf x < 0 Then Exit Function \' Exit Function',
            '\tDebug.Print "Exit Function"',
            '\t処理 = x * 2',
            'End Function',
        ].join('\n');

        const res = wrapProcedureInErrorHandler(source, 2, { indent: '\t' });
        expect(res.changed).toBe(true);
        expect(res.source).toContain('\tOn Error GoTo ErrHandler');
        expect(res.source).toContain("\tIf x < 0 Then GoTo CleanExit ' Exit Function");
        expect(res.source).toContain('\tDebug.Print "Exit Function"');
        expect(res.source).toContain('CleanExit:\n\tExit Function');
        expect(res.source).toContain('in 処理:');

        // Idempotent once handled.
        const second = wrapProcedureInErrorHandler(res.source, 3);
        expect(second).toEqual({ changed: false, source: res.source, reason: 'already-handled' });
    });

    it('supports guardExcelState in wrapProcedureInErrorHandler', () => {
        const source = 'Public Sub BatchUpdate()\r\n    Range("A1").Value = 1\r\nEnd Sub';
        const res = wrapProcedureInErrorHandler(source, 2, { guardExcelState: true });
        expect(res.changed).toBe(true);
        expect(res.source).toContain('prevScreenUpdating = Application.ScreenUpdating');
        expect(res.source).toContain('Application.Calculation = xlCalculationManual');
        expect(res.source).toContain('Application.Calculation = prevCalc');
        expect(res.source).toContain('\r\n');
    });

    it('generates Get/Let for value and Variant fields and Get/Set for object fields, skipping duplicates', () => {
        const source = [
            'Option Explicit',
            'Private mCount As Long',
            'Private m_Payload As Variant',
            'Private _Items As Collection',
            'Private m_名前 As String',
            'Private mExisting As Long',
            '',
            'Public Property Get Existing() As Long',
            '    Existing = mExisting',
            'End Property',
        ].join('\n');

        const res = generateClassProperties(source, 2, 6);
        expect(res.changed).toBe(true);
        expect(res.source).toContain('Public Property Get Count() As Long');
        expect(res.source).toContain('Public Property Let Count(ByVal value As Long)');
        expect(res.source).toContain('Public Property Get Payload() As Variant');
        expect(res.source).toContain('Public Property Let Payload(ByVal value As Variant)');
        expect(res.source).toContain('Public Property Get Items() As Collection');
        expect(res.source).toContain('Public Property Set Items(ByVal value As Collection)');
        expect(res.source).toContain('Public Property Get 名前() As String');
        expect(res.source).not.toContain('Public Property Let Existing');

        // Re-running on same range yields no new fields.
        const second = generateClassProperties(res.source, 2, 6);
        expect(second).toEqual({ changed: false, source: res.source, reason: 'no-fields' });
    });

    it('ensures Option Explicit after VERSION/BEGIN/END and Attribute VB_* lines idempotently', () => {
        const clsSource = [
            'VERSION 1.0 CLASS',
            'BEGIN',
            '  MultiUse = -1',
            'END',
            'Attribute VB_Name = "ClsItem"',
            'Private mId As Long',
        ].join('\r\n');

        const res = ensureOptionExplicit(clsSource);
        expect(res.changed).toBe(true);
        const lines = res.source.split('\r\n');
        expect(lines[4]).toBe('Attribute VB_Name = "ClsItem"');
        expect(lines[5]).toBe('Option Explicit');
        expect(lines[6]).toBe('Private mId As Long');

        expect(ensureOptionExplicit(res.source)).toEqual({
            changed: false,
            source: res.source,
            reason: 'already-present',
        });
    });
});

describe('vbaCodeGenerators: visual columns and alignAsClauses', () => {
    it('computes East Asian Fullwidth code points, tabs, surrogate pairs, and combining marks', () => {
        expect(isFullWidthCodePoint('A'.codePointAt(0)!)).toBe(false);
        expect(isFullWidthCodePoint('日'.codePointAt(0)!)).toBe(true);
        expect(isFullWidthCodePoint('한'.codePointAt(0)!)).toBe(true);
        expect(isFullWidthCodePoint('Ａ'.codePointAt(0)!)).toBe(true);
        expect(isFullWidthCodePoint('𠮷'.codePointAt(0)!)).toBe(true);

        expect(visualColumnAt('Dim x', 6)).toBe(6);
        expect(visualColumnAt('Dim 名前', 7)).toBe(9); // 4 ASCII + 2*2 CJK = 8 -> col 9
        expect(visualColumnAt('\tDim', 2, 4)).toBe(5);
        expect(visualColumnAt('ab\tc', 4, 4)).toBe(5);
        expect(visualColumnAt('e\u0301x', 3)).toBe(2); // combining acute is 0-width
        expect(visualColumnAt('𠮷a', 3)).toBe(3); // surrogate pair occupies 2 visual columns
    });

    it('aligns declarations by visual column (including CJK), Type blocks, and multi-line params without touching return As', () => {
        const source = [
            'Private Type Record',
            '    id As Long',
            '    顧客名 As String',
            'End Type',
            '',
            'Public Function Compute( _',
            '    ByVal x As Long, _',
            '    ByVal longParamName As String _',
            ') As Double',
            '    Dim i As Long',
            '    Dim 合計金額 As Currency',
            '    Dim a As Long, b As String',
            'End Function',
        ].join('\n');

        const aligned = alignAsClauses(source);
        const lines = aligned.split('\n');

        // Type block fields align to the same visual column.
        const colType1 = visualColumnAt(lines[1]!, lines[1]!.indexOf('As ') + 1);
        const colType2 = visualColumnAt(lines[2]!, lines[2]!.indexOf('As ') + 1);
        expect(colType1).toBe(29);
        expect(colType2).toBe(29);

        // Multi-line parameter `As` clauses align, while `) As Double` stays untouched.
        const colParam1 = visualColumnAt(lines[6]!, lines[6]!.indexOf('As ') + 1);
        const colParam2 = visualColumnAt(lines[7]!, lines[7]!.indexOf('As ') + 1);
        expect(colParam1).toBe(colParam2);
        expect(lines[8]).toBe(') As Double');

        // Dim declarations (ASCII + CJK) share visual column 29; multi-var comma line untouched.
        const colDim1 = visualColumnAt(lines[9]!, lines[9]!.indexOf('As ') + 1);
        const colDim2 = visualColumnAt(lines[10]!, lines[10]!.indexOf('As ') + 1);
        expect(colDim1).toBe(29);
        expect(colDim2).toBe(29);
        expect(lines[11]).toBe('    Dim a As Long, b As String');
    });
});

describe('vbaModuleTemplates', () => {
    it('provides 5 host-aware built-in templates across all 4 Office hosts plus VB6 fallback', () => {
        const excelTemplates = getModuleTemplates('excel');
        expect(excelTemplates.map((t) => t.id)).toEqual(['utility', 'class', 'interface', 'tests', 'events']);

        const excelEvents = renderModuleTemplate('events', undefined, 'excel');
        expect(excelEvents?.source).toContain('Worksheet_Change');
        expect(excelEvents?.source).toContain('Application.EnableEvents');

        const wordEvents = renderModuleTemplate('events', 'ModWordEvents', 'word');
        expect(wordEvents?.source).toContain('Document_Open');
        expect(wordEvents?.source).toContain('Document_Close');
        expect(wordEvents?.source).toContain('ModWordEvents.Document_Open');

        const pptEvents = renderModuleTemplate('events', 'ClsPptEvents', 'powerpoint');
        expect(pptEvents?.componentKind).toBe(2);
        expect(pptEvents?.source).toContain('WithEvents App As PowerPoint.Application');
        expect(pptEvents?.source).toContain('App_SlideShowBegin');

        const accessEvents = renderModuleTemplate('events', undefined, 'access');
        expect(accessEvents?.source).toContain('Form_Load');
        expect(accessEvents?.source).toContain('Form_Current');

        const vb6Events = renderModuleTemplate('events');
        expect(vb6Events?.source).toContain('Form_Load');
        expect(vb6Events?.source).toContain('Form_Unload');
    });

    it('sanitizes Unicode module names with 31-char limit and VBA keyword rejection', () => {
        expect(sanitizeModuleName('  顧客処理! ', 'ModFallback')).toBe('顧客処理');
        expect(sanitizeModuleName('123Invalid', 'ModFallback')).toBe('ModFallback');
        expect(sanitizeModuleName('Select', 'ModFallback')).toBe('ModFallback');
        expect(sanitizeModuleName('A'.repeat(40), 'ModFallback')).toHaveLength(31);
    });

    it('parses and renders custom module templates safely', () => {
        const raw = JSON.stringify([
            {
                id: 'repo',
                title: 'Repository Class',
                componentKind: 2,
                defaultName: 'ClsRepo',
                body: 'Option Explicit\n\' {{NAME}} repository',
            },
            { id: 'repo', title: 'Duplicate ignored', body: 'x' },
            { id: '', title: 'Invalid', body: 'x' },
        ]);

        const parsed = parseCustomModuleTemplates(raw);
        expect(parsed).toHaveLength(1);
        const rendered = renderCustomModuleTemplate(parsed[0]!, 'ClsOrders');
        expect(rendered.name).toBe('ClsOrders');
        expect(rendered.componentKind).toBe(2);
        expect(rendered.source).toBe("Option Explicit\n' ClsOrders repository");

        expect(parseCustomModuleTemplates('{not valid json')).toEqual([]);
    });
});

describe('curated VBA statement snippets', () => {
    it('offers all curated snippet prefixes at statement start with clean tab indentation and stays silent after completed types', () => {
        const expectedPrefixes = [
            'errhandler',
            'perfguard',
            'propgetlet',
            'propgetset',
            'dict',
            'fso',
            'adodb',
            'lastrow',
            'region',
        ];
        for (const prefix of expectedPrefixes) {
            const source = `Sub Demo()\n    ${prefix}`;
            const result = resolveKeywordCompletions(source, source.length);
            const item = result.items.find((entry) => entry.label === prefix);
            expect(item, `missing snippet ${prefix}`).toBeDefined();
            expect(item!.kind).toBe('snippet');
            expect(item!.detail.trim().length).toBeGreaterThan(0);
            expect(item!.insertText).not.toContain('\u2014');
            for (const line of item!.insertText.split('\n')) {
                expect(line).not.toMatch(/^ {2,}/);
                expect(line).not.toMatch(/^[ \t]+$/);
            }
        }

        const fsoItem = resolveKeywordCompletions('Sub Demo()\n    fso', 18).items.find((e) => e.label === 'fso');
        expect(fsoItem!.insertText.split('\n')).toContain('\t$0');

        const regionItem = resolveKeywordCompletions('Sub Demo()\n    region', 21).items.find((e) => e.label === 'region');
        expect(regionItem!.insertText.split('\n')[0]).toContain("'@Region");
        expect(regionItem!.insertText.split('\n')[2]).toBe("'@End Region");

        // Must never leak after a completed bracketed type (VS Code integration invariant).
        for (const line of ['Dim t As [Long] ', 'Dim r As Excel.[Range] ', 'Set c = New [Collection] ']) {
            const src = `Sub Demo()\n${line}`;
            expect(resolveKeywordCompletions(src, src.length).items).toEqual([]);
        }
    });

    it('generates host-appropriate Application state guards for Excel, Word, PowerPoint, and Access', () => {
        const src = ['Public Sub RunBatch()', '    Debug.Print 1', 'End Sub'].join('\n');
        const word = wrapProcedureInErrorHandler(src, 2, { stateGuardHost: 'word' });
        expect(word.changed).toBe(true);
        expect(word.source).toContain('Application.ScreenUpdating = False');
        expect(word.source).toContain('Application.ScreenUpdating = prevScreenUpdating');
        expect(word.source).not.toContain('XlCalculation');

        const ppt = wrapProcedureInErrorHandler(src, 2, { stateGuardHost: 'powerpoint' });
        expect(ppt.changed).toBe(true);
        expect(ppt.source).toContain('Application.DisplayAlerts = ppAlertsNone');
        expect(ppt.source).toContain('Application.DisplayAlerts = prevDisplayAlerts');

        const access = wrapProcedureInErrorHandler(src, 2, { stateGuardHost: 'access' });
        expect(access.changed).toBe(true);
        expect(access.source).toContain('Application.Echo False');
        expect(access.source).toContain('Application.Echo True');
    });
});
