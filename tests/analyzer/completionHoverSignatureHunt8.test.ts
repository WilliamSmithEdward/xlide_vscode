// Regression tests: round-8 completion, hover, signature help, and navigation correctness hunt.

import { describe, expect, it } from 'vitest';
import { resolveMemberCompletions, resolveMemberCompletionNamed } from '../../src/analyzer/completion/memberAccess';
import { resolveSignatureHelp } from '../../src/analyzer/signature/signatureHelp';
import { resolveHover } from '../../src/analyzer/hover/resolveHover';
import { callableCompletionShouldInsertParens } from '../../src/analyzer/call/callContext';
import { buildVbaProjectIndex } from '../../src/vbaProjectAnalysis';
import { sourceMemberDefinitionsAt, collectSymbolReferences } from '../../src/vbaReferenceResolution';
import { EXCEL_OBJECT_MODEL } from '../../src/analyzer/host/excelObjectModel';
import { getWordObjectModel } from '../../src/analyzer/host/wordObjectModel';

describe('Round 8 completion, hover, signature help, and navigation correctness', () => {
	it('resolves leading-dot With arguments in parenless calls (Workbooks.Open .Value, MsgBox .Address, Debug.Assert .Count)', () => {
		const src = [
			'Sub Test()',
			'    With Range("A1")',
			'        Workbooks.Open .Value',
			'        MsgBox .Address',
			'        Debug.Assert .Count > 0',
			'    End With',
			'End Sub',
			'',
		].join('\n');
		const valEnd = src.indexOf('.Value') + '.Value'.length;
		const addrEnd = src.indexOf('.Address') + '.Address'.length;
		const cntEnd = src.indexOf('.Count') + '.Count'.length;

		expect(resolveMemberCompletionNamed(src, valEnd, 'Value', { model: EXCEL_OBJECT_MODEL })?.owner).toBe('Excel.Range');
		expect(resolveMemberCompletionNamed(src, addrEnd, 'Address', { model: EXCEL_OBJECT_MODEL })?.owner).toBe('Excel.Range');
		expect(resolveMemberCompletionNamed(src, cntEnd, 'Count', { model: EXCEL_OBJECT_MODEL })?.owner).toBe('Excel.Range');
	});

	it('tracks named arguments (:=), single-line If Then/Else, comparison =, and Property Get over Property Let in signature help', () => {
		const namedParenless = 'Sub Test()\n    MsgBox Title:="My App", Prompt:="Hello"\nEnd Sub\n';
		const atTitle = resolveSignatureHelp(namedParenless, namedParenless.indexOf('"My App"') + 2);
		expect(atTitle?.parameters[atTitle.activeParameter]?.label).toMatch(/\bTitle\b/i);
		const atPrompt = resolveSignatureHelp(namedParenless, namedParenless.indexOf('"Hello"') + 2);
		expect(atPrompt?.parameters[atPrompt.activeParameter]?.label).toMatch(/\bPrompt\b/i);

		const singleIf = 'Sub Test(cond As Boolean)\n    If cond Then MsgBox "Hi", \n    If cond Then x = 1 Else MsgBox "Hi", \nEnd Sub\n';
		const sigThen = resolveSignatureHelp(singleIf, singleIf.indexOf('MsgBox "Hi", ') + 'MsgBox "Hi", '.length);
		expect(sigThen?.activeParameter).toBe(1);
		const sigElse = resolveSignatureHelp(singleIf, singleIf.lastIndexOf('MsgBox "Hi", ') + 'MsgBox "Hi", '.length);
		expect(sigElse?.activeParameter).toBe(1);

		// Sub completion after `If cond Then` must NOT insert `()`; after `:=` it SHOULD.
		const calcLine = 'Sub Test(cond As Boolean)\n    If cond Then Application.Calc';
		expect(callableCompletionShouldInsertParens(calcLine, calcLine.length)).toBe(false);
		const namedExprLine = 'Sub Test()\n    MsgBox Title:=Le';
		expect(callableCompletionShouldInsertParens(namedExprLine, namedExprLine.length)).toBe(true);

		// Comparison `=` in parenless call argument
		const cmpLine = 'Sub Test(x As Long)\n    MsgBox x = 1, \nEnd Sub\n';
		const sigCmp = resolveSignatureHelp(cmpLine, cmpLine.indexOf('x = 1, ') + 'x = 1, '.length);
		expect(sigCmp?.activeParameter).toBe(1);

		// Property Let declared before Property Get
		const propSrc = [
			'Public Property Let Item(ByVal idx As Long, ByVal val As String)',
			'End Property',
			'Public Property Get Item(ByVal idx As Long) As String',
			'End Property',
			'Sub Test()',
			'    Dim s As String',
			'    s = Item(1)',
			'End Sub',
			'',
		].join('\n');
		const propSig = resolveSignatureHelp(propSrc, propSrc.indexOf('Item(1)') + 'Item('.length);
		expect(propSig?.parameters).toHaveLength(1);
	});

	it('does not misresolve bang (!) dictionary lookups as bare locals or runtime functions in hover', () => {
		const src = [
			'Sub Test(rs As Object)',
			'    Dim x As Long',
			'    Debug.Print rs!x',
			'    Debug.Print rs!Date',
			'End Sub',
			'',
		].join('\n');
		expect(resolveHover(src, src.indexOf('rs!x') + 3, { model: EXCEL_OBJECT_MODEL })).toBeUndefined();
		expect(resolveHover(src, src.indexOf('rs!Date') + 4, { model: EXCEL_OBJECT_MODEL })).toBeUndefined();
	});

	it('resolves module-qualified project UDTs (ModTypes.TPoint) and avoids over-indexing collection arrays', () => {
		const typesSrc = [
			'Option Explicit',
			'Public Type TPoint',
			'    X As Long',
			'    Y As Long',
			'End Type',
			'',
		].join('\n');
		const mainSrc = [
			'Option Explicit',
			'Sub Test()',
			'    Dim pt As ModTypes.TPoint',
			'    pt.',
			'End Sub',
			'',
		].join('\n');
		const index = buildVbaProjectIndex([
			{ moduleName: 'ModTypes', moduleKind: 'standard', source: typesSrc },
			{ moduleName: 'Main', moduleKind: 'standard', source: mainSrc },
		]);
		const ptCompletions = resolveMemberCompletions(mainSrc, mainSrc.indexOf('pt.') + 3, {
			projectClassMembers: index.projectMemberSurfaces('Main'),
		});
		expect(ptCompletions.map((c) => c.name)).toEqual(expect.arrayContaining(['X', 'Y']));

		// Array of collection type: wbs(1). -> Excel.Workbooks (not Excel.Workbook); wbs. -> []
		const arrSrc = [
			'Sub Test()',
			'    Dim wbs(1 To 3) As Workbooks',
			'    wbs(1).',
			'    wbs.',
			'End Sub',
			'',
		].join('\n');
		const indexedItems = resolveMemberCompletions(arrSrc, arrSrc.indexOf('wbs(1).') + 'wbs(1).'.length, {
			model: EXCEL_OBJECT_MODEL,
		});
		expect(indexedItems.some((item) => item.name === 'Open' && item.owner === 'Excel.Workbooks')).toBe(true);
		const unindexedItems = resolveMemberCompletions(arrSrc, arrSrc.indexOf('wbs.') + 'wbs.'.length, {
			model: EXCEL_OBJECT_MODEL,
		});
		expect(unindexedItems).toEqual([]);

		// Word host parity: Dim docs(1 To 2) As Documents -> docs(1). has Word.Documents.Open
		const wordArrSrc = 'Sub Test()\n    Dim docs(1 To 2) As Documents\n    docs(1).\nEnd Sub\n';
		const wordItems = resolveMemberCompletions(wordArrSrc, wordArrSrc.indexOf('docs(1).') + 'docs(1).'.length, {
			model: getWordObjectModel(),
		});
		expect(wordItems.map((item) => `${item.owner}.${item.name}`)).toContain('Word.Documents.Count');
	});

	it('resolves cross-module exported variable and function member accesses in Go-to-Definition and Find References', () => {
		const widgetSrc = [
			'Option Explicit',
			'Public Sub DoWork()',
			'End Sub',
			'',
		].join('\n');
		const mod1Src = [
			'Option Explicit',
			'Public gWidget As Widget',
			'Public Function MakeWidget() As Widget',
			'    Set MakeWidget = New Widget',
			'End Function',
			'',
		].join('\n');
		const mod2Src = [
			'Option Explicit',
			'Sub Test()',
			'    gWidget.DoWork',
			'    MakeWidget.DoWork',
			'End Sub',
			'',
		].join('\n');
		const rawModules = [
			{ moduleName: 'Widget', moduleKind: 'class' as const, source: widgetSrc },
			{ moduleName: 'Module1', moduleKind: 'standard' as const, source: mod1Src },
			{ moduleName: 'Module2', moduleKind: 'standard' as const, source: mod2Src },
		];
		const index = buildVbaProjectIndex(rawModules);
		const vbaModules = rawModules.map((m) => ({
			moduleName: m.moduleName,
			type: m.moduleKind,
			source: m.source,
		}));

		const def1 = sourceMemberDefinitionsAt(
			mod2Src,
			'DoWork',
			mod2Src.indexOf('gWidget.DoWork') + 'gWidget.DoWork'.length,
			index,
			vbaModules,
			'Module2',
			'standard',
		);
		expect(def1.some((d) => d.moduleName === 'Widget')).toBe(true);

		const def2 = sourceMemberDefinitionsAt(
			mod2Src,
			'DoWork',
			mod2Src.indexOf('MakeWidget.DoWork') + 'MakeWidget.DoWork'.length,
			index,
			vbaModules,
			'Module2',
			'standard',
		);
		expect(def2.some((d) => d.moduleName === 'Widget')).toBe(true);

		const byModule = new Map(vbaModules.map((m) => [m.moduleName.toLowerCase(), m]));
		const refs = collectSymbolReferences(
			byModule,
			index,
			vbaModules,
			mod2Src,
			'Module2',
			byModule.get('module2'),
			'DoWork',
			mod2Src.indexOf('gWidget.DoWork') + 'gWidget.DoWork'.length,
			mod2Src.indexOf('gWidget.DoWork') + 'gWidget.'.length,
			true,
		);
		const mod2Refs = refs.references.filter((r) => r.moduleName === 'Module2');
		expect(mod2Refs).toHaveLength(2);
	});
});
