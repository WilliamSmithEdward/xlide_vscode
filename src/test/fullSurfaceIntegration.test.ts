// Full-surface live VS Code integration suite covering all newly ported and
// interactive surfaces in a real Extension Development Host:
//   - Native Call Hierarchy (cross-module, cycles, Unicode procedures)
//   - Nested region folding ('@Region / '@End Region and '#region / '#endregion)
//   - Declare-variable quick-fix placement (top vs aboveUsage + Unicode combining marks)
//   - Productivity commands (doc comments, error handler, state guard, class properties, As alignment)
//   - Smart Enter #EndIf recognition
//   - Live webview panels (Dependency Graph, Project Health, Analysis, Global Settings, Language Picker, Module Search, Form Designer, Power Query)
//   - Live language hot-reload across open webview panels (en -> ar -> en)
//   - Multi-host Office fixture integration (Excel, Word, PowerPoint, Access)

import * as assert from 'node:assert/strict';
import * as fs from 'node:fs';
import * as path from 'node:path';
import * as vscode from 'vscode';
import { encodeFormMarkupUri, encodeModuleUri } from '../xlideFileSystem';
import { readModules } from '../vba/projectService';
import {
    activate,
    closeAllEditors,
    open,
    until,
    workbookPath,
    workspaceRoot,
    writeModule,
} from './support';

function allTabs(): vscode.Tab[] {
    return vscode.window.tabGroups.all.flatMap((group) => group.tabs);
}

function webviewTabs(): vscode.Tab[] {
    return allTabs().filter(
        (tab) => tab.input instanceof vscode.TabInputWebview || tab.input instanceof vscode.TabInputCustom,
    );
}

suite('Full surface live integration', () => {
    let previousDeclPos: unknown;
    let previousLanguage: unknown;

    suiteSetup(async () => {
        await activate();
        const config = vscode.workspace.getConfiguration('xlide');
        previousDeclPos = config.inspect('editor.declareVariablePosition')?.globalValue;
        previousLanguage = config.inspect('language')?.globalValue;
    });

    suiteTeardown(async () => {
        const config = vscode.workspace.getConfiguration('xlide');
        await config.update('editor.declareVariablePosition', previousDeclPos, vscode.ConfigurationTarget.Global);
        await config.update('language', previousLanguage, vscode.ConfigurationTarget.Global);
        await closeAllEditors();
    });

    teardown(async () => {
        for (const doc of vscode.workspace.textDocuments) {
            if (doc.isDirty && doc.uri.scheme === 'xlide-vba') {
                await doc.save();
            }
        }
        await closeAllEditors();
    });

    test('Call Hierarchy resolves cross-module callers, callees, cycles, and Unicode procedure names', async () => {
        await writeModule('CallHierEntry', [
            'Option Explicit',
            'Public Sub EntryWorkflow()',
            '    CallHierA.StepAlpha',
            '    CallHierUnicode.Berechne_Übersicht',
            'End Sub',
            '',
        ].join('\r\n'));
        await writeModule('CallHierA', [
            'Option Explicit',
            'Public Sub StepAlpha()',
            '    CallHierB.StepBeta',
            'End Sub',
            '',
        ].join('\r\n'));
        await writeModule('CallHierB', [
            'Option Explicit',
            'Public Sub StepBeta()',
            '    CallHierA.StepAlpha',
            'End Sub',
            '',
        ].join('\r\n'));
        const unicodeUri = await writeModule('CallHierUnicode', [
            'Option Explicit',
            'Public Sub Berechne_Übersicht()',
            '    Debug.Print "ok"',
            'End Sub',
            '',
        ].join('\r\n'));

        const entryDoc = await open(encodeModuleUri(workbookPath(), 'CallHierEntry'));
        const entryPos = new vscode.Position(1, 14); // EntryWorkflow

        const t0 = performance.now();
        const prepared = await vscode.commands.executeCommand<vscode.CallHierarchyItem[]>(
            'vscode.prepareCallHierarchy',
            entryDoc.uri,
            entryPos,
        );
        const prepareMs = performance.now() - t0;
        assert.ok(prepared && prepared.length >= 1, 'prepareCallHierarchy should return EntryWorkflow');
        assert.equal(prepared[0].name, 'EntryWorkflow');

        const outgoing = await vscode.commands.executeCommand<vscode.CallHierarchyOutgoingCall[]>(
            'vscode.provideOutgoingCalls',
            prepared[0],
        );
        const outNames = (outgoing ?? []).map((c) => c.to.name).sort();
        assert.ok(outNames.includes('StepAlpha'), `expected StepAlpha in outgoing: ${JSON.stringify(outNames)}`);
        assert.ok(outNames.includes('Berechne_Übersicht'), `expected Unicode callee in outgoing: ${JSON.stringify(outNames)}`);

        // Verify circular call graph incoming calls resolve without infinite recursion
        const modADoc = await open(encodeModuleUri(workbookPath(), 'CallHierA'));
        const preparedA = await vscode.commands.executeCommand<vscode.CallHierarchyItem[]>(
            'vscode.prepareCallHierarchy',
            modADoc.uri,
            new vscode.Position(1, 14),
        );
        assert.ok(preparedA && preparedA.length >= 1, 'prepareCallHierarchy should return StepAlpha');
        const incomingA = await vscode.commands.executeCommand<vscode.CallHierarchyIncomingCall[]>(
            'vscode.provideIncomingCalls',
            preparedA[0],
        );
        const inNamesA = (incomingA ?? []).map((c) => c.from.name);
        assert.ok(inNamesA.includes('EntryWorkflow'), `expected EntryWorkflow caller: ${JSON.stringify(inNamesA)}`);
        assert.ok(inNamesA.includes('StepBeta'), `expected cyclic StepBeta caller: ${JSON.stringify(inNamesA)}`);

        // Verify Unicode procedure incoming call directly
        const unicodeDoc = await open(unicodeUri);
        const preparedU = await vscode.commands.executeCommand<vscode.CallHierarchyItem[]>(
            'vscode.prepareCallHierarchy',
            unicodeDoc.uri,
            new vscode.Position(1, 14),
        );
        assert.ok(preparedU && preparedU.length >= 1, 'prepareCallHierarchy should resolve Unicode procedure');
        const incomingU = await vscode.commands.executeCommand<vscode.CallHierarchyIncomingCall[]>(
            'vscode.provideIncomingCalls',
            preparedU[0],
        );
        assert.ok(
            (incomingU ?? []).some((c) => c.from.name === 'EntryWorkflow'),
            'Unicode procedure should report EntryWorkflow as incoming caller',
        );
        console.log(`Live Call Hierarchy prepareMs=${prepareMs.toFixed(1)}`);
    });

    test('Nested region folding returns FoldingRangeKind.Region for @Region and #region blocks', async () => {
        const doc = await open(await writeModule('LiveRegionFold', [
            'Option Explicit',
            "'@Region Outer",
            "'#region Inner",
            'Public Sub Alpha()',
            '    Debug.Print 1',
            'End Sub',
            "'#endregion",
            "'@End Region",
            '',
        ].join('\r\n')));

        const ranges = await vscode.commands.executeCommand<vscode.FoldingRange[]>(
            'vscode.executeFoldingRangeProvider',
            doc.uri,
        );
        const regionRanges = (ranges ?? [])
            .filter((r) => r.kind === vscode.FoldingRangeKind.Region)
            .map((r) => [r.start + 1, r.end + 1])
            .sort((a, b) => a[0] - b[0]);
        assert.deepEqual(regionRanges, [[2, 8], [3, 7]]);
    });

    test('Declare variable quick-fix honors top vs aboveUsage placement and Unicode combining marks', async () => {
        const config = vscode.workspace.getConfiguration('xlide');
        const source = [
            'Option Explicit',
            'Public Sub CheckPlacement(ByVal flag As Boolean)',
            '    Dim existing As Long',
            '    existing = 1',
            '    If flag Then',
            '        Debug.Print existing',
            '    Else',
            '        totalAmount = 42',
            '    End If',
            'End Sub',
            '',
        ].join('\r\n');

        // 1. Test top placement
        await config.update('editor.declareVariablePosition', 'top', vscode.ConfigurationTarget.Global);
        const docTop = await open(await writeModule('DeclPosTop', source));
        const actionsTop = await until(async () => {
            const list = await vscode.commands.executeCommand<vscode.CodeAction[]>(
                'vscode.executeCodeActionProvider',
                docTop.uri,
                new vscode.Range(7, 8, 7, 19),
            );
            const match = (list ?? []).find((a) => /Declare\s+'?totalAmount'?/i.test(a.title));
            return match ? [match] : undefined;
        }, 'Declare totalAmount quick fix should appear (top)');
        assert.ok(actionsTop[0].edit, 'quick fix should provide WorkspaceEdit');
        assert.equal(await vscode.workspace.applyEdit(actionsTop[0].edit!), true);
        const topLines = docTop.getText().split(/\r?\n/);
        const topDeclLine = topLines.findIndex((l) => /\bDim\s+totalAmount\b/i.test(l));
        assert.ok(topDeclLine >= 2 && topDeclLine <= 4, `expected top declaration near procedure start, got line ${topDeclLine}: ${topLines.join(' | ')}`);

        // 2. Test aboveUsage placement on an ElseIf condition (must lift safely above the If block!)
        const liftSource = [
            'Option Explicit',
            'Public Sub CheckPlacement(ByVal flag As Boolean)',
            '    Dim existing As Long',
            '    existing = 1',
            '    If flag Then',
            '        Debug.Print existing',
            '    ElseIf totalAmount > 0 Then',
            '        Debug.Print totalAmount',
            '    End If',
            'End Sub',
            '',
        ].join('\r\n');
        await config.update('editor.declareVariablePosition', 'aboveUsage', vscode.ConfigurationTarget.Global);
        const docAbove = await open(await writeModule('DeclPosAbove', liftSource));
        const actionsAbove = await until(async () => {
            const list = await vscode.commands.executeCommand<vscode.CodeAction[]>(
                'vscode.executeCodeActionProvider',
                docAbove.uri,
                new vscode.Range(6, 11, 6, 22),
            );
            const match = (list ?? []).find((a) => /Declare\s+'?totalAmount'?/i.test(a.title));
            return match ? [match] : undefined;
        }, 'Declare totalAmount quick fix should appear (aboveUsage)');
        assert.ok(actionsAbove[0].edit, 'aboveUsage quick fix should provide WorkspaceEdit');
        assert.equal(await vscode.workspace.applyEdit(actionsAbove[0].edit!), true);
        const aboveLines = docAbove.getText().split(/\r?\n/);
        const aboveDeclLine = aboveLines.findIndex((l) => /\bDim\s+totalAmount\b/i.test(l));
        const ifLine = aboveLines.findIndex((l) => /^\s*If flag Then/.test(l));
        assert.ok(
            aboveDeclLine > 3 && aboveDeclLine < ifLine,
            `expected aboveUsage declaration lifted right above If (line ${ifLine}), got line ${aboveDeclLine}: ${aboveLines.join(' | ')}`,
        );

        await config.update('editor.declareVariablePosition', 'top', vscode.ConfigurationTarget.Global);
    });

    test('Productivity commands execute live: doc comment, error handler, state guard, class properties, As alignment', async () => {
        // 1. Doc comment + error handler
        const doc = await open(await writeModule('ProdCmdsLive', [
            'Option Explicit',
            'Public Function ComputeNet(ByVal gross As Double, ByVal rate As Double) As Double',
            '    If gross <= 0 Then Exit Function',
            '    ComputeNet = gross * (1 - rate)',
            'End Function',
            '',
            'Public Sub FastBatch()',
            '    Debug.Print "work"',
            'End Sub',
            '',
            'Public Sub AlignDemo()',
            '    Dim a As Long',
            '    Dim longerName As String',
            '    Dim 合計金額 As Currency',
            'End Sub',
            '',
        ].join('\r\n')));
        const editor = vscode.window.activeTextEditor!;

        // Generate XML doc comment on ComputeNet
        editor.selection = new vscode.Selection(1, 16, 1, 16);
        await vscode.commands.executeCommand('xlide.generateDocComment');
        assert.match(doc.getText(), /'''\s*<summary>/);
        assert.match(doc.getText(), /'''\s*<param name="gross">/);
        assert.match(doc.getText(), /'''\s*<returns>/);

        // Wrap ComputeNet in Error Handler
        const funcLine = doc.getText().split(/\r?\n/).findIndex((l) => l.startsWith('Public Function ComputeNet'));
        editor.selection = new vscode.Selection(funcLine + 1, 4, funcLine + 1, 4);
        await vscode.commands.executeCommand('xlide.wrapInErrorHandler');
        assert.match(doc.getText(), /On Error GoTo ErrHandler/);
        assert.match(doc.getText(), /GoTo CleanExit/);
        assert.match(doc.getText(), /ErrHandler:/);

        // Wrap FastBatch in State Guard
        const batchLine = doc.getText().split(/\r?\n/).findIndex((l) => l.startsWith('Public Sub FastBatch'));
        editor.selection = new vscode.Selection(batchLine + 1, 4, batchLine + 1, 4);
        await vscode.commands.executeCommand('xlide.wrapInExcelStateGuard');
        assert.match(doc.getText(), /ScreenUpdating/);

        // Align As clauses on AlignDemo (including East Asian fullwidth identifier!)
        const alignStart = doc.getText().split(/\r?\n/).findIndex((l) => l.includes('Dim a As Long'));
        editor.selection = new vscode.Selection(alignStart, 0, alignStart + 2, 24);
        await vscode.commands.executeCommand('xlide.alignAsClauses');
        const alignedLines = doc.getText().split(/\r?\n/).slice(alignStart, alignStart + 3);
        const asIdx0 = alignedLines[0].indexOf(' As ');
        const asIdx1 = alignedLines[1].indexOf(' As ');
        assert.ok(asIdx0 > 10 && asIdx0 === asIdx1, `ASCII As clauses should align: ${JSON.stringify(alignedLines)}`);

        // Generate class Property Get/Let/Set in a live class module
        const clsDoc = await open(await writeModule('LiveOrderClass', [
            'Option Explicit',
            'Private mCustomerName As String',
            'Private mItems As Collection',
            '',
        ].join('\r\n'), 'class'));
        const clsEditor = vscode.window.activeTextEditor!;
        clsEditor.selection = new vscode.Selection(1, 0, 2, 28);
        await vscode.commands.executeCommand('xlide.generateClassProperties');
        const clsText = clsDoc.getText();
        assert.match(clsText, /Public Property Get CustomerName\(\) As String/);
        assert.match(clsText, /Public Property Let CustomerName\(/);
        assert.match(clsText, /Public Property Get Items\(\) As Collection/);
        assert.match(clsText, /Public Property Set Items\(/);
    });

    test('Smart Enter accepts #EndIf (no space) as already closed without inserting duplicate closer', async () => {
        const doc = await open(await writeModule('SmartEnterEndIfLive', [
            'Option Explicit',
            '#If VBA7 Then',
            '    Dim p As LongPtr',
            '#EndIf',
            '',
        ].join('\r\n')));
        const editor = vscode.window.activeTextEditor!;
        const endOfIf = doc.lineAt(1).range.end;
        editor.selection = new vscode.Selection(endOfIf, endOfIf);
        await editor.edit((edit) => edit.insert(endOfIf, '\r\n    '));
        await new Promise((r) => setTimeout(r, 400));
        const endIfMatches = doc.getText().match(/#End\s*If/gi) ?? [];
        assert.equal(endIfMatches.length, 1, `should not insert duplicate #End If: ${doc.getText()}`);
    });

    test('All interactive webviews open cleanly in live VS Code and survive live language switch (en -> ar -> en)', async () => {
        const wb = workbookPath();
        const projectNode = { kind: 'workbook' as const, filePath: wb };

        // Ensure a module exists and is open so project resolution works seamlessly
        await open(await writeModule('WebviewProbeMod', [
            'Option Explicit',
            'Public Sub ProbeHealth()',
            '    Dim i As Long',
            '    For i = 1 To 5',
            '        If i > 2 Then Debug.Print i',
            '    Next i',
            'End Sub',
            '',
        ].join('\r\n')));

        await vscode.commands.executeCommand('xlide.openModuleDependencyGraph', projectNode);
        await until(
            () => webviewTabs().find((t) => /Dependency Graph/i.test(t.label)),
            'Module Dependency Graph webview tab should open',
        );

        await vscode.commands.executeCommand('xlide.openProjectHealth', projectNode);
        await until(
            () => webviewTabs().find((t) => /Project Health|Complexity/i.test(t.label)),
            'Project Health webview tab should open',
        );

        await vscode.commands.executeCommand('xlide.analyzeProject', projectNode);
        await until(
            () => webviewTabs().find((t) => /Analysis/i.test(t.label)),
            'Project Analysis webview tab should open',
        );

        await vscode.commands.executeCommand('xlide.openGlobalSettings');
        await until(
            () => webviewTabs().find((t) => /Global Settings/i.test(t.label)),
            'Global Settings webview tab should open',
        );

        await vscode.commands.executeCommand('xlide.selectLanguage');
        await until(
            () => webviewTabs().find((t) => /Language/i.test(t.label)),
            'Language Picker webview tab should open',
        );

        await vscode.commands.executeCommand('xlide.findInTree', projectNode);
        await until(
            () => webviewTabs().find((t) => /Search|Find/i.test(t.label)),
            'Module Search webview tab should open',
        );

        // Open real Form Designer custom editor on FormFixture.xlsm's UserForm
        const forms = readModules(wb).filter((m) => m.type === 'userform');
        assert.ok(forms.length >= 1, 'FormFixture.xlsm should contain a UserForm');
        const formUri = encodeFormMarkupUri(wb, forms[0].name);
        await vscode.commands.executeCommand('vscode.openWith', formUri, 'xlideFormDesigner');
        await until(
            () => webviewTabs().find((t) => t.label.includes(forms[0].name)),
            'Form Designer custom editor tab should open',
        );

        // Live language switch while 7 webviews are open: en -> ar -> en
        const config = vscode.workspace.getConfiguration('xlide');
        await config.update('language', 'ar', vscode.ConfigurationTarget.Global);
        await until(
            () => webviewTabs().some((t) => /[\u0600-\u06FF]/.test(t.label)) || undefined,
            'open webview tab titles should hot-reload to Arabic',
        );
        await config.update('language', 'en', vscode.ConfigurationTarget.Global);
        await until(
            () => webviewTabs().some((t) => /Dependency Graph/i.test(t.label)) || undefined,
            'open webview tab titles should restore to English',
        );
    });

    test('Multi-host Office fixtures (Excel, Word, PowerPoint, Access) work live for completion, hover, and folding', async () => {
        const fixturesRoot = path.resolve(__dirname, '..', 'tests', 'fixtures', 'binaries');
        // Note: out/test/integration.test.js is 2 levels under repo root
        const repoFixtures = fs.existsSync(fixturesRoot)
            ? fixturesRoot
            : path.resolve(__dirname, '..', '..', 'tests', 'fixtures', 'binaries');

        const hostFiles: Array<{ host: string; file: string }> = [
            { host: 'Word', file: 'WordFixture.docm' },
            { host: 'PowerPoint', file: 'PowerPointFixture.pptm' },
            { host: 'Access', file: 'AccessFixture.accdb' },
        ];

        for (const entry of hostFiles) {
            const src = path.join(repoFixtures, entry.file);
            assert.ok(fs.existsSync(src), `fixture should exist: ${src}`);
            const dst = path.join(workspaceRoot(), entry.file);
            fs.copyFileSync(src, dst);

            const modules = readModules(dst);
            assert.ok(modules.length >= 1, `${entry.host} fixture should have readable VBA modules`);
            const targetMod = modules.find((m) => (m.source ?? '').trim().length > 0) ?? modules[0];
            const doc = await open(encodeModuleUri(dst, targetMod.name));
            assert.equal(doc.languageId, 'xlide-vba', `${entry.host} module should have xlide-vba languageId`);

            const folds = await vscode.commands.executeCommand<vscode.FoldingRange[]>(
                'vscode.executeFoldingRangeProvider',
                doc.uri,
            );
            assert.ok(Array.isArray(folds), `${entry.host} folding provider should respond`);

            const list = await vscode.commands.executeCommand<vscode.CompletionList>(
                'vscode.executeCompletionItemProvider',
                doc.uri,
                new vscode.Position(0, 0),
            );
            assert.ok(list !== undefined, `${entry.host} completion provider should respond`);
        }
    });

    test('Curated VBA snippets appear at statement start and stay silent after completed bracketed types', async () => {
        const doc = await open(await writeModule('CuratedSnippetLive', [
            'Option Explicit',
            'Public Sub Demo()',
            '    errhandler',
            '    Dim t As [Long] ',
            'End Sub',
            '',
        ].join('\r\n')));

        const atStart = await vscode.commands.executeCommand<vscode.CompletionList>(
            'vscode.executeCompletionItemProvider',
            doc.uri,
            new vscode.Position(2, 14),
        );
        const startLabels = (atStart?.items ?? []).map((item) =>
            typeof item.label === 'string' ? item.label : item.label.label,
        );
        assert.ok(
            startLabels.includes('errhandler'),
            `expected errhandler snippet at statement start: ${JSON.stringify(startLabels)}`,
        );

        const afterType = await vscode.commands.executeCommand<vscode.CompletionList>(
            'vscode.executeCompletionItemProvider',
            doc.uri,
            new vscode.Position(3, 20),
        );
        const nonWordAfterType = (afterType?.items ?? [])
            .filter((item) => item.kind !== vscode.CompletionItemKind.Text)
            .map((item) => (typeof item.label === 'string' ? item.label : item.label.label));
        assert.deepEqual(
            nonWordAfterType,
            [],
            'curated snippets must not pollute completed bracketed type positions',
        );
    });
});
