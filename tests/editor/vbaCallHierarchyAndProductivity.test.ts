import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const mocks = vi.hoisted(() => {
    const registeredCommands = new Map<string, (...args: unknown[]) => unknown>();
    const configValues = new Map<string, unknown>();

    return {
        registeredCommands,
        configValues,
        textDocuments: [] as unknown[],
        applyEdit: vi.fn(),
        openTextDocument: vi.fn(),
        showTextDocument: vi.fn(),
        showQuickPick: vi.fn(),
        showInputBox: vi.fn(),
        showInformationMessage: vi.fn(),
        showWarningMessage: vi.fn(),
        showErrorMessage: vi.fn(),
        setStatusBarMessage: vi.fn(),
    };
});

vi.mock('vscode', async () => {
    const helper = await import('../helpers/vscodeMock');

    class MockPosition {
        constructor(
            public readonly line: number,
            public readonly character: number,
        ) {}
    }

    class MockRange {
        readonly start: MockPosition;
        readonly end: MockPosition;
        constructor(
            a: MockPosition | number,
            b: MockPosition | number,
            c?: number,
            d?: number,
        ) {
            if (typeof a === 'number' && typeof b === 'number' && typeof c === 'number' && typeof d === 'number') {
                this.start = new MockPosition(a, b);
                this.end = new MockPosition(c, d);
            } else {
                this.start = a as MockPosition;
                this.end = b as MockPosition;
            }
        }
        get isEmpty(): boolean {
            return (
                this.start.line === this.end.line &&
                this.start.character === this.end.character
            );
        }
    }

    class MockSelection extends MockRange {
        readonly anchor: MockPosition;
        readonly active: MockPosition;
        constructor(anchor: MockPosition, active: MockPosition) {
            const forward =
                anchor.line < active.line ||
                (anchor.line === active.line && anchor.character <= active.character);
            super(forward ? anchor : active, forward ? active : anchor);
            this.anchor = anchor;
            this.active = active;
        }
    }

    class MockWorkspaceEdit {
        readonly replacements: Array<{ uri: unknown; range: MockRange; newText: string }> = [];
        replace(uri: unknown, range: MockRange, newText: string): void {
            this.replacements.push({ uri, range, newText });
        }
        insert(uri: unknown, position: MockPosition, newText: string): void {
            this.replacements.push({
                uri,
                range: new MockRange(position, position),
                newText,
            });
        }
    }

    class MockCallHierarchyItem {
        constructor(
            public kind: number,
            public name: string,
            public detail: string,
            public uri: unknown,
            public range: MockRange,
            public selectionRange: MockRange,
        ) {}
    }

    class MockCallHierarchyIncomingCall {
        constructor(
            public from: MockCallHierarchyItem,
            public fromRanges: MockRange[],
        ) {}
    }

    class MockCallHierarchyOutgoingCall {
        constructor(
            public to: MockCallHierarchyItem,
            public fromRanges: MockRange[],
        ) {}
    }

    return helper.vscodeMock({
        Position: MockPosition,
        Range: MockRange,
        Selection: MockSelection,
        WorkspaceEdit: MockWorkspaceEdit,
        CallHierarchyItem: MockCallHierarchyItem,
        CallHierarchyIncomingCall: MockCallHierarchyIncomingCall,
        CallHierarchyOutgoingCall: MockCallHierarchyOutgoingCall,
        SymbolKind: {
            File: 0,
            Module: 1,
            Namespace: 2,
            Package: 3,
            Class: 4,
            Method: 5,
            Property: 6,
            Field: 7,
            Constructor: 8,
            Enum: 9,
            Interface: 10,
            Function: 11,
            Variable: 12,
            Constant: 13,
        },
        commands: {
            executeCommand: vi.fn(),
            registerCommand: vi.fn((id: string, cb: (...args: unknown[]) => unknown) => {
                mocks.registeredCommands.set(id, cb);
                return new helper.Disposable(() => {
                    mocks.registeredCommands.delete(id);
                });
            }),
        },
        window: {
            activeTextEditor: undefined as unknown,
            showQuickPick: mocks.showQuickPick,
            showInputBox: mocks.showInputBox,
            showInformationMessage: mocks.showInformationMessage,
            showWarningMessage: mocks.showWarningMessage,
            showErrorMessage: mocks.showErrorMessage,
            setStatusBarMessage: mocks.setStatusBarMessage,
            showTextDocument: mocks.showTextDocument,
        },
        workspace: {
            textDocuments: mocks.textDocuments,
            applyEdit: mocks.applyEdit,
            openTextDocument: mocks.openTextDocument,
            getConfiguration: vi.fn((section?: string) => ({
                get: (key: string, fallback?: unknown) => {
                    const fullKey = section ? `${section}.${key}` : key;
                    return mocks.configValues.has(fullKey)
                        ? mocks.configValues.get(fullKey)
                        : fallback;
                },
                inspect: () => ({}),
            })),
        },
    });
});

import * as vscode from 'vscode';
import { VbaCallHierarchyProvider } from '../../src/vbaCallHierarchy';
import { registerProductivityCommands } from '../../src/commands/productivityCommands';
import type { CommandDeps } from '../../src/commands/shared';
import type { XlideNode } from '../../src/projectExplorer';
import type { VbaProjectIndexService } from '../../src/vbaProjectIndexService';
import { encodeModuleUri } from '../../src/xlideFileSystem';
import { lineStartOffsets, lineIndexOf } from '../../src/vbaSourceScan';
import { resetUiMessages, setUiMessages } from '../../src/uiI18n';

const EXCEL_PROJECT = process.platform === 'win32' ? 'C:\\work\\Sales.xlsm' : '/work/Sales.xlsm';
const WORD_PROJECT = process.platform === 'win32' ? 'C:\\work\\Report.docm' : '/work/Report.docm';
const PPT_PROJECT = process.platform === 'win32' ? 'C:\\work\\Deck.pptm' : '/work/Deck.pptm';
const ACCESS_PROJECT = process.platform === 'win32' ? 'C:\\work\\Orders.accdb' : '/work/Orders.accdb';
const VB6_PROJECT = process.platform === 'win32' ? 'C:\\work\\App.vbp' : '/work/App.vbp';

const PRODUCTIVITY_UI_CATALOG: Readonly<Record<string, string>> = {
    'ui.commands.productivity.openModuleFirst': 'XLIDE: Open a VBA module first.',
    'ui.commands.productivity.couldNotApplyEdit': 'XLIDE: Could not apply the edit.',
    'ui.commands.productivity.docComment.summaryPlaceholder': 'Describe {name}.',
    'ui.commands.productivity.docComment.paramPlaceholder': 'The {name} value ({type}).',
    'ui.commands.productivity.docComment.returnsPlaceholder': 'The return value ({returnType}).',
    'ui.commands.productivity.docComment.noProcedure':
        'XLIDE: Place the cursor inside a Sub, Function, or Property to generate a doc comment.',
    'ui.commands.productivity.docComment.alreadyDocumented':
        'XLIDE: This procedure already has an XML doc comment.',
    'ui.commands.productivity.docComment.insertedStatus': 'XLIDE: Generated doc comment for {name}',
    'ui.commands.productivity.errorHandler.noProcedure':
        'XLIDE: Place the cursor inside a Sub, Function, or Property to wrap it in an error handler.',
    'ui.commands.productivity.errorHandler.alreadyHandled':
        'XLIDE: This procedure already contains an On Error GoTo handler.',
    'ui.commands.productivity.errorHandler.wrappedStatus': 'XLIDE: Wrapped procedure in error handler',
    'ui.commands.productivity.errorHandler.wrappedExcelStateStatus':
        'XLIDE: Wrapped procedure in error handler with application state guard',
    'ui.commands.productivity.classProperties.noFields':
        'XLIDE: Select one or more Private or Dim class fields (such as mName or _count) without existing properties.',
    'ui.commands.productivity.classProperties.generatedStatus': 'XLIDE: Generated Property accessors',
    'ui.commands.productivity.alignAs.alreadyAlignedStatus': 'XLIDE: As clauses are already aligned',
    'ui.commands.productivity.alignAs.alignedStatus': 'XLIDE: Aligned As clauses',
    'ui.commands.productivity.newModuleFromTemplate.noProject':
        'XLIDE: Select a project in the XLIDE Explorer, or open a project module first.',
    'ui.commands.productivity.newModuleFromTemplate.pickTitle': 'New VBA Module from Template',
    'ui.commands.productivity.newModuleFromTemplate.pickPlaceholder': 'Choose a module template',
    'ui.commands.productivity.newModuleFromTemplate.namePrompt': 'Enter a name for the new VBA module',
    'ui.commands.productivity.newModuleFromTemplate.moduleAlreadyExists':
        'A module named "{name}" already exists in this project',
    'ui.commands.productivity.newModuleFromTemplate.createdStatus': 'XLIDE: Created module {name}',
    'ui.commands.productivity.newModuleFromTemplate.failedError':
        'XLIDE: Failed to create module from template: {error}',
    'ui.commands.productivity.template.kindStandard': 'Standard module (default: {defaultName})',
    'ui.commands.productivity.template.kindClass': 'Class module (default: {defaultName})',
    'ui.commands.productivity.template.kindStandardCustom': 'Custom standard module (default: {defaultName})',
    'ui.commands.productivity.template.kindClassCustom': 'Custom class module (default: {defaultName})',
    'ui.commands.productivity.template.customDefaultDesc': 'Custom VBA module template',
    'ui.commands.productivity.template.utility.title': 'Utility Module',
    'ui.commands.productivity.template.utility.desc':
        'Standard module with Option Explicit and structured error handling',
    'ui.commands.productivity.template.class.title': 'Class Module',
    'ui.commands.productivity.template.class.desc':
        'Class module with Initialize/Terminate lifecycle hooks and encapsulated properties',
    'ui.commands.productivity.template.interface.title': 'Interface Class',
    'ui.commands.productivity.template.interface.desc':
        'Abstract interface contract to implement via Implements',
    'ui.commands.productivity.template.tests.title': 'Unit Test Module',
    'ui.commands.productivity.template.tests.desc':
        'XLIDE unit test module using @xlide-test and XlideAssert',
    'ui.commands.productivity.template.events.title': 'Form Event Handler',
    'ui.commands.productivity.template.events.desc':
        'Generic Form_Load and Form_Unload lifecycle event handlers',
    'ui.commands.productivity.template.events.excel.title': 'Worksheet Event Handler',
    'ui.commands.productivity.template.events.excel.desc':
        'Excel Worksheet_Change scaffold with Application.EnableEvents guard',
    'ui.commands.productivity.template.events.word.title': 'Document Event Handler',
    'ui.commands.productivity.template.events.word.desc':
        'Word Document_Open and Document_Close lifecycle handlers',
    'ui.commands.productivity.template.events.powerpoint.title': 'Application Event Class',
    'ui.commands.productivity.template.events.powerpoint.desc':
        'PowerPoint WithEvents Application class with App_SlideShowBegin',
    'ui.commands.productivity.template.events.access.title': 'Form Event Handler',
    'ui.commands.productivity.template.events.access.desc':
        'Access Form_Load and Form_Current event handlers',
};

interface FakeTextDocument extends vscode.TextDocument {
    _setText(next: string): void;
}

function createFakeDocument(
    uri: vscode.Uri,
    initialText: string,
    languageId = 'xlide-vba',
): FakeTextDocument {
    let text = initialText;
    let version = 1;

    const getLines = (): string[] => text.split(/\r\n|\r|\n/);

    const doc = {
        uri,
        languageId,
        isClosed: false,
        isDirty: false,
        get version() {
            return version;
        },
        get lineCount() {
            return getLines().length;
        },
        getText(range?: vscode.Range): string {
            if (!range) {
                return text;
            }
            const start = doc.offsetAt(range.start);
            const end = doc.offsetAt(range.end);
            return text.slice(start, end);
        },
        lineAt(line: number | vscode.Position) {
            const lineNum = typeof line === 'number' ? line : line.line;
            const lines = getLines();
            const lineText = lines[lineNum] ?? '';
            return {
                lineNumber: lineNum,
                text: lineText,
                range: new vscode.Range(
                    new vscode.Position(lineNum, 0),
                    new vscode.Position(lineNum, lineText.length),
                ),
            };
        },
        offsetAt(position: vscode.Position): number {
            const starts = lineStartOffsets(text);
            const clampedLine = Math.max(0, Math.min(position.line, starts.length - 1));
            return Math.min(text.length, (starts[clampedLine] ?? 0) + position.character);
        },
        positionAt(offset: number): vscode.Position {
            const clamped = Math.max(0, Math.min(offset, text.length));
            const starts = lineStartOffsets(text);
            const line = lineIndexOf(starts, clamped);
            return new vscode.Position(line, clamped - (starts[line] ?? 0));
        },
        getWordRangeAtPosition(position: vscode.Position, regex?: RegExp): vscode.Range | undefined {
            const lineText = getLines()[position.line] ?? '';
            const pattern = regex
                ? new RegExp(regex.source, regex.flags.includes('g') ? regex.flags : `${regex.flags}g`)
                : /\w+/g;
            let match: RegExpExecArray | null;
            while ((match = pattern.exec(lineText)) !== null) {
                const start = match.index;
                const end = start + match[0].length;
                if (position.character >= start && position.character <= end) {
                    return new vscode.Range(
                        new vscode.Position(position.line, start),
                        new vscode.Position(position.line, end),
                    );
                }
            }
            return undefined;
        },
        _setText(next: string) {
            text = next;
            version++;
        },
    };
    return doc as unknown as FakeTextDocument;
}

function createFakeEditor(
    document: FakeTextDocument,
    selection: vscode.Selection,
    options: vscode.TextEditorOptions = { insertSpaces: true, tabSize: 4 },
): vscode.TextEditor {
    return {
        document,
        selection,
        options,
        revealRange: vi.fn(),
    } as unknown as vscode.TextEditor;
}

function wireApplyEditToDocument(document: FakeTextDocument): void {
    mocks.applyEdit.mockImplementation(
        async (edit: { replacements: Array<{ uri: vscode.Uri; range: vscode.Range; newText: string }> }) => {
            const sorted = [...edit.replacements].sort((a, b) => {
                const startA = document.offsetAt(a.range.start);
                const startB = document.offsetAt(b.range.start);
                return startB - startA;
            });
            let next = document.getText();
            for (const rep of sorted) {
                const start = document.offsetAt(rep.range.start);
                const end = document.offsetAt(rep.range.end);
                next = next.slice(0, start) + rep.newText + next.slice(end);
            }
            document._setText(next);
            return true;
        },
    );
}

function activeToken(): vscode.CancellationToken {
    return new vscode.CancellationTokenSource().token;
}

function cancelledToken(): vscode.CancellationToken {
    const cts = new vscode.CancellationTokenSource();
    cts.cancel();
    return cts.token;
}

function setActiveEditor(editor: vscode.TextEditor | undefined): void {
    (vscode.window as unknown as { activeTextEditor: vscode.TextEditor | undefined }).activeTextEditor =
        editor;
}

beforeEach(() => {
    setUiMessages(PRODUCTIVITY_UI_CATALOG, 'en');
    mocks.registeredCommands.clear();
    mocks.configValues.clear();
    setActiveEditor(undefined);
    mocks.textDocuments.length = 0;
    mocks.applyEdit.mockReset();
    mocks.openTextDocument.mockReset();
    mocks.showTextDocument.mockReset();
    mocks.showQuickPick.mockReset();
    mocks.showInputBox.mockReset();
    mocks.showInformationMessage.mockReset();
    mocks.showWarningMessage.mockReset();
    mocks.showErrorMessage.mockReset();
    mocks.setStatusBarMessage.mockReset();
});

afterEach(() => {
    resetUiMessages();
});

// ---------------------------------------------------------------------------
// 1. VbaCallHierarchyProvider
// ---------------------------------------------------------------------------

describe('VbaCallHierarchyProvider', () => {
    function createProjectIndexService(
        modules: Array<{ moduleName: string; source: string; filePath?: string }>,
    ): VbaProjectIndexService {
        const byModule = new Map(modules.map((m) => [m.moduleName.toLowerCase(), m]));
        return {
            contextForProject: vi.fn(async () => ({
                projectPath: EXCEL_PROJECT,
                modules,
                byModule,
            })),
        } as unknown as VbaProjectIndexService;
    }

    it('prepares on procedure header, maps SymbolKind accurately, and resolves incoming/outgoing cross-module calls', async () => {
        const modA = [
            'Option Explicit',
            'Public Sub Entry()',
            '    Call ComputeTotal(10)',
            '    Debug.Print ModMath.ComputeTotal(20)',
            'End Sub',
            '',
            'Public Property Get CurrentCount() As Long',
            '    CurrentCount = ComputeTotal(1)',
            'End Property',
        ].join('\r\n');

        const modMath = [
            'Option Explicit',
            'Public Function ComputeTotal(ByVal n As Long) As Long',
            '    ComputeTotal = StepValue(n) + StepValue(n + 1)',
            '    LogResult ComputeTotal',
            'End Function',
            '',
            'Private Function StepValue(ByVal x As Long) As Long',
            '    StepValue = x * 2',
            'End Function',
            '',
            'Private Sub LogResult(ByVal v As Long)',
            '    Debug.Print v',
            'End Sub',
        ].join('\r\n');

        const service = createProjectIndexService([
            { moduleName: 'ModA', source: modA },
            { moduleName: 'ModMath', source: modMath },
        ]);
        const provider = new VbaCallHierarchyProvider(service);

        const docMath = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModMath'), modMath);
        const docA = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModA'), modA);
        mocks.textDocuments.push(docA, docMath);

        // Prepare on Function header
        const item = await provider.prepareCallHierarchy(
            docMath,
            new vscode.Position(1, 18),
            activeToken(),
        );
        expect(item).toBeDefined();
        expect(item!.name).toBe('ComputeTotal');
        expect(item!.detail).toBe('ModMath');
        expect(item!.kind).toBe(vscode.SymbolKind.Function);
        expect(item!.range.start.line).toBe(1);
        expect(item!.range.end.line).toBe(4);
        expect(item!.selectionRange.start.line).toBe(1);
        expect(item!.selectionRange.start.character).toBe(16);
        expect(item!.selectionRange.end.character).toBe(16 + 'ComputeTotal'.length);

        // Prepare on Sub header -> SymbolKind.Method
        const subItem = await provider.prepareCallHierarchy(
            docA,
            new vscode.Position(1, 12),
            activeToken(),
        );
        expect(subItem?.kind).toBe(vscode.SymbolKind.Method);
        expect(subItem?.name).toBe('Entry');

        // Prepare on Property Get header -> SymbolKind.Property
        const propItem = await provider.prepareCallHierarchy(
            docA,
            new vscode.Position(6, 22),
            activeToken(),
        );
        expect(propItem?.kind).toBe(vscode.SymbolKind.Property);
        expect(propItem?.name).toBe('CurrentCount');

        // Incoming calls to ComputeTotal: Entry (2 call lines!) and CurrentCount (1 call line)
        const incoming = await provider.provideCallHierarchyIncomingCalls(item!, activeToken());
        expect(incoming).toHaveLength(2);
        const fromEntry = incoming.find((c) => c.from.name === 'Entry');
        const fromProp = incoming.find((c) => c.from.name === 'CurrentCount');
        expect(fromEntry?.from.detail).toBe('ModA');
        expect(fromEntry?.fromRanges).toHaveLength(2);
        expect(fromEntry?.fromRanges.map((r) => r.start.line)).toEqual([2, 3]);
        expect(fromProp?.from.kind).toBe(vscode.SymbolKind.Property);
        expect(fromProp?.fromRanges).toHaveLength(1);
        expect(fromProp?.fromRanges[0]!.start.line).toBe(7);

        // Outgoing calls from ComputeTotal: StepValue and LogResult
        const outgoing = await provider.provideCallHierarchyOutgoingCalls(item!, activeToken());
        expect(outgoing.map((c) => c.to.name)).toEqual(['StepValue', 'LogResult']);
        expect(outgoing[0]!.to.kind).toBe(vscode.SymbolKind.Function);
        expect(outgoing[1]!.to.kind).toBe(vscode.SymbolKind.Method);
        expect(outgoing[0]!.fromRanges[0]!.start.line).toBe(2);
        expect(outgoing[1]!.fromRanges[0]!.start.line).toBe(3);

        // Recursive expansion on returned child item works via preserved metadata
        const nestedIncoming = await provider.provideCallHierarchyIncomingCalls(
            outgoing[0]!.to,
            activeToken(),
        );
        expect(nestedIncoming).toHaveLength(1);
        expect(nestedIncoming[0]!.from.name).toBe('ComputeTotal');
    });

    it('prepares directly on a call site identifier rather than the enclosing procedure', async () => {
        const modA = [
            'Public Sub Main()',
            '    Dim r As Long',
            '    r = ModB.Helper(42) + LocalUtil()',
            '    \' Helper in comment should fall back to Main',
            'End Sub',
            'Private Function LocalUtil() As Long',
            '    LocalUtil = 1',
            'End Function',
        ].join('\n');
        const modB = [
            'Public Function Helper(ByVal x As Long) As Long',
            '    Helper = x * 3',
            'End Function',
        ].join('\n');

        const service = createProjectIndexService([
            { moduleName: 'ModA', source: modA },
            { moduleName: 'ModB', source: modB },
        ]);
        const provider = new VbaCallHierarchyProvider(service);
        const docA = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModA'), modA);
        mocks.textDocuments.push(docA);

        // Cursor on `Helper` on line 2 (`    r = ModB.Helper(42) + LocalUtil()`)
        const helperCol = modA.split('\n')[2]!.indexOf('Helper') + 2;
        const helperItem = await provider.prepareCallHierarchy(
            docA,
            new vscode.Position(2, helperCol),
            activeToken(),
        );
        expect(helperItem?.name).toBe('Helper');
        expect(helperItem?.detail).toBe('ModB');
        expect(helperItem?.kind).toBe(vscode.SymbolKind.Function);

        // Cursor on `LocalUtil` on the same line prepares LocalUtil
        const localCol = modA.split('\n')[2]!.indexOf('LocalUtil') + 2;
        const localItem = await provider.prepareCallHierarchy(
            docA,
            new vscode.Position(2, localCol),
            activeToken(),
        );
        expect(localItem?.name).toBe('LocalUtil');
        expect(localItem?.detail).toBe('ModA');

        // Cursor on `Helper` inside a comment falls back to enclosing Main
        const commentCol = modA.split('\n')[3]!.indexOf('Helper') + 1;
        const commentFallback = await provider.prepareCallHierarchy(
            docA,
            new vscode.Position(3, commentCol),
            activeToken(),
        );
        expect(commentFallback?.name).toBe('Main');
    });

    it('supports Unicode procedure names in prepare, incoming, and outgoing calls', async () => {
        const source = [
            'Option Explicit',
            'Public Sub 処理開始()',
            '    Dim 結果 As Long',
            '    結果 = 計算合計(5)',
            'End Sub',
            '',
            'Public Function 計算合計(ByVal 値 As Long) As Long',
            '    計算合計 = Berechnen_Größe(値)',
            'End Function',
            '',
            'Private Function Berechnen_Größe(ByVal x As Long) As Long',
            '    Berechnen_Größe = x + 1',
            'End Function',
        ].join('\n');

        const service = createProjectIndexService([{ moduleName: 'ModUnicode', source }]);
        const provider = new VbaCallHierarchyProvider(service);
        const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModUnicode'), source);
        mocks.textDocuments.push(doc);

        // Prepare on Unicode call site `計算合計`
        const callCol = source.split('\n')[3]!.indexOf('計算合計') + 1;
        const item = await provider.prepareCallHierarchy(
            doc,
            new vscode.Position(3, callCol),
            activeToken(),
        );
        expect(item?.name).toBe('計算合計');
        expect(item?.kind).toBe(vscode.SymbolKind.Function);

        const incoming = await provider.provideCallHierarchyIncomingCalls(item!, activeToken());
        expect(incoming.map((c) => c.from.name)).toEqual(['処理開始']);

        const outgoing = await provider.provideCallHierarchyOutgoingCalls(item!, activeToken());
        expect(outgoing.map((c) => c.to.name)).toEqual(['Berechnen_Größe']);
    });

    it('overlays live unsaved open document text over indexed project modules', async () => {
        const savedModA = ['Public Sub Runner()', 'End Sub'].join('\n');
        const unsavedModA = ['Public Sub Runner()', '    TargetProc', 'End Sub'].join('\n');
        const modB = ['Public Sub TargetProc()', 'End Sub'].join('\n');

        const service = createProjectIndexService([
            { moduleName: 'ModA', source: savedModA },
            { moduleName: 'ModB', source: modB },
        ]);
        const provider = new VbaCallHierarchyProvider(service);

        const openDocA = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModA'), unsavedModA);
        const openDocB = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModB'), modB);
        mocks.textDocuments.push(openDocA, openDocB);

        const item = await provider.prepareCallHierarchy(
            openDocB,
            new vscode.Position(0, 13),
            activeToken(),
        );
        expect(item?.name).toBe('TargetProc');

        const incoming = await provider.provideCallHierarchyIncomingCalls(item!, activeToken());
        expect(incoming.map((c) => c.from.name)).toEqual(['Runner']);
    });

    it('works on standalone .bas files without a project container', async () => {
        const standaloneSource = [
            'Option Explicit',
            'Public Sub TopLevel()',
            '    LeafTask',
            'End Sub',
            '',
            'Private Sub LeafTask()',
            '    Debug.Print "done"',
            'End Sub',
        ].join('\n');

        const service = {
            contextForProject: vi.fn(),
        } as unknown as VbaProjectIndexService;
        const provider = new VbaCallHierarchyProvider(service);
        const standaloneUri = vscode.Uri.file('/loose/Standalone.bas');
        const doc = createFakeDocument(standaloneUri, standaloneSource, 'vba');
        mocks.textDocuments.push(doc);

        const topItem = await provider.prepareCallHierarchy(
            doc,
            new vscode.Position(1, 12),
            activeToken(),
        );
        expect(topItem?.name).toBe('TopLevel');
        expect(topItem?.detail).toBe('Standalone');
        expect(topItem?.uri.toString()).toBe(standaloneUri.toString());
        expect(service.contextForProject).not.toHaveBeenCalled();

        const outgoing = await provider.provideCallHierarchyOutgoingCalls(topItem!, activeToken());
        expect(outgoing.map((c) => c.to.name)).toEqual(['LeafTask']);

        const incoming = await provider.provideCallHierarchyIncomingCalls(
            outgoing[0]!.to,
            activeToken(),
        );
        expect(incoming.map((c) => c.from.name)).toEqual(['TopLevel']);
    });

    it('returns undefined outside procedures, on non-VBA documents, or when cancelled', async () => {
        const source = ['Option Explicit', 'Dim gCount As Long', 'Public Sub Demo()', 'End Sub'].join('\n');
        const service = createProjectIndexService([{ moduleName: 'ModA', source }]);
        const provider = new VbaCallHierarchyProvider(service);

        const vbaDoc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModA'), source);
        const outside = await provider.prepareCallHierarchy(
            vbaDoc,
            new vscode.Position(1, 4),
            activeToken(),
        );
        expect(outside).toBeUndefined();

        const cancelled = await provider.prepareCallHierarchy(
            vbaDoc,
            new vscode.Position(2, 12),
            cancelledToken(),
        );
        expect(cancelled).toBeUndefined();

        const tsDoc = createFakeDocument(vscode.Uri.file('/a/index.ts'), 'export const x = 1;', 'typescript');
        const nonVba = await provider.prepareCallHierarchy(
            tsDoc,
            new vscode.Position(0, 5),
            activeToken(),
        );
        expect(nonVba).toBeUndefined();
    });
});

// ---------------------------------------------------------------------------
// 2. Editor Productivity Commands
// ---------------------------------------------------------------------------

describe('registerProductivityCommands', () => {
    function setupCommands(bridgeCall?: ReturnType<typeof vi.fn>) {
        const call =
            bridgeCall ??
            vi.fn(async (method: string) => {
                if (method === 'listModules') {
                    return [{ name: 'ExistingMod' }];
                }
                if (method === 'writeModule') {
                    return { ok: true, signatureDropped: false };
                }
                return {};
            });
        const explorer = { refresh: vi.fn() };
        const fsProvider = { notifyFileChanged: vi.fn() };
        const vbaIndex = { invalidate: vi.fn() };
        const out = { appendLine: vi.fn() };

        const deps = {
            context: {} as vscode.ExtensionContext,
            bridge: { call },
            explorer,
            fsProvider,
            vbaIndex,
            out,
        } as unknown as CommandDeps;

        const disposables = registerProductivityCommands(deps);
        return {
            disposables,
            call,
            explorer,
            fsProvider,
            vbaIndex,
            out,
            run: async (commandId: string, ...args: unknown[]) => {
                const handler = mocks.registeredCommands.get(commandId);
                expect(handler, `command ${commandId} should be registered`).toBeDefined();
                return handler!(...args);
            },
        };
    }

    it('registers all 6 productivity commands', () => {
        const { disposables } = setupCommands();
        expect(disposables).toHaveLength(6);
        expect([...mocks.registeredCommands.keys()].sort()).toEqual([
            'xlide.alignAsClauses',
            'xlide.generateClassProperties',
            'xlide.generateDocComment',
            'xlide.newModuleFromTemplate',
            'xlide.wrapInErrorHandler',
            'xlide.wrapInExcelStateGuard',
        ]);
    });

    describe('xlide.generateDocComment', () => {
        it('inserts localized XML doc comment, selects summary placeholder, and shows status', async () => {
            const { run } = setupCommands();
            const source = [
                'Option Explicit',
                '',
                'Public Function AddNumbers(ByVal a As Long, Optional ByVal b As Long = 1) As Long',
                '    AddNumbers = a + b',
                'End Function',
            ].join('\r\n');
            const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModMath'), source);
            const editor = createFakeEditor(
                doc,
                new vscode.Selection(new vscode.Position(3, 4), new vscode.Position(3, 4)),
            );
            setActiveEditor(editor);
            wireApplyEditToDocument(doc);

            await run('xlide.generateDocComment');

            expect(mocks.applyEdit).toHaveBeenCalledTimes(1);
            const updated = doc.getText();
            expect(updated).toContain("''' <summary>Describe AddNumbers.</summary>");
            expect(updated).toContain("''' <param name=\"a\">The a value (Long).</param>");
            expect(updated).toContain(
                "''' <param name=\"b\">The b value (Long, Optional).</param>",
            );
            expect(updated).toContain("''' <returns>The return value (Long).</returns>");

            // Caret / selection placed onto the summary placeholder text on line 2
            expect(editor.selection.start.line).toBe(2);
            expect(editor.selection.end.line).toBe(2);
            expect(doc.getText(editor.selection)).toBe('Describe AddNumbers.');
            expect(mocks.setStatusBarMessage).toHaveBeenCalledWith(
                'XLIDE: Generated doc comment for AddNumbers',
                6000,
            );
        });

        it('reports already-documented and no-procedure cleanly without editing', async () => {
            const { run } = setupCommands();
            const source = [
                'Option Explicit',
                '',
                "''' <summary>Already documented.</summary>",
                'Public Sub Done()',
                'End Sub',
            ].join('\n');
            const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModA'), source);
            setActiveEditor(
                createFakeEditor(
                    doc,
                    new vscode.Selection(new vscode.Position(3, 0), new vscode.Position(3, 0)),
                ),
            );

            await run('xlide.generateDocComment');
            expect(mocks.applyEdit).not.toHaveBeenCalled();
            expect(mocks.showInformationMessage).toHaveBeenCalledWith(
                'XLIDE: This procedure already has an XML doc comment.',
            );

            // Move outside any procedure
            mocks.showInformationMessage.mockClear();
            setActiveEditor(
                createFakeEditor(
                    doc,
                    new vscode.Selection(new vscode.Position(0, 0), new vscode.Position(0, 0)),
                ),
            );
            await run('xlide.generateDocComment');
            expect(mocks.showInformationMessage).toHaveBeenCalledWith(
                'XLIDE: Place the cursor inside a Sub, Function, or Property to generate a doc comment.',
            );
        });

        it('warns when no VBA editor is active', async () => {
            const { run } = setupCommands();
            await run('xlide.generateDocComment');
            expect(mocks.showWarningMessage).toHaveBeenCalledWith(
                'XLIDE: Open a VBA module first.',
            );
        });
    });

    describe('xlide.wrapInErrorHandler and xlide.wrapInExcelStateGuard', () => {
        it('wraps enclosing procedure in standard error handler honoring editor indent', async () => {
            const { run } = setupCommands();
            const source = [
                'Public Sub DoWork()',
                '  If x = 0 Then Exit Sub',
                '  Debug.Print x',
                'End Sub',
            ].join('\n');
            const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModWork'), source);
            setActiveEditor(
                createFakeEditor(
                    doc,
                    new vscode.Selection(new vscode.Position(2, 2), new vscode.Position(2, 2)),
                    { insertSpaces: true, tabSize: 2 },
                ),
            );
            wireApplyEditToDocument(doc);

            await run('xlide.wrapInErrorHandler');

            const updated = doc.getText();
            expect(updated).toContain('  On Error GoTo ErrHandler');
            expect(updated).toContain('  If x = 0 Then GoTo CleanExit');
            expect(updated).toContain('CleanExit:');
            expect(updated).toContain('ErrHandler:');
            expect(updated).not.toContain('Application.ScreenUpdating');
            expect(mocks.setStatusBarMessage).toHaveBeenCalledWith(
                'XLIDE: Wrapped procedure in error handler',
                6000,
            );

            // Running a second time is idempotent
            mocks.applyEdit.mockClear();
            await run('xlide.wrapInErrorHandler');
            expect(mocks.applyEdit).not.toHaveBeenCalled();
            expect(mocks.showInformationMessage).toHaveBeenCalledWith(
                'XLIDE: This procedure already contains an On Error GoTo handler.',
            );
        });

        it('wraps enclosing procedure with Excel state guard', async () => {
            const { run } = setupCommands();
            const source = ['Public Sub FastUpdate()', '    Range("A1").Value = 1', 'End Sub'].join('\r\n');
            const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModExcel'), source);
            setActiveEditor(
                createFakeEditor(
                    doc,
                    new vscode.Selection(new vscode.Position(1, 4), new vscode.Position(1, 4)),
                ),
            );
            wireApplyEditToDocument(doc);

            await run('xlide.wrapInExcelStateGuard');

            const updated = doc.getText();
            expect(updated).toContain('prevScreenUpdating = Application.ScreenUpdating');
            expect(updated).toContain('Application.ScreenUpdating = False');
            expect(updated).toContain('Application.EnableEvents = False');
            expect(updated).toContain('Application.Calculation = xlCalculationManual');
            expect(updated).toContain('Application.ScreenUpdating = prevScreenUpdating');
            expect(mocks.setStatusBarMessage).toHaveBeenCalledWith(
                'XLIDE: Wrapped procedure in error handler with application state guard',
                6000,
            );
        });

        it('informs user when cursor is outside any procedure', async () => {
            const { run } = setupCommands();
            const source = ['Option Explicit', 'Dim x As Long'].join('\n');
            const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModA'), source);
            setActiveEditor(
                createFakeEditor(
                    doc,
                    new vscode.Selection(new vscode.Position(1, 0), new vscode.Position(1, 0)),
                ),
            );

            await run('xlide.wrapInErrorHandler');
            expect(mocks.applyEdit).not.toHaveBeenCalled();
            expect(mocks.showInformationMessage).toHaveBeenCalledWith(
                'XLIDE: Place the cursor inside a Sub, Function, or Property to wrap it in an error handler.',
            );
        });
    });

    describe('xlide.generateClassProperties', () => {
        it('generates Property Get/Let for value fields and Get/Set for object fields', async () => {
            const { run } = setupCommands();
            const source = [
                'Option Explicit',
                'Private mCount As Long',
                'Private mItems As Collection',
            ].join('\n');
            const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ClsBag'), source);
            setActiveEditor(
                createFakeEditor(
                    doc,
                    new vscode.Selection(new vscode.Position(1, 0), new vscode.Position(2, 28)),
                    { insertSpaces: true, tabSize: 4 },
                ),
            );
            wireApplyEditToDocument(doc);

            await run('xlide.generateClassProperties');

            const updated = doc.getText();
            expect(updated).toContain('Public Property Get Count() As Long');
            expect(updated).toContain('Public Property Let Count(ByVal value As Long)');
            expect(updated).toContain('Public Property Get Items() As Collection');
            expect(updated).toContain('Public Property Set Items(ByVal value As Collection)');
            expect(mocks.setStatusBarMessage).toHaveBeenCalledWith(
                'XLIDE: Generated Property accessors',
                6000,
            );

            // Idempotent when invoked again on the same lines
            mocks.applyEdit.mockClear();
            await run('xlide.generateClassProperties');
            expect(mocks.applyEdit).not.toHaveBeenCalled();
            expect(mocks.showInformationMessage).toHaveBeenCalledWith(
                'XLIDE: Select one or more Private or Dim class fields (such as mName or _count) without existing properties.',
            );
        });
    });

    describe('xlide.alignAsClauses', () => {
        it('aligns full module when selection is empty and reports when already aligned', async () => {
            const { run } = setupCommands();
            const source = [
                'Option Explicit',
                'Dim a As Long',
                'Dim longerName As String',
            ].join('\n');
            const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModAlign'), source);
            setActiveEditor(
                createFakeEditor(
                    doc,
                    new vscode.Selection(new vscode.Position(1, 0), new vscode.Position(1, 0)),
                ),
            );
            wireApplyEditToDocument(doc);

            await run('xlide.alignAsClauses');

            const lines = doc.getText().split('\n');
            expect(lines[1]!.indexOf('As')).toBe(lines[2]!.indexOf('As'));
            expect(mocks.setStatusBarMessage).toHaveBeenCalledWith(
                'XLIDE: Aligned As clauses',
                6000,
            );

            // Second invocation detects already aligned
            mocks.applyEdit.mockClear();
            mocks.setStatusBarMessage.mockClear();
            await run('xlide.alignAsClauses');
            expect(mocks.applyEdit).not.toHaveBeenCalled();
            expect(mocks.setStatusBarMessage).toHaveBeenCalledWith(
                'XLIDE: As clauses are already aligned',
                6000,
            );
        });

        it('restricts alignment to the selected line range when selection is non-empty', async () => {
            const { run } = setupCommands();
            const source = [
                'Dim x As Long',
                'Dim veryLongOne As String',
                '',
                'Dim untouched As Long',
                'Dim untouchedLonger As String',
            ].join('\n');
            const doc = createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ModAlignSel'), source);
            setActiveEditor(
                createFakeEditor(
                    doc,
                    new vscode.Selection(new vscode.Position(0, 0), new vscode.Position(1, 10)),
                ),
            );
            wireApplyEditToDocument(doc);

            await run('xlide.alignAsClauses');

            const lines = doc.getText().split('\n');
            expect(lines[0]!.indexOf('As')).toBe(lines[1]!.indexOf('As'));
            // Second block outside selection remains unchanged
            expect(lines[3]).toBe('Dim untouched As Long');
            expect(lines[4]).toBe('Dim untouchedLonger As String');
        });
    });

    describe('xlide.newModuleFromTemplate', () => {
        it.each([
            {
                label: 'Excel',
                projectPath: EXCEL_PROJECT,
                expectedTitle: 'Worksheet Event Handler',
                expectedDefault: 'ModSheetEvents',
                expectedKind: 'standard',
                expectedSnippet: 'Worksheet_Change',
            },
            {
                label: 'Word',
                projectPath: WORD_PROJECT,
                expectedTitle: 'Document Event Handler',
                expectedDefault: 'ModDocEvents',
                expectedKind: 'standard',
                expectedSnippet: 'Document_Open',
            },
            {
                label: 'PowerPoint',
                projectPath: PPT_PROJECT,
                expectedTitle: 'Application Event Class',
                expectedDefault: 'ClsAppEvents',
                expectedKind: 'class',
                expectedSnippet: 'App_SlideShowBegin',
            },
            {
                label: 'Access',
                projectPath: ACCESS_PROJECT,
                expectedTitle: 'Form Event Handler',
                expectedDefault: 'ModFormEvents',
                expectedKind: 'standard',
                expectedSnippet: 'Form_Current',
            },
            {
                label: 'VB6',
                projectPath: VB6_PROJECT,
                expectedTitle: 'Form Event Handler',
                expectedDefault: 'ModFormEvents',
                expectedKind: 'standard',
                expectedSnippet: 'Form_Unload',
            },
        ])(
            'adapts events template cleanly for $label projects',
            async ({ projectPath, expectedTitle, expectedDefault, expectedKind, expectedSnippet }) => {
                const { run, call, explorer, vbaIndex } = setupCommands();
                const openedDoc = createFakeDocument(
                    encodeModuleUri(projectPath, expectedDefault),
                    'Option Explicit',
                );
                mocks.openTextDocument.mockResolvedValue(openedDoc);
                mocks.showQuickPick.mockImplementation(async (items: Array<{ label: string }>) =>
                    items.find((i) => i.label === expectedTitle),
                );
                mocks.showInputBox.mockImplementation(
                    async (opts: { value?: string; validateInput?: (v: string) => string | undefined }) => {
                        expect(opts.value).toBe(expectedDefault);
                        expect(opts.validateInput?.(expectedDefault)).toBeUndefined();
                        expect(opts.validateInput?.('ExistingMod')).toContain('already exists');
                        expect(opts.validateInput?.('123Bad')).toBeDefined();
                        expect(opts.validateInput?.('Sub')).toBeDefined();
                        return opts.value;
                    },
                );

                const node = { kind: 'project', filePath: projectPath } as unknown as XlideNode;
                await run('xlide.newModuleFromTemplate', node);

                expect(call).toHaveBeenCalledWith('listModules', { path: projectPath });
                const writeCall = call.mock.calls.find(([method]) => method === 'writeModule');
                expect(writeCall).toBeDefined();
                const payload = writeCall![1] as {
                    path: string;
                    module: string;
                    source: string;
                    kind: string;
                };
                expect(payload.path).toBe(projectPath);
                expect(payload.module).toBe(expectedDefault);
                expect(payload.kind).toBe(expectedKind);
                expect(payload.source).toContain(expectedSnippet);
                expect(vbaIndex.invalidate).toHaveBeenCalledWith(projectPath);
                expect(explorer.refresh).toHaveBeenCalled();
                expect(mocks.showTextDocument).toHaveBeenCalledWith(openedDoc, { preview: false });
            },
        );

        it('creates a class module from a custom template in settings and resolves project from active editor', async () => {
            const { run, call } = setupCommands();
            mocks.configValues.set('xlide.templates.custom', [
                {
                    id: 'repo',
                    title: 'Repository Class',
                    description: 'Custom data access repository',
                    componentKind: 2,
                    defaultName: 'ClsRepo',
                    body: 'Option Explicit\r\n\' Repo {{NAME}}\r\n',
                },
            ]);

            const activeDoc = createFakeDocument(
                encodeModuleUri(EXCEL_PROJECT, 'ExistingMod'),
                'Option Explicit',
            );
            setActiveEditor(
                createFakeEditor(
                    activeDoc,
                    new vscode.Selection(new vscode.Position(0, 0), new vscode.Position(0, 0)),
                ),
            );
            mocks.openTextDocument.mockResolvedValue(
                createFakeDocument(encodeModuleUri(EXCEL_PROJECT, 'ClsOrdersRepo'), ''),
            );
            mocks.showQuickPick.mockImplementation(async (items: Array<{ label: string }>) =>
                items.find((i) => i.label === 'Repository Class'),
            );
            mocks.showInputBox.mockResolvedValue('ClsOrdersRepo');

            // No node passed: falls back to active XLIDE editor's project path
            await run('xlide.newModuleFromTemplate');

            const writeCall = call.mock.calls.find(([method]) => method === 'writeModule');
            expect(writeCall).toBeDefined();
            const payload = writeCall![1] as {
                path: string;
                module: string;
                source: string;
                kind: string;
            };
            expect(payload.path).toBe(EXCEL_PROJECT);
            expect(payload.module).toBe('ClsOrdersRepo');
            expect(payload.kind).toBe('class');
            expect(payload.source).toBe("Option Explicit\r\n' Repo ClsOrdersRepo\r\n");
        });

        it('informs user when no project can be resolved and handles cancellation gracefully', async () => {
            const { run, call } = setupCommands();
            await run('xlide.newModuleFromTemplate');
            expect(mocks.showInformationMessage).toHaveBeenCalledWith(
                'XLIDE: Select a project in the XLIDE Explorer, or open a project module first.',
            );
            expect(call).not.toHaveBeenCalled();

            // Cancel at QuickPick
            mocks.showQuickPick.mockResolvedValue(undefined);
            await run('xlide.newModuleFromTemplate', {
                kind: 'project',
                filePath: EXCEL_PROJECT,
            } as unknown as XlideNode);
            expect(call).not.toHaveBeenCalledWith('writeModule', expect.anything());
        });

        it('surfaces write errors cleanly without throwing', async () => {
            const call = vi.fn(async (method: string) => {
                if (method === 'listModules') {
                    return [];
                }
                throw new Error('disk full');
            });
            const { run } = setupCommands(call);
            mocks.showQuickPick.mockImplementation(async (items: unknown[]) => items[0]);
            mocks.showInputBox.mockResolvedValue('ModFail');

            await run('xlide.newModuleFromTemplate', {
                kind: 'project',
                filePath: EXCEL_PROJECT,
            } as unknown as XlideNode);

            expect(mocks.showErrorMessage).toHaveBeenCalledWith(
                'XLIDE: Failed to create module from template: disk full',
            );
        });
    });
});
