import { afterEach, describe, expect, it, vi } from 'vitest';
import * as vscode from 'vscode';
import { EventEmitter } from '../helpers/vscodeMock';

const configChangeEmitter = new EventEmitter<vscode.ConfigurationChangeEvent>();
const saveDocEmitter = new EventEmitter<vscode.TextDocument>();
let codeLensEnabledSetting = true;

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock({
    workspace: {
        getConfiguration: vi.fn(() => ({
            get: <T>(_key: string, defaultValue?: T) => codeLensEnabledSetting as unknown as T ?? defaultValue,
            inspect: () => undefined,
        })),
        onDidChangeConfiguration: (listener: (e: vscode.ConfigurationChangeEvent) => void) =>
            configChangeEmitter.event(listener),
        onDidSaveTextDocument: (listener: (d: vscode.TextDocument) => void) =>
            saveDocEmitter.event(listener),
    },
}));

import { planVbaCodeLenses } from '../../src/vbaCodeLensCore';
import { VbaCodeLensProvider } from '../../src/vbaCodeLensProvider';
import type { VbaProjectIndexService } from '../../src/vbaProjectIndexService';
import { encodeModuleUri } from '../../src/xlideFileSystem';
import { buildLiveVbaProjectIndexAsync } from '../../src/vbaProjectAnalysis';
import type { VbaModuleSymbols } from '../../src/vbaSymbolIndex';

const SAMPLE_TEST_MODULE = [
    'Option Explicit',
    '',
    "'@xlide-test",
    'Public Sub TestAddsNumbers()',
    '    Dim total As Long',
    '    total = AddTwo(1, 2)',
    'End Sub',
    '',
    "'@TestMethod",
    'Public Sub TestAlsoRecognized()',
    '    Call AddTwo(3, 4)',
    'End Sub',
    '',
    'Public Function AddTwo(ByVal a As Long, ByVal b As Long) As Long',
    '    AddTwo = a + b',
    'End Function',
    '',
    'Public Property Get Label() As String',
    '    Label = "ok"',
    'End Property',
].join('\n');

function makeDoc(uri: vscode.Uri, text: string): vscode.TextDocument {
    const lines = text.split('\n');
    return {
        uri,
        fileName: uri.fsPath || uri.path,
        languageId: 'xlide-vba',
        version: 1,
        isClosed: false,
        lineCount: lines.length,
        getText: () => text,
    } as unknown as vscode.TextDocument;
}

const dummyToken = {
    isCancellationRequested: false,
    onCancellationRequested: () => ({ dispose: () => undefined }),
} as unknown as vscode.CancellationToken;

describe('planVbaCodeLenses', () => {
    it('plans Run test + references lenses for test procedures and references lenses for all procedures', () => {
        const planned = planVbaCodeLenses('TestMath', 'standard', SAMPLE_TEST_MODULE);
        expect(planned.map((item) => [item.kind, item.procedureName, item.line])).toEqual([
            ['runTest', 'TestAddsNumbers', 3],
            ['references', 'TestAddsNumbers', 3],
            ['runTest', 'TestAlsoRecognized', 9],
            ['references', 'TestAlsoRecognized', 9],
            ['references', 'AddTwo', 13],
            ['references', 'Label', 17],
        ]);
        expect(planned[0].testId).toBe('TestMath.TestAddsNumbers');
        expect(planned[2].testId).toBe('TestMath.TestAlsoRecognized');
    });

    it('omits runTest lenses when includeTestLenses is false', () => {
        const planned = planVbaCodeLenses('TestMath', 'standard', SAMPLE_TEST_MODULE, {
            includeTestLenses: false,
        });
        expect(planned.every((item) => item.kind === 'references')).toBe(true);
        expect(planned).toHaveLength(4);
    });

    it('handles empty modules cleanly', () => {
        expect(planVbaCodeLenses('EmptyMod', 'standard', '   \r\n')).toEqual([]);
    });
});

describe('VbaCodeLensProvider', () => {
    afterEach(() => {
        codeLensEnabledSetting = true;
    });

    it('returns lenses immediately without awaiting project indexing and resolves reference counts lazily', async () => {
        const projectPath = process.platform === 'win32' ? 'C:\\work\\Book1.xlsm' : '/work/Book1.xlsm';
        const uri = encodeModuleUri(projectPath, 'TestMath');
        const doc = makeDoc(uri, SAMPLE_TEST_MODULE);

        const project = await buildLiveVbaProjectIndexAsync([], {
            moduleName: 'TestMath',
            moduleKind: 'standard',
            source: SAMPLE_TEST_MODULE,
        });
        const modEntry: VbaModuleSymbols = {
            moduleName: 'TestMath',
            type: 'standard',
            source: SAMPLE_TEST_MODULE,
        };
        const contextForProject = vi.fn(async () => ({
            modules: [modEntry],
            project,
            byModule: new Map([['testmath', modEntry]]),
        }));

        const provider = new VbaCodeLensProvider(
            { contextForProject } as unknown as VbaProjectIndexService,
            { enableTestLenses: true },
        );

        const lenses = provider.provideCodeLenses(doc, dummyToken);
        // provideCodeLenses must never trigger full-project loading synchronously.
        expect(contextForProject).not.toHaveBeenCalled();
        expect(lenses).toHaveLength(6);

        // Run test lens is ready immediately without resolveCodeLens.
        expect(lenses[0].command?.command).toBe('xlide.runSingleVbaTest');
        expect(lenses[0].command?.arguments).toEqual([projectPath, 'TestMath', 'TestAddsNumbers']);

        // Reference lens for AddTwo resolves lazily to 2 references and opens native peek.
        const addTwoRefLens = lenses[4];
        expect(addTwoRefLens.command).toBeUndefined();
        const resolved = await provider.resolveCodeLens(addTwoRefLens, dummyToken);
        expect(contextForProject).toHaveBeenCalledTimes(1);
        expect(resolved.command?.title).toBe('2 references');
        expect(resolved.command?.command).toBe('editor.action.showReferences');
        expect(Array.isArray(resolved.command?.arguments?.[2])).toBe(true);
        expect((resolved.command?.arguments?.[2] as vscode.Location[])).toHaveLength(2);

        // Reference lens for unreferenced procedure resolves to 0 references with non-clickable command.
        const labelRefLens = lenses[5];
        const resolvedZero = await provider.resolveCodeLens(labelRefLens, dummyToken);
        expect(resolvedZero.command?.title).toBe('0 references');
        expect(resolvedZero.command?.command).toBe('');

        provider.dispose();
    });

    it('returns no lenses when xlide.codeLens.enabled is false', () => {
        codeLensEnabledSetting = false;
        const uri = encodeModuleUri('C:\\work\\Book1.xlsm', 'TestMath');
        const doc = makeDoc(uri, SAMPLE_TEST_MODULE);
        const provider = new VbaCodeLensProvider({} as VbaProjectIndexService);

        expect(provider.provideCodeLenses(doc, dummyToken)).toEqual([]);
        provider.dispose();
    });

    it('resolves references in standalone VBA documents outside a project', async () => {
        const uri = vscode.Uri.file('C:\\standalone\\Helper.bas');
        const source = [
            'Sub Caller()',
            '    HelperProc',
            'End Sub',
            'Sub HelperProc()',
            'End Sub',
        ].join('\n');
        const doc = makeDoc(uri, source);
        const provider = new VbaCodeLensProvider({} as VbaProjectIndexService);

        const lenses = provider.provideCodeLenses(doc, dummyToken);
        expect(lenses).toHaveLength(2);
        const helperLens = await provider.resolveCodeLens(lenses[1], dummyToken);
        expect(helperLens.command?.title).toBe('1 reference');
        expect(helperLens.command?.command).toBe('editor.action.showReferences');

        provider.dispose();
    });
});
