import { afterEach, describe, expect, it, vi } from 'vitest';
import * as vscode from 'vscode';
import { EventEmitter } from '../helpers/vscodeMock';

const activeEditorEmitter = new EventEmitter<vscode.TextEditor | undefined>();
const selectionEmitter = new EventEmitter<vscode.TextEditorSelectionChangeEvent>();
const textChangeEmitter = new EventEmitter<vscode.TextDocumentChangeEvent>();
const closeDocEmitter = new EventEmitter<vscode.TextDocument>();

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock({
    window: {
        activeTextEditor: undefined,
        visibleTextEditors: [],
        onDidChangeActiveTextEditor: (listener: (e: vscode.TextEditor | undefined) => void) =>
            activeEditorEmitter.event(listener),
        onDidChangeTextEditorSelection: (listener: (e: vscode.TextEditorSelectionChangeEvent) => void) =>
            selectionEmitter.event(listener),
    },
    workspace: {
        onDidChangeTextDocument: (listener: (e: vscode.TextDocumentChangeEvent) => void) =>
            textChangeEmitter.event(listener),
        onDidCloseTextDocument: (listener: (d: vscode.TextDocument) => void) =>
            closeDocEmitter.event(listener),
    },
}));

import * as symbolPresentation from '../../src/vbaSymbolPresentation';
import { VbaOutlineProvider } from '../../src/vbaOutlineView';
import type { VbaOutlineNode } from '../../src/vbaOutlineCore';

const VBA_SOURCE = [
    'Option Explicit',
    'Private mState As Long',
    'Public Sub RunDemo()',
    '    Dim x As Long',
    '    x = 1',
    'End Sub',
    'Friend Function Compute(ByVal n As Long) As Long',
    '    Compute = n + 1',
    'End Function',
].join('\r\n');

function makeVbaEditor(source: string, version = 1, activeLine = 0): vscode.TextEditor {
    const uri = vscode.Uri.from({
        scheme: 'xlide-vba',
        path: '/C:/proj/Book1.xlsm/Module1.bas',
    });
    const document = {
        uri,
        languageId: 'xlide-vba',
        version,
        getText: () => source,
    } as unknown as vscode.TextDocument;
    return {
        document,
        selection: { active: new vscode.Position(activeLine, 0) },
    } as unknown as vscode.TextEditor;
}

function makeFakeTreeView(initialVisible: boolean) {
    const visibilityEmitter = new EventEmitter<{ visible: boolean }>();
    const revealed: Array<{ element: VbaOutlineNode; options: unknown }> = [];
    const view = {
        visible: initialVisible,
        description: undefined as string | undefined,
        message: undefined as string | undefined,
        onDidChangeVisibility: visibilityEmitter.event,
        reveal: vi.fn(async (element: VbaOutlineNode, options?: unknown) => {
            revealed.push({ element, options });
        }),
        dispose: vi.fn(),
    };
    return {
        view: view as unknown as vscode.TreeView<VbaOutlineNode>,
        raw: view,
        revealed,
        setVisible(next: boolean) {
            view.visible = next;
            visibilityEmitter.fire({ visible: next });
        },
    };
}

describe('VbaOutlineProvider responsiveness and icons', () => {
    afterEach(() => {
        vi.useRealTimers();
        vi.restoreAllMocks();
        (vscode.window as unknown as { activeTextEditor?: vscode.TextEditor }).activeTextEditor = undefined;
        (vscode.window as unknown as { visibleTextEditors: vscode.TextEditor[] }).visibleTextEditors = [];
    });

    it('does zero parsing while hidden, parses once when revealed, and avoids re-parsing on cursor moves', () => {
        const parseSpy = vi.spyOn(symbolPresentation, 'documentOutlineSymbolsForSource');
        const assetRoot = vscode.Uri.file('/ext');
        const provider = new VbaOutlineProvider(assetRoot);
        const tree = makeFakeTreeView(false);

        const editor = makeVbaEditor(VBA_SOURCE, 1, 3);
        (vscode.window as unknown as { activeTextEditor?: vscode.TextEditor }).activeTextEditor = editor;
        (vscode.window as unknown as { visibleTextEditors: vscode.TextEditor[] }).visibleTextEditors = [editor];

        provider.attachTreeView(tree.view);
        activeEditorEmitter.fire(editor);
        for (let i = 0; i < 5; i++) {
            textChangeEmitter.fire({
                document: editor.document,
                contentChanges: [{ text: ' ' }],
            } as unknown as vscode.TextDocumentChangeEvent);
            selectionEmitter.fire({
                textEditor: editor,
                selections: [],
            } as unknown as vscode.TextEditorSelectionChangeEvent);
        }

        // Hidden view must do zero parsing work.
        expect(parseSpy).toHaveBeenCalledTimes(0);

        // Opening the view parses once and reveals the enclosing Sub.
        tree.setVisible(true);
        expect(parseSpy).toHaveBeenCalledTimes(1);
        expect(tree.raw.description).toBe('Module1');
        expect(tree.raw.message).toBeUndefined();
        expect(tree.revealed.map((r) => r.element.symbol.name)).toEqual(['RunDemo']);

        // Moving cursor within RunDemo does zero extra parses and zero redundant reveals.
        (editor as unknown as { selection: { active: vscode.Position } }).selection = {
            active: new vscode.Position(4, 0),
        };
        selectionEmitter.fire({
            textEditor: editor,
            selections: [],
        } as unknown as vscode.TextEditorSelectionChangeEvent);
        expect(parseSpy).toHaveBeenCalledTimes(1);
        expect(tree.revealed).toHaveLength(1);

        // Moving cursor into Compute reveals Compute with zero re-parsing.
        (editor as unknown as { selection: { active: vscode.Position } }).selection = {
            active: new vscode.Position(7, 0),
        };
        selectionEmitter.fire({
            textEditor: editor,
            selections: [],
        } as unknown as vscode.TextEditorSelectionChangeEvent);
        expect(parseSpy).toHaveBeenCalledTimes(1);
        expect(tree.revealed.map((r) => r.element.symbol.name)).toEqual(['RunDemo', 'Compute']);

        // Tree items carry custom dark/light SVG iconPath for top-level members and ThemeIcon for children.
        const roots = provider.getChildren();
        expect(roots.map((n) => n.symbol.name)).toEqual(['mState', 'RunDemo', 'Compute']);
        const runItem = provider.getTreeItem(roots[1]);
        expect(runItem.iconPath).toEqual({
            light: expect.objectContaining({ path: '/ext/assets/icons/light/member-sub-public.svg' }),
            dark: expect.objectContaining({ path: '/ext/assets/icons/dark/member-sub-public.svg' }),
        });
        expect(runItem.description).toBe('Public Sub');

        const computeItem = provider.getTreeItem(roots[2]);
        expect(computeItem.iconPath).toEqual({
            light: expect.objectContaining({ path: '/ext/assets/icons/light/member-function-friend.svg' }),
            dark: expect.objectContaining({ path: '/ext/assets/icons/dark/member-function-friend.svg' }),
        });

        const paramItem = provider.getTreeItem(roots[2].children[0]);
        expect(paramItem.iconPath).toBeInstanceOf(vscode.ThemeIcon);

        provider.dispose();
    });

    it('coalesces rapid typing edits into one debounced outline refresh', () => {
        vi.useFakeTimers();
        const parseSpy = vi.spyOn(symbolPresentation, 'documentOutlineSymbolsForSource');
        const provider = new VbaOutlineProvider(vscode.Uri.file('/ext'));
        const tree = makeFakeTreeView(true);

        let version = 1;
        let source = VBA_SOURCE;
        const editor = makeVbaEditor(source, version, 2);
        Object.defineProperty(editor.document, 'version', { get: () => version });
        editor.document.getText = () => source;
        (vscode.window as unknown as { activeTextEditor?: vscode.TextEditor }).activeTextEditor = editor;
        (vscode.window as unknown as { visibleTextEditors: vscode.TextEditor[] }).visibleTextEditors = [editor];

        provider.attachTreeView(tree.view);
        expect(parseSpy).toHaveBeenCalledTimes(1);

        // Five rapid keystrokes must not parse synchronously.
        for (let i = 0; i < 5; i++) {
            version += 1;
            source += '\r\n';
            textChangeEmitter.fire({
                document: editor.document,
                contentChanges: [{ text: '\r\n' }],
            } as unknown as vscode.TextDocumentChangeEvent);
        }
        expect(parseSpy).toHaveBeenCalledTimes(1);

        vi.advanceTimersByTime(200);
        expect(parseSpy).toHaveBeenCalledTimes(2);

        provider.dispose();
    });
});
