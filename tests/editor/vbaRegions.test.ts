import { afterEach, describe, expect, it, vi } from 'vitest';
import * as vscode from 'vscode';
import { EventEmitter } from '../helpers/vscodeMock';

const activeEditorEmitter = new EventEmitter<vscode.TextEditor | undefined>();
const openDocEmitter = new EventEmitter<vscode.TextDocument>();
const textChangeEmitter = new EventEmitter<vscode.TextDocumentChangeEvent>();
const closeDocEmitter = new EventEmitter<vscode.TextDocument>();
const executedCommands: Array<{ command: string; args: unknown[] }> = [];

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock({
    window: {
        activeTextEditor: undefined,
        visibleTextEditors: [],
        onDidChangeActiveTextEditor: (listener: (e: vscode.TextEditor | undefined) => void) =>
            activeEditorEmitter.event(listener),
    },
    workspace: {
        textDocuments: [],
        onDidOpenTextDocument: (listener: (d: vscode.TextDocument) => void) => openDocEmitter.event(listener),
        onDidChangeTextDocument: (listener: (e: vscode.TextDocumentChangeEvent) => void) =>
            textChangeEmitter.event(listener),
        onDidCloseTextDocument: (listener: (d: vscode.TextDocument) => void) => closeDocEmitter.event(listener),
    },
    commands: {
        executeCommand: vi.fn(async (command: string, ...args: unknown[]) => {
            executedCommands.push({ command, args });
            return undefined;
        }),
    },
}));

import {
    buildRegionTreeForDocument,
    buildRegionTreeForDocuments,
    countRegionNodes,
    flattenRegionTree,
    minimumRegionIndent,
    regionNodeTooltip,
    wrapLinesInVbaRegion,
    type VbaRegionTreeNode,
} from '../../src/vbaRegionsCore';
import { VbaRegionsProvider } from '../../src/vbaRegionsView';

const MOD_A = [
    'Option Explicit',
    "'@Region Helpers",
    'Public Sub RunA()',
    "    '@Region Setup",
    '    Dim x As Long',
    "    '@End Region",
    'End Sub',
    "'@End Region",
    "'#region",
    'Private Sub HelperB()',
    'End Sub',
    "'#endregion",
].join('\r\n');

const MOD_B = [
    'Rem @Region Legacy',
    'Public Sub OldProc()',
    'End Sub',
    'Rem @EndRegion',
].join('\r\n');

function makeDoc(name: string, text: string): vscode.TextDocument {
    const uri = vscode.Uri.from({ scheme: 'xlide-vba', path: `/C:/proj/Book1.xlsm/${name}.bas` });
    return {
        uri,
        fileName: `${name}.bas`,
        languageId: 'xlide-vba',
        isClosed: false,
        getText: () => text,
    } as unknown as vscode.TextDocument;
}

function makeFakeTreeView(visible: boolean) {
    const visibilityEmitter = new EventEmitter<{ visible: boolean }>();
    const raw = {
        visible,
        description: undefined as string | undefined,
        message: undefined as string | undefined,
        badge: undefined as { value: number; tooltip: string } | undefined,
        onDidChangeVisibility: visibilityEmitter.event,
        dispose: vi.fn(),
    };
    return {
        view: raw as unknown as vscode.TreeView<VbaRegionTreeNode>,
        raw,
        setVisible(next: boolean) {
            raw.visible = next;
            visibilityEmitter.fire({ visible: next });
        },
    };
}

describe('vbaRegionsCore and VbaRegionsProvider', () => {
    afterEach(() => {
        executedCommands.length = 0;
        (vscode.window as unknown as { activeTextEditor?: vscode.TextEditor }).activeTextEditor = undefined;
        (vscode.window as unknown as { visibleTextEditors: vscode.TextEditor[] }).visibleTextEditors = [];
        (vscode.workspace as unknown as { textDocuments: vscode.TextDocument[] }).textDocuments = [];
    });

    it('builds nested parent-linked region trees and supports active vs all-open-modules scope', () => {
        const docs = [
            { uri: 'xlide-vba:///Book1.xlsm/ModA.bas', moduleName: 'ModA', text: MOD_A, isActive: true },
            { uri: 'xlide-vba:///Book1.xlsm/ModB.bas', moduleName: 'ModB', text: MOD_B, isActive: false },
            { uri: 'xlide-vba:///Book1.xlsm/ModEmpty.bas', moduleName: 'ModEmpty', text: 'Sub Plain()\nEnd Sub', isActive: false },
        ];

        const active = buildRegionTreeForDocuments(docs, 'active');
        expect(active.totalRegions).toBe(3);
        expect(active.roots.map((n) => n.label)).toEqual(['Helpers', '(unnamed region)']);
        expect(active.roots[0].children.map((c) => c.label)).toEqual(['Setup']);
        expect(active.roots[0].children[0].parent).toBe(active.roots[0]);
        expect(active.roots[0].children[0].depth).toBe(1);
        expect(regionNodeTooltip(active.roots[0])).toBe('ModA:2-8 (7 lines)');

        const all = buildRegionTreeForDocuments(docs, 'all');
        expect(all.totalRegions).toBe(4);
        expect(all.roots.map((m) => [m.kind, m.label, m.regionCount])).toEqual([
            ['module', 'ModA', 3],
            ['module', 'ModB', 1],
        ]);
        expect(countRegionNodes(all.roots)).toBe(4);
        expect(flattenRegionTree(all.roots).map((r) => `${r.moduleName}:${r.label}`)).toEqual([
            'ModA:Helpers',
            'ModA:Setup',
            'ModA:(unnamed region)',
            'ModB:Legacy',
        ]);
    });

    it('computes common indentation and wraps lines in @Region / @End Region cleanly', () => {
        const lines = ['    Dim a As Long', '', '        a = 1'];
        expect(minimumRegionIndent(lines)).toBe('    ');
        expect(wrapLinesInVbaRegion(lines, '\r\n', 'Init')).toBe(
            ["    '@Region Init", '    Dim a As Long', '', '        a = 1', "    '@End Region"].join('\r\n'),
        );
        expect(buildRegionTreeForDocument({ uri: 'u', moduleName: 'M', text: 'Sub S()\nEnd Sub', isActive: true })).toEqual([]);
    });

    it('stays lazy while hidden, renders active and all-module trees, and updates view chrome/badge', () => {
        const docA = makeDoc('ModA', MOD_A);
        const docB = makeDoc('ModB', MOD_B);
        const editorA = { document: docA } as unknown as vscode.TextEditor;
        (vscode.window as unknown as { activeTextEditor?: vscode.TextEditor }).activeTextEditor = editorA;
        (vscode.window as unknown as { visibleTextEditors: vscode.TextEditor[] }).visibleTextEditors = [editorA];
        (vscode.workspace as unknown as { textDocuments: vscode.TextDocument[] }).textDocuments = [docA, docB];

        const provider = new VbaRegionsProvider();
        const tree = makeFakeTreeView(false);
        provider.attachTreeView(tree.view);

        // Hidden view does not eagerly populate badge/chrome until shown.
        expect(tree.raw.badge).toBeUndefined();

        tree.setVisible(true);
        expect(tree.raw.description).toBe('ModA');
        expect(tree.raw.badge?.value).toBe(3);
        const roots = provider.getChildren();
        expect(roots.map((r) => r.label)).toEqual(['Helpers', '(unnamed region)']);

        const item = provider.getTreeItem(roots[0]);
        expect(item.description).toBe('L2-8');
        expect(item.contextValue).toBe('region-item-active');
        expect(item.command?.command).toBe('xlide.regions.revealRegion');

        // Toggle scope to all open modules.
        expect(provider.toggleScope()).toBe('all');
        expect(tree.raw.description).toBe('All Open Modules');
        expect(tree.raw.badge?.value).toBe(4);
        const allRoots = provider.getChildren();
        expect(allRoots.map((m) => m.label)).toEqual(['ModA', 'ModB']);
        const modBRegion = provider.getChildren(allRoots[1])[0];
        expect(provider.getTreeItem(modBRegion).contextValue).toBe('region-item');

        provider.dispose();
    });
});
