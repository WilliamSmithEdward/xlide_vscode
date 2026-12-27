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
    buildCodeTagsTree,
    codeTagNodeTooltip,
    codeTagRank,
    formatCodeTagBadge,
    scanVbaCodeTags,
    type CodeTagTreeNode,
} from '../../src/vbaCodeTagsCore';
import { VbaCodeTagsProvider } from '../../src/vbaCodeTagsView';

const MOD_A = [
    'Option Explicit',
    "' TODO: refactor loop",
    "'FIXME|Perf: cache lookup table",
    "' TAG|UI|Dialogs: align OK button",
    'Dim s As String: s = "\' TODO: inside string literal"',
    "''' TODO: xml doc comment must be ignored",
    'Rem TODO: rem comment must be ignored',
    "' BUG|IO: handle locked file _",
    'TODO: carried comment line must be ignored',
    "' hack temporary workaround",
    "' note: keep order stable",
].join('\r\n');

const MOD_B = [
    'Public Sub Run()',
    "    ' BUG: null guard missing",
    'End Sub',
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
        view: raw as unknown as vscode.TreeView<CodeTagTreeNode>,
        raw,
        setVisible(next: boolean) {
            raw.visible = next;
            visibilityEmitter.fire({ visible: next });
        },
    };
}

describe('scanVbaCodeTags', () => {
    it('extracts structured tags while skipping strings, XML docs, Rem, and carried continuations', () => {
        const scanned = scanVbaCodeTags(MOD_A);
        expect(scanned).toEqual([
            { line: 1, column: 2, tag: 'TODO', category: null, subcategory: null, text: 'refactor loop' },
            { line: 2, column: 1, tag: 'FIXME', category: 'Perf', subcategory: null, text: 'cache lookup table' },
            { line: 3, column: 2, tag: 'TAG', category: 'UI', subcategory: 'Dialogs', text: 'align OK button' },
            { line: 7, column: 2, tag: 'BUG', category: 'IO', subcategory: null, text: 'handle locked file _' },
            { line: 9, column: 2, tag: 'HACK', category: null, subcategory: null, text: 'temporary workaround' },
            { line: 10, column: 2, tag: 'NOTE', category: null, subcategory: null, text: 'keep order stable' },
        ]);
    });

    it('rejects malformed empty category pipes and non-delimited prefixes', () => {
        const src = [
            "' TODO|: missing category",
            "' TODO|Cat|: missing subcategory",
            "' TODOIST: not a tag",
            "' TAG|Core|Net|Extra: too many pipes",
        ].join('\n');
        expect(scanVbaCodeTags(src)).toEqual([]);
    });

    it('formats badges and canonical tag ranks consistently', () => {
        expect(formatCodeTagBadge({ tag: 'TAG', category: 'UI', subcategory: 'Dialogs' })).toBe('TAG|UI|Dialogs');
        expect(formatCodeTagBadge({ tag: 'FIXME', category: 'Perf', subcategory: null })).toBe('FIXME|Perf');
        expect(formatCodeTagBadge({ tag: 'TODO', category: null, subcategory: null })).toBe('TODO');
        expect(codeTagRank('TODO')).toBeLessThan(codeTagRank('FIXME'));
        expect(codeTagRank('FIXME')).toBeLessThan(codeTagRank('BUG'));
        expect(codeTagRank('BUG')).toBeLessThan(codeTagRank('HACK'));
        expect(codeTagRank('HACK')).toBeLessThan(codeTagRank('NOTE'));
        expect(codeTagRank('NOTE')).toBeLessThan(codeTagRank('TAG'));
    });
});

describe('buildCodeTagsTree and VbaCodeTagsProvider', () => {
    afterEach(() => {
        executedCommands.length = 0;
        (vscode.window as unknown as { activeTextEditor?: vscode.TextEditor }).activeTextEditor = undefined;
        (vscode.window as unknown as { visibleTextEditors: vscode.TextEditor[] }).visibleTextEditors = [];
        (vscode.workspace as unknown as { textDocuments: vscode.TextDocument[] }).textDocuments = [];
    });

    it('groups by Tag -> Category -> Subcategory, Module, and Flat modes', () => {
        const docs = [
            { uri: 'xlide-vba:///Book1.xlsm/ModA.bas', moduleName: 'ModA', text: MOD_A, isActive: true },
            { uri: 'xlide-vba:///Book1.xlsm/ModB.bas', moduleName: 'ModB', text: MOD_B, isActive: false },
        ];

        const byTag = buildCodeTagsTree(docs, { scope: 'all', groupMode: 'tag' });
        expect(byTag.totalTags).toBe(7);
        expect(byTag.roots.map((n) => n.label)).toEqual(['TODO', 'FIXME', 'BUG', 'HACK', 'NOTE', 'TAG']);

        const tagGroup = byTag.roots.find((n) => n.label === 'TAG')!;
        expect(tagGroup.children).toHaveLength(1);
        expect(tagGroup.children[0].kind).toBe('category');
        expect(tagGroup.children[0].label).toBe('UI');
        expect(tagGroup.children[0].children[0].kind).toBe('subcategory');
        expect(tagGroup.children[0].children[0].label).toBe('Dialogs');
        expect(tagGroup.children[0].children[0].children[0].label).toBe('align OK button');
        expect(codeTagNodeTooltip(tagGroup.children[0].children[0].children[0])).toContain('TAG|UI|Dialogs (ModA:4)');

        const byModule = buildCodeTagsTree(docs, { scope: 'all', groupMode: 'module' });
        expect(byModule.roots.map((n) => [n.label, n.count])).toEqual([
            ['ModA', 6],
            ['ModB', 1],
        ]);

        const flatActive = buildCodeTagsTree(docs, { scope: 'active', groupMode: 'flat' });
        expect(flatActive.totalTags).toBe(6);
        expect(flatActive.roots.every((n) => n.kind === 'item')).toBe(true);
    });

    it('stays lazy while hidden and updates badge, scope, and group mode when visible', () => {
        const docA = makeDoc('ModA', MOD_A);
        const docB = makeDoc('ModB', MOD_B);
        (vscode.window as unknown as { activeTextEditor?: vscode.TextEditor }).activeTextEditor = {
            document: docA,
        } as vscode.TextEditor;
        (vscode.workspace as unknown as { textDocuments: vscode.TextDocument[] }).textDocuments = [docA, docB];

        const provider = new VbaCodeTagsProvider();
        const fakeView = makeFakeTreeView(false);
        provider.attachTreeView(fakeView.view);

        // Hidden view should not compute badge yet.
        expect(fakeView.raw.badge).toBeUndefined();

        fakeView.setVisible(true);
        expect(fakeView.raw.badge?.value).toBe(6);
        expect(provider.getChildren()).toHaveLength(6);

        expect(provider.toggleScope()).toBe('all');
        expect(fakeView.raw.badge?.value).toBe(7);

        expect(provider.cycleGroupMode()).toBe('module');
        expect(provider.getChildren().map((n) => n.label)).toEqual(['ModA', 'ModB']);

        expect(provider.cycleGroupMode()).toBe('flat');
        expect(provider.getChildren()).toHaveLength(7);

        expect(provider.cycleGroupMode()).toBe('tag');
        expect(provider.getChildren().map((n) => n.label)).toEqual(['TODO', 'FIXME', 'BUG', 'HACK', 'NOTE', 'TAG']);

        provider.dispose();
    });
});
