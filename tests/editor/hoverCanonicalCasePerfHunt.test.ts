import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock({
    Hover: class Hover {
        constructor(public contents: unknown, public range?: unknown) {}
    },
    SignatureHelp: class SignatureHelp {
        signatures: unknown[] = [];
        activeSignature = 0;
        activeParameter = 0;
    },
    SignatureInformation: class SignatureInformation {
        parameters: unknown[] = [];
        documentation?: unknown;
        constructor(public label: string) {}
    },
    ParameterInformation: class ParameterInformation {
        documentation?: unknown;
        constructor(public label: string) {}
    },
}));

import * as vscode from 'vscode';
import { lineMayHoverAt, VbaHoverSignatureProvider } from '../../src/vbaHoverSignatureProvider';
import { VbaCanonicalCaseController } from '../../src/vbaCanonicalCaseController';
import { VbaEditorProjectContextService } from '../../src/vbaEditorProjectContext';
import { buildLiveVbaProjectIndex, projectEditorSymbolContextForModule } from '../../src/vbaProjectAnalysis';
import { encodeModuleUri } from '../../src/xlideFileSystem';

function makeDoc(
    uri: vscode.Uri,
    lines: string[],
    version = 1,
): vscode.TextDocument & { getText: ReturnType<typeof vi.fn> } {
    const text = lines.join('\n');
    const getText = vi.fn((range?: vscode.Range) => {
        if (!range) {
            return text;
        }
        const start = offsetAt(range.start);
        const end = offsetAt(range.end);
        return text.slice(start, end);
    });
    const offsetAt = (pos: vscode.Position): number => {
        let off = 0;
        for (let i = 0; i < pos.line && i < lines.length; i++) {
            off += lines[i].length + 1;
        }
        return off + Math.min(pos.character, (lines[pos.line] ?? '').length);
    };
    const positionAt = (offset: number): vscode.Position => {
        let remaining = offset;
        for (let i = 0; i < lines.length; i++) {
            if (remaining <= lines[i].length) {
                return new vscode.Position(i, remaining);
            }
            remaining -= lines[i].length + 1;
        }
        return new vscode.Position(lines.length - 1, (lines[lines.length - 1] ?? '').length);
    };
    return {
        uri,
        version,
        isClosed: false,
        lineCount: lines.length,
        lineAt: (line: number) => ({
            text: lines[line] ?? '',
            range: new vscode.Range(new vscode.Position(line, 0), new vscode.Position(line, (lines[line] ?? '').length)),
        }),
        getText,
        offsetAt,
        positionAt,
    } as unknown as vscode.TextDocument & { getText: ReturnType<typeof vi.fn> };
}

describe('hover, canonical-case, and project-context perf/bug regressions', () => {
    it('short-circuits hover on blank lines, whitespace, operators, and plain comments without calling document.getText()', async () => {
        expect(lineMayHoverAt('', 0)).toBe(false);
        expect(lineMayHoverAt('    x = y + 1', 1)).toBe(false);
        expect(lineMayHoverAt('    x = y + 1', 6)).toBe(false);
        expect(lineMayHoverAt('    x = y + 1', 4)).toBe(true);
        expect(lineMayHoverAt('\' plain comment here', 5)).toBe(true);
        expect(lineMayHoverAt('\'   ', 2)).toBe(false);
        expect(lineMayHoverAt('\'@Folder("App")', 1)).toBe(true);
        expect(lineMayHoverAt('    [Sheet 1].Activate', 10)).toBe(true);

        const doc = makeDoc(
            encodeModuleUri('C:\\Work\\Book.xlsm', 'Module1'),
            ['Sub Test()', '    x = y + 1', '', 'End Sub'],
        );
        const provider = new VbaHoverSignatureProvider({
            cachedEditorProjectContext: vi.fn(),
            readyEditorProjectContext: vi.fn(),
            cheapEditorProjectContext: vi.fn(),
            localEditorProjectContext: vi.fn(),
            warmEditorProjectContext: vi.fn(),
            buildEditorProjectContextWithin: vi.fn(),
        } as never);

        // Blank line and leading indentation never copy full module text.
        expect(await provider.provideHover(doc, new vscode.Position(2, 0))).toBeUndefined();
        expect(await provider.provideHover(doc, new vscode.Position(1, 1))).toBeUndefined();
        expect(await provider.provideHover(doc, new vscode.Position(1, 6))).toBeUndefined();
        expect(doc.getText).not.toHaveBeenCalled();
    });

    it('uses readyEditorProjectContext on hover and signature help without falling back to local parse or async build', async () => {
        const index = buildLiveVbaProjectIndex([
            { moduleName: 'Caller', moduleKind: 'standard', source: 'Sub Main()\n    ComputeTotal 1\nEnd Sub' },
            { moduleName: 'MathMod', moduleKind: 'standard', source: 'Public Function ComputeTotal(ByVal n As Long) As Long\nEnd Function' },
        ]);
        const symCtx = projectEditorSymbolContextForModule(index, 'Caller');
        const readyCtx = {
            moduleName: 'Caller',
            moduleKind: 'standard' as const,
            projectTypes: symCtx.analysisOptions.projectTypes,
            projectClassMembers: symCtx.analysisOptions.projectClassMembers,
            projectProcedures: symCtx.externalProjectProcedures,
            projectSymbols: symCtx.externalProjectSymbols,
        };

        const localSpy = vi.fn();
        const buildWithinSpy = vi.fn();
        const warmSpy = vi.fn();
        const provider = new VbaHoverSignatureProvider({
            cachedEditorProjectContext: vi.fn(() => undefined),
            readyEditorProjectContext: vi.fn(() => readyCtx),
            cheapEditorProjectContext: vi.fn(() => ({})),
            localEditorProjectContext: localSpy,
            warmEditorProjectContext: warmSpy,
            buildEditorProjectContextWithin: buildWithinSpy,
        } as never);

        const doc = makeDoc(
            encodeModuleUri('C:\\Work\\Book.xlsm', 'Caller'),
            ['Sub Main()', '    ComputeTotal 1', 'End Sub'],
        );

        const hover = await provider.provideHover(doc, new vscode.Position(1, 8));
        expect(hover).toBeDefined();
        const sigHelp = await provider.provideSignatureHelp(doc, new vscode.Position(1, 17));
        expect(sigHelp?.signatures[0]?.label).toContain('ComputeTotal');

        expect(localSpy).not.toHaveBeenCalled();
        expect(buildWithinSpy).not.toHaveBeenCalled();
        expect(warmSpy).not.toHaveBeenCalled();
    });

    it('uses readyEditorProjectContext in canonical casing after per-document cache invalidation', async () => {
        const index = buildLiveVbaProjectIndex([
            { moduleName: 'Caller', moduleKind: 'standard', source: 'Sub Main()\n    computetotal\nEnd Sub' },
            { moduleName: 'MathMod', moduleKind: 'standard', source: 'Public Sub ComputeTotal()\nEnd Sub' },
        ]);
        const symCtx = projectEditorSymbolContextForModule(index, 'Caller');
        const readyCtx = {
            moduleName: 'Caller',
            moduleKind: 'standard' as const,
            projectTypes: symCtx.analysisOptions.projectTypes,
            projectClassMembers: symCtx.analysisOptions.projectClassMembers,
            projectProcedures: symCtx.externalProjectProcedures,
            projectSymbols: symCtx.externalProjectSymbols,
        };

        const controller = new VbaCanonicalCaseController({
            cachedEditorProjectContext: vi.fn(() => undefined),
            readyEditorProjectContext: vi.fn(() => readyCtx),
            cheapEditorProjectContext: vi.fn(() => ({})),
        } as never);

        const doc = makeDoc(
            encodeModuleUri('C:\\Work\\Book.xlsm', 'Caller'),
            ['Sub Main()', '    computetotal', 'End Sub'],
        );
        const applied: Array<{ text: string }> = [];
        const editor = {
            document: doc,
            selection: { active: new vscode.Position(1, 16) },
            edit: vi.fn(async (cb: (builder: { replace: (range: vscode.Range, text: string) => void }) => void) => {
                cb({ replace: (_range, text) => applied.push({ text }) });
                return true;
            }),
        } as unknown as vscode.TextEditor;
        (vscode.window as { visibleTextEditors: vscode.TextEditor[] }).visibleTextEditors = [editor];

        try {
            await controller.applyCanonicalCaseForLine(doc, 1, editor);
            expect(applied).toEqual([{ text: 'ComputeTotal' }]);
        } finally {
            (vscode.window as { visibleTextEditors: vscode.TextEditor[] }).visibleTextEditors = [];
            controller.dispose();
        }
    });

    it('memoizes derived EditorProjectContext by project generation across cache invalidations', () => {
        const projectPath = 'C:\\Work\\Book.xlsm';
        const uri = encodeModuleUri(projectPath, 'Caller');
        const index = buildLiveVbaProjectIndex([
            { moduleName: 'Caller', moduleKind: 'standard', source: 'Sub Main()\nEnd Sub' },
            { moduleName: 'Helpers', moduleKind: 'standard', source: 'Public Sub Ping()\nEnd Sub' },
        ]);

        let generation = 1;
        const record = {
            project: index,
            moduleMetadata: new Map([
                ['caller', { moduleName: 'Caller', moduleType: 'standard' }],
                ['helpers', { moduleName: 'Helpers', moduleType: 'standard' }],
            ]),
            references: [],
            get generation() { return generation; },
            crossModuleGeneration: () => generation,
        };

        const service = new VbaEditorProjectContextService({
            cachedContextForProject: () => record,
            contextForProject: vi.fn(async () => record),
        } as never);

        const doc = makeDoc(uri, ['Sub Main()', 'End Sub'], 1);
        try {
            const first = service.readyEditorProjectContext(doc);
            service.invalidate(projectPath);
            (doc as { version: number }).version = 2;
            const second = service.readyEditorProjectContext(doc);
            // Same project record + generation reuses the derived context directly.
            expect(second).toBe(first);

            // Advancing generation forces a fresh derived context.
            generation = 2;
            service.invalidate(projectPath);
            (doc as { version: number }).version = 3;
            const third = service.readyEditorProjectContext(doc);
            expect(third).not.toBe(first);
            // Immutable project-level maps are still shared across generations on the same record.
            expect(third?.codeNameMap).toBe(first?.codeNameMap);
        } finally {
            service.dispose();
        }
    });
});
