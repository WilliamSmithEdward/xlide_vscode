import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const mockState = vi.hoisted(() => ({
    files: new Map<string, string>(),
    containerUris: [] as Array<{ fsPath: string; path: string }>,
    ignoreUris: [] as Array<{ fsPath: string; path: string }>,
    watcherHandlers: {
        create: [] as Array<() => void>,
        change: [] as Array<() => void>,
        delete: [] as Array<() => void>,
    },
    registeredTools: new Map<string, {
        invoke(options: { input: Record<string, unknown>; toolInvocationToken?: unknown }, token: unknown): Promise<unknown>;
    }>(),
}));

vi.mock('vscode', async () => {
    const base = await (await import('../helpers/vscodeMock')).vscodeMock({
        lm: {
            registerTool: vi.fn((name: string, tool: {
                invoke(options: { input: Record<string, unknown>; toolInvocationToken?: unknown }, token: unknown): Promise<unknown>;
            }) => {
                mockState.registeredTools.set(name, tool);
                return { dispose: vi.fn() };
            }),
        },
        workspace: {
            findFiles: vi.fn(async (include: string) => {
                if (include === '**/.xlideignore') {
                    return mockState.ignoreUris;
                }
                return mockState.containerUris;
            }),
            fs: {
                readFile: vi.fn(async (uri: { fsPath?: string; path?: string }) => {
                    const key = (uri.fsPath || uri.path || '').replace(/\\/g, '/').toLowerCase();
                    const text = mockState.files.get(key);
                    if (text === undefined) {
                        throw new Error(`ENOENT: ${key}`);
                    }
                    return Buffer.from(text, 'utf8');
                }),
                writeFile: vi.fn(),
            },
            createFileSystemWatcher: vi.fn(() => ({
                dispose: vi.fn(),
                onDidCreate: vi.fn((cb: () => void) => {
                    mockState.watcherHandlers.create.push(cb);
                    return { dispose: vi.fn() };
                }),
                onDidChange: vi.fn((cb: () => void) => {
                    mockState.watcherHandlers.change.push(cb);
                    return { dispose: vi.fn() };
                }),
                onDidDelete: vi.fn((cb: () => void) => {
                    mockState.watcherHandlers.delete.push(cb);
                    return { dispose: vi.fn() };
                }),
            })),
        },
    });
    return base;
});

import {
    parseXlideIgnoreRules,
    XlideIgnoreMatcher,
} from '../../src/xlideIgnore';
import {
    findMacroContainerFiles,
    isPathXlideIgnored,
    onDidChangeXlideIgnore,
    registerXlideIgnoreWatcher,
} from '../../src/macroContainerDiscovery';
import { registerAgentTools } from '../../src/agentTools';

function fakeUri(fsPath: string): { fsPath: string; path: string } {
    return { fsPath, path: fsPath.replace(/\\/g, '/') };
}

describe('XlideIgnoreMatcher (.gitignore semantics)', () => {
    it('ignores comments, blank lines, BOM, and unescaped trailing spaces while keeping escaped ones', () => {
        const rules = parseXlideIgnoreRules([
            '\uFEFF# comment',
            '',
            '   ',
            '*.xlsb   ',
            '\\#literal.xlsm',
            '\\!bang.xlsm',
            'trailing\\ ',
        ].join('\r\n'));

        expect(rules).toHaveLength(4);
        const matcher = new XlideIgnoreMatcher([{ baseDir: '/repo', content: [
            '\uFEFF# comment',
            '*.xlsb   ',
            '\\#literal.xlsm',
            '\\!bang.xlsm',
            'trailing\\ ',
        ].join('\r\n') }]);

        expect(matcher.isIgnored('/repo/Data.xlsb')).toBe(true);
        expect(matcher.isIgnored('/repo/#literal.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/!bang.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/trailing ')).toBe(true);
        expect(matcher.isIgnored('/repo/trailing')).toBe(false);
    });

    it('matches wildcards (*, ?, character classes, **) and anchoring rules', () => {
        const matcher = new XlideIgnoreMatcher([{
            baseDir: '/repo',
            content: [
                '*.xlsb',
                '/RootOnly.xlsm',
                'reports/*.xlsm',
                'legacy/**/*.docm',
                'book_?[0-9].xlsm',
                'keep_[!0-9].xlsm',
            ].join('\n'),
        }]);

        // Unanchored matches at any depth.
        expect(matcher.isIgnored('/repo/a.xlsb')).toBe(true);
        expect(matcher.isIgnored('/repo/sub/deep/a.xlsb')).toBe(true);

        // Leading slash anchors to baseDir.
        expect(matcher.isIgnored('/repo/RootOnly.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/sub/RootOnly.xlsm')).toBe(false);

        // Middle slash anchors to baseDir.
        expect(matcher.isIgnored('/repo/reports/Q1.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/reports/2026/Q1.xlsm')).toBe(false);
        expect(matcher.isIgnored('/repo/old/reports/Q1.xlsm')).toBe(false);

        // Double-star matches zero or more directories.
        expect(matcher.isIgnored('/repo/legacy/A.docm')).toBe(true);
        expect(matcher.isIgnored('/repo/legacy/2025/q4/A.docm')).toBe(true);

        // Single-char ? and character classes.
        expect(matcher.isIgnored('/repo/book_a5.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/book_ab.xlsm')).toBe(false);
        expect(matcher.isIgnored('/repo/keep_x.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/keep_5.xlsm')).toBe(false);
    });

    it('supports directory-only rules and prevents re-including inside an ignored directory', () => {
        const matcher = new XlideIgnoreMatcher([{
            baseDir: '/repo',
            content: [
                'archive/',
                '!archive/Keep.xlsm',
                'staging/*',
                '!staging/Keep.xlsm',
                'deep/**',
                '!deep/Keep.xlsm',
            ].join('\n'),
        }]);

        // archive/ ignores the folder and everything beneath it at any depth.
        expect(matcher.isIgnored('/repo/archive', { isDirectory: true })).toBe(true);
        expect(matcher.isIgnored('/repo/archive', { isDirectory: false })).toBe(false);
        expect(matcher.isIgnored('/repo/archive/Old.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/sub/archive/Old.xlsm')).toBe(true);
        // Once a parent directory is ignored, negation cannot re-include inside it.
        expect(matcher.isIgnored('/repo/archive/Keep.xlsm')).toBe(true);

        // Ignoring children with staging/* allows negating a specific child.
        expect(matcher.isIgnored('/repo/staging/Drop.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/staging/Keep.xlsm')).toBe(false);

        // deep/** ignores everything inside deep/ without ignoring deep/ itself,
        // so !deep/Keep.xlsm can still re-include a child.
        expect(matcher.isIgnored('/repo/deep', { isDirectory: true })).toBe(false);
        expect(matcher.isIgnored('/repo/deep/Drop.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/deep/sub/Drop.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/deep/Keep.xlsm')).toBe(false);
    });

    it('applies nested .xlideignore files with deeper precedence', () => {
        const matcher = new XlideIgnoreMatcher([
            { baseDir: '/repo', content: '*.xlsm\n' },
            { baseDir: '/repo/active', content: '!Main.xlsm\n' },
        ]);

        expect(matcher.isIgnored('/repo/Other.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/active/Other.xlsm')).toBe(true);
        expect(matcher.isIgnored('/repo/active/Main.xlsm')).toBe(false);
    });

    it('handles Windows paths case-insensitively and resolves .. traversal', () => {
        const matcher = new XlideIgnoreMatcher([{
            baseDir: 'C:\\Work\\Project',
            content: 'Secret/\n*.xlsb\n',
        }]);

        expect(matcher.isIgnored('c:\\work\\project\\secret\\Payroll.xlsm')).toBe(true);
        expect(matcher.isIgnored('C:\\Work\\Project\\sub\\..\\Secret\\Payroll.xlsm')).toBe(true);
        expect(matcher.isIgnored('C:\\Work\\Project\\DATA.XLSB')).toBe(true);
        expect(matcher.isIgnored('C:\\Work\\Project\\Active.xlsm')).toBe(false);
        expect(matcher.isIgnored('C:\\Other\\Secret\\Payroll.xlsm')).toBe(false);
    });
});

describe('workspace discovery and agent tool enforcement', () => {
    beforeEach(() => {
        mockState.files.clear();
        mockState.containerUris = [];
        mockState.ignoreUris = [];
        mockState.watcherHandlers.create = [];
        mockState.watcherHandlers.change = [];
        mockState.watcherHandlers.delete = [];
        mockState.registeredTools.clear();
    });

    afterEach(() => {
        vi.clearAllMocks();
    });

    it('filters ignored files and folders out of findMacroContainerFiles and refreshes on watcher events', async () => {
        const ignorePath = 'c:/work/.xlideignore';
        mockState.files.set(ignorePath, 'Archive/\nDraft*.xlsm\n');
        mockState.containerUris = [
            fakeUri('C:\\Work\\Active.xlsm'),
            fakeUri('C:\\Work\\Draft1.xlsm'),
            fakeUri('C:\\Work\\Archive\\Old.xlsm'),
        ];

        const watcherDisposable = registerXlideIgnoreWatcher();
        const changeSpy = vi.fn();
        const sub = onDidChangeXlideIgnore(changeSpy);
        try {
            const first = await findMacroContainerFiles();
            expect(first.map((u) => u.fsPath)).toEqual(['C:\\Work\\Active.xlsm']);
            expect(await isPathXlideIgnored('C:\\Work\\Archive\\Old.xlsm')).toBe(true);
            expect(await isPathXlideIgnored('C:\\Work\\Active.xlsm')).toBe(false);

            // Editing .xlideignore invalidates the cache and notifies subscribers.
            mockState.files.set(ignorePath, 'Archive/\n');
            mockState.watcherHandlers.change.forEach((cb) => cb());
            expect(changeSpy).toHaveBeenCalledTimes(1);

            const second = await findMacroContainerFiles();
            expect(second.map((u) => u.fsPath)).toEqual([
                'C:\\Work\\Active.xlsm',
                'C:\\Work\\Draft1.xlsm',
            ]);
        } finally {
            sub.dispose();
            watcherDisposable.dispose();
        }
    });

    it('refuses XLIDE agent tools when targeting a file or folder ignored by .xlideignore', async () => {
        const ignorePath = 'c:/work/.xlideignore';
        mockState.files.set(ignorePath, 'Private/\nSecret.xlsm\nExports/\n');
        mockState.containerUris = [
            fakeUri('C:\\Work\\Active.xlsm'),
            fakeUri('C:\\Work\\Secret.xlsm'),
            fakeUri('C:\\Work\\Private\\Hidden.xlsm'),
        ];

        const bridgeCall = vi.fn(async () => []);
        registerAgentTools(
            {} as never,
            { call: bridgeCall } as never,
            { refresh: vi.fn(), refreshAgentReviewMarks: vi.fn(), refreshShapes: vi.fn() } as never,
            { notifyFileChanged: vi.fn() } as never,
            { invalidate: vi.fn() } as never,
        );

        // xlide_listProjects omits ignored files.
        const listProjects = mockState.registeredTools.get('xlide_listProjects')!;
        const listed = await listProjects.invoke({ input: {} }, undefined) as { parts: Array<{ value: string }> };
        expect(JSON.parse(listed.parts[0].value)).toEqual(['C:\\Work\\Active.xlsm']);

        // Direct read/write tools refuse ignored files and folders without touching the engine.
        const listModules = mockState.registeredTools.get('xlide_listModules')!;
        await expect(listModules.invoke({ input: { filePath: 'C:\\Work\\Secret.xlsm' } }, undefined))
            .rejects.toThrow('ignored by .xlideignore');
        await expect(listModules.invoke({ input: { filePath: 'C:\\Work\\Private\\Hidden.xlsm' } }, undefined))
            .rejects.toThrow('ignored by .xlideignore');
        expect(bridgeCall).not.toHaveBeenCalled();

        // Folder arguments like exportFolder (absolute or relative) are also refused when ignored.
        const exportModules = mockState.registeredTools.get('xlide_exportModules')!;
        await expect(exportModules.invoke({
            input: { filePath: 'C:\\Work\\Active.xlsm', exportFolder: 'C:\\Work\\Exports' },
        }, undefined)).rejects.toThrow('ignored by .xlideignore');
        await expect(exportModules.invoke({
            input: { filePath: 'C:\\Work\\Active.xlsm', exportFolder: 'Exports' },
        }, undefined)).rejects.toThrow('ignored by .xlideignore');

        // Non-ignored files still work normally.
        await listModules.invoke({ input: { filePath: 'C:\\Work\\Active.xlsm' } }, undefined);
        expect(bridgeCall).toHaveBeenCalledWith('listModules', { path: 'C:\\Work\\Active.xlsm' }, undefined);
    });
});
