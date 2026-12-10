import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import {
    resolveIdentifierCompletions,
    resolveMemberCompletions,
    resolveTypeCompletions,
} from '../../src/analyzer';
import { buildLiveVbaProjectIndex, projectEditorSymbolContextForModule } from '../../src/vbaProjectAnalysis';
import { VbaEditorProjectContextService } from '../../src/vbaEditorProjectContext';
import { listModuleMembers } from '../../src/vba/moduleSource';
import { memberThemeIconName, orderModuleMembers } from '../../src/moduleDisplay';
import { encodeModuleUri } from '../../src/xlideFileSystem';

describe('issue #1784: module completions, dot-members, and Modules panel', () => {
    it('suggests standard modules, UserForms, and predeclared classes on short prefixes', () => {
        const index = buildLiveVbaProjectIndex([
            {
                moduleName: 'Caller',
                moduleKind: 'standard',
                source: 'Sub Test()\n    My\nEnd Sub',
            },
            {
                moduleName: 'MyHelpers',
                moduleKind: 'standard',
                source: 'Public Sub DoWork()\nEnd Sub',
            },
            {
                moduleName: 'MyDialog',
                moduleKind: 'userform',
                source: 'Public Sub ShowMe()\nEnd Sub',
            },
            {
                moduleName: 'MySingleton',
                moduleKind: 'class',
                source: 'Attribute VB_PredeclaredId = True\nPublic Sub Ping()\nEnd Sub',
            },
            {
                moduleName: 'MyPlainClass',
                moduleKind: 'class',
                source: 'Attribute VB_PredeclaredId = False\nPublic Sub Ping()\nEnd Sub',
            },
        ]);

        const ctx = projectEditorSymbolContextForModule(index, 'Caller');
        const source = 'Sub Test()\n    My\nEnd Sub';
        const offset = source.indexOf('My') + 2;
        const items = resolveIdentifierCompletions(source, offset, {
            moduleName: 'Caller',
            moduleKind: 'standard',
            projectMemberSurfaces: ctx.analysisOptions.projectClassMembers,
            projectProcedures: ctx.externalProjectProcedures,
            projectSymbols: ctx.externalProjectSymbols,
            includeGlobals: false,
            includeRuntime: false,
        });

        const byName = new Map(items.map((item) => [item.name, item]));
        expect(byName.get('MyHelpers')?.kind).toBe('module');
        expect(byName.get('MyDialog')?.kind).toBe('module');
        expect(byName.get('MySingleton')?.kind).toBe('module');
        expect(byName.has('MyPlainClass')).toBe(false);
    });

    it('exposes constants, enums, and enum members with distinct symbolKinds after ModuleName. and ClassName.', () => {
        const index = buildLiveVbaProjectIndex([
            {
                moduleName: 'Caller',
                moduleKind: 'standard',
                source: 'Sub Test()\n    ModA.\nEnd Sub',
            },
            {
                moduleName: 'ModA',
                moduleKind: 'standard',
                source: [
                    'Public Const MAX_ROWS As Long = 100',
                    'Public Enum StatusCode',
                    '    StatusOk = 0',
                    '    StatusFail = 1',
                    'End Enum',
                    'Public Type RecordInfo',
                    '    Id As Long',
                    'End Type',
                    'Public Sub RunJob()',
                    'End Sub',
                ].join('\n'),
            },
            {
                moduleName: 'ClsA',
                moduleKind: 'class',
                source: [
                    'Public Enum ModeKind',
                    '    ModeFast = 1',
                    'End Enum',
                    'Public Sub Execute()',
                    'End Sub',
                ].join('\n'),
            },
        ]);

        const ctx = projectEditorSymbolContextForModule(index, 'Caller');
        const memberCtx = {
            projectClassMembers: ctx.analysisOptions.projectClassMembers,
            projectSymbols: ctx.externalProjectSymbols,
        };

        // Standard module dot-members include Public Const, Public Enum, Enum members, and Subs.
        const modSource = 'Sub Test()\n    ModA.\nEnd Sub';
        const modMembers = resolveMemberCompletions(modSource, modSource.indexOf('ModA.') + 5, memberCtx);
        const modByName = new Map(modMembers.map((m) => [m.name, m]));
        expect(modByName.get('MAX_ROWS')?.symbolKind).toBe('constant');
        expect(modByName.get('StatusCode')?.symbolKind).toBe('enum');
        expect(modByName.get('StatusOk')?.symbolKind).toBe('enumMember');
        expect(modByName.get('RunJob')?.kind).toBe('method');

        // Type position after `As ModA.` offers User-Defined Types and Enums.
        const typeSource = 'Sub Test()\n    Dim r As ModA.\nEnd Sub';
        const typeItems = resolveTypeCompletions(typeSource, typeSource.indexOf('ModA.') + 5, {
            projectTypes: ctx.analysisOptions.projectTypes,
        });
        const typeByName = new Map(typeItems.map((t) => [t.name, t]));
        expect(typeByName.get('RecordInfo')?.kind).toBe('userType');
        expect(typeByName.get('StatusCode')?.kind).toBe('enum');

        // Class module dot-members also expose Public Enum and its members.
        const clsSource = 'Sub Test()\n    Dim c As ClsA\n    c.\nEnd Sub';
        const clsMembers = resolveMemberCompletions(clsSource, clsSource.indexOf('c.') + 2, memberCtx);
        const clsByName = new Map(clsMembers.map((m) => [m.name, m]));
        expect(clsByName.get('ModeKind')?.symbolKind).toBe('enum');
        expect(clsByName.get('ModeFast')?.symbolKind).toBe('enumMember');
        expect(clsByName.get('Execute')?.kind).toBe('method');
    });

    it('does not starve background project-index warming when keystrokes invalidate per-document caches', async () => {
        const projectPath = 'C:\\Work\\Book.xlsm';
        const uri = encodeModuleUri(projectPath, 'Caller');
        const index = buildLiveVbaProjectIndex([
            { moduleName: 'Caller', moduleKind: 'standard', source: 'Sub Main()\nEnd Sub' },
            { moduleName: 'MyHelpers', moduleKind: 'standard', source: 'Public Sub DoWork()\nEnd Sub' },
        ]);

        let cachedContext: unknown = undefined;
        let resolveLoad!: () => void;
        const contextForProject = vi.fn(() => new Promise<unknown>((resolve) => {
            resolveLoad = () => {
                cachedContext = {
                    project: index,
                    moduleMetadata: new Map([
                        ['caller', { moduleName: 'Caller', moduleType: 'standard' }],
                        ['myhelpers', { moduleName: 'MyHelpers', moduleType: 'standard' }],
                    ]),
                    references: [],
                };
                resolve(cachedContext);
            };
        }));

        const service = new VbaEditorProjectContextService({
            cachedContextForProject: () => cachedContext,
            contextForProject,
        } as never);

        const doc = {
            uri,
            version: 1,
            isClosed: false,
            getText: () => 'Sub Main()\n    My\nEnd Sub',
        } as never;

        try {
            // Keystroke 1 starts warming; keystroke 2 invalidates per-document caches.
            service.warmEditorProjectContext(doc, 'Sub Main()\n    M\nEnd Sub');
            service.invalidate(projectPath);
            (doc as { version: number }).version = 2;
            service.warmEditorProjectContext(doc, 'Sub Main()\n    My\nEnd Sub');

            // Let the deferred setTimeout(..., 0) kick off contextForProject once.
            await new Promise((r) => setTimeout(r, 15));
            expect(contextForProject).toHaveBeenCalledTimes(1);

            // Keystroke 3 invalidates again while contextForProject is still in flight.
            service.invalidate(projectPath);
            (doc as { version: number }).version = 3;
            resolveLoad();
            await new Promise((r) => setTimeout(r, 10));

            // Immediately after load completes, readyEditorProjectContext serves sibling modules synchronously.
            const ready = service.readyEditorProjectContext(doc);
            expect(ready?.projectClassMembers?.some((m) => m.name === 'MyHelpers')).toBe(true);
        } finally {
            service.dispose();
        }
    });

    it('lists module-level Const declarations in listModuleMembers without including procedure-local Consts', () => {
        const body = [
            'Option Explicit',
            'Public Const MAX_ROWS As Long = 100',
            'Private Const SEP = ",\'", TITLE As String = "Report"',
            'Const BARE_VAL = 42 \' trailing comment',
            'Public Enum Colors',
            '    Red = 1',
            'End Enum',
            'Public Type Point',
            '    X As Long',
            'End Type',
            'Sub Run()',
            '    Const LOCAL_ONLY = 9',
            'End Sub',
        ].join('\r\n');

        const members = listModuleMembers(body);
        expect(members).toEqual([
            { name: 'MAX_ROWS', kind: 'Const', line: 2, visibility: 'Public' },
            { name: 'SEP', kind: 'Const', line: 3, visibility: 'Private' },
            { name: 'TITLE', kind: 'Const', line: 3, visibility: 'Private' },
            { name: 'BARE_VAL', kind: 'Const', line: 4, visibility: 'Private' },
            { name: 'Colors', kind: 'Enum', line: 5, visibility: 'Public' },
            { name: 'Point', kind: 'Type', line: 8, visibility: 'Public' },
            { name: 'Run', kind: 'Sub', line: 11, visibility: 'Public' },
        ]);

        expect(orderModuleMembers(members, 'kind').map((m) => `${m.kind} ${m.name}`)).toEqual([
            'Const BARE_VAL',
            'Const MAX_ROWS',
            'Const SEP',
            'Const TITLE',
            'Enum Colors',
            'Type Point',
            'Sub Run',
        ]);
        expect(memberThemeIconName('Const MAX_ROWS')).toBe('symbol-constant');
    });
});
