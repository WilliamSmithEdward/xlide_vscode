import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as vscode from 'vscode';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import { fakeConfig } from '../helpers/fakeConfig';
import {
    detectSmartBlockOpener,
    isSmartBlockClosedAhead,
    smartBlockInsertion,
} from '../../src/vbaSmartEnter';
import {
    applyXlideGlobalSettingsMessage,
    buildXlideGlobalSettingsModel,
    renderXlideGlobalSettingsHtml,
} from '../../src/globalSettingsWebview';
import { XLIDE_GLOBAL_SETTING_KEYS } from '../../src/globalSettings';
import {
    buildProjectReferenceMap,
    formatProjectReferenceMap,
    languageIdForReferenceMapFormat,
} from '../../src/projectReferenceMap';
import { targetProjectPathForCreate } from '../../src/commands/projectCrudCommands';
import { decodeVbaSourceBytes, encodeCodePage } from '../../src/vba/codePages';
import { exportProjectModules } from '../../src/moduleExport';
import { buildImportModuleSyncPlan } from '../../src/moduleSyncPlan';
import { applyImportModuleSyncPlan } from '../../src/moduleImport';
import type { ProjectEngine } from '../../src/projectEngine';
import type { XlideNode } from '../../src/projectExplorer';

const REPO_ROOT = path.resolve(__dirname, '../..');
const tempDirs: string[] = [];

function makeTempDir(prefix: string): string {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
    tempDirs.push(dir);
    return dir;
}

afterEach(() => {
    vi.restoreAllMocks();
    for (const dir of tempDirs.splice(0, tempDirs.length)) {
        fs.rmSync(dir, { recursive: true, force: true });
    }
});

describe('VBIDE UX parity (#507, #472, #475, #494, #515)', () => {
    describe('#507 module-row right-click create commands', () => {
        it('resolves project path from project, folder, and module explorer nodes', () => {
            const filePath = 'C:/work/Book.xlsm';
            const projectNode: XlideNode = { kind: 'project', label: 'Book.xlsm', filePath };
            const folderNode: XlideNode = { kind: 'folder', label: 'Core', filePath, folder: 'Core' };
            const moduleNode: XlideNode = {
                kind: 'module',
                label: 'Module1',
                filePath,
                moduleName: 'Module1',
                moduleType: 'standard',
            };
            const subNode: XlideNode = {
                kind: 'sub',
                label: 'Run',
                filePath,
                moduleName: 'Module1',
                line: 3,
            };

            expect(targetProjectPathForCreate(projectNode)).toBe(filePath);
            expect(targetProjectPathForCreate(folderNode)).toBe(filePath);
            expect(targetProjectPathForCreate(moduleNode)).toBe(filePath);
            expect(targetProjectPathForCreate(subNode)).toBeUndefined();
            expect(targetProjectPathForCreate(undefined)).toBeUndefined();
        });

        it('contributes view/item/context menu entries matching module rows in package.json', () => {
            const manifest = JSON.parse(
                fs.readFileSync(path.join(REPO_ROOT, 'package.json'), 'utf8'),
            ) as {
                contributes: {
                    menus: {
                        'view/item/context': Array<{ command: string; when?: string }>;
                    };
                };
            };
            const items = manifest.contributes.menus['view/item/context'];
            const whenFor = (command: string): string =>
                items.find((entry) => entry.command === command)?.when ?? '';

            for (const cmd of ['xlide.newModule', 'xlide.newClassModule', 'xlide.newUserForm']) {
                const when = whenFor(cmd);
                expect(when, `${cmd} when clause`).toContain('module-');
                expect(when, `${cmd} when clause`).toContain('folder');
            }
        });
    });

    describe('#472 optional Smart Enter settings', () => {
        it('omits the loop variable on Next when omitNextLoopVariable is enabled', () => {
            expect(detectSmartBlockOpener('For i = 1 To 10')).toEqual({ endKeyword: 'Next i' });
            expect(detectSmartBlockOpener('For i = 1 To 10', { omitNextLoopVariable: true })).toEqual({
                endKeyword: 'Next',
            });
            expect(detectSmartBlockOpener('For Each item In items', { omitNextLoopVariable: true })).toEqual({
                endKeyword: 'Next',
            });
        });

        it('inserts On Error GoTo 0 after On Error GoTo <label> when autoInsertOnErrorGoTo0 is enabled', () => {
            expect(detectSmartBlockOpener('On Error GoTo ErrHandler')).toBeUndefined();
            const opener = detectSmartBlockOpener('On Error GoTo ErrHandler', {
                autoInsertOnErrorGoTo0: true,
            });
            expect(opener).toEqual({ endKeyword: 'On Error GoTo 0', keepIndent: true });

            // Never trigger for reset/disable/resume forms.
            expect(detectSmartBlockOpener('On Error GoTo 0', { autoInsertOnErrorGoTo0: true })).toBeUndefined();
            expect(detectSmartBlockOpener('On Error GoTo -1', { autoInsertOnErrorGoTo0: true })).toBeUndefined();
            expect(detectSmartBlockOpener('On Error Resume Next', { autoInsertOnErrorGoTo0: true })).toBeUndefined();

            const insertion = smartBlockInsertion('    On Error GoTo ErrHandler', '', opener!, {
                eol: '\n',
                layout: 'compact',
            });
            expect(insertion.bodyText).toBe('    ');
            expect(insertion.replacementText).toBe('    \n    On Error GoTo 0');

            // Already closed ahead in the same procedure -> true.
            expect(isSmartBlockClosedAhead(
                ['Sub A()', '    On Error GoTo ErrHandler', '    ', '    On Error GoTo 0', 'End Sub'],
                1,
                opener!,
            )).toBe(true);

            // Already closed on a labeled or colon-separated line -> true.
            expect(isSmartBlockClosedAhead(
                ['Sub A()', '    On Error GoTo ErrHandler', '    ', 'CleanExit: On Error GoTo 0', 'End Sub'],
                1,
                opener!,
            )).toBe(true);

            // Only closed in a later procedure -> false (stops at End Sub).
            expect(isSmartBlockClosedAhead(
                [
                    'Sub A()',
                    '    On Error GoTo ErrHandler',
                    '    ',
                    'End Sub',
                    'Sub B()',
                    '    On Error GoTo 0',
                    'End Sub',
                ],
                1,
                opener!,
            )).toBe(false);
        });
    });

    describe('#475 confirmed Reset All Settings in Global Settings webview', () => {
        it('renders the Reset All Settings button in the Global Settings header', () => {
            const html = renderXlideGlobalSettingsHtml(
                buildXlideGlobalSettingsModel(fakeConfig({})),
            );
            expect(html).toContain('data-action="resetAllSettings"');
            expect(html).toContain('Reset All Settings');
        });

        it('does not reset settings when modal confirmation is cancelled', async () => {
            const updates: Array<{ key: string; value: unknown; target: unknown }> = [];
            const config = fakeConfig(
                { 'docs.enabled': false, 'smartEnter.omitNextLoopVariable': true },
                new Set(['docs.enabled', 'smartEnter.omitNextLoopVariable']),
                updates,
            );
            vi.mocked(vscode.window.showWarningMessage).mockResolvedValueOnce(undefined);

            await expect(
                applyXlideGlobalSettingsMessage(config, { type: 'resetAllSettings' }),
            ).resolves.toBe(false);
            expect(vscode.window.showWarningMessage).toHaveBeenCalledWith(
                'Reset all XLIDE global settings to their defaults?',
                { modal: true },
                'Reset All',
            );
            expect(updates).toEqual([]);
        });

        it('resets all configured XLIDE_GLOBAL_SETTING_KEYS when confirmed', async () => {
            const updates: Array<{ key: string; value: unknown; target: unknown }> = [];
            const configured = new Set<string>([
                'docs.enabled',
                'smartEnter.omitNextLoopVariable',
                'smartEnter.autoInsertOnErrorGoTo0',
            ]);
            const config = fakeConfig(
                {
                    'docs.enabled': false,
                    'smartEnter.omitNextLoopVariable': true,
                    'smartEnter.autoInsertOnErrorGoTo0': true,
                },
                configured,
                updates,
            );
            vi.mocked(vscode.window.showWarningMessage).mockResolvedValueOnce('Reset All' as never);

            await expect(
                applyXlideGlobalSettingsMessage(config, { type: 'resetAllSettings' }),
            ).resolves.toBe(true);
            expect(XLIDE_GLOBAL_SETTING_KEYS).toContain('smartEnter.omitNextLoopVariable');
            expect(XLIDE_GLOBAL_SETTING_KEYS).toContain('smartEnter.autoInsertOnErrorGoTo0');
            expect(updates.map((u) => u.key).sort()).toEqual([
                'docs.enabled',
                'smartEnter.autoInsertOnErrorGoTo0',
                'smartEnter.omitNextLoopVariable',
            ]);
            expect(updates.every((u) => u.value === undefined && u.target === true)).toBe(true);
        });
    });

    describe('#494 Project Reference Map export', () => {
        const sampleModules = [
            {
                moduleName: 'MainMod',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub RunAll()',
                    '    Dim svc As DataService',
                    '    Set svc = New DataService',
                    '    svc.Execute',
                    '    Helpers.LogInfo "done"',
                    '    FormatTotal 42',
                    'End Sub',
                ].join('\r\n'),
            },
            {
                moduleName: 'Helpers',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub LogInfo(ByVal msg As String)',
                    '    Debug.Print msg',
                    'End Sub',
                    'Public Function FormatTotal(ByVal amount As Double) As String',
                    '    FormatTotal = CStr(amount)',
                    'End Function',
                ].join('\r\n'),
            },
            {
                moduleName: 'DataService',
                type: 'class',
                source: [
                    'Option Explicit',
                    'Public Sub Execute()',
                    '    Helpers.LogInfo "exec"',
                    'End Sub',
                ].join('\r\n'),
            },
        ];

        it('builds cross-module edges and exports Markdown, Mermaid, JSON, and CSV', () => {
            const map = buildProjectReferenceMap('Sales.xlsm', sampleModules);
            expect(map.projectName).toBe('Sales.xlsm');
            expect(map.modules.map((m) => m.name)).toEqual(['DataService', 'Helpers', 'MainMod']);
            expect(map.edges).toEqual([
                { from: 'DataService', to: 'Helpers', symbols: ['Helpers', 'LogInfo'] },
                { from: 'MainMod', to: 'DataService', symbols: ['DataService'] },
                { from: 'MainMod', to: 'Helpers', symbols: ['FormatTotal', 'Helpers', 'LogInfo'] },
            ]);

            const md = formatProjectReferenceMap(map, 'markdown');
            expect(md).toContain('# Reference Map: Sales.xlsm');
            expect(md).toContain('| MainMod | Helpers | FormatTotal, Helpers, LogInfo |');

            const mmd = formatProjectReferenceMap(map, 'mermaid');
            expect(mmd).toContain('graph LR');
            expect(mmd).toContain('["MainMod"]');
            expect(mmd).toContain('-->|"FormatTotal, Helpers, LogInfo"|');

            const json = JSON.parse(formatProjectReferenceMap(map, 'json')) as typeof map;
            expect(json.edges).toEqual(map.edges);

            const csv = formatProjectReferenceMap(map, 'csv');
            expect(csv).toContain('from,to,symbols');
            expect(csv).toContain('MainMod,Helpers,FormatTotal; Helpers; LogInfo');

            expect(languageIdForReferenceMapFormat('markdown')).toBe('markdown');
            expect(languageIdForReferenceMapFormat('mermaid')).toBe('mermaid');
            expect(languageIdForReferenceMapFormat('json')).toBe('json');
            expect(languageIdForReferenceMapFormat('csv')).toBe('csv');
        });
    });

    describe('#515 non-Latin UTF-8/ANSI module sync round-trip', () => {
        const cases: ReadonlyArray<{
            label: string;
            codePage: number;
            moduleName: string;
            comment: string;
        }> = [
            { label: 'Japanese', codePage: 932, moduleName: '売上集計', comment: '日本語のコメント' },
            { label: 'Arabic', codePage: 1256, moduleName: 'حسابات', comment: 'تعليق باللغة العربية' },
            { label: 'Cyrillic', codePage: 1251, moduleName: 'Отчеты', comment: 'Комментарий на русском' },
            { label: 'German', codePage: 1252, moduleName: 'Prüfung_Größe', comment: 'Übersicht für Änderungen' },
        ];

        it('decodes UTF-8 (with/without BOM) and Windows ANSI bytes without mojibake', () => {
            for (const c of cases) {
                const source = `Attribute VB_Name = "${c.moduleName}"\r\n' ${c.comment}\r\nOption Explicit\r\n`;
                const utf8NoBom = Buffer.from(source, 'utf8');
                const utf8WithBom = Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), utf8NoBom]);
                const ansiBytes = encodeCodePage(source, c.codePage);

                expect(decodeVbaSourceBytes(utf8NoBom, c.codePage), `${c.label} UTF-8`).toBe(source);
                expect(decodeVbaSourceBytes(utf8WithBom, c.codePage), `${c.label} UTF-8 BOM`).toBe(source);
                expect(decodeVbaSourceBytes(ansiBytes, c.codePage), `${c.label} CP${c.codePage}`).toBe(source);
                expect(decodeVbaSourceBytes(ansiBytes, c.codePage)).not.toContain('\uFFFD');
            }
        });

        it('round-trips non-Latin module names and comments through export -> import sync', async () => {
            const root = makeTempDir('xlide-nonlatin-sync-');
            const projectPath = path.join(root, 'Intl.xlsm');
            const exportFolder = path.join(root, 'vba_src');
            fs.writeFileSync(projectPath, '');

            const store = new Map<string, { name: string; type: string; source: string }>();
            for (const c of cases) {
                store.set(c.moduleName.toLowerCase(), {
                    name: c.moduleName,
                    type: 'standard',
                    source: `' ${c.comment}\r\nOption Explicit\r\nPublic Sub Run_${c.label}()\r\nEnd Sub\r\n`,
                });
            }

            const bridge = {
                call: vi.fn(async (method: string, params: Record<string, unknown>) => {
                    if (method === 'listModules') {
                        return [...store.values()].map((m) => ({ name: m.name, type: m.type }));
                    }
                    if (method === 'readModules') {
                        return [...store.values()].map((m) => ({
                            name: m.name,
                            type: m.type,
                            source: `Attribute VB_Name = "${m.name}"\r\n${m.source}`,
                        }));
                    }
                    if (method === 'readModule') {
                        const mod = store.get(String(params.module).toLowerCase());
                        return { source: mod?.source ?? '' };
                    }
                    if (method === 'readModuleForExport') {
                        const mod = store.get(String(params.module).toLowerCase());
                        return {
                            source: `Attribute VB_Name = "${mod?.name ?? ''}"\r\n${mod?.source ?? ''}`,
                            type: mod?.type ?? 'standard',
                        };
                    }
                    if (method === 'writeModule') {
                        const name = String(params.module);
                        const source = String(params.source ?? '');
                        store.set(name.toLowerCase(), { name, type: 'standard', source });
                        return { ok: true };
                    }
                    if (method === 'hasVbaProject') {
                        return { hasVbaProject: true };
                    }
                    return {};
                }),
            } as unknown as ProjectEngine;

            const exported = await exportProjectModules(bridge, {
                filePath: projectPath,
                exportFolder,
                exportMode: 'exportAll',
                folderLayout: 'flat',
            });
            expect(exported.writtenCount).toBe(cases.length);

            // Modify every exported file with an updated non-Latin comment, then import back.
            for (const c of cases) {
                const fileOnDisk = path.join(exportFolder, `${c.moduleName}.bas`);
                expect(fs.existsSync(fileOnDisk), `missing exported ${c.label} file`).toBe(true);
                const updatedText = [
                    `Attribute VB_Name = "${c.moduleName}"`,
                    `' ${c.comment} (v2)`,
                    'Option Explicit',
                    `Public Sub Run_${c.label}()`,
                    'End Sub',
                    '',
                ].join('\r\n');
                fs.writeFileSync(fileOnDisk, updatedText, 'utf8');
            }

            const plan = await buildImportModuleSyncPlan(bridge, {
                projectPath,
                importFolder: exportFolder,
                importMode: 'updateOnly',
                folderLayout: 'flat',
            });
            expect(plan.items.length).toBe(cases.length);
            expect(plan.items.every((item) => item.status === 'will-update')).toBe(true);

            const applied = await applyImportModuleSyncPlan(
                {
                    bridge,
                    explorer: { refresh: vi.fn() } as never,
                    fsProvider: { notifyFileChanged: vi.fn() } as never,
                    vbaIndex: { invalidate: vi.fn() } as never,
                },
                plan,
                plan.items.map((item) => item.id),
                { command: 'xlide.importModulesFromFolder', log: () => undefined },
            );

            expect(applied.failed).toEqual([]);
            expect(applied.written.length).toBe(cases.length);
            for (const c of cases) {
                const mod = store.get(c.moduleName.toLowerCase());
                expect(mod?.source, `${c.label} synced back cleanly`).toContain(`${c.comment} (v2)`);
                expect(mod?.source).not.toContain('\uFFFD');
            }
        });
    });
});
