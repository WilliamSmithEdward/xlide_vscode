import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
const host = vi.hoisted(() => ({ findFiles: vi.fn() }));
vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock({
    workspace: { findFiles: host.findFiles, workspaceFolders: [{ uri: { fsPath: 'C:/work' } }] },
}));
import { ProjectExplorer } from '../../src/projectExplorer';
import {
    discardPendingAgentReview,
    hasPendingAgentReview,
    keepAgentChange,
    pqAgentReviewKey,
    presentAgentModuleWrite,
    renamePendingAgentReview,
    revertAgentChange,
    trackModuleWriteForAgentReview,
} from '../../src/xlideAgentDiff';
import { AgentReviewDecorationProvider, projectDecorationUri } from '../../src/agentReviewDecorations';
const BOOK = 'C:/work/App.vbp', OTHER = 'C:/work/Other.vbp';
let explorers: ProjectExplorer[] = [], reviews: Array<[string, string]> = [];
beforeEach(() => { explorers = []; reviews = []; });
afterEach(() => {
    for (const [path, name] of reviews) keepAgentChange(path, name);
    for (const explorer of explorers) explorer.dispose();
});
async function pending(name: string, path = BOOK) {
    reviews.push([path, name]);
    await presentAgentModuleWrite(path, name, { before: 'Sub Old()\nEnd Sub', beforeExisted: true, after: 'Sub New()\nEnd Sub' });
}
async function create(modules: Array<{ name: string; type: string; folder?: string }>, other = false) {
    host.findFiles.mockResolvedValue((other ? [BOOK, OTHER] : [BOOK]).map(fsPath => ({ scheme: 'file', fsPath })));
    const explorer = new ProjectExplorer({ call: vi.fn(async () => modules) } as unknown as ConstructorParameters<typeof ProjectExplorer>[0]);
    explorers.push(explorer); explorer.setView('folders');
    const projects = await explorer.getChildren();
    for (const project of projects) await explorer.getChildren(project);
    return explorer;
}
function countPaths(explorer: ProjectExplorer, names: string[], path = BOOK) {
    let reads = 0;
    for (const name of names) Object.defineProperty(explorer.getModuleNode(path, name)!, 'filePath', {
        configurable: true, get() { reads++; return path; },
    });
    return () => reads;
}
function badge(explorer: ProjectExplorer, folder: string, path = BOOK) {
    return explorer.getTreeItem(explorer.getFolderNode(path, folder)!);
}
const modules = Array.from({ length: 1000 }, (_, i) => ({
    name: 'M' + String(i).padStart(4, '0'), type: 'standard', folder: 'F' + String(i).padStart(4, '0'),
}));

describe('folder review lookups', () => {
    it('visits only the pending module when rendering 200 unrelated folders', async () => {
        const explorer = await create(modules);
        await pending('m0999');
        const reads = countPaths(explorer, modules.map(module => module.name));
        for (let i = 0; i < 200; i++) expect(badge(explorer, modules[i].folder).description).not.toContain('agent edit');
        expect(reads()).toBeLessThanOrEqual(200);
        expect(badge(explorer, 'F0999').description).toContain('agent edit');
    });

    it('does not scan loaded rows for an agent refresh of an unknown module', async () => {
        const explorer = await create(modules), reads = countPaths(explorer, modules.map(module => module.name));
        explorer.refreshAgentReviewMarks(BOOK, 'NotLoaded');
        expect(reads()).toBe(0);
    });

    it('keeps the no-review path free of module reads', async () => {
        const explorer = await create(modules), reads = countPaths(explorer, modules.map(module => module.name));
        for (let i = 0; i < 200; i++) expect(badge(explorer, modules[i].folder).description).not.toContain('agent edit');
        expect(reads()).toBe(0);
    });

    it('isolates projects with identical module names and skips unknown review identities', async () => {
        const explorer = await create([{ name: 'M', type: 'standard', folder: 'Shared' }], true);
        await pending('Missing'); await pending('m', OTHER);
        expect(badge(explorer, 'Shared').description).not.toContain('agent edit');
        expect(badge(explorer, 'Shared', OTHER).description).toContain('agent edit');
    });

    it('tracks nested folders, editor moves and review completion with normalized module names', async () => {
        const explorer = await create([{ name: 'Ledger', type: 'standard', folder: 'Accounts.Ledger' }]);
        const initial = badge(explorer, 'Accounts').id;
        await pending('LEDGER');
        expect(badge(explorer, 'Accounts').description).toContain('agent edit');
        expect(badge(explorer, 'Accounts.Ledger').description).toContain('agent edit');
        expect(badge(explorer, 'Accounts').id).toBe(initial);
        explorer.setModuleFolder(BOOK, 'ledger', 'Moved.Deep');
        const [project] = await explorer.getChildren(); await explorer.getChildren(project);
        expect(badge(explorer, 'Accounts').description).not.toContain('agent edit');
        expect(badge(explorer, 'Moved').description).toContain('agent edit');
        const moved = badge(explorer, 'Moved').id;
        keepAgentChange(BOOK, 'Ledger');
        expect(badge(explorer, 'Moved').description).not.toContain('agent edit');
        expect(badge(explorer, 'Moved').id).toBe(moved);
    });

    it('highlights Power Query rows, groups, Power Queries folder, and workbook badge on agent edits and supports Keep/Revert', async () => {
        const xlsm = 'C:/work/PqBook.xlsm';
        host.findFiles.mockResolvedValue([{ scheme: 'file', fsPath: xlsm }]);
        const bridge = {
            call: vi.fn(async (method: string) => {
                if (method === 'listModules') { return []; }
                if (method === 'listSheets') { return []; }
                if (method === 'listPowerQueries') {
                    return {
                        filePath: xlsm,
                        hasDataMashup: true,
                        queries: [{
                            name: 'SalesRaw',
                            stepCount: 3,
                            isFunction: false,
                            isParameter: false,
                            isPrivate: false,
                            dependencies: [],
                            groupId: 'grp-1',
                        }],
                        groups: [{ id: 'grp-1', name: 'Staging' }],
                    };
                }
                return [];
            }),
        };
        const explorer = new ProjectExplorer(bridge as unknown as ConstructorParameters<typeof ProjectExplorer>[0]);
        explorers.push(explorer);
        const [project] = await explorer.getChildren();
        const projectChildren = await explorer.getChildren(project);
        const pqFolder = projectChildren.find((n) => n.kind === 'pqFolder')!;
        const pqFolderChildren = await explorer.getChildren(pqFolder);
        const pqGroup = pqFolderChildren.find((n) => n.kind === 'pqGroup')!;
        const pqGroupChildren = await explorer.getChildren(pqGroup);
        const pqQuery = pqGroupChildren.find((n) => n.kind === 'pqQuery')!;

        const reviewKey = pqAgentReviewKey('SalesRaw');
        reviews.push([xlsm, reviewKey]);
        await presentAgentModuleWrite(xlsm, reviewKey, {
            before: 'let Source = 1 in Source',
            beforeExisted: true,
            after: 'let Source = 2 in Source',
        });

        const queryItem = explorer.getTreeItem(pqQuery);
        expect(queryItem.contextValue).toBe('pqQuery-agent-pending');
        expect(queryItem.description).toContain('agent edit');
        expect(queryItem.resourceUri).toBeDefined();

        expect(explorer.getTreeItem(pqGroup).description).toContain('agent edit');
        expect(explorer.getTreeItem(pqFolder).description).toContain('agent edit');

        const decorations = new AgentReviewDecorationProvider();
        try {
            const projDeco = decorations.provideFileDecoration(projectDecorationUri(xlsm));
            expect(projDeco?.badge).toBe('1');
            const queryDeco = decorations.provideFileDecoration(queryItem.resourceUri!);
            expect(queryDeco?.badge).toBe('AI');
        } finally {
            decorations.dispose();
        }

        // Revert restores the before-image via writePowerQueryFormula and clears the highlight.
        const writePowerQueryFormula = vi.fn(async () => undefined);
        await revertAgentChange({
            readModuleSource: vi.fn(async () => ''),
            writeModuleSource: vi.fn(async () => undefined),
            deleteModule: vi.fn(async () => undefined),
            readPowerQueryFormula: vi.fn(async () => 'let Source = 2 in Source'),
            writePowerQueryFormula,
            deletePowerQuery: vi.fn(async () => undefined),
        }, xlsm, reviewKey);
        expect(writePowerQueryFormula).toHaveBeenCalledWith(xlsm, 'SalesRaw', 'let Source = 1 in Source');
        expect(explorer.getTreeItem(pqQuery).contextValue).toBe('pqQuery');
        expect(explorer.getTreeItem(pqQuery).description).not.toContain('agent edit');
        expect(explorer.getTreeItem(pqFolder).description).not.toContain('agent edit');

        // User follow-up edits, renames, and deletes sync with pending PQ agent reviews.
        await presentAgentModuleWrite(xlsm, reviewKey, {
            before: 'let Source = 1 in Source',
            beforeExisted: true,
            after: 'let Source = 2 in Source',
        });
        trackModuleWriteForAgentReview(xlsm, reviewKey, 'let Source = 3 in Source');
        expect(hasPendingAgentReview(xlsm, reviewKey)).toBe(true);
        const renamedKey = pqAgentReviewKey('SalesClean');
        reviews.push([xlsm, renamedKey]);
        renamePendingAgentReview(xlsm, reviewKey, renamedKey);
        expect(hasPendingAgentReview(xlsm, reviewKey)).toBe(false);
        expect(hasPendingAgentReview(xlsm, renamedKey)).toBe(true);
        trackModuleWriteForAgentReview(xlsm, renamedKey, 'let Source = 1 in Source');
        expect(hasPendingAgentReview(xlsm, renamedKey)).toBe(false);

        await presentAgentModuleWrite(xlsm, renamedKey, {
            before: '',
            beforeExisted: false,
            after: 'let Source = 9 in Source',
        });
        discardPendingAgentReview(xlsm, renamedKey);
        expect(hasPendingAgentReview(xlsm, renamedKey)).toBe(false);
    });
});
