import { afterEach, describe, expect, it, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import * as vscode from 'vscode';
import {
	resolveLinkedExportModule,
	setLinkedExportFoldersForTests,
	type LinkedExportFolderEntry,
} from '../../src/linkedExportFolderLocator';
import { LinkedExportDriftTracker } from '../../src/linkedExportSync';
import { importSingleModuleFile } from '../../src/moduleImport';
import { moduleLocationOfUri } from '../../src/vbaDocumentLocation';
import { setVb6ModuleOwnersForTests } from '../../src/vb6ProjectLocator';
import { projectIdentityKey } from '../../src/projectIdentity';
import { fakeProjectEngine } from '../helpers/fakeProjectEngine';

const tempRoots: string[] = [];

afterEach(() => {
	setLinkedExportFoldersForTests([]);
	setVb6ModuleOwnersForTests(new Map());
	for (const root of tempRoots.splice(0)) {
		fs.rmSync(root, { recursive: true, force: true });
	}
});

function tempDir(): string {
	const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlide-linked-export-'));
	tempRoots.push(dir);
	return dir;
}

describe('linkedExportFolderLocator', () => {
	it('resolves root and nested VBA modules across all Office hosts in folders layout', () => {
		const root = tempDir();
		const entries: LinkedExportFolderEntry[] = [
			{ projectPath: path.join(root, 'Book.xlsm'), exportFolder: path.join(root, 'src-xl'), folderLayout: 'folders', autoImportOnSave: true },
			{ projectPath: path.join(root, 'Doc.docm'), exportFolder: path.join(root, 'src-wd'), folderLayout: 'folders', autoImportOnSave: false },
			{ projectPath: path.join(root, 'Deck.pptm'), exportFolder: path.join(root, 'src-pp'), folderLayout: 'folders', autoImportOnSave: false },
			{ projectPath: path.join(root, 'App.accdb'), exportFolder: path.join(root, 'src-ac'), folderLayout: 'folders', autoImportOnSave: false },
		];

		expect(resolveLinkedExportModule(path.join(root, 'src-xl', 'Core', 'Util', 'Math.bas'), entries)).toEqual({
			kind: 'owner',
			owner: {
				projectPath: path.join(root, 'Book.xlsm'),
				exportFolder: path.join(root, 'src-xl'),
				moduleName: 'Math',
				relativeName: 'Core/Util/Math.bas',
				folderLayout: 'folders',
				autoImportOnSave: true,
			},
		});
		expect(resolveLinkedExportModule(path.join(root, 'src-wd', 'ThisDocument.cls'), entries)).toMatchObject({
			kind: 'owner',
			owner: { projectPath: path.join(root, 'Doc.docm'), moduleName: 'ThisDocument' },
		});
		expect(resolveLinkedExportModule(path.join(root, 'src-pp', 'Slides', 'Nav.bas'), entries)).toMatchObject({
			kind: 'owner',
			owner: { projectPath: path.join(root, 'Deck.pptm'), moduleName: 'Nav' },
		});
		expect(resolveLinkedExportModule(path.join(root, 'src-ac', 'Forms', 'Main.frm'), entries)).toMatchObject({
			kind: 'owner',
			owner: { projectPath: path.join(root, 'App.accdb'), moduleName: 'Main' },
		});
	});

	it('ignores nested files in flat layout and skips VCS/non-VBA files', () => {
		const root = tempDir();
		const entries: LinkedExportFolderEntry[] = [
			{ projectPath: path.join(root, 'Book.xlsm'), exportFolder: path.join(root, 'flat-src'), folderLayout: 'flat', autoImportOnSave: false },
			{ projectPath: path.join(root, 'Book2.xlsm'), exportFolder: path.join(root, 'nested-src'), folderLayout: 'folders', autoImportOnSave: false },
		];

		expect(resolveLinkedExportModule(path.join(root, 'flat-src', 'Mod1.bas'), entries)).toMatchObject({ kind: 'owner' });
		expect(resolveLinkedExportModule(path.join(root, 'flat-src', 'Sub', 'Mod1.bas'), entries)).toEqual({ kind: 'none' });
		expect(resolveLinkedExportModule(path.join(root, 'nested-src', '.git', 'Mod1.bas'), entries)).toEqual({ kind: 'none' });
		expect(resolveLinkedExportModule(path.join(root, 'nested-src', 'UserForm1.frx'), entries)).toEqual({ kind: 'none' });
	});

	it('reports ambiguity when two projects share the same exportFolder', () => {
		const root = tempDir();
		const shared = path.join(root, 'shared');
		const entries: LinkedExportFolderEntry[] = [
			{ projectPath: path.join(root, 'A.xlsm'), exportFolder: shared, folderLayout: 'folders', autoImportOnSave: false },
			{ projectPath: path.join(root, 'B.xlsm'), exportFolder: shared, folderLayout: 'folders', autoImportOnSave: false },
		];

		expect(resolveLinkedExportModule(path.join(shared, 'Mod1.bas'), entries)).toEqual({
			kind: 'ambiguous',
			projectPaths: [path.join(root, 'A.xlsm'), path.join(root, 'B.xlsm')],
		});
	});

	it('wires linked export files into moduleLocationOfUri while preserving VB6 .vbp precedence', () => {
		const root = tempDir();
		const exportFolder = path.join(root, 'src');
		const modFile = path.join(exportFolder, 'Core', 'Helper.bas');
		const projectPath = path.join(root, 'Book.xlsm');

		setLinkedExportFoldersForTests([
			{ projectPath, exportFolder, folderLayout: 'folders', autoImportOnSave: false },
		]);

		expect(moduleLocationOfUri(vscode.Uri.file(modFile))).toEqual({
			projectPath,
			moduleName: 'Helper',
			native: true,
			linkedExport: true,
		});

		const vbpPath = path.join(root, 'Legacy.vbp');
		setVb6ModuleOwnersForTests(new Map([
			[projectIdentityKey(modFile), { vbpPath, moduleName: 'Helper', moduleType: 'standard' }],
		]));
		expect(moduleLocationOfUri(vscode.Uri.file(modFile))).toEqual({
			projectPath: vbpPath,
			moduleName: 'Helper',
			moduleType: 'standard',
			native: true,
		});
	});
});

describe('LinkedExportDriftTracker', () => {
	it('detects external drift only when live source diverged from baseline and incoming disk text', () => {
		const tracker = new LinkedExportDriftTracker();
		const project = 'C:\\Book.xlsm';

		// No baseline yet: never blocks.
		expect(tracker.hasExternalDrift(project, 'Mod1', 'Sub Live()\nEnd Sub\n', 'Sub Disk()\nEnd Sub\n')).toBe(false);

		tracker.recordBaseline(project, 'Mod1', 'Sub Original()\r\nEnd Sub\r\n');
		// Live still matches baseline (ignoring CRLF/LF): no drift.
		expect(tracker.hasExternalDrift(project, 'Mod1', 'Sub Original()\nEnd Sub\n', 'Sub EditedOnDisk()\nEnd Sub\n')).toBe(false);
		// Live changed externally to something different from disk: drift!
		expect(tracker.hasExternalDrift(project, 'Mod1', 'Sub EditedInExcel()\nEnd Sub\n', 'Sub EditedOnDisk()\nEnd Sub\n')).toBe(true);
		// Live already matches incoming disk source: no drift.
		expect(tracker.hasExternalDrift(project, 'Mod1', 'Sub EditedOnDisk()\nEnd Sub\n', 'Sub EditedOnDisk()\nEnd Sub\n')).toBe(false);
	});
});

describe('importSingleModuleFile', () => {
	it('imports a single nested file, adjusts @Folder when requested, and skips missing document modules', async () => {
		const root = tempDir();
		const projectPath = path.join(root, 'Book.xlsm');
		const folderPath = path.join(root, 'src');
		fs.mkdirSync(path.join(folderPath, 'Core'), { recursive: true });
		const basPath = path.join(folderPath, 'Core', 'NewMod.bas');
		fs.writeFileSync(basPath, 'Attribute VB_Name = "NewMod"\nSub Go()\nEnd Sub\n', 'utf8');
		const sheetPath = path.join(folderPath, 'Sheet99.cls');
		fs.writeFileSync(sheetPath, 'Attribute VB_Base = "{00020820-0000-0000-C000-000000000046}"\nOption Explicit\n', 'utf8');

		const written: Array<{ module: string; source: string }> = [];
		const baseBridge = fakeProjectEngine([]);
		const bridge = {
			...baseBridge,
			async call<T>(method: string, params?: Record<string, unknown>): Promise<T> {
				if (method === 'writeModule' || method === 'createModule') {
					written.push({
						module: String(params?.module ?? params?.name ?? ''),
						source: String(params?.source ?? ''),
					});
					return { ok: true } as T;
				}
				return baseBridge.call<T>(method, params);
			},
		};
		const deps = {
			bridge,
			explorer: { refresh: () => undefined, markDirty: () => undefined },
			fsProvider: { notifyFileChanged: () => undefined, invalidate: () => undefined },
			vbaIndex: { invalidate: () => undefined, invalidateProject: () => undefined, invalidateModule: () => undefined },
		} as never;

		const created = await importSingleModuleFile(deps, {
			projectPath,
			folderPath,
			sourcePath: basPath,
			relativeName: 'Core/NewMod.bas',
			moduleName: 'NewMod',
			adjustFolderAnnotations: true,
			command: 'xlide.importCurrentFileToProject',
			log: () => undefined,
		});
		expect(created).toMatchObject({
			status: 'imported',
			moduleName: 'NewMod',
			created: true,
		});
		expect(written[0]?.source).toContain('\'@Folder("Core")');

		const skipped = await importSingleModuleFile(deps, {
			projectPath,
			folderPath,
			sourcePath: sheetPath,
			relativeName: 'Sheet99.cls',
			moduleName: 'Sheet99',
			command: 'xlide.autoImportOnSave',
			log: () => undefined,
		});
		expect(skipped.status).toBe('skipped');
		expect(skipped.reason).toContain('cannot be created directly');
	});
});
