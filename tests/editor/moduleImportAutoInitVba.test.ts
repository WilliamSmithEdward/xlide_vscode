import { describe, it, expect, afterEach, vi } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

vi.mock('vscode', () => ({
	workspace: {
		getConfiguration: () => ({
			get: (_key: string, defaultValue?: unknown) => defaultValue,
		}),
		workspaceFolders: [],
		textDocuments: [],
	},
	window: {
		showWarningMessage: vi.fn(),
		showInformationMessage: vi.fn(),
		showErrorMessage: vi.fn(),
	},
	Uri: {
		file: (fsPath: string) => ({ fsPath, path: fsPath, scheme: 'file', toString: () => fsPath }),
		from: (parts: { scheme?: string; path?: string; query?: string }) => ({
			fsPath: parts.path ?? '',
			path: parts.path ?? '',
			scheme: parts.scheme ?? 'file',
			query: parts.query ?? '',
			toString: () => `${parts.scheme ?? 'file'}:${parts.path ?? ''}`,
		}),
	},
	EventEmitter: class {
		event = () => ({ dispose: () => {} });
		fire() {}
		dispose() {}
	},
}));

vi.mock('../../src/officeWriteCoordinator', () => ({
	runWriteWithHostCoordination: async (_filePath: string, action: () => Promise<unknown>) => action(),
}));

import {
	addVbaProject,
	hasVbaProject,
	listModules,
	readModule,
	readModules,
	writeModule,
} from '../../src/vba/projectService';
import { buildImportModuleSyncPlan } from '../../src/moduleSyncPlan';
import { applyImportModuleSyncPlan } from '../../src/moduleImport';
import type { ProjectEngine } from '../../src/projectEngine';

const FIXTURES_DIR = path.resolve(__dirname, '../fixtures/binaries');
const TEMPLATES_DIR = path.resolve(__dirname, '../../assets/templates');

const tempDirs: string[] = [];

afterEach(() => {
	while (tempDirs.length > 0) {
		fs.rmSync(tempDirs.pop()!, { recursive: true, force: true });
	}
});

describe('applyImportModuleSyncPlan auto-initializes vbaProject.bin when missing (issue #1859)', () => {
	it.each([
		{ host: 'Excel', fixture: 'NoVbaFixture.xlsm', template: 'blank.xlsm' },
		{ host: 'Word', fixture: 'NoVbaFixture.docm', template: 'blank.docm' },
		{ host: 'PowerPoint', fixture: 'NoVbaFixture.pptm', template: 'blank.pptm' },
	])('imports classes and standard modules into $host ($fixture) with no vbaProject.bin', async ({ fixture, template }) => {
		const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlide-novba-import-'));
		tempDirs.push(dir);
		const copy = path.join(dir, fixture);
		fs.copyFileSync(path.join(FIXTURES_DIR, fixture), copy);
		expect(hasVbaProject(copy)).toBe(false);

		const importDir = path.join(dir, 'src');
		fs.mkdirSync(importDir, { recursive: true });
		fs.writeFileSync(
			path.join(importDir, 'RestoredClass.cls'),
			'Attribute VB_Name = "RestoredClass"\r\nOption Explicit\r\nPublic Value As Long\r\n',
			'utf8',
		);
		fs.writeFileSync(
			path.join(importDir, 'RestoredMod.bas'),
			'Attribute VB_Name = "RestoredMod"\r\nOption Explicit\r\nPublic Sub Hello()\r\nEnd Sub\r\n',
			'utf8',
		);

		const bridge = {
			call: async (method: string, params: Record<string, unknown>) => {
				const targetPath = (params.path as string | undefined) ?? copy;
				switch (method) {
					case 'hasVbaProject':
						return { hasVbaProject: hasVbaProject(targetPath) };
					case 'addVbaProject':
						return addVbaProject(targetPath, path.join(TEMPLATES_DIR, template));
					case 'listModules':
						return listModules(targetPath);
					case 'readModules':
						return readModules(targetPath, Boolean(params.full));
					case 'readModule':
						return readModule(targetPath, String(params.module), Boolean(params.full));
					case 'writeModule':
						return writeModule(
							targetPath,
							String(params.module),
							String(params.source),
							params.kind === 'class' ? 'class' : 'standard',
							Boolean(params.replaceKindMismatch),
						);
					default:
						throw new Error(`Unexpected bridge call: ${method}`);
				}
			},
		} as unknown as ProjectEngine;

		const plan = await buildImportModuleSyncPlan(bridge, {
			projectPath: copy,
			importFolder: importDir,
			folderLayout: 'flat',
		});
		const logs: string[] = [];
		const result = await applyImportModuleSyncPlan(
			{
				bridge,
				vbaIndex: { invalidate: () => {} } as never,
				explorer: { refresh: () => {}, clearModuleReviewHighlight: () => {} } as never,
				fsProvider: { invalidateProject: () => {}, invalidateModule: () => {}, notifyFileChanged: () => {} } as never,
				analyzer: { invalidateProject: () => {}, refreshOpenDocumentsForProject: () => {} } as never,
				agentDiffs: { clearForModule: () => {} } as never,
			},
			plan,
			plan.items.filter((item) => item.checked).map((item) => item.id),
			{ command: 'test.import', log: (line) => logs.push(line) },
		);

		expect(result.failed, logs.join('\n')).toEqual([]);
		expect(result.written.map((w) => w.moduleName).sort()).toEqual(['RestoredClass', 'RestoredMod']);
		expect(hasVbaProject(copy)).toBe(true);
		expect(listModules(copy).find((m) => m.name === 'RestoredClass')?.type).toBe('class');
		const rawClass = readModule(copy, 'RestoredClass', true).source;
		expect(rawClass).not.toContain('VERSION 1.0 CLASS');
		expect(rawClass).toContain('Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"');
	});
});
