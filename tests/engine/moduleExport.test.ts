import { afterEach, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { fakeProjectEngine } from '../helpers/fakeProjectEngine';
import {
	exportProjectModule,
	exportProjectModules,
} from '../../src/moduleExport';
import {
	readProjectSettings,
	settingsPathForProject,
	writeProjectSettings,
} from '../../src/projectSettings';

const tempRoots: string[] = [];

afterEach(() => {
	for (const root of tempRoots.splice(0)) {
		fs.rmSync(root, { recursive: true, force: true });
	}
});

function tempWorkbook(): { root: string; project: string; exportFolder: string } {
	const root = fs.mkdtempSync(path.join(os.tmpdir(), 'xlide-export-'));
	tempRoots.push(root);
	const project = path.join(root, 'Book.xlsm');
	const exportFolder = path.join(root, 'repo');
	fs.writeFileSync(project, '', 'utf8');
	return { root, project, exportFolder };
}

describe('moduleExport', () => {
	it('exports one module and writes only project sync settings to the sidecar', async () => {
		const { project, exportFolder } = tempWorkbook();
		await writeProjectSettings(project, {
			exportFolder,
			exportMode: 'trueUp',
		});
		const bridge = fakeProjectEngine([
			{ name: 'Module1', type: 'standard', source: 'Attribute VB_Name = "Module1"\nSub T()\nEnd Sub\n' },
			{ name: 'Other', type: 'standard', source: 'Sub Other()\nEnd Sub\n' },
		]);

		const result = await exportProjectModule(bridge, {
			filePath: project,
			moduleName: 'module1',
		});

		expect(result).toMatchObject({
			moduleName: 'Module1',
			moduleType: 'standard',
			relativeName: 'Module1.bas',
			written: true,
			writtenFiles: ['Module1.bas'],
		});
		expect(fs.readFileSync(path.join(exportFolder, 'Module1.bas'), 'utf8')).toBe(
			'Attribute VB_Name = "Module1"\nSub T()\nEnd Sub\n',
		);
		expect(await readProjectSettings(project)).toEqual({
			exportFolder,
			exportMode: 'trueUp',
			folderLayout: 'folders',
		});
		expect(settingsPathForProject(project)).toBe(path.join(path.dirname(project), 'Book.xlsm.xlide_settings.json'));
	});

	it('keeps all-module true-up behavior on the shared module-file writer', async () => {
		const { project, exportFolder } = tempWorkbook();
		fs.mkdirSync(exportFolder, { recursive: true });
		fs.writeFileSync(path.join(exportFolder, 'Stale.bas'), 'old', 'utf8');
		await writeProjectSettings(project, {
			exportFolder,
			exportMode: 'trueUp',
		});
		const bridge = fakeProjectEngine([
			{ name: 'Module1', type: 'standard', source: 'Sub T()\nEnd Sub\n' },
			{ name: 'Person', type: 'class', source: 'VERSION 1.0 CLASS\n' },
		]);

		const result = await exportProjectModules(bridge, { filePath: project });

		expect(result).toMatchObject({
			writtenCount: 2,
			removedCount: 1,
			writtenFiles: ['Module1.bas', 'Person.cls'],
			removedFiles: ['Stale.bas'],
		});
		expect(fs.existsSync(path.join(exportFolder, 'Stale.bas'))).toBe(false);
		expect(fs.existsSync(path.join(exportFolder, 'Module1.bas'))).toBe(true);
		expect(fs.existsSync(path.join(exportFolder, 'Person.cls'))).toBe(true);
		expect(settingsPathForProject(project)).toBe(path.join(path.dirname(project), 'Book.xlsm.xlide_settings.json'));
	});

	it('only deletes root bas/cls/frm module files during true-up in flat layout', async () => {
		const { project, exportFolder } = tempWorkbook();
		fs.mkdirSync(exportFolder, { recursive: true });
		fs.writeFileSync(path.join(exportFolder, 'Stale.bas'), 'old', 'utf8');
		fs.writeFileSync(path.join(exportFolder, 'StaleClass.cls'), 'old', 'utf8');
		fs.writeFileSync(path.join(exportFolder, 'Notes.txt'), 'keep', 'utf8');
		// A stale .frm is a module file and goes; its binary .frx sidecar is
		// not a module and must never be touched by true-up (#21).
		fs.writeFileSync(path.join(exportFolder, 'UserForm1.frm'), 'old', 'utf8');
		fs.writeFileSync(path.join(exportFolder, 'UserForm1.frx'), 'keep', 'utf8');
		fs.mkdirSync(path.join(exportFolder, 'nested'));
		fs.writeFileSync(path.join(exportFolder, 'nested', 'StaleClass.cls'), 'keep', 'utf8');
		await writeProjectSettings(project, { exportFolder, exportMode: 'trueUp', folderLayout: 'flat' });

		const result = await exportProjectModules(fakeProjectEngine([
			{ name: 'Module1', type: 'standard', source: 'Sub T()\nEnd Sub\n' },
		]), { filePath: project });

		expect(result.removedFiles).toEqual(['Stale.bas', 'StaleClass.cls', 'UserForm1.frm']);
		expect(fs.existsSync(path.join(exportFolder, 'Stale.bas'))).toBe(false);
		expect(fs.existsSync(path.join(exportFolder, 'StaleClass.cls'))).toBe(false);
		expect(fs.existsSync(path.join(exportFolder, 'Notes.txt'))).toBe(true);
		expect(fs.existsSync(path.join(exportFolder, 'UserForm1.frm'))).toBe(false);
		expect(fs.existsSync(path.join(exportFolder, 'UserForm1.frx'))).toBe(true);
		expect(fs.existsSync(path.join(exportFolder, 'nested', 'StaleClass.cls'))).toBe(true);
	});

	it('exports modules into Rubberduck @Folder subdirectories by default and prunes empty stale dirs on true-up', async () => {
		const { project, exportFolder } = tempWorkbook();
		fs.mkdirSync(path.join(exportFolder, 'Legacy', 'Old'), { recursive: true });
		fs.writeFileSync(path.join(exportFolder, 'Legacy', 'Old', 'Moved.bas'), 'Sub Old()\nEnd Sub\n', 'utf8');
		await writeProjectSettings(project, { exportFolder, exportMode: 'trueUp' });

		const result = await exportProjectModules(fakeProjectEngine([
			{ name: 'Moved', type: 'standard', source: '\'@Folder("Core.Util")\nSub T()\nEnd Sub\n' },
			{ name: 'Helper', type: 'standard', source: '\'@Folder(Util)\nSub H()\nEnd Sub\n' },
			{ name: 'RootMod', type: 'standard', source: 'Sub R()\nEnd Sub\n' },
		]), { filePath: project });

		expect(result.folderLayout).toBe('folders');
		expect(result.writtenFiles).toEqual(['Core/Util/Moved.bas', 'Util/Helper.bas', 'RootMod.bas']);
		expect(result.removedFiles).toEqual(['Legacy/Old/Moved.bas']);
		expect(fs.existsSync(path.join(exportFolder, 'Core', 'Util', 'Moved.bas'))).toBe(true);
		expect(fs.existsSync(path.join(exportFolder, 'Util', 'Helper.bas'))).toBe(true);
		expect(fs.existsSync(path.join(exportFolder, 'RootMod.bas'))).toBe(true);
		expect(fs.existsSync(path.join(exportFolder, 'Legacy'))).toBe(false);
		expect(fs.existsSync(exportFolder)).toBe(true);
	});

	it('preserves project analysis overrides when exporting modules', async () => {
		const { project, exportFolder } = tempWorkbook();
		await writeProjectSettings(project, {
			exportFolder,
			exportMode: 'exportAll',
			analysis: {
				visibleSeverities: ['error', 'information'],
				untrackedRules: ['option-explicit-missing'],
			},
		});

		await exportProjectModules(fakeProjectEngine([
			{ name: 'Module1', type: 'standard', source: 'Sub T()\nEnd Sub\n' },
		]), { filePath: project, exportMode: 'trueUp' });

		expect(await readProjectSettings(project)).toEqual({
			exportFolder,
			exportMode: 'trueUp',
			folderLayout: 'folders',
			analysis: {
				visibleSeverities: ['error', 'information'],
				untrackedRules: ['option-explicit-missing'],
			},
		});
	});

});

describe('non-ASCII export bytes (issue #6, the "exporting" half)', () => {
	it('writes exported Cyrillic source as correct UTF-8 bytes', async () => {
		// The reported symptom covered opening AND exporting. The engine-read
		// half is pinned in vbaCodePages.test.ts; this pins the disk half: the
		// exported .bas contains the real text as UTF-8 - the same on-disk
		// format 2.6.1's backend wrote - not mojibake, not '?' substitutions.
		const { project, exportFolder } = tempWorkbook();
		await writeProjectSettings(project, {
			exportFolder,
			exportMode: 'exportAll',
		});
		const source = "' Модуль: mdTest\nSub Проверка()\nEnd Sub\n";
		const bridge = fakeProjectEngine([
			{ name: 'mdTest', type: 'standard', source },
		]);

		const result = await exportProjectModule(bridge, {
			filePath: project,
			moduleName: 'mdTest',
		});
		expect(result.written).toBe(true);

		const bytes = fs.readFileSync(path.join(exportFolder, 'mdTest.bas'));
		expect(bytes.equals(Buffer.from(source, 'utf8'))).toBe(true);
		expect(bytes.toString('utf8')).toContain('Модуль: mdTest');
		expect(bytes.toString('utf8')).not.toContain('Ìîäóëü');
	});
});
