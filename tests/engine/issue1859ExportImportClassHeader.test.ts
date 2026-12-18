import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import {
	deleteModule,
	listModules,
	readModule,
	readModules,
	renameModule,
	writeModule,
} from '../../src/vba/projectService';
import {
	attributeValue,
	hasPollutedBinaryClassHeader,
	mergeEditableModuleHeaderAttributes,
	sanitizeBinaryClassHeader,
	splitVbaSource,
} from '../../src/vba/moduleSource';
import { serializeProjectStream, VbaProject } from '../../src/vba/vbaProject';
import { openMacroContainer } from '../../src/vba/macroContainer';
import { vbaHeaderBlockEnd } from '../../src/vbaSourceScan';
import { decodeVbaSourceBytes } from '../../src/vba/codePages';
import {
	ensureClassExportPreamble,
	exportProjectModules,
} from '../../src/moduleExport';
import {
	buildExportModuleSyncPlan,
	buildImportModuleSyncPlan,
} from '../../src/moduleSyncPlan';
import type { ProjectEngine } from '../../src/projectEngine';

const FIXTURES_DIR = path.resolve(__dirname, '../fixtures/binaries');

const HOST_FIXTURES = [
	{ host: 'Excel', file: 'SheetsFixture.xlsm' },
	{ host: 'Word', file: 'WordFixture.docm' },
	{ host: 'PowerPoint', file: 'PowerPointFixture.pptm' },
	{ host: 'Access', file: 'AccessFixture.accdb' },
] as const;

const tempDirs: string[] = [];

function makeTempDir(prefix: string): string {
	const dir = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
	tempDirs.push(dir);
	return dir;
}

function makeDirectBridge(projectPath: string): ProjectEngine {
	return {
		call: async (method: string, params: Record<string, unknown>) => {
			const targetPath = (params.path as string | undefined) ?? projectPath;
			switch (method) {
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
					throw new Error(`Unexpected bridge call in test: ${method}`);
			}
		},
	} as unknown as ProjectEngine;
}

afterEach(() => {
	while (tempDirs.length > 0) {
		const dir = tempDirs.pop()!;
		fs.rmSync(dir, { recursive: true, force: true });
	}
});

describe('issue #1859: class export preamble and module-kind mismatch replacement', () => {
	it('prepends VERSION 1.0 CLASS preamble idempotently and preserves LF line endings', () => {
		const rawCrlf = 'Attribute VB_Name = "Widget"\r\nOption Explicit\r\n';
		const withPreamble = ensureClassExportPreamble(rawCrlf);
		expect(withPreamble.startsWith("VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\nAttribute VB_Name = \"Widget\"\r\n")).toBe(true);
		expect(ensureClassExportPreamble(withPreamble)).toBe(withPreamble);

		const rawLf = 'Attribute VB_Name = "Widget"\nOption Explicit\n';
		expect(ensureClassExportPreamble(rawLf)).toBe(
			"VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\nAttribute VB_Name = \"Widget\"\nOption Explicit\n",
		);
	});

	it('exports normal class modules with VERSION 1.0 CLASS but omits it on document and standard modules', async () => {
		const dir = makeTempDir('xlide-1859-export-');
		const exportDir = path.join(dir, 'exported');
		const bridge = {
			call: async (method: string) => {
				if (method === 'readModules') {
					return [
						{
							name: 'NormalClass',
							type: 'class',
							source: 'Attribute VB_Name = "NormalClass"\r\nAttribute VB_GlobalNameSpace = False\r\nOption Explicit\r\n',
						},
						{
							name: 'ThisWorkbook',
							type: 'document',
							documentType: 'workbook',
							source: 'Attribute VB_Name = "ThisWorkbook"\r\nOption Explicit\r\n',
						},
						{
							name: 'Sheet1',
							type: 'document',
							documentType: 'worksheet',
							source: 'Attribute VB_Name = "Sheet1"\r\nOption Explicit\r\n',
						},
						{
							name: 'Helpers',
							type: 'standard',
							source: 'Attribute VB_Name = "Helpers"\r\nOption Explicit\r\n',
						},
					];
				}
				throw new Error(`Unexpected call: ${method}`);
			},
		} as unknown as ProjectEngine;

		const fakeWorkbook = path.join(dir, 'Book.xlsm');
		await exportProjectModules(bridge, {
			filePath: fakeWorkbook,
			exportFolder: exportDir,
			exportMode: 'updateOnly',
			folderLayout: 'flat',
		});

		const normalClassText = fs.readFileSync(path.join(exportDir, 'NormalClass.cls'), 'utf8');
		const thisWorkbookText = fs.readFileSync(path.join(exportDir, 'ThisWorkbook.cls'), 'utf8');
		const sheet1Text = fs.readFileSync(path.join(exportDir, 'Sheet1.cls'), 'utf8');
		const helpersText = fs.readFileSync(path.join(exportDir, 'Helpers.bas'), 'utf8');

		expect(normalClassText.startsWith("VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n")).toBe(true);
		expect(thisWorkbookText.startsWith('VERSION 1.0 CLASS')).toBe(false);
		expect(sheet1Text.startsWith('VERSION 1.0 CLASS')).toBe(false);
		expect(helpersText.startsWith('VERSION 1.0 CLASS')).toBe(false);

		// Export plan and import plan both treat the freshly exported files as unchanged.
		const exportPlan = await buildExportModuleSyncPlan(bridge, {
			projectPath: fakeWorkbook,
			exportFolder: exportDir,
			folderLayout: 'flat',
		});
		expect(exportPlan.items.every((item) => item.status === 'unchanged')).toBe(true);

		const importPlan = await buildImportModuleSyncPlan(bridge, {
			projectPath: fakeWorkbook,
			importFolder: exportDir,
			folderLayout: 'flat',
		});
		expect(importPlan.items.every((item) => item.status === 'unchanged')).toBe(true);
	});

	it('flags standard/class kind mismatches as will-update in buildImportModuleSyncPlan even when bodies match', async () => {
		const dir = makeTempDir('xlide-1859-mismatch-plan-');
		const importDir = path.join(dir, 'src');
		fs.mkdirSync(importDir, { recursive: true });
		fs.writeFileSync(
			path.join(importDir, 'MisimportedClass.cls'),
			"VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\nAttribute VB_Name = \"MisimportedClass\"\r\nOption Explicit\r\nPublic Value As Long\r\n",
			'utf8',
		);
		fs.writeFileSync(
			path.join(importDir, 'MisimportedStd.bas'),
			'Attribute VB_Name = "MisimportedStd"\r\nOption Explicit\r\nPublic Sub Ping()\r\nEnd Sub\r\n',
			'utf8',
		);

		const bridge = {
			call: async (method: string) => {
				if (method === 'readModules') {
					return [
						{
							name: 'MisimportedClass',
							type: 'standard',
							source: 'Attribute VB_Name = "MisimportedClass"\r\nOption Explicit\r\nPublic Value As Long\r\n',
						},
						{
							name: 'MisimportedStd',
							type: 'class',
							source: 'Attribute VB_Name = "MisimportedStd"\r\nOption Explicit\r\nPublic Sub Ping()\r\nEnd Sub\r\n',
						},
					];
				}
				throw new Error(`Unexpected call: ${method}`);
			},
		} as unknown as ProjectEngine;

		const plan = await buildImportModuleSyncPlan(bridge, {
			projectPath: path.join(dir, 'Book.xlsm'),
			importFolder: importDir,
			folderLayout: 'flat',
		});
		const clsItem = plan.items.find((item) => item.moduleName === 'MisimportedClass');
		const stdItem = plan.items.find((item) => item.moduleName === 'MisimportedStd');

		expect(clsItem?.kindMismatch).toBe(true);
		expect(clsItem?.status).toBe('will-update');
		expect(clsItem?.moduleType).toBe('class');
		expect(clsItem?.checked).toBe(true);
		expect(clsItem?.warning).toMatch(/Kind mismatch/i);

		expect(stdItem?.kindMismatch).toBe(true);
		expect(stdItem?.status).toBe('will-update');
		expect(stdItem?.moduleType).toBe('standard');
		expect(stdItem?.checked).toBe(true);
		expect(stdItem?.warning).toMatch(/Kind mismatch/i);
	});

	it.each(HOST_FIXTURES)(
		'replaces standard <-> class kind mismatches cleanly on $host ($file) and exports class with VERSION 1.0 CLASS',
		async ({ file }) => {
			const dir = makeTempDir(`xlide-1859-${path.parse(file).name}-`);
			const copy = path.join(dir, file);
			fs.copyFileSync(path.join(FIXTURES_DIR, file), copy);

			// Seed a standard module that should actually be a class module.
			writeModule(copy, 'KindFlipProbe', 'Option Explicit\r\nPublic Tag As String\r\n', 'standard');
			expect(listModules(copy).find((m) => m.name === 'KindFlipProbe')?.type).toBe('standard');

			// Default writeModule (replaceKindMismatch = false) preserves existing kind.
			writeModule(copy, 'KindFlipProbe', 'Option Explicit\r\nPublic Tag As String\r\n', 'class');
			expect(listModules(copy).find((m) => m.name === 'KindFlipProbe')?.type).toBe('standard');

			// With replaceKindMismatch = true, standard -> class replaces the module as a class.
			writeModule(copy, 'KindFlipProbe', 'Option Explicit\r\nPublic Tag As String\r\n', 'class', true);
			expect(listModules(copy).find((m) => m.name === 'KindFlipProbe')?.type).toBe('class');

			// Exporting the class includes VERSION 1.0 CLASS on every Office host (including Access).
			const exportDir = path.join(dir, 'exported');
			const bridge = makeDirectBridge(copy);
			await exportProjectModules(bridge, {
				filePath: copy,
				exportFolder: exportDir,
				exportMode: 'updateOnly',
				folderLayout: 'flat',
			});
			const exportedClass = fs.readFileSync(path.join(exportDir, 'KindFlipProbe.cls'), 'utf8');
			expect(exportedClass.startsWith("VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n")).toBe(true);
			expect(exportedClass).toContain('Public Tag As String');

			// And class -> standard works cleanly in reverse too.
			writeModule(copy, 'KindFlipProbe', 'Option Explicit\r\nPublic Sub Hello()\r\nEnd Sub\r\n', 'standard', true);
			expect(listModules(copy).find((m) => m.name === 'KindFlipProbe')?.type).toBe('standard');
			expect(readModule(copy, 'KindFlipProbe').source).toContain('Public Sub Hello()');
		},
	);

	it('mergeEditableModuleHeaderAttributes merges only editable attributes and preserves structural ones', () => {
		const targetClass = [
			'Attribute VB_Name = "MyClass"',
			'Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"',
			'Attribute VB_GlobalNameSpace = False',
			'Attribute VB_Creatable = False',
			'Attribute VB_PredeclaredId = False',
			'Attribute VB_Exposed = False',
			'',
		].join('\r\n');
		const incomingClass = [
			'VERSION 1.0 CLASS',
			'BEGIN',
			"  MultiUse = -1  'True",
			'END',
			'Attribute VB_Name = "SpoofedName"',
			'Attribute VB_Base = "SpoofedBase"',
			'Attribute VB_PredeclaredId = True',
			'Attribute VB_Exposed = True',
			'Attribute VB_Description = "Singleton factory"',
			'',
		].join('\r\n');

		const merged = mergeEditableModuleHeaderAttributes(targetClass, incomingClass, 'class');
		expect(attributeValue(merged, 'VB_Name')).toBe('MyClass');
		expect(attributeValue(merged, 'VB_Base')).toBe('0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}');
		expect(attributeValue(merged, 'VB_PredeclaredId')).toBe('True');
		expect(attributeValue(merged, 'VB_Exposed')).toBe('True');
		expect(attributeValue(merged, 'VB_Description')).toBe('Singleton factory');

		// Standard modules only accept VB_Description, never class instancing flags.
		const mergedStd = mergeEditableModuleHeaderAttributes(
			'Attribute VB_Name = "Mod1"\r\n',
			'Attribute VB_Name = "Other"\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Description = "Helpers"\r\n',
			'standard',
		);
		expect(attributeValue(mergedStd, 'VB_Name')).toBe('Mod1');
		expect(attributeValue(mergedStd, 'VB_PredeclaredId')).toBe('');
		expect(attributeValue(mergedStd, 'VB_Description')).toBe('Helpers');
	});

	it.each(HOST_FIXTURES)(
		'preserves raw Attribute VB_* header edits on import across $host ($file) while letting @annotations win',
		({ file }) => {
			const dir = makeTempDir(`xlide-header-attrs-${path.parse(file).name}-`);
			const copy = path.join(dir, file);
			fs.copyFileSync(path.join(FIXTURES_DIR, file), copy);

			// 1. New class imported with raw Attribute VB_* header (no '@PredeclaredId comment).
			const rawPredeclaredClass = [
				'VERSION 1.0 CLASS',
				'BEGIN',
				"  MultiUse = -1  'True",
				'END',
				'Attribute VB_Name = "FactoryClass"',
				'Attribute VB_GlobalNameSpace = False',
				'Attribute VB_Creatable = False',
				'Attribute VB_PredeclaredId = True',
				'Attribute VB_Exposed = True',
				'Attribute VB_Description = "Factory helper"',
				'Option Explicit',
				'Public Function Create() As FactoryClass',
				'    Set Create = New FactoryClass',
				'End Function',
				'',
			].join('\r\n');
			writeModule(copy, 'FactoryClass', rawPredeclaredClass, 'class');

			const afterCreate = readModule(copy, 'FactoryClass', true).source;
			expect(attributeValue(afterCreate, 'VB_PredeclaredId')).toBe('True');
			expect(attributeValue(afterCreate, 'VB_Exposed')).toBe('True');
			expect(attributeValue(afterCreate, 'VB_Description')).toBe('Factory helper');

			// 2. Explicit flip back to False in the imported .cls header is honored.
			const flippedFalse = rawPredeclaredClass.replace(
				'Attribute VB_PredeclaredId = True',
				'Attribute VB_PredeclaredId = False',
			);
			writeModule(copy, 'FactoryClass', flippedFalse, 'class');
			expect(attributeValue(readModule(copy, 'FactoryClass', true).source, 'VB_PredeclaredId')).toBe('False');

			// 3. Rubberduck '@PredeclaredId annotation still takes precedence over a False header line.
			const withAnnotation = flippedFalse.replace(
				'Option Explicit',
				"'@PredeclaredId\r\nOption Explicit",
			);
			writeModule(copy, 'FactoryClass', withAnnotation, 'class');
			expect(attributeValue(readModule(copy, 'FactoryClass', true).source, 'VB_PredeclaredId')).toBe('True');
		},
	);

	it('never overwrites document module headers (ThisWorkbook) from an incoming .cls header', () => {
		const dir = makeTempDir('xlide-header-attrs-doc-');
		const copy = path.join(dir, 'SheetsFixture.xlsm');
		fs.copyFileSync(path.join(FIXTURES_DIR, 'SheetsFixture.xlsm'), copy);

		const incomingDoc = [
			'Attribute VB_Name = "ThisWorkbook"',
			'Attribute VB_PredeclaredId = False',
			'Attribute VB_Exposed = False',
			'Option Explicit',
			'Private Sub Workbook_Open()',
			'End Sub',
			'',
		].join('\r\n');
		writeModule(copy, 'ThisWorkbook', incomingDoc, 'class');
		const after = readModule(copy, 'ThisWorkbook', true).source;
		expect(attributeValue(after, 'VB_PredeclaredId')).toBe('True');
		expect(attributeValue(after, 'VB_Exposed')).toBe('True');
		expect(listModules(copy).find((m) => m.name === 'ThisWorkbook')?.type).toBe('document');
	});

	it('strips UTF-8 BOMs and falls back to cp1252 for VBE-exported ANSI files', () => {
		// UTF-8 BOM in raw string
		const bomCls = '\uFEFFVERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  \'True\r\nEND\r\nAttribute VB_Name = "BomClass"\r\nOption Explicit\r\n';
		const split = splitVbaSource(bomCls);
		expect(split.header.startsWith('VERSION 1.0 CLASS')).toBe(true);
		expect(split.body).toBe('Option Explicit\r\n');
		expect(ensureClassExportPreamble(bomCls).startsWith('VERSION 1.0 CLASS')).toBe(true);

		// UTF-8 BOM in raw bytes
		const utf8BomBytes = Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from('Option Explicit\r\n\' Café €\r\n', 'utf8')]);
		expect(decodeVbaSourceBytes(utf8BomBytes)).toBe('Option Explicit\r\n\' Café €\r\n');

		// Windows-1252 bytes exported directly by VBE (0xE9 = é, 0x80 = €, 0xA3 = £)
		const cp1252Bytes = Buffer.from([0x27, 0x20, 0x43, 0x61, 0x66, 0xe9, 0x20, 0x80, 0x20, 0xa3]);
		expect(decodeVbaSourceBytes(cp1252Bytes)).toBe('\' Café € £');
	});

	it('treats VBE-exported .cls without Attribute VB_Base as unchanged against container class with VB_Base', async () => {
		const dir = makeTempDir('xlide-vb-base-compare-');
		const importDir = path.join(dir, 'src');
		fs.mkdirSync(importDir, { recursive: true });
		// VBE-exported .cls has VERSION 1.0 CLASS and no Attribute VB_Base
		const vbeCls = [
			'VERSION 1.0 CLASS',
			'BEGIN',
			"  MultiUse = -1  'True",
			'END',
			'Attribute VB_Name = "VbeClass"',
			'Attribute VB_GlobalNameSpace = False',
			'Attribute VB_Creatable = False',
			'Attribute VB_PredeclaredId = False',
			'Attribute VB_Exposed = False',
			'Option Explicit',
			'Public Count As Long',
			'',
		].join('\r\n');
		fs.writeFileSync(path.join(importDir, 'VbeClass.cls'), vbeCls, 'utf8');

		const bridge = {
			call: async (method: string) => {
				if (method === 'readModules') {
					return [
						{
							name: 'VbeClass',
							type: 'class',
							source: [
								'Attribute VB_Name = "VbeClass"',
								'Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"',
								'Attribute VB_GlobalNameSpace = False',
								'Attribute VB_Creatable = False',
								'Attribute VB_PredeclaredId = False',
								'Attribute VB_Exposed = False',
								'Option Explicit',
								'Public Count As Long',
								'',
							].join('\r\n'),
						},
					];
				}
				throw new Error(`Unexpected call: ${method}`);
			},
		} as unknown as ProjectEngine;

		const plan = await buildImportModuleSyncPlan(bridge, {
			projectPath: path.join(dir, 'Book.xlsm'),
			importFolder: importDir,
			folderLayout: 'flat',
		});
		expect(plan.items).toHaveLength(1);
		expect(plan.items[0].status).toBe('unchanged');

		// Changing VB_PredeclaredId in the VBE-exported .cls still triggers will-update
		fs.writeFileSync(
			path.join(importDir, 'VbeClass.cls'),
			vbeCls.replace('Attribute VB_PredeclaredId = False', 'Attribute VB_PredeclaredId = True'),
			'utf8',
		);
		const updatedPlan = await buildImportModuleSyncPlan(bridge, {
			projectPath: path.join(dir, 'Book.xlsm'),
			importFolder: importDir,
			folderLayout: 'flat',
		});
		expect(updatedPlan.items[0].status).toBe('will-update');
	});

	it('heals polluted binary class streams (VERSION 1.0 CLASS in vbaProject.bin) and reaches unchanged on re-import without VERSION 1.0 CLASS on disk', async () => {
		const dir = makeTempDir('xlide-1859-heal-');
		const copy = path.join(dir, 'SheetsFixture.xlsm');
		fs.copyFileSync(path.join(FIXTURES_DIR, 'SheetsFixture.xlsm'), copy);

		// Simulate a workbook polluted by v10.0.0-v12.0.4: inject VERSION 1.0 CLASS directly into the CFB class stream.
		const container = openMacroContainer(fs.readFileSync(copy), copy);
		const cfb = container.vbaCfb();
		const proj = VbaProject.parse(cfb);
		const pollutedSource = [
			'VERSION 1.0 CLASS',
			'BEGIN',
			"  MultiUse = -1  'True",
			'END',
			'Attribute VB_Name = "PollutedClass"',
			'Attribute VB_GlobalNameSpace = False',
			'Attribute VB_Creatable = False',
			'Attribute VB_PredeclaredId = False',
			'Attribute VB_Exposed = False',
			'Option Explicit',
			'Public Function Ping() As String',
			'    Ping = "ok"',
			'End Function',
			'',
		].join('\r\n');
		proj.addModule('PollutedClass', pollutedSource, 'other');
		proj.save(cfb);
		fs.writeFileSync(copy, container.toFileBytes(cfb));

		const rawBefore = readModule(copy, 'PollutedClass', true).source;
		expect(hasPollutedBinaryClassHeader(rawBefore)).toBe(true);

		// Disk .cls has NO VERSION 1.0 CLASS and HAS VB_Base/VB_TemplateDerived/VB_Customizable (LoganAC34's exact files).
		const importDir = path.join(dir, 'src');
		fs.mkdirSync(importDir, { recursive: true });
		const diskClsNoPreamble = [
			'Attribute VB_Name = "PollutedClass"',
			'Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"',
			'Attribute VB_GlobalNameSpace = False',
			'Attribute VB_Creatable = False',
			'Attribute VB_PredeclaredId = False',
			'Attribute VB_Exposed = False',
			'Attribute VB_TemplateDerived = False',
			'Attribute VB_Customizable = False',
			'Option Explicit',
			'Public Function Ping() As String',
			'    Ping = "ok"',
			'End Function',
			'',
		].join('\r\n');
		fs.writeFileSync(path.join(importDir, 'PollutedClass.cls'), diskClsNoPreamble, 'utf8');

		const bridge = makeDirectBridge(copy);
		// First import plan flags the polluted binary header for repair.
		const plan1 = await buildImportModuleSyncPlan(bridge, {
			projectPath: copy,
			importFolder: importDir,
			folderLayout: 'flat',
		});
		expect(plan1.items).toHaveLength(1);
		expect(plan1.items[0].status).toBe('will-update');
		expect(plan1.items[0].detail).toBe('Will repair class header');

		// Writing via writeModule heals the binary stream.
		writeModule(copy, 'PollutedClass', diskClsNoPreamble, 'class', false);
		const rawAfter = readModule(copy, 'PollutedClass', true).source;
		expect(hasPollutedBinaryClassHeader(rawAfter)).toBe(false);
		expect(rawAfter).not.toContain('VERSION 1.0 CLASS');
		expect(rawAfter).toContain('Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"');
		expect(rawAfter).toContain('Attribute VB_TemplateDerived = False');
		expect(rawAfter).toContain('Attribute VB_Customizable = False');

		// Immediate re-import plan is now unchanged (no infinite loop), both without AND with VERSION 1.0 CLASS on disk.
		const plan2 = await buildImportModuleSyncPlan(bridge, {
			projectPath: copy,
			importFolder: importDir,
			folderLayout: 'flat',
		});
		expect(plan2.items[0].status).toBe('unchanged');

		fs.writeFileSync(path.join(importDir, 'PollutedClass.cls'), ensureClassExportPreamble(diskClsNoPreamble), 'utf8');
		const plan3 = await buildImportModuleSyncPlan(bridge, {
			projectPath: copy,
			importFolder: importDir,
			folderLayout: 'flat',
		});
		expect(plan3.items[0].status).toBe('unchanged');
	});

	it('updates PROJECTwm and REC_MODULEPRIVATE when adding, updating, and deleting CFB class modules', () => {
		const dir = makeTempDir('xlide-1859-cfb-meta-');
		const copy = path.join(dir, 'SheetsFixture.xlsm');
		fs.copyFileSync(path.join(FIXTURES_DIR, 'SheetsFixture.xlsm'), copy);

		writeModule(copy, 'PrivateCls', 'Option Explicit\r\nPublic X As Long\r\n', 'class');
		let cfb = openMacroContainer(fs.readFileSync(copy), copy).vbaCfb();
		let proj = VbaProject.parse(cfb);
		expect(proj.getModule('PrivateCls')?.isPrivate).toBe(true);
		const wmAfterAdd = cfb.getStream('PROJECTwm').toString('latin1');
		expect(wmAfterAdd).toContain('PrivateCls\0');

		// Exposing the class flips REC_MODULEPRIVATE off.
		writeModule(
			copy,
			'PrivateCls',
			'Attribute VB_Name = "PrivateCls"\r\nAttribute VB_Exposed = True\r\nOption Explicit\r\nPublic X As Long\r\n',
			'class',
		);
		cfb = openMacroContainer(fs.readFileSync(copy), copy).vbaCfb();
		proj = VbaProject.parse(cfb);
		expect(proj.getModule('PrivateCls')?.isPrivate).toBe(false);

		// Deleting removes it from PROJECTwm too.
		deleteModule(copy, 'PrivateCls');
		cfb = openMacroContainer(fs.readFileSync(copy), copy).vbaCfb();
		const wmAfterDelete = cfb.getStream('PROJECTwm').toString('latin1');
		expect(wmAfterDelete).not.toContain('PrivateCls\0');
	});

	it('anchors serializeProjectStream immediately after ID= when no module declarations exist (PowerPoint)', () => {
		const raw = Buffer.from([
			'ID="{11111111-2222-3333-4444-555555555555}"',
			'Name="VBAProject"',
			'HelpContextID="0"',
			'VersionCompatible32="393222000"',
			'CMG="0000"',
			'DPB="0000"',
			'GC="0000"',
			'',
			'[Host Extender Info]',
			'&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000',
			'',
			'[Workspace]',
			'',
		].join('\r\n'), 'latin1');

		const updated = serializeProjectStream(raw, new Map(), {
			addModules: [['SlideHelper', 'Class']],
		}).toString('latin1');
		const lines = updated.split('\r\n');
		expect(lines.indexOf('Class=SlideHelper')).toBe(lines.indexOf('ID="{11111111-2222-3333-4444-555555555555}"') + 1);
		expect(lines.indexOf('Class=SlideHelper')).toBeLessThan(lines.indexOf('Name="VBAProject"'));
	});

	it('handles case-mismatched PROJECTwm/PROJECT entries in Access (AccessFormFixture.accdb basket/Basket)', () => {
		const dir = makeTempDir('xlide-1859-access-case-');
		const copy = path.join(dir, 'AccessFormFixture.accdb');
		fs.copyFileSync(path.join(FIXTURES_DIR, 'AccessFormFixture.accdb'), copy);

		// Rename and delete 'basket' (lowercase in dir, 'Basket' in PROJECTwm).
		renameModule(copy, 'basket', 'CartItem');
		expect(listModules(copy).some((m) => m.name === 'CartItem')).toBe(true);
		deleteModule(copy, 'CartItem');
		expect(listModules(copy).some((m) => m.name === 'CartItem')).toBe(false);
	});

	it('skips Object = lines between VERSION and Begin in splitVbaSource and vbaHeaderBlockEnd', () => {
		const vb6Frm = [
			'VERSION 5.00',
			'Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"',
			'Begin VB.Form Form1',
			'   Caption = "Demo"',
			'End',
			'Attribute VB_Name = "Form1"',
			'Option Explicit',
			'Private Sub Form_Load()',
			'End Sub',
			'',
		].join('\r\n');
		const split = splitVbaSource(vb6Frm);
		expect(split.body).toBe('Option Explicit\r\nPrivate Sub Form_Load()\r\nEnd Sub\r\n');
		expect(vbaHeaderBlockEnd(vb6Frm.split('\r\n'))).toBe(5);
		expect(sanitizeBinaryClassHeader('VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  \'True\r\nEND\r\nAttribute VB_Name = "Foo"\r\n', 'Foo'))
			.toContain('Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"');
	});
});
