// Excel sheet/cell operations and Excel/Word/PowerPoint shape operations.

import * as path from 'path';
import { hostPlatform } from './hostPlatform';
import { openMacroContainer, type MacroContainer } from './macroContainer';
import { sheetsOfBiff, type WorkbookSheet } from './workbookSheets';
import { ZipArchive } from './zip';
import { XlsxWorkbook, type CellValue, type SheetSummary } from './xlsx';
import type { ShapeEdit, ShapeInfo } from './shapes';
import { editSlideShape, listSlideShapes, presentationSlides, requireSlide } from './pptShapes';
import {
	WORD_SHAPE_MACRO_REFUSAL,
	defaultStory,
	documentStories,
	editStoryShape,
	listStoryShapes,
	requireStory,
} from './docShapes';
import { parseModule } from '../analyzer/parser/parseModule';
import { isVb6ProjectPath } from './vb6/vb6Project';
import { assertProjectAccess, atomicContainerWrite, cachedPackage } from './projectServiceContainer';
import { listModules, readModule } from './projectServiceModules';

/** The OOXML sheet/cell surface, or an honest refusal for containers without one. */
function sheetSurface(filePath: string): XlsxWorkbook {
	const entry = cachedPackage(filePath);
	const { container } = entry;
	if (container.kind !== 'excel' || !container.xlsx) {
		throw new Error(
			`${path.basename(filePath)} is ${container.description}; it has no worksheet surface.`,
		);
	}
	if (!container.xlsx.hasSheetSurface()) {
		// .xlsb: the workbook part is binary (xl/workbook.bin), which the
		// sheet reader does not parse. VBA editing is unaffected.
		throw new Error(
			`${path.basename(filePath)} is a binary Excel workbook (.xlsb); its worksheet data is `
			+ 'stored in a binary format XLIDE does not read. VBA editing is unaffected - save the '
			+ 'workbook as .xlsm to use the sheet and cell tools.',
		);
	}
	return container.xlsx;
}

export function listSheets(filePath: string): { sheets: SheetSummary[] } {
	assertProjectAccess(filePath);
	return { sheets: sheetSurface(filePath).sheetSummaries() };
}

/**
 * Every sheet of a workbook in tab order, with its code name: the module the
 * VBA project has for it, once Excel has given it one. Read from the OOXML
 * parts, the binary parts of an .xlsb, or the BIFF8 records of an .xls, so
 * every Excel format the tree lists answers; a file with no VBA project
 * answers too. A zip workbook also answers a stamp of its shape parts, so the
 * tree can tell that a sheet's shapes changed without reading them.
 */
export function listWorkbookSheets(filePath: string): { sheets: WorkbookSheet[]; shapePartsStamp?: string } {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		throw new Error(`${path.basename(filePath)} is a VB6 project; it has no sheets.`);
	}
	const { container } = cachedPackage(filePath);
	if (container.kind !== 'excel') {
		throw new Error(`${path.basename(filePath)} is ${container.description}; it has no sheets.`);
	}
	if (container.xlsx) {
		return { sheets: container.xlsx.sheetCatalog(), shapePartsStamp: container.xlsx.shapePartsStamp() };
	}
	if (container.cfb) {
		return { sheets: sheetsOfBiff(container.cfb) };
	}
	throw new Error(`${path.basename(filePath)} is ${container.description}; its sheets cannot be read.`);
}

export function readCells(filePath: string, sheet: string, range: string): { data: CellValue[][] } {
	assertProjectAccess(filePath);
	return { data: sheetSurface(filePath).readCells(sheet, range, true) };
}

export function readFormulas(filePath: string, sheet: string, range: string): { data: CellValue[][] } {
	assertProjectAccess(filePath);
	return { data: sheetSurface(filePath).readCells(sheet, range, false) };
}

/**
 * The drawing surfaces of a container, whichever host owns it.
 *
 * All three OOXML hosts keep shapes in the same package, so one reader
 * opens it and the host decides which module reads the parts. The package
 * is a fresh copy, never the cached instance readers share, because the
 * caller is about to change it.
 */
function shapeSurfaces(
	container: MacroContainer,
	filePath: string,
	what: string,
): { host: 'excel' | 'word' | 'powerpoint'; xlsx: XlsxWorkbook; zip: ZipArchive } {
	if (!container.xlsx || container.kind === 'access') {
		throw new Error(
			`${path.basename(filePath)} is ${container.description}; ${what} need an OOXML Excel workbook, `
			+ 'Word document or PowerPoint presentation.',
		);
	}
	if (container.kind === 'excel' && !container.xlsx.hasSheetSurface()) {
		throw new Error(
			`${path.basename(filePath)} is a binary Excel workbook (.xlsb); its worksheet data is `
			+ 'stored in a binary format XLIDE does not write. VBA editing is unaffected - save the '
			+ 'workbook as .xlsm to use the sheet and shape tools.',
		);
	}
	return { host: container.kind, xlsx: container.xlsx, zip: container.xlsx.zipArchive() };
}

/** A fresh copy of the workbook's package to change: never the cached instance readers share. */
function writableSheetSurface(filePath: string, what: string): XlsxWorkbook {
	const container = openMacroContainer(hostPlatform().readFile(filePath));
	if (container.kind !== 'excel' || !container.xlsx) {
		throw new Error(
			`${path.basename(filePath)} is ${container.description}; ${what} need an OOXML Excel workbook.`,
		);
	}
	if (!container.xlsx.hasSheetSurface()) {
		throw new Error(
			`${path.basename(filePath)} is a binary Excel workbook (.xlsb); its worksheet data is `
			+ 'stored in a binary format XLIDE does not write. VBA editing is unaffected - save the '
			+ 'workbook as .xlsm to use the sheet and cell tools.',
		);
	}
	return container.xlsx;
}

export function writeCells(
	filePath: string,
	sheet: string,
	startCell: string,
	data: CellValue[][],
): { ok: true } {
	assertProjectAccess(filePath);
	const xlsx = writableSheetSurface(filePath, 'cell writes');
	xlsx.writeCells(sheet, startCell, data);
	atomicContainerWrite(filePath, xlsx.toBytes());
	return { ok: true };
}

/** One surface of a file, and the shapes on it. */
export interface ShapeSurface {
	/** The worksheet, slide or Word story the shapes are on. */
	surface: string;
	/** Excel: the worksheet's code name, which is the name of its module in the VBA project. */
	codeName?: string;
	shapes: ShapeInfo[];
}

/**
 * The shapes on every surface of a file, or on the one named. A surface is
 * a worksheet in Excel, a slide in PowerPoint, and a story in Word - its
 * body, a header, a footer - since that is what each host puts shapes on.
 */
export function listShapes(filePath: string, surface?: string): { surfaces: ShapeSurface[] } {
	assertProjectAccess(filePath);
	const container = cachedPackage(filePath).container;
	const drawing = shapeSurfaces(container, filePath, 'listing shapes');
	if (drawing.host === 'excel') {
		const sheets = drawing.xlsx.shapes(surface);
		return {
			surfaces: sheets.map((s) => ({ surface: s.sheet, ...(s.codeName ? { codeName: s.codeName } : {}), shapes: s.shapes })),
		};
	}
	if (drawing.host === 'powerpoint') {
		const zip = drawing.zip;
		const slides = presentationSlides(zip);
		const wanted = surface === undefined ? slides : [requireSlide(slides, surface)];
		return { surfaces: wanted.map((slide) => ({ surface: slide.name, shapes: listSlideShapes(zip, slide) })) };
	}
	const zip = drawing.zip;
	const stories = documentStories(zip);
	const wanted = surface === undefined ? stories : [requireStory(stories, surface)];
	return { surfaces: wanted.map((story) => ({ surface: story.name, shapes: listStoryShapes(zip, story) })) };
}

/**
 * Add, change or remove one shape. A macro must name what Excel's Assign
 * Macro offers - a Public Sub with no required parameters, in a standard
 * module or, qualified, in a sheet's or the workbook's module - since Excel
 * finds a missing one only when someone clicks the shape.
 */
export function editShape(filePath: string, surface: string, edit: ShapeEdit): { ok: true; name: string } {
	assertProjectAccess(filePath);
	const container = openMacroContainer(hostPlatform().readFile(filePath));
	const drawing = shapeSurfaces(container, filePath, 'shape edits');
	if (drawing.host === 'word' && edit.macro !== undefined) {
		// Ahead of the macro check below, which would otherwise refuse a Word
		// macro for the wrong reason: that no such Sub exists.
		throw new Error(WORD_SHAPE_MACRO_REFUSAL);
	}
	if (!surface && drawing.host !== 'word') {
		// Only Word has one obvious surface; the others need to be told which.
		const noun = drawing.host === 'excel' ? 'worksheet' : 'slide';
		throw new Error(`Editing a shape needs the ${noun} it is on; call the list tool for the ${noun}s in this file.`);
	}
	const checked = edit.macro ? { ...edit, macro: checkedMacro(filePath, edit.macro, drawing.host) } : edit;
	if (drawing.host === 'excel') {
		const name = drawing.xlsx.editShape(surface, checked);
		atomicContainerWrite(filePath, drawing.xlsx.toBytes());
		return { ok: true, name };
	}
	if (drawing.host === 'powerpoint') {
		const name = editSlideShape(drawing.zip, requireSlide(presentationSlides(drawing.zip), surface), checked);
		atomicContainerWrite(filePath, drawing.xlsx.toBytes());
		return { ok: true, name };
	}
	const stories = documentStories(drawing.zip);
	const story = surface ? requireStory(stories, surface) : defaultStory(stories);
	const name = editStoryShape(drawing.zip, story, checked);
	atomicContainerWrite(filePath, drawing.xlsx.toBytes());
	return { ok: true, name };
}

/** What each host calls the file a shape's macro has to live in. */
const SHAPE_MACRO_HOST: Record<'excel' | 'powerpoint', { noun: string; fileNoun: string; assign: string; scope: string }> = {
	excel: {
		noun: 'Excel',
		fileNoun: 'workbook',
		assign: "Excel's Assign Macro",
		scope: "a standard module, or in a sheet's or the workbook's module",
	},
	powerpoint: {
		noun: 'PowerPoint',
		fileNoun: 'presentation',
		assign: "PowerPoint's Action Settings",
		scope: 'a standard module',
	},
};

type ParsedProcedure = Extract<ReturnType<typeof parseModule>['members'][number], { kind: 'Procedure' }>;

/**
 * Why a procedure cannot run from a shape, or undefined when it can: it has
 * to be a Sub, Public, and take no required parameter, which is what each
 * host's own dialog offers.
 */
function shapeMacroProblem(moduleName: string, member: ParsedProcedure, assign: string): string | undefined {
	if (member.procKind !== 'Sub') {
		return `${moduleName}.${member.name} is a ${member.procKind === 'Function' ? 'Function' : 'Property'}; a shape runs a Sub.`;
	}
	if (member.modifiers.some((modifier) => modifier.toLowerCase() === 'private')) {
		return `${moduleName}.${member.name} is Private; ${assign} offers only Public Subs.`;
	}
	if (member.params.some((param) => !param.optional && !param.paramArray)) {
		return `${moduleName}.${member.name} takes parameters; a click passes none.`;
	}
	return undefined;
}

/** A Sub a shape can run, and how a shape names it. */
export interface ShapeMacro {
	/** What a shape's macro is set to: Proc, or Module.Proc. */
	macro: string;
	module: string;
	proc: string;
}

/**
 * Every Sub a shape in this file can run: what the shape editor offers to
 * link, under the same rules editShape checks a macro by. A Sub in a
 * standard module is named alone unless another standard module has a
 * Public Sub of the same name; one in an Excel sheet's or the workbook's
 * module is always qualified, as Excel's Assign Macro lists it. A Word
 * shape runs no macro, so a Word file lists none.
 */
export function shapeMacros(filePath: string): { macros: ShapeMacro[] } {
	assertProjectAccess(filePath);
	const container = cachedPackage(filePath).container;
	const drawing = shapeSurfaces(container, filePath, 'shape macros');
	if (drawing.host === 'word') { return { macros: [] }; }
	const words = SHAPE_MACRO_HOST[drawing.host];
	const found: Array<{ module: string; proc: string; standard: boolean }> = [];
	for (const module of listModules(filePath)) {
		const standard = module.type === 'standard';
		if (!standard && !(drawing.host === 'excel' && module.type === 'document')) { continue; }
		const { source } = readModule(filePath, module.name, false);
		for (const member of parseModule(source).members) {
			if (member.kind !== 'Procedure' || shapeMacroProblem(module.name, member, words.assign)) { continue; }
			found.push({ module: module.name, proc: member.name, standard });
		}
	}
	const inStandard = new Map<string, number>();
	for (const f of found.filter((f) => f.standard)) {
		inStandard.set(f.proc.toLowerCase(), (inStandard.get(f.proc.toLowerCase()) ?? 0) + 1);
	}
	return {
		macros: found.map(({ module, proc, standard }) => ({
			macro: standard && inStandard.get(proc.toLowerCase()) === 1 ? proc : `${module}.${proc}`,
			module,
			proc,
		})),
	};
}

/**
 * A shape's macro, as Proc or Module.Proc, checked against the project.
 *
 * Both hosts that can run one find a missing macro only when someone clicks
 * the shape, so the check happens here instead: the Sub has to exist, be
 * Public, and take no required parameter, which is what each host's own
 * dialog offers.
 */
function checkedMacro(filePath: string, macro: string, host: 'excel' | 'word' | 'powerpoint'): string {
	if (host === 'word') {
		// Unreachable through editShape, which refuses a Word macro earlier
		// with the format explanation; kept so the type stays total.
		throw new Error('A Word shape cannot run a macro.');
	}
	const words = SHAPE_MACRO_HOST[host];
	// Excel writes this file as [0]! or by its name; both mean the same.
	const m = /^(?:\[0\]!|'([^']*)'!|([^'!\s]+)!)?(?:([\p{L}_][\p{L}\p{N}_]*)\.)?([\p{L}_][\p{L}\p{N}_]*)$/u.exec(macro.trim());
	if (!m) {
		throw new Error(`'${macro}' is not a macro ${words.noun} can run from a shape; give a Sub as Name or Module.Name.`);
	}
	const [, quotedBook, book, moduleName, procName] = m;
	const container = quotedBook ?? book;
	if (container !== undefined && container.toLowerCase() !== path.basename(filePath).toLowerCase()) {
		throw new Error(`'${macro}' runs a macro in ${container}; XLIDE links shapes only to Subs in this ${words.fileNoun}.`);
	}
	const modules = listModules(filePath).filter((module) => (moduleName
		? module.name.toLowerCase() === moduleName.toLowerCase()
		: module.type === 'standard'));
	if (moduleName && modules.length === 0) {
		throw new Error(`The project has no module named ${moduleName}.`);
	}
	const found: Array<{ module: string; proc: string }> = [];
	const problems: string[] = [];
	for (const module of modules) {
		if (module.type === 'class' || module.type === 'userform') {
			throw new Error(`${module.name} is a ${module.type === 'class' ? 'class' : 'UserForm'} module; a shape runs a Sub in ${words.scope}.`);
		}
		const { source } = readModule(filePath, module.name, false);
		for (const member of parseModule(source).members) {
			if (member.kind !== 'Procedure' || member.name.toLowerCase() !== procName.toLowerCase()) { continue; }
			const problem = shapeMacroProblem(module.name, member, words.assign);
			if (problem) {
				problems.push(problem);
			} else {
				found.push({ module: module.name, proc: member.name });
			}
		}
	}
	if (found.length > 1) {
		throw new Error(`${procName} is a Public Sub in ${found.map((f) => f.module).join(' and ')}; say which, as Module.${procName}.`);
	}
	if (found.length === 0) {
		throw new Error(problems[0] ?? `The project has no Public Sub named ${procName}${moduleName ? ` in ${moduleName}` : ' in a standard module'}.`);
	}
	return moduleName ? `${found[0].module}.${found[0].proc}` : found[0].proc;
}
