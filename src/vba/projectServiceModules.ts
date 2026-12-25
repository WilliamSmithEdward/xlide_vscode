// Module CRUD, references, procedures, protection info, project validation,
// and host-specific control/design enrichment for the native VBA project service.

import { assertVbaProjectAccess, VbaProjectLockedError } from './projectProtection';
import { errorMessage } from '../util/errors';
import { hostPlatform } from './hostPlatform';
import { Cfb } from './cfb';
import { NoVbaProjectError, openMacroContainer, type AccessContainerDesign, type MacroContainer } from './macroContainer';
import { sheetsOfBiff, xlsbSheetControls, type WorkbookSheet } from './workbookSheets';
import { AccessVbaWriter } from './access/accessVbaWriter';
import { ACCESS_DESIGN_CLASSES } from './access/accessDesign';
import { detectSignature, synthesizeClassHeader, synthesizeStandardHeader, VbaProject } from './vbaProject';
import { XlsxWorkbook, type NamedRange, type SheetSummary } from './xlsx';
import { slideControlNames, slideModuleParts, slidePartsById } from './pptShapes';
import {
	HOST_LIBRARIES,
	buildRegisteredReference,
	hasMsFormsReference,
	MSFORMS_REFERENCE_NAME,
	readProjectReferences,
	removeReferenceRecords,
	type VbaProjectReference,
} from './vbaProjectReferences';
import {
	joinVbaSource,
	listModuleMembers,
	listProcedures,
	mergeEditableModuleHeaderAttributes,
	sanitizeBinaryClassHeader,
	splitVbaSource,
	type ProcedureEntry,
} from './moduleSource';
import { readAttributeAnnotations } from '../analyzer/annotations/attributeAnnotations';
import { applyAttributeAnnotations } from '../analyzer/annotations/attributeRewriter';
import { hostTokenForFileName } from '../analyzer/host/hostRegistry';
import { referencedProjectSurface, type ReferencedProjectSurface } from '../analyzer/symbols/referencedProjects';
import type { ModuleSymbolKind } from '../analyzer/symbols/symbolModel';
import { referencedProjectFile } from './referencedProjectPath';
import {
	isVb6ProjectPath,
	listVb6Modules,
	listVb6Procedures,
	readVb6Module,
	readVb6Modules,
	validateVb6Project,
	writeVb6Module,
} from './vb6/vb6Project';
import {
	assertFoldedNameDistinct,
	assertProjectAccess,
	assertValidModuleName,
	atomicContainerWrite,
	classifyModuleType,
	containerOf,
	designerPath,
	moduleEntry,
	openContainerForWrite,
	openContainerIfAnyVba,
	requireVbaProject,
	saveContainer,
	vb6ModuleEntry,
	type ModuleEntry,
	type ModuleType,
	type OpenContainer,
	type ProtectionInfo,
	type WriteResult,
} from './projectServiceContainer';
import {
	accessDesignFor,
	accessDesignRename,
} from './projectServiceAccessForms';
import {
	moduleEntryWithDesigner,
	renameDesignerStorage,
} from './projectServiceForms';

export function listModules(filePath: string): ModuleEntry[] {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		return listVb6Modules(filePath).map(vb6ModuleEntry);
	}
	// A file with no VBA in it lists no modules, which is the truth about it;
	// it is not a file that failed to load. See openContainerIfAnyVba.
	const open = openContainerIfAnyVba(filePath);
	if (!open) {
		return [];
	}
	const { container, cfb, project } = open;
	const entries = project.modules.map((module) => moduleEntryWithDesigner(cfb, project, module));
	return withSlideControls(container, withDocumentControls(container, project, withSheetControls(container, withHostDesigns(container, entries, project.codePage))));
}

/**
 * The type libraries a project references, as `Tools > References` lists
 * them. A project that references another application's library can name its
 * types, so this is what says whether `Excel.Application` means anything in a
 * Word document.
 *
 * A VB6 project keeps its references in the .vbp manifest rather than a dir
 * stream, and none is read here yet, so it answers with an empty list rather
 * than a wrong one.
 */
export function listReferences(filePath: string): VbaProjectReference[] {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		return [];
	}
	const open = openContainerIfAnyVba(filePath);
	return open ? readProjectReferences(open.project.dirStream) : [];
}

/**
 * Give a project a reference to another Office application's type library,
 * so its VBA can name that application's types early-bound.
 *
 * Late binding needs no reference at all - `CreateObject("Excel.Application")`
 * into an `Object` works from any project - so this is for code that names
 * the library, which is what the VBE's Tools > References dialog is for.
 * Adding one the project already has is a no-op rather than a duplicate.
 */
export function addReference(filePath: string, library: string): { ok: true; added: boolean; name: string } {
	assertProjectAccess(filePath);
	const known = HOST_LIBRARIES[library.toLowerCase()];
	if (!known) {
		throw new Error(
			`'${library}' is not a library XLIDE can add; it knows ${Object.values(HOST_LIBRARIES).map((one) => one.name).join(', ')}.`,
		);
	}
	if (isVb6ProjectPath(filePath)) {
		throw new Error('A VB6 project keeps its references in the .vbp manifest, which XLIDE does not write.');
	}
	// A container's own host library is implicit: neither Excel nor Word
	// declares it in the project's records, and Tools > References shows it
	// checked and greyed. Writing one would be a second, redundant copy.
	if (hostTokenForFileName(filePath) === library.toLowerCase()) {
		throw new Error(`A ${known.name} file already has the ${known.name} object library; it is implicit in the project.`);
	}
	const wb = openContainerForWrite(filePath);
	const guid = known.guid.toLowerCase();
	if (readProjectReferences(wb.project.dirStream).some((one) => one.libid.toLowerCase().includes(guid))) {
		return { ok: true, added: false, name: known.name };
	}
	wb.project.addReferenceRecords(buildRegisteredReference(known));
	saveContainer(filePath, wb);
	return { ok: true, added: true, name: known.name };
}

/**
 * Take a reference away again, as unchecking it in `Tools > References` does.
 *
 * The library is named as the project knows it (`Excel`, `Office`, `stdole`)
 * or as a host token (`excel`), which are the same word for the four Office
 * applications. Removing one the project does not have is a no-op rather than
 * an error, the way adding one it already has is.
 *
 * Code that still names the library stops compiling, which is the VBE's
 * behaviour too and what `missing-library-reference` then reports. The one
 * refusal is Microsoft Forms while the project still has a UserForm: that
 * reference is what makes a form instantiable, and without it nothing in the
 * project compiles - so XLIDE, which adds it with the first form, will not
 * take it away underneath one.
 *
 * Measured against both hosts over COM: a workbook XLIDE added a reference to
 * and then removed opens in Excel with its four modules and its original
 * reference list, and a document XLIDE cut Excel out of opens in Word with
 * Normal - a project-kind reference sitting right beside the one that went -
 * and every other reference intact. Both hosts also list `VBA` and their own
 * application library, neither of which is in the dir stream: those are
 * implicit, which is why {@link addReference} refuses to write one.
 */
export function removeReference(filePath: string, library: string): { ok: true; removed: boolean; name: string } {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		throw new Error('A VB6 project keeps its references in the .vbp manifest, which XLIDE does not write.');
	}
	const wb = openContainerForWrite(filePath);
	const wanted = library.trim().toLowerCase();
	const guid = HOST_LIBRARIES[wanted]?.guid.toLowerCase();
	const matches = (reference: VbaProjectReference): boolean =>
		reference.name.toLowerCase() === wanted
		|| (guid !== undefined && reference.libid.toLowerCase().includes(guid));
	const present = readProjectReferences(wb.project.dirStream).filter(matches);
	if (present.length === 0) {
		return { ok: true, removed: false, name: HOST_LIBRARIES[wanted]?.name ?? library };
	}
	if (present.some((reference) => reference.name.toLowerCase() === MSFORMS_REFERENCE_NAME.toLowerCase())) {
		const forms = wb.project.modules
			.filter((module) => moduleEntry(module).type === 'userform')
			.map((module) => module.name);
		if (forms.length > 0) {
			throw new Error(
				`${forms.length === 1 ? `Form ${forms[0]} needs` : `Forms ${forms.join(', ')} need`} `
				+ 'the Microsoft Forms library. Removing the reference would leave a form the host '
				+ 'cannot instantiate, and nothing in the project would compile.',
			);
		}
	}
	wb.project.replaceReferenceSection(removeReferenceRecords(wb.project.dirStream, matches));
	saveContainer(filePath, wb);
	return { ok: true, removed: true, name: present[0].name };
}

export function readModules(filePath: string, full = false): ModuleEntry[] {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		return readVb6Modules(filePath, full).map(vb6ModuleEntry);
	}
	const open = openContainerIfAnyVba(filePath);
	if (!open) {
		return [];
	}
	const entries = readModulesFromContainer(open, full);
	const referenced = readReferencedProjects(filePath, entries[0]?.projectReferences ?? []);
	if (referenced.length > 0 && entries.length > 0) {
		entries[0].referencedProjects = referenced;
	}
	return entries;
}

/**
 * What each project the file references offers it (issue #1503), for the
 * references whose file XLIDE may read: a local macro-enabled Office file,
 * never a network path (see referencedProjectPath.ts). One that cannot be
 * read, locked or missing say, is left out, and stays judged as unread. A
 * referenced project's own references are not followed: their names are not
 * the referring project's.
 */
function readReferencedProjects(filePath: string, references: readonly VbaProjectReference[]): ReferencedProjectSurface[] {
	const out: ReferencedProjectSurface[] = [];
	for (const reference of references) {
		if (reference.kind !== 'project') {
			continue;
		}
		const file = referencedProjectFile(reference.libid, reference.relativeLibid, filePath);
		if (!file) {
			continue;
		}
		try {
			const open = openContainerIfAnyVba(file);
			if (!open) {
				continue;
			}
			assertVbaProjectAccess(file, open.project.protection, false);
			const modules = readModulesFromContainer(open, true).map((entry) => ({
				name: entry.name,
				kind: moduleKindOfType(entry.type),
				source: entry.source ?? '',
			}));
			out.push(referencedProjectSurface(reference.name, modules));
		} catch {
			// Unreadable or locked: the reference stays one XLIDE did not read.
		}
	}
	return out;
}

/** The analyzer's kind for an engine module type. */
function moduleKindOfType(type: ModuleType): ModuleSymbolKind {
	return type === 'standard' || type === 'class' || type === 'document' ? type : 'userform';
}

/**
 * The modules of a macro container given its bytes rather than its path: a
 * workbook as git committed it, say. Same entries as {@link readModules}
 * gives for the file on disk, so the two can be compared module by module.
 */
export function readModulesFromBuffer(data: Buffer, full = false, projectPath?: string): ModuleEntry[] {
	const container = openMacroContainer(data);
	let cfb: Cfb;
	try {
		cfb = container.vbaCfb();
	} catch (err) {
		if (err instanceof NoVbaProjectError) {
			return [];
		}
		throw err;
	}
	const project = VbaProject.parse(cfb);
	assertVbaProjectAccess(projectPath, project.protection, false);
	return readModulesFromContainer({ container, cfb, project }, full);
}

function readModulesFromContainer({ container, cfb, project }: OpenContainer, full: boolean): ModuleEntry[] {
	const out: ModuleEntry[] = [];
	const constants = project.conditionalConstantsRaw || undefined;
	// Read once and shared by every entry, the way the constants are.
	const references = readProjectReferences(project.dirStream);
	for (const module of project.modules) {
		try {
			const entry = moduleEntryWithDesigner(cfb, project, module);
			entry.source = full ? module.source : splitVbaSource(module.source).body;
			entry.projectConditionalConstants = constants;
			if (references.length > 0) { entry.projectReferences = references; }
			if (project.name) { entry.projectName = project.name; }
			out.push(entry);
		} catch {
			// Keep project-wide reads best-effort at the module boundary.
			continue;
		}
	}
	const sheets = workbookSheetsOf(container);
	if (sheets && out.length > 0) {
		out[0].projectSheets = sheets;
	}
	return withSlideControls(container, withDocumentControls(container, project, withSheetControls(container, withHostDesigns(container, out, project.codePage, constants))));
}

/**
 * A worksheet's module, with what the workbook says about it and its text
 * never does: it is a Worksheet, and each ActiveX control on the sheet is a
 * member of it (issue #225). Read from the sheet parts of an OOXML package:
 * the XML parts of an .xlsm, or the binary parts of an .xlsb (issue #1555),
 * which keep the controls when a save with ActiveX disabled drops them from
 * the module's header. A chart sheet, a legacy .xls and a sheet with no code
 * name are left as they were.
 */
function withSheetControls(container: MacroContainer, entries: ModuleEntry[]): ModuleEntry[] {
	const byCodeName = container.kind === 'excel' && container.xlsx ? sheetControlsOf(container.xlsx) : undefined;
	if (!byCodeName) {
		return entries;
	}
	return entries.map((entry) => {
		const controls = entry.type === 'document' ? byCodeName.get(entry.name.toLowerCase()) : undefined;
		if (!controls || entry.designerClass !== undefined || entry.implicitMembers !== undefined) {
			return entry;
		}
		return {
			...entry,
			designerClass: 'Excel.Worksheet',
			// Typed Object: a control on a sheet answers to its OLEObject's
			// members as well as its own, which no list here holds.
			implicitMembers: controls.map((name) => ({ name, type: 'Object' })),
		};
	});
}

/** The ActiveX controls on each worksheet, by code name; undefined when the package cannot say. */
function sheetControlsOf(xlsx: XlsxWorkbook): Map<string, string[]> | undefined {
	try {
		if (!xlsx.hasSheetSurface()) {
			return xlsx.zipArchive().has('xl/workbook.bin') ? xlsbSheetControls(xlsx.zipArchive()) : undefined;
		}
		return new Map(xlsx.shapes().flatMap((sheet) => (sheet.codeName
			? [[sheet.codeName.toLowerCase(), sheet.shapes.filter((shape) => shape.kind === 'activeX' && shape.name !== '').map((shape) => shape.name)] as const]
			: [])));
	} catch {
		return undefined;
	}
}

/** The host class a document module with controls is, for the hosts whose controls the module lists. */
const CONTROL_HOST_CLASSES: Partial<Record<MacroContainer['kind'], string>> = {
	word: 'Word.Document',
	powerpoint: 'PowerPoint.Slide',
	excel: 'Excel.Worksheet',
};

/**
 * A Word document's module, a PowerPoint slide's, or an Excel sheet's that
 * the sheet's XML part did not describe, with the ActiveX controls on it
 * as its members, typed Object (issue #1481, measured in Word,
 * Excel and PowerPoint 16.0 with ActiveX enabled): `CommandButton1`,
 * `Me.CommandButton1` and, from another module, `ThisDocument.CommandButton1`
 * or `Slide1.CommandButton1` compile, wherever on the page or in a header the
 * control sits. `TextBox1.Nope` compiles too, since a control's members are
 * bound when the code runs.
 *
 * Each host lists the module's controls in its attribute header, one
 * `Attribute VB_Control = "CommandButton1, 1, 0, MSForms, CommandButton"`
 * each, in the order it gave them IDs, so a legacy .doc or .ppt has them
 * too. A module with none is left as it was. An Excel sheet's controls come
 * from the sheet's XML part where there is one (withSheetControls, an
 * .xlsm, .xlam or .xltm). An .xls, .xla, .xlt or .xlsb sheet takes them
 * from its header here, as Excel writes them there too (issue #1555,
 * measured in Excel 16.0 builds 12527 and 20527 with ActiveX enabled).
 */
function withDocumentControls(container: MacroContainer, project: VbaProject, entries: ModuleEntry[]): ModuleEntry[] {
	const hostClass = CONTROL_HOST_CLASSES[container.kind];
	if (!hostClass) {
		return entries;
	}
	const modules = new Map(project.modules.map((module) => [module.name.toLowerCase(), module]));
	return entries.map((entry) => {
		if (entry.type !== 'document' || entry.designerClass !== undefined || entry.implicitMembers !== undefined) {
			return entry;
		}
		// ThisWorkbook and a chart sheet are no Worksheet, and Excel wrote
		// no VB_Control line for either in any file measured.
		if (container.kind === 'excel' && entry.documentType !== 'worksheet') {
			return entry;
		}
		const module = modules.get(entry.name.toLowerCase());
		const names = module ? moduleControlNames(module.sourceHeader) : [];
		return names.length === 0
			? entry
			: { ...entry, designerClass: hostClass, implicitMembers: names.map((name) => ({ name, type: 'Object' })) };
	});
}

/** The controls a module's `Attribute VB_Control` lines name, in order. */
function moduleControlNames(header: string): string[] {
	const names: string[] = [];
	for (const match of header.matchAll(/^[ \t]*Attribute[ \t]+VB_Control[ \t]*=[ \t]*"([^",\r\n]+)/gim)) {
		const name = match[1].trim();
		if (name && !names.some((known) => known.toLowerCase() === name.toLowerCase())) {
			names.push(name);
		}
	}
	return names;
}

/**
 * A PowerPoint slide's module whose header lists no control, with the
 * controls on its slide (issue #1555, measured in PowerPoint 16.0 builds
 * 12527 and 20527). Saving a .pptm, .potm or .ppsm after a VBA edit while
 * ActiveX is disabled drops the module's `Attribute VB_Control` lines, but
 * the controls stay on the slides and compile again where ActiveX is
 * enabled.
 *
 * XLIDE reads nothing in the file that ties a module to its slide.
 * PowerPoint names it after the slide's ID, `Slide` + (ID - 255), wherever
 * the slide has moved since, and the VBE lists it under that name once
 * PowerPoint opens the file, whatever name the file stores. A module
 * renamed in the VBE would break that, so unless every slide module is
 * named so, they are all left as they were. Only the slides of modules
 * with no controls yet are read.
 */
function withSlideControls(container: MacroContainer, entries: ModuleEntry[]): ModuleEntry[] {
	const bare = (entry: ModuleEntry) => entry.type === 'document' && entry.designerClass === undefined && entry.implicitMembers === undefined;
	const zip = container.kind === 'powerpoint' && entries.some(bare) ? container.xlsx?.zipArchive() : undefined;
	const slides = zip ? slidePartsById(zip) : undefined;
	const parts = slides && slideModuleParts(entries.filter((entry) => entry.type === 'document').map((entry) => entry.name), slides);
	if (!zip || !parts) {
		return entries;
	}
	return entries.map((entry) => {
		const names = bare(entry) ? slideControlNames(zip, parts.get(entry.name.toLowerCase())!) : undefined;
		return !names || names.length === 0
			? entry
			: { ...entry, designerClass: 'PowerPoint.Slide', implicitMembers: names.map((name) => ({ name, type: 'Object' })) };
	});
}

/** A workbook's sheets, or undefined for any other file or one whose sheets cannot be read. */
function workbookSheetsOf(container: MacroContainer): WorkbookSheet[] | undefined {
	if (container.kind !== 'excel') {
		return undefined;
	}
	try {
		return container.xlsx ? container.xlsx.sheetCatalog() : container.cfb ? sheetsOfBiff(container.cfb) : undefined;
	} catch {
		return undefined;
	}
}

/**
 * The host's own forms and reports, folded into a module listing.
 *
 * Only Access has any. Its designs are objects in the database and the module
 * behind one is optional, so a design with code is the module Access names for
 * it - retyped, so the tree shows it as the form it is - and a design without
 * code is an entry of its own with no source behind it. Every other host keeps
 * its forms in the project, where they are already modules.
 */
function withHostDesigns(
	container: MacroContainer,
	entries: ModuleEntry[],
	projectCodePage: number,
	constants?: string,
): ModuleEntry[] {
	const designs = container.designs?.() ?? [];
	if (designs.length === 0) {
		return entries;
	}
	const byModule = new Map(designs.map((design) => [design.moduleName.toLowerCase(), design]));
	const out = entries.map((entry) => {
		const design = byModule.get(entry.name.toLowerCase());
		return design
			? { ...entry, type: designModuleType(design.kind), ...designFacts(design, projectCodePage) }
			: entry;
	});
	const covered = new Set(out.map((entry) => entry.name.toLowerCase()));
	for (const design of designs) {
		if (covered.has(design.moduleName.toLowerCase())) {
			continue;
		}
		// A design Access has never opened the code window for has no module
		// at all. It is still a design, and the designer is what reaches it.
		const entry: ModuleEntry = {
			name: design.moduleName,
			type: designModuleType(design.kind),
			...designFacts(design, projectCodePage),
		};
		if (constants) { entry.projectConditionalConstants = constants; }
		out.push(entry);
	}
	return out;
}

/**
 * What the design says about the module behind it that the module's text
 * never does: the class it is, which is what `Me` means there, and the
 * sections and controls that are members of that class.
 */
function designFacts(
	design: AccessContainerDesign,
	projectCodePage: number,
): Pick<ModuleEntry, 'designerClass' | 'implicitMembers'> {
	const members = design.members(projectCodePage);
	return {
		designerClass: ACCESS_DESIGN_CLASSES[design.kind],
		...(members ? { implicitMembers: members } : {}),
	};
}

function designModuleType(kind: 'form' | 'report'): ModuleType {
	return kind === 'form' ? 'accessform' : 'accessreport';
}

export function readModule(filePath: string, moduleName: string, full = false): { source: string } {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		return { source: readVb6Module(filePath, moduleName, full).source ?? '' };
	}
	const { project } = requireVbaProject(filePath);
	const module = project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	return { source: full ? module.source : splitVbaSource(module.source).body };
}

/**
 * A module's procedures, and with `members` its Enums and Types as well, in
 * the order they appear (issue #1341: the explorer lists all of them).
 */
export function listSubs(filePath: string, moduleName: string, members = false): ProcedureEntry[] {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		return listVb6Procedures(filePath, moduleName, members);
	}
	const { source } = readModule(filePath, moduleName, true);
	const { body } = splitVbaSource(source);
	return members ? listModuleMembers(body) : listProcedures(body);
}

export function getProtectionInfo(filePath: string): ProtectionInfo {
	if (isVb6ProjectPath(filePath)) {
		// Files on disk: nothing to lock and nothing to sign.
		return { isPasswordProtected: false, isSigned: false };
	}
	const open = openContainerIfAnyVba(filePath, true);
	// No project is nothing to lock and nothing to sign either.
	if (!open) {
		return { isPasswordProtected: false, isSigned: false };
	}
	let isAccessLocked = false;
	try { assertVbaProjectAccess(filePath, open.project.protection); }
	catch (err) { if (err instanceof VbaProjectLockedError) { isAccessLocked = true; } else { throw err; } }
	return { isPasswordProtected: open.project.protection.requiresPassword, isSigned: detectSignature(open.cfb).present, isAccessLocked };
}

export function getModulesAndProtectionInfo(filePath: string): ProtectionInfo & { modules: ModuleEntry[] } {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		return { modules: listModules(filePath), isPasswordProtected: false, isSigned: false };
	}
	const open = openContainerIfAnyVba(filePath);
	if (!open) {
		return { modules: [], isPasswordProtected: false, isSigned: false };
	}
	return {
		modules: open.project.modules.map(moduleEntry),
		isPasswordProtected: open.project.hasPassword,
		isSigned: detectSignature(open.cfb).present,
	};
}

export function getProjectInfo(filePath: string): {
	sheets: SheetSummary[];
	namedRanges: NamedRange[];
	modules: ModuleEntry[];
	isPasswordProtected: boolean;
	isSigned: boolean;
} {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		return { sheets: [], namedRanges: [], modules: listModules(filePath), isPasswordProtected: false, isSigned: false };
	}
	// The sheet surface of a workbook with no VBA in it reads perfectly well,
	// so it is answered whether or not there is a project behind it.
	const container = containerOf(filePath);
	const open = openContainerIfAnyVba(filePath);
	// Only the OOXML Excel container has a READABLE sheet surface (.xlsb
	// keeps a binary project part); for every other shape the modules and
	// protection facts still answer.
	const xlsx = container.kind === 'excel' && container.xlsx?.hasSheetSurface()
		? container.xlsx
		: undefined;
	return {
		sheets: xlsx ? xlsx.sheetSummaries() : [],
		namedRanges: xlsx ? xlsx.definedNames() : [],
		modules: open ? open.project.modules.map(moduleEntry) : [],
		isPasswordProtected: open?.project.hasPassword ?? false,
		isSigned: open ? detectSignature(open.cfb).present : false,
	};
}

/**
 * Structural checks over the VBA project - the native equivalent of the
 * previous backend's validate(): every dir-declared module must resolve to a
 * readable stream, names must be unique, and the PROJECT stream must agree.
 */
export function validateProject(filePath: string): { issues: string[] } {
	if (isVb6ProjectPath(filePath)) {
		return validateVb6Project(filePath);
	}
	const issues: string[] = [];
	let wb: OpenContainer | undefined;
	try {
		wb = openContainerIfAnyVba(filePath);
	} catch (err) {
		if (err instanceof VbaProjectLockedError) { throw err; }
		return { issues: [`VBA project could not be parsed: ${errorMessage(err)}`] };
	}
	// Nothing to check and nothing wrong: a file with no VBA in it has no
	// structural problems, and reporting one would read as damage.
	if (!wb) {
		return { issues: [] };
	}
	const seen = new Set<string>();
	for (const module of wb.project.modules) {
		const key = module.name.toLowerCase();
		if (seen.has(key)) {
			issues.push(`Duplicate module name: ${module.name}`);
		}
		seen.add(key);
		if (!module.name) {
			issues.push('Module with an empty name in the dir stream.');
		}
		const streamName = module.streamName || module.name;
		// Root-level fallback mirrors VbaProject.parse: legacy containers and
		// the Access synthetic CFB keep module streams outside a VBA storage.
		if (!wb.cfb.hasStreamInStorage('VBA', streamName) && !wb.cfb.hasStream(streamName)) {
			issues.push(`Module ${module.name} references missing stream '${streamName}'.`);
		}
		if (module.sourceHeader === '' && module.prefixBytes.length === 0) {
			issues.push(`Module ${module.name} has no readable source stream.`);
		}
	}
	// A form needs the Microsoft Forms library declared, or its host cannot
	// instantiate it and the project will not compile - a failure every reader
	// here is blind to, because the modules and the designer storage are all
	// perfectly readable without it. True of every host that has UserForms,
	// not Excel alone.
	const forms = wb.project.modules
		.filter((module) => moduleEntry(module).type === 'userform')
		.map((module) => module.name);
	if (forms.length > 0 && !hasMsFormsReference(wb.project.dirStream)) {
		const named = forms.length === 1 ? `Form ${forms[0]}` : `Forms ${forms.join(', ')}`;
		issues.push(
			`${named} need the Microsoft Forms library, which this project does not reference. `
			+ 'The host application cannot instantiate the form or compile the project until it is '
			+ 'added (Tools > References > Microsoft Forms 2.0 Object Library).',
		);
	}
	return { issues };
}

export function writeModule(
	filePath: string,
	moduleName: string,
	source: string,
	kind: 'standard' | 'class' = 'standard',
	replaceKindMismatch = false,
): WriteResult {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		writeVb6Module(filePath, moduleName, source);
		return { ok: true, signatureDropped: false };
	}
	// Callers may pass a bare body or a full export; strip structural headers
	// so the project's own identity/host header persists, while carrying over
	// explicit user-editable module attributes (such as VB_PredeclaredId,
	// VB_Exposed, VB_Description) on normal standard/class modules.
	const { header: incomingHeader, body } = splitVbaSource(source);
	const wb = openContainerForWrite(filePath);
	const signatureDropped = detectSignature(wb.cfb).present;
	const existing = wb.project.getModule(moduleName);
	let attributeChanges: string[];
	if (existing) {
		const existingType: ModuleType = existing.kind === 'standard'
			? 'standard'
			: (() => {
				const classified = classifyModuleType(existing.name, existing.sourceHeader);
				return classified === 'standard' ? 'class' : classified;
			})();
		const shouldReplaceKind = replaceKindMismatch
			&& ((existingType === 'standard' && kind === 'class')
				|| (existingType === 'class' && kind === 'standard'));
		if (shouldReplaceKind) {
			const baseHeader = kind === 'class'
				? synthesizeClassHeader(existing.name)
				: synthesizeStandardHeader(existing.name);
			const header = mergeEditableModuleHeaderAttributes(baseHeader, incomingHeader, kind);
			const written = withAnnotatedAttributes(joinVbaSource(header, body));
			attributeChanges = written.changes;
			wb.project.deleteModule(existing.name);
			wb.project.addModule(existing.name, written.text, kind === 'class' ? 'other' : 'standard');
		} else {
			const { header: existingHeader } = splitVbaSource(existing.source);
			const baseHeader = existingType === 'class'
				? sanitizeBinaryClassHeader(existingHeader, existing.name)
				: existingHeader;
			const header = (existingType === 'class' || existingType === 'standard')
				? mergeEditableModuleHeaderAttributes(baseHeader, incomingHeader, existingType)
				: baseHeader;
			const written = withAnnotatedAttributes(joinVbaSource(header, body));
			attributeChanges = written.changes;
			wb.project.setModuleSource(existing.name, written.text);
		}
	} else {
		assertValidModuleName(wb.container, moduleName);
		assertFoldedNameDistinct(wb.project.modules, wb.project.codePage, moduleName);
		const baseHeader = kind === 'class'
			? synthesizeClassHeader(moduleName)
			: synthesizeStandardHeader(moduleName);
		const header = mergeEditableModuleHeaderAttributes(baseHeader, incomingHeader, kind);
		const written = withAnnotatedAttributes(joinVbaSource(header, body));
		attributeChanges = written.changes;
		wb.project.addModule(moduleName, written.text, kind === 'class' ? 'other' : 'standard');
	}
	saveContainer(filePath, wb);
	return { ok: true, signatureDropped, ...(attributeChanges.length > 0 ? { attributeChanges } : {}) };
}

/**
 * The hidden attributes an annotation in the code names, written into the
 * module on its way to the container.
 *
 * A VBA module carries attributes the code pane never shows and the editor
 * gives no way to set - `VB_PredeclaredId`, `VB_Description`, `VB_UserMemId`.
 * A comment naming one, `'@PredeclaredId` or `'@Description("...")`, is
 * reviewable in the code; this is where it becomes the attribute. Inert unless
 * the developer writes an annotation: no annotation, no change, byte for byte.
 */
function withAnnotatedAttributes(source: string): { text: string; changes: string[] } {
	const annotations = readAttributeAnnotations(source);
	if (annotations.annotations.length === 0) {
		return { text: source, changes: [] };
	}
	const applied = applyAttributeAnnotations(source, annotations);
	return {
		text: applied.text,
		changes: applied.changes.map((change) => (change.from === undefined
			? `${change.target}: ${change.attribute} = ${change.to}`
			: `${change.target}: ${change.attribute} ${change.from} -> ${change.to}`)),
	};
}

/**
 * Renames a module. The result names the module it became: an Access form or
 * report's module takes its `Form_` or `Report_` prefix whether the new name
 * carries it or not, so `Customers` makes `Form_Customers`.
 */
export function renameModule(
	filePath: string,
	moduleName: string,
	newName: string,
): WriteResult & { moduleName: string } {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		throw new Error(`Renaming a module of a VB6 project is not supported yet; rename ${moduleName} in the .vbp and its file.`);
	}
	// An Access form or report is an object in the database, not a module in
	// the project: renaming it moves its catalog row, its container's listing
	// and the module behind it together.
	const design = accessDesignFor(filePath, moduleName);
	if (design) {
		const renamed = accessDesignRename(design.entry.kind, newName);
		const writer = new AccessVbaWriter(hostPlatform().readFile(filePath));
		writer.renameDesign(design.entry.name, renamed.design, design.entry.kind);
		atomicContainerWrite(filePath, writer.toBuffer());
		return { ok: true, signatureDropped: false, moduleName: renamed.module };
	}
	const wb = openContainerForWrite(filePath);
	const signatureDropped = detectSignature(wb.cfb).present;
	assertNotDocumentModule(wb.project, moduleName,
		'its name is also the code name its document keeps, which XLIDE does not change, '
		+ 'so the code would come loose from its document. Rename it in the VBE, in the Properties window');
	assertValidModuleName(wb.container, newName);
	assertFoldedNameDistinct(wb.project.modules, wb.project.codePage, newName, moduleName);
	const oldName = wb.project.getModule(moduleName)?.name;
	const designer = oldName === undefined ? undefined : designerPath(wb.cfb, oldName);
	wb.project.renameModule(moduleName, newName);
	if (designer && wb.cfb.hasStoragePath(designer)) {
		renameDesignerStorage(wb.cfb, designer, newName, wb.project.codePage);
	}
	saveContainer(filePath, wb);
	return { ok: true, signatureDropped, moduleName: newName };
}

/**
 * A document module - a sheet's, a workbook's, a document's code - is not
 * the project's to rename or delete. Its name is the code name the document
 * itself stores, and measured in Excel (2026-09-19): renamed here, the code
 * stayed in a module no sheet owned while the sheet got an empty one; deleted,
 * the sheet got an empty one back. The VBE refuses both as well.
 */
function assertNotDocumentModule(project: VbaProject, moduleName: string, reason: string): void {
	const module = project.getModule(moduleName);
	if (module && moduleEntry(module).type === 'document') {
		throw new Error(`${module.name} is a document module: ${reason}.`);
	}
}

export function deleteModule(filePath: string, moduleName: string): WriteResult {
	assertProjectAccess(filePath);
	if (isVb6ProjectPath(filePath)) {
		throw new Error(`Deleting a module of a VB6 project is not supported yet; remove ${moduleName} from the .vbp and delete its file.`);
	}
	const design = accessDesignFor(filePath, moduleName);
	if (design) {
		const writer = new AccessVbaWriter(hostPlatform().readFile(filePath));
		writer.deleteDesign(design.entry.name, design.entry.kind);
		atomicContainerWrite(filePath, writer.toBuffer());
		return { ok: true, signatureDropped: false };
	}
	const wb = openContainerForWrite(filePath);
	const signatureDropped = detectSignature(wb.cfb).present;
	assertNotDocumentModule(wb.project, moduleName,
		'it belongs to its document, which Office gives an empty one again. To remove its code, '
		+ 'write the module without it');
	const name = wb.project.getModule(moduleName)?.name;
	const designer = name === undefined ? undefined : designerPath(wb.cfb, name);
	wb.project.deleteModule(moduleName);
	// A form's designer storage goes with it, as the VBE removes it; left
	// behind, it stopped a new form taking the name.
	if (designer && wb.cfb.hasStoragePath(designer)) {
		wb.cfb.removeStorageAtPath(designer);
	}
	saveContainer(filePath, wb);
	return { ok: true, signatureDropped };
}
