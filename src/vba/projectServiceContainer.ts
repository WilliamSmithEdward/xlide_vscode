// Shared container lifecycle, parse cache, module classification, and access
// protection helpers for the native VBA project service.

import { assertVbaProjectAccess, authorizeVbaProject, shareVbaProjectAuthorization, VbaProjectLockedError } from './projectProtection';
import { hostPlatform } from './hostPlatform';
import * as path from 'path';
import { evictOldest } from '../util/boundedMap';
import { projectIdentityKey } from '../projectIdentity';
import { Cfb } from './cfb';
import { decodeCodePage, encodeCodePage } from './codePages';
import { NoVbaProjectError, openMacroContainer, type MacroContainer } from './macroContainer';
import { type WorkbookSheet } from './workbookSheets';
import { VbaProject, type VbaModule } from './vbaProject';
import { atomicWrite } from './atomicWrite';
import { addVbaProjectToPackage } from './addVbaProject';
import { type VbaProjectReference } from './vbaProjectReferences';
import { attributeValue, splitVbaSource } from './moduleSource';
import { readFolderAnnotation } from './folderAnnotation';
import { validateVbaModuleName } from '../vbaSourceScan';
import { type ReferencedProjectSurface } from '../analyzer/symbols/referencedProjects';
import { isVb6ProjectPath, type Vb6ModuleEntry } from './vb6/vb6Project';

/**
 * A module's kind. The last three exist only in a VB6 project, whose manifest
 * names UserControls, PropertyPages and Designers beside its forms: they are
 * listed so the project reads whole, and their designers stay opaque.
 */
export type ModuleType = 'standard' | 'class' | 'document' | 'userform'
	// An Access form or report: the design, with the module behind it when it
	// has one. Access names that module `Form_<design>` / `Report_<design>`,
	// which is what the VBE lists, so the design and its code are one entry.
	| 'accessform' | 'accessreport'
	| 'usercontrol' | 'propertypage' | 'designer';
export type DocumentType = 'workbook' | 'worksheet' | 'chart' | 'document';

export interface ModuleEntry {
	name: string;
	type: ModuleType;
	documentType?: DocumentType;
	source?: string;
	/**
	 * Document modules only: whether the module body holds anything beyond
	 * its attribute header and blank lines. Every sheet of a workbook has a
	 * module once the VBA project exists, most of them empty, and the tree
	 * files an empty one with the sheets that have no module at all.
	 */
	hasCode?: boolean;
	/**
	 * A form's designer-declared controls, read natively from the designer
	 * storage inside vbaProject.bin, or an Access design's named sections and
	 * controls. Present only where the designer parsed cleanly; absent means
	 * "not known", never "none". `eventClass` is the class a member's events
	 * come from where that is not its `type` (an Access report's sections).
	 */
	implicitMembers?: { name: string; type: string; array?: boolean; eventClass?: string; pages?: readonly string[]; listStartsEmpty?: boolean }[];
	/**
	 * The class a designer makes the module, where that is not an
	 * MSForms.UserForm: a VB6 designer's own (`VB.Form`, `VB.MDIForm`,
	 * `VB.UserControl`) or an Access design's (`Access.Form`,
	 * `Access.Report`). It decides what `Me` is. A UserForm carries none.
	 */
	designerClass?: string;
	/**
	 * The PROJECT's conditional compilation arguments (the VBE project
	 * property), repeated on every entry of one read so a caller that only sees
	 * the module list still gets them. Absent when the project declares none.
	 */
	projectConditionalConstants?: string;
	/**
	 * The type libraries the PROJECT references, repeated on every entry of
	 * one read the way the conditional constants are. A project that
	 * references another application's library can name its types, so the
	 * analyzer needs the list to know that `Excel.Application` means anything
	 * in a Word document. Absent when the read did not reach them.
	 */
	projectReferences?: VbaProjectReference[];
	/**
	 * What each VBA project the PROJECT references offers it, on the first
	 * entry of one read only (issue #1503): each referenced project XLIDE
	 * could read, with its modules, which it can see, and their public names.
	 * A project reference missing here was not read.
	 */
	referencedProjects?: ReferencedProjectSurface[];
	/**
	 * The PROJECT's own name (`VBAProject`, `Project`, an Access database's
	 * name), repeated on every entry the way the references are: it
	 * qualifies the project's types as a library's name does. Absent when
	 * the dir stream has none.
	 */
	projectName?: string;
	/**
	 * The WORKBOOK's sheets as saved, in tab order, on the first entry of one
	 * read only: a workbook can hold hundreds, and one copy is enough for a
	 * caller to find. Absent for anything but an Excel file.
	 */
	projectSheets?: WorkbookSheet[];
	/**
	 * True when the module carries `Attribute VB_PredeclaredId = True`, giving
	 * it a default instance so its own name is usable as a value. Absent means
	 * the attribute header was not read, never "no".
	 */
	predeclaredId?: boolean;
	/**
	 * The normalized `@Folder` annotation from the module's declarations
	 * section, which places it in the explorer's folder layout. Absent when
	 * the module names no folder, which puts it at the project's root.
	 */
	folder?: string;
	/**
	 * The module's own file, for the containers whose modules ARE files (a
	 * VB6 project). Absent for a project module, which lives in a stream.
	 */
	filePath?: string;
}

export interface ProtectionInfo {
	/** True while the existing VBA password is still required in this session. */
	isAccessLocked?: boolean;
	isPasswordProtected: boolean;
	isSigned: boolean;
}

export interface WriteResult {
	ok: true;
	signatureDropped: boolean;
	/** Hidden attributes an annotation in the code set, in words a notice can carry. */
	attributeChanges?: string[];
}

export interface OpenContainer {
	container: MacroContainer;
	cfb: Cfb;
	project: VbaProject;
}

export const VBFRAME_STREAM = '\x03VBFrame';

const WORKBOOK_CLSID = '{00020819-0000-0000-C000-000000000046}';
const WORKSHEET_CLSID = '{00020820-0000-0000-C000-000000000046}';
const CHART_CLSID = '{00020821-0000-0000-C000-000000000046}';
const WORD_DOCUMENT_CLSID = '{00020906-0000-0000-C000-000000000046}';
/** The base the VBE writes on every class module it creates. */
const CLASS_CLSID = '{FCFB3D2A-A0FA-1068-A738-08002B3371B5}';
const GUID_RE = /\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}/g;
const DOCUMENT_NAME_RE = /^(Sheet|Feuil|Hoja|Tabelle|Foglio|Planilha)\d*$/i;

export function classifyModuleType(name: string, source: string): ModuleType {
	const vbBase = attributeValue(source, 'VB_Base');
	if (vbBase) {
		// UserForms carry TWO GUIDs in VB_Base; classes and documents carry one.
		if ((vbBase.match(GUID_RE) ?? []).length >= 2) { return 'userform'; }
		const upper = vbBase.toUpperCase();
		if (upper.includes(WORKBOOK_CLSID) || upper.includes(WORKSHEET_CLSID) || upper.includes(CHART_CLSID)
			|| upper.includes(WORD_DOCUMENT_CLSID)) {
			return 'document';
		}
		// The VBE's own class: whatever its attributes, it is no document.
		if (upper.includes(CLASS_CLSID)) { return 'standard'; }
	}
	// Host code-behind that names no CLSID: Word's ThisDocument declares
	// VB_Base = "1Normal.ThisDocument" (measured against a live-authored
	// .docm). Office marks every document module PredeclaredId + Exposed, so
	// with a base named the pair is the host-generic document signature (forms
	// are Exposed = False and caught above). Without a base it is not: a class
	// can have both - a factory in an add-in, or `'@PredeclaredId` and
	// `'@Exposed` written through XLIDE - and was taken for a document, listed
	// as one and refused a rename or a delete.
	if (vbBase
		&& /^True$/i.test(attributeValue(source, 'VB_PredeclaredId'))
		&& /^True$/i.test(attributeValue(source, 'VB_Exposed'))) {
		return 'document';
	}
	if (name === 'ThisWorkbook' || name === 'ThisDocument' || DOCUMENT_NAME_RE.test(name)) { return 'document'; }
	return 'standard';
}

export function classifyDocumentType(name: string, source: string): DocumentType | undefined {
	const vbBase = attributeValue(source, 'VB_Base').toUpperCase();
	if (vbBase.includes(WORKBOOK_CLSID)) { return 'workbook'; }
	if (vbBase.includes(WORKSHEET_CLSID)) { return 'worksheet'; }
	if (vbBase.includes(CHART_CLSID)) { return 'chart'; }
	if (vbBase.includes(WORD_DOCUMENT_CLSID)) { return 'document'; }
	if (name === 'ThisWorkbook') { return 'workbook'; }
	if (name === 'ThisDocument') { return 'document'; }
	if (/^Chart\d*$/i.test(name)) { return 'chart'; }
	if (DOCUMENT_NAME_RE.test(name)) { return 'worksheet'; }
	return undefined;
}

export function moduleEntry(module: VbaModule): ModuleEntry {
	let type: ModuleType;
	if (module.kind === 'standard') {
		type = 'standard';
	} else {
		// MODULETYPE 'other' covers class, document and designer modules.
		// Both classifiers read only `Attribute VB_*` lines, which live at the
		// very top of the module, so the header prefix is all they need.
		type = classifyModuleType(module.name, module.sourceHeader);
		if (type === 'standard') { type = 'class'; }
	}
	const entry: ModuleEntry = { name: module.name, type };
	// Only vouch when the header is actually there. A module the container
	// stored without one has an UNKNOWN default instance, and answering
	// `false` would turn every predeclared class red (issue #47).
	if (/^\s*Attribute\s+VB_PredeclaredId\s*=/im.test(module.sourceHeader)) {
		entry.predeclaredId = /^True$/i.test(attributeValue(module.sourceHeader, 'VB_PredeclaredId'));
	}
	if (type === 'document') {
		const documentType = classifyDocumentType(module.name, module.sourceHeader);
		if (documentType) { entry.documentType = documentType; }
		// Sheet modules are small, so reading the body here is cheap; it is
		// what lets the tree tell an empty sheet module from one with code.
		entry.hasCode = splitVbaSource(module.source).body.trim().length > 0;
	}
	const folder = folderOfModule(module);
	if (folder) { entry.folder = folder; }
	return entry;
}

/**
 * The module's `@Folder` annotation, read from the header prefix and NOTHING
 * more. `sourceHeader` is already inflated for the attribute checks above, so
 * this costs nothing; reaching for `module.source` would break the property
 * docs/xlide_performance_budgets.md calls out by name - "touching
 * `module.source` in a path that only needs names or types silently doubles
 * every read in the extension". It does: falling back to the whole source
 * doubled a cold `listModules` over the test corpus (16 ms to 33 ms) and 7x'd
 * one workbook, inflating 1.4 MB that a listing has no other use for, and
 * changed not one answer.
 *
 * The bound is the prefix: an annotation below the first ~4 KB of a module is
 * not found, and the module sits at the project root. `@Folder` is a
 * top-of-module convention - Rubberduck writes it as the first line - so that
 * is a module whose declarations run for a hundred lines BEFORE naming its
 * folder. The failure is the same place an unannotated module lands, which
 * makes it visible and fixable by moving the annotation up.
 */
function folderOfModule(module: VbaModule): string | undefined {
	return readFolderAnnotation(module.sourceHeader, { truncated: true }).folder;
}

// -------------------------------------------------------------- parse cache
//
// Re-reading and re-parsing the file IS the cost of a read now that the engine
// is in-process, and callers arrive in bursts that hit the same project: an
// explorer expansion is listModules + a protection probe + one listSubs per
// module, and every one of those re-opened the file. Reads share one parse per
// project, validated against (mtimeMs, size) on every call so out-of-band
// writers (Excel, git, another window) are always seen.
//
// Writes never touch the cache: they parse fresh, because a mutating save that
// fails halfway must not leave a poisoned parse behind for readers - and every
// mutation lands through atomicWrite, which drops the entry. The mtime check
// is the backstop for writers that bypass this process entirely.

interface ProjectCacheEntry {
	mtimeMs: number;
	size: number;
	container: MacroContainer;
	/** Built on first VBA access; sheet/cell reads never pay for the project. */
	cfb?: Cfb;
	project?: VbaProject;
}

/**
 * Small on purpose: an entry retains the package plus decompressed module
 * sources (a few MB for a large project), and a session's hot set is the
 * handful of projects whose trees or editors are open.
 */
const PROJECT_CACHE_MAX = 4;
const projectCache = new Map<string, ProjectCacheEntry>();
let cacheHits = 0;
let cacheMisses = 0;

export function cachedPackage(filePath: string): ProjectCacheEntry {
	// Stat BEFORE reading: if a writer swaps the file between the stat and the
	// read, this entry holds the new bytes under the old mtime, so the next
	// call mismatches and rebuilds - a stale parse can never survive.
	const stat = hostPlatform().stat(filePath);
	const key = projectIdentityKey(filePath);
	const hit = projectCache.get(key);
	if (hit && hit.mtimeMs === stat.mtimeMs && hit.size === stat.size) {
		cacheHits++;
		// Refresh recency: Map iteration order is insertion order.
		projectCache.delete(key);
		projectCache.set(key, hit);
		return hit;
	}
	cacheMisses++;
	const entry: ProjectCacheEntry = {
		mtimeMs: stat.mtimeMs,
		size: stat.size,
		container: openMacroContainer(hostPlatform().readFile(filePath)),
	};
	projectCache.delete(key);
	projectCache.set(key, entry);
	evictOldest(projectCache, PROJECT_CACHE_MAX);
	return entry;
}

/** Shared read-only parse. Callers must not mutate the returned project. */
function openContainer(filePath: string, allowLocked = false): OpenContainer {
	if (isVb6ProjectPath(filePath)) {
		throw vb6ProjectRefusal(filePath);
	}
	const entry = cachedPackage(filePath);
	entry.cfb ??= entry.container.vbaCfb();
	entry.project ??= VbaProject.parse(entry.cfb);
	if (!allowLocked) { assertVbaProjectAccess(filePath, entry.project.protection); }
	return { container: entry.container, cfb: entry.cfb, project: entry.project };
}

/**
 * The same read, for callers that list what a project holds: a container with
 * no VBA project in it yet answers `undefined` rather than throwing.
 *
 * Having no code is an ordinary state of a macro-enabled file, not a failure
 * to read one - Excel writes no vbaProject.bin part at all into a workbook
 * saved as .xlsm before the first macro exists. Listing surfaces say "nothing
 * yet"; surfaces asked for a NAMED module or a write still refuse, through
 * {@link noVbaProjectRefusal}, so the reason reaches the user as itself.
 */
export function openContainerIfAnyVba(filePath: string, allowLocked = false): OpenContainer | undefined {
	try {
		return openContainer(filePath, allowLocked);
	} catch (err) {
		if (err instanceof NoVbaProjectError) {
			return undefined;
		}
		throw err;
	}
}

/**
 * The container alone, for callers that ask about the FILE rather than the
 * code in it - which host it is, what designs it carries. A file with no VBA
 * project in it still answers every one of those.
 */
export function containerOf(filePath: string): MacroContainer {
	if (isVb6ProjectPath(filePath)) {
		throw vb6ProjectRefusal(filePath);
	}
	return cachedPackage(filePath).container;
}

/**
 * Whether the file holds a VBA project at all, which is a different question
 * from whether that project holds any modules: a blank Access database has an
 * empty project, and a freshly saved .xlsm has none. Only the first can take
 * a new module, so callers that offer to write one ask this.
 */
export function hasVbaProject(filePath: string): boolean {
	if (isVb6ProjectPath(filePath)) {
		return true;
	}
	return openContainerIfAnyVba(filePath, true) !== undefined;
}

/**
 * The refusal a named read or a write gets from a file with no VBA in it.
 * XLIDE cannot start a project in a container that has none - what makes one
 * is a vbaProject.bin whose document modules match the file's own sheets or
 * stories - so the message says what to do instead rather than implying the
 * operation might work on a retry.
 */
function noVbaProjectRefusal(filePath: string, err: NoVbaProjectError, hostApp: string): Error {
	return new Error(
		`${path.basename(filePath)} has no VBA in it yet: it is ${err.containerDescription} that has `
		+ 'never held any code, so there is nothing to read and nowhere to write. XLIDE cannot put the '
		+ `first macro into a file that has none - write one in ${hostApp} and save, and the project is `
		+ "XLIDE's from there.",
	);
}

/** The application a container belongs to, for the refusal above. */
function containerAppName(container: MacroContainer): string {
	return { excel: 'Excel', word: 'Word', powerpoint: 'PowerPoint', access: 'Access' }[container.kind];
}

/**
 * A read of something NAMED inside the project. Turns the container seam's
 * "no VBA project" state into a refusal that names the file and says what to
 * do, so nothing downstream sees the raw internal message.
 */
export function requireVbaProject(filePath: string): OpenContainer {
	try {
		return openContainer(filePath);
	} catch (err) {
		if (err instanceof NoVbaProjectError) {
			// The container itself parsed - it is only the project inside it
			// that is absent - so this is a cache hit, not a second read.
			throw noVbaProjectRefusal(filePath, err, containerAppName(containerOf(filePath)));
		}
		throw err;
	}
}

/** Fresh parse for mutating operations; never aliases the shared cache. */
export function openContainerForWrite(filePath: string): OpenContainer {
	if (isVb6ProjectPath(filePath)) {
		throw vb6ProjectRefusal(filePath);
	}
	const container = openMacroContainer(hostPlatform().readFile(filePath));
	if (!container.writable) {
		throw new Error(`${path.basename(filePath)} is ${container.description}.`);
	}
	let cfb: Cfb;
	try {
		cfb = container.vbaCfb();
	} catch (err) {
		if (err instanceof NoVbaProjectError) {
			throw noVbaProjectRefusal(filePath, err, containerAppName(container));
		}
		throw err;
	}
	const project = VbaProject.parse(cfb);
	assertVbaProjectAccess(filePath, project.protection);
	return { container, cfb, project };
}

/** Test hooks; product code never reads these. */
export function projectCacheStatsForTests(): { hits: number; misses: number; size: number } {
	return { hits: cacheHits, misses: cacheMisses, size: projectCache.size };
}

export function resetProjectCacheForTests(): void {
	projectCache.clear();
	cacheHits = 0;
	cacheMisses = 0;
}

/** Write the mutated VBA project back into the container, atomically. */
export function saveContainer(filePath: string, wb: OpenContainer): void {
	wb.project.save(wb.cfb);
	atomicContainerWrite(filePath, wb.container.toFileBytes(wb.cfb));
}

/**
 * Every in-process project mutation lands through here, so this is the one
 * place cache invalidation cannot be forgotten. (A caller-supplied path with
 * different casing would miss this delete; the per-call mtime check still
 * catches that, so a stale entry can cost a re-parse but never stale data.)
 */
export function atomicContainerWrite(filePath: string, data: Buffer): void {
	atomicWrite(filePath, data);
	projectCache.delete(projectIdentityKey(filePath));
}

/** A VB6 module entry in the project vocabulary. */
export function vb6ModuleEntry(entry: Vb6ModuleEntry): ModuleEntry {
	const out: ModuleEntry = { name: entry.name, type: entry.type, filePath: entry.filePath };
	if (entry.source !== undefined) { out.source = entry.source; }
	if (entry.implicitMembers) { out.implicitMembers = entry.implicitMembers; }
	if (entry.designerClass !== undefined) { out.designerClass = entry.designerClass; }
	if (entry.predeclaredId !== undefined) { out.predeclaredId = entry.predeclaredId; }
	if (entry.folder !== undefined) { out.folder = entry.folder; }
	return out;
}

function vb6ProjectRefusal(filePath: string): Error {
	return new Error(
		`${path.basename(filePath)} is a Visual Basic 6 project: its modules are files beside it, `
		+ 'and this project operation has no meaning for them.',
	);
}

/**
 * Where a form's designer storage sits: beside the project's VBA storage.
 * That is the root of a vbaProject.bin, but a legacy file holds the project a
 * level down - in `_VBA_PROJECT_CUR` in an .xls, in `Macros` in a .doc - and
 * a designer created at the file's root instead belonged to no project: Excel
 * opened such an .xls without the form or any other code module (measured
 * 2026-09-19).
 */
export function designerPath(cfb: Cfb, moduleName: string): string[] {
	if (!cfb.hasStoragePath(['VBA'])) {
		const holder = cfb.listStoragesAtPath([]).find((name) => cfb.hasStoragePath([name, 'VBA']));
		if (holder) {
			return [holder, moduleName];
		}
	}
	return [moduleName];
}

/** A name as the project's ANSI code page stores it ('?' for what it cannot express). */
function foldedModuleName(name: string, codePage: number): string {
	return decodeCodePage(encodeCodePage(name, codePage), codePage);
}

/**
 * A name the VBE would give a module: an identifier, not a reserved word, at
 * most 31 characters. The tree's prompts ask the same; an agent's tool call
 * and a folder import reach the engine without them, and wrote `Bad Name`,
 * `Sub` and `1Leading` into projects - which Excel opens, but no code can
 * name such a module and the VBE never makes one. Access is left as it was:
 * a module there is a database object, named by Access's rules.
 */
export function assertValidModuleName(container: MacroContainer, name: string): void {
	if (container.kind === 'access') {
		return;
	}
	const problem = validateVbaModuleName(name);
	if (problem) {
		throw new Error(`"${name}" is not a valid module name. ${problem}.`);
	}
}

/**
 * A module name beyond the project's ANSI code page is legal: the unicode
 * dir records and the CFB stream name carry the real name, and the ANSI
 * records plus the PROJECT stream hold its '?'-folded projection - the same
 * shape Office itself produces. Verified against live Excel (2026-08-18):
 * the VBE lists the unicode name, Application.Run executes the module, and
 * an Excel re-save reads back intact. What CANNOT coexist are two modules
 * whose projections collide: the PROJECT stream would declare the same
 * folded name twice, which Excel treats as corruption.
 */
export function assertFoldedNameDistinct(
	modules: readonly { name: string }[],
	codePage: number,
	name: string,
	previousName?: string,
): void {
	const folded = foldedModuleName(name, codePage).toLowerCase();
	const prevLower = previousName?.toLowerCase();
	const nameLower = name.toLowerCase();
	for (const other of modules) {
		const otherLower = other.name.toLowerCase();
		if (otherLower === nameLower || otherLower === prevLower) {
			continue; // exact duplicates are the project layer's own error
		}
		if (foldedModuleName(other.name, codePage).toLowerCase() === folded) {
			throw new Error(
				`Module name "${name}" cannot coexist with "${other.name}": this project's code page ` +
				`(${codePage}) stores both as "${foldedModuleName(name, codePage)}", and Office treats the ` +
				'duplicate PROJECT declarations as corruption. Choose a name with a distinct stored form.',
			);
		}
	}
}

/**
 * Create a new macro-enabled file by copying the bundled blank template for
 * its extension byte for byte. Overwrites `filePath` if it exists - callers
 * gate that: the New File command's save dialog confirms replacement
 * natively, and the agent tool refuses existing paths outright.
 */
export function createProject(filePath: string, templatePath: string): { ok: true; path: string } {
	if (hostPlatform().exists(filePath)) { assertProjectAccess(filePath); }
	const template = hostPlatform().readFile(templatePath);
	atomicContainerWrite(filePath, template);
	return { ok: true, path: filePath };
}

/**
 * Adds a VBA project to a macro-enabled file that has none, starting from
 * the project in the blank template of its format (addVbaProject.ts says
 * what goes in). Office Open XML files only: a legacy file keeps its project
 * inside records XLIDE does not write, and an Access database always has one.
 */
export function addVbaProject(filePath: string, templatePath: string): { ok: true; modules: string[] } {
	assertProjectAccess(filePath);
	const data = hostPlatform().readFile(filePath);
	if (!data.subarray(0, 2).equals(Buffer.from('PK', 'latin1'))) {
		throw new Error(
			`${path.basename(filePath)} is not an Office Open XML file, and XLIDE adds a VBA project only to those `
			+ '(.xlsm, .docm, .pptm and their templates and add-ins).',
		);
	}
	const extension = path.extname(filePath).slice(1).toLowerCase();
	const added = addVbaProjectToPackage(data, extension, hostPlatform().readFile(templatePath));
	atomicContainerWrite(filePath, added.bytes);
	return { ok: true, modules: added.modules };
}

/** Checks access without returning any project contents. */
export function assertProjectAccess(filePath: string): void {
	if (isVb6ProjectPath(filePath)) { return; }
	const open = openContainerIfAnyVba(filePath, true);
	if (open) { assertVbaProjectAccess(filePath, open.project.protection); }
}

/**
 * Gives a copy XLIDE made of `filePath`, such as a test run's staged
 * workbook, the unlock the original has, so the user is not asked again for
 * a file they never opened. Throws while the original is still locked.
 */
export function shareProjectAccess(filePath: string, copyPath: string): void {
	assertProjectAccess(filePath);
	shareVbaProjectAuthorization(filePath, copyPath);
}

export function isProjectAccessLocked(filePath: string): boolean {
	try { assertProjectAccess(filePath); return false; }
	catch (err) { if (err instanceof VbaProjectLockedError) { return true; } throw err; }
}

export function unlockProject(filePath: string, password: string): boolean {
	if (isVb6ProjectPath(filePath)) { return true; }
	const open = openContainerIfAnyVba(filePath, true);
	return !open || authorizeVbaProject(filePath, open.project.protection, password);
}
