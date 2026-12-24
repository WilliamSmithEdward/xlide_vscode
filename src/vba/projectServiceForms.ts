// MSForms UserForm and Access form/report designer operations: markup, preview,
// canvas gestures, snapshots, .frm/.frx export/import, and form creation.

import { hostPlatform } from './hostPlatform';
import { Cfb } from './cfb';
import { decodeCodePage, encodeCodePage } from './codePages';
import { parseFormPackage, writeFormPackage, walkPackages as walkOformsPackages, controlKindOfSite as oformsControlKind } from './oforms/formPackage';
import { siteId as oformsSiteId, siteName as oformsSiteName, type SiteModel as OformsSite } from './oforms/formStream';
import { parsePageBookkeeping } from './oforms/pageBookkeeping';
import { printFormMarkup as printOformsMarkup, parseFormMarkup as parseOformsMarkup, applyFormMarkup as applyOformsMarkup } from './oforms/markup';
import { formatPointsShortest } from './oforms/bytes';
import { composeNewForm } from './oforms/newForm';
import { renderFormPreviewHtml, renderFormSceneHtml } from './oforms/preview';
import {
	addControlAt as designerAddControlAt,
	listFormProperties as designerListFormProperties,
	reconcileMarkupIdentities as designerReconcileMarkupIdentities,
	removeControl as designerRemoveControl,
	reparentControl as designerReparentControl,
	setControlGeometry as designerSetControlGeometry,
	setGeometryBatch as designerSetGeometryBatch,
	setTabOrder as designerSetTabOrder,
	setZOrder as designerSetZOrder,
	setControlProperty as designerSetControlProperty,
	setFormSize as designerSetFormSize,
} from './oforms/designerOps';
import type { OformsTextCodec } from './oforms/records';
import {
	composeFormFrx,
	composeFrmDesignerBlock,
	mergeVbFrameFromFrm,
	parseFormDesignerStreams,
	parseFormFrx,
} from './formDesigner';
import { AccessVbaWriter } from './access/accessVbaWriter';
import {
	accessDesignProperties,
	printAccessDesignMarkup,
} from './access/accessDesignMarkup';
import { sceneOfAccessDesign } from './access/accessDesignScene';
import { detectSignature, VbaProject, type VbaModule } from './vbaProject';
import { buildMsFormsReference, hasMsFormsReference } from './vbaProjectReferences';
import { joinVbaSource } from './moduleSource';
import { isVb6ProjectPath } from './vb6/vb6Project';
import {
	VBFRAME_STREAM,
	assertFoldedNameDistinct,
	assertProjectAccess,
	assertValidModuleName,
	atomicContainerWrite,
	containerOf,
	designerPath,
	moduleEntry,
	openContainerForWrite,
	requireVbaProject,
	saveContainer,
	type ModuleEntry,
	type WriteResult,
} from './projectServiceContainer';
import {
	accessDesignFor,
	accessDesignRename,
	applyAccessDesignerOp,
	applyAccessMarkup,
	type FormDesignerOp,
} from './projectServiceAccessForms';

/**
 * A module entry, with a userform's controls read from its designer storage.
 * The storage is named after the module and its `f` stream is the MS-OFORMS
 * FormControl; the module's own text never mentions the controls at all.
 */
export function moduleEntryWithDesigner(cfb: Cfb, project: VbaProject, module: VbaModule): ModuleEntry {
	const entry = moduleEntry(module);
	if (entry.type !== 'userform') {
		return entry;
	}
	// VBA exposes EVERY control as a member of the form, however deeply it
	// nests - `Me.PickAir` works when PickAir sits inside a Frame - so the
	// member surface must walk the whole package tree. The flat top-level
	// read this replaced under-reported: nested controls were missing, and a
	// code-behind touching one was called undeclared.
	try {
		const pkg = parseFormPackage(cfb, designerPath(cfb, module.name), oformsCodec(project.codePage));
		const controls: { name: string; type: string; pages?: readonly string[]; listStartsEmpty?: boolean }[] = [];
		// One entry per control: MSForms names are unique across the whole
		// form, so a name already taken is the SAME control reached twice -
		// a container arrives once with its record and again in the site
		// sweep below, and listing it twice would be a duplicate member.
		const named = new Set<string>();
		const take = (name: string | undefined, type: string, facts: { pages?: readonly string[]; listStartsEmpty?: boolean } = {}): void => {
			if (!name || named.has(name.toLowerCase())) { return; }
			named.add(name.toLowerCase());
			controls.push({ name, type, ...facts });
		};
		// What the designer knows of a control's contents (issue #315): a
		// MultiPage's pages, named in the order its x stream gives their
		// site IDs, and whether a list has a RowSource to fill it.
		const factsOf = (surface: typeof pkg, site: OformsSite, kind: string): { pages?: readonly string[]; listStartsEmpty?: boolean } => {
			if (kind === 'ListBox' || kind === 'ComboBox') {
				return { listStartsEmpty: !(site.strings.get('RowSource')?.text) };
			}
			const inside = kind === 'MultiPage' ? surface.containers.get(oformsSiteId(site)) : undefined;
			if (!inside?.xRaw) {
				return {};
			}
			const names = new Map(inside.form.sites.map((page) => [oformsSiteId(page), oformsSiteName(page)]));
			const pages = parsePageBookkeeping(inside.xRaw).pageIds.map((id) => names.get(id));
			return pages.every((page): page is string => !!page) ? { pages } : {};
		};
		walkOformsPackages(pkg, (surface) => {
			for (const surfaceEntry of surface.entries) {
				const kind = oformsControlKind(
					surfaceEntry.site,
					surfaceEntry.kind === 'record' ? surfaceEntry.record : undefined,
				);
				take(oformsSiteName(surfaceEntry.site),
					kind === 'ActiveX' ? 'ActiveX.Control' : `MSForms.${kind}`,
					factsOf(surface, surfaceEntry.site, kind));
			}
			// Container controls are members too: the Frame, the MultiPage,
			// and each Page answer to their names on the form. Most arrive
			// with the entries above; this catches one whose surface carries
			// no record of its own.
			for (const site of surface.form.sites) {
				const kind = oformsControlKind(site);
				if (kind !== 'Frame' && kind !== 'MultiPage' && kind !== 'Page') { continue; }
				take(oformsSiteName(site), `MSForms.${kind}`, factsOf(surface, site, kind));
			}
		});
		entry.implicitMembers = controls;
	} catch {
		// The new engine could not read the storage; fall back to the proven
		// flat reader so behavior never regresses below what it was.
		try {
			const f = cfb.getStreamInStorage(module.name, 'f');
			const o = cfb.hasStreamInStorage(module.name, 'o')
				? cfb.getStreamInStorage(module.name, 'o')
				: undefined;
			const controls = parseFormDesignerStreams(f, o, (bytes, compressed) =>
				compressed ? decodeCodePage(bytes, project.codePage) : bytes.toString('utf16le'));
			if (controls) {
				entry.implicitMembers = controls;
			}
		} catch {
			// No designer storage, or a shape neither reader understands: the
			// entry simply carries no members, same as before.
		}
	}
	return entry;
}

/**
 * A form's export pair, composed natively from the project: the `.frm` text
 * (designer block from the VBFrame stream, `OleObjectBlob` naming the sidecar,
 * then the module's own attributes and code) and the `.frx` sidecar packaging
 * the designer storage's binary streams.
 */
export function readFormExport(filePath: string, moduleName: string): { frm: string; frx: Buffer } {
	assertProjectAccess(filePath);
	const { cfb, project } = requireVbaProject(filePath);
	const module = project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	const designer = readDesignerStorage(cfb, module.name);
	if (!designer) {
		throw new Error(`Module has no designer storage: ${moduleName}`);
	}
	const safeName = module.name.replace(/[<>:"/\|?*\x00-\x1f]/g, '_');
	const frm = composeFrmDesignerBlock(designer.vbFrame, `${safeName}.frx`) + module.source;
	return { frm, frx: composeFormFrx(cfb, module.name, designer.vbFrame) };
}

/**
 * Writes a form's designer back into the project from a `.frx` sidecar (the
 * binary control tree) and, when provided, the `.frm`'s designer block (the
 * form's own textual properties). The module's code is untouched: that is
 * writeModule's job, and the two writes compose.
 */
export function writeFormDesigner(
	filePath: string,
	moduleName: string,
	frx: Buffer,
	frmDesignerBlock?: string,
): WriteResult {
	assertProjectAccess(filePath);
	const streams = parseFormFrx(frx);
	if (!streams) {
		throw new Error('Not a .frx sidecar this importer understands.');
	}
	const wb = openContainerForWrite(filePath);
	const signatureDropped = detectSignature(wb.cfb).present;
	const module = wb.project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	const existing = readDesignerStorage(wb.cfb, module.name);
	if (!existing) {
		throw new Error(`Module has no designer storage: ${moduleName}`);
	}
	wb.cfb.writeStreamInStorage(module.name, 'f', streams.f);
	wb.cfb.writeStreamInStorage(module.name, 'o', streams.o);
	// The container storages travel too: a sidecar's Frame and MultiPage
	// children replace the module's own, class CLSIDs and all - the flat
	// pair alone silently dropped every container's contents (hunt eight).
	if (streams.tree) {
		const tree = streams.tree;
		const designer = designerPath(wb.cfb, module.name);
		for (const child of wb.cfb.listChildrenAtPath(designer)) {
			if (child.kind === 'storage') { wb.cfb.removeStorageAtPath([...designer, child.name]); }
		}
		const plant = (srcPath: string[], dstPath: string[]): void => {
			for (const child of tree.listChildrenAtPath(srcPath)) {
				if (child.kind === 'stream') {
					if (srcPath.length === 0) { continue; } // f/o written above; root CompObj stays the project's
					wb.cfb.setStreamAtPath(dstPath, child.name, tree.getStreamAtPath(srcPath, child.name));
				} else {
					wb.cfb.addStorageAtPath(dstPath, child.name, tree.storageClsidAtPath([...srcPath, child.name]));
					plant([...srcPath, child.name], [...dstPath, child.name]);
				}
			}
		};
		plant([], designer);
	}
	if (frmDesignerBlock) {
		const merged = mergeVbFrameFromFrm(frmDesignerBlock, existing.vbFrame);
		wb.cfb.writeStreamInStorage(module.name, VBFRAME_STREAM, encodeCodePage(merged, wb.project.codePage));
	}
	saveContainer(filePath, wb);
	return { ok: true, signatureDropped };
}

/** MBCS/UTF-16 codec bound to one project's code page. */
function oformsCodec(codePage: number): OformsTextCodec {
	return {
		decode: (bytes, compressed) =>
			compressed ? decodeCodePage(bytes, codePage) : bytes.toString('utf16le'),
		encode: (text, compressed) =>
			compressed ? encodeCodePage(text, codePage) : Buffer.from(text, 'utf16le'),
	};
}

/**
 * A form's design, projected to XLIDE form markup. Read natively from the
 * designer storage; no host is involved.
 */
export function readFormMarkup(filePath: string, moduleName: string): { markup: string } {
	assertProjectAccess(filePath);
	const design = accessDesignFor(filePath, moduleName);
	if (design) {
		return {
			markup: printAccessDesignMarkup(design.entry.design, design.entry.name, design.entry.kind),
		};
	}
	const { cfb, project } = requireVbaProject(filePath);
	const module = project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	if (!cfb.hasStoragePath(designerPath(cfb, module.name))) {
		throw new Error(`Module has no designer storage: ${moduleName}`);
	}
	const pkg = parseFormPackage(cfb, designerPath(cfb, module.name), oformsCodec(project.codePage));
	const frame = decodeCodePage(cfb.getStreamInStorage(module.name, VBFRAME_STREAM), project.codePage);
	const captionFallback = /^\s*Caption\s*=\s*"([^"]*)"/m.exec(frame)?.[1];
	return { markup: printOformsMarkup(pkg, module.name, { captionFallback, vbFrame: vbFramePropsOf(frame) }) };
}

/** The form properties the VBFrame text carries, for the Properties pane. */
function vbFramePropsOf(frame: string): { showModal?: string; startUpPosition?: string; whatsThisButton?: string } {
	const numberOf = (key: string): string | undefined =>
		new RegExp(`^\\s*${key}\\s*=\\s*(-?\\d+)`, 'm').exec(frame)?.[1];
	const modal = numberOf('ShowModal');
	const whats = numberOf('WhatsThisButton');
	return {
		startUpPosition: numberOf('StartUpPosition') ?? '1',
		// Absent means the DEFAULT: modal True, the help button False.
		showModal: modal === undefined ? 'True' : (modal === '0' ? 'False' : 'True'),
		whatsThisButton: whats === undefined ? 'False' : (whats === '0' ? 'False' : 'True'),
	};
}

/** Sets one numeric VBFrame line, replacing it or inserting it before End. */
function setVbFrameLine(frame: string, key: string, value: string): string {
	const line = new RegExp(`^(\\s*${key}\\s*=\\s*).*$`, 'm');
	if (line.test(frame)) {
		return frame.replace(line, `$1${value}`);
	}
	const eol = frame.includes('\r\n') ? '\r\n' : '\n';
	return frame.replace(/^End\b/m, `   ${key}       =   ${value}${eol}End`);
}

/** The form rendered as a self-contained HTML preview document. */
export function readFormPreview(
	filePath: string,
	moduleName: string,
	selected?: string,
	markup?: string,
	identityPath?: string,
): { html: string } {
	assertProjectAccess(filePath);
	const design = accessDesignFor(filePath, moduleName);
	if (design) {
		const { design: parsed, name, kind } = design.entry;
		const options: Parameters<typeof renderFormSceneHtml>[1] = {
			formName: name,
			properties: accessDesignProperties(parsed, name, kind),
			markup: markup ?? printAccessDesignMarkup(parsed, name, kind),
		};
		if (selected !== undefined) { options.selected = selected; }
		if (identityPath !== undefined) {
			options.identity = { project: identityPath, module: moduleName };
		}
		return { html: renderFormSceneHtml(sceneOfAccessDesign(parsed, name, kind), options) };
	}
	const { cfb, project } = requireVbaProject(filePath);
	const module = project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	if (!cfb.hasStoragePath(designerPath(cfb, module.name))) {
		throw new Error(`Module has no designer storage: ${moduleName}`);
	}
	const pkg = parseFormPackage(cfb, designerPath(cfb, module.name), oformsCodec(project.codePage));
	const frame = decodeCodePage(cfb.getStreamInStorage(module.name, VBFRAME_STREAM), project.codePage);
	const caption = /^\s*Caption\s*=\s*"([^"]*)"/m.exec(frame)?.[1];
	const properties = designerListFormProperties(pkg, module.name, caption, vbFramePropsOf(frame));
	return {
		html: renderFormPreviewHtml(pkg, {
			formName: module.name,
			caption,
			selected,
			properties,
			// The designer may render from a scratch copy; its identity - what
			// F5 launches, what the state names - is the real workbook.
			identity: { project: identityPath ?? filePath, module: module.name },
			// The pane shows the document's own spelling; when no document
			// exists yet, the engine's canonical print stands in.
			markup: markup ?? readFormMarkup(filePath, moduleName).markup,
		}),
	};
}

/**
 * The markup lines one named control occupies: a single self-closing line, or
 * an open line through its matching close at the SAME indent, which is all the
 * printer emits. Copy and delete both work on these spans, so a container's
 * children travel with it without either having to understand nesting.
 */
function formElementBlock(
	lines: readonly string[],
	name: string,
): { start: number; end: number; tag: string } {
	const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
	const opener = new RegExp(`^(\\s*)<(\\w+) Name="${escaped}"`);
	let at = -1;
	let indent = '';
	let tag = '';
	for (let i = 0; i < lines.length; i++) {
		const found = opener.exec(lines[i]);
		if (found) { at = i; indent = found[1]; tag = found[2]; break; }
	}
	if (at < 0) { throw new Error(`no control named ${name}`); }
	if (/\/>\s*$/.test(lines[at])) { return { start: at, end: at, tag }; }
	const closing = `${indent}</${tag}>`;
	for (let i = at + 1; i < lines.length; i++) {
		if (lines[i] === closing) { return { start: at, end: i, tag }; }
	}
	throw new Error(`${name}: its element is not closed`);
}

/**
 * DELETING A SELECTION in one step: every named element's span is cut, so a
 * multi-control delete is a single document edit and a single undo - and a
 * container drags its children out with it. A name nested inside another name
 * being deleted is dropped rather than refused: the parent already takes it.
 *
 * All-or-nothing on unknown names, so a stale selection cannot half-delete.
 */
export function removeFormControls(
	filePath: string,
	moduleName: string,
	names: readonly string[],
): WriteResult & { removed: string[] } {
	assertProjectAccess(filePath);
	const markup = readFormMarkup(filePath, moduleName).markup;
	const lines = markup.split('\r\n');
	const found = names.map((name) => ({ name, block: formElementBlock(lines, name) }));
	for (const one of found) {
		if (one.block.tag === 'Page') {
			throw new Error(`${one.name} is a Page; remove pages through the form markup`);
		}
	}
	// Keep only the outermost spans, and only one entry per span.
	const seen = new Set<number>();
	const outermost = found.filter((one) => {
		if (seen.has(one.block.start)) { return false; }
		seen.add(one.block.start);
		return !found.some((other) => other !== one
			&& other.block.start < one.block.start && one.block.end <= other.block.end);
	});
	if (outermost.length === 0) {
		return { ok: true, signatureDropped: false, removed: [] };
	}
	// Last span first, so a cut never shifts an earlier span's index.
	for (const one of [...outermost].sort((a, b) => b.block.start - a.block.start)) {
		lines.splice(one.block.start, one.block.end - one.block.start + 1);
	}
	const result = applyFormMarkup(filePath, moduleName, lines.join('\r\n'));
	return { ok: true, signatureDropped: result.signatureDropped, removed: outermost.map((one) => one.name) };
}

/**
 * COPY AND PASTE, as a document transform: each named control's element is
 * cloned in place, given fresh names, nudged so the copy is visible, and the
 * whole document re-applied. Working on the MARKUP rather than on the sites
 * is deliberate - the clone then travels the same authoring path every other
 * addition takes, containers included, whose children come along and are
 * renamed with them.
 *
 * Returns the new top-level names, so the canvas can select what it pasted.
 */
export function duplicateFormControls(
	filePath: string,
	moduleName: string,
	names: readonly string[],
	offsetPt = 6,
): WriteResult & { newNames: string[] } {
	assertProjectAccess(filePath);
	const markup = readFormMarkup(filePath, moduleName).markup;
	const lines = markup.split('\r\n');
	const taken = new Set<string>();
	for (const line of lines) {
		const found = /\sName="([^"]*)"/.exec(line);
		if (found) { taken.add(found[1].toLowerCase()); }
	}
	const freshName = (kind: string): string => {
		for (let i = 1; ; i++) {
			const candidate = `${kind}${i}`;
			if (!taken.has(candidate.toLowerCase())) {
				taken.add(candidate.toLowerCase());
				return candidate;
			}
		}
	};
	const newNames: string[] = [];
	// Last block first, so an earlier clone never shifts a later block's index.
	const blocks = names.map((name) => ({ name, block: formElementBlock(lines, name) }))
		.sort((a, b) => b.block.start - a.block.start);
	for (const { name, block } of blocks) {
		if (block.tag === 'Page') {
			throw new Error(`${name} is a Page; add pages through the form markup`);
		}
		const clone = lines.slice(block.start, block.end + 1).map((line) => {
			const kind = /^\s*<(\w+)/.exec(line)?.[1];
			return line.replace(/(\sName=")([^"]*)(")/, (_all, lead: string, was: string, tail: string) => {
				const fresh = freshName(kind ?? was.replace(/\d+$/, ''));
				if (was.toLowerCase() === name.toLowerCase()) { newNames.push(fresh); }
				return `${lead}${fresh}${tail}`;
			});
		});
		// Only the copy's own position moves; a child's is relative to it.
		clone[0] = clone[0]
			.replace(/\sLeft="(-?[\d.]+)"/, (_a, v: string) => ` Left="${Number(v) + offsetPt}"`)
			.replace(/\sTop="(-?[\d.]+)"/, (_a, v: string) => ` Top="${Number(v) + offsetPt}"`);
		lines.splice(block.end + 1, 0, ...clone);
	}
	if (newNames.length === 0) {
		return { ok: true, signatureDropped: false, newNames: [] };
	}
	const result = applyFormMarkup(filePath, moduleName, lines.join('\r\n'));
	return { ok: true, signatureDropped: result.signatureDropped, newNames: newNames.reverse() };
}

/**
 * Applies an edited markup document back to the form's designer storage.
 * The document parses whole first - a parse error applies nothing - and the
 * apply is a name-keyed diff. Within the dialect's vocabulary the document
 * is TOTAL: an attribute quiet at its default means the default, so an edit
 * that returned a property to its default survives the save. Anything the
 * dialect cannot spell (pictures, foreign payloads) is never touched.
 */
export function applyFormMarkup(
	filePath: string,
	moduleName: string,
	markup: string,
): WriteResult & { applied: string[] } {
	assertProjectAccess(filePath);
	const root = parseOformsMarkup(markup);
	const design = accessDesignFor(filePath, moduleName);
	if (design) {
		return applyAccessMarkup(filePath, design.entry.name, design.entry.kind, root);
	}
	const wb = openContainerForWrite(filePath);
	const signatureDropped = detectSignature(wb.cfb).present;
	const module = wb.project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	if (!wb.cfb.hasStoragePath(designerPath(wb.cfb, module.name))) {
		throw new Error(`Module has no designer storage: ${moduleName}`);
	}
	const codec = oformsCodec(wb.project.codePage);
	const pkg = parseFormPackage(wb.cfb, designerPath(wb.cfb, module.name), codec);
	// Renames and reparents pair IN PLACE before the name-keyed diff, so a
	// renamed control keeps what the dialect cannot spell - its picture, its
	// icon, an ActiveX payload - instead of dying as remove-plus-add.
	const reconciled = designerReconcileMarkupIdentities(pkg, root);
	const outcome = applyOformsMarkup(pkg, root);
	outcome.applied.unshift(...reconciled);

	// The form's own caption and the VBFrame trio are persisted in the
	// VBFrame text, so the document's <Form> attrs diff against that rather
	// than the f record. Absent trio attrs mean the DEFAULTS - the document
	// carries the whole form state, which is what makes text undo honest.
	const frame = decodeCodePage(wb.cfb.getStreamInStorage(module.name, VBFRAME_STREAM), wb.project.codePage);
	const currentCaption = /^\s*Caption\s*=\s*"([^"]*)"/m.exec(frame)?.[1];
	const documentCaption = root.attrs.get('Caption');
	let vbFrameUpdated = frame;
	let vbFrameChanged = false;
	if (documentCaption !== undefined && currentCaption !== undefined && documentCaption !== currentCaption) {
		vbFrameUpdated = vbFrameUpdated.replace(
			/^(\s*Caption\s*=\s*)"[^"]*"/m,
			`$1"${documentCaption.replace(/"/g, '')}"`,
		);
		vbFrameChanged = true;
		outcome.applied.push('Caption of the form');
	}
	const frameProps = vbFramePropsOf(frame);
	const sup = root.attrs.get('StartUpPosition') ?? '1';
	if (!/^[0-3]$/.test(sup)) {
		throw new Error(`StartUpPosition="${sup}" is not 0-3`);
	}
	if (sup !== (frameProps.startUpPosition ?? '1')) {
		vbFrameUpdated = setVbFrameLine(vbFrameUpdated, 'StartUpPosition', sup);
		vbFrameChanged = true;
		outcome.applied.push('StartUpPosition of the form');
	}
	for (const [attr, fallback] of [['ShowModal', 'True'], ['WhatsThisButton', 'False']] as const) {
		const text = root.attrs.get(attr) ?? fallback;
		if (!/^(true|false)$/i.test(text)) {
			throw new Error(`${attr}="${text}" is not True or False`);
		}
		const want = /^true$/i.test(text) ? 'True' : 'False';
		const current = attr === 'ShowModal' ? frameProps.showModal : frameProps.whatsThisButton;
		if (want !== (current ?? fallback)) {
			vbFrameUpdated = setVbFrameLine(vbFrameUpdated, attr, want === 'True' ? "-1  'True" : "0   'False");
			vbFrameChanged = true;
			outcome.applied.push(`${attr} of the form`);
		}
	}
	// A real form resize keeps the VBFrame's twips echo in step, as the
	// designer's own resize gesture always has.
	if (outcome.applied.includes('Form size')) {
		const width = Number(root.attrs.get('Width'));
		const height = Number(root.attrs.get('Height'));
		if (Number.isFinite(width)) {
			vbFrameUpdated = vbFrameUpdated.replace(/^(\s*ClientWidth\s*=\s*)\d+/m, `$1${Math.round(width * 20)}`);
		}
		if (Number.isFinite(height)) {
			vbFrameUpdated = vbFrameUpdated.replace(/^(\s*ClientHeight\s*=\s*)\d+/m, `$1${Math.round(height * 20)}`);
		}
		vbFrameChanged = vbFrameChanged || vbFrameUpdated !== frame;
	}

	if (outcome.applied.length === 0) {
		return { ok: true, signatureDropped: false, applied: [] };
	}
	writeFormPackage(wb.cfb, designerPath(wb.cfb, module.name), pkg, codec);
	if (vbFrameChanged) {
		wb.cfb.writeStreamInStorage(module.name, VBFRAME_STREAM, encodeCodePage(vbFrameUpdated, wb.project.codePage));
	}
	saveContainer(filePath, wb);
	return { ok: true, signatureDropped, applied: outcome.applied };
}

/**
 * One canvas gesture applied to a form: move or resize a control, add one at
 * a point, remove one, or resize the form itself. Each gesture is one
 * parse-mutate-write of the designer storage, through the same primitives
 * the markup apply uses.
 */
export function applyFormDesignerOp(
	filePath: string,
	moduleName: string,
	op: FormDesignerOp,
): WriteResult & { newName?: string } {
	assertProjectAccess(filePath);
	const design = accessDesignFor(filePath, moduleName);
	if (design) {
		return applyAccessDesignerOp(filePath, design.entry.name, design.entry.kind, op);
	}
	const wb = openContainerForWrite(filePath);
	const signatureDropped = detectSignature(wb.cfb).present;
	const module = wb.project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	if (!wb.cfb.hasStoragePath(designerPath(wb.cfb, module.name))) {
		throw new Error(`Module has no designer storage: ${moduleName}`);
	}
	const codec = oformsCodec(wb.project.codePage);
	const pkg = parseFormPackage(wb.cfb, designerPath(wb.cfb, module.name), codec);
	let newName: string | undefined;
	if (op.kind === 'geometry') {
		const applied = designerSetControlGeometry(pkg, op.name, op);
		if (applied.length === 0) {
			return { ok: true, signatureDropped: false };
		}
	} else if (op.kind === 'add') {
		newName = designerAddControlAt(pkg, op.container, op.controlKind, op.left, op.top);
	} else if (op.kind === 'remove') {
		designerRemoveControl(pkg, op.name);
	} else if (op.kind === 'reparent') {
		designerReparentControl(pkg, op.name, op.container, op.left, op.top);
	} else if (op.kind === 'geometryBatch') {
		if (designerSetGeometryBatch(pkg, op.items).length === 0) {
			return { ok: true, signatureDropped: false };
		}
	} else if (op.kind === 'zOrder') {
		if (designerSetZOrder(pkg, op.name, op.toFront).length === 0) {
			return { ok: true, signatureDropped: false };
		}
	} else if (op.kind === 'tabOrder') {
		if (designerSetTabOrder(pkg, op.container, op.names).length === 0) {
			return { ok: true, signatureDropped: false };
		}
	} else if (op.kind === 'setProp') {
		if (op.name === '' && op.prop === 'Caption') {
			// The form's caption is persisted in the VBFrame text.
			const frame = decodeCodePage(wb.cfb.getStreamInStorage(module.name, VBFRAME_STREAM), wb.project.codePage);
			const updated = frame.replace(
				/^(\s*Caption\s*=\s*)"[^"]*"/m,
				`$1"${op.value.replace(/"/g, '')}"`,
			);
			if (updated === frame) {
				return { ok: true, signatureDropped: false };
			}
			wb.cfb.writeStreamInStorage(module.name, VBFRAME_STREAM, encodeCodePage(updated, wb.project.codePage));
		} else if (op.name === '' && ['ShowModal', 'WhatsThisButton', 'StartUpPosition'].includes(op.prop)) {
			// These live in the VBFrame text, like the caption. VB spells the
			// booleans 0 and -1.
			let text: string;
			if (op.prop === 'StartUpPosition') {
				if (!/^[0-3]$/.test(op.value)) {
					throw new Error(`StartUpPosition="${op.value}" is not 0, 1, 2, or 3`);
				}
				text = op.value;
			} else {
				if (!/^(true|false)$/i.test(op.value)) {
					throw new Error(`${op.prop}="${op.value}" is not True or False`);
				}
				text = /^true$/i.test(op.value) ? "-1  'True" : "0   'False";
			}
			const frame = decodeCodePage(wb.cfb.getStreamInStorage(module.name, VBFRAME_STREAM), wb.project.codePage);
			const updated = setVbFrameLine(frame, op.prop, text);
			if (updated === frame) {
				return { ok: true, signatureDropped: false };
			}
			wb.cfb.writeStreamInStorage(module.name, VBFRAME_STREAM, encodeCodePage(updated, wb.project.codePage));
		} else if (op.name === '' && (op.prop === 'Width' || op.prop === 'Height')) {
			const n = Number(op.value);
			if (!Number.isFinite(n)) {
				throw new Error(`${op.prop}="${op.value}" is not a number`);
			}
			const size = pkg.form.record.sizes.get('DisplayedSize') ?? { width: 0, height: 0 };
			const widthPt = op.prop === 'Width' ? n : Number(formatPointsShortest(size.width));
			const heightPt = op.prop === 'Height' ? n : Number(formatPointsShortest(size.height));
			designerSetFormSize(pkg, widthPt, heightPt);
			const frame = decodeCodePage(wb.cfb.getStreamInStorage(module.name, VBFRAME_STREAM), wb.project.codePage);
			const updated = frame
				.replace(/^(\s*ClientWidth\s*=\s*)\d+/m, `$1${Math.round(widthPt * 20)}`)
				.replace(/^(\s*ClientHeight\s*=\s*)\d+/m, `$1${Math.round(heightPt * 20)}`);
			wb.cfb.writeStreamInStorage(module.name, VBFRAME_STREAM, encodeCodePage(updated, wb.project.codePage));
		} else {
			const result = designerSetControlProperty(pkg, op.name, op.prop, op.value);
			if (result.applied.length === 0) {
				return { ok: true, signatureDropped: false };
			}
			newName = result.renamed;
		}
	} else {
		designerSetFormSize(pkg, op.width, op.height);
		// The VBFrame's client box repeats the size in twips and must follow.
		const frame = decodeCodePage(wb.cfb.getStreamInStorage(module.name, VBFRAME_STREAM), wb.project.codePage);
		const updated = frame
			.replace(/^(\s*ClientWidth\s*=\s*)\d+/m, `$1${Math.round(op.width * 20)}`)
			.replace(/^(\s*ClientHeight\s*=\s*)\d+/m, `$1${Math.round(op.height * 20)}`);
		wb.cfb.writeStreamInStorage(module.name, VBFRAME_STREAM, encodeCodePage(updated, wb.project.codePage));
	}
	writeFormPackage(wb.cfb, designerPath(wb.cfb, module.name), pkg, codec);
	saveContainer(filePath, wb);
	return { ok: true, signatureDropped, newName };
}

/**
 * A byte-true snapshot of one form's whole designer storage - every stream,
 * however deeply the containers nest - keyed by its path inside the module's
 * storage. The designer's undo walks these: restoring one puts back exactly
 * the bytes a gesture changed, and only those (the code face lives outside
 * the designer storage and is never touched).
 */
export function readFormDesignerSnapshot(
	filePath: string,
	moduleName: string,
): { streams: Record<string, string> } {
	assertProjectAccess(filePath);
	const { cfb, project } = requireVbaProject(filePath);
	const module = project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	const designer = designerPath(cfb, module.name);
	if (!cfb.hasStoragePath(designer)) {
		throw new Error(`Module has no designer storage: ${moduleName}`);
	}
	const streams: Record<string, string> = {};
	const walk = (rel: string[]): void => {
		const at = [...designer, ...rel];
		for (const name of cfb.listStreamsAtPath(at)) {
			streams[[...rel, name].join('/')] = cfb.getStreamAtPath(at, name).toString('base64');
		}
		for (const child of cfb.listStoragesAtPath(at)) {
			walk([...rel, child]);
		}
	};
	walk([]);
	return { streams };
}

/** Puts a designer snapshot back, byte for byte - the undo/redo restore. */
export function restoreFormDesignerSnapshot(
	filePath: string,
	moduleName: string,
	streams: Record<string, string>,
): WriteResult {
	assertProjectAccess(filePath);
	const wb = openContainerForWrite(filePath);
	const signatureDropped = detectSignature(wb.cfb).present;
	const module = wb.project.getModule(moduleName);
	if (!module) {
		throw new Error(`Module not found: ${moduleName}`);
	}
	const designer = designerPath(wb.cfb, module.name);
	if (wb.cfb.hasStoragePath(designer)) {
		wb.cfb.removeStorageAtPath(designer);
	}
	wb.cfb.addStorageAtPath(designer.slice(0, -1), module.name);
	const ensured = new Set<string>(['']);
	for (const key of Object.keys(streams).sort()) {
		const parts = key.split('/');
		const streamName = parts.pop()!;
		let parent: string[] = [];
		for (const part of parts) {
			const pathKey = [...parent, part].join('/');
			if (!ensured.has(pathKey)) {
				wb.cfb.addStorageAtPath([...designer, ...parent], part);
				ensured.add(pathKey);
			}
			parent = [...parent, part];
		}
		wb.cfb.setStreamAtPath([...designer, ...parts], streamName, Buffer.from(streams[key], 'base64'));
	}
	saveContainer(filePath, wb);
	return { ok: true, signatureDropped };
}

/**
 * Creates a UserForm module natively: the module stream with its exported
 * header, the BaseClass registration, and a designer storage holding a
 * minimal FormControl, an empty object stream, the VBFrame, and the Forms
 * 2.0 CompObj - the same shape live Excel writes for a new form.
 */
export function addFormModule(
	filePath: string,
	moduleName: string,
	body = '',
	kind: 'form' | 'report' = 'form',
): WriteResult & { moduleName: string } {
	assertProjectAccess(filePath);
	// An Access database keeps its forms and reports as database objects, so a
	// new one is a design rather than a module with a designer storage. The
	// tree lists it as the module Access binds its code to, which is the name
	// the caller has to open it by.
	if (!isVb6ProjectPath(filePath) && containerOf(filePath).kind === 'access') {
		const named = accessDesignRename(kind, moduleName);
		const writer = new AccessVbaWriter(hostPlatform().readFile(filePath));
		writer.addDesign(named.design, kind);
		atomicContainerWrite(filePath, writer.toBuffer());
		return { ok: true, signatureDropped: false, moduleName: named.module };
	}
	const wb = openContainerForWrite(filePath);
	const signatureDropped = detectSignature(wb.cfb).present;
	if (wb.project.getModule(moduleName)) {
		throw new Error(`Module already exists: ${moduleName}`);
	}
	assertValidModuleName(wb.container, moduleName);
	assertFoldedNameDistinct(wb.project.modules, wb.project.codePage, moduleName);
	// No module has the name, so a designer storage that does is an orphan:
	// earlier versions of XLIDE left one behind when they deleted or renamed a
	// form. Nothing reads it, and refusing the name over it left no way forward.
	const designer = designerPath(wb.cfb, moduleName);
	if (wb.cfb.hasStoragePath(designer)) {
		wb.cfb.removeStorageAtPath(designer);
	}
	// A project holding a form must reference the Microsoft Forms library, or
	// its host cannot instantiate the form and nothing in the project compiles,
	// while every reader here still finds the file healthy. This is not Excel's
	// alone: a UserForm in a Word or PowerPoint project needs the same library,
	// and none of the blank templates carries it. A project that gains its
	// first form through XLIDE had no such reference before.
	if (!hasMsFormsReference(wb.project.dirStream)) {
		wb.project.addReferenceRecords(buildMsFormsReference());
	}
	const streams = composeNewForm({ name: moduleName });
	wb.project.addModule(
		moduleName,
		joinVbaSource(streams.header, body),
		'other',
		{ projectKeyword: 'BaseClass' },
	);
	wb.cfb.addStorageAtPath(designer.slice(0, -1), moduleName);
	wb.cfb.setStreamAtPath(designer, 'f', streams.f);
	wb.cfb.setStreamAtPath(designer, 'o', streams.o);
	wb.cfb.setStreamAtPath(designer, VBFRAME_STREAM, encodeCodePage(streams.vbFrame, wb.project.codePage));
	wb.cfb.setStreamAtPath(designer, '\x01CompObj', streams.compObj);
	saveContainer(filePath, wb);
	return { ok: true, signatureDropped, moduleName };
}

/** The designer storage's streams for a module, or undefined when it has none. */
function readDesignerStorage(
	cfb: Cfb,
	moduleName: string,
): { f: Buffer; o: Buffer; compObj?: Buffer; vbFrame: string } | undefined {
	try {
		const f = cfb.getStreamInStorage(moduleName, 'f');
		const o = cfb.getStreamInStorage(moduleName, 'o');
		const compObjName = '\x01CompObj';
		const compObj = cfb.hasStreamInStorage(moduleName, compObjName)
			? cfb.getStreamInStorage(moduleName, compObjName)
			: undefined;
		const vbFrameBytes = cfb.getStreamInStorage(moduleName, VBFRAME_STREAM);
		return { f, o, compObj, vbFrame: vbFrameBytes.toString('latin1') };
	} catch {
		return undefined;
	}
}

/**
 * A form's designer is a storage named after the form, and its VBFrame names
 * the form again on its `Begin` line; the VBE renames both with the form
 * (measured in Excel, 2026-09-19). Left under the old name, the designer
 * belonged to no module, and Office opened the project without the form or
 * any other code module.
 */
export function renameDesignerStorage(cfb: Cfb, designer: readonly string[], newName: string, codePage: number): void {
	cfb.renameStorageAtPath(designer, newName);
	const renamedPath = [...designer.slice(0, -1), newName];
	if (!cfb.hasStreamAtPath(renamedPath, VBFRAME_STREAM)) {
		return;
	}
	const frame = decodeCodePage(cfb.getStreamAtPath(renamedPath, VBFRAME_STREAM), codePage);
	const renamed = frame.replace(/^(\s*Begin\s+\{[^}]*\}\s+)\S+/m, (_, head: string) => head + newName);
	if (renamed !== frame) {
		cfb.setStreamAtPath(renamedPath, VBFRAME_STREAM, encodeCodePage(renamed, codePage));
	}
}
