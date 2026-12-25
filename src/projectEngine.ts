// Native project engine.
//
// Exposes the request/response surface the extension already speaks
// (`call(method, params)`) but answers every method in-process from
// src/vba/**, with no external runtime. Keeping the call shape means every
// existing caller - explorer, file system, analysis, tests, agent tools - works
// unchanged.

import * as vscode from 'vscode';
import { errorMessage } from './util/errors';
import { ensureProjectPassword } from './projectPasswordPrompt';
import { clearVbaProjectAuthorizations } from './vba/projectProtection';
import { enginePriming } from './enginePriming';
import { ProjectEngineError } from './projectEngineErrors';
import * as svc from './vba/projectService';
import * as pq from './vba/powerQuery/workbookPowerQuery';
import type { CellValue } from './vba/xlsx';
import { SHAPE_DASHES } from './vba/shapeFormat';
import {
	Z_ORDER_COMMANDS,
	type FillEdit,
	type FontEdit,
	type LineEdit,
	type ShapeDash,
	type ShapeEdit,
	type ZOrderCommand,
} from './vba/shapes';

type Params = Record<string, unknown>;

function str(params: Params, key: string): string {
	const value = params[key];
	if (typeof value !== 'string' || value.length === 0) {
		throw new ProjectEngineError(`Missing required '${key}' parameter.`, -32602);
	}
	return value;
}

/** A text parameter that may be empty: a blank document is still a document. */
function text(params: Params, key: string): string {
	const value = params[key];
	if (typeof value !== 'string') {
		throw new ProjectEngineError(`Missing required '${key}' parameter.`, -32602);
	}
	return value;
}

function optionalBool(params: Params, key: string, fallback = false): boolean {
	const value = params[key];
	return typeof value === 'boolean' ? value : fallback;
}

function grid(params: Params, key: string): CellValue[][] {
	const value = params[key];
	if (!Array.isArray(value)) {
		throw new ProjectEngineError(`Missing required '${key}' parameter.`, -32602);
	}
	return value.map((row) => (Array.isArray(row) ? row : [row]) as CellValue[]);
}

/** An optional text parameter; an empty string is kept, since it clears a value. */
function optionalText(params: Params, key: string): string | undefined {
	const value = params[key];
	if (value === undefined || value === null) { return undefined; }
	if (typeof value !== 'string') {
		throw new ProjectEngineError(`The '${key}' parameter must be text.`, -32602);
	}
	return value;
}

/** An optional number, given as one or as its text; `what` says what it counts. */
function optionalNumber(params: Params, key: string, what: string): number | undefined {
	const value = params[key];
	if (value === undefined || value === null) { return undefined; }
	const n = typeof value === 'number' ? value : typeof value === 'string' && value.trim() ? Number(value) : NaN;
	if (!Number.isFinite(n)) {
		throw new ProjectEngineError(`The '${key}' parameter must be ${what}, not '${String(value)}'.`, -32602);
	}
	return n;
}

function optionalBoolean(params: Params, key: string): boolean | undefined {
	const value = params[key];
	if (value === undefined || value === null) { return undefined; }
	if (typeof value !== 'boolean') {
		throw new ProjectEngineError(`The '${key}' parameter must be true or false, not '${String(value)}'.`, -32602);
	}
	return value;
}

/** An object parameter, such as a shape's fill. */
function objectParam(params: Params, key: string): Params | undefined {
	const value = params[key];
	if (value === undefined || value === null) { return undefined; }
	if (typeof value !== 'object' || Array.isArray(value)) {
		throw new ProjectEngineError(`The '${key}' parameter must be an object, such as {"type":"solid","color":"#FF0000"}.`, -32602);
	}
	return value as Params;
}

/** The type of a fill or an outline: none, or solid. */
function lookType(look: Params, key: string): 'none' | 'solid' {
	if (look.type !== 'none' && look.type !== 'solid') {
		throw new ProjectEngineError(`A ${key}'s type must be none or solid, not '${String(look.type)}'.`, -32602);
	}
	return look.type;
}

function fillEdit(fill: Params): FillEdit {
	if (lookType(fill, 'fill') === 'none') { return { type: 'none' }; }
	const color = optionalText(fill, 'color');
	if (!color) {
		throw new ProjectEngineError('A solid fill needs a color, as #RRGGBB.', -32602);
	}
	const transparency = optionalNumber(fill, 'transparency', 'a percentage from 0 to 100');
	return { type: 'solid', color, ...(transparency !== undefined ? { transparency } : {}) };
}

function lineEdit(line: Params): LineEdit {
	if (lookType(line, 'line') === 'none') { return { type: 'none' }; }
	const out: LineEdit = { type: 'solid' };
	const color = optionalText(line, 'color');
	if (color) { out.color = color; }
	const weight = optionalNumber(line, 'weight', 'a number of points');
	if (weight !== undefined) { out.weight = weight; }
	const dash = optionalText(line, 'dash');
	if (dash !== undefined) {
		if (!(SHAPE_DASHES as readonly string[]).includes(dash)) {
			throw new ProjectEngineError(`'${dash}' is not a dash style; use one of ${SHAPE_DASHES.join(', ')}.`, -32602);
		}
		out.dash = dash as ShapeDash;
	}
	return out;
}

function fontEdit(font: Params): FontEdit {
	const out: FontEdit = {};
	const name = optionalText(font, 'name');
	if (name !== undefined) { out.name = name; }
	const size = optionalNumber(font, 'size', 'a number of points');
	if (size !== undefined) { out.size = size; }
	for (const key of ['bold', 'italic', 'underline'] as const) {
		const value = optionalBoolean(font, key);
		if (value !== undefined) { out[key] = value; }
	}
	// An empty color is kept: it takes the shape's text back to its style's.
	const color = optionalText(font, 'color');
	if (color !== undefined) { out.color = color; }
	return out;
}

function shapeEdit(params: Params): ShapeEdit {
	const action = str(params, 'action');
	if (action !== 'add' && action !== 'update' && action !== 'delete') {
		throw new ProjectEngineError(`The 'action' parameter must be add, update or delete, not '${action}'.`, -32602);
	}
	const edit: ShapeEdit = { action };
	for (const key of ['name', 'type', 'range', 'text', 'macro', 'linkedCell', 'inputRange', 'altText', 'newName'] as const) {
		const value = optionalText(params, key);
		if (value !== undefined) { (edit as unknown as Record<string, string>)[key] = value; }
	}
	// Where a slide or a document puts a shape: points, not cells.
	for (const key of ['left', 'top', 'width', 'height'] as const) {
		const points = optionalNumber(params, key, 'a number of points');
		if (points !== undefined) { edit[key] = points; }
	}
	const hidden = optionalBoolean(params, 'hidden');
	if (hidden !== undefined) { edit.hidden = hidden; }
	const rotation = optionalNumber(params, 'rotation', 'a number of degrees');
	if (rotation !== undefined) { edit.rotation = rotation; }
	const zOrder = optionalText(params, 'zOrder');
	if (zOrder !== undefined) {
		if (!(Z_ORDER_COMMANDS as readonly string[]).includes(zOrder)) {
			throw new ProjectEngineError(`The 'zOrder' parameter must be front, back, forward or backward, not '${zOrder}'.`, -32602);
		}
		edit.zOrder = zOrder as ZOrderCommand;
	}
	const fill = objectParam(params, 'fill');
	if (fill) { edit.fill = fillEdit(fill); }
	const line = objectParam(params, 'line');
	if (line) { edit.line = lineEdit(line); }
	const font = objectParam(params, 'font');
	if (font) { edit.font = fontEdit(font); }
	return edit;
}

export class ProjectEngine implements vscode.Disposable {
	constructor(
		private readonly _context: vscode.ExtensionContext,
		private readonly _out?: vscode.OutputChannel,
	) {}

	/**
	 * Path of the bundled blank file used to seed a new one, chosen by the
	 * target's extension. Each template is a file freshly authored by its own
	 * Office application, so the result opens without a repair prompt - and
	 * every format needs its own template: what makes a package an add-in, a
	 * template, or a Word/PowerPoint file at all is its content types, which
	 * renaming cannot change. Anything unrecognized seeds .xlsm, the default;
	 * formats XLIDE cannot author refuse with the reason.
	 */
	/**
	 * The template whose VBA project a file with none starts from: the blank
	 * file of its own format. A slideshow or an add-in has no blank file of
	 * its own, and takes a presentation's project, which is the same project;
	 * its package stays its own. A legacy file cannot take one at all.
	 */
	private addVbaTemplatePathFor(targetPath: string): string {
		const extension = /\.([a-z0-9]+)$/i.exec(targetPath)?.[1]?.toLowerCase() ?? '';
		const modern: Record<string, string> = { xls: 'xlsm', xlt: 'xltm', xla: 'xlam', doc: 'docm', dot: 'dotm', ppt: 'pptm', pot: 'potm', pps: 'ppsm', ppa: 'ppam' };
		if (modern[extension]) {
			throw new ProjectEngineError(
				`XLIDE adds a VBA project only to the macro-enabled Office Open XML formats, and a .${extension} file is the older binary format. `
				+ `Save it as .${modern[extension]} first, or write the first macro in the application.`,
				-32602,
			);
		}
		const sameProjectAs = extension === 'ppsm' || extension === 'ppam' ? targetPath.replace(/\.[^.]+$/, '.pptm') : targetPath;
		return this.templatePathFor(sameProjectAs);
	}

	private templatePathFor(targetPath: string): string {
		const lower = targetPath.toLowerCase();
		const extension = /\.([a-z0-9]+)$/.exec(lower)?.[1] ?? '';
		if (['xls', 'xlt', 'xla', 'doc', 'dot', 'ppt', 'pot', 'pps', 'ppa'].includes(extension)) {
			throw new ProjectEngineError(
				`Creating new legacy-format files (.${extension}) is not supported; create the modern macro format and use the Office app to save down.`,
				-32602,
			);
		}
		if (extension === 'ppam') {
			throw new ProjectEngineError(
				'PowerPoint add-ins are saved from a presentation; create a .pptm and use PowerPoint to save it as an add-in.',
				-32602,
			);
		}
		if (extension === 'ppsm') {
			// A slideshow's package content type differs from a presentation's,
			// and renaming a .pptm cannot change it - there is no authored
			// .ppsm template to seed from.
			throw new ProjectEngineError(
				'Creating .ppsm slideshows is not supported; create a .pptm and use PowerPoint to save it as a slideshow.',
				-32602,
			);
		}
		if (['xlsx', 'xltx', 'docx', 'dotx', 'pptx', 'potx', 'ppsx', 'csv'].includes(extension)) {
			throw new ProjectEngineError(
				`.${extension} is not a macro-enabled format, so it cannot hold a VBA project; use .xlsm, .docm, or .pptm instead.`,
				-32602,
			);
		}
		const templates: Record<string, string> = {
			xlsm: 'blank.xlsm',
			xlsb: 'blank.xlsb',
			xlam: 'blank.xlam',
			xltm: 'blank.xltm',
			docm: 'blank.docm',
			dotm: 'blank.dotm',
			pptm: 'blank.pptm',
			potm: 'blank.potm',
			// An Access database and an Access add-in are the same file with
			// different extensions; the blank one Access writes has an empty
			// VBA project, which is what a new one starts from.
			accdb: 'blank.accdb',
			accda: 'blank.accdb',
			mdb: 'blank.mdb',
			mda: 'blank.mdb',
		};
		const template = templates[extension];
		if (!template) {
			throw new ProjectEngineError(
				`Unsupported macro project extension "${extension ? `.${extension}` : '(none)'}".`,
				-32602,
			);
		}
		return vscode.Uri.joinPath(
			this._context.extensionUri, 'assets', 'templates', template,
		).fsPath;
	}

	/** Serializes engine priming + dispatch + flush/discard so concurrent calls cannot clobber buffered writes. */
	private _dispatchQueue: Promise<void> = Promise.resolve();

	async call<T = unknown>(
		method: string,
		params: unknown = {},
		token?: vscode.CancellationToken,
	): Promise<T> {
		if (token?.isCancellationRequested) {
			throw new vscode.CancellationError();
		}
		const p = (params ?? {}) as Params;
		const paths = ProjectEngine.enginePathsOf(p);
		if (method !== 'getProtectionInfo' && method !== 'hasVbaProject' && typeof p.path === 'string') {
			await enginePriming.prime(paths);
			await ensureProjectPassword(p.path, method === 'createProject');
			if (token?.isCancellationRequested) { throw new vscode.CancellationError(); }
		}
		const run = async (): Promise<T> => {
			if (token?.isCancellationRequested) {
				throw new vscode.CancellationError();
			}
			// The engine is synchronous and, in a browser, cannot reach a file on
			// its own: the container is loaded before dispatch and whatever the
			// call wrote is sent back after. Both are no-ops on a desktop, where
			// the engine uses node:fs directly. See src/enginePriming.ts.
			await enginePriming.prime(paths);
			let result: T;
			try {
				if (method !== 'getProtectionInfo' && method !== 'hasVbaProject' && method !== 'createProject' && typeof p.path === 'string') {
					svc.assertProjectAccess(p.path);
				}
				result = this.dispatch(method, p) as T;
			} catch (err) {
				// A failed call leaves no finished container behind, so its
				// writes go no further.
				enginePriming.discard();
				if (err instanceof ProjectEngineError || err instanceof vscode.CancellationError) {
					throw err;
				}
				const message = errorMessage(err);
				this._out?.appendLine(`[project] ${method} failed: ${message}`);
				throw new ProjectEngineError(message, -32000);
			}
			await enginePriming.flush();
			return result;
		};
		const prev = this._dispatchQueue;
		let release!: () => void;
		this._dispatchQueue = new Promise<void>((resolve) => { release = resolve; });
		await prev;
		try {
			return await run();
		} finally {
			release();
		}
	}

	/**
	 * The files a call will read. Every engine method names its container in
	 * `path`; nothing else in the parameter set is a file path, so this is the
	 * whole list. A method that later reaches a second file - a VB6 project's
	 * referenced modules, say - has to name it here, or the browser build
	 * fails loudly on the un-primed path rather than reading it as empty.
	 */
	private static enginePathsOf(p: Params): string[] {
		return typeof p.path === 'string' && p.path.length > 0 ? [p.path] : [];
	}

	private dispatch(method: string, p: Params): unknown {
		switch (method) {
			case 'ensureProjectAccess':
				svc.assertProjectAccess(str(p, 'path'));
				return { ok: true };
			case 'shareProjectAccess':
				svc.shareProjectAccess(str(p, 'path'), str(p, 'copy'));
				return { ok: true };
			// --- VBA modules ---
			case 'listModules':
				return svc.listModules(str(p, 'path'));
			case 'readModules':
				return svc.readModules(str(p, 'path'), optionalBool(p, 'full'));
			case 'readModule':
				return svc.readModule(str(p, 'path'), str(p, 'module'), optionalBool(p, 'full'));
			case 'listSubs':
				return svc.listSubs(str(p, 'path'), str(p, 'module'), optionalBool(p, 'members'));
			case 'writeModule':
				return svc.writeModule(
					str(p, 'path'),
					str(p, 'module'),
					text(p, 'source'),
					p.kind === 'class' ? 'class' : 'standard',
					optionalBool(p, 'replaceKindMismatch'),
				);
			case 'renameModule':
				return svc.renameModule(str(p, 'path'), str(p, 'module'), str(p, 'newName'));
			case 'deleteModule':
				return svc.deleteModule(str(p, 'path'), str(p, 'module'));
			case 'formDesignerOp':
				return svc.applyFormDesignerOp(str(p, 'path'), str(p, 'module'), p.op as never);
			case 'vb6FormDesignerOp':
				return svc.applyVb6FormDesignerOp(str(p, 'path'), text(p, 'text'), p.op as never,
					typeof p.pendingBytes === 'number' ? p.pendingBytes : 0);
			case 'vb6AppendSidecar':
				return svc.appendVb6Sidecar(str(p, 'path'), str(p, 'file'),
					typeof p.base === 'number' ? p.base : 0,
					Array.isArray(p.records) ? (p.records as string[]) : []);
			case 'readFormDesignerSnapshot':
				return svc.readFormDesignerSnapshot(str(p, 'path'), str(p, 'module'));
			case 'restoreFormDesignerSnapshot':
				return svc.restoreFormDesignerSnapshot(str(p, 'path'), str(p, 'module'), p.streams as Record<string, string>);
			case 'readFormPreview':
				return svc.readFormPreview(str(p, 'path'), str(p, 'module'),
					typeof p.selected === 'string' ? p.selected : undefined,
					typeof p.markup === 'string' ? p.markup : undefined,
					typeof p.identityPath === 'string' ? p.identityPath : undefined);
			case 'readVb6FormPreview':
				return svc.readVb6FormPreview(str(p, 'path'), text(p, 'text'),
					typeof p.selected === 'string' ? p.selected : undefined,
					typeof p.vbpPath === 'string' ? p.vbpPath : undefined,
					p.pending && typeof p.pending === 'object' ? (p.pending as never) : undefined);
			case 'readFormMarkup':
				return svc.readFormMarkup(str(p, 'path'), str(p, 'module'));
			case 'duplicateFormControls':
				return svc.duplicateFormControls(
					str(p, 'path'), str(p, 'module'),
					Array.isArray(p.names) ? (p.names as string[]) : [],
					typeof p.offsetPt === 'number' ? p.offsetPt : undefined);
			case 'removeFormControls':
				return svc.removeFormControls(
					str(p, 'path'), str(p, 'module'),
					Array.isArray(p.names) ? (p.names as string[]) : []);
			case 'applyFormMarkup':
				return svc.applyFormMarkup(str(p, 'path'), str(p, 'module'), str(p, 'markup'));
			case 'addForm':
				return svc.addFormModule(
					str(p, 'path'), str(p, 'module'),
					typeof p.source === 'string' ? p.source : '',
					p.kind === 'report' ? 'report' : p.kind === 'form' ? 'form' : undefined,
				);
			case 'readFormExport':
				return svc.readFormExport(str(p, 'path'), str(p, 'module'));
			case 'writeFormDesigner':
				return svc.writeFormDesigner(
					str(p, 'path'),
					str(p, 'module'),
					Buffer.from(String(p.frxBase64 ?? ''), 'base64'),
					typeof p.frmDesignerBlock === 'string' ? p.frmDesignerBlock : undefined,
				);

			// --- project structure ---
			case 'getProtectionInfo':
				return svc.getProtectionInfo(str(p, 'path'));
			case 'getModulesAndProtectionInfo':
				return svc.getModulesAndProtectionInfo(str(p, 'path'));
			case 'getProjectInfo':
				return svc.getProjectInfo(str(p, 'path'));
			// Whether the file holds a VBA project at all, as opposed to
			// holding one with nothing in it. Both list no modules, and only
			// the second can take a new one.
			case 'hasVbaProject':
				return { hasVbaProject: svc.hasVbaProject(str(p, 'path')) };
			case 'validateProject':
				return svc.validateProject(str(p, 'path'));
			case 'createProject': {
				const target = str(p, 'path');
				return svc.createProject(target, this.templatePathFor(target));
			}
			case 'addVbaProject': {
				const target = str(p, 'path');
				return svc.addVbaProject(target, this.addVbaTemplatePathFor(target));
			}

			// --- sheets and cells ---
			case 'listSheets':
				return svc.listSheets(str(p, 'path'));
			case 'listWorkbookSheets':
				return svc.listWorkbookSheets(str(p, 'path'));
			case 'readCells':
				return svc.readCells(str(p, 'path'), str(p, 'sheet'), str(p, 'range'));
			case 'readFormulas':
				return svc.readFormulas(str(p, 'path'), str(p, 'sheet'), str(p, 'range'));
			case 'writeCells':
				return svc.writeCells(str(p, 'path'), str(p, 'sheet'), str(p, 'startCell'), grid(p, 'data'));

			case 'listReferences':
				return { references: svc.listReferences(str(p, 'path')) };
			case 'addReference':
				return svc.addReference(str(p, 'path'), str(p, 'library'));
			case 'removeReference':
				return svc.removeReference(str(p, 'path'), str(p, 'library'));

			// --- shapes ---
			// `sheet` is the old name for `surface`, still accepted.
			case 'listShapes':
				return svc.listShapes(str(p, 'path'), optionalText(p, 'surface') || optionalText(p, 'sheet') || undefined);
			case 'editShape':
				return svc.editShape(
					str(p, 'path'),
					optionalText(p, 'surface') || optionalText(p, 'sheet') || '',
					shapeEdit(p),
				);
			case 'shapeMacros':
				return svc.shapeMacros(str(p, 'path'));

			// --- power query ---
			case 'hasPowerQuery':
				return { hasPowerQuery: pq.hasPowerQuery(str(p, 'path')) };
			case 'listPowerQueries':
				return pq.listPowerQueries(str(p, 'path'));
			case 'readAllPowerQueries':
				return pq.readAllPowerQueries(str(p, 'path'));
			case 'readPowerQuery':
				return pq.readPowerQuery(str(p, 'path'), str(p, 'query'));
			case 'writePowerQuery': {
				const description = optionalText(p, 'description');
				const groupId = p.groupId === null ? null : optionalText(p, 'groupId');
				const isPrivate = optionalBoolean(p, 'isPrivate');
				pq.writePowerQuery(str(p, 'path'), str(p, 'query'), text(p, 'formula'), {
					...(description !== undefined ? { description } : {}),
					...(groupId !== undefined ? { groupId } : {}),
					...(isPrivate !== undefined ? { isPrivate } : {}),
				});
				return { ok: true };
			}
			case 'renamePowerQuery':
				pq.renamePowerQuery(
					str(p, 'path'),
					str(p, 'query'),
					str(p, 'newName'),
					optionalBool(p, 'updateReferences', true),
				);
				return { ok: true };
			case 'deletePowerQuery':
				pq.deletePowerQuery(str(p, 'path'), str(p, 'query'));
				return { ok: true };
			case 'managePowerQueryGroup': {
				const action = str(p, 'action');
				if (action !== 'upsert' && action !== 'delete') {
					throw new ProjectEngineError(`Invalid Power Query group action '${action}'.`, -32602);
				}
				const groups = pq.managePowerQueryGroup(str(p, 'path'), action, {
					id: optionalText(p, 'id'),
					name: optionalText(p, 'name'),
					description: optionalText(p, 'description'),
					parentId: p.parentId === null ? null : optionalText(p, 'parentId'),
				});
				return { groups };
			}

			default:
				throw new ProjectEngineError(`Method not found: ${method}`, -32601);
		}
	}

	dispose(): void {
		clearVbaProjectAuthorizations();
	}
}
