// VB6 form preview, designer gestures, and .frx/.ctx/.pgx/.dsx sidecar helpers.

import * as path from 'path';
import { errorMessage } from '../util/errors';
import { evictOldest } from '../util/boundedMap';
import { projectIdentityKey } from '../projectIdentity';
import { hostPlatform } from './hostPlatform';
import { decodeCodePage, encodeCodePage } from './codePages';
import { renderFormSceneHtml } from './oforms/preview';
import { atomicWrite } from './atomicWrite';
import { readVb6FormHeader, vb6CodePage } from './vb6/vb6Project';
import { frmFrxRefs, parseFrmHeader, printFrmHeader, type FrmHeader } from './vb6/frmHeader';
import { readFrxRecords, type FrxValue } from './vb6/frx';
import { listFrmProperties, sceneOfFrmHeader, type FrxLookup } from './vb6/frmScene';
import { applyFrmDesignerOp, type FrmDesignerOp, type FrmDesignerOpResult } from './vb6/frmDesignerOps';

/** Test hook: a VB6 form's parsed designer header through the service's own dispatch. */
export const readVb6FormHeaderForTests = readVb6FormHeader;

/**
 * Sidecar records a designer has placed that the file has not taken yet:
 * they follow the bytes on disk in order, from `base`, and reach the file
 * when the document saves (`appendVb6Sidecar`).
 */
export interface Vb6PendingSidecar {
	/** The sidecar's file name, as the header spells it. */
	file: string;
	/** The sidecar's byte length on disk when the first record was placed. */
	base: number;
	/** The records, base64, in offset order from `base`. */
	records: string[];
}

/**
 * A VB6 form rendered for the designer, from the header text the document
 * holds right now, the sidecar on disk, and the records a designer holds
 * pending until the document saves. The document IS the module's file, so
 * nothing is copied and nothing is applied: the header is parsed from
 * `text`, and the `.frx` it names is read beside `modulePath` for the
 * strings and pictures the header keeps there. The pane's markup is the
 * header itself, as written.
 */
export function readVb6FormPreview(
	modulePath: string,
	text: string,
	selected?: string,
	vbpPath?: string,
	pending?: Vb6PendingSidecar,
): { html: string; headerEnd: number } {
	const header = parseFrmHeader(text);
	if (!header) {
		throw new Error(`${path.basename(modulePath)} has no designer header (VERSION 5.00 / Begin VB.Form ... End).`);
	}
	const formName = header.form.name;
	const frx = vb6FrxLookup(header, path.dirname(modulePath), pending);
	const scene = sceneOfFrmHeader(header, { formName, frx });
	return {
		html: renderFormSceneHtml(scene, {
			formName,
			selected,
			properties: listFrmProperties(header, { formName, frx }),
			identity: { project: vbpPath ?? modulePath, module: formName },
			markup: printFrmHeader(header),
		}),
		headerEnd: header.endOffset,
	};
}

/** The sidecar a header names on its references, or undefined when it keeps nothing there. */
function vb6SidecarNamedBy(header: FrmHeader): string | undefined {
	return frmFrxRefs(header)[0]?.property.frx?.file;
}

/** The sidecar a designer's header names, else the one VB6 pairs with the module's extension (.frx, .ctx, .pgx, .dsx). */
export function vb6SidecarFileFor(modulePath: string, header: FrmHeader | undefined): string {
	const named = header ? vb6SidecarNamedBy(header) : undefined;
	if (named) {
		return named;
	}
	const ext = path.extname(modulePath);
	const sidecarExt = { '.ctl': '.ctx', '.pag': '.pgx', '.dsr': '.dsx' }[ext.toLowerCase()] ?? '.frx';
	return `${path.basename(modulePath, ext)}${sidecarExt}`;
}

/** The sidecar's bytes, or none when the file does not exist yet; any other failure is the caller's to see, never an empty file. */
function readVb6Sidecar(frxPath: string): Buffer {
	try {
		return hostPlatform().readFileIfPresent(frxPath) ?? Buffer.alloc(0);
	} catch (err) {
		throw new Error(
			`Cannot read the form's sidecar ${path.basename(frxPath)}: ${errorMessage(err)}`,
			{ cause: err },
		);
	}
}

/** Sidecars as last read, by normalized path, good while the file's stamp and size hold: a render per gesture must not reread a picture set. */
const SIDECAR_CACHE_MAX = 32;
const sidecarCache = new Map<string, { mtimeMs: number; size: number; blob: Buffer }>();

/** The sidecar's bytes for a render, cached by the file's stamp; undefined when there is no file to read. */
function readVb6SidecarForRender(frxPath: string): Buffer | undefined {
	let stat;
	try {
		stat = hostPlatform().statIfPresent(frxPath);
	} catch {
		return undefined;
	}
	if (!stat) {
		return undefined;
	}
	const key = projectIdentityKey(frxPath);
	const cached = sidecarCache.get(key);
	if (cached && cached.mtimeMs === stat.mtimeMs && cached.size === stat.size) {
		sidecarCache.delete(key);
		sidecarCache.set(key, cached);
		return cached.blob;
	}
	try {
		const blob = hostPlatform().readFile(frxPath);
		sidecarCache.delete(key);
		sidecarCache.set(key, { mtimeMs: stat.mtimeMs, size: stat.size, blob });
		evictOldest(sidecarCache, SIDECAR_CACHE_MAX);
		return blob;
	} catch {
		return undefined;
	}
}

/** A sidecar record a gesture placed: the host holds it with the document until the save that writes it. */
export interface Vb6SidecarRecord {
	file: string;
	/** The sidecar's byte length on disk when the record was placed. */
	base: number;
	/** The record's offset: `base` plus the pending bytes before it. */
	offset: number;
	/** The record's bytes, base64: a length, then the string in the form's code page. */
	record: string;
}

/**
 * A designer gesture on a VB6 form: the header rewritten in the document's
 * text, the code kept (frmDesignerOps.ts). A string the header cannot hold
 * inline - a multi-line Text - becomes a sidecar record in the layout the
 * reader measures (a length, then the bytes) at the offset it will have
 * after the records already pending (`pendingBytes` of them), and the
 * header points there. Nothing is written here: the host keeps the record
 * with the document and `appendVb6Sidecar` writes it when the document
 * saves, so the file and its sidecar move together.
 */
export function applyVb6FormDesignerOp(
	modulePath: string,
	text: string,
	op: FrmDesignerOp,
	pendingBytes = 0,
): FrmDesignerOpResult & { sidecar?: Vb6SidecarRecord } {
	let sidecar: Vb6SidecarRecord | undefined;
	const result = applyFrmDesignerOp(text, op, {
		storeString: (value, header) => {
			const file = vb6SidecarFileFor(modulePath, header);
			const base = readVb6Sidecar(path.join(path.dirname(modulePath), file)).length;
			const bytes = encodeCodePage(value, vb6CodePage());
			const long = bytes.length > 255;
			const length = long ? Buffer.alloc(4) : Buffer.from([bytes.length]);
			if (long) { length.writeUInt32LE(bytes.length, 0); }
			const offset = base + pendingBytes;
			sidecar = { file, base, offset, record: Buffer.concat([length, bytes]).toString('base64') };
			return { file, offset, long };
		},
	});
	return sidecar ? { ...result, sidecar } : result;
}

/**
 * Writes a document's pending sidecar records, at save: they go after the
 * bytes on disk in the order they were placed, which is the order their
 * offsets assume. Refused when the sidecar is not the length the records
 * were placed against - another program wrote it - because appending would
 * put every pending reference at the wrong offset.
 */
export function appendVb6Sidecar(modulePath: string, file: string, base: number, records: readonly string[]): { length: number } {
	const frxPath = path.join(path.dirname(modulePath), file);
	const blob = readVb6Sidecar(frxPath);
	if (blob.length !== base) {
		throw new Error(
			`${file} is ${blob.length} bytes but the form's pending values were placed against ${base}; `
			+ 'the sidecar changed on disk meanwhile, so those values were not written. Undo the edits that set them and set them again.',
		);
	}
	const out = Buffer.concat([blob, ...records.map((record) => Buffer.from(record, 'base64'))]);
	atomicWrite(frxPath, out);
	sidecarCache.delete(frxPath);
	return { length: out.length };
}

/**
 * The sidecar values a header points at, keyed by offset: the bytes on disk
 * with the pending records after them when they still fit (the file has not
 * moved on since they were placed). A form has one sidecar, named on every
 * reference; a missing or unreadable sidecar leaves the header to draw
 * alone (the strings it keeps there are then blank).
 */
function vb6FrxLookup(header: FrmHeader, dir: string, pending?: Vb6PendingSidecar): FrxLookup | undefined {
	const file = vb6SidecarNamedBy(header);
	if (!file) {
		return undefined;
	}
	let blob = readVb6SidecarForRender(path.join(dir, file)) ?? Buffer.alloc(0);
	if (pending && pending.file.toLowerCase() === file.toLowerCase() && blob.length === pending.base) {
		blob = Buffer.concat([blob, ...pending.records.map((record) => Buffer.from(record, 'base64'))]);
	}
	if (blob.length === 0) {
		return undefined;
	}
	const byOffset = new Map<number, FrxValue>();
	for (const record of readFrxRecords(header, blob, (b) => decodeCodePage(b, vb6CodePage()))) {
		byOffset.set(record.offset, record.value);
	}
	return (ref) => (ref.file.toLowerCase() === file.toLowerCase() ? byOffset.get(ref.offset) : undefined);
}
