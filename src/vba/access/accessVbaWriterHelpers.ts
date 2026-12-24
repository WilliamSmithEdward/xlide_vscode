// Pure helpers for `AccessVbaWriter`: OVBA dir-stream inspection, design-name
// helpers, and lightweight storage design listing.

import { decodeCodePage, encodeCodePage } from '../codePages';
import { readDirRecords } from '../vbaProject';
import type { AccessValue } from './accessFormat';
import { readAccessStorage, type AccessStorageEntry } from './accessStorage';
import type { AccessDesignKind } from './accessDesignEdit';
import {
	dirDataEntries,
	splitModuleSource,
	type AccessModuleKind,
} from './accessVbaStreams';

export class AccessVbaWriteError extends Error {}

/** [MS-OVBA] dir record ids this writer reads or patches. */
const REC_PROJECTCODEPAGE = 0x0003;
const REC_PROJECTMODULES = 0x000f;
const REC_MODULENAME = 0x0019;
const REC_MODULENAME_UNICODE = 0x0047;
const REC_MODULESTREAMNAME = 0x001a;
const REC_MODULESTREAMNAME_UNICODE = 0x0032;
const REC_MODULEOFFSET = 0x0031;
const REC_MODULETYPE_PROCEDURAL = 0x0021;
const REC_MODULETYPE_CLASS = 0x0022;

/** The container's listing stream, whose name opens with a 0x03 byte. */
export const DIR_DATA = '\x03DirData';

/** The storage container and the catalog container each kind lives under. */
export const DESIGN_CONTAINERS: Readonly<Record<AccessDesignKind, string>> = {
	form: 'Forms', report: 'Reports',
};

const MAX_MODULE_NAME = 64;

/**
 * The module Access binds a design's code to. It exists only once the code
 * window has been opened, but the name is fixed either way.
 */
export function accessDesignModuleName(kind: AccessDesignKind, name: string): string {
	return `${kind === 'form' ? 'Form' : 'Report'}_${name}`;
}

/** The design a module holds the code of: accessDesignModuleName, read backwards. */
export function accessDesignOfModuleName(
	moduleName: string,
): { kind: AccessDesignKind; name: string } | undefined {
	const match = /^(Form|Report)_(.+)$/i.exec(moduleName);
	return match
		? { kind: match[1].toLowerCase() === 'form' ? 'form' : 'report', name: match[2] }
		: undefined;
}

/**
 * The forms and reports a database holds, by name and kind. Cheaper than
 * `AccessVbaWriter.designs()`, which parses every design blob; a listing only
 * needs what the containers' own listings say is there. Each entry keeps its
 * design's bytes and its member list's, unparsed, for a caller that goes on to
 * ask what is on it.
 */
export function readAccessDesignNames(
	data: Buffer,
): Array<{ name: string; kind: AccessDesignKind; blob?: Buffer; typeInfo?: Buffer }> {
	let roots;
	try {
		roots = readAccessStorage(data);
	} catch {
		return [];
	}
	if (!roots) {
		return [];
	}
	const out: Array<{ name: string; kind: AccessDesignKind; blob?: Buffer; typeInfo?: Buffer }> = [];
	const walk = (nodes: readonly AccessStorageEntry[]): void => {
		for (const node of nodes) {
			const kind = node.name === 'Forms' ? 'form' : node.name === 'Reports' ? 'report' : undefined;
			if (kind) {
				const listing = node.children.find(
					(child) => child.name.endsWith(DIR_DATA) && child.bytes,
				);
				const folders = new Map(node.children
					.filter((child) => /^\d+$/.test(child.name))
					.map((child) => [child.name, child]));
				for (const entry of listing ? dirDataEntries(listing.bytes!) : []) {
					// A listing can outlive the folder it names; the folder is
					// what actually holds the design.
					const folder = folders.get(entry.folder);
					if (folder) {
						const blob = folder.children.find((child) => child.name === 'Blob')?.bytes;
						const typeInfo = folder.children.find((child) => child.name === 'TypeInfo')?.bytes;
						out.push({
							name: entry.name,
							kind,
							...(blob?.length ? { blob } : {}),
							...(typeInfo?.length ? { typeInfo } : {}),
						});
					}
				}
				continue;
			}
			walk(node.children);
		}
	};
	walk(roots);
	return out;
}

export function stripAttributes(source: string): string {
	return splitModuleSource(source.replace(/\r\n?|\n/g, '\r\n')).body.join('\r\n');
}

export interface ModuleBlock {
	name: string;
	streamName: string;
	kind: AccessModuleKind;
	/** MODULEOFFSET: where the compressed source starts in the stream. */
	offset: number;
	/** Where that offset's four bytes sit in the dir stream. */
	offsetAt: number;
}

export function moduleBlocks(dir: Buffer, codePage: number): ModuleBlock[] {
	const out: ModuleBlock[] = [];
	let block: Partial<ModuleBlock> & { nameUnicode?: string; streamNameUnicode?: string } = {};
	for (const record of readDirRecords(dir)) {
		const payload = dir.subarray(record.dataStart, record.dataEnd);
		switch (record.id) {
			case REC_MODULENAME:
				block = { name: decodeCodePage(payload, codePage) };
				break;
			case REC_MODULENAME_UNICODE:
				block.nameUnicode = payload.toString('utf16le');
				break;
			case REC_MODULESTREAMNAME:
				block.streamName = decodeCodePage(payload, codePage);
				break;
			case REC_MODULESTREAMNAME_UNICODE:
				block.streamNameUnicode = payload.toString('utf16le');
				break;
			case REC_MODULEOFFSET:
				block.offset = payload.length >= 4 ? payload.readUInt32LE(0) : 0;
				block.offsetAt = record.dataStart;
				break;
			case REC_MODULETYPE_PROCEDURAL:
			case REC_MODULETYPE_CLASS:
				if (block.name !== undefined && block.streamName !== undefined
					&& block.offsetAt !== undefined) {
					out.push({
						name: trueName(block.name, block.nameUnicode, codePage),
						streamName: trueName(block.streamName, block.streamNameUnicode, codePage),
						kind: record.id === REC_MODULETYPE_CLASS ? 'class' : 'module',
						offset: block.offset ?? 0,
						offsetAt: block.offsetAt,
					});
					block = {};
				}
				break;
			default:
				break;
		}
	}
	return out;
}

/**
 * A name whose characters the project's code page cannot hold is carried in
 * full only by the unicode record; the ANSI record beside it holds the
 * '?'-folded projection. Where the two show exactly that relationship the
 * unicode one is the real name, so lookups speak it. Anything else - a unicode
 * record absent, empty, or disagreeing in some other way - leaves the ANSI name
 * alone, since only the folding relationship proves which is which.
 */
function trueName(ansi: string, unicode: string | undefined, codePage: number): string {
	if (!unicode || unicode === ansi) {
		return ansi;
	}
	return decodeCodePage(encodeCodePage(unicode, codePage), codePage) === ansi ? unicode : ansi;
}

/**
 * The PROJECTCODEPAGE the dir stream declares. [MS-OVBA] 2.3.4.2.1.4 makes the
 * record mandatory, so the fallback is a damaged-file path rather than a real
 * one, and it matches what the reader assumes.
 */
export function projectCodePage(dir: Buffer): number {
	for (const record of readDirRecords(dir)) {
		if (record.id === REC_PROJECTCODEPAGE && record.dataEnd - record.dataStart >= 2) {
			return dir.readUInt16LE(record.dataStart);
		}
	}
	return 1252;
}

/** Where a dir stream's PROJECTMODULES record starts, which ends its reference section. */
export function modulesRecordAt(dir: Buffer): number {
	const record = readDirRecords(dir).find((one) => one.id === REC_PROJECTMODULES);
	if (!record) {
		throw new AccessVbaWriteError('The dir stream has no PROJECTMODULES record.');
	}
	return record.start;
}

/** The dir stream in front of its module section: the project's information and references. */
export function referenceSection(dir: Buffer): Buffer {
	return dir.subarray(0, modulesRecordAt(dir));
}

/**
 * Drop the `VERSION 1.0 CLASS / BEGIN ... END` preamble a CFB class module
 * carries. An Access class module has none - its stream opens straight at the
 * attributes - so text brought in from a workbook or a `.cls` sheds it here.
 */
export function withoutClassPreamble(lines: string[]): string[] {
	if (!/^VERSION\s/i.test(lines[0] ?? '')) {
		return lines;
	}
	const end = lines.findIndex((line) => line.trim().toUpperCase() === 'END');
	return end < 0 ? lines.slice(1) : lines.slice(end + 1);
}

/** A new module's body: whatever attribute block it carried is replaced. */
export function normalizeBody(text: string): string[] {
	return splitModuleSource(
		withoutClassPreamble(text.replace(/\r\n?|\n/g, '\r\n').split('\r\n')).join('\r\n'),
	).body;
}

export function assertModuleName(name: string): void {
	if (!name || name.length > MAX_MODULE_NAME) {
		throw new AccessVbaWriteError(`A module name is 1 to ${MAX_MODULE_NAME} characters.`);
	}
}

/** The stamp Access puts on a row it writes: now, to the second. */
export function accessNow(): number {
	const now = new Date();
	now.setMilliseconds(0);
	return now.getTime() / 86400000 + 25569;
}

export function numberOf(value: AccessValue | undefined): number | undefined {
	return typeof value === 'number' ? value : undefined;
}

export function maxOrDefault(values: readonly number[], fallback: number): number {
	if (values.length === 0) {
		return fallback;
	}
	let best = values[0];
	for (let i = 1; i < values.length; i += 1) {
		if (values[i] > best) {
			best = values[i];
		}
	}
	return best;
}
