// Workbook-level Power Query (DataMashup) reader & writer for Excel OOXML
// containers: .xlsx, .xlsm, .xlsb, .xlam, .xltm.
//
// Uses XLIDE's pure-TS ZipArchive + hostPlatform + atomicWrite so it works in
// both desktop Node and browser web builds.

import { atomicWrite } from '../atomicWrite';
import { hostPlatform } from '../hostPlatform';
import { ZipArchive } from '../zip';
import {
	createEmptyDataMashup,
	DATA_MASHUP_NS,
	DataMashupError,
	parseDataMashup,
	serializeDataMashup,
	type ParsedDataMashup,
	type PowerQueryGroup,
} from './dataMashup';
import {
	extractAppliedSteps,
	extractQueryDependencies,
	renameIdentifierInMExpression,
	type ParsedSectionQuery,
	type PowerQueryStep,
} from './sectionParser';

export const POWER_QUERY_EXCEL_EXTENSIONS = ['xlsx', 'xlsm', 'xlsb', 'xlam', 'xltm'] as const;

export function isPowerQueryExcelPath(filePath: string): boolean {
	return /\.(xlsx|xlsm|xlsb|xlam|xltm)$/i.test(filePath);
}

export interface PowerQuerySummary {
	name: string;
	description?: string;
	groupId?: string;
	isPrivate: boolean;
	isParameter: boolean;
	isFunction: boolean;
	fillEnabled: boolean;
	fillObjectType: string;
	stepCount: number;
	dependencies: string[];
}

export interface PowerQueryDetail extends PowerQuerySummary {
	formula: string;
	steps: PowerQueryStep[];
}

export interface PowerQueryProjectListing {
	hasDataMashup: boolean;
	sectionName: string;
	queries: PowerQuerySummary[];
	groups: PowerQueryGroup[];
}

export interface WritePowerQueryOptions {
	description?: string;
	groupId?: string | null;
	isPrivate?: boolean;
}

interface LocatedDataMashupPart {
	itemPath: string;
	rawXml: string;
	encoding: 'utf16le-bom' | 'utf16le' | 'utf8';
	openTag: string;
	base64: string;
}

function decodeXmlBytes(bytes: Buffer): { text: string; encoding: 'utf16le-bom' | 'utf16le' | 'utf8' } {
	if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
		return { text: bytes.subarray(2).toString('utf16le'), encoding: 'utf16le-bom' };
	}
	if (bytes.length >= 4 && bytes[0] === 0x3c && bytes[1] === 0x00) {
		return { text: bytes.toString('utf16le'), encoding: 'utf16le' };
	}
	const text = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf
		? bytes.subarray(3).toString('utf8')
		: bytes.toString('utf8');
	return { text, encoding: 'utf8' };
}

function encodeXmlBytes(text: string, encoding: 'utf16le-bom' | 'utf16le' | 'utf8'): Buffer {
	if (encoding === 'utf16le-bom') {
		return Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(text, 'utf16le')]);
	}
	if (encoding === 'utf16le') {
		return Buffer.from(text, 'utf16le');
	}
	return Buffer.from(text, 'utf8');
}

function findDataMashupPart(zip: ZipArchive): LocatedDataMashupPart | undefined {
	const candidates = zip.names().filter((n) => /^customXml\/item\d+\.xml$/i.test(n));
	for (const itemPath of candidates) {
		const raw = zip.read(itemPath);
		const { text, encoding } = decodeXmlBytes(raw);
		const match = /(<DataMashup\b[^>]*>)([\s\S]*?)<\/DataMashup>/i.exec(text);
		if (!match) {
			continue;
		}
		return {
			itemPath,
			rawXml: text,
			encoding,
			openTag: match[1],
			base64: match[2].replace(/\s+/g, ''),
		};
	}
	return undefined;
}

function makeBracedGuid(): string {
	const hex = '0123456789ABCDEF';
	let out = '';
	for (let i = 0; i < 36; i++) {
		if (i === 8 || i === 13 || i === 18 || i === 23) { out += '-'; }
		else if (i === 14) { out += '4'; }
		else if (i === 19) { out += hex[(Math.floor(Math.random() * 4) + 8)]; }
		else { out += hex[Math.floor(Math.random() * 16)]; }
	}
	return `{${out}}`;
}

function writeDataMashupToZip(
	zip: ZipArchive,
	mashup: ParsedDataMashup,
	existing?: LocatedDataMashupPart,
): void {
	const binary = serializeDataMashup(mashup);
	const base64 = binary.toString('base64');

	if (existing) {
		const updatedXml = existing.rawXml.replace(
			/(<DataMashup\b[^>]*>)[\s\S]*?<\/DataMashup>/i,
			`${existing.openTag}${base64}</DataMashup>`,
		);
		zip.write(existing.itemPath, encodeXmlBytes(updatedXml, existing.encoding));
		return;
	}

	// Bootstrap a new customXml/item<N>.xml part matching Excel 16.0's structure.
	let idx = 1;
	while (zip.has(`customXml/item${idx}.xml`) || zip.has(`customXml/itemProps${idx}.xml`)) {
		idx++;
	}
	const itemPath = `customXml/item${idx}.xml`;
	const propsPath = `customXml/itemProps${idx}.xml`;
	const itemRelsPath = `customXml/_rels/item${idx}.xml.rels`;

	const itemXml = `<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="${DATA_MASHUP_NS}">${base64}</DataMashup>`;
	zip.write(itemPath, encodeXmlBytes(itemXml, 'utf16le-bom'));

	const propsXml =
		'<?xml version="1.0" encoding="UTF-8" standalone="no"?>\r\n'
		+ `<ds:datastoreItem ds:itemID="${makeBracedGuid()}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">`
		+ `<ds:schemaRefs><ds:schemaRef ds:uri="${DATA_MASHUP_NS}"/></ds:schemaRefs></ds:datastoreItem>`;
	zip.write(propsPath, Buffer.from(propsXml, 'utf8'));

	const itemRelsXml =
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
		+ '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
		+ `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps${idx}.xml"/>`
		+ '</Relationships>';
	zip.write(itemRelsPath, Buffer.from(itemRelsXml, 'utf8'));

	// Register Content_Types override for itemProps<N>.xml
	if (zip.has('[Content_Types].xml')) {
		let ct = zip.read('[Content_Types].xml').toString('utf8');
		const partName = `/${propsPath}`;
		if (!ct.includes(partName)) {
			const override = `<Override PartName="${partName}" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>`;
			ct = ct.replace(/<\/Types>/i, `${override}</Types>`);
			zip.write('[Content_Types].xml', Buffer.from(ct, 'utf8'));
		}
	}

	// Register relationship in xl/_rels/workbook.xml.rels (or workbook.bin.rels for .xlsb)
	const wbRelsPath = zip.has('xl/_rels/workbook.bin.rels')
		? 'xl/_rels/workbook.bin.rels'
		: 'xl/_rels/workbook.xml.rels';
	if (zip.has(wbRelsPath)) {
		let rels = zip.read(wbRelsPath).toString('utf8');
		const target = `../${itemPath}`;
		if (!rels.includes(target)) {
			const existingIds = new Set<number>();
			const idRe = /Id="rId(\d+)"/g;
			let m: RegExpExecArray | null;
			while ((m = idRe.exec(rels)) !== null) {
				existingIds.add(Number(m[1]));
			}
			let nextId = 1;
			while (existingIds.has(nextId)) { nextId++; }
			const relTag = `<Relationship Id="rId${nextId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="${target}"/>`;
			rels = rels.replace(/<\/Relationships>/i, `${relTag}</Relationships>`);
			zip.write(wbRelsPath, Buffer.from(rels, 'utf8'));
		}
	}
}

function buildSummary(
	q: ParsedSectionQuery,
	mashup: ParsedDataMashup,
	allNames: readonly string[],
): PowerQuerySummary {
	const meta = mashup.queryMetadata.get(q.name);
	const steps = extractAppliedSteps(q.formula);
	const dependencies = extractQueryDependencies(q.formula, q.name, allNames);
	return {
		name: q.name,
		...(q.description !== undefined ? { description: q.description } : {}),
		...(meta?.groupId ? { groupId: meta.groupId } : {}),
		isPrivate: meta?.isPrivate ?? !q.shared,
		isParameter: q.isParameter,
		isFunction: q.isFunction,
		fillEnabled: meta?.fillEnabled ?? false,
		fillObjectType: meta?.fillObjectType ?? 'ConnectionOnly',
		stepCount: steps.length,
		dependencies,
	};
}

/** Fast check whether an OOXML Excel buffer contains a Power Query DataMashup part. */
export function hasPowerQueryInBuffer(bytes: Buffer): boolean {
	try {
		const zip = ZipArchive.read(bytes);
		return findDataMashupPart(zip) !== undefined;
	} catch {
		return false;
	}
}

/** Fast check whether an Excel workbook on disk contains a Power Query DataMashup part. */
export function hasPowerQuery(filePath: string): boolean {
	if (!isPowerQueryExcelPath(filePath)) {
		return false;
	}
	try {
		return hasPowerQueryInBuffer(hostPlatform().readFile(filePath));
	} catch {
		return false;
	}
}

export function listPowerQueriesFromBuffer(bytes: Buffer): PowerQueryProjectListing {
	const zip = ZipArchive.read(bytes);
	const part = findDataMashupPart(zip);
	if (!part) {
		return { hasDataMashup: false, sectionName: 'Section1', queries: [], groups: [] };
	}
	const mashup = parseDataMashup(Buffer.from(part.base64, 'base64'));
	const allNames = mashup.queries.map((q) => q.name);
	return {
		hasDataMashup: true,
		sectionName: mashup.sectionName,
		queries: mashup.queries.map((q) => buildSummary(q, mashup, allNames)),
		groups: mashup.groups,
	};
}

export function listPowerQueries(filePath: string): PowerQueryProjectListing {
	if (!isPowerQueryExcelPath(filePath)) {
		return { hasDataMashup: false, sectionName: 'Section1', queries: [], groups: [] };
	}
	return listPowerQueriesFromBuffer(hostPlatform().readFile(filePath));
}

export interface PowerQueryProjectBatch extends PowerQueryProjectListing {
	formulas: Record<string, string>;
}

export function readAllPowerQueriesFromBuffer(bytes: Buffer): PowerQueryProjectBatch {
	const zip = ZipArchive.read(bytes);
	const part = findDataMashupPart(zip);
	if (!part) {
		return { hasDataMashup: false, sectionName: 'Section1', queries: [], groups: [], formulas: {} };
	}
	const mashup = parseDataMashup(Buffer.from(part.base64, 'base64'));
	const allNames = mashup.queries.map((q) => q.name);
	const formulas: Record<string, string> = {};
	for (const q of mashup.queries) {
		formulas[q.name] = q.formula;
	}
	return {
		hasDataMashup: true,
		sectionName: mashup.sectionName,
		queries: mashup.queries.map((q) => buildSummary(q, mashup, allNames)),
		groups: mashup.groups,
		formulas,
	};
}

export function readAllPowerQueries(filePath: string): PowerQueryProjectBatch {
	if (!isPowerQueryExcelPath(filePath)) {
		return { hasDataMashup: false, sectionName: 'Section1', queries: [], groups: [], formulas: {} };
	}
	return readAllPowerQueriesFromBuffer(hostPlatform().readFile(filePath));
}

export function readPowerQueryFromBuffer(bytes: Buffer, queryName: string): PowerQueryDetail {
	const zip = ZipArchive.read(bytes);
	const part = findDataMashupPart(zip);
	if (!part) {
		throw new DataMashupError('Workbook contains no Power Query DataMashup.');
	}
	const mashup = parseDataMashup(Buffer.from(part.base64, 'base64'));
	const target = mashup.queries.find((q) => q.name.toLowerCase() === queryName.toLowerCase());
	if (!target) {
		throw new DataMashupError(`Power Query "${queryName}" not found.`);
	}
	const allNames = mashup.queries.map((q) => q.name);
	const summary = buildSummary(target, mashup, allNames);
	return {
		...summary,
		formula: target.formula,
		steps: extractAppliedSteps(target.formula),
	};
}

export function readPowerQuery(filePath: string, queryName: string): PowerQueryDetail {
	return readPowerQueryFromBuffer(hostPlatform().readFile(filePath), queryName);
}

export function writePowerQueryToBuffer(
	bytes: Buffer,
	queryName: string,
	formula: string,
	options: WritePowerQueryOptions = {},
): Buffer {
	const trimmedName = queryName.trim();
	if (!trimmedName) {
		throw new DataMashupError('Query name must be non-empty.');
	}
	const zip = ZipArchive.read(bytes);
	const part = findDataMashupPart(zip);
	const mashup = part
		? parseDataMashup(Buffer.from(part.base64, 'base64'))
		: createEmptyDataMashup();

	const normalizedFormula = formula.trim();
	const existingIdx = mashup.queries.findIndex((q) => q.name.toLowerCase() === trimmedName.toLowerCase());
	const isParameter = /\bmeta\s*\[\s*[^\]]*\bIsParameterQuery\s*=\s*true\b/i.test(normalizedFormula);
	const isFunction = /^\([^)]*\)\s*(?:as\s+[A-Za-z0-9_. ]+\s*)?=>/.test(normalizedFormula);

	if (existingIdx >= 0) {
		const prev = mashup.queries[existingIdx];
		mashup.queries[existingIdx] = {
			...prev,
			formula: normalizedFormula,
			...(options.description !== undefined ? { description: options.description } : {}),
			isParameter,
			isFunction,
		};
		const meta = mashup.queryMetadata.get(prev.name) ?? {};
		if (options.groupId !== undefined) {
			if (options.groupId === null || options.groupId === '') {
				delete meta.groupId;
			} else {
				meta.groupId = options.groupId;
			}
		}
		if (options.isPrivate !== undefined) {
			meta.isPrivate = options.isPrivate;
		}
		mashup.queryMetadata.set(prev.name, meta);
	} else {
		mashup.queries.push({
			name: trimmedName,
			rawName: trimmedName,
			shared: true,
			formula: normalizedFormula,
			...(options.description !== undefined ? { description: options.description } : {}),
			isParameter,
			isFunction,
		});
		const meta = mashup.queryMetadata.get(trimmedName) ?? {};
		if (options.groupId) { meta.groupId = options.groupId; }
		if (options.isPrivate !== undefined) { meta.isPrivate = options.isPrivate; }
		mashup.queryMetadata.set(trimmedName, meta);
	}

	writeDataMashupToZip(zip, mashup, part);
	return zip.toBytes();
}

export function writePowerQuery(
	filePath: string,
	queryName: string,
	formula: string,
	options: WritePowerQueryOptions = {},
): void {
	const updated = writePowerQueryToBuffer(hostPlatform().readFile(filePath), queryName, formula, options);
	atomicWrite(filePath, updated);
}

export function renamePowerQueryInBuffer(
	bytes: Buffer,
	oldName: string,
	newName: string,
	updateReferences = true,
): Buffer {
	const trimmedNew = newName.trim();
	if (!trimmedNew) {
		throw new DataMashupError('New query name must be non-empty.');
	}
	const zip = ZipArchive.read(bytes);
	const part = findDataMashupPart(zip);
	if (!part) {
		throw new DataMashupError('Workbook contains no Power Query DataMashup.');
	}
	const mashup = parseDataMashup(Buffer.from(part.base64, 'base64'));
	const idx = mashup.queries.findIndex((q) => q.name.toLowerCase() === oldName.toLowerCase());
	if (idx < 0) {
		throw new DataMashupError(`Power Query "${oldName}" not found.`);
	}
	const conflict = mashup.queries.findIndex(
		(q, i) => i !== idx && q.name.toLowerCase() === trimmedNew.toLowerCase(),
	);
	if (conflict >= 0) {
		throw new DataMashupError(`Power Query "${trimmedNew}" already exists.`);
	}

	const actualOld = mashup.queries[idx].name;
	mashup.queries[idx] = { ...mashup.queries[idx], name: trimmedNew, rawName: trimmedNew };

	const oldMeta = mashup.queryMetadata.get(actualOld);
	if (oldMeta) {
		mashup.queryMetadata.delete(actualOld);
		mashup.queryMetadata.set(trimmedNew, oldMeta);
	}

	const encodedOld = encodeURIComponent(actualOld);
	const encodedNew = encodeURIComponent(trimmedNew);
	const sectionPrefix = `${mashup.sectionName}/`;
	for (const item of mashup.preservedMetadataItems ?? []) {
		if (item.queryName && item.queryName.toLowerCase() === actualOld.toLowerCase()) {
			item.queryName = trimmedNew;
			item.xml = item.xml.replace(
				/(<ItemPath>)([\s\S]*?)(<\/ItemPath>)/i,
				(full, open: string, pathVal: string, close: string) => {
					if (pathVal.startsWith(sectionPrefix)) {
						const rest = pathVal.slice(sectionPrefix.length);
						const slashIdx = rest.indexOf('/');
						if (slashIdx >= 0) {
							const seg = rest.slice(0, slashIdx);
							if (seg === encodedOld || seg.toLowerCase() === actualOld.toLowerCase()) {
								return `${open}${sectionPrefix}${encodedNew}${rest.slice(slashIdx)}${close}`;
							}
						}
					}
					return full;
				},
			);
		}
	}

	if (updateReferences && actualOld !== trimmedNew) {
		for (let i = 0; i < mashup.queries.length; i++) {
			if (i === idx) { continue; }
			const localSteps = new Set(extractAppliedSteps(mashup.queries[i].formula).map((s) => s.name));
			if (!localSteps.has(actualOld)) {
				mashup.queries[i] = {
					...mashup.queries[i],
					formula: renameIdentifierInMExpression(mashup.queries[i].formula, actualOld, trimmedNew),
				};
			}
		}
	}

	writeDataMashupToZip(zip, mashup, part);
	return zip.toBytes();
}

export function renamePowerQuery(
	filePath: string,
	oldName: string,
	newName: string,
	updateReferences = true,
): void {
	const updated = renamePowerQueryInBuffer(hostPlatform().readFile(filePath), oldName, newName, updateReferences);
	atomicWrite(filePath, updated);
}

export function deletePowerQueryFromBuffer(bytes: Buffer, queryName: string): Buffer {
	const zip = ZipArchive.read(bytes);
	const part = findDataMashupPart(zip);
	if (!part) {
		throw new DataMashupError('Workbook contains no Power Query DataMashup.');
	}
	const mashup = parseDataMashup(Buffer.from(part.base64, 'base64'));
	const idx = mashup.queries.findIndex((q) => q.name.toLowerCase() === queryName.toLowerCase());
	if (idx < 0) {
		throw new DataMashupError(`Power Query "${queryName}" not found.`);
	}
	const actualName = mashup.queries[idx].name;
	mashup.queries.splice(idx, 1);
	mashup.queryMetadata.delete(actualName);

	writeDataMashupToZip(zip, mashup, part);
	return zip.toBytes();
}

export function deletePowerQuery(filePath: string, queryName: string): void {
	const updated = deletePowerQueryFromBuffer(hostPlatform().readFile(filePath), queryName);
	atomicWrite(filePath, updated);
}

export function managePowerQueryGroupInBuffer(
	bytes: Buffer,
	action: 'upsert' | 'delete',
	group: { id?: string; name?: string; description?: string; parentId?: string | null },
): { buffer: Buffer; groups: PowerQueryGroup[] } {
	const zip = ZipArchive.read(bytes);
	const part = findDataMashupPart(zip);
	const mashup = part
		? parseDataMashup(Buffer.from(part.base64, 'base64'))
		: createEmptyDataMashup();

	if (action === 'delete') {
		if (!group.id) {
			throw new DataMashupError('Group id is required to delete a group.');
		}
		const target = mashup.groups.find((g) => g.id === group.id);
		const inheritedParentId = target?.parentId;
		mashup.groups = mashup.groups
			.filter((g) => g.id !== group.id)
			.map((g) => {
				if (g.parentId !== group.id) {
					return g;
				}
				const next = { ...g };
				if (inheritedParentId && inheritedParentId !== g.id) {
					next.parentId = inheritedParentId;
				} else {
					delete next.parentId;
				}
				return next;
			});
		for (const meta of mashup.queryMetadata.values()) {
			if (meta.groupId === group.id) {
				delete meta.groupId;
			}
		}
	} else {
		const name = group.name?.trim();
		if (!name) {
			throw new DataMashupError('Group name must be non-empty.');
		}
		const id = group.id?.trim() || makeBracedGuid().slice(1, -1).toLowerCase();
		const existingIdx = mashup.groups.findIndex((g) => g.id === id);
		const existing = existingIdx >= 0 ? mashup.groups[existingIdx] : undefined;
		const resolvedParentId = group.parentId === undefined
			? existing?.parentId
			: (group.parentId && group.parentId !== id ? group.parentId : undefined);
		const entry: PowerQueryGroup = {
			id,
			name,
			...(group.description !== undefined
				? { description: group.description }
				: (existing?.description !== undefined ? { description: existing.description } : {})),
			order: existing ? existing.order : mashup.groups.length,
			...(resolvedParentId ? { parentId: resolvedParentId } : {}),
			...(existing?.extraFields ? { extraFields: existing.extraFields } : {}),
		};
		if (existingIdx >= 0) {
			mashup.groups[existingIdx] = entry;
		} else {
			mashup.groups.push(entry);
		}
	}

	writeDataMashupToZip(zip, mashup, part);
	return { buffer: zip.toBytes(), groups: mashup.groups };
}

export function managePowerQueryGroup(
	filePath: string,
	action: 'upsert' | 'delete',
	group: { id?: string; name?: string; description?: string; parentId?: string | null },
): PowerQueryGroup[] {
	const res = managePowerQueryGroupInBuffer(hostPlatform().readFile(filePath), action, group);
	atomicWrite(filePath, res.buffer);
	return res.groups;
}
