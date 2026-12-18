// [MS-QDEFF] Excel DataMashup binary stream parser and serializer.
//
// Layout of the base64-decoded payload inside `customXml/item<N>.xml`:
//   uint32 LE  Version (0)
//   uint32 LE  PackagePartsLength
//   bytes      PackageParts (OPC ZIP containing Formulas/Section1.m, Config/Package.xml, [Content_Types].xml)
//   uint32 LE  PermissionsLength
//   bytes      Permissions (UTF-8 XML with BOM: <PermissionList>...</PermissionList>)
//   uint32 LE  MetadataLength
//   bytes      Metadata:
//                uint32 LE  MetadataVersion (0)
//                uint32 LE  MetadataXmlLength
//                bytes      MetadataXml (UTF-8 XML with BOM: <LocalPackageMetadataFile>...</LocalPackageMetadataFile>)
//                bytes      MetadataContent (optional trailing bytes inside Metadata, preserved verbatim)
//   bytes      PermissionBindings (optional trailing bytes after Metadata, preserved verbatim)

import { ZipArchive } from '../zip';
import {
	parseSection1,
	serializeSection1,
	type ParsedSectionQuery,
} from './sectionParser';

export const DATA_MASHUP_NS = 'http://schemas.microsoft.com/DataMashup';
export const DATA_MASHUP_TEMP_NS = 'http://schemas.microsoft.com/DataMashup/TempSerialNumber';

export class DataMashupError extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'DataMashupError';
	}
}

export interface PowerQueryGroup {
	id: string;
	name: string;
	description?: string;
	order?: number;
	/** Parent group id for nested Power Query subgroups (`ParentId` / `ParentGroupId`). */
	parentId?: string;
	/** Any additional properties on the QueryGroups JSON entry preserved verbatim on writeback. */
	extraFields?: Record<string, unknown>;
}

export interface PowerQueryMetadataEntry {
	queryId?: string;
	groupId?: string;
	isPrivate?: boolean;
	fillEnabled?: boolean;
	fillObjectType?: string;
	fillToDataModelEnabled?: boolean;
	resultType?: string;
	/** Additional StableEntries (load target, RelationshipInfoContainer, etc.) preserved verbatim. */
	extraEntries?: Map<string, string>;
}

export interface ParsedDataMashup {
	version: number;
	packageZip: ZipArchive;
	sectionName: string;
	sectionMetadataRaw?: string;
	queries: ParsedSectionQuery[];
	permissions: Buffer;
	metadataVersion: number;
	metadataXml: string;
	metadataHasBom: boolean;
	metadataContent: Buffer;
	permissionBindings: Buffer;
	groups: PowerQueryGroup[];
	queryMetadata: Map<string, PowerQueryMetadataEntry>;
	/** Extra StableEntries on `AllFormulas` (e.g. FastCombine) preserved verbatim. */
	allFormulasExtraEntries?: Map<string, string>;
	/** Preserved non-query `<Item>` blocks (step-level items, etc.) keyed by query name or `''`. */
	preservedMetadataItems?: Array<{ queryName?: string; xml: string }>;
}

const UTF8_BOM = Buffer.from([0xef, 0xbb, 0xbf]);

const DEFAULT_PACKAGE_XML =
	'<?xml version="1.0" encoding="utf-8"?>'
	+ '<Package xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
	+ '<Version>2.160.729.0</Version><MinVersion>2.21.0.0</MinVersion><Culture>en-US</Culture></Package>';

const DEFAULT_CONTENT_TYPES_XML =
	'<?xml version="1.0" encoding="utf-8"?>'
	+ '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
	+ '<Default Extension="xml" ContentType="text/xml" />'
	+ '<Default Extension="m" ContentType="application/x-ms-m" /></Types>';

const DEFAULT_PERMISSIONS_XML =
	'<?xml version="1.0" encoding="utf-8"?>'
	+ '<PermissionList xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
	+ '<CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled></PermissionList>';

const DEFAULT_METADATA_XML =
	'<?xml version="1.0" encoding="utf-8"?>'
	+ '<LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
	+ '<Items><Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation><StableEntries /></Item></Items>'
	+ '</LocalPackageMetadataFile>';

function xmlEscapeAttr(value: string): string {
	return value
		.replace(/&/g, '&amp;')
		.replace(/"/g, '&quot;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;');
}

function xmlUnescape(value: string): string {
	return value
		.replace(/&quot;/g, '"')
		.replace(/&lt;/g, '<')
		.replace(/&gt;/g, '>')
		.replace(/&apos;/g, "'")
		.replace(/&amp;/g, '&');
}

function parseStableEntries(xml: string): Map<string, string> {
	const map = new Map<string, string>();
	const tagRe = /<Entry\b([^>]*)\/?>/g;
	let m: RegExpExecArray | null;
	while ((m = tagRe.exec(xml)) !== null) {
		const attrs = m[1];
		const typeMatch = /\bType="([^"]*)"/.exec(attrs);
		const valMatch = /\bValue="([^"]*)"/.exec(attrs);
		if (typeMatch && valMatch) {
			map.set(xmlUnescape(typeMatch[1]), xmlUnescape(valMatch[1]));
		}
	}
	return map;
}

function decodeMashupTypedValue(raw: string): string {
	// Excel prefixes StableEntries values with a 1-char type tag: `s` = string, `l` = int/bool (`l0`/`l1`), `d` = date.
	return raw.length > 0 ? raw.slice(1) : '';
}

const KNOWN_QUERY_META_KEYS = new Set([
	'IsPrivate', 'FillEnabled', 'FillObjectType', 'FillToDataModelEnabled',
	'QueryID', 'QueryGroupId', 'ResultType',
]);

function parseMetadataXml(xml: string, sectionName: string): {
	groups: PowerQueryGroup[];
	queryMetadata: Map<string, PowerQueryMetadataEntry>;
	allFormulasExtraEntries: Map<string, string>;
	preservedMetadataItems: Array<{ queryName?: string; xml: string }>;
} {
	const groups: PowerQueryGroup[] = [];
	const queryMetadata = new Map<string, PowerQueryMetadataEntry>();
	const allFormulasExtraEntries = new Map<string, string>();
	const preservedMetadataItems: Array<{ queryName?: string; xml: string }> = [];

	const itemRe = /<Item>([\s\S]*?)<\/Item>/g;
	let m: RegExpExecArray | null;
	while ((m = itemRe.exec(xml)) !== null) {
		const fullItem = m[0];
		const block = m[1];
		const typeMatch = /<ItemType>([^<]*)<\/ItemType>/.exec(block);
		const pathMatch = /<ItemPath>([^<]*)<\/ItemPath>/.exec(block);
		const itemType = typeMatch ? xmlUnescape(typeMatch[1]) : '';
		const itemPath = pathMatch ? xmlUnescape(pathMatch[1]) : '';
		const entries = parseStableEntries(block);

		if (itemType === 'AllFormulas') {
			for (const [k, v] of entries) {
				if (k !== 'QueryGroups') {
					allFormulasExtraEntries.set(k, v);
				}
			}
			const groupsRaw = entries.get('QueryGroups');
			if (groupsRaw && groupsRaw.startsWith('s')) {
				try {
					const parsed = JSON.parse(groupsRaw.slice(1));
					if (Array.isArray(parsed)) {
						const KNOWN_GROUP_KEYS = new Set(['Id', 'Name', 'Description', 'Order', 'ParentId', 'ParentGroupId']);
						for (const g of parsed) {
							if (g && typeof g === 'object' && typeof g.Id === 'string' && typeof g.Name === 'string') {
								const rawParent = typeof g.ParentId === 'string' && g.ParentId
									? g.ParentId
									: (typeof g.ParentGroupId === 'string' && g.ParentGroupId ? g.ParentGroupId : undefined);
								const extraFields: Record<string, unknown> = {};
								for (const [key, val] of Object.entries(g as Record<string, unknown>)) {
									if (!KNOWN_GROUP_KEYS.has(key)) {
										extraFields[key] = val;
									}
								}
								groups.push({
									id: g.Id,
									name: g.Name,
									...(typeof g.Description === 'string' ? { description: g.Description } : {}),
									...(typeof g.Order === 'number' ? { order: g.Order } : {}),
									...(rawParent ? { parentId: rawParent } : {}),
									...(Object.keys(extraFields).length > 0 ? { extraFields } : {}),
								});
							}
						}
					}
				} catch {
					// Ignore malformed group JSON
				}
			}
			continue;
		}

		if (itemType === 'Formula' && itemPath.startsWith(`${sectionName}/`)) {
			const rest = itemPath.slice(sectionName.length + 1);
			if (!rest) {
				preservedMetadataItems.push({ xml: fullItem });
				continue;
			}
			const slashIdx = rest.indexOf('/');
			if (slashIdx >= 0) {
				// Step-level metadata item (e.g. `Section1/SalesData/Source`): preserve verbatim while query exists.
				preservedMetadataItems.push({
					queryName: decodeURIComponentSafe(rest.slice(0, slashIdx)),
					xml: fullItem,
				});
				continue;
			}
			const queryName = decodeURIComponentSafe(rest);
			const meta: PowerQueryMetadataEntry = {};
			const qid = entries.get('QueryID');
			if (qid) { meta.queryId = decodeMashupTypedValue(qid); }
			const gid = entries.get('QueryGroupId');
			if (gid) { meta.groupId = decodeMashupTypedValue(gid); }
			const priv = entries.get('IsPrivate');
			if (priv) { meta.isPrivate = decodeMashupTypedValue(priv) === '1'; }
			const fill = entries.get('FillEnabled');
			if (fill) { meta.fillEnabled = decodeMashupTypedValue(fill) === '1'; }
			const fillType = entries.get('FillObjectType');
			if (fillType) { meta.fillObjectType = decodeMashupTypedValue(fillType); }
			const model = entries.get('FillToDataModelEnabled');
			if (model) { meta.fillToDataModelEnabled = decodeMashupTypedValue(model) === '1'; }
			const resType = entries.get('ResultType');
			if (resType) { meta.resultType = decodeMashupTypedValue(resType); }
			const extra = new Map<string, string>();
			for (const [k, v] of entries) {
				if (!KNOWN_QUERY_META_KEYS.has(k)) {
					extra.set(k, v);
				}
			}
			if (extra.size > 0) { meta.extraEntries = extra; }
			queryMetadata.set(queryName, meta);
			continue;
		}

		preservedMetadataItems.push({ xml: fullItem });
	}
	return { groups, queryMetadata, allFormulasExtraEntries, preservedMetadataItems };
}

function decodeURIComponentSafe(value: string): string {
	try {
		return decodeURIComponent(value);
	} catch {
		return value;
	}
}

function encodeItemPathSegment(name: string): string {
	return encodeURIComponent(name);
}

function makeUuid(): string {
	// Deterministic-free RFC4122 v4-like UUID without requiring node:crypto (web-safe).
	const hex = '0123456789abcdef';
	let out = '';
	for (let i = 0; i < 36; i++) {
		if (i === 8 || i === 13 || i === 18 || i === 23) {
			out += '-';
		} else if (i === 14) {
			out += '4';
		} else if (i === 19) {
			out += hex[(Math.floor(Math.random() * 4) + 8)];
		} else {
			out += hex[Math.floor(Math.random() * 16)];
		}
	}
	return out;
}

/**
 * Rebuilds `LocalPackageMetadataFile` XML from the current queries, groups,
 * and per-query metadata entries.
 */
function buildMetadataXml(
	sectionName: string,
	queries: readonly ParsedSectionQuery[],
	groups: readonly PowerQueryGroup[],
	queryMetadata: ReadonlyMap<string, PowerQueryMetadataEntry>,
	allFormulasExtraEntries?: ReadonlyMap<string, string>,
	preservedMetadataItems?: ReadonlyArray<{ queryName?: string; xml: string }>,
): string {
	const items: string[] = [];
	const allEntries: string[] = [];
	if (allFormulasExtraEntries) {
		for (const [k, v] of allFormulasExtraEntries) {
			allEntries.push(`<Entry Type="${xmlEscapeAttr(k)}" Value="${xmlEscapeAttr(v)}" />`);
		}
	}
	if (groups.length > 0) {
		const json = JSON.stringify(groups.map((g, idx) => ({
			...(g.extraFields ?? {}),
			Id: g.id,
			Name: g.name,
			Description: g.description ?? '',
			Order: g.order ?? idx,
			...(g.parentId ? { ParentId: g.parentId } : {}),
		})));
		allEntries.push(`<Entry Type="QueryGroups" Value="${xmlEscapeAttr('s' + json)}" />`);
	}
	items.push(
		'<Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation>'
		+ (allEntries.length > 0 ? `<StableEntries>${allEntries.join('')}</StableEntries>` : '<StableEntries />')
		+ '</Item>',
	);

	const activeQueryNames = new Set(queries.map((q) => q.name.toLowerCase()));
	for (const q of queries) {
		const meta = queryMetadata.get(q.name) ?? {};
		const queryId = meta.queryId || makeUuid();
		const stable: string[] = [
			`<Entry Type="IsPrivate" Value="${meta.isPrivate ? 'l1' : 'l0'}" />`,
			`<Entry Type="FillEnabled" Value="${meta.fillEnabled ? 'l1' : 'l0'}" />`,
			`<Entry Type="FillObjectType" Value="${xmlEscapeAttr('s' + (meta.fillObjectType ?? 'ConnectionOnly'))}" />`,
			`<Entry Type="FillToDataModelEnabled" Value="${meta.fillToDataModelEnabled ? 'l1' : 'l0'}" />`,
			`<Entry Type="QueryID" Value="${xmlEscapeAttr('s' + queryId)}" />`,
		];
		if (meta.groupId) {
			stable.push(`<Entry Type="QueryGroupId" Value="${xmlEscapeAttr('s' + meta.groupId)}" />`);
		}
		if (meta.resultType) {
			stable.push(`<Entry Type="ResultType" Value="${xmlEscapeAttr('s' + meta.resultType)}" />`);
		}
		if (meta.extraEntries) {
			for (const [k, v] of meta.extraEntries) {
				stable.push(`<Entry Type="${xmlEscapeAttr(k)}" Value="${xmlEscapeAttr(v)}" />`);
			}
		}
		const itemPath = `${sectionName}/${encodeItemPathSegment(q.name)}`;
		items.push(
			`<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>${xmlEscapeAttr(itemPath)}</ItemPath></ItemLocation>`
			+ `<StableEntries>${stable.join('')}</StableEntries></Item>`,
		);
	}

	if (preservedMetadataItems) {
		for (const kept of preservedMetadataItems) {
			if (!kept.queryName || activeQueryNames.has(kept.queryName.toLowerCase())) {
				items.push(kept.xml);
			}
		}
	}

	return '<?xml version="1.0" encoding="utf-8"?>'
		+ '<LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
		+ `<Items>${items.join('')}</Items></LocalPackageMetadataFile>`;
}

/** Creates an empty, Excel-valid DataMashup structure ready to accept new queries. */
export function createEmptyDataMashup(): ParsedDataMashup {
	const packageZip = new ZipArchive();
	packageZip.write('Config/Package.xml', Buffer.from(DEFAULT_PACKAGE_XML, 'utf8'));
	packageZip.write('[Content_Types].xml', Buffer.from(DEFAULT_CONTENT_TYPES_XML, 'utf8'));
	packageZip.write('Formulas/Section1.m', Buffer.from('section Section1;\r\n', 'utf8'));

	return {
		version: 0,
		packageZip,
		sectionName: 'Section1',
		queries: [],
		permissions: Buffer.concat([UTF8_BOM, Buffer.from(DEFAULT_PERMISSIONS_XML, 'utf8')]),
		metadataVersion: 0,
		metadataXml: DEFAULT_METADATA_XML,
		metadataHasBom: true,
		metadataContent: Buffer.alloc(0),
		permissionBindings: Buffer.alloc(0),
		groups: [],
		queryMetadata: new Map(),
	};
}

/** Parses a raw binary DataMashup buffer (base64-decoded from `customXml/item*.xml`). */
export function parseDataMashup(bytes: Buffer): ParsedDataMashup {
	if (bytes.length < 16) {
		throw new DataMashupError(`DataMashup stream too short (${bytes.length} bytes).`);
	}
	let pos = 0;
	const version = bytes.readUInt32LE(pos); pos += 4;
	const pkgLen = bytes.readUInt32LE(pos); pos += 4;
	if (pos + pkgLen > bytes.length) {
		throw new DataMashupError('DataMashup PackageParts truncated.');
	}
	const pkgBytes = bytes.subarray(pos, pos + pkgLen); pos += pkgLen;

	if (pos + 4 > bytes.length) {
		throw new DataMashupError('DataMashup Permissions length missing.');
	}
	const permLen = bytes.readUInt32LE(pos); pos += 4;
	if (pos + permLen > bytes.length) {
		throw new DataMashupError('DataMashup Permissions truncated.');
	}
	const permissions = Buffer.from(bytes.subarray(pos, pos + permLen)); pos += permLen;

	if (pos + 4 > bytes.length) {
		throw new DataMashupError('DataMashup Metadata length missing.');
	}
	const metaLen = bytes.readUInt32LE(pos); pos += 4;
	if (pos + metaLen > bytes.length) {
		throw new DataMashupError('DataMashup Metadata truncated.');
	}
	const metaBytes = bytes.subarray(pos, pos + metaLen); pos += metaLen;
	const permissionBindings = Buffer.from(bytes.subarray(pos));

	const packageZip = ZipArchive.read(Buffer.from(pkgBytes));
	const sectionEntry = packageZip.names().find((n) => /^Formulas\/[^/]+\.m$/i.test(n)) ?? 'Formulas/Section1.m';
	const sectionText = packageZip.has(sectionEntry)
		? packageZip.read(sectionEntry).toString('utf8')
		: 'section Section1;\r\n';
	const parsedSection = parseSection1(sectionText);

	let metadataVersion = 0;
	let metadataXml = DEFAULT_METADATA_XML;
	let metadataHasBom = true;
	let metadataContent = Buffer.alloc(0);
	if (metaBytes.length >= 8) {
		metadataVersion = metaBytes.readUInt32LE(0);
		const xmlLen = metaBytes.readUInt32LE(4);
		if (8 + xmlLen <= metaBytes.length) {
			const xmlSlice = metaBytes.subarray(8, 8 + xmlLen);
			metadataHasBom = xmlSlice.length >= 3 && xmlSlice[0] === 0xef && xmlSlice[1] === 0xbb && xmlSlice[2] === 0xbf;
			metadataXml = (metadataHasBom ? xmlSlice.subarray(3) : xmlSlice).toString('utf8');
			metadataContent = Buffer.from(metaBytes.subarray(8 + xmlLen));
		}
	}

	const { groups, queryMetadata, allFormulasExtraEntries, preservedMetadataItems } = parseMetadataXml(metadataXml, parsedSection.sectionName);

	return {
		version,
		packageZip,
		sectionName: parsedSection.sectionName,
		...(parsedSection.sectionMetadataRaw !== undefined ? { sectionMetadataRaw: parsedSection.sectionMetadataRaw } : {}),
		queries: parsedSection.queries,
		permissions,
		metadataVersion,
		metadataXml,
		metadataHasBom,
		metadataContent,
		permissionBindings,
		groups,
		queryMetadata,
		allFormulasExtraEntries,
		preservedMetadataItems,
	};
}

/** Serializes a `ParsedDataMashup` back into a binary DataMashup buffer. */
export function serializeDataMashup(mashup: ParsedDataMashup): Buffer {
	const sectionText = serializeSection1(mashup.queries, mashup.sectionName, mashup.sectionMetadataRaw);
	const sectionEntry = mashup.packageZip.names().find((n) => /^Formulas\/[^/]+\.m$/i.test(n)) ?? 'Formulas/Section1.m';
	mashup.packageZip.write(sectionEntry, Buffer.from(sectionText, 'utf8'));
	if (!mashup.packageZip.has('Config/Package.xml')) {
		mashup.packageZip.write('Config/Package.xml', Buffer.from(DEFAULT_PACKAGE_XML, 'utf8'));
	}
	if (!mashup.packageZip.has('[Content_Types].xml')) {
		mashup.packageZip.write('[Content_Types].xml', Buffer.from(DEFAULT_CONTENT_TYPES_XML, 'utf8'));
	}
	const pkgBytes = mashup.packageZip.toBytes();

	const updatedMetaXml = buildMetadataXml(
		mashup.sectionName,
		mashup.queries,
		mashup.groups,
		mashup.queryMetadata,
		mashup.allFormulasExtraEntries,
		mashup.preservedMetadataItems,
	);
	const metaXmlBytes = mashup.metadataHasBom
		? Buffer.concat([UTF8_BOM, Buffer.from(updatedMetaXml, 'utf8')])
		: Buffer.from(updatedMetaXml, 'utf8');

	const metaHeader = Buffer.alloc(8);
	metaHeader.writeUInt32LE(mashup.metadataVersion >>> 0, 0);
	metaHeader.writeUInt32LE(metaXmlBytes.length >>> 0, 4);
	const metaBytes = Buffer.concat([metaHeader, metaXmlBytes, mashup.metadataContent]);

	const u32 = (n: number): Buffer => {
		const b = Buffer.alloc(4);
		b.writeUInt32LE(n >>> 0, 0);
		return b;
	};

	return Buffer.concat([
		u32(mashup.version),
		u32(pkgBytes.length),
		pkgBytes,
		u32(mashup.permissions.length),
		mashup.permissions,
		u32(metaBytes.length),
		metaBytes,
		mashup.permissionBindings,
	]);
}
