// XML, A1-reference, dynamic-array metadata, cell-scan, write-splice, and date
// helpers for OOXML worksheet access (`src/vba/xlsx.ts`).

import {
	MAX_COLUMN,
	MAX_ROW,
	columnToIndex,
	indexToColumn,
	shiftFormula,
} from './xlsxFormula';

export class XlsxError extends Error {}

export type CellValue = string | number | boolean | null;

// ---------------------------------------------------------------- XML helpers

interface Tag {
	name: string;
	attrs: Record<string, string>;
	selfClosing: boolean;
	start: number;
	end: number;
}

/** Scan the next element tag at or after `from`, honouring quoted attributes. */
export function nextTag(xml: string, from: number): Tag | undefined {
	let i = xml.indexOf('<', from);
	while (i >= 0) {
		const c = xml[i + 1];
		if (c === '?' || c === '!') {
			i = xml.indexOf('<', i + 1);
			continue;
		}
		break;
	}
	if (i < 0) { return undefined; }
	let j = i + 1;
	let quote: string | undefined;
	while (j < xml.length) {
		const ch = xml[j];
		if (quote) {
			if (ch === quote) { quote = undefined; }
		} else if (ch === '"' || ch === "'") {
			quote = ch;
		} else if (ch === '>') {
			break;
		}
		j++;
	}
	const inner = xml.slice(i + 1, j);
	const selfClosing = inner.endsWith('/');
	const body = selfClosing ? inner.slice(0, -1) : inner;
	const nameMatch = /^\/?([\w:.-]+)/.exec(body);
	const name = nameMatch ? nameMatch[1] : '';
	const attrs: Record<string, string> = {};
	const attrRe = /([\w:.-]+)\s*=\s*("([^"]*)"|'([^']*)')/g;
	let m: RegExpExecArray | null;
	while ((m = attrRe.exec(body)) !== null) {
		attrs[m[1]] = decodeXmlText(m[3] ?? m[4] ?? '');
	}
	return { name: body.startsWith('/') ? `/${name}` : name, attrs, selfClosing, start: i, end: j + 1 };
}

export function decodeXmlText(text: string): string {
	// XML line-ending normalization ([XML] 2.11) happens before entity
	// expansion, so a literal CRLF in the file becomes LF while an explicit
	// &#13; character reference survives as CR.
	const normalized = text.includes('\r') ? text.replace(/\r\n?/g, '\n') : text;
	if (!normalized.includes('&')) { return normalized; }
	return normalized
		.replace(/&lt;/g, '<')
		.replace(/&gt;/g, '>')
		.replace(/&quot;/g, '"')
		.replace(/&apos;/g, "'")
		.replace(/&#x([0-9a-fA-F]+);/g, (m, h: string) => {
			const cp = parseInt(h, 16);
			return Number.isInteger(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : m;
		})
		.replace(/&#(\d+);/g, (m, d: string) => {
			const cp = Number(d);
			return Number.isInteger(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : m;
		})
		.replace(/&amp;/g, '&');
}

function encodeXmlText(text: string): string {
	return text
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		// Control characters are illegal in XML 1.0; Excel drops them too.
		.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
}

function encodeXmlAttr(text: string): string {
	return encodeXmlText(text).replace(/"/g, '&quot;');
}

// ------------------------------------------------------------ A1 conversions

export function parseCellRef(ref: string): { row: number; col: number } {
	const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref.trim());
	const row = m ? Number(m[2]) : 0;
	const col = m ? columnToIndex(m[1]) : 0;
	if (row < 1 || row > MAX_ROW || col > MAX_COLUMN) {
		throw new XlsxError(`Invalid cell reference '${ref}': expected A1 notation within A1:XFD1048576, such as 'B3'.`);
	}
	return { row, col };
}

export function parseRangeRef(ref: string): { r1: number; c1: number; r2: number; c2: number } {
	const cleaned = ref.trim().replace(/^.*!/, '');
	const [a, b] = cleaned.split(':');
	const start = parseCellRef(a);
	const end = b ? parseCellRef(b) : start;
	return {
		r1: Math.min(start.row, end.row), c1: Math.min(start.col, end.col),
		r2: Math.max(start.row, end.row), c2: Math.max(start.col, end.col),
	};
}

// ------------------------------------------------------ dynamic array metadata
//
// A formula that can spill is marked by its cell's `cm` attribute, a 1-based
// index into the cellMetadata of xl/metadata.xml. The entry there points at an
// XLDAPR metadata type and a futureMetadata block with fDynamic="1". The XML
// below is what Excel 16 writes.

export const SHEET_METADATA_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata';
export const SHEET_METADATA_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml';
const DYNAMIC_ARRAY_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';
export const EMPTY_METADATA = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
	+ '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"></metadata>';
const DYNAMIC_ARRAY_TYPE = '<metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" '
	+ 'pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" '
	+ 'coerce="1" cellMeta="1"/>';
const DYNAMIC_ARRAY_BLOCK = '<bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
	+ '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>';

function blocks(xml: string): string[] {
	return [...xml.matchAll(/<bk\b[^>]*>([\s\S]*?)<\/bk>/g)].map((m) => m[1]);
}

function metadataTypeIndex(xml: string): number {
	return [...xml.matchAll(/<metadataType\b[^>]*?\bname="([^"]*)"/g)].map((m) => m[1]).indexOf('XLDAPR') + 1;
}

function dynamicArrayFuture(xml: string): RegExpExecArray | null {
	return /<futureMetadata\b[^>]*\bname="XLDAPR"[^>]*>([\s\S]*?)<\/futureMetadata>/.exec(xml);
}

/** The 1-based cellMetadata indexes that mark a dynamic array formula. */
export function dynamicArrayIndexes(xml: string): Set<number> {
	const type = metadataTypeIndex(xml);
	const dynamic = blocks(dynamicArrayFuture(xml)?.[1] ?? '').map((bk) => /\bfDynamic="(?:1|true)"/.test(bk));
	const cells = /<cellMetadata\b[^>]*>([\s\S]*?)<\/cellMetadata>/.exec(xml)?.[1] ?? '';
	const out = new Set<number>();
	blocks(cells).forEach((bk, i) => {
		const t = Number(/\bt="(\d+)"/.exec(bk)?.[1]);
		const v = Number(/\bv="(\d+)"/.exec(bk)?.[1]);
		if (type > 0 && t === type && dynamic[v]) {
			out.add(i + 1);
		}
	});
	return out;
}

function withCount(xml: string, element: string, count: number): string {
	return xml.replace(new RegExp(`<${element}\\b[^>]*>`), (tag) => (/\bcount="\d*"/.test(tag)
		? tag.replace(/\bcount="\d*"/, `count="${count}"`)
		: tag.replace(new RegExp(`^<${element}\\b`), `<${element} count="${count}"`)));
}

/**
 * Insert `text` after the last of the root's children named in `elements`;
 * the children's order is fixed by the schema.
 */
function insertAfter(xml: string, elements: string[], text: string): string {
	const at = Math.max(...elements.map((name) => {
		const close = xml.lastIndexOf(`</${name}>`);
		return close < 0 ? -1 : close + name.length + 3;
	}));
	return at < 0 ? xml : `${xml.slice(0, at)}${text}${xml.slice(at)}`;
}

/**
 * Metadata XML with an entry marking dynamic array formulas, and the
 * cellMetadata index of that entry. Existing entries are reused.
 */
export function withDynamicArrayMetadata(original: string): { xml: string; index: number } {
	const existing = [...dynamicArrayIndexes(original)];
	if (existing.length > 0) {
		return { xml: original, index: Math.min(...existing) };
	}
	let xml = original.includes(DYNAMIC_ARRAY_NAMESPACE)
		? original
		: original.replace(/<metadata\b/, `<metadata xmlns:xda="${DYNAMIC_ARRAY_NAMESPACE}"`);

	let type = metadataTypeIndex(xml);
	if (type === 0) {
		if (!/<metadataTypes\b/.test(xml)) {
			xml = xml.replace(/(<metadata\b[^>]*>)/, '$1<metadataTypes count="0"></metadataTypes>');
		}
		type = [...xml.matchAll(/<metadataType\b/g)].length + 1;
		xml = withCount(xml.replace(/<\/metadataTypes>/, `${DYNAMIC_ARRAY_TYPE}</metadataTypes>`), 'metadataTypes', type);
	}

	let future = dynamicArrayFuture(xml);
	if (!future) {
		xml = insertAfter(xml, ['metadataTypes', 'metadataStrings', 'mdxMetadata', 'futureMetadata'],
			'<futureMetadata name="XLDAPR" count="0"></futureMetadata>');
		future = dynamicArrayFuture(xml)!;
	}
	let value = blocks(future[1]).findIndex((bk) => /\bfDynamic="(?:1|true)"/.test(bk));
	if (value < 0) {
		value = blocks(future[1]).length;
		const replaced = future[0].replace(/<\/futureMetadata>$/, `${DYNAMIC_ARRAY_BLOCK}</futureMetadata>`)
			.replace(/\bcount="\d*"/, `count="${value + 1}"`);
		xml = xml.replace(future[0], replaced);
	}

	const entry = `<bk><rc t="${type}" v="${value}"/></bk>`;
	if (!/<cellMetadata\b/.test(xml)) {
		xml = insertAfter(xml, ['metadataTypes', 'metadataStrings', 'mdxMetadata', 'futureMetadata'],
			'<cellMetadata count="0"></cellMetadata>');
	}
	const cells = /<cellMetadata\b[^>]*>([\s\S]*?)<\/cellMetadata>/.exec(xml)!;
	const index = blocks(cells[1]).length + 1;
	xml = withCount(xml.replace(/<\/cellMetadata>/, `${entry}</cellMetadata>`), 'cellMetadata', index);
	return { xml, index };
}

// ---------------------------------------------------------------- cell scan

export interface RawCell {
	ref: string;
	row: number;
	col: number;
	/** The cell element exactly as the sheet has it. */
	xml: string;
	type?: string;
	style?: number;
	value?: string;
	/** Whether the cell has an <f> element, even one naming only a shared group. */
	hasFormula: boolean;
	formula?: string;
	/** The <f> element's kind (shared, array, dataTable) and the range it covers. */
	formulaType?: string;
	formulaRef?: string;
	/** The cell metadata index (`cm`) that marks a dynamic array formula. */
	cellMetadata?: number;
	inlineText?: string;
	/** Group id of a shared formula (`<f t="shared" si="N"/>`). */
	sharedIndex?: number;
}

interface SharedFormula {
	formula: string;
	row: number;
	col: number;
}

/** Master cell of each shared-formula group, keyed by group id. */
export function collectSharedFormulas(xml: string): Map<number, SharedFormula> {
	const out = new Map<number, SharedFormula>();
	for (const cell of iterateCells(xml)) {
		if (cell.sharedIndex !== undefined && cell.formula !== undefined && !out.has(cell.sharedIndex)) {
			out.set(cell.sharedIndex, { formula: cell.formula, row: cell.row, col: cell.col });
		}
	}
	return out;
}

/** A shared formula's text for one of the group's cells, from the master's. */
export function translateSharedFormula(shared: Map<number, SharedFormula>, cell: RawCell): string | undefined {
	const master = cell.sharedIndex === undefined ? undefined : shared.get(cell.sharedIndex);
	return master && shiftFormula(master.formula, cell.row - master.row, cell.col - master.col);
}

export function* iterateCells(xml: string): Generator<RawCell> {
	const cellRe = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g;
	let m: RegExpExecArray | null;
	while ((m = cellRe.exec(xml)) !== null) {
		const attrText = m[1];
		const body = m[3] ?? '';
		const ref = /\br\s*=\s*"([^"]*)"/.exec(attrText)?.[1];
		if (!ref) { continue; }
		let pos: { row: number; col: number };
		try { pos = parseCellRef(ref); } catch { continue; }
		const type = /\bt\s*=\s*"([^"]*)"/.exec(attrText)?.[1];
		const styleRaw = /\bs\s*=\s*"([^"]*)"/.exec(attrText)?.[1];
		const value = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(body)?.[1];
		const fTag = /<f\b([^>]*?)(\/>|>([\s\S]*?)<\/f>)/.exec(body);
		const formulaText = fTag?.[3];
		const formula = formulaText === undefined || formulaText === '' ? undefined : formulaText;
		const sharedRaw = fTag ? /\bsi\s*=\s*"(\d+)"/.exec(fTag[1])?.[1] : undefined;
		const cellMetadataRaw = /\bcm\s*=\s*"(\d+)"/.exec(attrText)?.[1];
		const inline = /<is\b[^>]*>([\s\S]*?)<\/is>/.exec(body)?.[1];
		let inlineText: string | undefined;
		if (inline !== undefined) {
			inlineText = '';
			const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
			let t: RegExpExecArray | null;
			while ((t = tRe.exec(inline)) !== null) {
				inlineText += decodeXmlText(t[1]);
			}
		}
		yield {
			ref,
			row: pos.row,
			col: pos.col,
			xml: m[0],
			type,
			style: styleRaw === undefined ? undefined : Number(styleRaw),
			value,
			hasFormula: fTag !== null,
			formula: formula === undefined ? undefined : decodeXmlText(formula),
			formulaType: fTag ? /\bt\s*=\s*"([^"]*)"/.exec(fTag[1])?.[1] : undefined,
			formulaRef: fTag ? /\bref\s*=\s*"([^"]*)"/.exec(fTag[1])?.[1] : undefined,
			cellMetadata: cellMetadataRaw === undefined ? undefined : Number(cellMetadataRaw),
			inlineText,
			sharedIndex: sharedRaw === undefined ? undefined : Number(sharedRaw),
		};
	}
}

// ------------------------------------------------------------- write splice
//
// A write re-serializes only the rows it touches, and around the written cells
// keeps the sheet as Excel would: a cell keeps its format, an array formula is
// replaced whole or not at all, a spill is cleared or blocked, and when the
// first cell of a shared formula is overwritten every other cell of the group
// is given the formula as its own.

interface SheetWriteOptions {
	/** The `cm` values that mark a dynamic array formula. */
	dynamicArrays: ReadonlySet<number>;
	/** A typed formula (without the =) as the file stores it; throws for one Excel would refuse. */
	formula(text: string, ref: string): string;
	/** The `cm` value for a new dynamic array formula. */
	cellMetadata(): number;
}

interface RowBlock {
	/** The row element's attributes, spans dropped: Excel recomputes them and a stale value hides cells. */
	attrs: string;
	text: string;
	body: string;
	cells?: Map<number, RawCell>;
}

interface ColumnStyle {
	min: number;
	max: number;
	style: number;
}

function readRows(body: string): Map<number, RowBlock> {
	const rows = new Map<number, RowBlock>();
	const rowRe = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
	let row = 0;
	let m: RegExpExecArray | null;
	while ((m = rowRe.exec(body)) !== null) {
		// A row without r follows the one before it.
		const r = /\br\s*=\s*"(\d+)"/.exec(m[1])?.[1];
		row = r === undefined ? row + 1 : Number(r);
		rows.set(row, { attrs: m[1].replace(/\s+spans\s*=\s*"[^"]*"/, ''), text: m[0], body: m[3] ?? '' });
	}
	return rows;
}

function rowCells(block: RowBlock): Map<number, RawCell> {
	block.cells ??= new Map([...iterateCells(block.body)].map((cell) => [cell.col, cell]));
	return block.cells;
}

/** The format a new cell takes, as Excel gives it one: its row's when the row is formatted, else its column's. */
function newCellStyle(block: RowBlock | undefined, col: number, columns: ColumnStyle[]): number | undefined {
	if (block && /\bcustomFormat\s*=\s*"(?:1|true)"/.test(block.attrs)) {
		const style = /\bs\s*=\s*"(\d+)"/.exec(block.attrs)?.[1];
		if (style !== undefined) { return Number(style); }
	}
	return columns.find((c) => col >= c.min && col <= c.max)?.style;
}

function serializeCell(
	ref: string,
	value: CellValue,
	style: number | undefined,
	formula?: { text: string; cellMetadata: number },
): string | null {
	const s = style ? ` s="${style}"` : '';
	if (formula) {
		// A formula is stored as Excel 365 stores one typed into a cell: a
		// dynamic array formula, which spills when its result is an array.
		return `<c r="${ref}"${s} cm="${formula.cellMetadata}"><f t="array" ref="${ref}">${encodeXmlText(formula.text)}</f></c>`;
	}
	if (value === null || value === undefined || (typeof value === 'number' && !Number.isFinite(value))) {
		return s ? `<c r="${ref}"${s}/>` : null;
	}
	if (typeof value === 'number') {
		return `<c r="${ref}"${s}><v>${value}</v></c>`;
	}
	if (typeof value === 'boolean') {
		return `<c r="${ref}"${s} t="b"><v>${value ? 1 : 0}</v></c>`;
	}
	// Inline strings avoid mutating the shared-string table (and its refcounts).
	return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${encodeXmlText(String(value))}</t></is></c>`;
}

/** A cell emptied but for its format, or gone when it has none. */
function clearedCell(cell: RawCell): string | null {
	return cell.style ? `<c r="${cell.ref}" s="${cell.style}"/>` : null;
}

/**
 * A spill anchor with something now in its way: its range shrinks to itself,
 * and Excel's recalculation on open shows #SPILL! until the range is clear.
 * The cached result stays; Excel will not open a #SPILL! written without the
 * rich-value metadata it keeps for one.
 */
function blockedSpill(cell: RawCell): string {
	return cell.xml.replace(/(<f\b[^>]*?)\bref\s*=\s*"[^"]*"/, `$1ref="${cell.ref}"`);
}

/** A shared group's cell with the group's formula as its own. */
function standaloneFormula(cell: RawCell, formula: string): string {
	return cell.xml.replace(/<f\b([^>]*?)(?:\/>|>[\s\S]*?<\/f>)/, (_whole, attrs: string) =>
		`<f${attrs.replace(/\s+(?:t|ref|si)\s*=\s*"[^"]*"/g, '')}>${encodeXmlText(formula)}</f>`);
}

export function rewriteSheetCells(
	xml: string,
	writes: Map<number, Map<number, CellValue>>,
	options: SheetWriteOptions,
): { xml: string; formulasChanged: boolean } {
	const sheetDataOpen = /<sheetData\b[^>]*?(\/>|>)/.exec(xml);
	if (!sheetDataOpen) {
		throw new XlsxError('Worksheet XML has no <sheetData> element.');
	}
	// Self-closing <sheetData/>: expand it so rows can be inserted.
	let working = xml;
	if (sheetDataOpen[1] === '/>') {
		const at = sheetDataOpen.index + sheetDataOpen[0].length;
		working = `${xml.slice(0, sheetDataOpen.index)}<sheetData></sheetData>${xml.slice(at)}`;
	}
	const openMatch = /<sheetData\b[^>]*>/.exec(working)!;
	const dataStart = openMatch.index + openMatch[0].length;
	const dataEnd = working.indexOf('</sheetData>', dataStart);
	const body = working.slice(dataStart, dataEnd);
	const rows = readRows(body);

	const isWritten = (row: number, col: number): boolean => writes.get(row)?.has(col) === true;
	const edits = new Map<number, Map<number, string | null>>();
	const edit = (row: number, col: number, cellXml: string | null): void => {
		const byCol = edits.get(row) ?? new Map<number, string | null>();
		byCol.set(col, cellXml);
		edits.set(row, byCol);
	};
	// Whether a formula cell was overwritten or re-stored, which leaves the
	// calc chain naming formulas that are gone.
	let formulasChanged = false;

	// Formula groups reach past the written cells; only a sheet that has one
	// pays for reading every cell to find them.
	const grouped = /\bt\s*=\s*"(?:array|dataTable|shared)"/.test(body)
		? [...rows.values()].flatMap((block) => [...rowCells(block).values()]).filter((cell) => cell.formulaType !== undefined)
		: [];
	for (const cell of grouped) {
		if ((cell.formulaType !== 'array' && cell.formulaType !== 'dataTable') || !cell.formulaRef) { continue; }
		let range: { r1: number; c1: number; r2: number; c2: number };
		try { range = parseRangeRef(cell.formulaRef); } catch { continue; }
		const inside = (row: number, col: number): boolean =>
			row >= range.r1 && row <= range.r2 && col >= range.c1 && col <= range.c2;
		let hits = 0;
		for (const [row, cols] of writes) {
			for (const col of cols.keys()) {
				if (inside(row, col)) { hits++; }
			}
		}
		const area = (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
		if (hits === 0 || hits === area) { continue; }
		const dynamic = cell.formulaType === 'array' && cell.cellMetadata !== undefined
			&& options.dynamicArrays.has(cell.cellMetadata);
		if (!dynamic) {
			const what = cell.formulaType === 'dataTable' ? 'a data table' : 'an array formula';
			throw new XlsxError(
				`${cell.formulaRef} holds ${what}, and Excel does not change part of one. Write all of ${cell.formulaRef}, or leave it.`,
			);
		}
		// A spill: a value in its anchor replaces the formula and the spill
		// goes; a value anywhere else in its range blocks it, as #SPILL!.
		for (const [row, block] of rows) {
			if (row < range.r1 || row > range.r2) { continue; }
			for (const [col, member] of rowCells(block)) {
				if (member !== cell && inside(row, col) && !isWritten(row, col)) { edit(row, col, clearedCell(member)); }
			}
		}
		if (!isWritten(cell.row, cell.col)) { edit(cell.row, cell.col, blockedSpill(cell)); }
		formulasChanged = true;
	}

	// A shared formula is stored on the group's first cell. When a write
	// replaces that cell, each other cell of the group takes its own copy.
	const masters = new Map<number, RawCell>();
	for (const cell of grouped) {
		if (cell.formulaType === 'shared' && cell.formula !== undefined && cell.sharedIndex !== undefined
			&& isWritten(cell.row, cell.col) && !masters.has(cell.sharedIndex)) {
			masters.set(cell.sharedIndex, cell);
		}
	}
	for (const cell of grouped) {
		const master = cell.sharedIndex === undefined ? undefined : masters.get(cell.sharedIndex);
		if (master?.formula !== undefined && cell !== master && !isWritten(cell.row, cell.col)) {
			edit(cell.row, cell.col, standaloneFormula(cell, shiftFormula(master.formula, cell.row - master.row, cell.col - master.col)));
			formulasChanged = true;
		}
	}

	// Every written formula is checked before anything is serialized, so a
	// bad one leaves the workbook as it was.
	const formulas = new Map<string, string>();
	for (const [row, cols] of writes) {
		for (const [col, value] of cols) {
			if (typeof value === 'string' && value.startsWith('=')) {
				const ref = `${indexToColumn(col)}${row}`;
				formulas.set(ref, options.formula(value.slice(1), ref));
			}
		}
	}
	const cellMetadata = formulas.size > 0 ? options.cellMetadata() : 0;
	const columns: ColumnStyle[] = [...working.matchAll(/<col\b[^>]*>/g)].flatMap((m) => {
		const attr = (name: string): string | undefined => new RegExp(`\\b${name}\\s*=\\s*"(\\d+)"`).exec(m[0])?.[1];
		const style = attr('style');
		return style === undefined ? [] : [{ min: Number(attr('min')), max: Number(attr('max')), style: Number(style) }];
	});
	for (const [row, cols] of writes) {
		const block = rows.get(row);
		for (const [col, value] of cols) {
			const ref = `${indexToColumn(col)}${row}`;
			const existing = block ? rowCells(block).get(col) : undefined;
			formulasChanged ||= existing?.hasFormula === true;
			const text = formulas.get(ref);
			const style = existing ? existing.style : newCellStyle(block, col, columns);
			edit(row, col, serializeCell(ref, value, style, text === undefined ? undefined : { text, cellMetadata }));
		}
	}

	const rebuilt = new Map<number, string>();
	for (const [row, byCol] of edits) {
		const block = rows.get(row);
		const cells = block
			? [...rowCells(block).values()].filter((cell) => !byCol.has(cell.col)).map((cell) => ({ col: cell.col, xml: cell.xml }))
			: [];
		for (const [col, cellXml] of byCol) {
			if (cellXml !== null) { cells.push({ col, xml: cellXml }); }
		}
		if (!block && cells.length === 0) { continue; }
		cells.sort((a, b) => a.col - b.col);
		const attrs = block ? block.attrs : ` r="${row}"`;
		rebuilt.set(row, cells.length > 0 ? `<row${attrs}>${cells.map((c) => c.xml).join('')}</row>` : `<row${attrs}/>`);
	}
	const order = [...new Set([...rows.keys(), ...rebuilt.keys()])].sort((a, b) => a - b);
	const sheetData = order.map((row) => rebuilt.get(row) ?? rows.get(row)!.text).join('');
	return {
		xml: expandDimension(`${working.slice(0, dataStart)}${sheetData}${working.slice(dataEnd)}`, writes),
		formulasChanged,
	};
}

/** Widen the sheet's dimension hint to cover the written cells. */
function expandDimension(xml: string, writes: Map<number, Map<number, CellValue>>): string {
	const m = /<dimension\b[^>]*\bref\s*=\s*"([^"]*)"[^>]*\/>/.exec(xml);
	if (!m) { return xml; }
	let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0;
	for (const [row, cols] of writes) {
		for (const col of cols.keys()) {
			r1 = Math.min(r1, row); r2 = Math.max(r2, row);
			c1 = Math.min(c1, col); c2 = Math.max(c2, col);
		}
	}
	if (r2 === 0) { return xml; }
	try {
		const cur = parseRangeRef(m[1]);
		r1 = Math.min(r1, cur.r1); c1 = Math.min(c1, cur.c1);
		r2 = Math.max(r2, cur.r2); c2 = Math.max(c2, cur.c2);
	} catch { /* malformed dimension: fall back to the written extent */ }
	const ref = `${indexToColumn(c1)}${r1}:${indexToColumn(c2)}${r2}`;
	return xml.replace(m[0], `<dimension ref="${encodeXmlAttr(ref)}"/>`);
}

// ------------------------------------------------------------- date formats

export function isBuiltinDateFormat(id: number): boolean {
	return (id >= 14 && id <= 22) || (id >= 45 && id <= 47);
}

export function isDateFormatCode(code: string): boolean {
	// Strip literals/colour and currency sections before sniffing date tokens.
	const stripped = code
		.replace(/\[[^\]]*\]/g, '')
		.replace(/"[^"]*"/g, '')
		.replace(/\\./g, '');
	return /[dmyhs]/i.test(stripped) && !/^[^dmyhs]*[#0?,.%E+-]+[^dmyhs]*$/i.test(stripped);
}

/**
 * Excel serial date to an ISO-8601 string, matching what the previous backend
 * emitted (datetime objects were JSON-encoded via isoformat()).
 */
export function excelSerialToIso(serial: number): string {
	// Excel's epoch is 1899-12-30 and it treats 1900 as a leap year.
	const ms = Math.round((serial - 25569) * 86400 * 1000);
	const date = new Date(ms);
	if (Number.isNaN(date.getTime())) { return String(serial); }
	const iso = date.toISOString();
	const hasTime = Math.abs(serial - Math.floor(serial)) > 1e-9;
	return hasTime ? iso.replace('Z', '').replace(/\.000$/, '') : iso.slice(0, 10);
}
