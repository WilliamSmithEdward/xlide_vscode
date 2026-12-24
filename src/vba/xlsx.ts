// OOXML workbook access: XLIDE's sheet/cell surface.
//
// Reads sheet names, used ranges, cell values and formulas, defined names, and
// the embedded vbaProject.bin; writes cell values back. Writes splice into the
// original sheet XML - only the touched rows are re-serialized, so styles,
// conditional formatting, charts, pivot caches and every other part survive
// byte-for-byte.

import {
	FormulaError,
	MAX_COLUMN,
	MAX_ROW,
	formulaForDisplay,
	formulaForFile,
	indexToColumn,
	type FormulaContext,
} from './xlsxFormula';
import { escapeRegExp } from './ooxml';
import { editSheetShape, listSheetShapes, type ShapeEdit, type ShapeInfo } from './xlsxShapes';
import { PART_HEAD_BYTES, sheetsOfOoxml, sheetsOfXlsb, type WorkbookSheet } from './workbookSheets';
import { ZipArchive } from './zip';
import {
	EMPTY_METADATA,
	SHEET_METADATA_CONTENT_TYPE,
	SHEET_METADATA_TYPE,
	XlsxError,
	collectSharedFormulas,
	decodeXmlText,
	dynamicArrayIndexes,
	excelSerialToIso,
	isBuiltinDateFormat,
	isDateFormatCode,
	iterateCells,
	nextTag,
	parseCellRef,
	parseRangeRef,
	rewriteSheetCells,
	translateSharedFormula,
	withDynamicArrayMetadata,
	type CellValue,
	type RawCell,
} from './xlsxXml';

export { XlsxError, type CellValue };

const SHEET_PR_RE = /<sheetPr\b[^>]*>/;

export interface SheetSummary {
	name: string;
	dimensions: string;
}

export interface NamedRange {
	name: string;
	ref: string;
}

// ----------------------------------------------------------------- workbook

/** The three places Office hosts keep the VBA project inside an OOXML zip. */
const VBA_PROJECT_PARTS = ['xl/vbaProject.bin', 'word/vbaProject.bin', 'ppt/vbaProject.bin'];

const WORKBOOK_RELS = 'xl/_rels/workbook.xml.rels';
const CONTENT_TYPES = '[Content_Types].xml';

/** A read larger than this is cut to the cells a sheet has. */
const MAX_READ_CELLS = 1_000_000;

/** Days from Excel's 1900 date origin to its 1904 one. */
const DATE_1904_OFFSET = 1462;

/** A workbook relationship target, relative to xl/ unless absolute. */
function workbookPartPath(target: string): string {
	return target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`;
}

interface SheetRef {
	name: string;
	path: string;
}

export class XlsxWorkbook {
	private sharedStrings: string[] | undefined;
	private dateStyles: Set<number> | undefined;
	private date1904: boolean | undefined;
	private catalog: WorkbookSheet[] | undefined;

	private constructor(private readonly zip: ZipArchive) {}

	static fromBuffer(data: Buffer): XlsxWorkbook {
		return new XlsxWorkbook(ZipArchive.read(data));
	}

	toBytes(): Buffer {
		return this.zip.toBytes();
	}

	/**
	 * The package's archive, for the readers that work on parts this class
	 * knows nothing about - a slide's drawing tree, a Word story. Edits to it
	 * are edits to this package, and `toBytes` picks them up.
	 */
	zipArchive(): ZipArchive {
		return this.zip;
	}

	/**
	 * Every sheet of the workbook in tab order, with the code name Excel gave
	 * it: what the tree lists, and what a document module is matched to. Read
	 * from the XML parts, or from the binary parts of an .xlsb, whose cells
	 * this class does not read. Once per package.
	 */
	sheetCatalog(): WorkbookSheet[] {
		this.catalog ??= this.zip.has('xl/workbook.bin') ? sheetsOfXlsb(this.zip) : sheetsOfOoxml(this.zip);
		return this.catalog;
	}

	/**
	 * One comparable value for the parts a sheet's shapes live in: drawings,
	 * form controls and ActiveX controls. It changes when a shape does and not
	 * when code does, and comes from the zip's directory, so it costs no
	 * drawing parse.
	 */
	shapePartsStamp(): string {
		return this.zip.names()
			.filter((name) => /^xl\/(?:drawings|ctrlProps|activeX)\//.test(name))
			.map((name) => `${name}:${this.zip.crc32Of(name)}`)
			.join('|');
	}

	/**
	 * The Office host this OOXML package belongs to, decided by which root
	 * document part it carries - content, not the file extension. Undefined
	 * for a zip that is none of the three.
	 */
	packageHost(): 'excel' | 'word' | 'powerpoint' | undefined {
		if (this.zip.has('xl/workbook.xml') || this.zip.has('xl/workbook.bin')) { return 'excel'; }
		if (this.zip.has('word/document.xml')) { return 'word'; }
		if (this.zip.has('ppt/presentation.xml')) { return 'powerpoint'; }
		return undefined;
	}

	/**
	 * Whether the worksheet/cell surface is readable: .xlsb keeps its
	 * workbook part as binary `xl/workbook.bin`, which this XML reader does
	 * not parse - VBA editing is unaffected, but sheet APIs must refuse
	 * honestly rather than fail on the missing XML part.
	 */
	hasSheetSurface(): boolean {
		return this.zip.has('xl/workbook.xml');
	}

	/** Where this package keeps its VBA project, when it has one. */
	private vbaProjectPath(): string | undefined {
		return VBA_PROJECT_PARTS.find((part) => this.zip.has(part))
			?? this.zip.names().find((name) => /(^|\/)vbaProject\.bin$/.test(name));
	}

	/**
	 * Whether the package carries a VBA project at all. A macro-enabled
	 * format does not imply one: a workbook saved as .xlsm before any macro
	 * is written gets no vbaProject.bin part, which is "no code yet" rather
	 * than a package that could not be read.
	 */
	hasVbaProject(): boolean {
		return this.vbaProjectPath() !== undefined;
	}

	readVbaProject(): Buffer {
		const path = this.vbaProjectPath();
		if (!path) {
			throw new XlsxError('Package contains no VBA project (no vbaProject.bin part).');
		}
		return this.zip.read(path);
	}

	writeVbaProject(data: Buffer): void {
		// Written back to wherever this package keeps it; which containers
		// accept writes at all is macroContainer's decision, not this layer's.
		this.zip.write(this.vbaProjectPath() ?? 'xl/vbaProject.bin', data);
	}

	/** Worksheets in workbook order (chartsheets and dialog sheets excluded). */
	sheets(): SheetRef[] {
		const workbookXml = this.zip.read('xl/workbook.xml').toString('utf8');
		const rels = this.readRelationships(WORKBOOK_RELS);
		const out: SheetRef[] = [];
		let pos = 0;
		for (;;) {
			const tag = nextTag(workbookXml, pos);
			if (!tag) { break; }
			pos = tag.end;
			if (tag.name !== 'sheet') { continue; }
			const rid = tag.attrs['r:id'] ?? tag.attrs['id'];
			const target = rid ? rels.get(rid) : undefined;
			if (!target) { continue; }
			const path = workbookPartPath(target);
			if (!path.includes('/worksheets/')) { continue; }
			out.push({ name: tag.attrs['name'] ?? '', path });
		}
		return out;
	}

	sheetSummaries(): SheetSummary[] {
		return this.sheets().map((sheet) => ({
			name: sheet.name,
			dimensions: this.sheetDimensions(sheet.path),
		}));
	}

	definedNames(): NamedRange[] {
		const workbookXml = this.zip.read('xl/workbook.xml').toString('utf8');
		const out: NamedRange[] = [];
		let pos = 0;
		for (;;) {
			const tag = nextTag(workbookXml, pos);
			if (!tag) { break; }
			pos = tag.end;
			if (tag.name !== 'definedName' || tag.selfClosing) { continue; }
			const close = workbookXml.indexOf('</definedName>', tag.end);
			const ref = close < 0 ? '' : decodeXmlText(workbookXml.slice(tag.end, close));
			out.push({ name: tag.attrs['name'] ?? '', ref });
		}
		return out;
	}

	readCells(sheetName: string, range: string, dataOnly: boolean): CellValue[][] {
		const sheet = this.requireSheet(sheetName);
		const xml = this.zip.read(sheet.path).toString('utf8');
		// A sheet with no rows at all yields no rows for any range, rather than a
		// rectangle of blanks - a range selection can only span rows that exist.
		if (!/<row\b/.test(xml)) {
			return [];
		}
		const bounds = parseRangeRef(range);
		const { r1, c1 } = bounds;
		let { r2, c2 } = bounds;
		// An oversized range such as A1:XFD1048576 is cut to the cells the
		// sheet has, rather than building billions of empty ones.
		if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_READ_CELLS) {
			let lastRow = 0;
			let lastCol = 0;
			for (const cell of iterateCells(xml)) {
				lastRow = Math.max(lastRow, cell.row);
				lastCol = Math.max(lastCol, cell.col);
			}
			r2 = Math.min(r2, lastRow);
			c2 = Math.min(c2, lastCol);
			if (r2 < r1 || c2 < c1) {
				return [];
			}
			if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_READ_CELLS) {
				throw new XlsxError(`${range} holds more than ${MAX_READ_CELLS} cells of data; read it in smaller ranges.`);
			}
		}
		const grid: CellValue[][] = [];
		for (let r = r1; r <= r2; r++) {
			grid.push(new Array<CellValue>(c2 - c1 + 1).fill(null));
		}
		// Shared formulas store their text once on a master cell; every other
		// participant carries only the group id and must be translated.
		const shared = dataOnly ? undefined : collectSharedFormulas(xml);
		for (const cell of iterateCells(xml)) {
			if (cell.row < r1 || cell.row > r2 || cell.col < c1 || cell.col > c2) { continue; }
			const resolved = shared && cell.formula === undefined && cell.sharedIndex !== undefined
				? { ...cell, formula: translateSharedFormula(shared, cell) }
				: cell;
			grid[cell.row - r1][cell.col - c1] = this.cellValue(resolved, dataOnly);
		}
		return grid;
	}

	/**
	 * Write values from `startCell`, a row of `data` per sheet row. A string
	 * starting with = is a formula as typed into Excel; anything Excel would
	 * refuse is refused here, since Excel will not open a file holding it.
	 */
	writeCells(sheetName: string, startCell: string, data: CellValue[][]): void {
		const sheet = this.requireSheet(sheetName);
		const start = parseCellRef(startCell);
		const width = data.reduce((most, row) => Math.max(most, row.length), 0);
		if (start.row + data.length - 1 > MAX_ROW || start.col + width - 1 > MAX_COLUMN) {
			throw new XlsxError(
				`${data.length} row(s) of ${width} value(s) from ${startCell} run past XFD1048576, the last cell of a worksheet.`,
			);
		}
		const writes = new Map<number, Map<number, CellValue>>();
		data.forEach((row, r) => {
			writes.set(start.row + r, new Map(row.map((value, c) => [start.col + c, value])));
		});

		let context: FormulaContext | undefined;
		const result = rewriteSheetCells(this.zip.read(sheet.path).toString('utf8'), writes, {
			dynamicArrays: this.dynamicArrayCellMetadata(),
			formula: (text, ref) => {
				try {
					return formulaForFile(text, context ??= this.formulaContext());
				} catch (e) {
					if (e instanceof FormulaError) {
						throw new XlsxError(`Nothing was written: the formula for ${ref} is not one Excel accepts - ${e.message}`);
					}
					throw e;
				}
			},
			cellMetadata: () => this.ensureDynamicArrayCellMetadata(),
		});
		this.zip.write(sheet.path, Buffer.from(result.xml, 'utf8'));
		if (result.formulasChanged) {
			this.dropCalcChain();
		}
		this.requestFullCalculation();
	}

	/** The shapes on each worksheet, or on the one named. */
	shapes(sheetName?: string): Array<{ sheet: string; codeName?: string; shapes: ShapeInfo[] }> {
		const sheets = sheetName === undefined ? this.sheets() : [this.requireSheet(sheetName)];
		return sheets.map((sheet) => {
			const codeName = this.sheetCodeName(sheet.path);
			return { sheet: sheet.name, ...(codeName ? { codeName } : {}), shapes: listSheetShapes(this.zip, sheet) };
		});
	}

	/**
	 * A worksheet's code name, the name of its module in the VBA project, from
	 * its sheetPr. Excel writes one once the sheet has its module, which it
	 * makes when the VBA editor is opened after the sheet is added; a sheet
	 * saved before then has none, as Sheet2 of ShapesFixture shows. The
	 * sheetPr comes before the rows, so the head of the part is looked in
	 * first, and a sheet of a million cells is not inflated for it. The first
	 * sheetPr of the head is the first of the part; only a part whose head
	 * shows none is read whole.
	 */
	private sheetCodeName(path: string): string | undefined {
		const sheetPr = SHEET_PR_RE.exec(this.zip.readPrefix(path, PART_HEAD_BYTES).toString('utf8'))?.[0]
			?? SHEET_PR_RE.exec(this.zip.read(path).toString('utf8'))?.[0];
		return sheetPr ? /\bcodeName="([^"]*)"/.exec(sheetPr)?.[1] || undefined : undefined;
	}

	/** Add, change or remove one shape on a worksheet; gives the shape's name after the edit. */
	editShape(sheetName: string, edit: ShapeEdit): string {
		return editSheetShape(this.zip, this.requireSheet(sheetName), edit, this.sheets().map((sheet) => sheet.name));
	}

	// ------------------------------------------------------------- internals

	private requireSheet(name: string): SheetRef {
		const needle = name.toLowerCase();
		const sheet = this.sheets().find((s) => s.name.toLowerCase() === needle);
		if (!sheet) {
			throw new XlsxError(`Worksheet not found: ${name}`);
		}
		return sheet;
	}

	private readRelationships(path: string): Map<string, string> {
		const out = new Map<string, string>();
		if (!this.zip.has(path)) { return out; }
		const xml = this.zip.read(path).toString('utf8');
		let pos = 0;
		for (;;) {
			const tag = nextTag(xml, pos);
			if (!tag) { break; }
			pos = tag.end;
			if (tag.name === 'Relationship' && tag.attrs['Id'] && tag.attrs['Target']) {
				out.set(tag.attrs['Id'], tag.attrs['Target']);
			}
		}
		return out;
	}

	/** The part the workbook relates to by a relationship type ending in `typeSuffix`. */
	private workbookPart(typeSuffix: string): string | undefined {
		if (!this.zip.has(WORKBOOK_RELS)) { return undefined; }
		const xml = this.zip.read(WORKBOOK_RELS).toString('utf8');
		for (let tag = nextTag(xml, 0); tag; tag = nextTag(xml, tag.end)) {
			if (tag.name === 'Relationship' && tag.attrs['Target'] && (tag.attrs['Type'] ?? '').endsWith(typeSuffix)) {
				return workbookPartPath(tag.attrs['Target']);
			}
		}
		return undefined;
	}

	private editPart(path: string, edit: (xml: string) => string): void {
		if (!this.zip.has(path)) { return; }
		const xml = this.zip.read(path).toString('utf8');
		const edited = edit(xml);
		if (edited !== xml) {
			this.zip.write(path, Buffer.from(edited, 'utf8'));
		}
	}

	/**
	 * Remove the calc chain. It names every formula cell, and one naming a
	 * cell that no longer holds a formula makes Excel refuse the whole file;
	 * Excel builds a new chain when it loads the workbook.
	 */
	private dropCalcChain(): void {
		const path = this.workbookPart('/calcChain') ?? 'xl/calcChain.xml';
		this.zip.delete(path);
		this.editPart(WORKBOOK_RELS, (xml) => xml.replace(/<Relationship\b[^>]*\/calcChain"[^>]*\/>/g, ''));
		this.editPart(CONTENT_TYPES, (xml) => xml.replace(
			new RegExp(`<Override\\b[^>]*PartName="/${escapeRegExp(path)}"[^>]*/>`, 'g'),
			'',
		));
	}

	/**
	 * Ask Excel to recalculate every formula when it next opens the file. A
	 * file keeps each formula's last result, so after a write the formulas that
	 * depend on a changed cell would show stale values; Excel clears the flag
	 * when it saves.
	 */
	private requestFullCalculation(): void {
		this.editPart('xl/workbook.xml', (xml) => {
			const calcPr = /<calcPr\b[^>]*>/.exec(xml);
			if (calcPr) {
				const tag = calcPr[0];
				return xml.replace(tag, /\bfullCalcOnLoad\s*=/.test(tag)
					? tag.replace(/\bfullCalcOnLoad\s*=\s*"[^"]*"/, 'fullCalcOnLoad="1"')
					: tag.replace(/^<calcPr\b/, '<calcPr fullCalcOnLoad="1"'));
			}
			// calcPr goes after definedNames and before these, in schema order.
			const next = /<(?:oleSize|customWorkbookViews|pivotCaches|smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\b|<\/workbook>/
				.exec(xml);
			return next ? `${xml.slice(0, next.index)}<calcPr fullCalcOnLoad="1"/>${xml.slice(next.index)}` : xml;
		});
	}

	/** The `cm` values that mark a cell's formula as a dynamic array. */
	private dynamicArrayCellMetadata(): Set<number> {
		const path = this.workbookPart('/sheetMetadata');
		return path && this.zip.has(path) ? dynamicArrayIndexes(this.zip.read(path).toString('utf8')) : new Set();
	}

	/**
	 * The `cm` value for a new dynamic array formula, adding the workbook's
	 * metadata part, or the entries in it, when they are missing.
	 */
	private ensureDynamicArrayCellMetadata(): number {
		let path = this.workbookPart('/sheetMetadata');
		if (!path) {
			path = 'xl/metadata.xml';
			this.editPart(WORKBOOK_RELS, (xml) => {
				const ids = [...xml.matchAll(/\bId="rId(\d+)"/g)].map((m) => Number(m[1]));
				const id = `rId${Math.max(0, ...ids) + 1}`;
				return xml.replace(/<\/Relationships>/, `<Relationship Id="${id}" Type="${SHEET_METADATA_TYPE}" Target="metadata.xml"/></Relationships>`);
			});
			this.editPart(CONTENT_TYPES, (xml) => xml.includes('PartName="/xl/metadata.xml"')
				? xml
				: xml.replace(/<\/Types>/, `<Override PartName="/xl/metadata.xml" ContentType="${SHEET_METADATA_CONTENT_TYPE}"/></Types>`));
		}
		const current = this.zip.has(path) ? this.zip.read(path).toString('utf8') : EMPTY_METADATA;
		const { xml, index } = withDynamicArrayMetadata(current);
		if (xml !== current || !this.zip.has(path)) {
			this.zip.write(path, Buffer.from(xml, 'utf8'));
		}
		return index;
	}

	/** What a formula written into this workbook may refer to. */
	private formulaContext(): FormulaContext {
		const workbookXml = this.zip.read('xl/workbook.xml').toString('utf8');
		const sheets = new Set<string>();
		for (let tag = nextTag(workbookXml, 0); tag; tag = nextTag(workbookXml, tag.end)) {
			if (tag.name === 'sheet' && tag.attrs['name']) {
				sheets.add(tag.attrs['name'].toUpperCase());
			}
		}
		const names = new Set(this.definedNames().map((n) => n.name.toUpperCase()));
		const tables = new Map<string, Set<string>>();
		for (const part of this.zip.names().filter((name) => /^xl\/tables\/[^/]+\.xml$/.test(name))) {
			const xml = this.zip.read(part).toString('utf8');
			const table = /<table\b[^>]*>/.exec(xml)?.[0] ?? '';
			const columns = new Set([...xml.matchAll(/<tableColumn\b[^>]*?\bname="([^"]*)"/g)]
				.map((m) => decodeXmlText(m[1]).toUpperCase()));
			for (const attr of [/\bname="([^"]*)"/, /\bdisplayName="([^"]*)"/]) {
				const value = attr.exec(table)?.[1];
				if (value) {
					names.add(decodeXmlText(value).toUpperCase());
					tables.set(decodeXmlText(value).toUpperCase(), columns);
				}
			}
		}
		return { sheets, names, tables };
	}

	private sheetDimensions(path: string): string {
		// `<dimension ref="..."/>` appears in the worksheet header before `<sheetData>`.
		// Try reading only the prefix first so listing sheets avoids inflating large XMLs.
		const head = this.zip.readPrefix(path, PART_HEAD_BYTES).toString('utf8');
		let pos = 0;
		for (;;) {
			const tag = nextTag(head, pos);
			if (!tag) { break; }
			pos = tag.end;
			if (tag.name === 'dimension' && tag.attrs['ref']) {
				// A single-cell used range is reported as "A1:A1", matching how
				// spreadsheet tooling normalizes a degenerate dimension.
				const ref = tag.attrs['ref'];
				return ref.includes(':') ? ref : `${ref}:${ref}`;
			}
			if (tag.name === 'sheetData') { break; }
		}
		const xml = this.zip.read(path).toString('utf8');
		pos = 0;
		for (;;) {
			const tag = nextTag(xml, pos);
			if (!tag) { break; }
			pos = tag.end;
			if (tag.name === 'dimension' && tag.attrs['ref']) {
				const ref = tag.attrs['ref'];
				return ref.includes(':') ? ref : `${ref}:${ref}`;
			}
			if (tag.name === 'sheetData') { break; }
		}
		// No dimension hint: derive it from the cells present.
		let minRow = Infinity, minCol = Infinity, maxRow = 0, maxCol = 0;
		for (const cell of iterateCells(xml)) {
			minRow = Math.min(minRow, cell.row); maxRow = Math.max(maxRow, cell.row);
			minCol = Math.min(minCol, cell.col); maxCol = Math.max(maxCol, cell.col);
		}
		if (maxRow === 0) { return ''; }
		return `${indexToColumn(minCol)}${minRow}:${indexToColumn(maxCol)}${maxRow}`;
	}

	private strings(): string[] {
		if (this.sharedStrings) { return this.sharedStrings; }
		const out: string[] = [];
		if (this.zip.has('xl/sharedStrings.xml')) {
			const xml = this.zip.read('xl/sharedStrings.xml').toString('utf8');
			// Each <si> may hold several <t> runs; concatenate them.
			const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>|<si\b[^>]*\/>/g;
			let m: RegExpExecArray | null;
			while ((m = siRe.exec(xml)) !== null) {
				const body = m[1] ?? '';
				let text = '';
				const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>|<t\b[^>]*\/>/g;
				let t: RegExpExecArray | null;
				while ((t = tRe.exec(body)) !== null) {
					text += decodeXmlText(t[1] ?? '');
				}
				out.push(text);
			}
		}
		this.sharedStrings = out;
		return out;
	}

	/** Style indices whose number format renders as a date/time. */
	private dateStyleIndices(): Set<number> {
		if (this.dateStyles) { return this.dateStyles; }
		const out = new Set<number>();
		if (this.zip.has('xl/styles.xml')) {
			const xml = this.zip.read('xl/styles.xml').toString('utf8');
			const customDate = new Map<number, boolean>();
			let pos = 0;
			for (;;) {
				const tag = nextTag(xml, pos);
				if (!tag) { break; }
				pos = tag.end;
				if (tag.name === 'numFmt' && tag.attrs['numFmtId'] && tag.attrs['formatCode']) {
					customDate.set(Number(tag.attrs['numFmtId']), isDateFormatCode(tag.attrs['formatCode']));
				}
			}
			const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
			if (cellXfs) {
				let p = 0;
				let index = 0;
				for (;;) {
					const tag = nextTag(cellXfs[1], p);
					if (!tag) { break; }
					p = tag.end;
					if (tag.name !== 'xf') { continue; }
					const id = Number(tag.attrs['numFmtId'] ?? '0');
					if (isBuiltinDateFormat(id) || customDate.get(id) === true) {
						out.add(index);
					}
					index++;
				}
			}
		}
		this.dateStyles = out;
		return out;
	}

	/** Whether serial dates count from 1904, as workbooks from older Macs do. */
	private usesDate1904(): boolean {
		this.date1904 ??= /<workbookPr\b[^>]*\bdate1904\s*=\s*"(?:1|true)"/
			.test(this.zip.read('xl/workbook.xml').toString('utf8'));
		return this.date1904;
	}

	private cellValue(cell: RawCell, dataOnly: boolean): CellValue {
		if (!dataOnly && cell.formula !== undefined) {
			return `=${formulaForDisplay(cell.formula)}`;
		}
		const type = cell.type ?? 'n';
		if (cell.inlineText !== undefined) { return cell.inlineText; }
		if (cell.value === undefined) { return null; }
		switch (type) {
			case 's': {
				const idx = Number(cell.value);
				return this.strings()[idx] ?? null;
			}
			case 'str': return decodeXmlText(cell.value);
			case 'b': return cell.value === '1';
			case 'e': return decodeXmlText(cell.value);
			default: {
				const num = Number(cell.value);
				if (!Number.isFinite(num)) { return null; }
				if (cell.style !== undefined && this.dateStyleIndices().has(cell.style)) {
					return excelSerialToIso(this.usesDate1904() ? num + DATE_1904_OFFSET : num);
				}
				return num;
			}
		}
	}
}
