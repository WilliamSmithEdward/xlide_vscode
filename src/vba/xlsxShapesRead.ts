// Reading worksheet shapes and shared anchor/part helpers for `src/vba/xlsxShapes.ts`.

import { ZipArchive } from './zip';
import { columnToIndex, indexToColumn } from './excelAddress';
import {
	Package,
	attr,
	children,
	decodeXml,
	findElement,
	type Relationship,
	type Span,
} from './ooxml';
import {
	ShapeError,
	drawingTextOf,
	type ShapeInfo,
	type ShapeKind,
} from './shapes';
import {
	normalizeColor,
	readDrawingFont,
	readFill,
	readLine,
	readRotation,
	readTheme,
	vmlColorOf,
	type ShapeFont,
	type ShapeLine,
	type ShapeTheme,
} from './shapeFormat';
import {
	SHEET_CONTROL_FORMAT,
	SHEET_FORMATTABLE,
} from './shapeCapabilities';

export const REL = {
	drawing: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
	vmlDrawing: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing',
	ctrlProp: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp',
	theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
};

/** The workbook's theme, which a shape's style colors and fonts come from. */
function workbookTheme(pkg: Package): ShapeTheme {
	const rel = pkg.has('xl/workbook.xml')
		? pkg.relationships('xl/workbook.xml').find((r) => r.type === REL.theme)
		: undefined;
	return readTheme(rel && pkg.has(rel.path) ? pkg.read(rel.path) : undefined);
}

export const CONTENT_TYPE = {
	drawing: 'application/vnd.openxmlformats-officedocument.drawing+xml',
	vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
	ctrlProp: 'application/vnd.ms-excel.controlproperties+xml',
};

export const NS = {
	xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
	a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
	a14: 'http://schemas.microsoft.com/office/drawing/2010/main',
	mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
	x14: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
};

// ------------------------------------------------------------------- anchors

interface Marker {
	col: number;
	row: number;
	colOff: number;
	rowOff: number;
}

export function readMarker(xml: string, name: string, prefix: string): Marker | undefined {
	const span = findElement(xml, `${prefix}${name}`);
	if (!span) { return undefined; }
	const inner = xml.slice(span.openEnd, span.end);
	const value = (field: string): number => Number(new RegExp(`<xdr:${field}>(-?\\d+)</xdr:${field}>`).exec(inner)?.[1] ?? 0);
	return { col: value('col'), row: value('row'), colOff: value('colOff'), rowOff: value('rowOff') };
}

function markerCell(marker: Marker): string {
	return `${indexToColumn(marker.col + 1)}${marker.row + 1}`;
}

export function markerXml(name: string, prefix: string, col: number, row: number, colOff = 0, rowOff = 0): string {
	return `<${prefix}${name}><xdr:col>${col}</xdr:col><xdr:colOff>${colOff}</xdr:colOff><xdr:row>${row}</xdr:row>`
		+ `<xdr:rowOff>${rowOff}</xdr:rowOff></${prefix}${name}>`;
}

/** Cells as 0-based first and last column and row. */
export interface CellBox {
	c1: number;
	r1: number;
	c2: number;
	r2: number;
}

export function parseRange(range: string): CellBox {
	const m = /^\s*\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?\s*$/.exec(range);
	if (!m) {
		throw new ShapeError(`'${range}' is not a range of cells; give one such as B2:D4.`);
	}
	const c1 = columnToIndex(m[1]) - 1;
	const r1 = Number(m[2]) - 1;
	const c2 = m[3] ? columnToIndex(m[3]) - 1 : c1;
	const r2 = m[4] ? Number(m[4]) - 1 : r1;
	const box = { c1: Math.min(c1, c2), r1: Math.min(r1, r2), c2: Math.max(c1, c2), r2: Math.max(r1, r2) };
	if (box.c2 >= 16384 || box.r2 >= 1048576 || box.r1 < 0) {
		throw new ShapeError(`'${range}' runs past XFD1048576, the last cell of a worksheet.`);
	}
	return box;
}

/**
 * The from and to markers covering a box of cells: from its first cell's
 * top-left corner to the top-left corner past its last.
 */
export function anchorMarkers(box: CellBox, prefix: string): string {
	return markerXml('from', prefix, box.c1, box.r1) + markerXml('to', prefix, box.c2 + 1, box.r2 + 1);
}

/** A sheet name as a formula writes it, quoted unless it could not be read as anything else. */
function sheetPrefix(name: string): string {
	return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$|^[Rr]\d*(?:[Cc]\d*)?$|^[Cc]\d*$/.test(name)
		? `${name}!`
		: `'${name.replace(/'/g, "''")}'!`;
}

/**
 * A form control's cell link or input range as Excel stores it: absolute,
 * and naming a sheet only when it is not the control's own.
 */
export function controlReference(value: string, what: 'cell link' | 'input range', sheet: string, workbookSheets: readonly string[]): string {
	const m = /^\s*(?:('(?:[^']|'')+'|[^\s'!:$]+)!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?\s*$/.exec(value);
	const example = what === 'cell link' ? '$H$10' : '$J$1:$J$5';
	if (!m) {
		throw new ShapeError(`'${value}' is not a ${what}; give cells such as ${example}, or Sheet2!${example} on another sheet.`);
	}
	const [, quoted, c1, r1, c2 = c1, r2 = r1] = m;
	const cells = [[c1, r1], [c2, r2]].map(([column, row]) => {
		const col = columnToIndex(column);
		if (col > 16384 || Number(row) < 1 || Number(row) > 1048576) {
			throw new ShapeError(`'${value}' runs past XFD1048576, the last cell of a worksheet.`);
		}
		return `$${indexToColumn(col)}$${Number(row)}`;
	});
	if (what === 'cell link' && cells[0] !== cells[1]) {
		throw new ShapeError(`'${value}' is a range; a cell link is one cell, such as ${example}.`);
	}
	let prefix = '';
	if (quoted !== undefined) {
		const name = quoted.startsWith("'") ? quoted.slice(1, -1).replace(/''/g, "'") : quoted;
		const found = workbookSheets.find((s) => s.toLowerCase() === name.toLowerCase());
		if (found === undefined) {
			throw new ShapeError(`The workbook has no sheet named '${name}'.`);
		}
		if (found.toLowerCase() !== sheet.toLowerCase()) { prefix = sheetPrefix(found); }
	}
	return prefix + (cells[0] === cells[1] ? cells[0] : `${cells[0]}:${cells[1]}`);
}

function rangeOf(from: Marker | undefined, to: Marker | undefined): string | undefined {
	if (!from) { return undefined; }
	if (!to) { return markerCell(from); }
	// A shape ending exactly on a cell's top-left corner does not reach into it.
	const last: Marker = {
		col: to.colOff === 0 && to.col > from.col ? to.col - 1 : to.col,
		row: to.rowOff === 0 && to.row > from.row ? to.row - 1 : to.row,
		colOff: 0,
		rowOff: 0,
	};
	const a = markerCell(from);
	const b = markerCell(last);
	return a === b ? a : `${a}:${b}`;
}

// ------------------------------------------------------------ reading a sheet

/** A shape found in the drawing part, with where it is. */
export interface DrawingShape {
	info: ShapeInfo;
	/** The top-level entry: the anchor, or the mc:AlternateContent around it. */
	entry: Span;
	anchor: Span;
	/** The shape element: xdr:sp, xdr:pic, xdr:grpSp, ... */
	element: Span & { name: string };
	/** The cNvPr id. */
	id: number;
	/** Inside a group, not at the top level. */
	inGroup: boolean;
	/** The entry's place among the drawing's anchors, which is how they stack: 0 is at the back. */
	index: number;
}

/** A form control, from its VML shape and <controls> entry. */
export interface FormControl {
	info: ShapeInfo;
	shapeId: number;
	/** The VML shape, when there is one. */
	vml?: Span;
	/** The <controls> entry, and the mc:AlternateContent around it when there is one. */
	control?: Span;
	controlEntry?: Span;
	/** The ctrlProp part and its relationship. */
	ctrlPropPath?: string;
	ctrlPropRel?: string;
}

const CONTROL_KINDS: Record<string, ShapeKind> = {
	button: 'button', checkbox: 'checkBox', radio: 'optionButton', drop: 'dropDown', list: 'listBox',
	scroll: 'scrollBar', spin: 'spinner', label: 'label', gbox: 'groupBox', edit: 'editBox',
};

function shapeKind(element: string, xml: string, span: Span): ShapeKind {
	switch (element) {
		case 'xdr:sp': return /<xdr:cNvSpPr\b[^>]*\btxBox="1"/.test(xml.slice(span.start, span.end)) ? 'textBox' : 'shape';
		case 'xdr:cxnSp': return 'line';
		case 'xdr:pic': return 'picture';
		case 'xdr:grpSp': return 'group';
		case 'xdr:graphicFrame': return /drawingml\/2006\/chart"/.test(xml.slice(span.start, span.end)) ? 'chart' : 'other';
		default: return 'other';
	}
}

/** A macro as Excel shows it: [0]! names this workbook, which it leaves out. */
function displayMacro(stored: string | undefined): string | undefined {
	if (!stored) { return undefined; }
	return stored.replace(/^\[0\]!/, '');
}

/** A drawing's top-level entries that hold a shape, in the order they stack. */
interface DrawingEntry {
	entry: Span;
	anchor: Span;
	element: Span & { name: string };
}

const SHAPE_ELEMENTS = ['xdr:sp', 'xdr:grpSp', 'xdr:graphicFrame', 'xdr:cxnSp', 'xdr:pic', 'xdr:contentPart'];

export function drawingEntries(xml: string): DrawingEntry[] {
	const root = findElement(xml, 'xdr:wsDr');
	if (!root) { return []; }
	const out: DrawingEntry[] = [];
	for (const entry of children(xml, root.openEnd, root.end - '</xdr:wsDr>'.length)) {
		let anchor: Span | undefined = entry;
		if (entry.name === 'mc:AlternateContent') {
			const choice = findElement(xml, 'mc:Choice', entry.openEnd, entry.end);
			anchor = choice
				? children(xml, choice.openEnd, choice.end).find((c) => /^xdr:\w+Anchor$/.test(c.name))
				: undefined;
		} else if (!/^xdr:\w+Anchor$/.test(entry.name)) {
			anchor = undefined;
		}
		if (!anchor) { continue; }
		const element = children(xml, anchor.openEnd, anchor.end).find((c) => SHAPE_ELEMENTS.includes(c.name));
		if (element) { out.push({ entry, anchor, element }); }
	}
	return out;
}

interface DrawingRead {
	shapes: DrawingShape[];
	/** Where each form control's DrawingML twin stacks, by shape id. */
	twinIndex: Map<number, number>;
}

function readDrawing(pkg: Package, drawingPath: string, controlIds: ReadonlySet<number>, theme: ShapeTheme): DrawingRead {
	const xml = pkg.read(drawingPath);
	const shapes: DrawingShape[] = [];
	const twinIndex = new Map<number, number>();
	for (const [index, { entry, anchor, element }] of drawingEntries(xml).entries()) {
		const id = Number(attr(/<xdr:cNvPr\b[^>]*>/.exec(xml.slice(element.start, element.end))?.[0] ?? '', 'id') ?? 0);
		// A form control's hidden DrawingML twin is listed as the control.
		if (controlIds.has(id)) {
			twinIndex.set(id, index);
			continue;
		}
		const anchorXml = xml.slice(anchor.start, anchor.end);
		const range = rangeOf(readMarker(anchorXml, 'from', 'xdr:'), readMarker(anchorXml, 'to', 'xdr:'));
		const read = readShapeElement(xml, entry, anchor, element, range, false, index, theme);
		if (read[0]) { read[0].info.zOrder = index + 1; }
		shapes.push(...read);
	}
	return { shapes, twinIndex };
}

/** Which properties element a drawing shape keeps its fill, line and transform in. */
function propertiesOf(xml: string, element: Span & { name: string }): (Span & { name: string }) | undefined {
	const wanted = element.name === 'xdr:grpSp' ? 'xdr:grpSpPr' : 'xdr:spPr';
	return children(xml, element.openEnd, element.end).find((child) => child.name === wanted);
}

function readShapeElement(
	xml: string,
	entry: Span,
	anchor: Span,
	element: Span & { name: string },
	range: string | undefined,
	inGroup: boolean,
	index: number,
	theme: ShapeTheme,
): DrawingShape[] {
	const cNvPr = /<xdr:cNvPr\b[^>]*>/.exec(xml.slice(element.start, element.end))?.[0] ?? '';
	const id = Number(attr(cNvPr, 'id') ?? 0);
	const kind = shapeKind(element.name, xml, element);
	const startTag = xml.slice(element.start, element.openEnd);
	const info: ShapeInfo = { name: attr(cNvPr, 'name') ?? '', kind };
	const geometry = kind === 'shape' ? /<a:prstGeom\b[^>]*\bprst="([^"]*)"/.exec(xml.slice(element.start, element.end))?.[1] : undefined;
	if (geometry) { info.geometry = geometry; }
	if (range) { info.range = range; }
	const macro = displayMacro(attr(startTag, 'macro'));
	if (macro) { info.macro = macro; }
	const text = kind === 'shape' || kind === 'textBox' ? drawingTextOf(xml, element, 'xdr:txBody') : undefined;
	if (text) { info.text = text; }
	const descr = attr(cNvPr, 'descr');
	if (descr) { info.altText = descr; }
	if (attr(cNvPr, 'hidden') === '1') { info.hidden = true; }
	Object.assign(info, drawingFormatOf(xml, element, kind, theme));
	const found: DrawingShape = { info, entry, anchor, element, id, inGroup, index };
	const out = [found];
	if (element.name === 'xdr:grpSp') {
		info.shapes = [];
		for (const child of children(xml, element.openEnd, element.end)) {
			if (!['xdr:sp', 'xdr:grpSp', 'xdr:graphicFrame', 'xdr:cxnSp', 'xdr:pic'].includes(child.name)) { continue; }
			const members = readShapeElement(xml, entry, anchor, child, undefined, true, index, theme);
			if (members[0]) { info.shapes.push(members[0].info); }
			out.push(...members);
		}
	}
	return out;
}

/** What a kind of drawing shape can be given: which of fill, line, font and rotation apply. */
export const FORMATTABLE = SHEET_FORMATTABLE;

/** A drawing shape's fill, outline, font and rotation, as far as its kind has them. */
function drawingFormatOf(xml: string, element: Span & { name: string }, kind: ShapeKind, theme: ShapeTheme): Partial<ShapeInfo> {
	const out: Partial<ShapeInfo> = {};
	const props = propertiesOf(xml, element);
	const style = children(xml, element.openEnd, element.end).find((child) => child.name === 'xdr:style');
	if (FORMATTABLE.rotation.includes(kind) && props) {
		const xfrm = findElement(xml, 'a:xfrm', props.openEnd, props.end);
		const rotation = readRotation(xfrm ? xml.slice(xfrm.start, xfrm.openEnd) : undefined);
		if (rotation) { out.rotation = rotation; }
	}
	if (FORMATTABLE.fill.includes(kind)) {
		const fill = readFill(xml, props, style, theme);
		if (fill) { out.fill = fill; }
	}
	if (FORMATTABLE.line.includes(kind)) {
		const line = readLine(xml, props, style, theme);
		if (line) { out.line = line; }
	}
	if (FORMATTABLE.font.includes(kind)) {
		const body = children(xml, element.openEnd, element.end).find((child) => child.name === 'xdr:txBody');
		const font = readDrawingFont(xml, body, style, theme);
		if (font) { out.font = font; }
	}
	return out;
}

/** The caption of a VML shape's text box, as Excel shows it. */
function vmlText(inner: string): string | undefined {
	const box = /<v:textbox\b[^>]*>([\s\S]*?)<\/v:textbox>/.exec(inner)?.[1];
	if (box === undefined) { return undefined; }
	// VML wraps its markup across lines; only <br> breaks the caption's.
	const text = decodeXml(box.replace(/\s+/g, ' ').replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, ''))
		.split('\n').map((line) => line.trim()).join('\n').trim();
	return text || undefined;
}

function clientDataValue(inner: string, name: string): string | undefined {
	const m = new RegExp(`<x:${name}>([\\s\\S]*?)</x:${name}>`).exec(inner);
	return m ? decodeXml(m[1]).trim() : undefined;
}

/** The anchor of a VML shape: column, x offset, row, y offset, twice over. */
function vmlRange(inner: string): string | undefined {
	const numbers = clientDataValue(inner, 'Anchor')?.split(',').map((n) => Number(n.trim()));
	if (!numbers || numbers.length !== 8) { return undefined; }
	return rangeOf(
		{ col: numbers[0], colOff: numbers[1], row: numbers[2], rowOff: numbers[3] },
		{ col: numbers[4], colOff: numbers[5], row: numbers[6], rowOff: numbers[7] },
	);
}

export interface SheetParts {
	name: string;
	path: string;
	drawingPath?: string;
	drawingRel?: string;
	vmlPath?: string;
	vmlRel?: string;
}

function sheetParts(pkg: Package, sheet: { name: string; path: string }, xml: string): SheetParts {
	const rels = pkg.relationships(sheet.path);
	const byId = (tag: string | undefined): Relationship | undefined => {
		const id = tag ? attr(tag, 'r:id') : undefined;
		return rels.find((rel) => rel.id === id);
	};
	const drawing = byId(/<drawing\b[^>]*>/.exec(xml)?.[0]);
	const vml = byId(/<legacyDrawing\b[^>]*>/.exec(xml)?.[0]);
	return {
		...sheet,
		...(drawing ? { drawingPath: drawing.path, drawingRel: drawing.id } : {}),
		...(vml ? { vmlPath: vml.path, vmlRel: vml.id } : {}),
	};
}

function readControls(pkg: Package, parts: SheetParts, sheetXml: string): FormControl[] {
	const rels = pkg.relationships(parts.path);
	const controls = new Map<number, FormControl>();
	// The <controls> entries: name, macro, alt text and anchor, and the
	// ctrlProp part or ActiveX part each refers to.
	for (let at = 0; ;) {
		const control = findElement(sheetXml, 'control', at);
		if (!control) { break; }
		at = control.end;
		const tag = sheetXml.slice(control.start, control.openEnd);
		const shapeId = Number(attr(tag, 'shapeId') ?? 0);
		// An ActiveX control repeats its entry in an mc:Fallback, after the one that counts.
		if (controls.has(shapeId)) { continue; }
		const rel = rels.find((r) => r.id === attr(tag, 'r:id'));
		const inner = sheetXml.slice(control.start, control.end);
		const controlPr = /<controlPr\b[^>]*>/.exec(inner)?.[0] ?? '';
		const activeX = rel !== undefined && !rel.type.endsWith('/ctrlProp');
		const info: ShapeInfo = { name: attr(tag, 'name') ?? '', kind: activeX ? 'activeX' : 'formControl' };
		const range = rangeOf(readMarker(inner, 'from', ''), readMarker(inner, 'to', ''));
		if (range) { info.range = range; }
		const macro = displayMacro(attr(controlPr, 'macro'));
		if (macro) { info.macro = macro; }
		const altText = attr(controlPr, 'altText');
		if (altText) { info.altText = altText; }
		// Excel 2010 and later wrap each entry in mc:AlternateContent.
		const wrapper = enclosingAlternateContent(sheetXml, control);
		controls.set(shapeId, {
			info,
			shapeId,
			control,
			controlEntry: wrapper ?? control,
			...(rel && !activeX ? { ctrlPropPath: rel.path, ctrlPropRel: rel.id } : {}),
		});
		if (rel && !activeX && pkg.has(rel.path)) {
			const pr = /<formControlPr\b[^>]*>/.exec(pkg.read(rel.path))?.[0] ?? '';
			const kind = CONTROL_KINDS[(attr(pr, 'objectType') ?? '').toLowerCase()];
			if (kind) { info.kind = kind; }
			const link = attr(pr, 'fmlaLink');
			if (link) { info.linkedCell = link; }
			const input = attr(pr, 'fmlaRange');
			if (input) { info.inputRange = input; }
		}
	}
	// The VML shapes: every form control has one, and Excel 2007 keeps no
	// <controls> entry at all. Cell notes live here too, and are not shapes.
	if (parts.vmlPath && pkg.has(parts.vmlPath)) {
		const vml = pkg.read(parts.vmlPath);
		for (let at = 0; ;) {
			const shape = findElement(vml, 'v:shape', at);
			if (!shape) { break; }
			at = shape.end;
			const inner = vml.slice(shape.start, shape.end);
			const objectType = /<x:ClientData\b[^>]*\bObjectType="([^"]*)"/.exec(inner)?.[1];
			if (!objectType || objectType === 'Note') { continue; }
			// An ActiveX control's VML shape is named for the control and keeps its number in o:spid.
			const shapeId = Number(/\b(?:o:spid|id)="_x0000_s(\d+)"/.exec(inner.slice(0, inner.indexOf('>')))?.[1] ?? 0);
			if (shapeId === 0) { continue; }
			const kind = CONTROL_KINDS[objectType.toLowerCase()] ?? 'formControl';
			const existing = controls.get(shapeId);
			const control: FormControl = existing ?? { info: { name: `${objectType} ${shapeId % 1024}`, kind }, shapeId };
			control.vml = shape;
			const info = control.info;
			if (info.kind === 'formControl') { info.kind = kind; }
			info.range ??= vmlRange(inner);
			const macro = displayMacro(clientDataValue(inner, 'FmlaMacro'));
			if (macro && !info.macro) { info.macro = macro; }
			const link = clientDataValue(inner, 'FmlaLink');
			if (link && !info.linkedCell) { info.linkedCell = link; }
			const input = clientDataValue(inner, 'FmlaRange');
			if (input && !info.inputRange) { info.inputRange = input; }
			const text = vmlText(inner);
			if (text && !['dropDown', 'listBox', 'scrollBar', 'spinner'].includes(info.kind)) { info.text = text; }
			if (/visibility:\s*hidden/.test(inner.slice(0, inner.indexOf('>')))) { info.hidden = true; }
			Object.assign(info, controlFormatOf(inner, info.kind));
			controls.set(shapeId, control);
		}
	}
	return [...controls.values()];
}

/**
 * What a form control's Format Control dialog offers, measured by having
 * Excel set each and save: a button's caption font, and a check box's or
 * option button's fill and line. All of it lives in the VML shape.
 */
export const CONTROL_FORMAT = SHEET_CONTROL_FORMAT;

/** Windows system colors as VML names them for a form control, at their default values. */
const SYSTEM_COLORS: Record<string, string> = {
	window: '#FFFFFF', windowtext: '#000000', buttonface: '#F0F0F0', buttontext: '#000000',
};

function vmlShapeColor(value: string | undefined): string | undefined {
	return vmlColorOf(value) ?? (value ? SYSTEM_COLORS[value.trim().split(/\s/)[0].toLowerCase()] : undefined);
}

/** A VML length in points, from the pt, px, mm or in it is written in. */
function vmlPoints(value: string | undefined): number | undefined {
	const m = /^\s*(-?[\d.]+(?:e-?\d+)?)\s*(pt|px|mm|in|cm)?\s*$/i.exec(value ?? '');
	if (!m) { return undefined; }
	const n = Number(m[1]);
	const unit = (m[2] ?? 'pt').toLowerCase();
	const points = unit === 'px' ? n * 0.75 : unit === 'mm' ? n * 72 / 25.4 : unit === 'cm' ? n * 72 / 2.54 : unit === 'in' ? n * 72 : n;
	return Math.round(points * 100) / 100;
}

function controlFormatOf(inner: string, kind: ShapeKind): Partial<ShapeInfo> {
	const out: Partial<ShapeInfo> = {};
	const tag = inner.slice(0, inner.indexOf('>') + 1);
	if (CONTROL_FORMAT.font.includes(kind)) {
		const font = vmlFontOf(inner);
		if (font) { out.font = font; }
	}
	if (CONTROL_FORMAT.fill.includes(kind)) {
		const fillColor = vmlShapeColor(attr(tag, 'fillcolor'));
		out.fill = attr(tag, 'filled') === 'f' ? { type: 'none' } : { type: 'solid', ...(fillColor ? { color: fillColor } : {}) };
		const lineColor = vmlShapeColor(attr(tag, 'strokecolor'));
		const weight = vmlPoints(attr(tag, 'strokeweight'));
		const line: ShapeLine = attr(tag, 'stroked') === 'f'
			? { type: 'none' }
			: { type: 'solid', ...(lineColor ? { color: lineColor } : {}), ...(weight && weight >= 0.25 ? { weight } : {}) };
		out.line = line;
	}
	return out;
}

/** A button caption's font: the VML <font> element, with <b>, <i> and <u> around the caption. */
export function vmlFontOf(inner: string): ShapeFont | undefined {
	const font = /<font\b([^>]*)>([\s\S]*?)<\/font>/.exec(inner);
	if (!font) { return undefined; }
	const tag = `<font ${font[1].replace(/\s+/g, ' ')}>`;
	const out: ShapeFont = {};
	const face = attr(tag, 'face');
	if (face) { out.name = face; }
	const size = Number(attr(tag, 'size') ?? 0);
	if (size) { out.size = size / 20; }
	const color = normalizeColor(attr(tag, 'color'));
	if (color) { out.color = color; }
	out.bold = /<b>/i.test(font[2]);
	out.italic = /<i>/i.test(font[2]);
	out.underline = /<u\b/i.test(font[2]);
	return out;
}

/** The mc:AlternateContent directly around an element, when there is one. */
function enclosingAlternateContent(xml: string, span: Span): Span | undefined {
	const before = xml.lastIndexOf('<mc:AlternateContent', span.start);
	if (before < 0) { return undefined; }
	const wrapper = findElement(xml, 'mc:AlternateContent', before);
	if (!wrapper || wrapper.end < span.end) { return undefined; }
	// Only the element and its mc:Choice, nothing else, inside.
	const inside = xml.slice(wrapper.openEnd, wrapper.end).replace(xml.slice(span.start, span.end), '');
	return /^\s*<mc:Choice\b[^>]*>\s*<\/mc:Choice>\s*(?:<mc:Fallback\/>|<mc:Fallback>\s*<\/mc:Fallback>)?\s*<\/mc:AlternateContent>$/.test(inside)
		? wrapper
		: undefined;
}

export interface SheetShapes {
	parts: SheetParts;
	drawing: DrawingShape[];
	controls: FormControl[];
	/** Where each form control's DrawingML twin stacks, by shape id. */
	twinIndex: Map<number, number>;
}

export function readSheet(pkg: Package, sheet: { name: string; path: string }): SheetShapes {
	// The sheet part is read once and shared: it holds the rows as well, and
	// inflating it is most of what listing a large sheet's shapes costs.
	const sheetXml = pkg.read(sheet.path);
	const parts = sheetParts(pkg, sheet, sheetXml);
	const controls = readControls(pkg, parts, sheetXml);
	const ids = new Set(controls.map((c) => c.shapeId));
	const read = parts.drawingPath && pkg.has(parts.drawingPath)
		? readDrawing(pkg, parts.drawingPath, ids, workbookTheme(pkg))
		: { shapes: [], twinIndex: new Map<number, number>() };
	for (const control of controls) {
		const index = read.twinIndex.get(control.shapeId);
		if (index !== undefined) { control.info.zOrder = index + 1; }
	}
	return { parts, drawing: read.shapes, controls, twinIndex: read.twinIndex };
}

/** Every shape on a sheet, top level only; a group lists its members. */
export function listSheetShapes(zip: ZipArchive, sheet: { name: string; path: string }): ShapeInfo[] {
	const { drawing, controls } = readSheet(new Package(zip), sheet);
	return [...drawing.filter((s) => !s.inGroup).map((s) => s.info), ...controls.map((c) => c.info)];
}
