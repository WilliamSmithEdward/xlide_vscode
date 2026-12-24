// Worksheet shapes: what agents can see and change on a sheet's drawing layer.
//
// A sheet's shapes live in its drawing part (xl/drawings/drawingN.xml,
// DrawingML), each in a cell anchor that Excel positions it by - the a:xfrm
// inside is ignored. A shape's OnAction is its `macro` attribute. Form
// controls are older, and Excel keeps each in four places that have to
// agree: a VML shape (xl/drawings/vmlDrawingN.vml, which cell notes share),
// an entry in the sheet's <controls>, a ctrlProp part, and a hidden DrawingML
// twin with the same id in the drawing part; Excel 2010 and later place a
// control by the anchors of the last two. ActiveX controls are listed, not
// edited: they run event procedures in the sheet's module, not a macro.
// Every layout here was read from files Excel 16 saved, and each edit was
// checked by having Excel open the result.

import { ZipArchive } from './zip';
import {
	Package,
	attr,
	children,
	encodeXml,
	findElement,
	splice,
	withAttr,
	type Span,
} from './ooxml';
import {
	PRESET_GEOMETRY,
	PRESET_LABELS,
	ShapeError,
	lookOf,
	restackedIndex,
	withDrawingText as withDrawingTextBody,
	type ShapeEdit,
	type ShapeInfo,
	type PresetShapeType,
	type ZOrderCommand,
} from './shapes';
import {
	checkedRotation,
	isQuarterTurned,
	normalizeColor,
	withDrawingFont,
	withFill,
	withLine,
	withRotation,
	withVmlFill,
	withVmlLine,
	withVmlStyle,
	type FontEdit,
	type ShapeFont,
} from './shapeFormat';
import { sheetGrid, type GridMarker } from './xlsxGrid';
import {
	SHEET_CAPTIONED,
	SHEET_LINKED,
	SHEET_LISTED,
} from './shapeCapabilities';
import {
	CONTENT_TYPE,
	CONTROL_FORMAT,
	FORMATTABLE,
	NS,
	REL,
	anchorMarkers,
	controlReference,
	drawingEntries,
	listSheetShapes,
	markerXml,
	parseRange,
	readMarker,
	readSheet,
	vmlFontOf,
	type CellBox,
	type DrawingShape,
	type FormControl,
	type SheetParts,
	type SheetShapes,
} from './xlsxShapesRead';

export { listSheetShapes };
export type { ShapeEdit, ShapeInfo } from './shapes';

// ------------------------------------------------------------------ editing

type Target =
	| { kind: 'drawing'; shape: DrawingShape }
	| { kind: 'control'; control: FormControl };

function findTarget(shapes: SheetShapes, name: string, sheet: string): Target {
	const lower = name.toLowerCase();
	const matches: Target[] = [
		...shapes.drawing.filter((s) => s.info.name.toLowerCase() === lower).map((shape) => ({ kind: 'drawing' as const, shape })),
		...shapes.controls.filter((c) => c.info.name.toLowerCase() === lower).map((control) => ({ kind: 'control' as const, control })),
	];
	if (matches.length === 0) {
		throw new ShapeError(`No shape named '${name}' on sheet '${sheet}'.`);
	}
	if (matches.length > 1) {
		throw new ShapeError(`${matches.length} shapes on sheet '${sheet}' are named '${name}'; rename one in Excel first.`);
	}
	return matches[0];
}

function assertNameFree(shapes: SheetShapes, name: string, sheet: string): void {
	const lower = name.toLowerCase();
	if ([...shapes.drawing, ...shapes.controls].some((s) => s.info.name.toLowerCase() === lower)) {
		throw new ShapeError(`Sheet '${sheet}' already has a shape named '${name}'.`);
	}
}

/** The refusal for a property a kind of shape does not have. */
function notFor(shape: ShapeInfo, what: string): ShapeError {
	return new ShapeError(`'${shape.name}' is a ${shape.kind}, which has no ${what} XLIDE sets.`);
}

/** A shape element with its properties element rewritten by `change`. */
function withProperties(elementXml: string, name: string, change: (propsXml: string, propsName: string) => string): string {
	const openEnd = elementXml.indexOf('>') + 1;
	const wanted = name === 'xdr:grpSp' ? 'xdr:grpSpPr' : 'xdr:spPr';
	const props = children(elementXml, openEnd, elementXml.length).find((child) => child.name === wanted);
	if (!props) {
		throw new ShapeError(`The shape has no ${wanted}; the drawing part is not one Excel wrote.`);
	}
	return splice(elementXml, props, change(elementXml.slice(props.start, props.end), wanted));
}

/** The format edits a drawing shape's own element takes: fill, line, font and rotation. */
function formattedElement(elementXml: string, shape: DrawingShape, edit: ShapeEdit): string {
	const { info } = shape;
	let out = elementXml;
	if (edit.fill !== undefined) {
		if (!FORMATTABLE.fill.includes(info.kind)) { throw notFor(info, 'fill'); }
		out = withProperties(out, shape.element.name, (props, name) => withFill(props, name, edit.fill!));
	}
	if (edit.line !== undefined) {
		if (!FORMATTABLE.line.includes(info.kind)) { throw notFor(info, 'outline'); }
		out = withProperties(out, shape.element.name, (props, name) => withLine(props, name, edit.line!));
	}
	if (edit.font !== undefined) {
		const body = /<xdr:txBody>[\s\S]*<\/xdr:txBody>/.exec(out);
		if (!FORMATTABLE.font.includes(info.kind) || !body) { throw notFor(info, 'text to give a font'); }
		out = out.replace(body[0], () => withDrawingFont(body[0], edit.font!));
	}
	if (edit.rotation !== undefined) {
		if (!FORMATTABLE.rotation.includes(info.kind)) { throw notFor(info, 'rotation'); }
		out = withProperties(out, shape.element.name, (props) => {
			const xfrm = findElement(props, 'a:xfrm');
			if (!xfrm) {
				throw new ShapeError(`'${info.name}' has no a:xfrm to rotate; the drawing part is not one Excel wrote.`);
			}
			const tag = props.slice(xfrm.start, xfrm.openEnd);
			return props.slice(0, xfrm.start) + withRotation(tag, edit.rotation!) + props.slice(xfrm.openEnd);
		});
	}
	return out;
}

/**
 * An anchor turned a quarter about its center: what Excel stores for a
 * shape whose rotation crosses 45 or 135 degrees, since it keeps the box of
 * a shape turned between 45 and 135 (or 225 and 315) as that box turned 90.
 */
function quarterTurnedAnchor(anchorXml: string, sheetXml: string): string {
	const grid = sheetGrid(sheetXml);
	const swapped = (x: number, y: number, cx: number, cy: number): { from: GridMarker; to: GridMarker; cx: number; cy: number } => {
		const centerX = x + cx / 2;
		const centerY = y + cy / 2;
		const left = centerX - cy / 2;
		const top = centerY - cx / 2;
		return { from: grid.marker(left, top), to: grid.marker(left + cy, top + cx), cx: cy, cy: cx };
	};
	const markerAt = (name: 'from' | 'to', m: GridMarker): string => markerXml(name, 'xdr:', m.col, m.row, m.colOff, m.rowOff);
	if (anchorXml.startsWith('<xdr:twoCellAnchor')) {
		const from = readMarker(anchorXml, 'from', 'xdr:');
		const to = readMarker(anchorXml, 'to', 'xdr:');
		if (!from || !to) { return anchorXml; }
		const a = grid.position(from);
		const b = grid.position(to);
		const box = swapped(a.x, a.y, b.x - a.x, b.y - a.y);
		return anchorXml.replace(/<xdr:from>[\s\S]*?<\/xdr:to>/, markerAt('from', box.from) + markerAt('to', box.to));
	}
	const ext = /<xdr:ext\b[^>]*>/.exec(anchorXml)?.[0];
	if (!ext) { return anchorXml; }
	const cx = Number(attr(ext, 'cx') ?? 0);
	const cy = Number(attr(ext, 'cy') ?? 0);
	const newExt = `<xdr:ext cx="${cy}" cy="${cx}"/>`;
	if (anchorXml.startsWith('<xdr:oneCellAnchor')) {
		const from = readMarker(anchorXml, 'from', 'xdr:');
		if (!from) { return anchorXml; }
		const a = grid.position(from);
		const box = swapped(a.x, a.y, cx, cy);
		return anchorXml.replace(/<xdr:from>[\s\S]*?<\/xdr:from>/, markerAt('from', box.from)).replace(ext, newExt);
	}
	const pos = /<xdr:pos\b[^>]*>/.exec(anchorXml)?.[0];
	if (!pos) { return anchorXml; }
	const x = Number(attr(pos, 'x') ?? 0);
	const y = Number(attr(pos, 'y') ?? 0);
	const newPos = `<xdr:pos x="${Math.round(x + cx / 2 - cy / 2)}" y="${Math.round(y + cy / 2 - cx / 2)}"/>`;
	return anchorXml.replace(pos, newPos).replace(ext, newExt);
}

/** A drawing part with one of its entries moved by a z-order command. */
function restacked(xml: string, index: number, command: ZOrderCommand): string {
	const entries = drawingEntries(xml);
	const target = restackedIndex(index, entries.length, command);
	if (target === index) { return xml; }
	const moving = entries[index].entry;
	const entryXml = xml.slice(moving.start, moving.end);
	const without = splice(xml, moving, '');
	const rest = drawingEntries(without);
	const at = target < rest.length ? rest[target].entry.start : without.lastIndexOf('</xdr:wsDr>');
	return without.slice(0, at) + entryXml + without.slice(at);
}

function updateDrawingShape(pkg: Package, parts: SheetParts, shapes: SheetShapes, shape: DrawingShape, edit: ShapeEdit): void {
	const path = parts.drawingPath!;
	const xml = pkg.read(path);
	const { element, anchor } = shape;
	let elementXml = formattedElement(xml.slice(element.start, element.end), shape, edit);
	if (edit.text !== undefined) {
		const body = /<xdr:txBody>[\s\S]*<\/xdr:txBody>/.exec(elementXml);
		if (!body || (shape.info.kind !== 'shape' && shape.info.kind !== 'textBox')) {
			throw new ShapeError(`'${shape.info.name}' is a ${shape.info.kind}, which holds no text.`);
		}
		elementXml = elementXml.replace(body[0], () => withDrawingTextBody(body[0], edit.text!, 'xdr:txBody'));
	}
	if (edit.macro !== undefined) {
		if (shape.info.kind === 'group') {
			throw new ShapeError(`'${shape.info.name}' is a group, which Excel runs no macro for; assign the macro to a shape in it.`);
		}
		const startTag = elementXml.slice(0, elementXml.indexOf('>') + 1);
		elementXml = withAttr(startTag, 'macro', edit.macro || '') + elementXml.slice(startTag.length);
	}
	if (edit.newName !== undefined || edit.altText !== undefined || edit.hidden !== undefined) {
		const cNvPr = /<xdr:cNvPr\b[^>]*>/.exec(elementXml)![0];
		let updated = cNvPr;
		if (edit.newName !== undefined) {
			assertNameFree(shapes, edit.newName, parts.name);
			updated = withAttr(updated, 'name', edit.newName);
		}
		if (edit.altText !== undefined) { updated = withAttr(updated, 'descr', edit.altText || undefined); }
		if (edit.hidden !== undefined) { updated = withAttr(updated, 'hidden', edit.hidden ? '1' : undefined); }
		elementXml = elementXml.replace(cNvPr, () => updated);
	}
	if (edit.linkedCell !== undefined || edit.inputRange !== undefined) {
		throw new ShapeError(`'${shape.info.name}' is not a form control, so it has no ${edit.linkedCell !== undefined ? 'cell link' : 'input range'}.`);
	}
	// The shape sits inside its anchor, so the anchor is rebuilt around it.
	const before = xml.slice(anchor.start, element.start);
	const after = xml.slice(element.end, anchor.end);
	let anchorXml = before + elementXml + after;
	if (edit.range !== undefined) {
		if (shape.inGroup) {
			throw new ShapeError(`'${shape.info.name}' is in a group; move the group instead.`);
		}
		if (!anchorXml.startsWith('<xdr:twoCellAnchor')) {
			throw new ShapeError(`'${shape.info.name}' is anchored to one cell or to a position, and XLIDE moves only shapes anchored to cells at both corners.`);
		}
		anchorXml = anchorXml.replace(/<xdr:from>[\s\S]*?<\/xdr:to>/, anchorMarkers(parseRange(edit.range), 'xdr:'));
	} else if (edit.rotation !== undefined && !shape.inGroup
		&& isQuarterTurned(shape.info.rotation) !== isQuarterTurned(checkedRotation(edit.rotation))) {
		// Cells given with the rotation are taken as the anchor already.
		anchorXml = quarterTurnedAnchor(anchorXml, pkg.read(parts.path));
	}
	let written = splice(xml, anchor, anchorXml);
	if (edit.zOrder !== undefined) {
		if (shape.inGroup) {
			throw new ShapeError(`'${shape.info.name}' is in a group; it stacks with the group, so restack the group.`);
		}
		written = restacked(written, shape.index, edit.zOrder);
	}
	pkg.write(path, written);
}

function deleteDrawingShape(pkg: Package, parts: SheetParts, shape: DrawingShape): void {
	if (shape.inGroup) {
		throw new ShapeError(`'${shape.info.name}' is in a group; delete the group, or ungroup it in Excel first.`);
	}
	const path = parts.drawingPath!;
	const xml = pkg.read(path);
	const removed = xml.slice(shape.entry.start, shape.entry.end);
	const rest = splice(xml, shape.entry, '');
	pkg.write(path, rest);
	// A picture's image and a chart's parts go with it, unless still used.
	for (const id of [...removed.matchAll(/\br:(?:embed|link|id)="([^"]+)"/g)].map((m) => m[1])) {
		if (new RegExp(`\\br:(?:embed|link|id)="${id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"`).test(rest)) { continue; }
		const rel = pkg.relationships(path).find((r) => r.id === id);
		pkg.removeRelationship(path, id);
		if (rel && pkg.has(rel.path) && !pkg.isReferenced(rel.path)) { pkg.removePart(rel.path); }
	}
	removeDrawingIfEmpty(pkg, parts);
}

/** A drawing part left with no shapes goes, with the sheet's reference to it. */
function removeDrawingIfEmpty(pkg: Package, parts: SheetParts): void {
	const path = parts.drawingPath!;
	const xml = pkg.read(path);
	const root = findElement(xml, 'xdr:wsDr')!;
	if (children(xml, root.openEnd, root.end - '</xdr:wsDr>'.length).length > 0) { return; }
	pkg.write(parts.path, pkg.read(parts.path).replace(/<drawing\b[^>]*\/>/, ''));
	pkg.removeRelationship(parts.path, parts.drawingRel!);
	pkg.removePart(path);
}

// Form controls -------------------------------------------------------------

function setClientData(vmlShape: string, name: string, value: string | undefined, before: string[]): string {
	const element = new RegExp(`\\s*<x:${name}>[\\s\\S]*?</x:${name}>`);
	const stripped = vmlShape.replace(element, '');
	if (value === undefined) { return stripped; }
	const tag = `\n   <x:${name}>${encodeXml(value)}</x:${name}>`;
	for (const next of before) {
		const at = stripped.search(new RegExp(`\\s*<x:${next}[\\s/>]`));
		if (at >= 0) { return stripped.slice(0, at) + tag + stripped.slice(at); }
	}
	return stripped.replace(/\s*<\/x:ClientData>/, (close) => tag + close);
}

function vmlAnchor(box: CellBox): string {
	return `\n    ${box.c1}, 0, ${box.r1}, 0, ${box.c2 + 1}, 0, ${box.r2 + 1}, 0`;
}

/** A caption wrapped the way Excel marks it bold, italic or underlined inside the VML font. */
function wrappedCaption(caption: string, font: ShapeFont | undefined): string {
	let out = caption;
	if (font?.underline) { out = `<u>${out}</u>`; }
	if (font?.italic) { out = `<i>${out}</i>`; }
	if (font?.bold) { out = `<b>${out}</b>`; }
	return out;
}

/** A VML shape with its caption's font changed: the <font> element and the wrapping inside it. */
function withVmlFont(shapeXml: string, font: FontEdit): string {
	return shapeXml.replace(/<font\b([^>]*)>([\s\S]*?)<\/font>/, (whole, attrs: string, content: string) => {
		const next: ShapeFont = { ...vmlFontOf(whole), ...font };
		let tag = `<font${attrs.replace(/\s+/g, ' ')}>`;
		if (font.name !== undefined) { tag = withAttr(tag, 'face', font.name.trim()); }
		if (font.size !== undefined) { tag = withAttr(tag, 'size', String(Math.round(font.size * 20))); }
		// A caption with no color of its own is black, which is what Excel
		// writes for one.
		if (font.color !== undefined) { tag = withAttr(tag, 'color', normalizeColor(font.color) ?? '#000000'); }
		return `${tag}${wrappedCaption(content.replace(/<\/?(?:b|i|u)\b[^>]*>/gi, ''), next)}</font>`;
	});
}

/** A VML shape's own style attribute, which Excel quotes with apostrophes, with one property set. */
function withVmlShapeStyle(shapeXml: string, name: string, value: string | undefined): string {
	return shapeXml.replace(/\bstyle=(['"])([\s\S]*?)\1/, (_m, quote: string, style: string) =>
		`style=${quote}${withVmlStyle(style.replace(/\s*\n\s*/g, ' '), name, value)}${quote}`);
}

/** The DrawingML twin of a form control in the drawing part, found by id. */
function controlTwin(pkg: Package, parts: SheetParts, shapeId: number): { entry: Span; anchor: Span; xml: string } | undefined {
	if (!parts.drawingPath || !pkg.has(parts.drawingPath)) { return undefined; }
	const xml = pkg.read(parts.drawingPath);
	const root = findElement(xml, 'xdr:wsDr');
	if (!root) { return undefined; }
	for (const entry of children(xml, root.openEnd, root.end - '</xdr:wsDr>'.length)) {
		const inner = xml.slice(entry.start, entry.end);
		if (new RegExp(`<xdr:cNvPr\\b[^>]*\\bid="${shapeId}"`).test(inner)) {
			const anchor = findElement(xml, 'xdr:twoCellAnchor', entry.start, entry.end) ?? entry;
			return { entry, anchor, xml };
		}
	}
	return undefined;
}

function updateControl(pkg: Package, parts: SheetParts, shapes: SheetShapes, control: FormControl, edit: ShapeEdit): void {
	const { info } = control;
	if (info.kind === 'activeX') {
		throw new ShapeError(`'${info.name}' is an ActiveX control, which XLIDE does not edit; its code is event procedures in the sheet's module, such as ${info.name}_Click.`);
	}
	const captioned = SHEET_CAPTIONED.includes(info.kind);
	const linked = SHEET_LINKED.includes(info.kind);
	if (edit.text !== undefined && !captioned) {
		throw new ShapeError(`'${info.name}' is a ${info.kind}, which has no caption.`);
	}
	if (edit.linkedCell !== undefined && !linked) {
		throw new ShapeError(`'${info.name}' is a ${info.kind}, which has no cell link.`);
	}
	if (edit.inputRange !== undefined && !SHEET_LISTED.includes(info.kind)) {
		throw new ShapeError(`'${info.name}' is a ${info.kind}; only a drop-down or list box has an input range.`);
	}
	if (edit.rotation !== undefined) {
		throw new ShapeError(`'${info.name}' is a form control, which Excel does not rotate.`);
	}
	if (edit.font !== undefined && !CONTROL_FORMAT.font.includes(info.kind)) {
		throw new ShapeError(`'${info.name}' is a ${info.kind}; of the form controls only a button's caption takes a font in Excel.`);
	}
	if ((edit.fill !== undefined || edit.line !== undefined) && !CONTROL_FORMAT.fill.includes(info.kind)) {
		throw new ShapeError(`'${info.name}' is a ${info.kind}; of the form controls only a check box and an option button take a fill and a line in Excel.`);
	}
	if ((edit.font !== undefined || edit.fill !== undefined || edit.line !== undefined || edit.hidden !== undefined) && !control.vml) {
		throw new ShapeError(`'${info.name}' has no VML shape, where Excel keeps a form control's look; change it in Excel.`);
	}
	const twinIndex = shapes.twinIndex.get(control.shapeId);
	if (edit.zOrder !== undefined && twinIndex === undefined) {
		throw new ShapeError(`'${info.name}' has no drawing twin to stack by, as in a file Excel 2007 wrote; restack it in Excel.`);
	}
	if (edit.newName !== undefined) { assertNameFree(shapes, edit.newName, parts.name); }
	const box = edit.range !== undefined ? parseRange(edit.range) : undefined;

	// The VML shape.
	if (control.vml && parts.vmlPath) {
		const vml = pkg.read(parts.vmlPath);
		let shape = vml.slice(control.vml.start, control.vml.end);
		if (edit.hidden !== undefined) {
			shape = withVmlShapeStyle(shape, 'visibility', edit.hidden ? 'hidden' : undefined);
		}
		if (edit.fill !== undefined) { shape = withVmlFill(shape, edit.fill); }
		if (edit.line !== undefined) { shape = withVmlLine(shape, edit.line); }
		if (edit.macro !== undefined) {
			shape = setClientData(shape, 'FmlaMacro', edit.macro || undefined, ['TextHAlign', 'TextVAlign', 'LockText', 'FmlaLink', 'Val']);
		}
		if (edit.linkedCell !== undefined) {
			shape = setClientData(shape, 'FmlaLink', edit.linkedCell || undefined, ['NoThreeD', 'Val', 'FmlaRange']);
		}
		if (edit.inputRange !== undefined) {
			shape = setClientData(shape, 'FmlaRange', edit.inputRange || undefined, ['Sel', 'NoThreeD2', 'SelType', 'LCT', 'DropStyle', 'DropLines']);
		}
		if (box) {
			shape = shape.replace(/(<x:Anchor>)[\s\S]*?(<\/x:Anchor>)/, `$1${vmlAnchor(box)}$2`);
		}
		if (edit.text !== undefined) {
			shape = shape.replace(/(<v:textbox\b[^>]*>\s*<div\b[^>]*>)[\s\S]*?(<\/div>\s*<\/v:textbox>)/, (_m, open: string, close: string) => {
				const font = /<font\b[^>]*>/.exec(shape)?.[0];
				// A bold or italic caption stays so when its words change.
				const lines = wrappedCaption(edit.text!.split(/\r?\n/).map(encodeXml).join('<br>'), vmlFontOf(shape));
				return `${open}${font ? `${font}${lines}</font>` : lines}${close}`;
			});
		}
		if (edit.font !== undefined) { shape = withVmlFont(shape, edit.font); }
		pkg.write(parts.vmlPath, splice(vml, control.vml, shape));
	}

	// The <controls> entry.
	if (control.control) {
		const sheet = pkg.read(parts.path);
		let entry = sheet.slice(control.control.start, control.control.end);
		if (edit.newName !== undefined) {
			const tag = entry.slice(0, entry.indexOf('>') + 1);
			entry = withAttr(tag, 'name', edit.newName) + entry.slice(tag.length);
		}
		if (edit.macro !== undefined || edit.altText !== undefined) {
			const controlPr = /<controlPr\b[^>]*>/.exec(entry)![0];
			let updated = controlPr;
			if (edit.macro !== undefined) { updated = withAttr(updated, 'macro', edit.macro || undefined); }
			if (edit.altText !== undefined) { updated = withAttr(updated, 'altText', edit.altText || undefined); }
			entry = entry.replace(controlPr, () => updated);
		}
		if (box) {
			entry = entry.replace(/<from>[\s\S]*?<\/to>/, anchorMarkers(box, ''));
		}
		pkg.write(parts.path, splice(sheet, control.control, entry));
	}

	// The ctrlProp part.
	if (control.ctrlPropPath && pkg.has(control.ctrlPropPath) && (edit.linkedCell !== undefined || edit.inputRange !== undefined)) {
		const xml = pkg.read(control.ctrlPropPath);
		const tag = /<formControlPr\b[^>]*>/.exec(xml)![0];
		let updated = tag;
		if (edit.linkedCell !== undefined) { updated = withAttr(updated, 'fmlaLink', edit.linkedCell || undefined); }
		if (edit.inputRange !== undefined) { updated = withAttr(updated, 'fmlaRange', edit.inputRange || undefined); }
		pkg.write(control.ctrlPropPath, xml.replace(tag, () => updated));
	}

	// The hidden DrawingML twin.
	const twin = controlTwin(pkg, parts, control.shapeId);
	if (twin) {
		let entry = twin.xml.slice(twin.entry.start, twin.entry.end);
		const cNvPr = /<xdr:cNvPr\b[^>]*>/.exec(entry)![0];
		let updated = cNvPr;
		if (edit.newName !== undefined) { updated = withAttr(updated, 'name', edit.newName); }
		if (edit.altText !== undefined) { updated = withAttr(updated, 'descr', edit.altText || undefined); }
		entry = entry.replace(cNvPr, () => updated);
		if (edit.text !== undefined) {
			const body = /<xdr:txBody>[\s\S]*<\/xdr:txBody>/.exec(entry);
			if (body) { entry = entry.replace(body[0], () => withDrawingTextBody(body[0], edit.text!, 'xdr:txBody')); }
		}
		if (edit.font !== undefined) {
			// Excel keeps the twin's run properties in step with the VML font.
			const body = /<xdr:txBody>[\s\S]*<\/xdr:txBody>/.exec(entry);
			if (body) { entry = entry.replace(body[0], () => withDrawingFont(body[0], edit.font!)); }
		}
		if (box) {
			entry = entry.replace(/<xdr:from>[\s\S]*?<\/xdr:to>/, anchorMarkers(box, 'xdr:'));
		}
		let drawing = splice(twin.xml, twin.entry, entry);
		if (edit.zOrder !== undefined) { drawing = restacked(drawing, twinIndex!, edit.zOrder); }
		pkg.write(parts.drawingPath!, drawing);
	}
}

function deleteControl(pkg: Package, parts: SheetParts, control: FormControl): void {
	if (control.info.kind === 'activeX') {
		throw new ShapeError(`'${control.info.name}' is an ActiveX control, which XLIDE does not remove; delete it in Excel.`);
	}
	// The <controls> entry first: its place was found in the sheet as it was read.
	if (control.controlEntry) {
		let sheet = splice(pkg.read(parts.path), control.controlEntry, '');
		// A <controls> left empty goes, with the mc:AlternateContent Excel puts around it.
		sheet = sheet.replace(/<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<controls>\s*<\/controls>\s*<\/mc:Choice>\s*(?:<mc:Fallback\/>|<mc:Fallback>\s*<\/mc:Fallback>)?\s*<\/mc:AlternateContent>|<controls>\s*<\/controls>/, '');
		pkg.write(parts.path, sheet);
	}
	if (control.vml && parts.vmlPath) {
		const vml = splice(pkg.read(parts.vmlPath), control.vml, '');
		pkg.write(parts.vmlPath, vml);
		// A VML part left with no shapes goes; one that still holds notes stays.
		if (!/<v:shape\b/.test(vml)) {
			pkg.write(parts.path, pkg.read(parts.path).replace(/<legacyDrawing\b[^>]*\/>/, ''));
			pkg.removeRelationship(parts.path, parts.vmlRel!);
			pkg.removePart(parts.vmlPath);
		}
	}
	if (control.ctrlPropRel) {
		pkg.removeRelationship(parts.path, control.ctrlPropRel);
		if (control.ctrlPropPath && pkg.has(control.ctrlPropPath)) { pkg.removePart(control.ctrlPropPath); }
	}
	const twin = controlTwin(pkg, parts, control.shapeId);
	if (twin) {
		pkg.write(parts.drawingPath!, splice(twin.xml, twin.entry, ''));
		removeDrawingIfEmpty(pkg, parts);
	}
}

// Adding ---------------------------------------------------------------------

/** Where an element goes in a worksheet, in the order the schema fixes. */
const SHEET_TAIL_ORDER = [
	'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls',
	'webPublishItems', 'tableParts', 'extLst',
];

/** Insert `text` as the worksheet child `name`, before the children the schema puts after it. */
function insertSheetChild(sheet: string, name: string, text: string): string {
	const later = SHEET_TAIL_ORDER.slice(SHEET_TAIL_ORDER.indexOf(name) + 1);
	// Excel wraps <controls> and <oleObjects> in mc:AlternateContent.
	const candidates = [
		...later.map((next) => sheet.search(new RegExp(`<${next}[\\s/>]`))),
		...(later.includes('controls') || later.includes('oleObjects')
			? [sheet.search(/<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<(?:controls|oleObjects)[\s>]/)]
			: []),
	].filter((at) => at >= 0);
	const at = candidates.length > 0 ? Math.min(...candidates) : sheet.lastIndexOf('</worksheet>');
	return sheet.slice(0, at) + text + sheet.slice(at);
}

/** The sheet's drawing part, made when it has none. */
function ensureDrawing(pkg: Package, parts: SheetParts): string {
	if (parts.drawingPath && pkg.has(parts.drawingPath)) { return parts.drawingPath; }
	const path = pkg.freePath('xl/drawings/drawing', '.xml');
	pkg.write(path, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
		+ `<xdr:wsDr xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}"></xdr:wsDr>`);
	pkg.addOverride(path, CONTENT_TYPE.drawing);
	const id = pkg.addRelationship(parts.path, REL.drawing, path);
	pkg.write(parts.path, insertSheetChild(pkg.read(parts.path), 'drawing', `<drawing r:id="${id}"/>`));
	parts.drawingPath = path;
	parts.drawingRel = id;
	return path;
}

/** The next cNvPr id free in a drawing, below the range VML controls take. */
function nextDrawingId(xml: string, taken: ReadonlySet<number>): number {
	const ids = [...xml.matchAll(/<xdr:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1])).filter((id) => id < 1024);
	let id = Math.max(1, ...ids) + 1;
	while (taken.has(id)) { id++; }
	return id;
}

/** The style Excel 16 gives a new AutoShape: the theme's first accent, white text. */
const AUTOSHAPE_STYLE = '<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="15000"/></a:schemeClr></a:lnRef>'
	+ '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
	+ '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>';

/** What Excel 16 gives a new text box: white fill, a grey line, dark text. */
const TEXTBOX_FILL = '<a:solidFill><a:schemeClr val="lt1"/></a:solidFill><a:ln w="9525" cmpd="sng"><a:solidFill>'
	+ '<a:schemeClr val="lt1"><a:shade val="50000"/></a:schemeClr></a:solidFill></a:ln>';
const TEXTBOX_STYLE = '<xdr:style><a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="0">'
	+ '<a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef>'
	+ '<a:fontRef idx="minor"><a:schemeClr val="dk1"/></a:fontRef></xdr:style>';

function addDrawingShape(pkg: Package, parts: SheetParts, shapes: SheetShapes, edit: ShapeEdit, box: CellBox): string {
	const path = ensureDrawing(pkg, parts);
	const xml = pkg.read(path);
	const taken = new Set(shapes.controls.map((c) => c.shapeId));
	const id = nextDrawingId(xml, taken);
	const textBox = edit.type === 'textBox';
	const type = edit.type as PresetShapeType;
	const preset = textBox
		? { prst: 'rect', label: 'TextBox' }
		: { prst: PRESET_GEOMETRY[type], label: PRESET_LABELS[type] };
	const name = edit.name ?? `${preset.label} ${id - 1}`;
	assertNameFree(shapes, name, parts.name);
	const descr = edit.altText ? ` descr="${encodeXml(edit.altText)}"` : '';
	const body = withDrawingTextBody(
		`<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"${textBox ? ' vert="horz"' : ''} rtlCol="0" anchor="t"/><a:lstStyle/></xdr:txBody>`,
		edit.text ?? '',
		'xdr:txBody',
	);
	const shape = `<xdr:twoCellAnchor>${anchorMarkers(box, 'xdr:')}`
		+ `<xdr:sp macro="${encodeXml(edit.macro ?? '')}" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${encodeXml(name)}"${descr}/>`
		+ `<xdr:cNvSpPr${textBox ? ' txBox="1"' : ''}/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>`
		+ `<a:prstGeom prst="${preset.prst}"><a:avLst/></a:prstGeom>${textBox ? TEXTBOX_FILL : ''}</xdr:spPr>`
		+ `${textBox ? TEXTBOX_STYLE : AUTOSHAPE_STYLE}${body}</xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;
	pkg.write(path, xml.replace(/<\/xdr:wsDr>\s*$/, () => `${shape}</xdr:wsDr>`));
	return name;
}

/** The VML shape type every form control refers to. */
const CONTROL_SHAPETYPE = '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201"\n'
	+ '  path="m,l,21600r21600,l21600,xe">\n  <v:stroke joinstyle="miter"/>\n'
	+ '  <v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>\n'
	+ '  <o:lock v:ext="edit" shapetype="t"/>\n </v:shapetype>';

/**
 * The sheet's VML part and the next shape id free in its id block, made when
 * the sheet has none. VML shape ids are 1024 per block, and each VML part of
 * the workbook takes its own block, named by o:idmap.
 */
function ensureVml(pkg: Package, parts: SheetParts): { path: string; shapeId: number } {
	if (parts.vmlPath && pkg.has(parts.vmlPath)) {
		let vml = pkg.read(parts.vmlPath);
		const block = Number(/<o:idmap\b[^>]*\bdata="(\d+)/.exec(vml)?.[1] ?? 1);
		const ids = [...vml.matchAll(/\bid="_x0000_s(\d+)"/g)].map((m) => Number(m[1]));
		if (!vml.includes('id="_x0000_t201"')) {
			vml = vml.replace(/(<\/o:shapelayout>)/, `$1${CONTROL_SHAPETYPE}`);
			pkg.write(parts.vmlPath, vml);
		}
		return { path: parts.vmlPath, shapeId: Math.max(block * 1024, ...ids) + 1 };
	}
	const blocks = pkg.names().filter((name) => /\.vml$/i.test(name))
		.flatMap((name) => [...pkg.read(name).matchAll(/<o:idmap\b[^>]*\bdata="([\d,]+)"/g)].flatMap((m) => m[1].split(',').map(Number)));
	const block = Math.max(0, ...blocks) + 1;
	const path = pkg.freePath('xl/drawings/vmlDrawing', '.vml');
	pkg.write(path, '<xml xmlns:v="urn:schemas-microsoft-com:vml"\n xmlns:o="urn:schemas-microsoft-com:office:office"\n'
		+ ` xmlns:x="urn:schemas-microsoft-com:office:excel">\n <o:shapelayout v:ext="edit">\n  <o:idmap v:ext="edit" data="${block}"/>\n`
		+ ` </o:shapelayout>${CONTROL_SHAPETYPE}</xml>`);
	pkg.ensureDefault('vml', CONTENT_TYPE.vml);
	const id = pkg.addRelationship(parts.path, REL.vmlDrawing, path);
	pkg.write(parts.path, insertSheetChild(pkg.read(parts.path), 'legacyDrawing', `<legacyDrawing r:id="${id}"/>`));
	parts.vmlPath = path;
	parts.vmlRel = id;
	return { path, shapeId: block * 1024 + 1 };
}

function addButton(pkg: Package, parts: SheetParts, shapes: SheetShapes, edit: ShapeEdit, box: CellBox): string {
	const { path: vmlPath, shapeId } = ensureVml(pkg, parts);
	const name = edit.name ?? `Button ${shapeId % 1024}`;
	assertNameFree(shapes, name, parts.name);
	const caption = encodeXml(edit.text ?? name).split(/\r?\n/).join('<br>');
	const macro = edit.macro ? `\n   <x:FmlaMacro>${encodeXml(edit.macro)}</x:FmlaMacro>` : '';
	// The VML shape, as Excel 16 writes a new button. Excel places the button
	// by the anchors below; the margins only serve readers of VML alone.
	const vml = pkg.read(vmlPath);
	pkg.write(vmlPath, vml.replace(/<\/xml>\s*$/, () => `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t201" style='position:absolute;\n`
		+ `  margin-left:${box.c1 * 48}pt;margin-top:${box.r1 * 14.5}pt;width:${(box.c2 - box.c1 + 1) * 48}pt;`
		+ `height:${(box.r2 - box.r1 + 1) * 14.5}pt;z-index:1;\n  mso-wrap-style:tight' o:button="t" fillcolor="buttonFace [67]" o:insetmode="auto">\n`
		+ '  <v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>\n  <o:lock v:ext="edit" rotation="t"/>\n'
		+ `  <v:textbox style='mso-direction-alt:auto' o:singleclick="f">\n   <div style='text-align:center'><font face="Calibri" size="220"\n`
		+ `   color="#000000">${caption}</font></div>\n  </v:textbox>\n  <x:ClientData ObjectType="Button">\n   <x:Anchor>${vmlAnchor(box)}</x:Anchor>\n`
		+ `   <x:PrintObject>False</x:PrintObject>\n   <x:AutoFill>False</x:AutoFill>${macro}\n`
		+ '   <x:TextHAlign>Center</x:TextHAlign>\n   <x:TextVAlign>Center</x:TextVAlign>\n  </x:ClientData>\n </v:shape></xml>'));

	// The ctrlProp part.
	const ctrlPropPath = pkg.freePath('xl/ctrlProps/ctrlProp', '.xml');
	pkg.write(ctrlPropPath, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
		+ `<formControlPr xmlns="${NS.x14}" objectType="Button" lockText="1"/>`);
	pkg.addOverride(ctrlPropPath, CONTENT_TYPE.ctrlProp);
	const rel = pkg.addRelationship(parts.path, REL.ctrlProp, ctrlPropPath);

	// The <controls> entry.
	const macroAttr = edit.macro ? ` macro="${encodeXml(edit.macro)}"` : '';
	const altAttr = edit.altText ? ` altText="${encodeXml(edit.altText)}"` : '';
	const entry = `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice Requires="x14"><control shapeId="${shapeId}" r:id="${rel}" name="${encodeXml(name)}">`
		+ `<controlPr defaultSize="0" print="0" autoFill="0" autoPict="0"${macroAttr}${altAttr}><anchor moveWithCells="1" sizeWithCells="1">`
		+ `${anchorMarkers(box, '')}</anchor></controlPr></control></mc:Choice></mc:AlternateContent>`;
	let sheet = pkg.read(parts.path);
	const controls = findElement(sheet, 'controls');
	if (controls) {
		sheet = sheet.slice(0, controls.end - '</controls>'.length) + entry + sheet.slice(controls.end - '</controls>'.length);
	} else {
		sheet = insertSheetChild(sheet, 'controls', `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice Requires="x14"><controls>${entry}</controls></mc:Choice></mc:AlternateContent>`);
	}
	// The markers are in the drawing namespace, and x14 has to be known where it is required.
	sheet = ensureRootNamespace(sheet, 'xdr', NS.xdr);
	sheet = ensureRootNamespace(sheet, 'x14', NS.x14);
	sheet = ensureRootNamespace(sheet, 'mc', NS.mc);
	pkg.write(parts.path, sheet);

	// The hidden DrawingML twin, which Excel 2010 and later draw the button from.
	const drawingPath = ensureDrawing(pkg, parts);
	const drawing = pkg.read(drawingPath);
	const descr = edit.altText ? ` descr="${encodeXml(edit.altText)}"` : '';
	const twinText = withDrawingTextBody('<xdr:txBody><a:bodyPr vertOverflow="clip" wrap="square" lIns="36576" tIns="36576" rIns="36576" bIns="36576" anchor="ctr" upright="1"/><a:lstStyle/></xdr:txBody>', edit.text ?? name, 'xdr:txBody')
		.replace(/<a:p>/g, '<a:p><a:pPr algn="ctr" rtl="0"><a:defRPr sz="1000"/></a:pPr>')
		.replace(/<a:rPr lang="en-US" sz="1100"\/>/g, '<a:rPr lang="en-US" sz="1100" b="0" i="0" u="none" strike="noStrike" baseline="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr>');
	const twin = `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice xmlns:a14="${NS.a14}" Requires="a14"><xdr:twoCellAnchor>${anchorMarkers(box, 'xdr:')}`
		+ `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${shapeId}" name="${encodeXml(name)}" hidden="1"${descr}><a:extLst>`
		+ `<a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s${shapeId}"/></a:ext></a:extLst></xdr:cNvPr>`
		+ '<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>'
		+ '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="9525"><a:miter lim="800000"/><a:headEnd/><a:tailEnd/></a:ln></xdr:spPr>'
		+ `${twinText}</xdr:sp><xdr:clientData fPrintsWithSheet="0"/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>`;
	pkg.write(drawingPath, drawing.replace(/<\/xdr:wsDr>\s*$/, () => `${twin}</xdr:wsDr>`));
	return name;
}

/** The worksheet root with a namespace prefix declared, when it has none. */
function ensureRootNamespace(sheet: string, prefix: string, uri: string): string {
	const root = /<worksheet\b[^>]*>/.exec(sheet)![0];
	return new RegExp(`\\sxmlns:${prefix}="`).test(root)
		? sheet
		: sheet.replace(root, root.replace(/^<worksheet\b/, `<worksheet xmlns:${prefix}="${uri}"`));
}

/**
 * Apply one edit to the shapes on a sheet, and give the shape's name after it;
 * `workbookSheets` names every sheet a cell link may point at.
 */
export function editSheetShape(
	zip: ZipArchive,
	sheet: { name: string; path: string },
	requested: ShapeEdit,
	workbookSheets: readonly string[],
): string {
	const pkg = new Package(zip);
	const shapes = readSheet(pkg, sheet);
	const { parts } = shapes;
	const edit = { ...requested };
	if (edit.linkedCell) { edit.linkedCell = controlReference(edit.linkedCell, 'cell link', sheet.name, workbookSheets); }
	if (edit.inputRange) { edit.inputRange = controlReference(edit.inputRange, 'input range', sheet.name, workbookSheets); }
	if (edit.action === 'add') {
		if (!edit.type) {
			throw new ShapeError('Adding a shape needs its type: rectangle, roundedRectangle, oval, textBox or button.');
		}
		if (!edit.range) {
			throw new ShapeError('Adding a shape needs the cells it covers, such as B2:D4.');
		}
		if (edit.newName !== undefined || edit.linkedCell !== undefined || edit.inputRange !== undefined) {
			throw new ShapeError('A new shape takes its name from name, and a button has no cell link or input range.');
		}
		const box = parseRange(edit.range);
		let added: string;
		if (edit.type === 'button') {
			added = addButton(pkg, parts, shapes, edit, box);
		} else if (edit.type === 'textBox' || Object.hasOwn(PRESET_GEOMETRY, edit.type)) {
			added = addDrawingShape(pkg, parts, shapes, edit, box);
		} else {
			throw new ShapeError(`'${edit.type}' is not a shape XLIDE adds: use rectangle, roundedRectangle, oval, textBox or button.`);
		}
		// How the new shape looks is set on it once it is there, the same way
		// as on any other shape. The cells it was given stay its anchor, which
		// for a shape turned a quarter is where it sits on the sheet.
		const look = lookOf(edit);
		return look
			? editSheetShape(zip, sheet, { action: 'update', name: added, ...look, ...(look.rotation !== undefined ? { range: edit.range } : {}) }, workbookSheets)
			: added;
	}
	if (!edit.name) {
		throw new ShapeError(`To ${edit.action} a shape, give its name; xlide_listShapes lists them.`);
	}
	const target = findTarget(shapes, edit.name, parts.name);
	const name = target.kind === 'drawing' ? target.shape.info.name : target.control.info.name;
	if (edit.action === 'delete') {
		if (target.kind === 'drawing') { deleteDrawingShape(pkg, parts, target.shape); } else { deleteControl(pkg, parts, target.control); }
		return name;
	}
	if (target.kind === 'drawing') {
		updateDrawingShape(pkg, parts, shapes, target.shape, edit);
	} else {
		updateControl(pkg, parts, shapes, target.control, edit);
	}
	return edit.newName ?? name;
}
