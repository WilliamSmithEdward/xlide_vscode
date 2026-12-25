// The form preview: the parsed designer model rendered to self-contained
// HTML for a webview canvas.
//
// This is a RENDERER of the same projection the markup document edits, not a
// rival editing model - the sequencing the vbide design chose. It draws what
// it honestly knows: real bounds, captions, colors, and fonts from the
// binary. Where fidelity runs out - a picture, a third-party control - it
// shows the control's true bounds and identity rather than an approximation
// that lies.

import { formatPointsShortest as pts } from './bytes';
import { recordHas, type ParsedRecord } from './records';
import { siteName, siteId, siteIsContainer, siteCacheIndex, type SiteModel } from './formStream';
import { controlKindOfSite, type FormPackage } from './formPackage';
import { decodeArrayStrings, effectiveVariousPropertyBits, formatOleColor } from './markup';
import { parseStdFont } from './formStream';
import { webviewHeadHtml } from '../../webview/page';
import { getStarfallCss } from '../../webview/starfallCss';
import { renderWebviewTemplate } from '../../webview/templates';
import { getActiveUiLanguage, getActiveUiTextDirection, getUiMessageSlice, uiT } from '../../uiI18n';
import '../../uiI18nWebviewsCatalog';

// The Windows default palette, by GetSysColor value - what MSForms actually
// paints with. CSS system-color KEYWORDS are useless here: modern Chromium
// computes the deprecated ButtonShadow as rgb(240,240,240), identical to
// ButtonFace, so a keyword-colored border on a ButtonFace surface is
// invisible by definition (measured; the page and frame borders vanished).
const WINDOWS_PALETTE: Readonly<Record<string, string>> = {
	ScrollBars: '#c8c8c8', Desktop: '#000000', ActiveTitleBar: '#99b4d1',
	InactiveTitleBar: '#bfcddb', MenuBar: '#f0f0f0', WindowBackground: '#ffffff',
	WindowFrame: '#646464', MenuText: '#000000', WindowText: '#000000',
	TitleBarText: '#000000', ActiveBorder: '#b4b4b4', InactiveBorder: '#f4f7fc',
	ApplicationWorkspace: '#ababab', Highlight: '#0078d7', HighlightText: '#ffffff',
	ButtonFace: '#f0f0f0', ButtonShadow: '#a0a0a0', GrayText: '#6d6d6d',
	ButtonText: '#000000', InactiveTitleBarText: '#000000', ButtonHighlight: '#ffffff',
	ButtonDarkShadow: '#696969', ButtonLight: '#e3e3e3', InfoText: '#000000',
	InfoBackground: '#ffffe1', HotTracking: '#0066cc', GradientActiveTitleBar: '#b9d1ea',
	GradientInactiveTitleBar: '#d7e4f2', MenuHighlight: '#3399ff', MenuBackground: '#f0f0f0',
};

/** OLE_COLOR -> CSS: literals verbatim, system indices via the palette. */
export function cssColor(value: number): string {
	const spelled = formatOleColor(value);
	if (spelled.startsWith('#')) { return spelled; }
	return WINDOWS_PALETTE[spelled] ?? WINDOWS_PALETTE.ButtonFace;
}

/**
 * The value sets the property pane offers for an MSForms designer, by property
 * name. A scene whose host spells the same names with different values behind
 * them turns these off with `paneBareEnums: false` and supplies its own.
 */
const MSFORMS_PANE_ENUMS: Readonly<Record<string, [string, string][]>> = {
	SpecialEffect: [['0', 'Flat'], ['1', 'Raised'], ['2', 'Sunken'], ['3', 'Etched'], ['6', 'Bump']],
	BorderStyle: [['0', 'None'], ['1', 'Single']],
	MultiSelect: [['0', 'Single'], ['1', 'Multi'], ['2', 'Extended']],
	ListStyle: [['0', 'Plain'], ['1', 'Option']],
	Style: [['0', 'DropDownCombo'], ['2', 'DropDownList']],
	PictureSizeMode: [['0', 'Clip'], ['1', 'Stretch'], ['3', 'Zoom']],
	PictureAlignment: [['0', 'TopLeft'], ['1', 'TopRight'], ['2', 'Center'], ['3', 'BottomLeft'], ['4', 'BottomRight']],
	Orientation: [['-1', 'Auto'], ['0', 'Vertical'], ['1', 'Horizontal']],
	ScrollBars: [['0', 'None'], ['1', 'Horizontal'], ['2', 'Vertical'], ['3', 'Both']],
	TextAlign: [['Left', 'Left'], ['Center', 'Center'], ['Right', 'Right']],
	Cycle: [['0', 'AllForms'], ['2', 'CurrentForm']],
	Alignment: [['0', 'Left'], ['1', 'Right']],
	MousePointer: [['0', 'Default'], ['1', 'Arrow'], ['2', 'Cross'], ['3', 'IBeam'],
		['6', 'SizeNESW'], ['7', 'SizeNS'], ['8', 'SizeNWSE'], ['9', 'SizeWE'],
		['10', 'UpArrow'], ['11', 'HourGlass'], ['12', 'NoDrop'], ['13', 'AppStarting'],
		['14', 'Help'], ['15', 'SizeAll'], ['99', 'Custom']],
	StartUpPosition: [['0', 'Manual'], ['1', 'CenterOwner'], ['2', 'CenterScreen'], ['3', 'WindowsDefault']],
};

/** The rows an MSForms pane edits with a swatch or the font list. */
const MSFORMS_PANE_EDITORS: Readonly<Record<string, 'color' | 'font' | 'number'>> = {
	BackColor: 'color', ForeColor: 'color', BorderColor: 'color',
	FillColor: 'color', MaskColor: 'color', 'Font.Name': 'font',
};

export function esc(text: string): string {
	return text
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&#39;');
}

function scriptJson(value: unknown): string {
	return JSON.stringify(value)
		.replace(/</g, '\\u003c')
		.replace(/\u2028/g, '\\u2028')
		.replace(/\u2029/g, '\\u2029');
}

function previewNonce(): string {
	const bytes = new Uint8Array(16);
	if (typeof globalThis.crypto?.getRandomValues === 'function') {
		globalThis.crypto.getRandomValues(bytes);
	} else {
		for (let i = 0; i < bytes.length; i++) {
			bytes[i] = Math.floor(Math.random() * 256);
		}
	}
	return Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');
}

/** HIMETRIC box, formatted to points at print time. */
interface Box { left: number; top: number; width: number; height: number; }

function siteBox(site: SiteModel, record?: ParsedRecord, containerPkg?: FormPackage): Box {
	const pos = site.position ?? { left: 0, top: 0 };
	const size = record?.sizes.get('Size')
		?? containerPkg?.form.record.sizes.get('DisplayedSize')
		?? { width: 0, height: 0 };
	return {
		left: pos.left,
		top: pos.top,
		width: size.width,
		height: size.height,
	};
}

function safeFontFace(face: string): string {
	return esc(face.replace(/['"\\;\r\n]/g, '').trim() || 'Tahoma');
}

function fontCss(record: ParsedRecord | undefined): string {
	const tp = record?.textProps;
	if (!tp) { return ''; }
	const parts: string[] = [];
	const name = tp.strings.get('FontName');
	if (name && recordHas(tp, 'FontName')) { parts.push(`font-family:'${safeFontFace(name.text)}',Tahoma,sans-serif;`); }
	const height = tp.values.get('FontHeight');
	if (height !== undefined && recordHas(tp, 'FontHeight')) { parts.push(`font-size:${height / 20}pt;`); }
	const effects = tp.values.get('FontEffects') ?? 0;
	const weight = tp.values.get('FontWeight') ?? 0;
	if ((recordHas(tp, 'FontEffects') && (effects & 0x1)) || (recordHas(tp, 'FontWeight') && weight >= 600)) {
		parts.push('font-weight:bold;');
	}
	if (recordHas(tp, 'FontEffects') && (effects & 0x2)) { parts.push('font-style:italic;'); }
	const deco = [
		recordHas(tp, 'FontEffects') && (effects & 0x4) ? 'underline' : '',
		recordHas(tp, 'FontEffects') && (effects & 0x8) ? 'line-through' : '',
	].filter(Boolean).join(' ');
	if (deco) { parts.push(`text-decoration:${deco};`); }
	const pa = tp.values.get('ParagraphAlign');
	if (pa !== undefined && recordHas(tp, 'ParagraphAlign')) {
		if (pa === 2) { parts.push('text-align:right;justify-content:flex-end;'); }
		if (pa === 3) { parts.push('text-align:center;justify-content:center;'); }
	}
	return parts.join('');
}

/**
 * A container's own font, from its inner form's StdFont - falling back to
 * the CONTROL default (Tahoma 8.25), never to the form's font: MSForms
 * containers do not inherit the form's typeface, so a large form font must
 * not swell frame legends and page tabs (measured against the native
 * render).
 */
function containerFontCss(inner: FormPackage | undefined): string {
	const font = inner?.form.fontRaw ? parseStdFont(inner.form.fontRaw) : undefined;
	if (!font) { return "font-family:Tahoma,sans-serif;font-size:8.25pt;"; }
	return `font-family:'${safeFontFace(font.face)}',Tahoma,sans-serif;`
		+ `font-size:${font.heightTenThousandthsPt / 10000}pt;`
		+ stdFontStyleCss(font);
}

/** Weight, slant, and decoration of a StdFont; bold reads from the weight. */
function stdFontStyleCss(font: { flags: number; weight: number }): string {
	const deco = [
		(font.flags & 0x4) !== 0 ? 'underline' : '',
		(font.flags & 0x8) !== 0 ? 'line-through' : '',
	].filter(Boolean).join(' ');
	return (((font.flags & 0x1) !== 0 || font.weight >= 600) ? 'font-weight:bold;' : '')
		+ ((font.flags & 0x2) !== 0 ? 'font-style:italic;' : '')
		+ (deco ? `text-decoration:${deco};` : '');
}

/**
 * The border a control's stored SpecialEffect / BorderStyle / BorderColor
 * ask for, overriding the class defaults inline. fmSpecialEffect: 0 flat,
 * 1 raised, 2 sunken, 3 etched, 6 bump - CSS's outset/inset/groove/ridge
 * are their direct ancestors.
 */
function borderCss(record: ParsedRecord | undefined): string {
	if (!record) { return ''; }
	const hasStyle = record.spec.data.some((f) => f.name === 'BorderStyle') && recordHas(record, 'BorderStyle');
	const hasEffect = record.spec.data.some((f) => f.name === 'SpecialEffect') && recordHas(record, 'SpecialEffect');
	if (!hasStyle && !hasEffect) { return ''; }
	const borderColor = record.spec.data.some((f) => f.name === 'BorderColor') && recordHas(record, 'BorderColor')
		? cssColor(record.values.get('BorderColor') ?? 0)
		: '#7a7a7a';
	if (hasStyle && (record.values.get('BorderStyle') ?? 0) === 1) {
		return `border:1px solid ${borderColor};box-shadow:none;`;
	}
	const effect = hasEffect ? (record.values.get('SpecialEffect') ?? 0) : 0;
	const styleOf: Record<number, string> = { 0: 'none', 1: 'outset', 2: 'inset', 3: 'groove', 6: 'ridge' };
	const line = styleOf[effect];
	if (line === undefined) { return ''; }
	return line === 'none'
		? 'border:none;box-shadow:none;'
		: `border:2px ${line} #d9d9d9;box-shadow:none;`;
}

/** The GrayText the face wears when a control is disabled. */
function stateCss(record: ParsedRecord | undefined, kind: string): string {
	if (!record) { return ''; }
	const vpb = effectiveVariousPropertyBits(record, kind);
	if (vpb !== undefined && (vpb & 0x2) === 0) { return `color:${WINDOWS_PALETTE.GrayText};`; }
	return '';
}

// A GuidAndPicture is a 16-byte CLSID, a 4-byte preamble, a 4-byte size,
// then the picture bytes in their ORIGINAL format. Browsers paint BMP, PNG,
// JPEG, GIF, and ICO from data URIs; WMF and EMF have no browser decoder,
// so those keep the honest hatched placeholder.
function pictureDataUri(guidAndPicture: Buffer | undefined): string | undefined {
	if (!guidAndPicture || guidAndPicture.length <= 24) { return undefined; }
	return imageDataUri(guidAndPicture.subarray(24));
}

/**
 * An image file's bytes as a data URI the browser paints, by their magic:
 * BMP, PNG, JPEG, GIF, ICO or CUR; undefined for anything else (a metafile
 * has no browser decoder). Shared by every picture envelope the designers
 * read - an OFORMS GuidAndPicture, a VB6 sidecar record.
 */
export function imageDataUri(bytes: Buffer): string | undefined {
	if (bytes.length < 4) { return undefined; }
	const mime = bytes[0] === 0x42 && bytes[1] === 0x4d ? 'image/bmp'
		: bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47 ? 'image/png'
			: bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff ? 'image/jpeg'
				: bytes.subarray(0, 4).toString('latin1') === 'GIF8' ? 'image/gif'
					: bytes[0] === 0 && bytes[1] === 0 && (bytes[2] === 1 || bytes[2] === 2) && bytes[3] === 0 ? 'image/x-icon'
						: undefined;
	return mime ? `data:${mime};base64,${bytes.toString('base64')}` : undefined;
}

const PICTURE_ALIGNMENTS: Readonly<Record<number, string>> = {
	0: 'left top', 1: 'right top', 2: 'center center', 3: 'left bottom', 4: 'right bottom',
};

/** Background CSS for a control's stored picture, honoring size mode and alignment. */
function pictureCss(record: ParsedRecord | undefined, kind: string): string {
	const uri = pictureDataUri(record?.streamData.get('Picture'));
	if (!uri || !record) { return ''; }
	if (kind !== 'Image') {
		// Only fmPicturePosition 12 - the picture BEHIND the caption - is a
		// background; the other eleven positions render as a real <img> the
		// runtime script dresses (see captionPictureHtml).
		const position = recordHas(record, 'PicturePosition') ? (record.values.get('PicturePosition') ?? 7) : 7;
		if (position !== 12) { return ''; }
		return `background-image:url('${uri}');background-repeat:no-repeat;background-position:center center;`;
	}
	const mode = recordHas(record, 'PictureSizeMode') ? (record.values.get('PictureSizeMode') ?? 0) : 0;
	const align = recordHas(record, 'PictureAlignment') ? (record.values.get('PictureAlignment') ?? 2) : 2;
	const size = mode === 1 ? '100% 100%' : mode === 3 ? 'contain' : 'auto';
	const position = PICTURE_ALIGNMENTS[align] ?? 'center center';
	return `background-image:url('${uri}');background-repeat:no-repeat;`
		+ `background-size:${size};background-position:${position};`;
}

/**
 * A picture that sits WITH a caption, as an <img> the runtime script dresses.
 * MSForms draws these through a color key and stretches an oversized one over
 * the whole face (measured in xlide vbide off the running form) - decisions
 * that need the picture's natural size, which only a loaded <img> knows.
 */
function captionPictureHtml(
	record: ParsedRecord | undefined,
	kind: string,
	pictures: Map<string, string>,
): string {
	if (!record || kind === 'Image') { return ''; }
	const uri = pictureDataUri(record.streamData.get('Picture'));
	if (!uri) { return ''; }
	const position = recordHas(record, 'PicturePosition') ? (record.values.get('PicturePosition') ?? 7) : 7;
	if (position === 12) { return ''; }
	const key = `p${pictures.size}`;
	pictures.set(key, uri);
	return `<img class="cpic" data-pic="${key}" data-pos="${position}" draggable="false">`;
}

function colorCss(record: ParsedRecord | undefined, kind?: string): string {
	if (!record) { return ''; }
	const parts: string[] = [];
	const back = record.values.get('BackColor');
	if (back !== undefined && recordHas(record, 'BackColor')) {
		parts.push(`background:${cssColor(back)};`);
	} else if (kind) {
		const vpb = effectiveVariousPropertyBits(record, kind);
		if (vpb !== undefined && (vpb & 0x8) !== 0) {
			parts.push(`background:${WINDOWS_PALETTE.ButtonFace};`);
		}
	}
	const fore = record.values.get('ForeColor');
	if (fore !== undefined && recordHas(record, 'ForeColor')) { parts.push(`color:${cssColor(fore)};`); }
	return parts.join('');
}

/**
 * The scene: what the canvas draws, with the model already read. An OFORMS
 * package (sceneOfPackage, below) and a VB6 form header (vb6/frmScene.ts)
 * each become one of these, and the renderer knows only the scene - so a
 * form from either world gets the same canvas, the same script, and the
 * same gestures. Every style is inline CSS the adapter finished: bounds in
 * points, font, colors, state, picture, border.
 */
export interface SceneControl {
	/** The canvas kind: Label, TextBox, ..., Frame, MultiPage, or Foreign. */
	kind: string;
	name: string;
	/** Position in the surface's entry order, for stable element ids. */
	index: number;
	style: string;
	caption: string;
	value: string;
	/** A caption picture's <img>, registered in the scene's pictures. */
	captionHtml: string;
	/** An Image that carries a real picture (its style draws it). */
	pictured: boolean;
	/** ToggleButton pressed, CheckBox or OptionButton on. */
	on: boolean;
	/** Line: runs from the top-left corner of its box to the bottom-right (else top-right to bottom-left). */
	lineDown: boolean;
	/** Frame and MultiPage: the container's own font. */
	containerFontCss: string;
	/** Frame: the inner surface's colors. */
	surfaceStyle: string;
	/** Frame: the controls it holds. */
	children: SceneControl[];
	/** TabStrip captions. */
	tabs: string[];
	/** MultiPage pages, each a surface named after its page. */
	pages: { name: string; caption: string; children: SceneControl[] }[];
}

interface SceneForm {
	name: string;
	caption: string;
	widthPt: string;
	heightPt: string;
	backCss: string;
	foreCss: string;
	borderCss: string;
	pictureCss: string;
	fontCss: string;
	/** fmScrollBars bits: 1 horizontal, 2 vertical. */
	scrollBars: number;
	/** Percent. */
	zoom: number;
	/** A VB6 form's menu bar captions, in order; empty for an MSForms form. */
	menus: string[];
}

export interface FormScene {
	form: SceneForm;
	controls: SceneControl[];
	/** Caption pictures by key, for the script that dresses them. */
	pictures: Record<string, string>;
	/** The kinds the toolbar offers to add. */
	toolbox: string[];
	/** The default event per kind where the world's differs from MSForms' (a VB6 Form loads, a Timer ticks). */
	defaultEvents?: Record<string, string>;
	/** Dropdown options per `Kind.Prop` (or bare prop), added to the pane's own tables. */
	enums?: Record<string, [string, string][]>;
	/** Boolean props per `Kind.Prop` (or bare prop), added to the pane's own set. */
	bools?: string[];
	/**
	 * The row editor a property wants where a text field is not it, per
	 * `Kind.Prop` (or bare prop): a swatch and colour picker, the font list, or
	 * a spinner. MSForms' own `BackColor`, `Font.Name` and the rest are
	 * built in; this is for a host that names them differently.
	 */
	paneEditors?: Record<string, 'color' | 'font' | 'number'>;
	/**
	 * Whether the pane's built-in MSForms enum tables are in play at all. On by
	 * default (an OFORMS form); a VB6 or Access scene turns it off, because the
	 * same property name holds a different value set there. A scene's own
	 * tables always answer, by `Kind.Prop` first and then by bare name.
	 */
	paneBareEnums?: boolean;
}

export function sceneControl(
	partial: Partial<SceneControl> & Pick<SceneControl, 'kind' | 'name' | 'index' | 'style'>,
): SceneControl {
	return {
		caption: '', value: '', captionHtml: '', pictured: false, on: false, lineDown: false,
		containerFontCss: '', surfaceStyle: '', children: [], tabs: [], pages: [],
		...partial,
	};
}

/** Reads one form package into scene controls, in entry order. */
function sceneControlsOfPackage(pkg: FormPackage, pictures: Map<string, string>): SceneControl[] {
	const out: SceneControl[] = [];
	pkg.entries.forEach((entry, index) => {
		const site = entry.site;
		const record = entry.kind === 'record' ? entry.record : undefined;
		const kind = controlKindOfSite(site, record);
		const name = siteName(site);
		const inner = siteIsContainer(site) ? pkg.containers.get(siteId(site)) : undefined;
		const box = siteBox(site, record, inner);
		const style = `left:${pts(box.left)}pt;top:${pts(box.top)}pt;width:${pts(box.width)}pt;height:${pts(box.height)}pt;`
			+ fontCss(record) + colorCss(record, kind) + stateCss(record, kind) + pictureCss(record, kind)
			+ borderCss(record)
			+ (kind === 'TextBox' && record && ((effectiveVariousPropertyBits(record, kind) ?? 0) & 0x80000000) !== 0
				? 'white-space:pre-wrap;'
				: '');
		const caption = record?.strings.get('Caption')?.text
			?? inner?.form.record.strings.get('Caption')?.text
			?? '';
		const value = record?.strings.get('Value')?.text ?? '';
		const control = sceneControl({ kind, name, index, style, caption, value });
		switch (kind) {
			case 'Label':
			case 'CommandButton':
			case 'ToggleButton':
				control.captionHtml = captionPictureHtml(record, kind, pictures);
				control.on = kind === 'ToggleButton' && value === '1';
				break;
			case 'CheckBox':
			case 'OptionButton':
				control.on = value === '1';
				break;
			case 'Image':
				control.pictured = pictureDataUri(record?.streamData.get('Picture')) !== undefined;
				break;
			case 'TabStrip': {
				const items = record?.arrays.get('Items');
				control.tabs = items ? decodeArrayStrings(items) : [];
				break;
			}
			case 'Frame':
				control.containerFontCss = containerFontCss(inner);
				control.surfaceStyle = inner ? colorCss(inner.form.record) : '';
				control.children = inner ? sceneControlsOfPackage(inner, pictures) : [];
				break;
			case 'MultiPage': {
				// A MultiPage without its inner package draws nothing at all.
				if (!inner) { return; }
				const tabStripEntry = inner.entries.find((e) => e.kind === 'record' && siteCacheIndex(e.site) === 18);
				const captions = tabStripEntry && tabStripEntry.kind === 'record'
					? decodeArrayStrings(tabStripEntry.record.arrays.get('Items') ?? Buffer.alloc(0))
					: [];
				const pageSites = inner.form.sites.filter((s) => siteCacheIndex(s) === 7);
				control.containerFontCss = containerFontCss(inner);
				control.pages = pageSites.map((pageSite, i) => {
					const pagePkg = inner.containers.get(siteId(pageSite));
					return {
						name: siteName(pageSite),
						caption: captions[i] ?? siteName(pageSite),
						children: pagePkg ? sceneControlsOfPackage(pagePkg, pictures) : [],
					};
				});
				break;
			}
			default:
				break;
		}
		out.push(control);
	});
	return out;
}

/** Renders scene controls to the inner HTML of their surface. */
function renderSceneControls(
	controls: readonly SceneControl[],
	idPrefix: string,
	selected: string | undefined,
): string {
	const parts: string[] = [];
	for (const control of controls) {
		const { kind, name, style, caption, value } = control;
		const sel = selected !== undefined && selected.toLowerCase() === name.toLowerCase() ? ' selected' : '';
		const dn = `data-name="${esc(name)}"`;
		const childId = `${idPrefix}-${control.index}`;

		switch (kind) {
			case 'Label':
				parts.push(`<div class="ctl label${sel}" ${dn} style="${style}" title="${esc(name)}">${control.captionHtml}${esc(caption)}</div>`);
				break;
			case 'TextBox':
				parts.push(`<div class="ctl edit${sel}" ${dn} style="${style}" title="${esc(name)}">${esc(value)}</div>`);
				break;
			case 'ComboBox':
				parts.push(`<div class="ctl edit combo${sel}" ${dn} style="${style}" title="${esc(name)}"><span>${esc(value)}</span><span class="drop">&#9662;</span></div>`);
				break;
			case 'ListBox':
				parts.push(`<div class="ctl edit list${sel}" ${dn} style="${style}" title="${esc(name)}"></div>`);
				break;
			case 'CheckBox':
				parts.push(`<div class="ctl opt${sel}" ${dn} style="${style}" title="${esc(name)}"><span class="box${control.on ? ' on' : ''}"></span>${esc(caption)}</div>`);
				break;
			case 'OptionButton':
				parts.push(`<div class="ctl opt${sel}" ${dn} style="${style}" title="${esc(name)}"><span class="radio${control.on ? ' on' : ''}"></span>${esc(caption)}</div>`);
				break;
			case 'CommandButton':
			case 'ToggleButton':
				parts.push(`<div class="ctl button${control.on ? ' pressed' : ''}${sel}" ${dn} style="${style}" title="${esc(name)}">${control.captionHtml}${esc(caption)}</div>`);
				break;
			case 'Image':
				parts.push(control.pictured
					? `<div class="ctl image pictured${sel}" ${dn} style="${style}" title="${esc(name)}"></div>`
					: `<div class="ctl image${sel}" ${dn} style="${style}" title="${esc(name)}"><span>${esc(name)}</span></div>`);
				break;
			case 'SpinButton':
				parts.push(`<div class="ctl spin${sel}" ${dn} style="${style}" title="${esc(name)}"><span>&#9652;</span><span>&#9662;</span></div>`);
				break;
			case 'ScrollBar':
				parts.push(`<div class="ctl scroll${sel}" ${dn} style="${style}" title="${esc(name)}"></div>`);
				break;
			case 'TabStrip':
				parts.push(`<div class="ctl tabstrip${sel}" ${dn} style="${style}" title="${esc(name)}"><div class="tabs">${control.tabs.map((t, i) => `<span class="tab${i === 0 ? ' active' : ''}">${esc(t)}</span>`).join('')}</div><div class="tabbody"></div></div>`);
				break;
			case 'Frame':
				parts.push(`<div class="ctl frame${sel}" ${dn} style="${style}${control.containerFontCss}" title="${esc(name)}"><span class="legend">${esc(caption)}</span><div class="surface" data-surface="${esc(name)}" style="${control.surfaceStyle}">${renderSceneControls(control.children, childId, selected)}</div></div>`);
				break;
			case 'MultiPage': {
				const headers = control.pages.map((page, i) =>
					`<span class="tab${i === 0 ? ' active' : ''}" data-page="${childId}-p${i}">${esc(page.caption)}</span>`).join('');
				const pages = control.pages.map((page, i) =>
					`<div class="page" id="${childId}-p${i}" data-surface="${esc(page.name)}"${i === 0 ? '' : ' hidden'}>${renderSceneControls(page.children, `${childId}-p${i}`, selected)}</div>`).join('');
				parts.push(`<div class="ctl multipage${sel}" ${dn} style="${style}${control.containerFontCss}" title="${esc(name)}"><div class="tabs">${headers}</div><div class="pagearea">${pages}</div></div>`);
				break;
			}
			case 'PictureBox':
				// A VB6 PictureBox: a sunken surface that holds controls, no legend.
				parts.push(`<div class="ctl frame picture${sel}" ${dn} style="${style}${control.containerFontCss}" title="${esc(name)}"><div class="surface" data-surface="${esc(name)}" style="${control.surfaceStyle}">${renderSceneControls(control.children, childId, selected)}</div></div>`);
				break;
			case 'Line':
				parts.push(`<div class="ctl line${sel}" ${dn} style="${style}" title="${esc(name)}"><svg width="100%" height="100%" preserveAspectRatio="none" viewBox="0 0 100 100"><line x1="${control.lineDown ? 0 : 100}" y1="0" x2="${control.lineDown ? 100 : 0}" y2="100" vector-effect="non-scaling-stroke" stroke="currentColor" stroke-width="1"/></svg></div>`);
				break;
			case 'Shape':
				parts.push(`<div class="ctl shape${sel}" ${dn} style="${style}" title="${esc(name)}"></div>`);
				break;
			case 'Timer':
				parts.push(`<div class="ctl timer${sel}" ${dn} style="${style}" title="${esc(name)}"><span>&#9201;</span></div>`);
				break;
			case 'DriveListBox':
				// A drive list is a dropdown; its list is the machine's, so the
				// canvas draws the box the designer shows and no drive letter.
				parts.push(`<div class="ctl edit combo${sel}" ${dn} style="${style}" title="${esc(name)}"><span></span><span class="drop">&#9662;</span></div>`);
				break;
			case 'DirListBox':
			case 'FileListBox':
				parts.push(`<div class="ctl edit list${sel}" ${dn} style="${style}" title="${esc(name)}"></div>`);
				break;
			case 'Data':
				parts.push(`<div class="ctl data${sel}" ${dn} style="${style}" title="${esc(name)}"><span class="nav">&#9198;</span><span class="nav">&#9664;</span><span class="cap">${esc(caption)}</span><span class="nav">&#9654;</span><span class="nav">&#9197;</span></div>`);
				break;
			case 'OLE':
				parts.push(`<div class="ctl ole${sel}" ${dn} style="${style}" title="${esc(name)}"><span>${esc(name)}</span></div>`);
				break;
			default:
				// A foreign control that holds children (a VB6 SSTab, a container
				// UserControl) gets a surface for them; one without draws as before.
				parts.push(control.children.length
					? `<div class="ctl foreign${sel}" ${dn} style="${style}${control.containerFontCss}" title="${esc(name)}"><span>${esc(name)}</span><div class="surface" data-surface="${esc(name)}" style="${control.surfaceStyle}">${renderSceneControls(control.children, childId, selected)}</div></div>`
					: `<div class="ctl foreign${sel}" ${dn} style="${style}" title="${esc(name)}"><span>${esc(name)}</span></div>`);
				break;
		}
	}
	return parts.join('\n');
}

export interface FormPreviewOptions {
	formName: string;
	caption?: string;
	/** Control name to render selected, restoring selection across re-renders. */
	selected?: string;
	/** False renders a static picture; true adds the designer interactions. */
	interactive?: boolean;
	/** Property rows per target ('' is the form), rendered in the pane. */
	properties?: Record<string, { kind: string; rows: Array<{ prop: string; value: string }> }>;
	/** Workbook path and module name, stamped into webview state so VS Code
	 *  can restore the panel after a window reload. */
	identity?: { project: string; module: string };
	/** The markup document's exact text, shown in the pane below the canvas -
	 *  the user's own spelling, never a re-print under their caret. */
	markup?: string;
}

/** The MSForms kinds the toolbar offers an OFORMS form. */
const OFORMS_TOOLBOX = ['Label', 'TextBox', 'ComboBox', 'ListBox', 'CheckBox', 'OptionButton',
	'ToggleButton', 'Frame', 'CommandButton', 'TabStrip', 'ScrollBar', 'SpinButton', 'Image'];

/** Reads an OFORMS package into the scene the canvas draws. */
function sceneOfPackage(pkg: FormPackage, options: FormPreviewOptions): FormScene {
	const record = pkg.form.record;
	const size = record.sizes.get('DisplayedSize') ?? { width: 0, height: 0 };
	const caption = options.caption ?? record.strings.get('Caption')?.text ?? options.formName;
	const back = record.values.get('BackColor');
	const formBack = back !== undefined && recordHas(record, 'BackColor') ? cssColor(back) : WINDOWS_PALETTE.ButtonFace;
	const formPictureUri = pictureDataUri(pkg.form.pictureRaw);
	const formPicture = formPictureUri
		? `background-image:url('${formPictureUri}');background-repeat:no-repeat;background-position:center center;`
		: '';
	const fore = record.values.get('ForeColor');
	const formFore = fore !== undefined && recordHas(record, 'ForeColor') ? cssColor(fore) : '#000';
	const formBorder = (() => {
		const color = recordHas(record, 'BorderColor') ? cssColor(record.values.get('BorderColor') ?? 0) : '#7a7a7a';
		if (recordHas(record, 'BorderStyle') && (record.values.get('BorderStyle') ?? 0) === 1) {
			return `border:1px solid ${color};`;
		}
		const styleOf: Record<number, string> = { 1: 'outset', 2: 'inset', 3: 'groove', 6: 'ridge' };
		const effect = recordHas(record, 'SpecialEffect') ? (record.values.get('SpecialEffect') ?? 0) : 0;
		return styleOf[effect] ? `border:2px ${styleOf[effect]} #d9d9d9;` : '';
	})();
	const scrollBars = recordHas(record, 'ScrollBars') ? (record.values.get('ScrollBars') ?? 0) : 0;
	const formZoom = recordHas(record, 'Zoom') ? Math.max(10, Math.min(400, record.values.get('Zoom') ?? 100)) : 100;
	const stdFont = pkg.form.fontRaw ? parseStdFont(pkg.form.fontRaw) : undefined;
	const formFont = stdFont
		? `font-family:'${safeFontFace(stdFont.face)}',Tahoma,sans-serif;font-size:${stdFont.heightTenThousandthsPt / 10000}pt;`
			+ stdFontStyleCss(stdFont)
		: "font-family:Tahoma,sans-serif;font-size:8.25pt;";
	const pictures = new Map<string, string>();
	const controls = sceneControlsOfPackage(pkg, pictures);
	return {
		form: {
			name: options.formName,
			caption,
			widthPt: pts(size.width),
			heightPt: pts(size.height),
			backCss: formBack,
			foreCss: formFore,
			borderCss: formBorder,
			pictureCss: formPicture,
			fontCss: formFont,
			scrollBars,
			zoom: formZoom,
			menus: [],
		},
		controls,
		pictures: Object.fromEntries(pictures),
		toolbox: OFORMS_TOOLBOX,
	};
}

/**
 * The whole preview document: the form's dialog chrome, its control tree,
 * and the few lines of script that switch MultiPage pages. Self-contained -
 * no external resources - so it drops straight into a webview.
 */
export function renderFormPreviewHtml(pkg: FormPackage, options: FormPreviewOptions): string {
	return renderFormSceneHtml(sceneOfPackage(pkg, options), options);
}

/** The preview document for any scene: the same chrome, script, and gestures. */
export function renderFormSceneHtml(scene: FormScene, options: FormPreviewOptions): string {
	const {
		widthPt: width, heightPt: height, caption, backCss: formBack, foreCss: formFore,
		borderCss: formBorder, pictureCss: formPicture, fontCss: formFont, zoom: formZoom, scrollBars,
	} = scene.form;
	const scrollRails = `${(scrollBars & 2) !== 0 ? '<div class="rail v"></div>' : ''}${(scrollBars & 1) !== 0 ? '<div class="rail h"></div>' : ''}`;
	// A VB6 form's menu bar sits under the title bar, as the runtime draws it.
	const menuBar = scene.form.menus.length
		? `<div class="menubar">${scene.form.menus.map((m) => `<span>${esc(m)}</span>`).join('')}</div>`
		: '';
	const toolbox = scene.toolbox;
	const interactive = options.interactive !== false;
	const surfaceHtml = renderSceneControls(scene.controls, 'c', options.selected);
	const picturesJson = scriptJson(scene.pictures);
	const bootstrapJson = interactive
		? scriptJson({
			designerI18n: getUiMessageSlice('ui.webviews.formDesigner.'),
			identity: {
				wb: options.identity?.project ?? '',
				mod: options.identity?.module ?? '',
			},
			props: options.properties ?? {},
			formName: options.formName,
			bools: scene.bools ?? [],
			// The scene's own tables win, and a scene that spells the same property
			// names with different values behind them leaves MSForms' out entirely.
			enums: {
				...(scene.paneBareEnums === false ? {} : MSFORMS_PANE_ENUMS),
				...(scene.enums ?? {}),
			},
			editors: {
				...MSFORMS_PANE_EDITORS,
				...(scene.paneEditors ?? {}),
			},
			systemColors: WINDOWS_PALETTE,
			defaultEvents: scene.defaultEvents ?? {},
			formZoom,
		})
		: '';
	const commonScript = interactive
		? renderWebviewTemplate('assets/webview/common.js', {})
		: '';
	const interactiveScript = interactive
		? renderWebviewTemplate('assets/webview/formDesigner.js', {})
		: '';
	const lang = esc(getActiveUiLanguage());
	const dir = getActiveUiTextDirection();
	const nonce = previewNonce();
	return `<!DOCTYPE html>
<html lang="${lang}" dir="${dir}">
<head>
${webviewHeadHtml(nonce, caption || 'UserForm', { imgSrc: 'data: blob:', styleSrc: "'unsafe-inline'" })}
<style>
${getStarfallCss()}
</style>
</head>
<body data-sf="xlide-form-designer-page">
	<div class="work">
${interactive ? `	<div class="toolbar" id="toolbar">
		<span id="toolboxLabel">${esc(uiT('ui.webviews.formDesigner.addLabel'))}</span>
		${toolbox.map((k) => `<button class="tool" data-kind="${k}">${k}</button>`).join('')}
		<label><input type="checkbox" id="snapGrid" checked>${esc(uiT('ui.webviews.formDesigner.grid6pt'))}</label>
		<label><input type="checkbox" id="snapNeighbors">${esc(uiT('ui.webviews.formDesigner.snapNeighbors'))}</label>
		<span class="sep"></span>
		<button class="cmd" id="zFront" title="${esc(uiT('ui.webviews.formDesigner.frontTitle'))}" disabled>${esc(uiT('ui.webviews.formDesigner.front'))}</button>
		<button class="cmd" id="zBack" title="${esc(uiT('ui.webviews.formDesigner.backTitle'))}" disabled>${esc(uiT('ui.webviews.formDesigner.back'))}</button>
		<button class="cmd" id="tabOrderBtn" title="${esc(uiT('ui.webviews.formDesigner.tabOrderTitle'))}">${esc(uiT('ui.webviews.formDesigner.tabOrder'))}</button>
		<span class="sep"></span>
		<select class="cmd" id="alignPick" title="${esc(uiT('ui.webviews.formDesigner.alignTitle'))}" disabled>
			<option value="">${esc(uiT('ui.webviews.formDesigner.alignPlaceholder'))}</option>
			<option value="left">${esc(uiT('ui.webviews.formDesigner.alignLefts'))}</option>
			<option value="centers">${esc(uiT('ui.webviews.formDesigner.alignCenters'))}</option>
			<option value="right">${esc(uiT('ui.webviews.formDesigner.alignRights'))}</option>
			<option value="top">${esc(uiT('ui.webviews.formDesigner.alignTops'))}</option>
			<option value="middles">${esc(uiT('ui.webviews.formDesigner.alignMiddles'))}</option>
			<option value="bottom">${esc(uiT('ui.webviews.formDesigner.alignBottoms'))}</option>
		</select>
		<select class="cmd" id="sizePick" title="${esc(uiT('ui.webviews.formDesigner.sameSizeTitle'))}" disabled>
			<option value="">${esc(uiT('ui.webviews.formDesigner.sameSizePlaceholder'))}</option>
			<option value="width">${esc(uiT('ui.webviews.formDesigner.sameSizeWidth'))}</option>
			<option value="height">${esc(uiT('ui.webviews.formDesigner.sameSizeHeight'))}</option>
			<option value="both">${esc(uiT('ui.webviews.formDesigner.sameSizeBoth'))}</option>
		</select>
		<label>${esc(uiT('ui.webviews.formDesigner.zoomLabel'))} <select id="zoomPick">
			<option value="0.5">50%</option><option value="0.75">75%</option>
			<option value="1" selected>100%</option><option value="1.25">125%</option>
			<option value="1.5">150%</option><option value="2">200%</option>
		</select> <span id="zoomShow"></span></label>
	</div>` : ''}
	<div class="main">
	<div class="stage">
	<div class="dialog${options.selected === '' ? ' form-selected' : ''}" style="--form-w:${width}pt;--form-h:${height}pt;--form-bg:${formBack};--form-fg:${formFore};">
		<div class="titlebar"><span>${esc(caption)}</span><span>&#10005;</span></div>${menuBar}
		<div class="client" data-surface="" style="${formBorder}${formPicture}${formFont}">${scrollRails}
${surfaceHtml}
		</div>
	</div>
	</div>
${interactive ? `	<aside class="props" id="props"><div class="props-sash" id="propsSash"></div><div id="propsBody"></div></aside>` : ''}
	</div>
	</div>
${interactive ? `	<div class="split-grip" id="splitGrip"><button class="grip-btn" id="gripUp" title="${esc(uiT('ui.webviews.formDesigner.collapseDesignerTitle'))}">&#9650;</button><div class="grip-dots" id="gripDots" title="${esc(uiT('ui.webviews.formDesigner.resizeSplitTitle'))}"><span></span><span></span><span></span><span></span><span></span></div><button class="grip-btn" id="gripDown" title="${esc(uiT('ui.webviews.formDesigner.collapseMarkupTitle'))}">&#9660;</button></div>
	<div class="markup-pane" id="markupPane"><div class="markup-error" id="markupError"></div><div class="markup-editor" dir="ltr"><pre id="markupColor" dir="ltr" aria-hidden="true"></pre><textarea id="markupText" dir="ltr" spellcheck="false" wrap="off">${esc(options.markup ?? '')}</textarea></div></div>` : ''}
	<script type="application/json" id="cpicData">${picturesJson}</script>
	<script nonce="${nonce}">
		// Caption pictures, the way MSForms actually draws them (measured in
		// xlide vbide off the running form, 2026-08-17): the top-left pixel
		// is a COLOR KEY - exactly-matching pixels go transparent, and the
		// anti-aliased halo that misses the key stays, because it does on the
		// real form too. A picture too big for its control is STRETCHED over
		// the whole face with the caption underneath; one that fits keeps its
		// natural size beside the caption where fmPicturePosition says.
		// Surface pictures (Image, the form) draw the same pixels SOLID -
		// MSForms treats the two surfaces differently, so this canvas does.
		const cpicData = (() => {
			try { return JSON.parse(document.getElementById('cpicData')?.textContent ?? '{}'); }
			catch { return {}; }
		})();
		document.querySelectorAll('img.cpic').forEach((image) => {
			const box = image.parentElement;
			const position = Number(image.dataset.pos) || 7;
			// A picture that cannot load must not take its control with it:
			// the img leaves, the chrome and caption stay, and the console
			// says why.
			image.addEventListener('error', () => {
				console.error('xlide designer: caption picture failed to load for', box?.getAttribute('data-name') ?? '(unknown)');
				image.remove();
			});
			image.src = cpicData[image.dataset.pic] ?? '';
			box.style.flexDirection = position <= 5 ? 'row' : 'column';
			box.style.alignItems = ['flex-start', 'center', 'flex-end'][position % 3] || 'center';
			if (position <= 2 || (position >= 6 && position <= 8)) { box.prepend(image); }
			const keyOut = () => {
				if (image.naturalWidth === 0 || image.dataset.keyed === 'yes') { return; }
				const sheet = document.createElement('canvas');
				sheet.width = image.naturalWidth;
				sheet.height = image.naturalHeight;
				const ink = sheet.getContext('2d');
				if (!ink) { return; }
				ink.drawImage(image, 0, 0);
				let field;
				try { field = ink.getImageData(0, 0, sheet.width, sheet.height); } catch { return; }
				const px = field.data;
				const r = px[0], g = px[1], b = px[2];
				for (let at = 0; at < px.length; at += 4) {
					if (px[at] === r && px[at + 1] === g && px[at + 2] === b) { px[at + 3] = 0; }
				}
				ink.putImageData(field, 0, 0);
				image.dataset.keyed = 'yes';
				image.src = sheet.toDataURL('image/png');
			};
			const stretchIfOversized = () => {
				const room = box.getBoundingClientRect();
				if (room.width <= 0 || room.height <= 0 || image.naturalWidth === 0) { return; }
				if (image.naturalWidth > room.width || image.naturalHeight > room.height) {
					if (getComputedStyle(box).position === 'static') { box.style.position = 'relative'; }
					image.style.position = 'absolute';
					image.style.inset = '0';
					image.style.width = '100%';
					image.style.height = '100%';
					image.style.objectFit = 'fill';
				}
			};
			const dress = () => { keyOut(); stretchIfOversized(); };
			image.addEventListener('load', dress);
			if (image.complete) { dress(); }
		});

		document.querySelectorAll('.multipage .tabs .tab').forEach((tab) => {
			tab.addEventListener('click', (e) => {
				if (document.body.dataset.dragging) { return; }
				const area = tab.closest('.multipage');
				area.querySelectorAll(':scope > .tabs > .tab').forEach((t) => t.classList.remove('active'));
				tab.classList.add('active');
				area.querySelectorAll(':scope > .pagearea > .page').forEach((p) => { p.hidden = true; });
				const page = document.getElementById(tab.dataset.page);
				if (page) { page.hidden = false; }
			});
		});
	</script>
${interactive ? `	<script type="application/json" id="xlide-designer-bootstrap">${bootstrapJson}</script>
	<script nonce="${nonce}">
${commonScript}
${interactiveScript}
	</script>` : ''}
</body>
</html>`;
}
