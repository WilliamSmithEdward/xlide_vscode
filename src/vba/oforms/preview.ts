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

export interface SceneForm {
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
export function renderSceneControls(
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
export function sceneOfPackage(pkg: FormPackage, options: FormPreviewOptions): FormScene {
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
	const propsJson = JSON.stringify(options.properties ?? {}).replace(/</g, '\\u003c');
	const surfaceHtml = renderSceneControls(scene.controls, 'c', options.selected);
	const picturesJson = JSON.stringify(scene.pictures).replace(/</g, '\\u003c');
	const defaultEventsJson = JSON.stringify(scene.defaultEvents ?? {}).replace(/</g, '\\u003c');
	// The scene's own tables win, and a scene that spells the same property
	// names with different values behind them leaves MSForms' out entirely.
	const enumsJson = JSON.stringify({
		...(scene.paneBareEnums === false ? {} : MSFORMS_PANE_ENUMS),
		...(scene.enums ?? {}),
	}).replace(/</g, '\\u003c');
	const boolsJson = JSON.stringify(scene.bools ?? []).replace(/</g, '\\u003c');
	const editorsJson = JSON.stringify({
		...MSFORMS_PANE_EDITORS, ...(scene.paneEditors ?? {}),
	}).replace(/</g, '\\u003c');
	const designerI18nJson = JSON.stringify(getUiMessageSlice('ui.webviews.formDesigner.')).replace(/</g, '\\u003c');
	const lang = esc(getActiveUiLanguage());
	const dir = getActiveUiTextDirection();
	const nonce = previewNonce();
	return `<!DOCTYPE html>
<html lang="${lang}" dir="${dir}">
<head>
<meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data: blob:; style-src 'unsafe-inline'; script-src 'nonce-${nonce}';">
<style>
	:root { color-scheme: light; }
	html, body { height: 100%; }
	body { margin: 0; padding: 0; background: #808080; user-select: none;
		display: flex; flex-direction: column; overflow: hidden; }
	/* The scrolling half of the ONE editor: toolbar, canvas, properties.
	   The markup pane below shares the same document and the same tab. */
	.work { flex: 1 1 auto; min-height: 0; overflow: auto; position: relative; }
	.toolbar { position: sticky; top: 0; z-index: 10; display: flex; flex-wrap: wrap; gap: 4px;
		align-items: center; background: #2d2d2d; color: #ccc; padding: 6px 10px;
		font: 12px var(--vscode-font-family, sans-serif); }
	.toolbar .tool { background: #3c3c3c; color: #ddd; border: 1px solid #555; padding: 2px 8px;
		border-radius: 3px; cursor: pointer; white-space: nowrap; }
	/* The blue is ROLLOVER feedback, not a latch: an armed tool shows no
	   fill (the canvas's crosshair announces placing mode instead). */
	.toolbar .tool:hover { background: #0e639c; color: #fff; border-color: #1177bb; }
	.toolbar label { display: flex; gap: 4px; align-items: center; margin-inline-start: 8px; white-space: nowrap; }
	.toolbar input[type="checkbox"] { flex-shrink: 0; }
	.toolbar select { background: #3c3c3c; color: #ddd; border: 1px solid #555;
		border-radius: 3px; font: inherit; }
	.main { display: flex; align-items: flex-start; direction: ltr; }
	.stage { padding: 24px; flex: 1; min-width: 0; }
	/* The pane floats: the aside's gutter wears the designer's own gray, and
	   the content is a dark card with its own edge and shadow. */
	.props { width: 240px; flex: none; position: sticky; top: var(--toolbar-h, 40px); box-sizing: border-box;
		max-height: calc(100vh - var(--toolbar-h, 40px) - 8px); overflow-y: auto; background: #808080; color: #ccc;
		font: 12px var(--vscode-font-family, sans-serif); padding: 10px; }
	#propsBody { background: #252526; border: 1px solid #3c3c3c; border-radius: 4px;
		box-shadow: 0 2px 8px rgba(0, 0, 0, 0.35); overflow: hidden; padding-bottom: 6px;
		direction: ltr; unicode-bidi: isolate; }
	.props .props-head { padding: 6px 10px; font-weight: bold; background: #2d2d2d;
		position: sticky; top: 0; display: flex; justify-content: space-between; align-items: center; gap: 6px; }
	.props .props-head span { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; line-height: 1.45; }
	.props .props-sash { position: absolute; left: 0; top: 0; bottom: 0; width: 5px;
		cursor: col-resize; z-index: 2; }
	.props .props-sash:hover { background: rgba(14, 99, 156, 0.4); }
	.props-collapse { background: none; border: none; color: #ccc; cursor: pointer;
		font: inherit; padding: 0 2px; flex-shrink: 0; }
	.props-collapse:hover { color: #fff; }
	.props.collapsed { width: 24px !important; overflow: hidden; }
	.props.collapsed .row, .props.collapsed .props-head span, .props.collapsed .props-sash { display: none; }
	.props .row { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1.22fr); align-items: center;
		padding: 1px 8px 1px 10px; column-gap: 4px; }
	.props .row > * { min-width: 0; }
	.props .row:hover { background: #2a2d2e; }
	.props label { overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
		cursor: default; }
	.props input { width: 100%; min-width: 0; box-sizing: border-box; background: #3c3c3c; color: #ddd;
		border: 1px solid transparent; padding: 2px 4px; font: inherit; }
	.props input:focus { border-color: #0e639c; outline: none; }
	.props input:disabled { color: #888; }
	.props select { width: 100%; min-width: 0; box-sizing: border-box; background: #3c3c3c; color: #ddd;
		border: 1px solid transparent; padding: 2px 2px; font: inherit; }
	.props select:focus { border-color: #0e639c; outline: none; }
	.props .colorcell { display: flex; gap: 4px; align-items: center; min-width: 0; }
	.props .swatch { width: 16px; height: 16px; flex: none; border: 1px solid #555;
		cursor: pointer; background: transparent; padding: 0; }
	.colorpop { position: fixed; z-index: 30; background: #2d2d2d; border: 1px solid #555;
		border-radius: 4px; box-shadow: 0 4px 12px rgba(0, 0, 0, 0.5); padding: 8px; width: 208px; }
	.colorpop .grid { display: grid; grid-template-columns: repeat(8, 1fr); gap: 3px; }
	.colorpop .grid button { width: 20px; height: 16px; border: 1px solid #555; cursor: pointer;
		padding: 0; }
	.colorpop .grid button:hover { outline: 2px solid #0e639c; }
	.colorpop .sys { margin-top: 6px; max-height: 120px; overflow-y: auto; }
	.colorpop .sys button { display: flex; gap: 6px; align-items: center; width: 100%;
		background: none; border: none; color: #ccc; cursor: pointer; font: inherit;
		padding: 1px 2px; text-align: left; }
	.colorpop .sys button:hover { background: #3c3c3c; }
	.colorpop .sys i { width: 12px; height: 12px; flex: none; border: 1px solid #555;
		display: inline-block; }
	.toolbar .cmd { background: #3c3c3c; color: #ddd; border: 1px solid #555; padding: 2px 8px;
		border-radius: 3px; cursor: pointer; font: inherit; white-space: nowrap; }
	.toolbar .cmd:hover:not(:disabled) { background: #0e639c; color: #fff; border-color: #1177bb; }
	.toolbar .cmd:disabled { opacity: 0.45; cursor: default; }
	.toolbar .sep { width: 1px; align-self: stretch; background: #555; margin: 0 4px; }
	/* The Tab Order dialog, the VBE's own: one list, Move Up and Move Down. */
	.taborder { position: fixed; z-index: 40; left: 50%; top: 20%; transform: translateX(-50%);
		background: #252526; color: #ccc; border: 1px solid #555; border-radius: 4px;
		box-shadow: 0 6px 24px rgba(0, 0, 0, 0.55); padding: 10px; width: min(380px, calc(100vw - 24px));
		box-sizing: border-box; font: 12px var(--vscode-font-family, sans-serif); }
	.taborder h3 { margin: 0 0 8px; font-size: 12px; font-weight: bold; overflow-wrap: break-word; }
	.taborder ol { list-style: none; margin: 0; padding: 0; max-height: 240px; overflow-y: auto;
		border: 1px solid #3c3c3c; background: #1e1e1e; }
	.taborder li { padding: 3px 8px; cursor: pointer; display: flex; justify-content: space-between; gap: 8px; direction: ltr; unicode-bidi: isolate; }
	.taborder li > span:first-child { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; line-height: 1.45; direction: ltr; unicode-bidi: isolate; }
	.taborder li.picked { background: #0e639c; color: #fff; }
	.taborder li span.at { color: #808080; flex-shrink: 0; direction: ltr; unicode-bidi: isolate; }
	.taborder li.picked span.at { color: #cfe3f5; }
	.taborder .row { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 8px; justify-content: flex-end; }
	.taborder button { background: #3c3c3c; color: #ddd; border: 1px solid #555; padding: 3px 10px;
		border-radius: 3px; cursor: pointer; font: inherit; white-space: nowrap; }
	.taborder button:hover:not(:disabled) { background: #4a4a4a; }
	.taborder button:disabled { opacity: 0.45; cursor: default; }
	.taborder .primary { background: #0e639c; border-color: #1177bb; color: #fff; }
	.props .fontcell { display: flex; gap: 2px; align-items: center; min-width: 0; }
	.props .fontdrop { flex: none; width: 16px; align-self: stretch; background: none;
		border: 1px solid transparent; color: #ccc; cursor: pointer; padding: 0; font-size: 9px; }
	.props .fontdrop:hover { border-color: #555; }
	.fontpop { position: fixed; z-index: 30; background: #2d2d2d; border: 1px solid #555;
		border-radius: 4px; box-shadow: 0 4px 12px rgba(0, 0, 0, 0.5); padding: 4px; width: 208px;
		max-height: 240px; overflow-y: auto; }
	.fontpop button { display: block; width: 100%; background: none; border: none; color: #ccc;
		cursor: pointer; padding: 2px 6px; text-align: left; font-size: 13px; white-space: nowrap;
		overflow: hidden; text-overflow: ellipsis; }
	.fontpop button:hover { background: #3c3c3c; }
	.fontpop button.current { color: #fff; background: #0e639c; }
	.dialog { width: ${width}pt; box-shadow: 2px 2px 8px rgba(0,0,0,.5); position: relative; }
	.dialog.form-selected { outline: 1px dashed #0e639c; outline-offset: 2px; }
	.form-handle { position: absolute; width: 7px; height: 7px; background: #fff;
		border: 1px solid #0e639c; z-index: 7; }
	.titlebar { background: #fff; color: #000; padding: 4px 8px; border-bottom: 1px solid #e5e5e5;
		font: 9pt 'Segoe UI', Tahoma, sans-serif; display: flex; justify-content: space-between; }
	.client { position: relative; width: ${width}pt; height: ${height}pt;
		background: ${formBack}; overflow: hidden; color: ${formFore}; ${formBorder}${formPicture}${formFont} }
	.rail { position: absolute; background: #d4d0c8; border: 1px solid #a0a0a0; z-index: 3;
		pointer-events: none; }
	.rail.v { right: 0; top: 0; bottom: 0; width: 11pt; }
	.rail.h { left: 0; right: 0; bottom: 0; height: 11pt; }
	img.cpic { max-width: none; max-height: none; }
	/* VB6 kinds the MSForms canvas never had: a menu bar, a PictureBox
	   (a sunken surface without a legend), a Line drawn between its two
	   points, a Shape in its own shape, a Timer's design-time icon. */
	.menubar { background: #f0f0f0; border-bottom: 1px solid #a0a0a0; padding: 1px 4px;
		font: 8.25pt 'MS Sans Serif', Tahoma, sans-serif; color: #000; display: flex; gap: 12px; }
	.frame.picture { border: 2px inset #d9d9d9; }
	.frame.picture > .surface { position: absolute; inset: 0; }
	.foreign > .surface { position: absolute; inset: 0; }
	.line { background: transparent; border: none; box-shadow: none; overflow: visible; }
	.line svg { display: block; overflow: visible; }
	.shape { box-shadow: none; }
	.timer { background: #f0f0f0; border: 1px solid #808080; display: flex; align-items: center;
		justify-content: center; font-size: 12pt; }
	/* A Data control: its record navigator, with the caption between the arrows. */
	.data { background: #d4d0c8; border: 2px inset #d9d9d9; display: flex; align-items: center; gap: 1px;
		overflow: hidden; padding: 1px; }
	.data .nav { background: #d4d0c8; border: 1px outset #f0f0f0; min-width: 14px; text-align: center;
		font-size: 7pt; line-height: 1.4; }
	.data .cap { flex: 1 1 auto; text-align: center; overflow: hidden; white-space: nowrap; }
	/* An OLE container: the empty frame the designer shows until an object is inserted. */
	.ole { background: #fff; border: 1px solid #a0a0a0; display: flex; align-items: center; justify-content: center;
		color: #808080; overflow: hidden; }
	/* While grid snap is on, every design surface shows the 6pt lattice the
	   snapping answers to, as the VBE's dotted face does. The half-cell
	   offset centers a dot on each grid point, so dots mark exactly where a
	   snapped edge lands.

	   A control with no fill of its own is transparent, as a label usually is,
	   so the lattice shows through its text: it is drawn light enough to read
	   through rather than dark enough to compete with the glyphs. */
	body.grid-on [data-surface]::before { content: ''; position: absolute; inset: 0;
		background-image: radial-gradient(circle, #c9c9c9 0.7px, transparent 0.7px);
		background-size: 6pt 6pt; background-position: -3pt -3pt; pointer-events: none; }
	.ctl { position: absolute; box-sizing: border-box; overflow: hidden; white-space: nowrap; }
	.ctl.selected { outline: 1px dashed #0e639c; outline-offset: 1px; }
	/* A multi-selection: the ANCHOR keeps the dashed outline and the resize
	   handles, the others wear a solid tint. Align and Make Same Size read
	   the anchor, so which control that is has to be visible. */
	.ctl.co-selected { outline: 2px solid rgba(14, 99, 156, 0.85); outline-offset: 1px; }
	/* Hover ergonomics, adopted from the vbide designer (settled 2026-08-15):
	   the control a click would select lights up, and only the DEEPEST hovered
	   one does - without :has, a Frame outlines under its own children. The
	   HAND across the whole face because every inch responds to a press; the
	   four-way MOVE only on the control a press would actually pick up and
	   carry; a handle keeps its own resize cursor; a drag in flight paints
	   the whole canvas with its gesture's cursor. */
	.ctl:hover:not(:has(.ctl:hover)) { outline: 1px solid rgba(74, 106, 157, 0.8); outline-offset: 1px; }
	.client, .ctl { cursor: pointer; }
	.ctl.selected { cursor: move; }
	.ctl.dragging { z-index: 5; opacity: 0.85; pointer-events: none; }
	.client.gesture-move, .client.gesture-move * { cursor: move !important; }
	.client.gesture-resize, .client.gesture-resize * { cursor: inherit; }
	.label { display: flex; align-items: flex-start; }
	.edit { background: #fff; color: #000; border: 1px solid #7a7a7a; padding: 1px 2px;
		box-shadow: inset 1px 1px 2px rgba(0, 0, 0, 0.08); }
	.combo { display: flex; justify-content: space-between; align-items: center; }
	.combo .drop { border-left: 1px solid #a0a0a0; background: #f0f0f0; align-self: stretch;
		display: flex; align-items: center; padding: 0 2px; }
	.opt { display: flex; align-items: center; gap: 4px; }
	.opt .box { width: 9pt; height: 9pt; background: #fff; border: 1px solid #7a7a7a; flex: none; }
	.opt .box.on::after { content: '\\2713'; display: block; text-align: center; line-height: 9pt; }
	.opt .radio { width: 9pt; height: 9pt; background: #fff; border: 1px solid #7a7a7a;
		border-radius: 50%; flex: none; }
	.opt .radio.on { background: radial-gradient(circle at center, #000 35%, #fff 40%); }
	.button { background: linear-gradient(#f6f6f6, #e8e8e8); border: 1px solid #8b8b8b;
		border-radius: 2px; box-shadow: 0 1px 1px rgba(0, 0, 0, 0.10);
		display: flex; align-items: center; justify-content: center; }
	.button.pressed { border-style: inset; }
	.image, .foreign { border: 1px solid #a0a0a0;
		background: repeating-linear-gradient(45deg, #ddd 0 6px, #eee 6px 12px);
		display: flex; align-items: center; justify-content: center; color: #555; font-size: 7pt; }
	.image.pictured { background: #fff; }
	.spin { display: flex; flex-direction: column; }
	.spin span { flex: 1; background: #f0f0f0; border: 1px solid #a0a0a0;
		display: flex; align-items: center; justify-content: center; font-size: 6pt; }
	/* No position here: .ctl already places the control absolutely, and that
	   is the containing block ::after needs. Saying relative again took the
	   scroll bar out of its stated place and into the flow. */
	.scroll { background: #d4d0c8; border: 1px solid #a0a0a0; }
	.scroll::after { content: ''; position: absolute; left: 1px; right: 1px; top: 15%; height: 30%;
		background: #f0f0f0; border: 1px solid #808080; }
	.frame { border: 1px solid #bdbdbd; box-shadow: inset 0 0 0 1px #fbfbfb;
		overflow: visible; }
	.frame .legend { position: absolute; top: 0; left: 6pt; transform: translateY(-55%);
		background: ${formBack}; padding: 0 3px; line-height: 1.1; z-index: 1; }
	.frame .surface { position: absolute; inset: 0; overflow: hidden; background: #f0f0f0; }
	.tabs { display: flex; gap: 1px; padding: 0 2px; height: 14pt; align-items: flex-end;
		position: relative; z-index: 1; }
	.tab { background: #f0f0f0; border: 1px solid #a0a0a0; border-bottom: none;
		padding: 0 8px 1px; border-radius: 3px 3px 0 0; cursor: pointer; }
	.tab.active { background: #fff; position: relative; top: 1px; }
	.tabstrip, .multipage { background: #f0f0f0; overflow: visible; }
	.tabbody, .pagearea { position: absolute; inset: 14pt 0 0; border: 1px solid #bdbdbd;
		box-shadow: inset 0 0 0 1px #fbfbfb; background: #f0f0f0; overflow: hidden; }
	.page { position: absolute; inset: 0; background: #f0f0f0; }
	.handle { position: absolute; width: 6px; height: 6px; background: #fff;
		border: 1px solid #0e639c; z-index: 5; }
	.marquee { position: absolute; border: 1px dashed #0e639c; background: rgba(14, 99, 156, 0.10);
		z-index: 6; pointer-events: none; }
	.guide { position: absolute; background: #e51400; z-index: 4; pointer-events: none; }
	.guide.v { width: 1px; top: 0; bottom: 0; }
	.guide.h { height: 1px; left: 0; right: 0; }
	.cpic { flex: none; pointer-events: none; }
	.diag { color: #ff6b6b; margin-inline-start: 12px; font-weight: bold; direction: ltr; unicode-bidi: isolate; }
	.placing, .placing .ctl { cursor: crosshair !important; }
	.ghost { position: absolute; border: 1px dashed #0e639c; background: rgba(14, 99, 156, 0.12);
		z-index: 6; pointer-events: none; }
	.drop-target { outline: 2px solid #0e639c; outline-offset: -2px; }
	/* The vbide splitter chrome between the canvas and the markup pane: an
	   arrow either side of the dots collapses one half or the other, and the
	   dots DRAG the split - all inside this one editor now. */
	.split-grip { flex: none; height: 14px;
		background: #2d2d2d; border-top: 1px solid #3c3c3c; display: flex;
		align-items: stretch; justify-content: center; }
	.grip-dots { display: flex; align-items: center; justify-content: center; gap: 3px;
		padding: 0 18px; cursor: ns-resize; }
	.grip-dots span { width: 3px; height: 3px; border-radius: 50%; background: #777; }
	.grip-dots:hover span { background: #ccc; }
	.grip-btn { background: none; border: none; color: #777; cursor: pointer;
		font-size: 8px; padding: 0 8px; }
	.grip-btn:hover { color: #fff; }
	/* The markup pane: the .form document itself, one face of one editor.
	   The COLOR rides a layer under a transparent-text textarea - the caret,
	   selection, and IME stay native while the paint underneath speaks the
	   dialect. The two layers MUST share every text metric. */
	.markup-pane { flex: none; display: flex; flex-direction: column; min-height: 0;
		background: #1e1e1e; }
	.markup-pane.fill { flex: 1 1 auto; }
	.markup-error { display: none; background: #5a1d1d; color: #f48771; padding: 2px 10px;
		font: 12px var(--vscode-font-family, sans-serif); white-space: pre-wrap; }
	.markup-editor { position: relative; flex: 1 1 auto; min-height: 0; overflow: hidden; direction: ltr; unicode-bidi: isolate; text-align: left; }
	#markupText, #markupColor { position: absolute; inset: 0; margin: 0; border: none;
		box-sizing: border-box; padding: 6px 10px; font: 13px Consolas, 'Courier New', monospace;
		line-height: 1.4; white-space: pre; tab-size: 4; direction: ltr; unicode-bidi: isolate; text-align: left; }
	#markupText { outline: none; resize: none; width: 100%; height: 100%;
		background: transparent; color: transparent; caret-color: #d4d4d4;
		overflow: auto; user-select: text; z-index: 2; }
	#markupText::selection { background: rgba(38, 79, 120, 0.9); color: transparent; }
	#markupColor { overflow: hidden; color: #d4d4d4; pointer-events: none; z-index: 1; }
	#markupColor .mk-t { color: #569cd6; }
	#markupColor .mk-a { color: #9cdcfe; }
	#markupColor .mk-s { color: #ce9178; }
	#markupColor .mk-p { color: #808080; }
	#markupColor .mk-c { color: #6a9955; }
</style>
</head>
<body>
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
	<div class="dialog${options.selected === '' ? ' form-selected' : ''}">
		<div class="titlebar"><span>${esc(caption)}</span><span>&#10005;</span></div>${menuBar}
		<div class="client" data-surface="">${scrollRails}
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
${interactive ? `	<script nonce="${nonce}">
	(() => {
		const vscode = typeof acquireVsCodeApi === 'function' ? acquireVsCodeApi() : undefined;
		const post = (msg) => { if (vscode) { vscode.postMessage(msg); } };
		let UI = ${designerI18nJson};
		const ui = (k, fb, params) => {
			let s = UI[k] || fb;
			if (params) {
				for (const [pk, pv] of Object.entries(params)) {
					s = s.replaceAll('{' + pk + '}', () => String(pv));
				}
			}
			return s;
		};

		const toolbarEl = document.getElementById('toolbar');
		const syncToolbarHeight = () => {
			if (!toolbarEl) { return; }
			const h = toolbarEl.offsetHeight;
			if (h > 0) {
				document.documentElement.style.setProperty('--toolbar-h', h + 'px');
			}
		};
		if (toolbarEl) {
			syncToolbarHeight();
			if (typeof ResizeObserver === 'function') {
				new ResizeObserver(syncToolbarHeight).observe(toolbarEl);
			}
			window.addEventListener('resize', syncToolbarHeight);
		}

		// The panel's identity rides in webview state, so a window reload can
		// deserialize the designer back onto its form.
		if (vscode?.setState) {
			vscode.setState({ ...(vscode.getState?.() ?? {}), ...${JSON.stringify({
				wb: options.identity?.project ?? '',
				mod: options.identity?.module ?? '',
			}).replace(/</g, '\\u003c')} });
		}

		// The Properties pane, following the selection the way the VBE's
		// Properties window does - '' is the form itself. Rows arrive baked
		// from the engine (the same fields the markup prints); committing an
		// edit posts ONE property write, and the canvas re-renders from the
		// bytes. Escape in a row reverts it without touching the selection.
		const PROPS = ${propsJson};
		const FORM_NAME = ${JSON.stringify(options.formName).replace(/</g, '\\u003c')};
		const propsPane = document.getElementById('props');
		const propsBody = document.getElementById('propsBody');
		const mergeState = (patch) => {
			if (vscode?.setState) {
				vscode.setState({ ...(vscode.getState?.() ?? {}), ...patch });
			}
		};
		const paneState = vscode?.getState?.() ?? {};
		let propsCollapsed = paneState.propsCollapsed === true;
		let propsWidth = typeof paneState.propsWidth === 'number' ? paneState.propsWidth : 240;
		const applyPropsChrome = () => {
			if (!propsPane) { return; }
			propsPane.classList.toggle('collapsed', propsCollapsed);
			propsPane.style.width = propsCollapsed ? '' : propsWidth + 'px';
		};
		applyPropsChrome();
		const BOOL_PROPS = new Set(['Enabled', 'Locked', 'MultiLine', 'WordWrap', 'AutoSize',
			'Visible', 'TabStop', 'Default', 'Cancel', 'Font.Bold', 'Font.Italic',
			'Font.Underline', 'Font.Strikethrough', 'ShowModal', 'WhatsThisButton']);
		for (const prop of ${boolsJson}) { BOOL_PROPS.add(prop); }
		// Both tables are keyed by Kind.Prop first and by bare property name
		// after, and the generator has already merged in whatever the host's
		// own vocabulary adds.
		const ENUM_OPTIONS = ${enumsJson};
		const ROW_EDITORS = ${editorsJson};
		const editorOf = (kind, prop) => ROW_EDITORS[kind + '.' + prop] || ROW_EDITORS[prop];
		const SYSTEM_COLORS = ${JSON.stringify(WINDOWS_PALETTE)};
		// Every face the picker offers: the common Windows set plus whatever
		// the form already uses, kept when the renderer can actually resolve
		// it (in-use names always stay - the list must not hide the truth).
		const FONT_FACES = (() => {
			const names = ['Tahoma', 'Segoe UI', 'Segoe UI Semibold', 'Arial', 'Arial Black',
				'Arial Narrow', 'Bahnschrift', 'Book Antiqua', 'Bookman Old Style', 'Calibri',
				'Calibri Light', 'Cambria', 'Candara', 'Century Gothic', 'Comic Sans MS',
				'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Franklin Gothic Medium',
				'Garamond', 'Georgia', 'Impact', 'Lucida Console', 'Lucida Sans Unicode',
				'Microsoft Sans Serif', 'MS Sans Serif', 'MS Serif', 'Palatino Linotype',
				'Segoe Print', 'Segoe Script', 'Sylfaen', 'Symbol', 'Times New Roman',
				'Trebuchet MS', 'Verdana', 'Webdings', 'Wingdings'];
			const used = new Set();
			for (const info of Object.values(PROPS)) {
				for (const row of info.rows) {
					if (editorOf(info.kind, row.prop) === 'font' && row.value) {
						used.add(row.value);
						if (!names.includes(row.value)) { names.push(row.value); }
					}
				}
			}
			const present = names.filter((face) => {
				if (used.has(face)) { return true; }
				const safeFace = face.replace(/["'\\\\]/g, '');
				try { return document.fonts.check('12px "' + safeFace + '"'); } catch { return true; }
			});
			return (present.length ? present : names).sort((a, b) => a.localeCompare(b));
		})();
		// vbide's ramp: a greys row, then eight hues by seven lightness steps.
		const paletteSwatches = (() => {
			const rows = [['#000000', '#404040', '#808080', '#a6a6a6', '#c0c0c0', '#d9d9d9', '#f0f0f0', '#ffffff']];
			const hsl = (h, sPct, l) => {
				const a = (sPct * Math.min(l, 100 - l)) / 100;
				const ch = (n) => {
					const k = (n + h / 30) % 12;
					const v = l - a * Math.max(-1, Math.min(k - 3, Math.min(9 - k, 1)));
					return Math.round((v * 255) / 100).toString(16).padStart(2, '0');
				};
				return '#' + ch(0) + ch(8) + ch(4);
			};
			for (const l of [22, 32, 42, 52, 62, 74, 86]) {
				rows.push([0, 30, 60, 120, 180, 210, 270, 330].map((h) => hsl(h, 68, l)));
			}
			return rows.flat();
		})();
		const cssOfColorValue = (value) => value.startsWith('#') ? value : (SYSTEM_COLORS[value] ?? 'transparent');
		let colorPop = null;
		const closeColorPop = () => { colorPop?.remove(); colorPop = null; };
		let fontPop = null;
		const closeFontPop = () => { fontPop?.remove(); fontPop = null; };
		document.addEventListener('pointerdown', (e) => {
			if (colorPop && !e.target.closest('.colorpop') && !e.target.closest('.swatch')) { closeColorPop(); }
			if (fontPop && !e.target.closest('.fontpop') && !e.target.closest('.fontdrop')) { closeFontPop(); }
		}, true);
		const openFontPop = (anchor, current, apply) => {
			closeFontPop();
			fontPop = document.createElement('div');
			fontPop.className = 'fontpop';
			for (const face of FONT_FACES) {
				const b = document.createElement('button');
				b.textContent = face;
				b.style.fontFamily = '"' + face.replace(/["'\\\\]/g, '') + '", Tahoma, sans-serif';
				if (face === current) { b.classList.add('current'); }
				b.addEventListener('click', () => { apply(face); closeFontPop(); });
				fontPop.appendChild(b);
			}
			document.body.appendChild(fontPop);
			const at = anchor.getBoundingClientRect();
			const width = 208;
			fontPop.style.left = Math.max(4, Math.min(window.innerWidth - width - 4, at.left - width + at.width)) + 'px';
			fontPop.style.top = Math.min(window.innerHeight - fontPop.offsetHeight - 4, at.bottom + 2) + 'px';
			const currentRow = fontPop.querySelector('.current');
			if (currentRow) { currentRow.scrollIntoView({ block: 'center' }); }
		};
		const openColorPop = (anchor, apply) => {
			closeColorPop();
			colorPop = document.createElement('div');
			colorPop.className = 'colorpop';
			const grid = document.createElement('div');
			grid.className = 'grid';
			for (const hex of paletteSwatches) {
				const b = document.createElement('button');
				b.style.background = hex;
				b.title = hex;
				b.addEventListener('click', () => { apply(hex); closeColorPop(); });
				grid.appendChild(b);
			}
			const sys = document.createElement('div');
			sys.className = 'sys';
			for (const name of Object.keys(SYSTEM_COLORS)) {
				const b = document.createElement('button');
				const chip = document.createElement('i');
				chip.style.background = SYSTEM_COLORS[name];
				b.append(chip, document.createTextNode(name));
				b.addEventListener('click', () => { apply(name); closeColorPop(); });
				sys.appendChild(b);
			}
			colorPop.append(grid, sys);
			document.body.appendChild(colorPop);
			const at = anchor.getBoundingClientRect();
			const width = 208;
			colorPop.style.left = Math.max(4, Math.min(window.innerWidth - width - 4, at.left - width + at.width)) + 'px';
			colorPop.style.top = Math.min(window.innerHeight - colorPop.offsetHeight - 4, at.bottom + 2) + 'px';
		};

		let lastPropsTarget = '';
		const renderProps = (target) => {
			if (!propsPane || !propsBody) { return; }
			lastPropsTarget = target;
			const info = PROPS[target];
			propsBody.textContent = '';
			if (!info) { return; }
			const head = document.createElement('div');
			head.className = 'props-head';
			const title = document.createElement('span');
			title.textContent = (target === '' ? FORM_NAME : target) + ' (' + info.kind + ')';
			const collapse = document.createElement('button');
			collapse.className = 'props-collapse';
			collapse.textContent = propsCollapsed ? '\u00ab' : '\u00bb';
			collapse.title = propsCollapsed
				? ui('expandPropsTitle', 'Expand the properties pane')
				: ui('collapsePropsTitle', 'Collapse the properties pane');
			collapse.addEventListener('click', () => {
				propsCollapsed = !propsCollapsed;
				applyPropsChrome();
				mergeState({ propsCollapsed });
				renderProps(lastPropsTarget);
			});
			head.append(title, collapse);
			propsBody.appendChild(head);
			for (const row of info.rows) {
				const div = document.createElement('div');
				div.className = 'row';
				const label = document.createElement('label');
				label.textContent = row.prop;
				label.title = row.prop;
				div.appendChild(label);
				const commit = (value) => {
					if (value === row.value) { return; }
					post({ type: 'setProp', name: target, prop: row.prop, value });
				};
				const kindProp = info.kind + '.' + row.prop;
				const enumOptions = ENUM_OPTIONS[kindProp] || ENUM_OPTIONS[row.prop];
				const editor = editorOf(info.kind, row.prop);
				if (BOOL_PROPS.has(kindProp) || BOOL_PROPS.has(row.prop)) {
					const pick = document.createElement('select');
					for (const v of ['True', 'False']) {
						const o = document.createElement('option');
						o.value = v; o.textContent = v;
						pick.appendChild(o);
					}
					pick.value = row.value === 'True' ? 'True' : 'False';
					pick.addEventListener('change', () => commit(pick.value));
					div.appendChild(pick);
				} else if (enumOptions) {
					const pick = document.createElement('select');
					if (!enumOptions.some(([v]) => v === row.value)) {
						const blank = document.createElement('option');
						blank.value = row.value;
						if (!row.value) { blank.dataset.defaultOption = '1'; }
						blank.textContent = row.value || ui('defaultOption', '(default)');
						pick.appendChild(blank);
					}
					for (const [v, word] of enumOptions) {
						const o = document.createElement('option');
						o.value = v;
						o.textContent = /^[A-Za-z]/.test(v) ? word : v + ' - ' + word;
						pick.appendChild(o);
					}
					pick.value = row.value;
					pick.addEventListener('change', () => commit(pick.value));
					div.appendChild(pick);
				} else if (editor === 'color') {
					const cell = document.createElement('div');
					cell.className = 'colorcell';
					const swatch = document.createElement('button');
					swatch.className = 'swatch';
					swatch.title = ui('pickColorTitle', 'Pick a color');
					swatch.style.background = row.value ? cssOfColorValue(row.value) : 'transparent';
					const input = document.createElement('input');
					input.value = row.value;
					input.addEventListener('keydown', (e) => {
						if (e.key === 'Enter') { input.blur(); }
						if (e.key === 'Escape') { input.value = row.value; input.blur(); }
					});
					input.addEventListener('change', () => commit(input.value));
					swatch.addEventListener('click', () => openColorPop(swatch, (value) => {
						input.value = value;
						swatch.style.background = cssOfColorValue(value);
						commit(value);
					}));
					cell.append(swatch, input);
					div.appendChild(cell);
				} else if (editor === 'font') {
					const cell = document.createElement('div');
					cell.className = 'fontcell';
					const input = document.createElement('input');
					input.value = row.value;
					input.addEventListener('keydown', (e) => {
						if (e.key === 'Enter') { input.blur(); }
						if (e.key === 'Escape') { input.value = row.value; input.blur(); }
					});
					input.addEventListener('change', () => commit(input.value));
					const drop = document.createElement('button');
					drop.className = 'fontdrop';
					drop.title = ui('pickFontTitle', 'Pick a font');
					drop.textContent = String.fromCharCode(0x25be);
					drop.addEventListener('click', () => openFontPop(drop, input.value, (face) => {
						input.value = face;
						commit(face);
					}));
					cell.append(input, drop);
					div.appendChild(cell);
				} else {
					const input = document.createElement('input');
					input.value = row.value;
					input.disabled = target === '' && row.prop === 'Name';
					if (row.prop === 'Font.Size') { input.type = 'number'; input.step = '0.25'; input.min = '1'; }
					else if (editor === 'number') { input.type = 'number'; input.step = 'any'; }
					input.addEventListener('keydown', (e) => {
						if (e.key === 'Enter') { input.blur(); }
						if (e.key === 'Escape') { input.value = row.value; input.blur(); }
					});
					input.addEventListener('change', () => commit(input.value));
					div.appendChild(input);
				}
				propsBody.appendChild(div);
			}
		};

		// The sash on the pane's left edge resizes it; the width persists.
		const propsSash = document.getElementById('propsSash');
		let sashDrag = false;
		propsSash?.addEventListener('pointerdown', (e) => { sashDrag = true; e.preventDefault(); });
		document.addEventListener('pointermove', (e) => {
			if (!sashDrag || !propsPane) { return; }
			const edge = propsPane.getBoundingClientRect().right;
			propsWidth = Math.min(480, Math.max(140, edge - e.clientX));
			propsPane.style.width = propsWidth + 'px';
		});
		document.addEventListener('pointerup', () => {
			if (sashDrag) { sashDrag = false; mergeState({ propsWidth }); }
		});

		// The VBE's double-click: jump to the control's DEFAULT event
		// handler in the code face - Click for buttons and labels, Change
		// for inputs - creating the stub when none exists. The empty face is
		// the form itself: UserForm_Click, whatever the form is named. A
		// dblclick inside a container resolves to the DEEPEST control under
		// the pointer, so a page's empty area belongs to its MultiPage.
		const DEFAULT_EVENTS = Object.assign({
			Form: 'Click', CommandButton: 'Click', Label: 'Click', TextBox: 'Change',
			ComboBox: 'Change', ListBox: 'Click', CheckBox: 'Click', OptionButton: 'Click',
			ToggleButton: 'Click', Frame: 'Click', MultiPage: 'Change', TabStrip: 'Change',
			ScrollBar: 'Change', SpinButton: 'Change', Image: 'Click',
		}, ${defaultEventsJson});
		document.addEventListener('dblclick', (e) => {
			if (e.target.closest('.toolbar') || e.target.closest('.props')) { return; }
			if (!e.target.closest('.dialog')) { return; }
			const ctl = e.target.closest('.ctl');
			const name = ctl ? ctl.dataset.name : '';
			const kind = PROPS[name] ? PROPS[name].kind : '';
			// A kind the table names with an empty event has no events at all
			// (a VB6 Line or Shape); the host refuses it by name.
			const event = Object.prototype.hasOwnProperty.call(DEFAULT_EVENTS, kind) ? DEFAULT_EVENTS[kind] : 'Click';
			post({ type: 'openHandler', name, event });
		});

		// Every gesture re-renders the whole page, which reset the snap
		// toggles to their defaults - a toggle the user turned OFF came back
		// ON after the next drag. The webview state store survives reloads,
		// so the toggles read from it and every change writes back.
		//
		// The two snaps are rivals - grid pulls to fixed lines, neighbors to
		// living ones, and both at once fight over the same drag - so checking
		// either one clears the other. Both may be off. While grid snap is on,
		// the surfaces paint the lattice it answers to.
		const savedState = vscode?.getState?.() ?? {};
		const gridBox = document.getElementById('snapGrid');
		const neighborsBox = document.getElementById('snapNeighbors');
		if (savedState.grid !== undefined) { gridBox.checked = savedState.grid; }
		if (savedState.neighbors !== undefined) { neighborsBox.checked = savedState.neighbors; }
		if (gridBox.checked && neighborsBox.checked) { neighborsBox.checked = false; }
		const syncGridDots = () => { document.body.classList.toggle('grid-on', gridBox.checked); };
		const saveToggles = () => {
			if (vscode?.setState) {
				vscode.setState({
					...(vscode.getState?.() ?? {}),
					grid: gridBox.checked,
					neighbors: neighborsBox.checked,
					zoom: ZOOM / FORM_ZOOM,
				});
			}
		};
		gridBox.addEventListener('change', () => {
			if (gridBox.checked) { neighborsBox.checked = false; }
			syncGridDots();
			saveToggles();
		});
		neighborsBox.addEventListener('change', () => {
			if (neighborsBox.checked) { gridBox.checked = false; }
			syncGridDots();
			saveToggles();
		});
		syncGridDots();

		// The split between the canvas and the markup is INTERNAL now - the
		// designer and its markup are one document in one editor - so the
		// grip is plain flex arithmetic: the dots drag the pane height, the
		// arrows are the vbide toggles (collapse one half, the flipped arrow
		// restores), and a manual drag always resets a collapse.
		const workArea = document.querySelector('.work');
		const markupPane = document.getElementById('markupPane');
		const gripUp = document.getElementById('gripUp');
		const gripDown = document.getElementById('gripDown');
		let markupHeight = typeof savedState.markupHeight === 'number' ? savedState.markupHeight : 160;
		let splitCollapsed = savedState.splitCollapsed === 'canvas' || savedState.splitCollapsed === 'markup'
			? savedState.splitCollapsed : null;
		const paintSplit = () => {
			if (!markupPane || !workArea) { return; }
			workArea.style.display = splitCollapsed === 'canvas' ? 'none' : '';
			markupPane.style.display = splitCollapsed === 'markup' ? 'none' : 'flex';
			markupPane.classList.toggle('fill', splitCollapsed === 'canvas');
			markupPane.style.height = splitCollapsed === 'canvas' ? 'auto' : Math.max(60, markupHeight) + 'px';
			if (gripUp) {
				gripUp.innerHTML = splitCollapsed === 'canvas' ? '&#9660;' : '&#9650;';
				gripUp.title = splitCollapsed === 'canvas'
					? ui('restoreSplitTitle', 'Restore the split')
					: ui('collapseDesignerTitle', 'Collapse the designer: the markup takes the space');
			}
			if (gripDown) {
				gripDown.innerHTML = splitCollapsed === 'markup' ? '&#9650;' : '&#9660;';
				gripDown.title = splitCollapsed === 'markup'
					? ui('restoreSplitTitle', 'Restore the split')
					: ui('collapseMarkupTitle', 'Collapse the markup: the designer takes the space');
			}
		};
		const setSplit = (collapsed) => {
			splitCollapsed = collapsed;
			mergeState({ splitCollapsed, markupHeight });
			paintSplit();
		};
		gripUp?.addEventListener('click', () => setSplit(splitCollapsed === 'canvas' ? null : 'canvas'));
		gripDown?.addEventListener('click', () => setSplit(splitCollapsed === 'markup' ? null : 'markup'));
		paintSplit();
		const gripDots = document.getElementById('gripDots');
		let gripDrag = null;
		gripDots?.addEventListener('pointerdown', (e) => {
			if (splitCollapsed !== null) { setSplit(null); }
			gripDrag = { y: e.clientY, base: markupPane ? markupPane.getBoundingClientRect().height : markupHeight };
			try { gripDots.setPointerCapture(e.pointerId); } catch { /* capture is a nicety */ }
			e.preventDefault();
		});
		gripDots?.addEventListener('pointermove', (e) => {
			if (!gripDrag || !markupPane) { return; }
			markupHeight = Math.max(60, Math.min(window.innerHeight - 80, gripDrag.base + (gripDrag.y - e.clientY)));
			markupPane.style.height = markupHeight + 'px';
		});
		const endGripDrag = () => {
			if (!gripDrag) { return; }
			gripDrag = null;
			mergeState({ markupHeight, splitCollapsed });
		};
		gripDots?.addEventListener('pointerup', endGripDrag);
		gripDots?.addEventListener('pointercancel', endGripDrag);
		gripDots?.addEventListener('lostpointercapture', endGripDrag);
		window.addEventListener('blur', endGripDrag);

		// The markup pane IS the document, debounced: typing applies after a
		// pause, a parse error lands in the strip without touching the canvas,
		// and the caret, scroll, and focus survive the re-render that follows
		// a successful apply.
		const markupText = document.getElementById('markupText');
		const markupError = document.getElementById('markupError');
		const markupColor = document.getElementById('markupColor');
		// The dialect, painted on the layer UNDER the transparent textarea:
		// one scanner pass over comments, tags, attribute names, quoted
		// values, and punctuation. The two layers share every text metric, so
		// the paint sits exactly under the glyphs the textarea draws. A very
		// large document reads plain instead - a giant paste must never make
		// typing crawl.
		const MK_PAINT_LIMIT = 200000;
		const MK_RE = /<!--[\\s\\S]*?-->|<\\/?[A-Za-z_][A-Za-z0-9_.\\-]*|\\/?>|"[^"]*"|[A-Za-z_][A-Za-z0-9_.]*(?=\\s*=)/g;
		const mkEsc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
		const mkSpan = (cls, text) => "<span class=\\"" + cls + "\\">" + mkEsc(text) + "</span>";
		const paintMarkup = () => {
			if (!markupColor || !markupText) { return; }
			const text = markupText.value;
			if (text.length > MK_PAINT_LIMIT) {
				markupColor.textContent = text;
			} else {
				let html = "";
				let at = 0;
				let m;
				MK_RE.lastIndex = 0;
				while ((m = MK_RE.exec(text)) !== null) {
					if (m.index > at) { html += mkEsc(text.slice(at, m.index)); }
					const tok = m[0];
					const head = tok.charAt(0);
					if (tok.slice(0, 4) === "<!--") {
						html += mkSpan("mk-c", tok);
					} else if (head === "<") {
						const cut = tok.charAt(1) === "/" ? 2 : 1;
						html += mkSpan("mk-p", tok.slice(0, cut)) + mkSpan("mk-t", tok.slice(cut));
					} else if (head === ">" || head === "/") {
						html += mkSpan("mk-p", tok);
					} else if (head === "\\"") {
						html += mkSpan("mk-s", tok);
					} else {
						html += mkSpan("mk-a", tok);
					}
					at = m.index + tok.length;
				}
				html += mkEsc(text.slice(at)) + "\\n";
				markupColor.innerHTML = html;
			}
			markupColor.scrollTop = markupText.scrollTop;
			markupColor.scrollLeft = markupText.scrollLeft;
		};
		let markupTimer = 0;
		let markupScrollTimer = 0;
		// The DRAFT rides the state only while an unflushed local edit is
		// pending: a re-render arrives asynchronously, and any keys typed
		// after the last flush survive without clobbering external edits or
		// undo on focus/scroll.
		const rememberMarkupView = (includeDraft = false) => {
			if (!markupText) { return; }
			const patch = {
				markupCaret: markupText.selectionStart,
				markupScroll: [markupText.scrollLeft, markupText.scrollTop],
				markupFocus: document.activeElement === markupText,
			};
			if (includeDraft) { patch.markupDraft = markupText.value; }
			mergeState(patch);
		};
		const flushMarkup = () => {
			if (!markupText) { return; }
			if (markupTimer) { clearTimeout(markupTimer); markupTimer = 0; }
			rememberMarkupView(false);
			post({ type: 'markupEdit', text: markupText.value });
			mergeState({ markupDraft: null });
		};
		markupText?.addEventListener('input', () => {
			paintMarkup();
			rememberMarkupView(true);
			if (markupTimer) { clearTimeout(markupTimer); }
			markupTimer = setTimeout(flushMarkup, 400);
		});
		markupText?.addEventListener('blur', () => {
			if (markupTimer) { flushMarkup(); }
			rememberMarkupView(false);
		});
		markupText?.addEventListener('focus', () => rememberMarkupView(false));
		markupText?.addEventListener('scroll', () => {
			// The paint must follow the text exactly, every frame it moves.
			if (markupColor) {
				markupColor.scrollTop = markupText.scrollTop;
				markupColor.scrollLeft = markupText.scrollLeft;
			}
			if (markupScrollTimer) { clearTimeout(markupScrollTimer); }
			markupScrollTimer = setTimeout(() => {
				markupScrollTimer = 0;
				rememberMarkupView(false);
			}, 150);
		});
		markupText?.addEventListener('keydown', (e) => {
			if (e.key === 'Tab') {
				e.preventDefault();
				markupText.setRangeText('    ', markupText.selectionStart, markupText.selectionEnd, 'end');
				markupText.dispatchEvent(new Event('input'));
			}
		});
		window.addEventListener('message', (e) => {
			const m = e.data;
			if (!m) { return; }
			if (m.type === 'i18n') { applyI18n(m); return; }
			if (!markupError) { return; }
			if (m.type === 'markupError') { markupError.textContent = m.message; markupError.style.display = 'block'; }
			if (m.type === 'markupOk') { markupError.style.display = 'none'; }
		});
		if (markupText) {
			// An unflushed draft outranks the rendered text: those are the
			// keystrokes the re-render raced past. Restoring re-arms the
			// debounce so the tail still reaches the document.
			if (savedState.markupFocus && typeof savedState.markupDraft === 'string'
				&& savedState.markupDraft !== markupText.value) {
				markupText.value = savedState.markupDraft;
				if (markupTimer) { clearTimeout(markupTimer); }
				markupTimer = setTimeout(flushMarkup, 400);
			}
			if (Array.isArray(savedState.markupScroll)) {
				markupText.scrollLeft = savedState.markupScroll[0] || 0;
				markupText.scrollTop = savedState.markupScroll[1] || 0;
			}
			if (savedState.markupFocus) {
				markupText.focus();
				const at = Math.min(
					typeof savedState.markupCaret === 'number' ? savedState.markupCaret : 0,
					markupText.value.length);
				try { markupText.setSelectionRange(at, at); } catch { /* selection is a nicety */ }
			}
			paintMarkup();
		}
		// Self-check: every control the engine LISTED must be in the DOM
		// with real bounds (hidden pages excepted). One control kept
		// vanishing on one machine while every harness showed it; this names
		// the victim on the face of the canvas instead of leaving the gap
		// silent.
		setTimeout(() => {
			const missing = [];
			const byName = new Map();
			for (const el of document.querySelectorAll('[data-name], [data-surface]')) {
				const n = el.getAttribute('data-name');
				if (n && !byName.has(n)) { byName.set(n, el); }
				const s = el.getAttribute('data-surface');
				if (s && !byName.has(s)) { byName.set(s, el); }
			}
			for (const name of Object.keys(PROPS)) {
				if (!name) { continue; }
				const el = byName.get(name);
				if (!el) { missing.push(name + ' (absent)'); continue; }
				if (el.closest('[hidden]')) { continue; }
				const rect = el.getBoundingClientRect();
				if (rect.width <= 0 || rect.height <= 0) { missing.push(name + ' (zero-sized)'); continue; }
				// A Page matches by its surface and stores an inner offset
				// that says nothing about where it draws; placement talk is
				// for controls only.
				if (!el.hasAttribute('data-name')) { continue; }
				const rows = PROPS[name].rows;
				const expectedLeft = Number(rows.find((r) => r.prop === 'Left')?.value);
				const expectedTop = Number(rows.find((r) => r.prop === 'Top')?.value);
				if (!Number.isFinite(expectedLeft) || !Number.isFinite(expectedTop)) { continue; }
				const surface = el.parentElement.closest('[data-surface]') || el.parentElement;
				const srect = surface.getBoundingClientRect();
				const actualLeft = px2pt(rect.left - srect.left);
				const actualTop = px2pt(rect.top - srect.top);
				if (Math.abs(actualLeft - expectedLeft) > 2 || Math.abs(actualTop - expectedTop) > 2) {
					missing.push(name + ' misplaced (' + expectedLeft + ',' + expectedTop + ')->('
						+ Math.round(actualLeft) + ',' + Math.round(actualTop) + ') pos=' + getComputedStyle(el).position);
					console.error('xlide designer: misplaced control', name, {
						expected: [expectedLeft, expectedTop],
						actual: [actualLeft, actualTop],
						inlineStyle: el.getAttribute('style'),
						computedPosition: getComputedStyle(el).position,
						parent: surface.getAttribute('data-surface'),
					});
				}
			}
			if (missing.length) {
				console.error('xlide designer: controls not rendered:', missing);
				console.error('xlide designer: data-names present:',
					[...document.querySelectorAll('[data-name]')].map((c) => c.getAttribute('data-name')));
				const diag = document.createElement('span');
				diag.className = 'diag';
				diag.textContent = '\u26a0 not rendered: ' + missing.join(', ');
				document.getElementById('toolbar')?.appendChild(diag);
			}
		}, 300);

		const PX_PER_PT = 96 / 72;
		const GRID = 6;
		const SNAP_TOL = 3;
		const FORM_ZOOM = ${formZoom} / 100;
		let ZOOM = FORM_ZOOM;
		const px2pt = (px) => px / (PX_PER_PT * ZOOM);
		const gridOn = () => document.getElementById('snapGrid').checked;
		const neighborsOn = () => document.getElementById('snapNeighbors').checked;

		let selected = document.querySelector('.ctl.selected') || null;
		let armedKind = null;
		const handles = [];

		const geometryOf = (el) => ({
			left: parseFloat(el.style.left), top: parseFloat(el.style.top),
			width: parseFloat(el.style.width), height: parseFloat(el.style.height),
		});
		const setGeometry = (el, g) => {
			el.style.left = g.left + 'pt'; el.style.top = g.top + 'pt';
			if (g.width !== undefined) { el.style.width = g.width + 'pt'; }
			if (g.height !== undefined) { el.style.height = g.height + 'pt'; }
		};

		const clearHandles = () => { handles.splice(0).forEach((h) => h.remove()); };
		const layHandles = () => {
			clearHandles();
			if (!selected) { return; }
			const g = geometryOf(selected);
			const spots = [
				['nw', 0, 0], ['n', 0.5, 0], ['ne', 1, 0], ['e', 1, 0.5],
				['se', 1, 1], ['s', 0.5, 1], ['sw', 0, 1], ['w', 0, 0.5],
			];
			for (const [dir, fx, fy] of spots) {
				const h = document.createElement('div');
				h.className = 'handle';
				h.dataset.dir = dir;
				h.style.left = 'calc(' + (g.left + g.width * fx) + 'pt - 4px)';
				h.style.top = 'calc(' + (g.top + g.height * fy) + 'pt - 4px)';
				h.style.cursor = dir + '-resize';
				selected.parentElement.appendChild(h);
				handles.push(h);
			}
		};
		const select = (el) => {
			clearCoSelected();
			document.querySelectorAll('.ctl.selected').forEach((c) => c.classList.remove('selected'));
			selected = el;
			if (el) { el.classList.add('selected'); }
			layHandles();
			renderProps(el ? el.dataset.name : '');
			syncCommandButtons();
		};

		// DEPTH and TAB ORDER, the two orders a form carries that geometry does
		// not show. Depth is the sibling order in the saved stream - the LAST
		// site draws on top, measured by letting MSForms reorder a control and
		// reading back what it wrote - so Front and Back are document moves.
		// Tab order is the TabIndex run, renumbered as one gesture the way the
		// VBE dialog does, so it is one undo step and one write.
		// A MULTI-SELECTION is the anchor plus the co-selected. Only the
		// anchor carries handles and takes a drag; the rest are there to be
		// aligned or sized against it.
		const coSelected = [];
		const clearCoSelected = () => {
			coSelected.splice(0).forEach((el) => el.classList.remove('co-selected'));
		};
		const toggleCoSelected = (el) => {
			if (!selected) { select(el); return; }
			if (el === selected) { return; }
			const at = coSelected.indexOf(el);
			if (at >= 0) {
				coSelected.splice(at, 1);
				el.classList.remove('co-selected');
			} else {
				coSelected.push(el);
				el.classList.add('co-selected');
			}
			syncCommandButtons();
		};
		const selectionSet = () => (selected ? [selected, ...coSelected] : []);

		// What Ctrl+C put down, kept in webview state so it survives the
		// re-render every gesture causes.
		let clipboard = Array.isArray(savedState.clipboard) ? savedState.clipboard : [];

		const alignPick = document.getElementById('alignPick');
		const sizePick = document.getElementById('sizePick');
		const zFrontBtn = document.getElementById('zFront');
		const zBackBtn = document.getElementById('zBack');
		const tabOrderBtn = document.getElementById('tabOrderBtn');
		const syncCommandButtons = () => {
			const on = !!selected && !!selected.dataset.name;
			if (zFrontBtn) { zFrontBtn.disabled = !on; }
			if (zBackBtn) { zBackBtn.disabled = !on; }
			const many = on && coSelected.length > 0;
			if (alignPick) { alignPick.disabled = !many; }
			if (sizePick) { sizePick.disabled = !many; }
		};
		zFrontBtn?.addEventListener('click', () => {
			if (selected?.dataset.name) { post({ type: 'zOrder', name: selected.dataset.name, toFront: true }); }
		});
		zBackBtn?.addEventListener('click', () => {
			if (selected?.dataset.name) { post({ type: 'zOrder', name: selected.dataset.name, toFront: false }); }
		});

		const surfaceOfSelection = () => {
			if (!selected) { return client; }
			return selected.parentElement.closest('[data-surface]') || client;
		};
		const tabIndexOf = (name) => {
			const row = PROPS[name]?.rows.find((r) => r.prop === 'TabIndex');
			const value = row ? Number(row.value) : NaN;
			return Number.isFinite(value) ? value : -1;
		};
		let tabDialog = null;
		const closeTabOrder = () => { tabDialog?.remove(); tabDialog = null; };
        const openTabOrder = () => {
			closeTabOrder();
			const surface = surfaceOfSelection();
			const container = surface.dataset.surface ?? '';
			// The controls of THIS surface that are in the tab order at all -
			// the same set the engine will renumber, so the two cannot disagree.
			let names = [...surface.querySelectorAll(':scope > .ctl[data-name]')]
				.map((el) => el.dataset.name)
				.filter((name) => tabIndexOf(name) >= 0);
			names.sort((a, b) => tabIndexOf(a) - tabIndexOf(b));
			tabDialog = document.createElement('div');
			tabDialog.className = 'taborder';
			tabDialog.dataset.surface = container || FORM_NAME;
			tabDialog.dataset.empty = names.length === 0 ? '1' : '0';
			const title = document.createElement('h3');
			title.textContent = ui('tabOrderOf', 'Tab order of {surface}', { surface: container || FORM_NAME });
			const list = document.createElement('ol');
			let picked = names.length > 0 ? names[0] : null;
			const paint = () => {
				list.textContent = '';
				names.forEach((name, index) => {
					const item = document.createElement('li');
					if (name === picked) { item.classList.add('picked'); }
					const label = document.createElement('span');
					label.textContent = name;
					const at = document.createElement('span');
					at.className = 'at';
					at.textContent = String(index);
					item.append(label, at);
					item.addEventListener('click', () => { picked = name; paint(); });
					list.appendChild(item);
				});
				const at = picked ? names.indexOf(picked) : -1;
				up.disabled = at <= 0;
				down.disabled = at < 0 || at >= names.length - 1;
			};
			const move = (delta) => {
				const at = names.indexOf(picked);
				const to = at + delta;
				if (at < 0 || to < 0 || to >= names.length) { return; }
				names.splice(to, 0, names.splice(at, 1)[0]);
				paint();
			};
			const up = document.createElement('button');
			up.dataset.action = 'up';
			up.textContent = ui('moveUp', 'Move Up');
			up.addEventListener('click', () => move(-1));
			const down = document.createElement('button');
			down.dataset.action = 'down';
			down.textContent = ui('moveDown', 'Move Down');
			down.addEventListener('click', () => move(1));
			const apply = document.createElement('button');
			apply.dataset.action = 'ok';
			apply.className = 'primary';
			apply.textContent = ui('ok', 'OK');
			apply.disabled = names.length === 0;
			apply.addEventListener('click', () => {
				post({ type: 'tabOrder', container, names });
				closeTabOrder();
			});
			const cancel = document.createElement('button');
			cancel.dataset.action = 'cancel';
			cancel.textContent = ui('cancel', 'Cancel');
			cancel.addEventListener('click', closeTabOrder);
			const row = document.createElement('div');
			row.className = 'row';
			row.append(up, down, cancel, apply);
			tabDialog.append(title, list, row);
			document.body.appendChild(tabDialog);
			if (names.length === 0) {
				title.textContent = ui('tabOrderEmpty', 'Nothing on {surface} carries a tab order', { surface: container || FORM_NAME });
			}
			paint();
		};
		// ALIGN and MAKE SAME SIZE: computed here, where the geometry already
		// lives in points, and sent as ONE batch so six controls move in one
		// write and one undo step. The anchor never moves - it is the ruler.
		const applyBatch = (compute) => {
			const set = selectionSet();
			if (set.length < 2 || !selected) { return; }
			const anchor = geometryOf(selected);
			const items = [];
			for (const el of set) {
				if (el === selected) { continue; }
				const was = geometryOf(el);
				const next = compute(anchor, was);
				if (next.left === was.left && next.top === was.top
					&& next.width === was.width && next.height === was.height) {
					continue;
				}
				setGeometry(el, next);
				items.push({ name: el.dataset.name, ...next });
			}
			layHandles();
			if (items.length > 0) { post({ type: 'geometryBatch', anchor: selected.dataset.name, items }); }
		};
		alignPick?.addEventListener('change', () => {
			const how = alignPick.value;
			alignPick.value = '';
			if (!how) { return; }
			applyBatch((anchor, was) => {
				const next = { ...was };
				if (how === 'left') { next.left = anchor.left; }
				if (how === 'right') { next.left = anchor.left + anchor.width - was.width; }
				if (how === 'centers') { next.left = anchor.left + (anchor.width - was.width) / 2; }
				if (how === 'top') { next.top = anchor.top; }
				if (how === 'bottom') { next.top = anchor.top + anchor.height - was.height; }
				if (how === 'middles') { next.top = anchor.top + (anchor.height - was.height) / 2; }
				next.left = Math.max(0, Math.round(next.left * 100) / 100);
				next.top = Math.max(0, Math.round(next.top * 100) / 100);
				return next;
			});
		});
		sizePick?.addEventListener('change', () => {
			const how = sizePick.value;
			sizePick.value = '';
			if (!how) { return; }
			applyBatch((anchor, was) => ({
				...was,
				width: how === 'height' ? was.width : anchor.width,
				height: how === 'width' ? was.height : anchor.height,
			}));
		});

		tabOrderBtn?.addEventListener('click', openTabOrder);
		document.addEventListener('keydown', (e) => {
			if (e.key === 'Escape' && tabDialog) { closeTabOrder(); }
		});

		if (selected) { layHandles(); }
		syncCommandButtons();
		renderProps(selected ? selected.dataset.name : '');

		// Neighbor snapping: edges and centers of siblings on the same surface.
		const guides = [];
		const clearGuides = () => { guides.splice(0).forEach((g) => g.remove()); };
		const snapLines = (surface, except) => {
			const xs = []; const ys = [];
			surface.querySelectorAll(':scope > .ctl').forEach((c) => {
				if (c === except) { return; }
				const g = geometryOf(c);
				xs.push(g.left, g.left + g.width, g.left + g.width / 2);
				ys.push(g.top, g.top + g.height, g.top + g.height / 2);
			});
			return { xs, ys };
		};
		const snapValue = (value, lines) => {
			for (const line of lines) {
				if (Math.abs(value - line) <= SNAP_TOL) { return line; }
			}
			return null;
		};
		const drawGuide = (surface, axis, pt) => {
			const g = document.createElement('div');
			g.className = 'guide ' + axis;
			if (axis === 'v') { g.style.left = pt + 'pt'; } else { g.style.top = pt + 'pt'; }
			surface.appendChild(g);
			guides.push(g);
		};

		// The FORM itself is selectable: a click on the empty face activates
		// it (the VBE's own gesture), outlining the dialog and laying resize
		// handles on the edges a form can grow by - east, south, southeast.
		// Position is not a form property, so there is no move gesture.
		const dialog = document.querySelector('.dialog');
		const client = document.querySelector('.client');
		const formHandles = [];
		const clearFormHandles = () => { formHandles.splice(0).forEach((h) => h.remove()); };
		const layFormHandles = () => {
			clearFormHandles();
			if (!dialog.classList.contains('form-selected')) { return; }
			for (const dir of ['e', 's', 'se']) {
				const h = document.createElement('div');
				h.className = 'form-handle';
				h.dataset.dir = dir;
				h.style.cursor = dir + '-resize';
				if (dir === 'e') { h.style.right = '-4px'; h.style.top = 'calc(50% - 4px)'; }
				if (dir === 's') { h.style.bottom = '-4px'; h.style.left = 'calc(50% - 4px)'; }
				if (dir === 'se') { h.style.right = '-4px'; h.style.bottom = '-4px'; }
				dialog.appendChild(h);
				formHandles.push(h);
			}
		};
		const selectForm = () => {
			select(null);
			dialog.classList.add('form-selected');
			layFormHandles();
			renderProps('');
		};
		const deselectForm = () => {
			dialog.classList.remove('form-selected');
			clearFormHandles();
		};
		if (dialog.classList.contains('form-selected')) { layFormHandles(); }

		// Zoom scales the DIALOG - handles, guides, and grid dots ride along -
		// and every pointer-to-points conversion divides the factor back out,
		// so the model always sees true points. The select picks presets;
		// Ctrl+wheel glides on an exponential curve between them; the label
		// always tells the truth. The choice survives re-renders.
		const zoomPick = document.getElementById('zoomPick');
		const zoomShow = document.getElementById('zoomShow');
		const paintZoom = () => {
			const ui = parseFloat(zoomPick.value) || 1;
			ZOOM = ui * FORM_ZOOM;
			dialog.style.transform = ZOOM === 1 ? '' : 'scale(' + ZOOM + ')';
			dialog.style.transformOrigin = 'top left';
			if (zoomShow) { zoomShow.textContent = Math.round(ui * 100) + '%'; }
		};
		if (typeof savedState.zoom === 'number' && Number.isFinite(savedState.zoom) && savedState.zoom > 0) {
			if ([...zoomPick.options].some((o) => Number(o.value) === savedState.zoom)) {
				zoomPick.value = String(savedState.zoom);
				paintZoom();
			} else {
				ZOOM = Math.min(4, Math.max(0.25, savedState.zoom * FORM_ZOOM));
				dialog.style.transform = ZOOM === 1 ? '' : 'scale(' + ZOOM + ')';
				dialog.style.transformOrigin = 'top left';
				if (zoomShow) { zoomShow.textContent = Math.round((ZOOM / FORM_ZOOM) * 100) + '%'; }
			}
		} else {
			paintZoom();
		}
		zoomPick.addEventListener('change', () => { paintZoom(); saveToggles(); });

		const setTrailingLabelText = (controlEl, text) => {
			if (controlEl && controlEl.nextSibling && controlEl.nextSibling.nodeType === 3) {
				controlEl.nextSibling.nodeValue = text;
			}
		};
		const setLeadingLabelText = (controlEl, text) => {
			if (controlEl && controlEl.previousSibling && controlEl.previousSibling.nodeType === 3) {
				controlEl.previousSibling.nodeValue = text;
			}
		};
		const applyI18n = (m) => {
			if (m.lang) { document.documentElement.lang = m.lang; }
			if (m.dir) { document.documentElement.dir = m.dir; }
			UI = m.ui || UI;

			const tbLabel = document.getElementById('toolboxLabel') || document.querySelector('#toolbar > span:first-child');
			if (tbLabel) { tbLabel.textContent = ui('addLabel', 'Add:'); }
			setTrailingLabelText(gridBox, ui('grid6pt', 'Grid 6pt'));
			setTrailingLabelText(neighborsBox, ui('snapNeighbors', 'Snap to neighbors'));

			if (zFrontBtn) {
				zFrontBtn.title = ui('frontTitle', 'Bring the selected control to the front');
				zFrontBtn.textContent = ui('front', 'Front');
			}
			if (zBackBtn) {
				zBackBtn.title = ui('backTitle', 'Send the selected control to the back');
				zBackBtn.textContent = ui('back', 'Back');
			}
			if (tabOrderBtn) {
				tabOrderBtn.title = ui('tabOrderTitle', 'Set the tab order of this surface');
				tabOrderBtn.textContent = ui('tabOrder', 'Tab Order');
			}
			if (alignPick) {
				alignPick.title = ui('alignTitle', 'Align the selection to the anchor - the control selected first');
				const alignLabels = {
					'': ['alignPlaceholder', 'Align...'],
					left: ['alignLefts', 'Lefts'],
					centers: ['alignCenters', 'Centers'],
					right: ['alignRights', 'Rights'],
					top: ['alignTops', 'Tops'],
					middles: ['alignMiddles', 'Middles'],
					bottom: ['alignBottoms', 'Bottoms'],
				};
				for (const opt of alignPick.options) {
					const entry = alignLabels[opt.value];
					if (entry) { opt.textContent = ui(entry[0], entry[1]); }
				}
			}
			if (sizePick) {
				sizePick.title = ui('sameSizeTitle', 'Make the selection the same size as the anchor');
				const sizeLabels = {
					'': ['sameSizePlaceholder', 'Same size...'],
					width: ['sameSizeWidth', 'Width'],
					height: ['sameSizeHeight', 'Height'],
					both: ['sameSizeBoth', 'Both'],
				};
				for (const opt of sizePick.options) {
					const entry = sizeLabels[opt.value];
					if (entry) { opt.textContent = ui(entry[0], entry[1]); }
				}
			}
			setLeadingLabelText(zoomPick, ui('zoomLabel', 'Zoom') + ' ');

			if (gripDots) {
				gripDots.title = ui('resizeSplitTitle', 'Drag to resize the split between the designer and the markup');
			}
			paintSplit();
			syncToolbarHeight();

			if (propsBody) {
				const collapseBtn = propsBody.querySelector('.props-collapse');
				if (collapseBtn) {
					collapseBtn.title = propsCollapsed
						? ui('expandPropsTitle', 'Expand the properties pane')
						: ui('collapsePropsTitle', 'Collapse the properties pane');
				}
				propsBody.querySelectorAll('.swatch').forEach((sw) => {
					sw.title = ui('pickColorTitle', 'Pick a color');
				});
				propsBody.querySelectorAll('.fontdrop').forEach((fd) => {
					fd.title = ui('pickFontTitle', 'Pick a font');
				});
				propsBody.querySelectorAll('option[data-default-option="1"]').forEach((opt) => {
					opt.textContent = ui('defaultOption', '(default)');
				});
			}

			if (tabDialog && tabDialog.isConnected) {
				const surfaceName = tabDialog.dataset.surface || FORM_NAME;
				const isEmpty = tabDialog.dataset.empty === '1';
				const h3 = tabDialog.querySelector('h3');
				if (h3) {
					h3.textContent = isEmpty
						? ui('tabOrderEmpty', 'Nothing on {surface} carries a tab order', { surface: surfaceName })
						: ui('tabOrderOf', 'Tab order of {surface}', { surface: surfaceName });
				}
				const upBtn = tabDialog.querySelector('button[data-action="up"]');
				if (upBtn) { upBtn.textContent = ui('moveUp', 'Move Up'); }
				const downBtn = tabDialog.querySelector('button[data-action="down"]');
				if (downBtn) { downBtn.textContent = ui('moveDown', 'Move Down'); }
				const cancelBtn = tabDialog.querySelector('button[data-action="cancel"]');
				if (cancelBtn) { cancelBtn.textContent = ui('cancel', 'Cancel'); }
				const okBtn = tabDialog.querySelector('button[data-action="ok"]');
				if (okBtn) { okBtn.textContent = ui('ok', 'OK'); }
			}
		};
		document.addEventListener('wheel', (e) => {
			if (!e.ctrlKey || e.target.closest('.markup-pane')) { return; }
			e.preventDefault();
			// The wheel glides the TOTAL scale; paintZoom would snap it back
			// to the select's preset, so the transform applies directly and
			// the label and saved state speak in user-zoom units.
			ZOOM = Math.min(4, Math.max(0.25, ZOOM * Math.exp(-e.deltaY * 0.0015)));
			dialog.style.transform = ZOOM === 1 ? '' : 'scale(' + ZOOM + ')';
			dialog.style.transformOrigin = 'top left';
			if (zoomShow) { zoomShow.textContent = Math.round((ZOOM / FORM_ZOOM) * 100) + '%'; }
			mergeState({ zoom: ZOOM / FORM_ZOOM });
		}, { passive: false });

		let formDrag = null;
		let drag = null;
		let marquee = null;
		document.addEventListener('pointerdown', (e) => {
			if (e.target.closest('.props') || e.target.closest('.split-grip') || e.target.closest('.markup-pane')) { return; }
			const formHandle = e.target.closest('.form-handle');
			if (formHandle) {
				// The client's size lives in the STYLESHEET until the first
				// live resize writes an inline value, so the seed measures
				// the box - a NaN seed made every frame a silent no-op.
				const rect = client.getBoundingClientRect();
				formDrag = {
					dir: formHandle.dataset.dir,
					x: e.clientX, y: e.clientY,
					width: px2pt(rect.width),
					height: px2pt(rect.height),
				};
				client.classList.add('gesture-resize');
				client.style.cursor = formHandle.dataset.dir + '-resize';
				e.preventDefault();
				return;
			}
			const handle = e.target.closest('.handle');
			if (handle && selected) {
				drag = { kind: 'resize', dir: handle.dataset.dir, el: selected,
					start: geometryOf(selected), x: e.clientX, y: e.clientY };
				document.body.dataset.dragging = '1';
				e.preventDefault();
				return;
			}
			if (armedKind) {
				const surface = e.target.closest('[data-surface]');
				if (surface) {
					const rect = surface.getBoundingClientRect();
					let left = px2pt(e.clientX - rect.left);
					let top = px2pt(e.clientY - rect.top);
					if (gridOn()) { left = Math.round(left / GRID) * GRID; top = Math.round(top / GRID) * GRID; }
					post({ type: 'add', container: surface.dataset.surface, controlKind: armedKind,
						left: Math.max(0, left), top: Math.max(0, top) });
					disarm();
				}
				return;
			}
			const ctl = e.target.closest('.ctl[data-name]');
			if (ctl) {
				// The innermost control under the pointer wins; a click on a
				// frame's child selects the child, not the frame. Ctrl or Shift
				// EXTENDS instead: the first control picked stays the anchor,
				// because Align and Make Same Size measure against it.
				if (e.ctrlKey || e.metaKey || e.shiftKey) {
					toggleCoSelected(ctl);
					e.preventDefault();
					return;
				}
				// Dragging a control that is ALREADY in the selection carries
				// the whole selection, the way the VBE does - but only while
				// they share a surface, because a group cannot be reparented
				// into one container by a single drop. Anything else is a
				// fresh single pick, which drops the co-selection.
				const set = selectionSet();
				const group = set.length > 1 && set.indexOf(ctl) >= 0
					&& set.every((el) => el.parentElement === ctl.parentElement)
					? set.map((el) => ({ el, start: geometryOf(el) }))
					: null;
				if (!group) { select(ctl); }
				drag = { kind: 'move', el: ctl, start: geometryOf(ctl), x: e.clientX, y: e.clientY, moved: false, group };
				document.body.dataset.dragging = '';
				e.preventDefault();
			} else if (e.target.closest('.client')) {
				// The empty face: a press starts a RUBBER BAND, and a press that
				// never moves falls back to activating the form itself - the
				// gesture the canvas has always had.
				const surface = e.target.closest('[data-surface]') || client;
				const rect = surface.getBoundingClientRect();
				marquee = {
					surface,
					x: e.clientX, y: e.clientY,
					originLeft: e.clientX - rect.left, originTop: e.clientY - rect.top,
					box: null,
				};
				selectForm();
			} else if (!e.target.closest('.toolbar')) {
				select(null);
				deselectForm();
			}
			if (ctl) { deselectForm(); }
			if (drag) {
				client.classList.add(drag.kind === 'move' ? 'gesture-move' : 'gesture-resize');
				if (drag.kind === 'resize') { client.style.cursor = drag.dir + '-resize'; }
			}
		});

		document.addEventListener('pointermove', (e) => {
			if (marquee) {
				// The band lives ON the surface, so its rectangle is already in
				// that surface's coordinates - the same ones the hit test uses.
				if (!marquee.box) {
					if (Math.abs(e.clientX - marquee.x) + Math.abs(e.clientY - marquee.y) < 3) { return; }
					marquee.box = document.createElement('div');
					marquee.box.className = 'marquee';
					marquee.surface.appendChild(marquee.box);
				}
				const rect = marquee.surface.getBoundingClientRect();
				const nowLeft = e.clientX - rect.left;
				const nowTop = e.clientY - rect.top;
				const left = Math.min(marquee.originLeft, nowLeft);
				const top = Math.min(marquee.originTop, nowTop);
				marquee.box.style.left = px2pt(left) + 'pt';
				marquee.box.style.top = px2pt(top) + 'pt';
				marquee.box.style.width = px2pt(Math.abs(nowLeft - marquee.originLeft)) + 'pt';
				marquee.box.style.height = px2pt(Math.abs(nowTop - marquee.originTop)) + 'pt';
				return;
			}
			if (formDrag) {
				let width = formDrag.width;
				let height = formDrag.height;
				if (formDrag.dir.includes('e')) { width = Math.max(60, formDrag.width + px2pt(e.clientX - formDrag.x)); }
				if (formDrag.dir.includes('s')) { height = Math.max(40, formDrag.height + px2pt(e.clientY - formDrag.y)); }
				if (gridOn()) {
					width = Math.round(width / GRID) * GRID;
					height = Math.round(height / GRID) * GRID;
				}
				formDrag.liveWidth = width;
				formDrag.liveHeight = height;
				client.style.width = width + 'pt';
				client.style.height = height + 'pt';
				dialog.style.width = width + 'pt';
				return;
			}
			if (!drag) { return; }
			const dx = px2pt(e.clientX - drag.x);
			const dy = px2pt(e.clientY - drag.y);
			if (Math.abs(dx) + Math.abs(dy) > 0.5) {
				drag.moved = true;
				document.body.dataset.dragging = '1';
				// A control being carried lifts above its siblings and goes
				// transparent to the pointer, so it is never hidden by what it
				// passes over and never answers its own hit test.
				if (drag.kind === 'move') {
					(drag.group ? drag.group.map((m) => m.el) : [drag.el])
						.forEach((el) => el.classList.add('dragging'));
				}
			}
			clearGuides();
			const surface = drag.el.parentElement.closest('[data-surface]') || drag.el.parentElement;
			const lines = neighborsOn() ? snapLines(drag.el.parentElement, drag.el) : { xs: [], ys: [] };
			if (drag.kind === 'move') {
				let left = drag.start.left + dx;
				let top = drag.start.top + dy;
				if (gridOn()) { left = Math.round(left / GRID) * GRID; top = Math.round(top / GRID) * GRID; }
				const g = drag.start;
				for (const [edge, base] of [[left, 0], [left + g.width, 0], [left + g.width / 2, 0]]) {
					const hit = snapValue(edge, lines.xs);
					if (hit !== null) { left += hit - edge; drawGuide(drag.el.parentElement, 'v', hit); break; }
				}
				for (const [edge] of [[top], [top + g.height], [top + g.height / 2]]) {
					const hit = snapValue(edge, lines.ys);
					if (hit !== null) { top += hit - edge; drawGuide(drag.el.parentElement, 'h', hit); break; }
				}
				if (drag.group) {
					// One clamped shift for the group, so the spacing holds.
					const dl = left - drag.start.left;
					const dt = top - drag.start.top;
					const shiftX = Math.max(dl, -Math.min(...drag.group.map((m) => m.start.left)));
					const shiftY = Math.max(dt, -Math.min(...drag.group.map((m) => m.start.top)));
					for (const m of drag.group) {
						setGeometry(m.el, { left: m.start.left + shiftX, top: m.start.top + shiftY });
					}
					layHandles();
					return;
				}
				setGeometry(drag.el, { left: Math.max(0, left), top: Math.max(0, top) });
				// Carrying over a DIFFERENT surface offers reparenting: the
				// prospective home lights up, and the drop lands there. The
				// carried control is pointer-transparent, so the hit test sees
				// through it and a Frame can never offer itself.
				document.querySelectorAll('.drop-target').forEach((s) => s.classList.remove('drop-target'));
				if (drag.moved) {
					const under = document.elementFromPoint(e.clientX, e.clientY);
					const over = under && under.closest('[data-surface]');
					if (over && over !== drag.el.parentElement) { over.classList.add('drop-target'); }
				}
			} else {
				const g = { ...drag.start };
				const dir = drag.dir;
				if (dir.includes('e')) { g.width = Math.max(6, drag.start.width + dx); }
				if (dir.includes('s')) { g.height = Math.max(6, drag.start.height + dy); }
				if (dir.includes('w')) {
					const rightEdge = drag.start.left + drag.start.width;
					g.left = Math.max(0, Math.min(rightEdge - 6, drag.start.left + dx));
					g.width = Math.max(6, rightEdge - g.left);
				}
				if (dir.includes('n')) {
					const bottomEdge = drag.start.top + drag.start.height;
					g.top = Math.max(0, Math.min(bottomEdge - 6, drag.start.top + dy));
					g.height = Math.max(6, bottomEdge - g.top);
				}
				if (gridOn()) {
					if (dir.includes('e')) { g.width = Math.max(6, Math.round((g.left + g.width) / GRID) * GRID - g.left); }
					if (dir.includes('s')) { g.height = Math.max(6, Math.round((g.top + g.height) / GRID) * GRID - g.top); }
					if (dir.includes('w')) {
						const r = g.left + g.width;
						g.left = Math.max(0, Math.min(r - 6, Math.round(g.left / GRID) * GRID));
						g.width = Math.max(6, r - g.left);
					}
					if (dir.includes('n')) {
						const b = g.top + g.height;
						g.top = Math.max(0, Math.min(b - 6, Math.round(g.top / GRID) * GRID));
						g.height = Math.max(6, b - g.top);
					}
				}
				const right = snapValue(g.left + g.width, lines.xs);
				if (right !== null && dir.includes('e')) { g.width = right - g.left; drawGuide(drag.el.parentElement, 'v', right); }
				const bottom = snapValue(g.top + g.height, lines.ys);
				if (bottom !== null && dir.includes('s')) { g.height = bottom - g.top; drawGuide(drag.el.parentElement, 'h', bottom); }
				setGeometry(drag.el, g);
			}
			layHandles();
		});

		document.addEventListener('pointerup', (e) => {
			if (marquee) {
				// Everything the band TOUCHES on that surface, in document order
				// so the anchor is predictable: the first one is the ruler.
				const band = marquee.box?.getBoundingClientRect();
				const surface = marquee.surface;
				marquee.box?.remove();
				marquee = null;
				if (band && band.width > 0 && band.height > 0) {
					const hit = [...surface.querySelectorAll(':scope > .ctl[data-name]')].filter((el) => {
						const r = el.getBoundingClientRect();
						return r.left < band.right && r.right > band.left
							&& r.top < band.bottom && r.bottom > band.top;
					});
					if (hit.length > 0) {
						deselectForm();
						select(hit[0]);
						hit.slice(1).forEach((el) => toggleCoSelected(el));
					}
				}
				return;
			}
			if (formDrag) {
				// Commit the TRACKED size: the inline style is untouched when
				// the pointer never moved, and a no-move click posts nothing.
				const { width, height, liveWidth, liveHeight } = formDrag;
				formDrag = null;
				client.classList.remove('gesture-resize');
				client.style.cursor = '';
				if (liveWidth !== undefined && (liveWidth !== width || liveHeight !== height)) {
					post({ type: 'formResize', width: liveWidth, height: liveHeight });
				}
				return;
			}
			if (!drag) { return; }
			clearGuides();
			// NO local client shadow in this handler: a function-scoped one
			// here put the formDrag branch above into its temporal dead zone,
			// and every form-resize commit threw instead of posting (found by
			// the browser harness, 2026-08-30).
			client.classList.remove('gesture-move', 'gesture-resize');
			client.style.cursor = '';
			document.querySelectorAll('.drop-target').forEach((s) => s.classList.remove('drop-target'));
			if (drag.group) {
				// The group commits as ONE batch: one write, one undo step.
				const items = [];
				for (const m of drag.group) {
					const now = geometryOf(m.el);
					m.el.classList.remove('dragging');
					if (now.left !== m.start.left || now.top !== m.start.top) {
						items.push({ name: m.el.dataset.name, left: now.left, top: now.top });
					}
				}
				if (drag.moved && items.length > 0) {
					post({ type: 'geometryBatch', anchor: selected?.dataset.name, items });
				}
				drag = null;
				delete document.body.dataset.dragging;
				return;
			}
			if (drag.kind === 'move' && drag.moved) {
				// The hit test runs while the dragging class still holds the
				// carried control pointer-transparent - stripping it first made
				// the control catch its own drop, so the walk up found its OLD
				// surface and a cross-container drop silently became a move.
				const under = document.elementFromPoint(e.clientX, e.clientY);
				const surf = under && under.closest('[data-surface]');
				if (surf && surf !== drag.el.parentElement) {
					// The drop crossed containers: map the carried position into
					// the new surface and let the engine move the site there.
					const rect = drag.el.getBoundingClientRect();
					const srect = surf.getBoundingClientRect();
					let left = px2pt(rect.left - srect.left);
					let top = px2pt(rect.top - srect.top);
					if (gridOn()) { left = Math.round(left / GRID) * GRID; top = Math.round(top / GRID) * GRID; }
					drag.el.classList.remove('dragging');
					post({ type: 'reparent', name: drag.el.dataset.name, container: surf.dataset.surface,
						left: Math.max(0, left), top: Math.max(0, top) });
					drag = null;
					delete document.body.dataset.dragging;
					return;
				}
			}
			drag.el.classList.remove('dragging');
			const g = geometryOf(drag.el);
			const name = drag.el.dataset.name;
			const changed = drag.moved || drag.kind === 'resize';
			const different = g.left !== drag.start.left || g.top !== drag.start.top
				|| g.width !== drag.start.width || g.height !== drag.start.height;
			if (changed && different) {
				post({ type: 'geometry', name, left: g.left, top: g.top,
					...(drag.kind === 'resize' ? { width: g.width, height: g.height } : {}) });
			}
			drag = null;
			delete document.body.dataset.dragging;
		});

		// Delete takes the WHOLE selection: one control through the designer op
		// it has always used, several through the markup transform, which is
		// one document edit and so one Ctrl+Z for the lot.
		const removeSelection = () => {
			const names = selectionSet().map((el) => el.dataset.name);
			if (names.length === 0) { return; }
			post(names.length === 1
				? { type: 'remove', name: names[0] }
				: { type: 'removeMany', names });
		};

		document.addEventListener('keydown', (e) => {
			if (e.target.closest('.props') || e.target.closest('.markup-pane')) { return; }
			if (!selected) { return; }
			const name = selected.dataset.name;
			const step = e.shiftKey ? GRID : 1;
			const g = geometryOf(selected);
			// A nudge carries the WHOLE selection, and the shift is clamped
			// once for the group so the controls keep their spacing when one
			// of them reaches the edge.
			const move = (dl, dt) => {
				const set = selectionSet();
				const starts = set.map((el) => ({ el, g: geometryOf(el) }));
				const shiftX = Math.max(dl, -Math.min(...starts.map((s) => s.g.left)));
				const shiftY = Math.max(dt, -Math.min(...starts.map((s) => s.g.top)));
				for (const s of starts) {
					setGeometry(s.el, { left: s.g.left + shiftX, top: s.g.top + shiftY });
				}
				layHandles();
				if (set.length > 1) {
					post({ type: 'geometryBatch', anchor: name, items: starts.map((s) => {
						const now = geometryOf(s.el);
						return { name: s.el.dataset.name, left: now.left, top: now.top };
					}) });
				} else {
					const now = geometryOf(selected);
					post({ type: 'geometry', name, left: now.left, top: now.top });
				}
			};
			if (e.key === 'ArrowLeft') { move(-step, 0); e.preventDefault(); }
			else if (e.key === 'ArrowRight') { move(step, 0); e.preventDefault(); }
			else if (e.key === 'ArrowUp') { move(0, -step); e.preventDefault(); }
			else if (e.key === 'ArrowDown') { move(0, step); e.preventDefault(); }
			else if (e.key === 'Delete') { removeSelection(); e.preventDefault(); }
		});

		const disarm = () => {
			armedKind = null;
			document.body.classList.remove('placing');
			document.querySelectorAll('.tool.armed').forEach((t) => t.classList.remove('armed'));
		};

		// The toolbox works both ways: press-and-DRAG carries a ghost of the
		// control onto a surface and drops it there; a plain CLICK arms the
		// kind for click-to-place. The default size the ghost shows is the
		// size the drop creates.
		const DEFAULT_SIZES = {
			Label: [72, 12], CommandButton: [72, 24], ToggleButton: [72, 24],
			CheckBox: [90, 15], OptionButton: [90, 15], ComboBox: [96, 18],
			TextBox: [96, 18], ListBox: [96, 60], Frame: [120, 90],
			Image: [72, 54], SpinButton: [13, 36], ScrollBar: [13, 90], TabStrip: [150, 90],
		};
		let toolDrag = null;
		const dropPoint = (surface, clientX, clientY) => {
			const rect = surface.getBoundingClientRect();
			let left = px2pt(clientX - rect.left);
			let top = px2pt(clientY - rect.top);
			if (gridOn()) { left = Math.round(left / GRID) * GRID; top = Math.round(top / GRID) * GRID; }
			return { left: Math.max(0, left), top: Math.max(0, top) };
		};
		document.querySelectorAll('.tool').forEach((tool) => {
			tool.addEventListener('pointerdown', (e) => {
				toolDrag = { kind: tool.dataset.kind, x: e.clientX, y: e.clientY, ghost: null, tool };
				e.preventDefault();
			});
		});
		document.addEventListener('pointermove', (e) => {
			if (!toolDrag) { return; }
			if (!toolDrag.ghost) {
				if (Math.abs(e.clientX - toolDrag.x) + Math.abs(e.clientY - toolDrag.y) < 4) { return; }
				toolDrag.ghost = document.createElement('div');
				toolDrag.ghost.className = 'ghost';
				const [w, h] = DEFAULT_SIZES[toolDrag.kind] ?? [72, 24];
				toolDrag.ghost.style.width = w + 'pt';
				toolDrag.ghost.style.height = h + 'pt';
				document.body.classList.add('placing');
			}
			// The ghost lives on the surface under the pointer, at the snapped
			// point the drop would use - so what you see is what you get.
			toolDrag.ghost.remove();
			const under = document.elementFromPoint(e.clientX, e.clientY);
			const surface = under && under.closest('[data-surface]');
			if (!surface) { return; }
			const p = dropPoint(surface, e.clientX, e.clientY);
			toolDrag.ghost.style.left = p.left + 'pt';
			toolDrag.ghost.style.top = p.top + 'pt';
			surface.appendChild(toolDrag.ghost);
		});
		document.addEventListener('pointerup', (e) => {
			if (!toolDrag) { return; }
			const wasDragging = !!toolDrag.ghost;
			const kind = toolDrag.kind;
			const tool = toolDrag.tool;
			if (toolDrag.ghost) { toolDrag.ghost.remove(); }
			toolDrag = null;
			document.body.classList.remove('placing');
			if (wasDragging) {
				const under = document.elementFromPoint(e.clientX, e.clientY);
				const surface = under && under.closest('[data-surface]');
				if (surface) {
					const p = dropPoint(surface, e.clientX, e.clientY);
					post({ type: 'add', container: surface.dataset.surface, controlKind: kind,
						left: p.left, top: p.top });
				}
				return;
			}
			// No movement: a plain click, which toggles click-to-place.
			if (armedKind === kind) { disarm(); return; }
			disarm();
			armedKind = kind;
			tool.classList.add('armed');
			document.body.classList.add('placing');
		});
		const cancelActiveDrags = () => {
			if (sashDrag) {
				sashDrag = false;
				mergeState({ propsWidth });
			}
			if (marquee) {
				marquee.box?.remove();
				marquee = null;
			}
			if (formDrag) {
				if (formDrag.liveWidth !== undefined) {
					client.style.width = formDrag.width + 'pt';
					client.style.height = formDrag.height + 'pt';
				}
				formDrag = null;
				client.classList.remove('gesture-resize');
				client.style.cursor = '';
			}
			if (drag) {
				clearGuides();
				client.classList.remove('gesture-move', 'gesture-resize');
				client.style.cursor = '';
				document.querySelectorAll('.drop-target').forEach((s) => s.classList.remove('drop-target'));
				if (drag.group) {
					for (const m of drag.group) {
						m.el.classList.remove('dragging');
						setGeometry(m.el, m.start);
					}
				} else {
					drag.el.classList.remove('dragging');
					setGeometry(drag.el, drag.start);
				}
				drag = null;
				delete document.body.dataset.dragging;
				layHandles();
			}
			if (toolDrag) {
				toolDrag.ghost?.remove();
				toolDrag = null;
				if (!armedKind) { document.body.classList.remove('placing'); }
			}
		};
		document.addEventListener('pointercancel', cancelActiveDrags);
		window.addEventListener('blur', cancelActiveDrags);

		document.addEventListener('keyup', (e) => {
			if (e.target.closest('.props') || e.target.closest('.markup-pane')) { return; }
			if (e.key === 'Escape') { disarm(); select(null); deselectForm(); }
		});
		// Ctrl+Z/Y, Ctrl+S posted from INSIDE the page: key forwarding from
		// webviews to workbench keybindings has not proven reliable for
		// these, so the page speaks and the host acts on the DOCUMENT - undo
		// is text undo now, save is the only project write. Inside a field
		// only Ctrl+S is taken (flushing a pending markup edit first); the
		// field keeps its own native undo.
		//
		// F5 is NOT posted here: the custom editor is the active editor, so
		// the workbench keybinding (activeCustomEditorId) reaches the command
		// on its own. Posting as well ran it TWICE and stacked two consent
		// dialogs on one keypress.
		document.addEventListener('keydown', (e) => {
			if (!(e.ctrlKey || e.metaKey)) { return; }
			const key = e.key.toLowerCase();
			const inField = e.target.closest('input, textarea, select');
			// COPY and PASTE hold NAMES, not bytes: the paste asks the engine to
			// duplicate what is still in the form, so a copy whose source was
			// deleted fails loudly instead of pasting a stale ghost. In a field
			// the browser's own copy and paste win, untouched.
			if (!inField && (key === 'c' || key === 'x') && selectionSet().length > 0) {
				clipboard = selectionSet().map((el) => el.dataset.name);
				mergeState({ clipboard });
				if (key === 'x') { removeSelection(); }
				e.preventDefault();
				return;
			}
			if (!inField && key === 'v' && clipboard.length > 0) {
				post({ type: 'paste', names: clipboard });
				e.preventDefault();
				return;
			}
			if (key === 's') {
				e.preventDefault();
				if (inField && e.target === markupText && markupTimer) {
					flushMarkup();
				} else if (inField && e.target !== markupText && e.target instanceof HTMLInputElement) {
					e.target.blur();
				}
				post({ type: 'docSave' });
				return;
			}
			if (inField) { return; }
			if (key === 'z' && !e.shiftKey) { e.preventDefault(); post({ type: 'docUndo' }); }
			else if (key === 'y' || (key === 'z' && e.shiftKey)) { e.preventDefault(); post({ type: 'docRedo' }); }
		});
	})();
	</script>` : ''}
</body>
</html>`;
}
