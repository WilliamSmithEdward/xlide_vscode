// Shared constants, OLE color codecs, attribute escaping, and ArrayStrings
// codecs for XLIDE form markup (`src/vba/oforms/markup.ts`).

import { OformsReader, OformsWriter } from './bytes';
import { recordHas, type ParsedRecord } from './records';

// ------------------------------------------------------------------ colors

/** System palette names for OLE_COLOR 0x80xxxxxx values, by index. */
const SYSTEM_COLOR_NAMES: readonly string[] = [
	'ScrollBars', 'Desktop', 'ActiveTitleBar', 'InactiveTitleBar', 'MenuBar',
	'WindowBackground', 'WindowFrame', 'MenuText', 'WindowText', 'TitleBarText',
	'ActiveBorder', 'InactiveBorder', 'ApplicationWorkspace', 'Highlight',
	'HighlightText', 'ButtonFace', 'ButtonShadow', 'GrayText', 'ButtonText',
	'InactiveTitleBarText', 'ButtonHighlight', 'ButtonDarkShadow', 'ButtonLight',
	'InfoText', 'InfoBackground', 'HotTracking', 'GradientActiveTitleBar',
	'GradientInactiveTitleBar', 'MenuHighlight', 'MenuBackground',
];

const SYSTEM_COLOR_INDEX: ReadonlyMap<string, number> = new Map(
	SYSTEM_COLOR_NAMES.map((name, index) => [name.toLowerCase(), index]),
);

/** OLE_COLOR -> markup spelling. Raw layout is 0xTTBBGGRR little-endian. */
export function formatOleColor(value: number): string {
	const type = (value >>> 24) & 0xff;
	if (type === 0x80) {
		const name = SYSTEM_COLOR_NAMES[value & 0xffffff];
		if (name) { return name; }
	}
	const r = value & 0xff;
	const g = (value >>> 8) & 0xff;
	const b = (value >>> 16) & 0xff;
	const hex = (n: number): string => n.toString(16).padStart(2, '0');
	return `#${hex(r)}${hex(g)}${hex(b)}`;
}

/** Markup spelling -> OLE_COLOR, accepting #hex, system names, and &H...&. */
export function parseOleColor(text: string): number | undefined {
	const t = text.trim();
	const sys = SYSTEM_COLOR_INDEX.get(t.toLowerCase());
	if (sys !== undefined) { return (0x80000000 | sys) >>> 0; }
	const hex = /^#([0-9a-f]{6})$/i.exec(t);
	if (hex) {
		const rgb = parseInt(hex[1], 16);
		const r = (rgb >>> 16) & 0xff;
		const g = (rgb >>> 8) & 0xff;
		const b = rgb & 0xff;
		return (r | (g << 8) | (b << 16)) >>> 0;
	}
	const vb = /^&h([0-9a-f]{1,8})&?$/i.exec(t);
	if (vb) { return parseInt(vb[1], 16) >>> 0; }
	return undefined;
}

// ------------------------------------------------------------------ numbers

export function escapeAttr(text: string): string {
	return text
		.replace(/&/g, '&amp;')
		.replace(/"/g, '&quot;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;');
}

export function unescapeAttr(text: string): string {
	return text
		.replace(/&quot;/g, '"')
		.replace(/&lt;/g, '<')
		.replace(/&gt;/g, '>')
		.replace(/&amp;/g, '&');
}

// -------------------------------------------------------------- tab captions

/** Decodes a TabStrip Items array (ArrayStrings) into its captions. */
export function decodeArrayStrings(raw: Buffer): string[] {
	const r = new OformsReader(raw);
	const out: string[] = [];
	while (r.pos < raw.length) {
		const start = r.pos;
		const cc = r.u32();
		const cch = cc & 0x7fffffff;
		const compressed = (cc & 0x80000000) !== 0;
		const bytes = r.bytes(compressed ? cch : cch * 2);
		out.push(bytes.toString(compressed ? 'latin1' : 'utf16le'));
		const over = (r.pos - start) % 4;
		if (over !== 0) { r.bytes(4 - over); }
	}
	return out;
}

/** Encodes captions back to an ArrayString run (compressed when they fit). */
export function encodeArrayStrings(captions: readonly string[]): Buffer {
	const w = new OformsWriter();
	for (const caption of captions) {
		const start = w.position;
		const compressed = [...caption].every((c) => c.charCodeAt(0) <= 0xff);
		w.u32((caption.length & 0x7fffffff) | (compressed ? 0x80000000 : 0));
		w.bytes(Buffer.from(caption, compressed ? 'latin1' : 'utf16le'));
		const over = (w.position - start) % 4;
		if (over !== 0) { w.bytes(Buffer.alloc(4 - over)); }
	}
	return w.toBuffer();
}

/** The TabStrip's per-tab arrays and their DataBlock size fields, by name. */
export const TAB_PARALLEL_ARRAYS: ReadonlyArray<readonly [string, string]> = [
	['Items', 'ItemsSize'],
	['TipStrings', 'TipStringsSize'],
	['TabNames', 'NamesSize'],
	['Tags', 'TagsSize'],
	['Accelerators', 'AcceleratorsSize'],
];

// ------------------------------------------------------------------ schema

/** Numeric record fields printed per kind, in this order, when stored. */
export const PRINTED_FIELDS: Readonly<Record<string, readonly string[]>> = {
	TextBox: ['MaxLength', 'BorderStyle', 'SpecialEffect', 'ScrollBars', 'MousePointer'],
	ComboBox: ['BorderStyle', 'SpecialEffect', 'ListRows', 'ColumnCount', 'ListStyle', 'MousePointer'],
	ListBox: ['BorderStyle', 'SpecialEffect', 'MultiSelect', 'ColumnCount', 'ListStyle', 'MousePointer'],
	CheckBox: ['SpecialEffect', 'MousePointer'],
	OptionButton: ['SpecialEffect', 'MousePointer'],
	ToggleButton: ['MousePointer'],
	Label: ['BorderStyle', 'SpecialEffect', 'MousePointer'],
	CommandButton: ['MousePointer'],
	Image: ['BorderStyle', 'SpecialEffect', 'PictureSizeMode', 'PictureAlignment', 'MousePointer'],
	SpinButton: ['Min', 'Max', 'Position', 'SmallChange', 'Orientation', 'Delay', 'MousePointer'],
	ScrollBar: ['Min', 'Max', 'Position', 'SmallChange', 'LargeChange', 'Orientation', 'ProportionalThumb', 'Delay', 'MousePointer'],
	TabStrip: ['TabOrientation', 'TabStyle', 'MousePointer'],
	MultiPage: [],
	Frame: [],
	Page: [],
};

// Alignment ([MS-OFORMS] VariousPropertiesBitfield bit 13) says which side a
// CheckBox or OptionButton caption sits on: the bit set puts the caption to
// the LEFT, which VBA spells Alignment 0; clear is the default 1, right.
export const ALIGNMENT_BIT = 0x2000;
export const ALIGNMENT_KINDS: ReadonlySet<string> = new Set(['CheckBox', 'OptionButton']);

export const COLOR_FIELDS = new Set(['BackColor', 'ForeColor', 'BorderColor']);

// VariousPropertyBits file-format defaults, per kind ([MS-OFORMS] 2.5.96) -
// what an ABSENT field means, so flag edits compose without touching any
// other property. TextBox and ComboBox carry Editable (bit 14) on top of the
// table's MorphData default: the spec makes it MUST-be-1 for a TextBox, and
// live Excel stores 0x2C80481B.
export const VPB_DEFAULTS: Readonly<Record<string, number>> = {
	TextBox: 0x2C80481B, ComboBox: 0x2C80481B, ListBox: 0x2C80081B, CheckBox: 0x2C80081B,
	OptionButton: 0x2C80081B, ToggleButton: 0x2C80081B, Label: 0x0080001B,
	CommandButton: 0x1B, Image: 0x1B, TabStrip: 0x1B, ScrollBar: 0x1B, SpinButton: 0x1B,
};

// The named booleans the dialect speaks from that bitfield, with the kinds
// each applies to ([MS-OFORMS] 2.5.96.1). A flag prints only when it differs
// from the kind's default bit, so quiet forms stay quiet.
export const VPB_FLAGS: ReadonlyArray<readonly [string, number, readonly string[]]> = [
	['Enabled', 0x2, ['CheckBox', 'ComboBox', 'CommandButton', 'Image', 'Label', 'ListBox', 'OptionButton', 'ScrollBar', 'SpinButton', 'TabStrip', 'TextBox', 'ToggleButton']],
	['Locked', 0x4, ['CheckBox', 'ComboBox', 'CommandButton', 'ListBox', 'OptionButton', 'TextBox', 'ToggleButton']],
	['WordWrap', 0x800000, ['CheckBox', 'ComboBox', 'CommandButton', 'Label', 'ListBox', 'OptionButton', 'TextBox', 'ToggleButton']],
	['AutoSize', 0x10000000, ['CheckBox', 'ComboBox', 'CommandButton', 'Label', 'OptionButton', 'TextBox', 'ToggleButton']],
	['MultiLine', 0x80000000, ['TextBox']],
];

// PARAFORMAT_Alignment ([MS-OFORMS] 2.5.60.1). VBA's TextAlign enum numbers
// the same three positions DIFFERENTLY (center and right swap), so the
// dialect speaks words and never a bare number.
export const TEXT_ALIGN_WORDS: Readonly<Record<number, string>> = { 1: 'Left', 2: 'Right', 3: 'Center' };
export const TEXT_ALIGN_VALUES: Readonly<Record<string, number>> = { left: 1, right: 2, center: 3 };

// The kinds whose VBA surface exposes TextAlign. A CommandButton STORES a
// ParagraphAlign (Excel writes 3, centered) but has no TextAlign property,
// so the dialect stays silent about it there.
export const TEXT_ALIGN_KINDS: ReadonlySet<string> = new Set([
	'Label', 'TextBox', 'ComboBox', 'ListBox', 'CheckBox', 'OptionButton', 'ToggleButton',
]);

/** The stored-or-default VariousPropertyBits a control answers with. */
export function effectiveVariousPropertyBits(record: ParsedRecord, kind: string): number | undefined {
	const fallback = VPB_DEFAULTS[kind];
	if (fallback === undefined) { return undefined; }
	return recordHas(record, 'VariousPropertyBits')
		? (record.values.get('VariousPropertyBits') ?? fallback) >>> 0
		: fallback;
}

// Site BitFlags ([MS-OFORMS] 2.5.4): default 0x33 is fTabStop + fVisible +
// fStreamed + fAutoSize. TabStop is not a Label or Image property, Default
// and Cancel belong to CommandButton, and a Page's Visible bit is the
// CURRENT-page marker - never a property to spell.
export const SITE_BITFLAGS_DEFAULT = 0x33;
export const SITE_FLAGS: ReadonlyArray<readonly [string, number]> = [
	['TabStop', 0x1],
	['Visible', 0x2],
	['Default', 0x4],
	['Cancel', 0x8],
];

export function siteFlagApplies(attr: string, kind: string | undefined): boolean {
	if (kind === undefined || kind === 'Form' || kind === 'Page') { return false; }
	if (attr === 'TabStop') { return kind !== 'Label' && kind !== 'Image'; }
	if (attr === 'Default' || attr === 'Cancel') { return kind === 'CommandButton'; }
	return true;
}

/** The VBFrame-persisted form properties the dialect spells on <Form>. */
export interface VbFrameMarkupProps {
	showModal?: string;
	startUpPosition?: string;
	whatsThisButton?: string;
}

/** The form record's own extra numerics the dialect prints and applies. */
export const FORM_EXTRA_FIELDS = ['BorderStyle', 'ScrollBars', 'Cycle', 'Zoom', 'MousePointer'] as const;

/**
 * What VBA accepts as a control name: a LETTER first (any script - Japanese
 * control names are legal VBA), then letters, digits, and underscores, at
 * most 255 characters. Enforced when a control is CREATED (an addition or a
 * rename); a control an existing project already carries is matched as-is.
 * A name outside this can never have an event handler, so accepting one
 * authors a form the user cannot wire up.
 */
export const LEGAL_CONTROL_NAME = /^\p{L}[\p{L}\p{Nd}_]{0,254}$/u;

export const KIND_TO_CACHE_INDEX: Readonly<Record<string, number>> = {
	Image: 12, Frame: 14, SpinButton: 16, CommandButton: 17, TabStrip: 18,
	Label: 21, TextBox: 23, ListBox: 24, ComboBox: 25, CheckBox: 26,
	OptionButton: 27, ToggleButton: 28, ScrollBar: 47, MultiPage: 57,
};

/** Kinds whose TripleState the file keeps in the MultiSelect field. */
export const TRIPLE_STATE_KINDS: ReadonlySet<string> = new Set(['CheckBox', 'OptionButton', 'ToggleButton']);
/** CommandButton PropMask bit 9: set, with no data, when TakeFocusOnClick is False. */
export const TAKE_FOCUS_OFF_BIT = 1 << 9;
