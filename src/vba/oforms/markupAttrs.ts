// Attribute application, designer couplings, tab-entry maintenance, and fresh
// control/container record constructors for XLIDE form markup.

import { pointsToHimetric } from './bytes';
import {
	recordHas,
	setRecordString,
	setRecordValue,
	RECORD_SPECS_BY_CACHE_INDEX,
	TEXT_PROPS_SPEC as TEXT_PROPS_REF,
	type ParsedRecord,
} from './records';
import {
	composeStdFont,
	parseStdFont,
	siteName,
	type SiteModel,
} from './formStream';
import type { FormPackage } from './formPackage';
import { PAGE_COMPOBJ, FRAME_COMPOBJ } from './newForm';
import {
	ALIGNMENT_BIT,
	ALIGNMENT_KINDS,
	KIND_TO_CACHE_INDEX,
	PRINTED_FIELDS,
	SITE_BITFLAGS_DEFAULT,
	SITE_FLAGS,
	TAB_PARALLEL_ARRAYS,
	TAKE_FOCUS_OFF_BIT,
	TEXT_ALIGN_KINDS,
	TEXT_ALIGN_VALUES,
	TRIPLE_STATE_KINDS,
	VPB_DEFAULTS,
	VPB_FLAGS,
	decodeArrayStrings,
	effectiveVariousPropertyBits,
	encodeArrayStrings,
	parseOleColor,
	siteFlagApplies,
} from './markupSchema';
import { FormMarkupError, type MarkupElement } from './markupParse';

export interface ApplyOutcome {
	/** Human-readable operations, in the order they landed. */
	applied: string[];
}

/**
 * Applies one element's site-level attrs. With `total`, the element speaks
 * for its WHOLE printed vocabulary: an absent value-gated attr (a flag, a
 * source, a tip, a help id) means its DEFAULT, so a document produced by the
 * printer round-trips edits that returned to a default. Without it (the
 * pane's single-property writes), an unspoken attr is never touched.
 */
export function applySiteAttrs(
	site: SiteModel,
	element: MarkupElement,
	outcome: ApplyOutcome,
	total = false,
): void {
	const left = element.attrs.get('Left');
	const top = element.attrs.get('Top');
	if (left !== undefined || top !== undefined) {
		const current = site.position ?? { left: 0, top: 0 };
		const next = {
			left: left !== undefined ? pointsToHimetric(Number(left)) : current.left,
			top: top !== undefined ? pointsToHimetric(Number(top)) : current.top,
		};
		if (next.left !== current.left || next.top !== current.top) {
			site.position = next;
			site.mask = (site.mask | (1 << 8)) >>> 0;
			outcome.applied.push(`position of ${siteName(site)}`);
		}
	}
	const tab = element.attrs.get('TabIndex');
	if (tab !== undefined && Number(tab) !== site.values.get('TabIndex')) {
		site.values.set('TabIndex', Number(tab));
		site.mask = (site.mask | (1 << 6)) >>> 0;
		outcome.applied.push(`TabIndex of ${siteName(site)}`);
	}
	const applyString = (attr: string, lenField: string, name: string, bit: number): void => {
		const text = element.attrs.get(attr) ?? (total ? '' : undefined);
		if (text === undefined) { return; }
		const current = site.strings.get(name)?.text ?? '';
		if (text === current) { return; }
		const compressed = [...text].every((c) => c.charCodeAt(0) <= 0xff);
		site.strings.set(name, { text, compressed, raw: Buffer.alloc(0), edited: true });
		site.values.set(lenField, 0); // refreshed at serialize
		site.mask = (site.mask | (1 << bit)) >>> 0;
		outcome.applied.push(`${attr} of ${siteName(site)}`);
	};
	applyString('ControlTipText', 'ControlTipTextData', 'ControlTipText', 11);
	applyString('Tag', 'TagData', 'Tag', 1);
	applyString('ControlSource', 'ControlSourceData', 'ControlSource', 13);
	applyString('RowSource', 'RowSourceData', 'RowSource', 14);
	const help = element.attrs.get('HelpContextID') ?? (total ? '0' : undefined);
	if (help !== undefined) {
		const v = Number(help);
		if (!Number.isFinite(v)) {
			throw new FormMarkupError(element.line, `HelpContextID="${help}" is not a number`);
		}
		const current = site.values.get('HelpContextID') ?? 0;
		if (v !== current) {
			site.values.set('HelpContextID', v);
			site.mask = (site.mask | (1 << 3)) >>> 0;
			outcome.applied.push(`HelpContextID of ${siteName(site)}`);
		}
	}
	for (const [attr, bit] of SITE_FLAGS) {
		const explicit = element.attrs.get(attr);
		const filled = explicit === undefined && total && siteFlagApplies(attr, element.tag);
		const text = explicit
			?? (filled ? (((SITE_BITFLAGS_DEFAULT & bit) >>> 0) !== 0 ? 'True' : 'False') : undefined);
		if (text === undefined) { continue; }
		if (!siteFlagApplies(attr, element.tag)) {
			throw new FormMarkupError(element.line, `a ${element.tag} has no ${attr}`);
		}
		if (!/^(true|false)$/i.test(text)) {
			throw new FormMarkupError(element.line, `${attr}="${text}" is not True or False`);
		}
		const stored = site.values.get('BitFlags');
		const base = (stored ?? SITE_BITFLAGS_DEFAULT) >>> 0;
		const next = (/^true$/i.test(text) ? (base | bit) : (base & ~bit)) >>> 0;
		// A default filled in for an unspoken attr must not materialize the
		// field; only an EXPLICIT spelling does that.
		if (next !== base || (stored === undefined && explicit !== undefined)) {
			site.values.set('BitFlags', next);
			site.mask = (site.mask | (1 << 4)) >>> 0;
			outcome.applied.push(`${attr} of ${siteName(site)}`);
		}
	}
}

export function applyRecordAttrs(
	record: ParsedRecord,
	element: MarkupElement,
	kind: string,
	outcome: ApplyOutcome,
	name: string,
	total = false,
): void {
	const width = element.attrs.get('Width');
	const height = element.attrs.get('Height');
	if (width !== undefined || height !== undefined) {
		const size = record.sizes.get('Size') ?? { width: 0, height: 0 };
		const next = {
			width: width !== undefined ? pointsToHimetric(Number(width)) : size.width,
			height: height !== undefined ? pointsToHimetric(Number(height)) : size.height,
		};
		if (next.width !== size.width || next.height !== size.height) {
			record.sizes.set('Size', next);
			outcome.applied.push(`size of ${name}`);
		}
	}
	for (const [attr, field] of [['Caption', 'Caption'], ['Value', 'Value'], ['GroupName', 'GroupName']] as const) {
		const explicit = element.attrs.get(attr);
		const canCarry = record.spec.extra.some((f) => f.name === field && f.kind === 'str');
		// TOTAL semantics: the printer stays quiet on an empty string, so an
		// absent attr in a whole-document apply means empty - a cleared
		// caption must not resurrect on save.
		const text = explicit ?? (total && canCarry ? '' : undefined);
		if (text === undefined) { continue; }
		if (!canCarry) {
			throw new FormMarkupError(element.line, `a ${kind} has no ${attr}`);
		}
		if ((record.strings.get(field)?.text ?? '') === text) { continue; }
		setRecordString(record, field, text);
		outcome.applied.push(`${attr} of ${name}`);
	}
	for (const field of ['BackColor', 'ForeColor', 'BorderColor']) {
		const text = element.attrs.get(field);
		if (text === undefined) { continue; }
		const value = parseOleColor(text);
		if (value === undefined) {
			throw new FormMarkupError(element.line, `${field}="${text}" is not a color this dialect knows`);
		}
		if (!record.spec.data.some((f) => f.name === field)) {
			throw new FormMarkupError(element.line, `a ${kind} has no ${field}`);
		}
		if (record.values.get(field) !== value || !recordHas(record, field)) {
			setRecordValue(record, field, value);
			outcome.applied.push(`${field} of ${name}`);
		}
	}
	for (const field of PRINTED_FIELDS[kind] ?? []) {
		const text = element.attrs.get(field);
		if (text === undefined) { continue; }
		const value = Number(text);
		if (!Number.isFinite(value)) {
			throw new FormMarkupError(element.line, `${field}="${text}" is not a number`);
		}
		if (record.values.get(field) !== value || !recordHas(record, field)) {
			setRecordValue(record, field, value);
			outcome.applied.push(`${field} of ${name}`);
		}
	}
	const canAlignText = TEXT_ALIGN_KINDS.has(kind) && record.textProps
		&& record.textProps.spec.data.some((f) => f.name === 'ParagraphAlign');
	const textAlign = element.attrs.get('TextAlign') ?? (total && canAlignText ? 'Left' : undefined);
	if (textAlign !== undefined) {
		const tp = record.textProps;
		if (!canAlignText || !tp) {
			throw new FormMarkupError(element.line, `a ${kind} has no TextAlign`);
		}
		const value = TEXT_ALIGN_VALUES[textAlign.toLowerCase()];
		if (value === undefined) {
			throw new FormMarkupError(element.line, `TextAlign="${textAlign}" is not Left, Center, or Right`);
		}
		const current = recordHas(tp, 'ParagraphAlign') ? tp.values.get('ParagraphAlign') : 1;
		if (current !== value || (!recordHas(tp, 'ParagraphAlign') && element.attrs.has('TextAlign'))) {
			setRecordValue(tp, 'ParagraphAlign', value);
			outcome.applied.push(`TextAlign of ${name}`);
		}
	}
	const style = element.attrs.get('Style') ?? (total && kind === 'ComboBox' ? '0' : undefined);
	if (style !== undefined) {
		if (kind !== 'ComboBox') {
			throw new FormMarkupError(element.line, `a ${kind} has no Style`);
		}
		// VBA Style 0 (fmStyleDropDownCombo) is DisplayStyle 3; Style 2
		// (fmStyleDropDownList) is DisplayStyle 7. There is no Style 1.
		const display = style === '0' ? 3 : style === '2' ? 7 : undefined;
		if (display === undefined) {
			throw new FormMarkupError(element.line, `Style="${style}" is not 0 or 2`);
		}
		if (record.values.get('DisplayStyle') !== display) {
			setRecordValue(record, 'DisplayStyle', display);
			outcome.applied.push(`Style of ${name}`);
		}
	}
	const alignment = element.attrs.get('Alignment') ?? (total && ALIGNMENT_KINDS.has(kind) ? '1' : undefined);
	if (alignment !== undefined) {
		if (!ALIGNMENT_KINDS.has(kind)) {
			throw new FormMarkupError(element.line, `a ${kind} has no Alignment`);
		}
		if (!/^[01]$/.test(alignment)) {
			throw new FormMarkupError(element.line, `Alignment="${alignment}" is not 0 or 1`);
		}
		const base = effectiveVariousPropertyBits(record, kind) ?? 0x1B;
		const next = (alignment === '0' ? (base | ALIGNMENT_BIT) : (base & ~ALIGNMENT_BIT)) >>> 0;
		if (next !== base || (!recordHas(record, 'VariousPropertyBits') && element.attrs.has('Alignment'))) {
			setRecordValue(record, 'VariousPropertyBits', next);
			outcome.applied.push(`Alignment of ${name}`);
		}
	}
	for (const [attr, bit, kinds] of VPB_FLAGS) {
		const explicit = element.attrs.get(attr);
		const canFlag = kinds.includes(kind) && record.spec.data.some((f) => f.name === 'VariousPropertyBits');
		const fallback = VPB_DEFAULTS[kind];
		const text = explicit
			?? (total && canFlag && fallback !== undefined
				? (((fallback & bit) >>> 0) !== 0 ? 'True' : 'False')
				: undefined);
		if (text === undefined) { continue; }
		if (!canFlag) {
			throw new FormMarkupError(element.line, `a ${kind} has no ${attr}`);
		}
		if (!/^(true|false)$/i.test(text)) {
			throw new FormMarkupError(element.line, `${attr}="${text}" is not True or False`);
		}
		const base = effectiveVariousPropertyBits(record, kind) ?? 0x1B;
		const next = (/^true$/i.test(text) ? (base | bit) : (base & ~bit)) >>> 0;
		if (next !== base || (!recordHas(record, 'VariousPropertyBits') && explicit !== undefined)) {
			setRecordValue(record, 'VariousPropertyBits', next);
			outcome.applied.push(`${attr} of ${name}`);
		}
	}
	applyFontAttrs(record, element, outcome, name, total);
	applyDesignerCouplings(record, element, kind, outcome, name, total);
	for (const [attr, field] of [['PasswordChar', 'PasswordChar'], ['Accelerator', 'Accelerator']] as const) {
		const explicit = element.attrs.get(attr);
		const canCarry = record.spec.data.some((f) => f.name === field);
		const text = explicit ?? (total && canCarry ? '' : undefined);
		if (text === undefined) { continue; }
		if (!canCarry) {
			throw new FormMarkupError(element.line, `a ${kind} has no ${attr}`);
		}
		const value = text.length ? text.charCodeAt(0) : 0;
		const current = recordHas(record, field) ? record.values.get(field) : 0;
		if (current !== value || (!recordHas(record, field) && explicit !== undefined && text.length > 0)) {
			setRecordValue(record, field, value);
			outcome.applied.push(`${attr} of ${name}`);
		}
	}
}

/**
 * Font.* on the FORM lands on its StdFont blob: the fBold flag stays zero
 * per the spec (weight 700 carries bold), and a fresh enablement seeds the
 * 0xFFFF Font marker.
 */
export function applyFormFontAttrs(
	pkg: FormPackage,
	element: MarkupElement,
	outcome: ApplyOutcome,
): void {
	const wantsFont = [...element.attrs.keys()].some((k) => k.startsWith('Font.'));
	if (!wantsFont) { return; }
	const current = pkg.form.fontRaw ? parseStdFont(pkg.form.fontRaw) : undefined;
	const face = element.attrs.get('Font.Name') ?? current?.face ?? 'Tahoma';
	let heightTT = current?.heightTenThousandthsPt ?? 82500;
	const sizeAttr = element.attrs.get('Font.Size');
	if (sizeAttr !== undefined) {
		const pt = Number(sizeAttr);
		if (!Number.isFinite(pt) || pt <= 0) {
			throw new FormMarkupError(element.line, `Font.Size="${sizeAttr}" is not a size`);
		}
		heightTT = Math.round(pt * 10000);
	}
	// The document is TOTAL for the form's font: the printer speaks every
	// set style, so an absent style attr means unset.
	const decide = (attr: string | undefined): boolean =>
		attr !== undefined && /^true$/i.test(attr);
	const next = composeStdFont(face, heightTT, {
		bold: decide(element.attrs.get('Font.Bold')),
		italic: decide(element.attrs.get('Font.Italic')),
		underline: decide(element.attrs.get('Font.Underline')),
		strikeout: decide(element.attrs.get('Font.Strikethrough')),
		charset: current?.charset ?? 0,
	});
	if (!pkg.form.fontRaw || !next.equals(pkg.form.fontRaw)) {
		pkg.form.fontRaw = next;
		pkg.form.record.maskLo = (pkg.form.record.maskLo | (1 << 20)) >>> 0;
		pkg.form.record.values.set('Font', 0xffff);
		outcome.applied.push('Font of the form');
	}
}

/** The KeepScrollBarsVisible a form element asks for, else what it stores, else the default 3 (both). */
export function keepScrollBarsVisible(element: MarkupElement, record: ParsedRecord): number {
	const text = element.attrs.get('KeepScrollBarsVisible');
	if (text !== undefined) {
		if (!/^[0-3]$/.test(text)) {
			throw new FormMarkupError(element.line, `KeepScrollBarsVisible="${text}" is not 0, 1, 2 or 3`);
		}
		return Number(text);
	}
	const stored = recordHas(record, 'ScrollBars') ? record.values.get('ScrollBars') : undefined;
	return stored === undefined ? 3 : stored >> 2;
}

/** TextProps FontEffects bits ([MS-OFORMS] 2.5.90): the designer sets these alongside other properties. */
const FONT_EFFECT_DISABLED = 0x2000;
const FONT_EFFECT_AUTOCOLOR = 0x40000000;
/** Kinds whose BorderStyle and SpecialEffect clear each other when one is set. */
const BORDER_CLEARING_KINDS: ReadonlySet<string> = new Set(['TextBox', 'ComboBox', 'ListBox', 'Image']);
/** The file-format defaults the clearing reads an absent field as. */
const BORDER_DEFAULTS: Readonly<Record<string, { BorderStyle: number; SpecialEffect: number }>> = {
	TextBox: { BorderStyle: 0, SpecialEffect: 2 },
	ComboBox: { BorderStyle: 0, SpecialEffect: 2 },
	ListBox: { BorderStyle: 0, SpecialEffect: 2 },
	Image: { BorderStyle: 1, SpecialEffect: 0 },
};

/**
 * What the designer writes ALONGSIDE a property it is asked to set, measured
 * in Word 16.0 (build 20326) on 2026-09-26 by setting each property through
 * the VBE designer, saving and reading the bytes (issue #138, carried over
 * from pyOpenVBA #31):
 *
 *  - TakeFocusOnClick=False is CommandButton PropMask bit 9 with no data.
 *  - TripleState is stored in MultiSelect (a CheckBox set TripleState=True
 *    carries MultiSelect 1).
 *  - Enabled=False sets FontEffects fDisabled (0x2000) and fAutoColor
 *    (0x40000000) on every kind with text but ListBox, whose TextProps stay.
 *  - A ScrollBar or SpinButton disabled carries PrevEnabled 0, NextEnabled 0.
 *  - BorderStyle=1 clears SpecialEffect to 0 and a SpecialEffect clears
 *    BorderStyle to 0, on TextBox, ComboBox, ListBox and Image alike (both
 *    orders measured on TextBox and Image).
 *  - Min above Position pulls Position up to Min (Value 5 then Min 10 reads
 *    back 10).
 */
function applyDesignerCouplings(
	record: ParsedRecord,
	element: MarkupElement,
	kind: string,
	outcome: ApplyOutcome,
	name: string,
	total = false,
): void {
	if (kind === 'CommandButton') {
		const attr = element.attrs.get('TakeFocusOnClick') ?? (total ? 'True' : undefined);
		if (attr !== undefined) {
			if (!/^(true|false)$/i.test(attr)) {
				throw new FormMarkupError(element.line, `TakeFocusOnClick="${attr}" is not True or False`);
			}
			const off = /^false$/i.test(attr);
			const has = (record.maskLo & TAKE_FOCUS_OFF_BIT) !== 0;
			if (off !== has) {
				record.maskLo = (off ? (record.maskLo | TAKE_FOCUS_OFF_BIT) : (record.maskLo & ~TAKE_FOCUS_OFF_BIT)) >>> 0;
				outcome.applied.push(`TakeFocusOnClick of ${name}`);
			}
		}
	}
	const triple = element.attrs.get('TripleState') ?? (total && TRIPLE_STATE_KINDS.has(kind) ? 'False' : undefined);
	if (triple !== undefined) {
		if (!TRIPLE_STATE_KINDS.has(kind)) {
			throw new FormMarkupError(element.line, `a ${kind} has no TripleState`);
		}
		if (!/^(true|false)$/i.test(triple)) {
			throw new FormMarkupError(element.line, `TripleState="${triple}" is not True or False`);
		}
		const value = /^true$/i.test(triple) ? 1 : 0;
		const current = recordHas(record, 'MultiSelect') ? (record.values.get('MultiSelect') ?? 0) : 0;
		if (current !== value) {
			setRecordValue(record, 'MultiSelect', value);
			outcome.applied.push(`TripleState of ${name}`);
		}
	}
	const enabled = element.attrs.get('Enabled');
	if (enabled !== undefined && /^(true|false)$/i.test(enabled)) {
		const disabled = /^false$/i.test(enabled);
		const tp = record.textProps;
		if (tp && kind !== 'ListBox') {
			const current = recordHas(tp, 'FontEffects') ? (tp.values.get('FontEffects') ?? 0) : 0;
			const next = (disabled
				? (current | FONT_EFFECT_DISABLED | FONT_EFFECT_AUTOCOLOR)
				: (current & ~FONT_EFFECT_DISABLED)) >>> 0;
			if (next !== current) {
				setRecordValue(tp, 'FontEffects', next);
				outcome.applied.push(`font effects of ${name}`);
			}
		}
		if (disabled && (kind === 'ScrollBar' || kind === 'SpinButton')) {
			for (const field of ['PrevEnabled', 'NextEnabled']) {
				if (record.spec.data.some((f) => f.name === field)
					&& (!recordHas(record, field) || record.values.get(field) !== 0)) {
					setRecordValue(record, field, 0);
					outcome.applied.push(`${field} of ${name}`);
				}
			}
		}
	}
	if (BORDER_CLEARING_KINDS.has(kind)) {
		const defaults = BORDER_DEFAULTS[kind];
		const borderAttr = element.attrs.get('BorderStyle');
		const effectAttr = element.attrs.get('SpecialEffect');
		const stored = (field: 'BorderStyle' | 'SpecialEffect'): number =>
			recordHas(record, field) ? (record.values.get(field) ?? defaults[field]) : defaults[field];
		if (borderAttr !== undefined && effectAttr === undefined && Number(borderAttr) !== 0 && stored('SpecialEffect') !== 0) {
			setRecordValue(record, 'SpecialEffect', 0);
			outcome.applied.push(`SpecialEffect of ${name}`);
		} else if (effectAttr !== undefined && borderAttr === undefined && Number(effectAttr) !== 0 && stored('BorderStyle') !== 0) {
			setRecordValue(record, 'BorderStyle', 0);
			outcome.applied.push(`BorderStyle of ${name}`);
		}
	}
	if (kind === 'SpinButton' || kind === 'ScrollBar') {
		const min = record.values.get('Min');
		const position = record.values.get('Position');
		if (min !== undefined && position !== undefined && recordHas(record, 'Min') && recordHas(record, 'Position') && position < min) {
			setRecordValue(record, 'Position', min);
			outcome.applied.push(`Position of ${name}`);
		}
	}
}

function applyFontAttrs(
	record: ParsedRecord,
	element: MarkupElement,
	outcome: ApplyOutcome,
	name: string,
	total = false,
): void {
	const wantsFont = [...element.attrs.keys()].some((k) => k.startsWith('Font.'));
	if (!wantsFont) { return; }
	const tp = record.textProps;
	if (!tp) {
		throw new FormMarkupError(element.line, `${name}: this control kind carries no font`);
	}
	const fontName = element.attrs.get('Font.Name');
	if (fontName !== undefined && fontName !== (tp.strings.get('FontName')?.text ?? '')) {
		setRecordString(tp, 'FontName', fontName);
		outcome.applied.push(`Font.Name of ${name}`);
	}
	const fontSize = element.attrs.get('Font.Size');
	if (fontSize !== undefined) {
		const twips = Math.round(Number(fontSize) * 20);
		if (!Number.isFinite(twips) || twips <= 0) {
			throw new FormMarkupError(element.line, `Font.Size="${fontSize}" is not a size`);
		}
		if (tp.values.get('FontHeight') !== twips || !recordHas(tp, 'FontHeight')) {
			setRecordValue(tp, 'FontHeight', twips);
			outcome.applied.push(`Font.Size of ${name}`);
		}
	}
	const boldAttr = element.attrs.get('Font.Bold');
	const italicAttr = element.attrs.get('Font.Italic');
	const underlineAttr = element.attrs.get('Font.Underline');
	const strikeAttr = element.attrs.get('Font.Strikethrough');
	if (total || boldAttr !== undefined || italicAttr !== undefined
		|| underlineAttr !== undefined || strikeAttr !== undefined) {
		const current = recordHas(tp, 'FontEffects') ? (tp.values.get('FontEffects') ?? 0) : 0;
		// The printer speaks a set style and stays quiet on an unset one, so
		// a TOTAL apply reads absence as unset; the pane's single write keeps
		// the styles it does not mention.
		const decide = (attr: string | undefined, bit: number): boolean =>
			attr !== undefined ? /^true$/i.test(attr) : (total ? false : (current & bit) !== 0);
		const bold = decide(boldAttr, 0x1);
		const italic = decide(italicAttr, 0x2);
		const underline = decide(underlineAttr, 0x4);
		const strike = decide(strikeAttr, 0x8);
		const next = (current & ~0xf) | (bold ? 0x1 : 0) | (italic ? 0x2 : 0)
			| (underline ? 0x4 : 0) | (strike ? 0x8 : 0);
		const anyExplicit = boldAttr !== undefined || italicAttr !== undefined
			|| underlineAttr !== undefined || strikeAttr !== undefined;
		if (next !== current || (!recordHas(tp, 'FontEffects') && anyExplicit)) {
			// Any font effect the designer sets carries fAutoColor with it
			// (measured: Bold stores FontEffects 0x40000001; issue #138).
			const stored = (next & 0xf) !== 0 ? (next | FONT_EFFECT_AUTOCOLOR) : next;
			setRecordValue(tp, 'FontEffects', stored >>> 0);
			setRecordValue(tp, 'FontWeight', bold ? 700 : 400);
			outcome.applied.push(`Font style of ${name}`);
		}
	}
}

/**
 * Inserts one tab's entries at `index` across every stored per-tab array of a
 * TabStrip record, plus the flags tail and the counters - the spec requires
 * every stored array to carry an entry for every tab, so they move together.
 */
export function insertTabEntry(record: ParsedRecord, index: number, caption: string, tabName: string): void {
	for (const [arrayName, sizeField] of TAB_PARALLEL_ARRAYS) {
		const raw = record.arrays.get(arrayName);
		if (raw === undefined) { continue; }
		const entries = decodeArrayStrings(raw);
		const value = arrayName === 'Items' ? caption : arrayName === 'TabNames' ? tabName : '';
		entries.splice(index, 0, value);
		const encoded = encodeArrayStrings(entries);
		record.arrays.set(arrayName, encoded);
		setRecordValue(record, sizeField, encoded.length);
	}
	adjustTabFlags(record, index, 'insert');
}

export function removeTabEntry(record: ParsedRecord, index: number): void {
	for (const [arrayName, sizeField] of TAB_PARALLEL_ARRAYS) {
		const raw = record.arrays.get(arrayName);
		if (raw === undefined) { continue; }
		const entries = decodeArrayStrings(raw);
		entries.splice(index, 1);
		const encoded = encodeArrayStrings(entries);
		record.arrays.set(arrayName, encoded);
		setRecordValue(record, sizeField, encoded.length);
	}
	adjustTabFlags(record, index, 'remove');
}

/** Keeps TabData, the TabStripTabFlags tail, and TabsAllocated in step. */
function adjustTabFlags(record: ParsedRecord, index: number, op: 'insert' | 'remove'): void {
	const count = record.values.get('TabData');
	if (count !== undefined && recordHas(record, 'TabData')) {
		const flags = record.tailRaw ?? Buffer.alloc(0);
		const entries: Buffer[] = [];
		for (let i = 0; i + 4 <= flags.length; i += 4) { entries.push(flags.subarray(i, i + 4)); }
		if (op === 'insert') {
			// Visible and enabled, the flags every fixture tab carries.
			const fresh = Buffer.alloc(4);
			fresh.writeUInt32LE(0x00000003);
			entries.splice(index, 0, fresh);
		} else {
			entries.splice(index, 1);
		}
		record.tailRaw = Buffer.concat(entries);
		setRecordValue(record, 'TabData', count + (op === 'insert' ? 1 : -1));
	}
	const itemsRaw = record.arrays.get('Items');
	const newCount = itemsRaw ? decodeArrayStrings(itemsRaw).length : 0;
	const allocated = record.values.get('TabsAllocated');
	if (allocated !== undefined && recordHas(record, 'TabsAllocated') && newCount > allocated) {
		setRecordValue(record, 'TabsAllocated', newCount);
	}
}

/**
 * <Tab> edits on a standalone TabStrip. Tabs carry no name, so the diff is
 * POSITIONAL: same count recaptions in place, a longer document appends new
 * tabs at the end, a shorter one truncates from the end.
 */
export function applyTabCaptions(
	record: ParsedRecord,
	element: MarkupElement,
	outcome: ApplyOutcome,
	name: string,
): void {
	const tabs = element.children.filter((c) => c.tag.toLowerCase() === 'tab');
	if (tabs.length === 0 && element.children.length === 0) { return; }
	const items = record.arrays.get('Items');
	const captions = items ? decodeArrayStrings(items) : [];

	while (captions.length > tabs.length) {
		removeTabEntry(record, captions.length - 1);
		captions.pop();
		outcome.applied.push(`removed a tab of ${name}`);
	}
	for (let i = captions.length; i < tabs.length; i++) {
		const caption = tabs[i].attrs.get('Caption') ?? `Tab${i + 1}`;
		insertTabEntry(record, i, caption, `Tab${i + 1}`);
		captions.push(caption);
		outcome.applied.push(`added a tab of ${name}`);
	}

	let recaptioned = false;
	tabs.forEach((tab, index) => {
		const caption = tab.attrs.get('Caption');
		if (caption !== undefined && caption !== captions[index]) {
			captions[index] = caption;
			recaptioned = true;
		}
	});
	if (recaptioned) {
		const encoded = encodeArrayStrings(captions);
		record.arrays.set('Items', encoded);
		setRecordValue(record, 'ItemsSize', encoded.length);
		outcome.applied.push(`tab captions of ${name}`);
	}
}

/**
 * Allocates a control ID unique across the WHOLE form tree. The fixture's
 * IDs prove the scope: the root form runs 1..20 with gaps at exactly the IDs
 * its nested containers' controls hold (7,8 in the Frame, 11,12,13 in the
 * MultiPage, 14 on a Page) - one counter serves everything, and a page
 * control re-using a root-level ID broke the page's binding in Excel.
 * Every NextAvailableID on the path records the assignment, the way the VBE
 * leaves each container's counter at the last ID it handed out.
 */
export function allocateControlId(root: FormPackage, local: FormPackage): number {
	let id = 1;
	const consider = (candidate: number | undefined): void => {
		if (candidate !== undefined && candidate >= id) { id = candidate + 1; }
	};
	const walk = (pkg: FormPackage): void => {
		consider(pkg.form.record.values.get('NextAvailableID'));
		for (const site of pkg.form.sites) { consider(site.values.get('ID')); }
		for (const child of pkg.containers.values()) { walk(child); }
	};
	walk(root);
	setRecordValue(root.form.record, 'NextAvailableID', id);
	if (local !== root) {
		setRecordValue(local.form.record, 'NextAvailableID', id);
	}
	return id;
}

/** Renames a site where it stands: the string, its length field, the mask. */
export function renameSiteInPlace(site: SiteModel, newName: string): void {
	site.strings.set('Name', {
		text: newName,
		compressed: [...newName].every((c) => c.charCodeAt(0) <= 0xff),
		raw: Buffer.alloc(0),
		edited: true,
	});
	site.values.set('NameData', 0);
	site.mask = (site.mask | (1 << 0)) >>> 0;
}

export function nextTabIndex(pkg: FormPackage): number {
	let max = -1;
	for (const site of pkg.form.sites) {
		const t = site.values.get('TabIndex');
		if (t !== undefined && t > max) { max = t; }
	}
	return max + 1;
}

/** The font a new control takes: face, height in twips and charset. */
interface InheritedFont {
	face: string;
	twips: number;
	charset: number;
}

/**
 * The designer gives a new control the font of the surface it lands on - the
 * Frame's when it has one, else the form's - with the size truncated to
 * twips (measured in Word 16.0, 2026-09-26: a form set to Aptos 10.5 gave
 * its buttons and labels Aptos at 210 twips, a Frame at Tahoma 8.25 gave
 * its button 165; issue #138). A surface with no font of its own means
 * Tahoma 8.25, the MSForms default.
 */
export function inheritedFont(pkg: FormPackage, root: FormPackage): InheritedFont {
	const raw = pkg.form.fontRaw ?? root.form.fontRaw;
	if (!raw) {
		return { face: 'Tahoma', twips: 165, charset: 0 };
	}
	const font = parseStdFont(raw);
	if (!font) {
		return { face: 'Tahoma', twips: 165, charset: 0 };
	}
	return {
		face: font.face || 'Tahoma',
		twips: Math.max(1, Math.trunc(font.heightTenThousandthsPt / 500)),
		charset: font.charset,
	};
}

/**
 * A fresh control record, authored field-for-field as live Excel authors one
 * of the same kind - measured from the fixture form the VBE built. The
 * differences are not cosmetic: a TextBox without Excel's
 * VariousPropertyBits, or a MorphData without its reserved mask bit, loads
 * at top level but silently breaks the binding of a MultiPage page that
 * carries it.
 */
export function newRecordForKind(
	kind: string,
	font: InheritedFont = { face: 'Tahoma', twips: 165, charset: 0 },
): ParsedRecord {
	const cacheIndex = KIND_TO_CACHE_INDEX[kind];
	const specIndex = cacheIndex === 14 || cacheIndex === 57 ? undefined : cacheIndex;
	const spec = specIndex !== undefined
		? requireSpec(specIndex)
		: undefined;
	if (!spec) { throw new RangeError(`${kind} has no record spec`); }
	const record: ParsedRecord = {
		spec,
		maskLo: 0,
		maskHi: 0,
		values: new Map(),
		strings: new Map(),
		sizes: new Map(),
		arrays: new Map(),
		pads: new Map(),
		streamData: new Map(),
	};
	// fSize MUST be set on every control record.
	const sizeExtra = spec.extra.find((f) => f.kind === 'size8');
	if (sizeExtra) {
		if (sizeExtra.bit < 32) { record.maskLo = (record.maskLo | (1 << sizeExtra.bit)) >>> 0; }
		else { record.maskHi = (record.maskHi | (1 << (sizeExtra.bit - 32))) >>> 0; }
	}
	if (spec.mask64) {
		// MorphData's mask bit 31 is reserved-MUST-be-1 ([MS-OFORMS] 2.2.5.2).
		record.maskLo = (record.maskLo | (1 << 31)) >>> 0;
		const style = ({ TextBox: 1, ListBox: 2, ComboBox: 3, CheckBox: 4, OptionButton: 5, ToggleButton: 6 } as Record<string, number>)[kind];
		if (style !== undefined && style !== 1) {
			setRecordValue(record, 'DisplayStyle', style);
		}
		switch (kind) {
			case 'TextBox':
				setRecordValue(record, 'VariousPropertyBits', 0x2c80481b);
				break;
			case 'ComboBox':
				setRecordValue(record, 'VariousPropertyBits', 0x2c80481b);
				setRecordValue(record, 'MatchEntry', 1);
				setRecordValue(record, 'ShowDropButtonWhen', 2);
				break;
			case 'ListBox':
				setRecordValue(record, 'ScrollBars', 3);
				setRecordValue(record, 'MatchEntry', 0);
				break;
			case 'CheckBox':
			case 'OptionButton':
			case 'ToggleButton':
				setRecordValue(record, 'BackColor', 0x8000000f);
				setRecordValue(record, 'ForeColor', 0x80000012);
				setRecordString(record, 'Value', '0');
				break;
		}
	} else if (kind === 'SpinButton' || kind === 'ScrollBar') {
		setRecordValue(record, 'Orientation', -1);
	}
	if (spec.textProps) {
		// Every record Excel writes carries Tahoma at 8.25pt (165 twips) with
		// charset 0 and pitch-and-family 2; button-like kinds centre their
		// text with ParagraphAlign 3.
		const textProps: ParsedRecord = {
			spec: TEXT_PROPS_REF,
			maskLo: 0, maskHi: 0,
			values: new Map(), strings: new Map(), sizes: new Map(), arrays: new Map(),
			pads: new Map(), streamData: new Map(),
		};
		setRecordString(textProps, 'FontName', font.face);
		setRecordValue(textProps, 'FontHeight', font.twips);
		setRecordValue(textProps, 'FontCharSet', font.charset);
		setRecordValue(textProps, 'FontPitchAndFamily', 2);
		if (kind === 'CommandButton' || kind === 'ToggleButton') {
			setRecordValue(textProps, 'ParagraphAlign', 3);
		}
		record.textProps = textProps;
	}
	return record;
}

function requireSpec(cacheIndex: number) {
	const spec = RECORD_SPECS_BY_CACHE_INDEX.get(cacheIndex);
	if (!spec) { throw new RangeError(`no record spec for cache index ${cacheIndex}`); }
	return spec;
}

/**
 * A fresh, empty container package: the minimal FormControl an Excel-authored
 * Frame or Page carries. BooleanProperties 0x8004 (enabled, class table not
 * saved), DrawBuffer 32000, LogicalSize zero - measured from the fixture's
 * own containers, where a page authored without them was silently not bound.
 */
export function newEmptyContainerPackage(
	parent: FormPackage,
	element: MarkupElement,
	kind: 'Frame' | 'Page',
): FormPackage {
	const width = pointsToHimetric(Number(element.attrs.get('Width') ?? '100'));
	const height = pointsToHimetric(Number(element.attrs.get('Height') ?? '80'));
	const record: ParsedRecord = {
		spec: parent.form.record.spec,
		maskLo: 0, maskHi: 0,
		values: new Map(), strings: new Map(), sizes: new Map(), arrays: new Map(),
		pads: new Map(), streamData: new Map(),
	};
	const setBit = (bit: number): void => { record.maskLo = (record.maskLo | (1 << bit)) >>> 0; };
	setBit(3); record.values.set('NextAvailableID', 1);
	setBit(6); record.values.set('BooleanProperties', 0x00008004);
	setBit(10); record.sizes.set('DisplayedSize', { width, height });
	setBit(11); record.sizes.set('LogicalSize', { width: 0, height: 0 });
	setBit(27); record.values.set('DrawBuffer', 32000);
	if (kind === 'Frame') {
		// A new Frame carries SpecialEffect 3, fmSpecialEffectEtched (measured
		// in Word 16.0, 2026-09-26; issue #138), the border the designer draws.
		if (!element.attrs.has('SpecialEffect')) {
			setBit(17); record.values.set('SpecialEffect', 3);
		}
		const caption = element.attrs.get('Caption');
		if (caption !== undefined) {
			setBit(19);
			record.strings.set('Caption', {
				text: caption,
				compressed: [...caption].every((c) => c.charCodeAt(0) <= 0xff),
				raw: Buffer.alloc(0),
				edited: true,
			});
			record.values.set('Caption', 0);
		}
	}
	return {
		form: {
			record,
			classTableRaw: Buffer.alloc(0),
			classTablePresent: false,
			sites: [],
			depthsRaw: Buffer.alloc(0),
			sitesStructurallyChanged: true,
			trailingRaw: Buffer.alloc(0),
		},
		entries: [],
		containers: new Map(),
		compObjRaw: kind === 'Page' ? PAGE_COMPOBJ : FRAME_COMPOBJ,
	};
}
