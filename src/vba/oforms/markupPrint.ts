// Printer (binary FormPackage -> XLIDE form markup text).

import { formatPointsShortest as formatPoints } from './bytes';
import { recordHas, type ParsedRecord } from './records';
import {
	parseStdFont,
	siteName,
	siteId,
	siteCacheIndex,
	siteIsContainer,
	type SiteModel,
} from './formStream';
import { controlKindOfSite, type FormPackage } from './formPackage';
import {
	ALIGNMENT_BIT,
	ALIGNMENT_KINDS,
	COLOR_FIELDS,
	FORM_EXTRA_FIELDS,
	PRINTED_FIELDS,
	SITE_BITFLAGS_DEFAULT,
	SITE_FLAGS,
	TAKE_FOCUS_OFF_BIT,
	TEXT_ALIGN_KINDS,
	TEXT_ALIGN_WORDS,
	TRIPLE_STATE_KINDS,
	VPB_DEFAULTS,
	VPB_FLAGS,
	decodeArrayStrings,
	effectiveVariousPropertyBits,
	escapeAttr,
	formatOleColor,
	siteFlagApplies,
	type VbFrameMarkupProps,
} from './markupSchema';

export function printFormMarkup(
	pkg: FormPackage,
	formName: string,
	options: { captionFallback?: string; vbFrame?: VbFrameMarkupProps } = {},
): string {
	const lines: string[] = [];
	printPackage(pkg, formName, lines, 0, 'Form', undefined, options.captionFallback, options.vbFrame);
	return lines.join('\r\n') + '\r\n';
}

function printPackage(
	pkg: FormPackage,
	name: string,
	lines: string[],
	depth: number,
	tag: 'Form' | 'Frame' | 'Page',
	site?: SiteModel,
	captionFallback?: string,
	vbFrame?: VbFrameMarkupProps,
): void {
	const indent = '    '.repeat(depth);
	const attrs: string[] = [`Name="${escapeAttr(name)}"`];
	const record = pkg.form.record;
	// A top-level form's caption is persisted in the VBFrame text, not in the
	// f record - the service passes it in; a Frame's caption IS in its record.
	// A FRAME'S empty caption stays unspoken (apply reads absence as empty);
	// the FORM'S prints even empty - it diffs against the VBFrame's line.
	const caption = record.strings.get('Caption');
	if (caption && caption.text.length) { attrs.push(`Caption="${escapeAttr(caption.text)}"`); }
	else if (tag === 'Form' && captionFallback !== undefined) {
		attrs.push(`Caption="${escapeAttr(captionFallback)}"`);
	}
	if (tag === 'Form') {
		const size = record.sizes.get('DisplayedSize');
		if (size) {
			attrs.push(`Width="${formatPoints(size.width)}"`, `Height="${formatPoints(size.height)}"`);
		}
	} else if (site) {
		pushGeometry(attrs, site, pkg);
	}
	for (const field of ['BackColor', 'ForeColor', 'BorderColor'] as const) {
		const v = record.values.get(field);
		if (v !== undefined && recordHas(record, field)) {
			attrs.push(`${field}="${formatOleColor(v)}"`);
		}
	}
	const se = record.values.get('SpecialEffect');
	if (se !== undefined && recordHas(record, 'SpecialEffect')) {
		attrs.push(`SpecialEffect="${se}"`);
	}
	if (tag === 'Form') {
		// The form's own extras and its StdFont, quiet at their defaults -
		// the document must carry EVERYTHING a save is expected to keep.
		for (const field of FORM_EXTRA_FIELDS) {
			const v = record.values.get(field);
			if (v === undefined || !recordHas(record, field)) { continue; }
			if (field === 'ScrollBars') {
				// The byte is bars | KeepScrollBarsVisible << 2, default 12
				// (both kept, no bars); measured in Word 16.0 (issue #138).
				const bars = v & 3;
				const keep = v >> 2;
				if (bars !== 0) { attrs.push(`ScrollBars="${bars}"`); }
				if (keep !== 3) { attrs.push(`KeepScrollBarsVisible="${keep}"`); }
				continue;
			}
			attrs.push(`${field}="${v}"`);
		}
		const font = pkg.form.fontRaw ? parseStdFont(pkg.form.fontRaw) : undefined;
		if (font) {
			attrs.push(`Font.Name="${escapeAttr(font.face)}"`);
			attrs.push(`Font.Size="${font.heightTenThousandthsPt / 10000}"`);
			if ((font.flags & 0x1) !== 0 || font.weight >= 600) { attrs.push('Font.Bold="True"'); }
			if ((font.flags & 0x2) !== 0) { attrs.push('Font.Italic="True"'); }
			if ((font.flags & 0x4) !== 0) { attrs.push('Font.Underline="True"'); }
			if ((font.flags & 0x8) !== 0) { attrs.push('Font.Strikethrough="True"'); }
		}
		if (vbFrame) {
			if (vbFrame.startUpPosition !== undefined && vbFrame.startUpPosition !== '1') {
				attrs.push(`StartUpPosition="${escapeAttr(vbFrame.startUpPosition)}"`);
			}
			if (vbFrame.showModal === 'False') { attrs.push('ShowModal="False"'); }
			if (vbFrame.whatsThisButton === 'True') { attrs.push('WhatsThisButton="True"'); }
		}
	}
	pushSiteExtras(attrs, site, tag);
	const children = printableChildren(pkg);
	if (children.length === 0) {
		lines.push(`${indent}<${tag} ${attrs.join(' ')} />`);
		return;
	}
	lines.push(`${indent}<${tag} ${attrs.join(' ')}>`);
	for (const child of children) { printChild(pkg, child, lines, depth + 1); }
	lines.push(`${indent}</${tag}>`);
}

interface PrintableChild {
	site: SiteModel;
	record?: ParsedRecord;
	raw?: boolean;
}

function printableChildren(pkg: FormPackage): PrintableChild[] {
	const out: PrintableChild[] = [];
	for (const entry of pkg.entries) {
		if (entry.kind === 'record') { out.push({ site: entry.site, record: entry.record }); }
		else if (entry.kind === 'raw') { out.push({ site: entry.site, raw: true }); }
		else { out.push({ site: entry.site }); }
	}
	return out;
}

function printChild(pkg: FormPackage, child: PrintableChild, lines: string[], depth: number): void {
	const indent = '    '.repeat(depth);
	const site = child.site;
	const kind = controlKindOfSite(site, child.record);
	const name = siteName(site);

	if (siteIsContainer(site)) {
		const inner = pkg.containers.get(siteId(site));
		if (!inner) {
			lines.push(`${indent}<!-- container ${escapeAttr(name)} has no storage -->`);
			return;
		}
		if (kind === 'Frame') {
			printPackage(inner, name, lines, depth, 'Frame', site);
			return;
		}
		if (kind === 'MultiPage') {
			printMultiPage(inner, site, lines, depth);
			return;
		}
		printPackage(inner, name, lines, depth, 'Page', site);
		return;
	}

	const attrs: string[] = [`Name="${escapeAttr(name)}"`];
	pushGeometry(attrs, site, undefined, child.record);
	const record = child.record;
	if (record) {
		// Empty strings stay UNSPOKEN: the dialect cannot re-create a stored
		// empty on apply, so printing one would make the document say more
		// than a save could keep (the fuzz oracle's find, 2026-08-29).
		const caption = record.strings.get('Caption');
		if (caption && caption.text.length) { attrs.push(`Caption="${escapeAttr(caption.text)}"`); }
		const value = record.strings.get('Value');
		if (value && value.text.length) { attrs.push(`Value="${escapeAttr(value.text)}"`); }
		const group = record.strings.get('GroupName');
		if (group && group.text.length) { attrs.push(`GroupName="${escapeAttr(group.text)}"`); }
		for (const field of COLOR_FIELDS) {
			const v = record.values.get(field);
			if (v !== undefined && recordHas(record, field)) {
				attrs.push(`${field}="${formatOleColor(v)}"`);
			}
		}
		for (const field of PRINTED_FIELDS[kind] ?? []) {
			if (COLOR_FIELDS.has(field)) { continue; }
			const v = record.values.get(field);
			if (v !== undefined && recordHas(record, field)) {
				attrs.push(`${field}="${v}"`);
			}
		}
		const pa = record.textProps?.values.get('ParagraphAlign');
		if (TEXT_ALIGN_KINDS.has(kind) && pa !== undefined && record.textProps
			&& recordHas(record.textProps, 'ParagraphAlign') && pa !== 1 && TEXT_ALIGN_WORDS[pa]) {
			attrs.push(`TextAlign="${TEXT_ALIGN_WORDS[pa]}"`);
		}
		if (kind === 'ComboBox' && recordHas(record, 'DisplayStyle')
			&& record.values.get('DisplayStyle') === 7) {
			// fmDisplayStyleDropList - VBA spells it Style 2 (fmStyleDropDownList).
			attrs.push('Style="2"');
		}
		if (kind === 'CommandButton' && (record.maskLo & TAKE_FOCUS_OFF_BIT) !== 0) {
			// PropMask bit 9 with no data (measured in Word 16.0; issue #138).
			attrs.push('TakeFocusOnClick="False"');
		}
		if (TRIPLE_STATE_KINDS.has(kind) && recordHas(record, 'MultiSelect')
			&& record.values.get('MultiSelect') === 1) {
			// TripleState lives in the MultiSelect field (measured; issue #138).
			attrs.push('TripleState="True"');
		}
		const effectiveVpb = effectiveVariousPropertyBits(record, kind);
		if (effectiveVpb !== undefined && ALIGNMENT_KINDS.has(kind) && (effectiveVpb & ALIGNMENT_BIT) !== 0) {
			attrs.push('Alignment="0"');
		}
		if (effectiveVpb !== undefined) {
			const fallback = VPB_DEFAULTS[kind];
			for (const [attr, bit, kinds] of VPB_FLAGS) {
				if (!kinds.includes(kind)) { continue; }
				if (((effectiveVpb & bit) >>> 0) !== ((fallback & bit) >>> 0)) {
					attrs.push(`${attr}="${(effectiveVpb & bit) !== 0 ? 'True' : 'False'}"`);
				}
			}
		}
		const pw = record.values.get('PasswordChar');
		if (pw !== undefined && recordHas(record, 'PasswordChar') && pw !== 0) {
			attrs.push(`PasswordChar="${escapeAttr(String.fromCharCode(pw))}"`);
		}
		const accel = record.values.get('Accelerator');
		if (accel !== undefined && recordHas(record, 'Accelerator') && accel !== 0) {
			attrs.push(`Accelerator="${escapeAttr(String.fromCharCode(accel))}"`);
		}
		pushFont(attrs, record);
	}
	pushSiteExtras(attrs, site, kind);
	if (child.raw) {
		attrs.push('ProgId=""');
		lines.push(`${indent}<ActiveX ${attrs.join(' ')} />`);
		return;
	}

	if (kind === 'TabStrip' && record) {
		const items = record.arrays.get('Items');
		const captions = items ? decodeArrayStrings(items) : [];
		if (captions.length) {
			lines.push(`${indent}<TabStrip ${attrs.join(' ')}>`);
			for (const c of captions) {
				lines.push(`${indent}    <Tab Caption="${escapeAttr(c)}" />`);
			}
			lines.push(`${indent}</TabStrip>`);
			return;
		}
	}
	lines.push(`${indent}<${kind} ${attrs.join(' ')} />`);
}

function printMultiPage(
	mp: FormPackage,
	site: SiteModel,
	lines: string[],
	depth: number,
): void {
	const indent = '    '.repeat(depth);
	const attrs: string[] = [`Name="${escapeAttr(siteName(site))}"`];
	pushGeometry(attrs, site, mp);
	pushSiteExtras(attrs, site, 'MultiPage');
	// Page captions live on the MultiPage's own TabStrip record (its o).
	const tabStrip = mp.entries.find((e) => e.kind === 'record' && siteCacheIndex(e.site) === 18);
	const captions = tabStrip && tabStrip.kind === 'record'
		? decodeArrayStrings(tabStrip.record.arrays.get('Items') ?? Buffer.alloc(0))
		: [];
	lines.push(`${indent}<MultiPage ${attrs.join(' ')}>`);
	const pageSites = mp.form.sites.filter((s) => siteCacheIndex(s) === 7);
	pageSites.forEach((pageSite, index) => {
		const inner = mp.containers.get(siteId(pageSite));
		const pageIndent = '    '.repeat(depth + 1);
		const pageAttrs: string[] = [`Name="${escapeAttr(siteName(pageSite))}"`];
		const caption = captions[index];
		if (caption !== undefined) { pageAttrs.push(`Caption="${escapeAttr(caption)}"`); }
		if (!inner) {
			lines.push(`${pageIndent}<Page ${pageAttrs.join(' ')} />`);
			return;
		}
		const children = printableChildren(inner);
		if (children.length === 0) {
			lines.push(`${pageIndent}<Page ${pageAttrs.join(' ')} />`);
			return;
		}
		lines.push(`${pageIndent}<Page ${pageAttrs.join(' ')}>`);
		for (const child of children) { printChild(inner, child, lines, depth + 2); }
		lines.push(`${pageIndent}</Page>`);
	});
	lines.push(`${indent}</MultiPage>`);
}

function pushGeometry(
	attrs: string[],
	site: SiteModel,
	containerPkg?: FormPackage,
	record?: ParsedRecord,
): void {
	const pos = site.position;
	if (pos) {
		attrs.push(`Left="${formatPoints(pos.left)}"`, `Top="${formatPoints(pos.top)}"`);
	}
	const size = record?.sizes.get('Size')
		?? containerPkg?.form.record.sizes.get('DisplayedSize');
	if (size) {
		attrs.push(`Width="${formatPoints(size.width)}"`, `Height="${formatPoints(size.height)}"`);
	}
}

function pushSiteExtras(attrs: string[], site: SiteModel | undefined, kind?: string): void {
	if (!site) { return; }
	const tab = site.values.get('TabIndex');
	if (tab !== undefined && tab >= 0) { attrs.push(`TabIndex="${tab}"`); }
	const tip = site.strings.get('ControlTipText');
	if (tip && tip.text.length) { attrs.push(`ControlTipText="${escapeAttr(tip.text)}"`); }
	const tag = site.strings.get('Tag');
	if (tag && tag.text.length) { attrs.push(`Tag="${escapeAttr(tag.text)}"`); }
	const source = site.strings.get('ControlSource');
	if (source && source.text.length) { attrs.push(`ControlSource="${escapeAttr(source.text)}"`); }
	const rowSource = site.strings.get('RowSource');
	if (rowSource && rowSource.text.length) { attrs.push(`RowSource="${escapeAttr(rowSource.text)}"`); }
	const help = site.values.get('HelpContextID');
	if (help !== undefined && help !== 0) { attrs.push(`HelpContextID="${help}"`); }
	const bits = (site.values.get('BitFlags') ?? SITE_BITFLAGS_DEFAULT) >>> 0;
	for (const [attr, bit] of SITE_FLAGS) {
		if (!siteFlagApplies(attr, kind)) { continue; }
		if (((bits & bit) >>> 0) !== ((SITE_BITFLAGS_DEFAULT & bit) >>> 0)) {
			attrs.push(`${attr}="${(bits & bit) !== 0 ? 'True' : 'False'}"`);
		}
	}
}

function pushFont(attrs: string[], record: ParsedRecord): void {
	const tp = record.textProps;
	if (!tp) { return; }
	const name = tp.strings.get('FontName');
	if (name && recordHas(tp, 'FontName')) { attrs.push(`Font.Name="${escapeAttr(name.text)}"`); }
	const height = tp.values.get('FontHeight');
	if (height !== undefined && recordHas(tp, 'FontHeight')) {
		// TextProps FontHeight is stored in twips: Tahoma 8.25pt is 165.
		attrs.push(`Font.Size="${Math.round((height / 20) * 100) / 100}"`);
	}
	const effects = tp.values.get('FontEffects');
	if (effects !== undefined && recordHas(tp, 'FontEffects')) {
		if (effects & 0x1) { attrs.push('Font.Bold="True"'); }
		if (effects & 0x2) { attrs.push('Font.Italic="True"'); }
		if (effects & 0x4) { attrs.push('Font.Underline="True"'); }
		if (effects & 0x8) { attrs.push('Font.Strikethrough="True"'); }
	}
	const weight = tp.values.get('FontWeight');
	if (weight !== undefined && recordHas(tp, 'FontWeight') && weight >= 600
		&& !(effects !== undefined && (effects & 0x1))) {
		attrs.push('Font.Bold="True"');
	}
}
