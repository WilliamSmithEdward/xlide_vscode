// Diff-apply (parsed XLIDE form markup -> binary FormPackage mutations) and
// designer control creation.

import { pointsToHimetric, himetricToPoints } from './bytes';
import {
	recordHas,
	setRecordString,
	setRecordValue,
	type ParsedRecord,
} from './records';
import {
	siteName,
	siteId,
	siteCacheIndex,
	type SiteModel,
} from './formStream';
import { controlKindOfSite, type FormPackage } from './formPackage';
import { parsePageBookkeeping, serializePageBookkeeping, emptyPageProperties } from './pageBookkeeping';
import {
	FORM_EXTRA_FIELDS,
	KIND_TO_CACHE_INDEX,
	LEGAL_CONTROL_NAME,
	TAB_PARALLEL_ARRAYS,
	decodeArrayStrings,
	encodeArrayStrings,
	parseOleColor,
} from './markupSchema';
import { FormMarkupError, type MarkupElement } from './markupParse';
import {
	allocateControlId,
	applyFormFontAttrs,
	applyRecordAttrs,
	applySiteAttrs,
	applyTabCaptions,
	inheritedFont,
	insertTabEntry,
	keepScrollBarsVisible,
	newEmptyContainerPackage,
	newRecordForKind,
	nextTabIndex,
	removeTabEntry,
	renameSiteInPlace,
	type ApplyOutcome,
} from './markupAttrs';

/**
 * Applies the parsed document to the package, keyed by control name. The
 * document must have parsed whole; a refused operation throws with its line
 * and nothing after it lands (the caller reparses the project on failure).
 */
export function applyFormMarkup(pkg: FormPackage, root: MarkupElement): ApplyOutcome {
	const outcome: ApplyOutcome = { applied: [] };
	applyToPackage(pkg, root, outcome, true, pkg);
	return outcome;
}

function applyToPackage(
	pkg: FormPackage,
	element: MarkupElement,
	outcome: ApplyOutcome,
	isForm: boolean,
	root: FormPackage,
): void {
	// The container's own attributes. A Page's Caption is NOT its FormControl
	// caption - it lives in the parent MultiPage's tab items, where
	// applyToMultiPage routes it - and the FORM's lives in the VBFrame the
	// service owns; only a Frame's caption belongs to this record.
	const record = pkg.form.record;
	// A Frame's absent Caption means EMPTY - the printer stays quiet on an
	// empty legend, so a cleared one must clear here too.
	const caption = element.tag.toLowerCase() === 'page' || isForm
		? undefined
		: (element.attrs.get('Caption') ?? '');
	if (caption !== undefined && caption !== (record.strings.get('Caption')?.text ?? '')) {
		setRecordString(record, 'Caption', caption);
		outcome.applied.push(`Caption of ${element.attrs.get('Name') ?? element.tag}`);
	}
	if (isForm) {
		const width = element.attrs.get('Width');
		const height = element.attrs.get('Height');
		if (width !== undefined || height !== undefined) {
			const size = record.sizes.get('DisplayedSize');
			if (size) {
				const nextW = width !== undefined ? pointsToHimetric(Number(width)) : size.width;
				const nextH = height !== undefined ? pointsToHimetric(Number(height)) : size.height;
				if (nextW !== size.width || nextH !== size.height) {
					record.sizes.set('DisplayedSize', { width: nextW, height: nextH });
					const logical = record.sizes.get('LogicalSize');
					if (logical) {
						record.sizes.set('LogicalSize', { width: nextW, height: nextH });
					}
					outcome.applied.push('Form size');
				}
			}
		}
	}
	for (const field of ['BackColor', 'ForeColor', 'BorderColor']) {
		const text = element.attrs.get(field);
		if (text === undefined) { continue; }
		const value = parseOleColor(text);
		if (value === undefined) {
			throw new FormMarkupError(element.line, `${field}="${text}" is not a color this dialect knows`);
		}
		if (record.values.get(field) !== value || !recordHas(record, field)) {
			setRecordValue(record, field, value);
			outcome.applied.push(`${field} of ${element.attrs.get('Name') ?? element.tag}`);
		}
	}
	const owner = element.attrs.get('Name') ?? element.tag;
	const numericFields = isForm
		? ['SpecialEffect', ...FORM_EXTRA_FIELDS]
		: ['SpecialEffect'];
	for (const field of numericFields) {
		const text = element.attrs.get(field);
		if (text === undefined || !record.spec.data.some((f) => f.name === field)) { continue; }
		let value = Number(text);
		if (!Number.isFinite(value)) {
			throw new FormMarkupError(element.line, `${field}="${text}" is not a number`);
		}
		if (field === 'ScrollBars' && value <= 3) {
			// Spelled as VBA does: ScrollBars 0..3 plus KeepScrollBarsVisible
			// 0..3, stored as bars | keep << 2 (issue #138). A value above 3
			// is the stored byte itself, as older documents spelled it.
			value = value | (keepScrollBarsVisible(element, record) << 2);
		}
		if (record.values.get(field) !== value || !recordHas(record, field)) {
			setRecordValue(record, field, value >>> 0);
			outcome.applied.push(`${field} of ${owner}`);
		}
	}
	if (isForm && element.attrs.has('KeepScrollBarsVisible') && !element.attrs.has('ScrollBars')) {
		const keep = keepScrollBarsVisible(element, record);
		const current = recordHas(record, 'ScrollBars') ? (record.values.get('ScrollBars') ?? 12) : 12;
		const value = ((current & 3) | (keep << 2)) >>> 0;
		if (value !== current || !recordHas(record, 'ScrollBars')) {
			setRecordValue(record, 'ScrollBars', value);
			outcome.applied.push(`KeepScrollBarsVisible of ${owner}`);
		}
	}
	if (isForm) { applyFormFontAttrs(pkg, element, outcome); }

	// The children, diffed by name.
	const childElements = element.children.filter((c) => c.tag.toLowerCase() !== 'tab');
	const byName = new Map<string, MarkupElement>();
	for (const child of childElements) {
		const name = child.attrs.get('Name');
		if (!name) {
			throw new FormMarkupError(child.line, `<${child.tag}> has no Name; the name is the key the diff matches by`);
		}
		if (byName.has(name.toLowerCase())) {
			throw new FormMarkupError(child.line, `two controls are named ${name}`);
		}
		byName.set(name.toLowerCase(), child);
	}

	// Removals: in the model, not in the document.
	const keep: typeof pkg.entries = [];
	const keptSites: SiteModel[] = [];
	for (const entry of pkg.entries) {
		const name = siteName(entry.site).toLowerCase();
		if (byName.has(name)) {
			keep.push(entry);
			keptSites.push(entry.site);
			continue;
		}
		if (entry.kind === 'container') { pkg.containers.delete(siteId(entry.site)); }
		outcome.applied.push(`removed ${siteName(entry.site)}`);
		pkg.form.sitesStructurallyChanged = true;
	}
	pkg.entries = keep;
	pkg.form.sites = pkg.form.sites.filter((s) => keptSites.includes(s));

	// Matches and additions, in document order.
	for (const child of childElements) {
		const name = child.attrs.get('Name')!;
		const existing = pkg.entries.find((e) => siteName(e.site).toLowerCase() === name.toLowerCase());
		if (existing) {
			applyToExisting(pkg, existing, child, outcome, root);
			continue;
		}
		addControl(pkg, child, outcome, root);
	}

	// The SIBLING ORDER re-syncs to the document once everyone exists: a
	// reconcile-executed move lands before a diff-phase addition whatever
	// the document interleaved, and the document's order is the truth.
	const orderOf = new Map(childElements.map((c, i) => [c.attrs.get('Name')!.toLowerCase(), i]));
	const sorted = [...pkg.entries].sort((a, b) =>
		(orderOf.get(siteName(a.site).toLowerCase()) ?? 0) - (orderOf.get(siteName(b.site).toLowerCase()) ?? 0));
	if (sorted.some((e, i) => e !== pkg.entries[i])) {
		pkg.entries = sorted;
		pkg.form.sites = sorted.map((e) => e.site);
		pkg.form.sitesStructurallyChanged = true;
		outcome.applied.push(`sibling order of ${element.attrs.get('Name') ?? element.tag}`);
	}
}

function applyToExisting(
	pkg: FormPackage,
	entry: FormPackage['entries'][number],
	element: MarkupElement,
	outcome: ApplyOutcome,
	root: FormPackage,
): void {
	const site = entry.site;
	const declaredKind = element.tag;
	const actualKind = controlKindOfSite(site, entry.kind === 'record' ? entry.record : undefined);
	if (entry.kind !== 'raw' && declaredKind.toLowerCase() !== actualKind.toLowerCase()
		&& !(declaredKind === 'ActiveX')) {
		throw new FormMarkupError(
			element.line,
			`${siteName(site)} is a ${actualKind}; changing its type means removing it and adding a new control`,
		);
	}
	applySiteAttrs(site, element, outcome, true);
	if (entry.kind === 'record') {
		applyRecordAttrs(entry.record, element, actualKind, outcome, siteName(site), true);
		if (actualKind === 'TabStrip') {
			applyTabCaptions(entry.record, element, outcome, siteName(site));
		}
	}
	if (entry.kind === 'container') {
		const inner = pkg.containers.get(siteId(site));
		if (inner) {
			if (actualKind === 'Frame') {
				applyToPackage(inner, element, outcome, false, root);
				syncContainerSize(inner, element, site, outcome);
			} else if (actualKind === 'MultiPage') {
				applyToMultiPage(inner, element, outcome, siteName(site), root);
				syncContainerSize(inner, element, site, outcome);
			}
		}
	}
}

function syncContainerSize(
	inner: FormPackage,
	element: MarkupElement,
	site: SiteModel,
	outcome: ApplyOutcome,
): void {
	const width = element.attrs.get('Width');
	const height = element.attrs.get('Height');
	if (width === undefined && height === undefined) { return; }
	const size = inner.form.record.sizes.get('DisplayedSize');
	if (!size) { return; }
	const nextW = width !== undefined ? pointsToHimetric(Number(width)) : size.width;
	const nextH = height !== undefined ? pointsToHimetric(Number(height)) : size.height;
	if (nextW === size.width && nextH === size.height) { return; }
	inner.form.record.sizes.set('DisplayedSize', { width: nextW, height: nextH });
	const logical = inner.form.record.sizes.get('LogicalSize');
	if (logical) { inner.form.record.sizes.set('LogicalSize', { width: nextW, height: nextH }); }
	outcome.applied.push(`size of ${siteName(site)}`);
}

function applyToMultiPage(
	mp: FormPackage,
	element: MarkupElement,
	outcome: ApplyOutcome,
	mpName: string,
	root: FormPackage,
): void {
	const pages = element.children.filter((c) => c.tag.toLowerCase() === 'page');
	const tabStripEntry = mp.entries.find((e) => e.kind === 'record' && siteCacheIndex(e.site) === 18);
	const tabStrip = tabStripEntry && tabStripEntry.kind === 'record' ? tabStripEntry.record : undefined;

	// Pages HAVE names, so the diff is by name: only-in-document adds,
	// only-in-designer removes. The surviving pages must keep their relative
	// order - reordering moves the x bookkeeping, the tab arrays, and the
	// site list at once, and is refused until it is proven.
	const byName = new Map<string, MarkupElement>();
	for (const page of pages) {
		const pageName = page.attrs.get('Name');
		if (!pageName) {
			throw new FormMarkupError(page.line, '<Page> has no Name; the name is the key the diff matches by');
		}
		if (byName.has(pageName.toLowerCase())) {
			throw new FormMarkupError(page.line, `two pages are named ${pageName}`);
		}
		byName.set(pageName.toLowerCase(), page);
	}

	// A RENAMED page pairs before the diff can read it as remove-plus-add,
	// which rebuilt its contents from text alone and killed anything the
	// dialect cannot spell (hunt nine: a picture on a renamed page died on
	// save while the reprint stayed equal). The pairing is the unambiguous
	// single rename at the SAME position; anything else falls back honestly.
	const currentSites = (): SiteModel[] => mp.form.sites.filter((s) => siteCacheIndex(s) === 7);
	{
		const modelPages = currentSites();
		const removedPages = modelPages.filter((s) => !byName.has(siteName(s).toLowerCase()));
		const addedPages = pages.filter((p) =>
			!modelPages.some((s) => siteName(s).toLowerCase() === p.attrs.get('Name')!.toLowerCase()));
		if (removedPages.length === 1 && addedPages.length === 1) {
			const site = removedPages[0];
			const el = addedPages[0];
			const newName = el.attrs.get('Name')!;
			// Caption gate, as for controls: a rename keeps its caption (the
			// tab Items array is untouched); a fresh page brings its own.
			const captions = tabStrip ? decodeArrayStrings(tabStrip.arrays.get('Items') ?? Buffer.alloc(0)) : [];
			const modelIdx = modelPages.indexOf(site);
			const captionMatches = (el.attrs.get('Caption') ?? '') === (captions[modelIdx] ?? '');
			if (modelIdx === pages.indexOf(el) && captionMatches && LEGAL_CONTROL_NAME.test(newName)) {
				const oldName = siteName(site);
				renameSiteInPlace(site, newName);
				outcome.applied.push(`renamed page ${oldName} to ${newName} of ${mpName}`);
			}
		}
	}

	// Removals, from the end so indices stay stable.
	for (let index = currentSites().length - 1; index >= 0; index--) {
		const site = currentSites()[index];
		if (byName.has(siteName(site).toLowerCase())) { continue; }
		removePage(mp, site, index, tabStrip);
		outcome.applied.push(`removed page ${siteName(site)} of ${mpName}`);
	}

	// Survivors take the DOCUMENT's order. The reorder moves the page
	// sites, the tab arrays, the x bookkeeping, and the selected-page index
	// as one permutation, so the page a tab names, the storage it binds,
	// and the caption it wears travel together.
	const survivorOrder = currentSites().map((s) => siteName(s).toLowerCase());
	const documentOrder = pages
		.map((page) => page.attrs.get('Name')!.toLowerCase())
		.filter((n) => survivorOrder.includes(n));
	if (survivorOrder.join('|') !== documentOrder.join('|')) {
		reorderPages(mp, documentOrder, tabStrip);
		outcome.applied.push(`page order of ${mpName}`);
	}

	// Additions, at their document positions.
	pages.forEach((page, index) => {
		const pageName = page.attrs.get('Name')!;
		if (currentSites().some((s) => siteName(s).toLowerCase() === pageName.toLowerCase())) { return; }
		if (!LEGAL_CONTROL_NAME.test(pageName)) {
			throw new FormMarkupError(
				page.line,
				`${pageName}: not a legal page name - VBA wants a letter first, then letters, digits, or underscores`,
			);
		}
		addPage(mp, page, Math.min(index, currentSites().length), tabStrip, root);
		outcome.applied.push(`added page ${pageName} of ${mpName}`);
	});

	// Captions, positional against the final page order.
	if (tabStrip) {
		const items = tabStrip.arrays.get('Items');
		const captions = items ? decodeArrayStrings(items) : [];
		let changed = false;
		const finalSites = currentSites();
		pages.forEach((page) => {
			const caption = page.attrs.get('Caption');
			if (caption === undefined) { return; }
			const index = finalSites.findIndex(
				(s) => siteName(s).toLowerCase() === page.attrs.get('Name')!.toLowerCase(),
			);
			if (index >= 0 && captions[index] !== undefined && captions[index] !== caption) {
				captions[index] = caption;
				changed = true;
			}
		});
		if (changed) {
			const encoded = encodeArrayStrings(captions);
			tabStrip.arrays.set('Items', encoded);
			setRecordValue(tabStrip, 'ItemsSize', encoded.length);
			outcome.applied.push(`page captions of ${mpName}`);
		}
	}

	// The pages' own contents.
	for (const page of pages) {
		const site = currentSites().find(
			(s) => siteName(s).toLowerCase() === page.attrs.get('Name')!.toLowerCase(),
		);
		if (!site) { continue; }
		const inner = mp.containers.get(siteId(site));
		if (inner) { applyToPackage(inner, page, outcome, false, root); }
	}
}

/** Removes one page: its site, its storage package, its tab entry, its x row. */
function removePage(
	mp: FormPackage,
	site: SiteModel,
	index: number,
	tabStrip: ParsedRecord | undefined,
): void {
	mp.form.sites = mp.form.sites.filter((s) => s !== site);
	mp.entries = mp.entries.filter((e) => e.site !== site);
	mp.containers.delete(siteId(site));
	mp.form.sitesStructurallyChanged = true;
	if (tabStrip) { removeTabEntry(tabStrip, index); }
	if (mp.xRaw) {
		const book = parsePageBookkeeping(mp.xRaw);
		book.pageProps.splice(Math.min(index + 1, book.pageProps.length - 1), 1);
		book.pageIds.splice(index, 1);
		book.pageCount -= 1;
		mp.xRaw = serializePageBookkeeping(book);
	}
}

/**
 * Puts the surviving pages into `order` (lower-cased names). Everything a
 * page's position touches moves in one permutation: the page sites (in
 * place - the TabStrip site and any other neighbors stay put), each page's
 * TabIndex (position-tracking, the value set preserved), the tab strip's
 * per-tab arrays with their flags tail, the selected-tab ListIndex
 * (remapped so the same PAGE stays current, as the VBE keeps it), and the
 * x bookkeeping's PageProperties rows and PageIDs.
 */
function reorderPages(
	mp: FormPackage,
	order: readonly string[],
	tabStrip: ParsedRecord | undefined,
): void {
	const pageSites = mp.form.sites.filter((s) => siteCacheIndex(s) === 7);
	const perm = order.map((name) =>
		pageSites.findIndex((s) => siteName(s).toLowerCase() === name));
	const desired = perm.map((i) => pageSites[i]);

	if (desired.every((s) => s.values.get('TabIndex') !== undefined)) {
		const tabValues = desired
			.map((s) => s.values.get('TabIndex') as number)
			.sort((a, b) => a - b);
		desired.forEach((site, index) => { site.values.set('TabIndex', tabValues[index]); });
	}

	let slot = 0;
	mp.form.sites = mp.form.sites.map((s) => (siteCacheIndex(s) === 7 ? desired[slot++] : s));
	mp.form.sitesStructurallyChanged = true;

	if (tabStrip) {
		for (const [arrayName, sizeField] of TAB_PARALLEL_ARRAYS) {
			const raw = tabStrip.arrays.get(arrayName);
			if (raw === undefined) { continue; }
			const entries = decodeArrayStrings(raw);
			const encoded = encodeArrayStrings(perm.map((i) => entries[i] ?? ''));
			tabStrip.arrays.set(arrayName, encoded);
			setRecordValue(tabStrip, sizeField, encoded.length);
		}
		if (tabStrip.values.get('TabData') !== undefined && recordHas(tabStrip, 'TabData')) {
			const flags = tabStrip.tailRaw ?? Buffer.alloc(0);
			const chunks: Buffer[] = [];
			for (let i = 0; i + 4 <= flags.length; i += 4) { chunks.push(flags.subarray(i, i + 4)); }
			tabStrip.tailRaw = Buffer.concat(perm.map((i) => chunks[i] ?? Buffer.alloc(4)));
		}
		const selected = tabStrip.values.get('ListIndex');
		if (selected !== undefined && recordHas(tabStrip, 'ListIndex')) {
			const moved = perm.indexOf(selected);
			if (moved >= 0 && moved !== selected) {
				setRecordValue(tabStrip, 'ListIndex', moved);
			}
		}
	}

	if (mp.xRaw) {
		const book = parsePageBookkeeping(mp.xRaw);
		const props = book.pageProps;
		book.pageProps = [props[0], ...perm.map((i) => props[i + 1] ?? emptyPageProperties())];
		book.pageIds = perm.map((i) => book.pageIds[i]);
		mp.xRaw = serializePageBookkeeping(book);
	}
}

/**
 * Where a new page sits inside its MultiPage and how big it is, from the
 * MultiPage's own size and the tab strip's font (see addPage).
 */
function defaultPageGeometry(
	mp: FormPackage,
	tabStrip: ParsedRecord | undefined,
): { position: { left: number; top: number }; size: { width: number; height: number } } {
	const twips = tabStrip?.textProps && recordHas(tabStrip.textProps, 'FontHeight')
		? (tabStrip.textProps.values.get('FontHeight') ?? 165)
		: 165;
	const fontPt = twips / 20;
	const topPt = 1.5 * fontPt + 3;
	const outer = mp.form.record.sizes.get('DisplayedSize') ?? { width: pointsToHimetric(144), height: pointsToHimetric(108) };
	return {
		position: { left: pointsToHimetric(1.5), top: pointsToHimetric(topPt) },
		size: {
			width: Math.max(pointsToHimetric(1), outer.width - pointsToHimetric(3)),
			height: Math.max(pointsToHimetric(1), outer.height - pointsToHimetric(topPt + 1.5)),
		},
	};
}

/** Adds one page: a fresh site, an empty storage package, arrays, x row. */
function addPage(
	mp: FormPackage,
	element: MarkupElement,
	index: number,
	tabStrip: ParsedRecord | undefined,
	root: FormPackage,
): void {
	const pageName = element.attrs.get('Name')!;
	// The page's site ID names its iNN storage, drawn from the same
	// tree-global pool as every control ID.
	const id = allocateControlId(root, mp);

	const reference = mp.form.sites.find((s) => siteCacheIndex(s) === 7);
	const site: SiteModel = { mask: 0, values: new Map(), strings: new Map(), pads: new Map() };
	site.mask = ((1 << 0) | (1 << 2) | (1 << 4) | (1 << 6) | (1 << 7) | (1 << 8)) >>> 0;
	site.strings.set('Name', {
		text: pageName,
		compressed: [...pageName].every((c) => c.charCodeAt(0) <= 0xff),
		raw: Buffer.alloc(0),
		edited: true,
	});
	site.values.set('NameData', 0);
	site.values.set('ID', id);
	// 0x00040021 is what Excel writes for a page that is NOT the current
	// one; the current page differs by one bit, and copying it from an
	// existing page would leave two pages claiming to be current.
	site.values.set('BitFlags', 0x00040021);
	site.values.set('TabIndex', mp.form.sites.filter((s) => siteCacheIndex(s) === 7).length + 1);
	site.values.set('ClsidCacheIndex', 7);
	// A page sits 1.5pt in from the left and below the tab strip, whose
	// height follows its font: 1.5 * size + 3 pt (measured in Word 16.0 with
	// an 8.25pt font, pages at (53, 542) HIMETRIC, and a 10.5pt font, pages
	// at (53, 661); issue #138). An existing page is the better witness.
	const geometry = defaultPageGeometry(mp, tabStrip);
	site.position = reference?.position ? { ...reference.position } : geometry.position;
	if (!element.attrs.has('Width') && !element.attrs.has('Height')) {
		const referenceSize = reference ? mp.containers.get(siteId(reference))?.form.record.sizes.get('DisplayedSize') : undefined;
		const size = referenceSize ?? geometry.size;
		element.attrs.set('Width', String(himetricToPoints(size.width)));
		element.attrs.set('Height', String(himetricToPoints(size.height)));
	}

	// Page sites sit after the TabStrip site, in page order.
	const pageSites = mp.form.sites.filter((s) => siteCacheIndex(s) === 7);
	const anchor = index < pageSites.length
		? mp.form.sites.indexOf(pageSites[index])
		: mp.form.sites.length;
	mp.form.sites.splice(anchor, 0, site);
	mp.entries.push({ kind: 'container', site });
	mp.form.sitesStructurallyChanged = true;

	const inner = newEmptyContainerPackage(mp, element, 'Page');
	mp.containers.set(id, inner);

	if (tabStrip) {
		insertTabEntry(tabStrip, index, element.attrs.get('Caption') ?? pageName, pageName);
	}
	if (mp.xRaw) {
		const book = parsePageBookkeeping(mp.xRaw);
		book.pageProps.splice(index + 1, 0, emptyPageProperties());
		book.pageIds.splice(index, 0, id);
		book.pageCount += 1;
		mp.xRaw = serializePageBookkeeping(book);
	}
}

// ------------------------------------------------------------- additions

/** The canvas's entry into the same authoring path the markup diff uses. */
export function addControlForDesigner(
	pkg: FormPackage,
	element: MarkupElement,
	root: FormPackage,
): void {
	addControl(pkg, element, { applied: [] }, root);
}

function addControl(
	pkg: FormPackage,
	element: MarkupElement,
	outcome: ApplyOutcome,
	root: FormPackage,
): void {
	const kind = element.tag;
	const name = element.attrs.get('Name')!;
	if (!LEGAL_CONTROL_NAME.test(name)) {
		throw new FormMarkupError(
			element.line,
			`${name}: not a legal control name - VBA wants a letter first, then letters, digits, or underscores`,
		);
	}
	if (kind === 'ActiveX') {
		throw new FormMarkupError(
			element.line,
			`${name}: creating an ActiveX control needs a class table entry this engine does not author yet`,
		);
	}
	if (kind === 'MultiPage') {
		throw new FormMarkupError(
			element.line,
			`${name}: adding a whole MultiPage is not supported yet; pages of an existing one are`,
		);
	}
	if (kind === 'Page' || kind === 'Tab') {
		throw new FormMarkupError(
			element.line,
			`${name}: a ${kind} lives inside a ${kind === 'Page' ? 'MultiPage' : 'TabStrip'}, not on the form`,
		);
	}
	const cacheIndex = KIND_TO_CACHE_INDEX[kind];
	if (cacheIndex === undefined) {
		throw new FormMarkupError(element.line, `<${kind}> is not a control kind this dialect knows`);
	}

	// Excel's own fixture carries NextAvailableID EQUAL to the highest live ID
	// (OkButton holds 20, NextAvailableID says 20), so trusting the field
	// alone reuses a live ID - and duplicate site IDs kill the form at load.
	// The safe rule: above both the field and every existing ID, then record
	// the assignment the way Excel does, as the last ID handed out.
	const formRecord = pkg.form.record;
	// ShapeCookie: an Excel-authored container that holds controls carries
	// one, and a page without one bound its content only once the rest of the
	// authorship matched Excel - but BUMPING an existing cookie broke a form
	// that loaded fine before the bump (measured: a top-level add with 17->18
	// failed, the same add leaving 17 alone loaded). The cookie is the design
	// surface's own bookkeeping: set one only where none exists, never touch
	// one that does.
	if (formRecord.values.get('ShapeCookie') === undefined) {
		setRecordValue(formRecord, 'ShapeCookie', 1);
	}
	const id = allocateControlId(root, pkg);

	const site: SiteModel = {
		mask: 0,
		values: new Map(),
		strings: new Map(),
		pads: new Map(),
	};
	const setSite = (bit: number, field: string, value: number): void => {
		site.mask = (site.mask | (1 << bit)) >>> 0;
		site.values.set(field, value);
	};
	site.mask = (site.mask | (1 << 0)) >>> 0; // Name
	site.strings.set('Name', {
		text: name,
		compressed: [...name].every((c) => c.charCodeAt(0) <= 0xff),
		raw: Buffer.alloc(0),
		edited: true,
	});
	site.values.set('NameData', 0);
	setSite(2, 'ID', id);
	setSite(5, 'ObjectStreamSize', 0);
	setSite(6, 'TabIndex', nextTabIndex(pkg));
	setSite(7, 'ClsidCacheIndex', cacheIndex);
	if (kind === 'Label') {
		// The designer writes a Label's site without TabStop (0x32): TabStop
		// is no Label property (measured in Word 16.0, 2026-09-26; issue #138).
		setSite(4, 'BitFlags', 0x32);
	}
	site.mask = (site.mask | (1 << 8)) >>> 0;
	site.position = {
		left: pointsToHimetric(Number(element.attrs.get('Left') ?? '0')),
		top: pointsToHimetric(Number(element.attrs.get('Top') ?? '0')),
	};

	pkg.form.sites.push(site);
	pkg.form.sitesStructurallyChanged = true;

	if (kind === 'Frame') {
		const inner = newEmptyContainerPackage(pkg, element, 'Frame');
		pkg.containers.set(id, inner);
		pkg.entries.push({ kind: 'container', site });
		// The document's site-level say - its own TabIndex, a Tag, the site
		// flags - lands on the fresh site too; skipping this dropped them on
		// every creation (the chain fuzz's find).
		applySiteAttrs(site, element, outcome);
		applyToPackage(inner, element, outcome, false, root);
		outcome.applied.push(`added Frame ${name}`);
		return;
	}

	const record = newRecordForKind(kind, inheritedFont(pkg, root));
	record.sizes.set('Size', {
		width: pointsToHimetric(Number(element.attrs.get('Width') ?? '72')),
		height: pointsToHimetric(Number(element.attrs.get('Height') ?? '18')),
	});
	pkg.entries.push({ kind: 'record', site, record });
	applySiteAttrs(site, element, outcome);
	applyRecordAttrs(record, element, kind, outcome, name);
	outcome.applied.push(`added ${kind} ${name}`);
}
