// The form-as-text projection: XLIDE form markup.
//
// The dialect is xlide_vbide's, adopted here so both products speak the same
// document: XAML-shaped elements, every value quoted, one level of dotting
// for fonts, colors spelled `#rrggbb` for literals and by NAME for system
// colors (a system color is a question about the machine, and freezing it to
// today's answer would stop the control following the theme).
//
// The rules that make the document honest, from the vbide design:
//   - projection, not source: generated FROM the binary, applied back TO it;
//   - the control list is total, and so is each spoken control's DIALECT
//     vocabulary: an attribute quiet at its default means the default, so a
//     document apply restores what an edit set back (that is what makes the
//     designer's text undo honest). Fields OUTSIDE the dialect - pictures,
//     unknown records, foreign controls' payloads - are never touched;
//   - apply is a diff keyed by control name: only-in-markup adds,
//     only-in-model removes, matched controls set what changed;
//   - a parse error applies nothing.

export {
	ALIGNMENT_KINDS,
	FORM_EXTRA_FIELDS,
	LEGAL_CONTROL_NAME,
	PRINTED_FIELDS,
	SITE_BITFLAGS_DEFAULT,
	SITE_FLAGS,
	TEXT_ALIGN_KINDS,
	VPB_FLAGS,
	decodeArrayStrings,
	effectiveVariousPropertyBits,
	encodeArrayStrings,
	formatOleColor,
	parseOleColor,
} from './markupSchema';
export {
	FormMarkupError,
	parseFormMarkup,
	type MarkupElement,
} from './markupParse';
export { printFormMarkup } from './markupPrint';
export {
	applyRecordAttrs,
	applySiteAttrs,
	nextTabIndex,
	renameSiteInPlace,
	type ApplyOutcome,
} from './markupAttrs';
export {
	addControlForDesigner,
	applyFormMarkup,
} from './markupApply';
