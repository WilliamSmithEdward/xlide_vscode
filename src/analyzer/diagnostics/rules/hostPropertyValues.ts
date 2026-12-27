// Rule: host properties set to a literal the host refuses (issue #204).
//
// The type libraries give these properties a type, not a range, so the
// ranges are a table. Every range below is one Excel, Word or PowerPoint 16.0
// was seen to refuse, through pyVBAharness on 2026-09-29, beside values it
// took: only values inside a refused range are reported, never a value the
// table merely does not know. `Font.Size = 409.5` runs in Excel and 409.6
// raises; nothing between is claimed.
//
// The enum-typed ones (issue #244) were swept from -100 to 999 in Excel
// 16.0: the refused ranges are the runs of that sweep that raised, so a
// constant such as xlCenter (-4108) or xlPatternLinearGradient (4000),
// outside every run, is never claimed. Calculation, CutCopyMode and
// ReferenceStyle took every value of the sweep, and are not here.
//
// Only a numeric literal is read, optionally signed. `ActiveWindow.Zoom =
// False` runs where `Zoom = 0` raises, and a named constant such as
// xlVertical is its own value, not a number the table can place. A String
// literal with no digit is read too, against a table of its own (issue #416).

import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import type { MemberCompletion } from '../../completion/memberAccess';
import type { VbaToken } from '../../lexer/tokenKinds';
import { t } from '../../i18n';

interface HostValueLimit {
	/** The range that runs, as the message states it. */
	runs: () => string;
	/** Inclusive ranges the host refuses; an open end is unbounded. */
	refused: ReadonlyArray<{ from?: number; to?: number }>;
	/** Values inside a refused range that run: the host's named constants. */
	allowed?: readonly number[];
	error: { number: string; text: () => string };
}

const EXCEL_1004 = (property: string, owner: string) => ({ number: '1004', text: () => t('vba.phrase.hostPropertyValues.errUnableToSetProperty', { property, owner }) });
const SUBSCRIPT = { number: '9', text: () => t('vba.vbeError.subscriptOutOfRange') };
const TYPE_MISMATCH = { number: '13', text: () => t('vba.vbeError.typeMismatch') };
const WORD_RANGE = { number: '5843', text: () => t('vba.phrase.hostPropertyValues.errWordValueOutOfRange') };

/** By qualified owner type, then lower-cased property name. */
const LIMITS: ReadonlyMap<string, ReadonlyMap<string, HostValueLimit>> = new Map([
	['Excel.Font', new Map([
		['size', { runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 1, max: 409.5 }), refused: [{ to: 0.5 }, { from: 409.6 }], error: EXCEL_1004('Size', 'Font') }],
		['underline', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 5, constant: 'xlUnderlineStyle' }), refused: [{ from: -100, to: 0 }, { from: 6, to: 999 }], error: EXCEL_1004('Underline', 'Font') }],
	])],
	['Excel.Interior', new Map([
		['colorindex', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 56, constant: 'xlColorIndex' }), refused: [{ from: 57 }], error: SUBSCRIPT }],
		['pattern', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: -1, max: 18, constant: 'xlPattern' }), refused: [{ from: -100, to: -2 }, { from: 19, to: 999 }], error: SUBSCRIPT }],
	])],
	['Excel.Border', new Map([
		['linestyle', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 0, max: 13, constant: 'xlLineStyle' }), refused: [{ from: -100, to: -1 }, { from: 14, to: 999 }], error: EXCEL_1004('LineStyle', 'Border') }],
		['weight', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 4, constant: 'xlBorderWeight' }), refused: [{ from: -100, to: 0 }, { from: 5, to: 999 }], error: EXCEL_1004('Weight', 'Border') }],
	])],
	['Excel.PageSetup', new Map([
		['orientation', { runs: () => t('vba.phrase.hostPropertyValues.runsOrientation'), refused: [{ from: -100, to: 0 }, { from: 3, to: 999 }], error: EXCEL_1004('Orientation', 'PageSetup') }],
	])],
	['Excel.Worksheet', new Map([
		['visible', { runs: () => t('vba.phrase.hostPropertyValues.runsSheetVisibility'), refused: [{ from: -100, to: -2 }, { from: 3, to: 999 }], error: EXCEL_1004('Visible', 'Worksheet') }],
	])],
	['Excel.Tab', new Map([
		['colorindex', { runs: () => t('vba.phrase.hostPropertyValues.runsTabColorIndex'), refused: [{ from: -1, to: 0 }, { from: 57 }], error: SUBSCRIPT }],
	])],
	['Excel.Range', new Map([
		['rowheight', { runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 0, max: 409.5 }), refused: [{ to: -0.5 }, { from: 409.75 }], error: EXCEL_1004('RowHeight', 'Range') }],
		['columnwidth', { runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 0, max: 255 }), refused: [{ to: -0.5 }, { from: 255.5 }], error: EXCEL_1004('ColumnWidth', 'Range') }],
		// xlHorizontal, xlVertical, xlUpward and xlDownward are the constants.
		['orientation', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: -90, max: 90, constant: 'xlOrientation' }), refused: [{ to: -91 }, { from: 91 }], allowed: [-4128, -4166, -4171, -4170], error: EXCEL_1004('Orientation', 'Range') }],
		['indentlevel', { runs: () => t('vba.phrase.hostPropertyValues.runsUpTo', { max: 250 }), refused: [{ to: -16 }, { from: 251 }], error: EXCEL_1004('IndentLevel', 'Range') }],
		['horizontalalignment', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 8, constant: 'xlHAlign' }), refused: [{ from: -100, to: 0 }, { from: 9, to: 999 }], error: EXCEL_1004('HorizontalAlignment', 'Range') }],
		['verticalalignment', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 5, constant: 'xlVAlign' }), refused: [{ from: -100, to: 0 }, { from: 6, to: 999 }], error: EXCEL_1004('VerticalAlignment', 'Range') }],
	])],
	['Excel.Window', new Map([
		// -1 is True, which fits the selection.
		['zoom', { runs: () => t('vba.phrase.hostPropertyValues.runsWindowZoom'), refused: [{ to: 9 }, { from: 401 }], allowed: [-1], error: EXCEL_1004('Zoom', 'Window') }],
		['windowstate', { runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 3, constant: 'xlWindowState' }), refused: [{ from: -100, to: 0 }, { from: 4, to: 999 }], error: EXCEL_1004('WindowState', 'Window') }],
	])],
	['Word.Font', new Map([
		['size', { runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 1, max: 1638 }), refused: [{ to: 0.5 }, { from: 1638.5 }], error: WORD_RANGE }],
		// Swept from -100 to 999 in Word 16.0 (issue #245): the wdUnderline
		// values are scattered, and each gap between them is refused.
		['underline', {
			runs: () => t('vba.phrase.hostPropertyValues.runsWordUnderline'),
			refused: [{ from: -100, to: -2 }, { from: 5, to: 5 }, { from: 8, to: 8 }, { from: 12, to: 19 }, { from: 21, to: 22 }, { from: 24, to: 24 },
				{ from: 28, to: 38 }, { from: 40, to: 42 }, { from: 44, to: 54 }, { from: 56, to: 999 }],
			error: WORD_RANGE,
		}],
	])],
	['Word.Zoom', new Map([
		['percentage', { runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 10, max: 500 }), refused: [{ to: 9 }, { from: 501 }], error: WORD_RANGE }],
	])],
	['Word.Paragraph', new Map([
		['alignment', { runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 0, max: 9 }), refused: [{ from: -100, to: -1 }, { from: 10, to: 999 }], error: { number: '5148', text: () => t('vba.phrase.hostArgumentsLimits.errNumberMustBeBetween', { min: 0, max: 9 }) } }],
		['linespacingrule', { runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 0, max: 5 }), refused: [{ from: -100, to: -1 }, { from: 6, to: 999 }], error: { number: '5148', text: () => t('vba.phrase.hostArgumentsLimits.errNumberMustBeBetween', { min: 0, max: 5 }) } }],
		['leftindent', { runs: () => t('vba.phrase.hostPropertyValues.runsPointsRange', { min: -1584, max: 1584 }), refused: [{ to: -1585 }, { from: 1585 }], error: { number: '5149', text: () => t('vba.phrase.hostPropertyValues.errMeasurementBetween', { min: -1584, max: 1584 }) } }],
	])],
	['PowerPoint.Font', new Map([
		['size', { runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 1, max: 4000 }), refused: [{ to: 0 }, { from: 4000.25 }], error: { number: '-2147024809', text: () => t('vba.vbeError.specifiedValueOutOfRange') } }],
	])],
]);

/** The number a value's tokens spell: a numeric literal, optionally signed. */
function signedNumericLiteral(tokens: readonly VbaToken[]): number | undefined {
	const toks = tokens.filter((tok) => tok.kind !== 'comment');
	const signed = toks.length === 2 && (toks[0].rawText === '-' || toks[0].rawText === '+');
	const literal = signed ? toks[1] : toks.length === 1 ? toks[0] : undefined;
	let value: number | undefined;
	if (literal?.kind === 'integerLiteral') {
		value = parseVbaIntegerLiteral(literal.rawText);
	} else if (literal?.kind === 'floatLiteral') {
		value = Number(literal.rawText.replace(/[!#@]$/, ''));
	}
	if (value === undefined || !Number.isFinite(value)) {
		return undefined;
	}
	return signed && toks[0].rawText === '-' ? -value : value;
}

/**
 * Excel properties given a String that is no number (issue #416, measured in
 * Excel 16.0 on 2026-10-01, "abc" and "" each): the error each raises, and
 * whether "True" and "False" convert for it. A String with a digit is not
 * judged, since "12" runs for most of them and a locale decides the rest.
 */
const STRING_LIMITS: ReadonlyMap<string, ReadonlyMap<string, { error: { number: string; text: () => string }; takesBoolean: boolean }>> = new Map([
	['Excel.Font', new Map([
		['bold', { error: EXCEL_1004('Bold', 'Font'), takesBoolean: true }],
		['size', { error: EXCEL_1004('Size', 'Font'), takesBoolean: false }],
	])],
	// Through a typed Worksheet; ActiveSheet.Visible, late-bound, raises 1004.
	['Excel.Worksheet', new Map([['visible', { error: TYPE_MISMATCH, takesBoolean: false }]])],
	['Excel.Range', new Map([
		['columnwidth', { error: EXCEL_1004('ColumnWidth', 'Range'), takesBoolean: false }],
		['rowheight', { error: EXCEL_1004('RowHeight', 'Range'), takesBoolean: false }],
		['horizontalalignment', { error: EXCEL_1004('HorizontalAlignment', 'Range'), takesBoolean: false }],
		['wraptext', { error: EXCEL_1004('WrapText', 'Range'), takesBoolean: true }],
	])],
	['Excel.Window', new Map([['zoom', { error: EXCEL_1004('Zoom', 'Window'), takesBoolean: false }]])],
	['Excel.Application', new Map([
		['screenupdating', { error: TYPE_MISMATCH, takesBoolean: true }],
		['displayalerts', { error: TYPE_MISMATCH, takesBoolean: true }],
		['calculation', { error: TYPE_MISMATCH, takesBoolean: false }],
	])],
	['Excel.Interior', new Map([['color', { error: TYPE_MISMATCH, takesBoolean: false }]])],
	['Excel.Tab', new Map([['color', { error: TYPE_MISMATCH, takesBoolean: false }]])],
]);

/** The message for a String literal a host property refuses, or undefined. */
function hostPropertyStringProblem(target: MemberCompletion, valueTokens: readonly VbaToken[]): string | undefined {
	const limit = STRING_LIMITS.get(target.owner)?.get(target.name.toLowerCase());
	const toks = valueTokens.filter((tok) => tok.kind !== 'comment');
	if (!limit || toks.length !== 1 || toks[0].kind !== 'stringLiteral') {
		return undefined;
	}
	const text = toks[0].rawText.slice(1, -1).replace(/""/g, '"');
	const boolean = /^\s*(true|false)\s*$/i.test(text);
	if (/\d/.test(text) || (boolean && limit.takesBoolean)) {
		return undefined;
	}
	const bare = target.owner.slice(target.owner.indexOf('.') + 1);
	return limit.takesBoolean
		? t('vba.phrase.hostPropertyValues.takesNumberOrBoolean', { owner: bare, property: target.name, raw: toks[0].rawText, number: limit.error.number, error: limit.error.text() })
		: t('vba.phrase.hostPropertyValues.takesNumber', { owner: bare, property: target.name, raw: toks[0].rawText, number: limit.error.number, error: limit.error.text() });
}

/** The Range properties that read a String starting "=" as a formula. */
const FORMULA_PROPERTIES: ReadonlySet<string> = new Set(['formula', 'formular1c1', 'formula2', 'formula2r1c1', 'formulalocal', 'formular1c1local', 'value', 'value2']);

/**
 * Why a formula String Excel cannot parse is one, or undefined: a
 * parenthesis left open or closed twice, a string in it never closed, or an
 * operator with nothing after it. `Range("A1").Formula = "=SUM(B1:B2"`
 * raises 1004, except on a cell formatted as Text, which keeps it as text
 * (issue #276, measured in Excel 16.0).
 */
export function formulaStringProblem(target: MemberCompletion, valueTokens: readonly VbaToken[]): string | undefined {
	if (target.owner !== 'Excel.Range' || !FORMULA_PROPERTIES.has(target.name.toLowerCase())) {
		return undefined;
	}
	const toks = valueTokens.filter((tok) => tok.kind !== 'comment');
	if (toks.length !== 1 || toks[0].kind !== 'stringLiteral') {
		return undefined;
	}
	const text = toks[0].rawText.slice(1, -1).replace(/""/g, '"');
	if (!text.startsWith('=') || text.length < 2) {
		return undefined;
	}
	let depth = 0;
	let bracketDepth = 0;
	let inString = false;
	let inSingleQuote = false;
	let why: string | undefined;
	for (let i = 1; i < text.length && why === undefined; i++) {
		const ch = text[i];
		if (inString) {
			if (ch === '"' && text[i + 1] === '"') {
				i++;
			} else if (ch === '"') {
				inString = false;
			}
			continue;
		}
		if (inSingleQuote) {
			if (ch === "'" && text[i + 1] === "'") {
				i++;
			} else if (ch === "'") {
				inSingleQuote = false;
			}
			continue;
		}
		if (bracketDepth > 0) {
			if (ch === "'" && i + 1 < text.length) {
				i++;
			} else if (ch === '[') {
				bracketDepth++;
			} else if (ch === ']') {
				bracketDepth--;
			}
			continue;
		}
		if (ch === '"') {
			inString = true;
		} else if (ch === "'") {
			inSingleQuote = true;
		} else if (ch === '[') {
			bracketDepth++;
		} else if (ch === '(') {
			depth++;
		} else if (ch === ')' && --depth < 0) {
			why = t('vba.phrase.hostPropertyValues.formulaClosesUnopenedParen');
		}
	}
	if (why === undefined && inString) {
		why = t('vba.phrase.hostPropertyValues.formulaUnclosedString');
	} else if (why === undefined && depth > 0) {
		why = t('vba.phrase.hostPropertyValues.formulaOpenParen');
	} else if (why === undefined && /[+\-*/^&=<>,]\s*$/.test(text)) {
		why = t('vba.phrase.hostPropertyValues.formulaTrailingOperator');
	}
	if (why === undefined) {
		return undefined;
	}
	return t('vba.phrase.hostPropertyValues.formulaCannotParse', { raw: toks[0].rawText, why });
}

/**
 * The same, for a receiver that is one of several host types: `ActiveSheet`,
 * a Worksheet or a Chart, and `Sheets(1)`. Judged only when each type refuses
 * the value the same way (issue #416), and told for the first.
 */
export function hostUnionPropertyValueProblem(owners: readonly string[], name: string, valueTokens: readonly VbaToken[]): string | undefined {
	// Reached late-bound, a sheet's Visible refuses any String but a number
	// with 1004, "True" too, where a typed Worksheet's raises 13 (measured in
	// Excel 16.0 on 2026-10-02).
	if (owners.length === 0 || !owners.every((owner) => owner === 'Excel.Worksheet' || owner === 'Excel.Chart') || name.toLowerCase() !== 'visible') {
		return undefined;
	}
	const toks = valueTokens.filter((tok) => tok.kind !== 'comment');
	if (toks.length !== 1 || toks[0].kind !== 'stringLiteral' || /\d/.test(toks[0].rawText)) {
		return undefined;
	}
	const error = EXCEL_1004('Visible', 'Worksheet');
	return t('vba.phrase.hostPropertyValues.lateBoundVisibleString', { raw: toks[0].rawText, number: error.number, error: error.text() });
}

/** The message for a host property Let the host refuses, or undefined. */
export function hostPropertyValueProblem(target: MemberCompletion, valueTokens: readonly VbaToken[], known?: (tokens: readonly VbaToken[]) => number | undefined): string | undefined {
	const stringProblem = hostPropertyStringProblem(target, valueTokens);
	if (stringProblem) {
		return stringProblem;
	}
	const limit = LIMITS.get(target.owner)?.get(target.name.toLowerCase());
	// A local known to hold a number counts too: `n = 500` then `Font.Size = n` (issue #346).
	const value = limit ? signedNumericLiteral(valueTokens) ?? known?.(valueTokens) : undefined;
	if (!limit || value === undefined || limit.allowed?.includes(value)) {
		return undefined;
	}
	const refused = limit.refused.some((range) => (range.from === undefined || value >= range.from) && (range.to === undefined || value <= range.to));
	if (!refused) {
		return undefined;
	}
	const bare = target.owner.slice(target.owner.indexOf('.') + 1);
	return t('vba.phrase.hostPropertyValues.valueOutsideRange', { owner: bare, property: target.name, runs: limit.runs(), value, number: limit.error.number, error: limit.error.text() });
}
