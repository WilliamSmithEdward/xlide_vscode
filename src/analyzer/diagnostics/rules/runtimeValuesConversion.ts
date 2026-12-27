// Deterministic runtime conversion value checks (CDate, CLng, CBool, date serial readers, etc.).

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { Span } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import type { PushFn } from '../analysisContext';
import { splitArgSlots } from '../callExtraction';
import { isBareOrVbaQualifiedIntrinsicCall } from '../rules/shared';
import { isInvalidBooleanString, isInvalidDateString, isInvalidNumericString, isInvalidTimeString } from '../stringConversion';
import {
	knownLocalLiteralValuesAt,
	namedArgumentSlot,
	pickedValues,
	runtimeCallableSourceShadowed,
	type SourceNameScope,
	sourceNameScopeFor,
	stringLiteralValue,
	unwrapOuterParens,
} from '../typeInference';
import {
	matchParenFrom,
	statementTokens,
	tokenName,
	type ProcedureStatementVisitor,
} from '../walker';
import { isDeclarationLikeStatement, numericLiteralGroupValue } from './runtimeValuesStatements';
import { t } from '../../i18n';

interface RuntimeConversionValueHit {
	displayName: string;
	name: string;
	/** What the literal cannot become: 'a number', 'Boolean', 'Date'. */
	target: string;
	span: Span;
}

/**
 * Rule: selected conversion functions compile with Variant-like arguments but
 * can deterministically fail at runtime for literal values that cannot be
 * converted. This first slice is intentionally narrow for CDate string
 * literals that are plainly non-date text.
 */
export function checkRuntimeConversionValues(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	push: PushFn,
	activity?: ConditionalActivityTracker,
): ProcedureStatementVisitor {
	return (member) => {
		const sourceNames = sourceNameScopeFor(symbols, member, projectVisibleSymbols);
		// `s = "abc"` then `CLng(s)`: the string a local holds here (issue #238).
		const valuesAt = knownLocalLiteralValuesAt(source, member, symbols, activity);
		return (stmt) => {
			const strings = pickedValues(valuesAt(stmt), (_lower, value) => (value.kind === 'string' && !value.contentMutated ? value.value as string : undefined));
			const numbers = pickedValues(valuesAt(stmt), (_lower, value) => (value.kind === 'number' && !value.contentMutated ? value.value as number : undefined));
			for (const hit of runtimeConversionValueHits(source, stmt.span, sourceNames, strings, numbers)) {
				push(
					'runtimeConversionValue',
					t('vba.diag.runtimeValues.cannotConvertToThisWillRaise', { displayName: hit.displayName, name: hit.name, target: hit.target }),
					hit.span,
				);
			}
		};
	};
}

/**
 * The conversion functions and the kind each converts a string literal to
 * (issues #118 and #188, each measured in Excel 16.0). What converts is
 * stringConversion.ts's: `CLng("4x2")`, `CDbl("5%")`, `CBool(" True ")` and
 * `CDate("March")` raise 13, and `CLng("&HFF")` and `CDbl("(5)")` run.
 */
const CONVERSION_TARGETS: Readonly<Record<string, 'numeric' | 'boolean' | 'date'>> = {
	cbyte: 'numeric', cint: 'numeric', clng: 'numeric', clnglng: 'numeric', clngptr: 'numeric',
	csng: 'numeric', cdbl: 'numeric', ccur: 'numeric', cdec: 'numeric', sgn: 'numeric',
	cbool: 'boolean',
	cdate: 'date', cvdate: 'date', datevalue: 'date', timevalue: 'date',
	// The math functions read a number the same way (issue #242): Abs("abc")
	// and Hex("abc") raise 13, and Oct("8") runs.
	abs: 'numeric', sqr: 'numeric', int: 'numeric', fix: 'numeric', round: 'numeric', hex: 'numeric', oct: 'numeric',
	// Str("abc"), Str("") and Str("True") raise 13, and Str("&H10") runs
	// (issue #332, measured in Excel 16.0).
	str: 'numeric',
	exp: 'numeric', log: 'numeric', sin: 'numeric', cos: 'numeric', tan: 'numeric', atn: 'numeric',
	year: 'date', month: 'date', day: 'date', weekday: 'date', hour: 'date', minute: 'date', second: 'date',
	dateadd: 'date', datepart: 'date', datediff: 'date',
	// FormatNumber("abc") and FormatDateTime("abc") raise 13 (issue #476,
	// measured in Excel 16.0).
	formatnumber: 'numeric', formatcurrency: 'numeric', formatpercent: 'numeric', formatdatetime: 'date',
};

/**
 * The arguments each function converts, where it is not the first (issue
 * #218): DateAdd's Date is its third, DatePart's its second, and DateDiff
 * converts its second and third.
 */
const CONVERTED_SLOTS: Readonly<Record<string, readonly number[]>> = {
	dateadd: [2], datepart: [1], datediff: [1, 2],
};

/**
 * Number arguments a String local converts into (issue #332, measured in
 * Excel 16.0): `Chr(s)`, `Space(s)`, `String(s, "a")`, `Left("abc", s)` and
 * the count of `DateAdd` raise 13 when s holds "x" or "".
 */
const NUMBER_SLOTS: Readonly<Record<string, readonly number[]>> = {
	chr: [0], chrw: [0], space: [0], string: [0], left: [1], right: [1], dateadd: [1],
};

/**
 * The functions that read a number as a Date serial, which runs from
 * -657434 (January 1, 100) to 2958465 (December 31, 9999): Year(2958466) and
 * Day(-657435) raise 13, Year(2958465.9) and Year(-657434.9) run (issue #218,
 * measured in Excel 16.0). CDate raises 6 there, which arithmetic-overflow
 * reports.
 */
const DATE_SERIAL_READERS: ReadonlySet<string> = new Set([
	'year', 'month', 'day', 'weekday', 'hour', 'minute', 'second', 'dateadd', 'datepart', 'datediff',
]);

function runtimeConversionValueHits(
	source: string,
	span: Span,
	sourceNames: SourceNameScope,
	knownStrings: ReadonlyMap<string, string> = new Map(),
	knownNumbers: ReadonlyMap<string, number> = new Map(),
): RuntimeConversionValueHit[] {
	const toks = statementTokens(source, span);
	if (isDeclarationLikeStatement(toks)) {
		return [];
	}
	const hits: RuntimeConversionValueHit[] = [];
	for (let i = 0; i < toks.length - 2; i++) {
		const name = tokenName(toks[i]);
		const numberSlots = name ? NUMBER_SLOTS[name.toLowerCase()] : undefined;
		const target = name ? CONVERSION_TARGETS[name.toLowerCase()] ?? (numberSlots ? 'numeric' : undefined) : undefined;
		if (!name || !target) {
			continue;
		}
		const openIdx = toks[i + 1]?.rawText === '$' ? i + 2 : i + 1;
		if (toks[openIdx]?.rawText !== '(' || !isBareOrVbaQualifiedIntrinsicCall(toks, i)) {
			continue;
		}
		const qualified = toks[i - 1]?.rawText === '.';
		if (!qualified && runtimeCallableSourceShadowed(name, sourceNames)) {
			continue;
		}
		const close = matchParenFrom(toks, openIdx);
		if (close < 0) {
			continue;
		}
		const split = splitArgSlots(toks.slice(openIdx + 1, close), span.start);
		if (split.slots.some((slot) => namedArgumentSlot(slot))) {
			continue;
		}
		const converted = CONVERSION_TARGETS[name.toLowerCase()] ? CONVERTED_SLOTS[name.toLowerCase()] ?? [0] : [];
		const slots = [...converted.map((index) => ({ index, target, heldOnly: false })), ...(numberSlots ?? []).map((index) => ({ index, target: 'numeric' as const, heldOnly: true }))];
		for (const { index, target, heldOnly } of slots) {
			const slot = (split.slots[index] ?? []).filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
			const at = split.spans[index] ?? (slot.length > 0 ? { start: span.start + slot[0].start, end: span.start + slot[slot.length - 1].end } : undefined);
			const displayName = qualified ? `VBA.${name}` : name;
			const held = slot.length === 1 && slot[0].kind === 'identifier' ? knownStrings.get(slot[0].rawText.toLowerCase()) : undefined;
			// A number slot of Chr, Space or Left is judged on a String local
			// only: a literal there is argument-type-mismatch's (issue #332).
			if (slot.length === 1 && ((slot[0].kind === 'stringLiteral' && !heldOnly) || held !== undefined) && at) {
				const value = held ?? stringLiteralValue(slot[0].rawText);
				const lower = name.toLowerCase();
				const invalid = target === 'date'
					? isInvalidDateString(value)
						// A time out of range for every reader of a date, and DateValue
						// or TimeValue of a whole number (issues #262, #444, measured in
						// Excel 16.0): Year("25:00"), DateValue("12"), TimeValue("-1").
						|| isInvalidTimeString(value)
						|| ((lower === 'timevalue' || lower === 'datevalue') && /^[+-]?\d+$/.test(value.replace(/^[ \t]+|[ \t]+$/g, '')))
					: target === 'boolean'
						? isInvalidBooleanString(value)
						: isInvalidNumericString(value);
				if (invalid) {
					hits.push({
						displayName,
						name: held === undefined ? slot[0].rawText : t('vba.phrase.runtimeValuesConversion.variableHoldsValueHere', { name: slot[0].rawText, value: JSON.stringify(held) }),
						target: target === 'date' ? 'Date' : target === 'boolean' ? 'Boolean' : t('vba.phrase.runtimeValuesConversion.aNumber'),
						span: at,
					});
				}
				continue;
			}
			// A number local known here reads the same way (issue #332).
			const heldNumber = slot.length === 1 && slot[0].kind === 'identifier' ? knownNumbers.get(slot[0].rawText.toLowerCase()) : undefined;
			const serial = DATE_SERIAL_READERS.has(name.toLowerCase()) && !heldOnly ? signedNumericLiteral(slot) ?? heldNumber : undefined;
			if (serial !== undefined && at && (serial >= 2958466 || serial <= -657435)) {
				hits.push({
					displayName,
					name: heldNumber !== undefined && signedNumericLiteral(slot) === undefined ? t('vba.phrase.runtimeValuesConversion.variableHoldsValueHere', { name: slot[0].rawText, value: serial }) : String(serial),
					target: t('vba.phrase.runtimeValuesConversion.dateSerialRange'),
					span: at,
				});
			}
		}
	}
	return hits;
}

/** The value of a lone numeric literal, optionally signed. */
function signedNumericLiteral(slot: readonly VbaToken[]): number | undefined {
	const toks = unwrapOuterParens(slot.filter((t) => t.kind !== 'comment' && t.kind !== 'newline'));
	const signed = toks.length === 2 && (toks[0].rawText === '-' || toks[0].rawText === '+');
	if (toks.length !== 1 && !signed) {
		return undefined;
	}
	const literal = toks[toks.length - 1];
	if (literal.kind !== 'integerLiteral' && literal.kind !== 'floatLiteral') {
		return undefined;
	}
	return numericLiteralGroupValue(toks);
}
