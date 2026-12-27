// Multi-argument runtime function relation checks and date range checks
// (Partition, financial functions, LBound/UBound, Switch, Join/Filter, DateAdd, DateSerial).

import {
	evaluateIntegerConstantExpression,
	type IntegerConstantLookup,
} from '../../constants/integerConstantExpression';
import type { VbaToken } from '../../lexer/tokenKinds';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { Span } from '../../parser/nodes';
import { foldKnownStringCalls, knownDate, parseDateLiteral, type KnownStringCallContext } from '../knownStringCalls';
import { bankersRound } from '../rules/shared';
import {
	namedArgumentSlot,
	normalizeType,
	stringLiteralValue,
	unwrapOuterParens,
} from '../typeInference';
import {
	matchParenFrom,
	tokenName,
	tokenText,
} from '../walker';
import { integerGroupValue, numericLiteralGroupValue } from './runtimeValuesStatements';
import { t } from '../../i18n';

/** A local's declared type, and its dimensions: 0 for a scalar, the count for a fixed array. */
export interface LocalDeclaration {
	asType: string;
	dimensions: number;
}

export interface RuntimeArgumentValueHit {
	displayName: string;
	parameterName: string;
	value: number | string;
	span: Span;
	/** 6 for Overflow; 5 otherwise. */
	error?: 6;
	/** The whole message, for a check that is not one argument's bound. */
	message?: string;
}

/** Functions argumentRelationHit judges, which have no single-argument bound. */
export const RELATION_FUNCTIONS: ReadonlyMap<string, string> = new Map(
	['Partition', 'Pmt', 'IPmt', 'PPmt', 'SLN', 'SYD', 'DDB', 'NPer', 'Rate', 'PV', 'LBound', 'UBound', 'Join', 'Filter', 'Switch']
		.map((canonical) => [canonical.toLowerCase(), canonical]),
);

/** A count DateAdd reads: it drops the fraction, so DateAdd("d", -0.6, #1/1/100#) runs. */
function truncated(value: number | undefined): number | undefined {
	return value === undefined ? undefined : Math.trunc(value);
}

/** A numeric argument's value: a signed literal, `a / b` of literals, or a constant expression. */
function numericSlotValue(
	source: string,
	span: Span,
	slot: readonly VbaToken[] | undefined,
	constants: IntegerConstantLookup,
): number | undefined {
	const toks = slot ? unwrapOuterParens(slot.filter((t) => t.kind !== 'comment' && t.kind !== 'newline')) : [];
	if (toks.length === 0 || namedArgumentSlot(toks)) {
		return undefined;
	}
	return numericLiteralGroupValue(toks) ?? integerGroupValue(source, span, toks, constants);
}

/**
 * Checks that read more than one argument, or an argument's kind rather than
 * its bound (issue #218, each measured in Excel 16.0):
 *
 *  - Partition(Number, Start, Stop, Interval) raises 5 when Start is below 0,
 *    Stop is not above Start, or Interval is below 1, each rounded half to
 *    even: Partition(5, 0, 10, 0.6) runs, 0.4 raises.
 *  - The financial functions raise 5: Pmt with NPer 0; IPmt and PPmt with NPer
 *    or Per not above 0, or Per a whole period past NPer (Per 10.5 of 10 runs,
 *    11 raises); SLN with Life 0; SYD and DDB with Life or Period not above 0,
 *    or Period past Life; DDB with Factor not above 0; NPer where its log has
 *    no value (Rate at or below -1, Rate and Pmt both 0, or a ratio not above
 *    0); Rate with NPer not above 0. PV with Rate -1 divides by zero, error 11.
 *    Whether Rate's iteration converges otherwise is not judged: Rate(10, 100,
 *    1000) raises and Rate(9, 100, 1000) returns -1.73.
 *  - LBound and UBound of Array(...) or Split(...), which have one dimension,
 *    raise 9 for any other Dimension.
 *  - Join and Filter given a string or number where the array goes raise 13.
 *  - Switch with an odd number of arguments raises 5 (issue #219).
 */
export function argumentRelationHit(
	source: string,
	span: Span,
	call: { displayName: string; slots: VbaToken[][] },
	constants: IntegerConstantLookup,
	declarationOf: (lower: string) => LocalDeclaration | undefined = () => undefined,
): RuntimeArgumentValueHit | undefined {
	const name = call.displayName.replace(/^VBA\./i, '').replace(/\$$/, '').toLowerCase();
	if (call.slots.some((slot) => namedArgumentSlot(slot))) {
		return undefined;
	}
	const value = (index: number): number | undefined => numericSlotValue(source, span, call.slots[index], constants);
	const slotSpan = (from: number, to = from): Span => {
		const first = call.slots[from].find((t) => t.kind !== 'comment' && t.kind !== 'newline')!;
		const last = [...call.slots[to]].reverse().find((t) => t.kind !== 'comment' && t.kind !== 'newline')!;
		return { start: span.start + first.start, end: span.start + last.end };
	};
	const hit = (message: string, at: Span, error = 5): RuntimeArgumentValueHit => ({
		displayName: call.displayName,
		parameterName: '',
		value: '',
		span: at,
		message: t('vba.diag.runtimeValues.thisWillRaiseRunTimeError', {
			message,
			error,
			type: error === 11
				? t('vba.vbeError.divisionByZero')
				: error === 9
					? t('vba.vbeError.subscriptOutOfRange')
					: error === 13
						? t('vba.vbeError.typeMismatch')
						: t('vba.vbeError.invalidProcedureCallOrArgument'),
		}),
	});
	const present = (count: number): boolean => call.slots.length >= count
		&& call.slots.slice(0, count).every((slot) => slot.some((t) => t.kind !== 'comment' && t.kind !== 'newline'));
	switch (name) {
		case 'partition': {
			if (!present(4)) {
				return undefined;
			}
			const [start, stop, interval] = [value(1), value(2), value(3)].map((v) => (v === undefined ? undefined : bankersRound(v)));
			if (start !== undefined && start < 0) {
				return hit(t('vba.diag.runtimeValues.partitionSStartIsItMust', { start }), slotSpan(1));
			}
			if (start !== undefined && stop !== undefined && stop <= start) {
				return hit(t('vba.diag.runtimeValues.partitionSStopIsNotAbove', { stop, start }), slotSpan(1, 2));
			}
			if (interval !== undefined && interval < 1) {
				return hit(t('vba.diag.runtimeValues.partitionSIntervalIsItMust', { interval }), slotSpan(3));
			}
			return undefined;
		}
		case 'pmt':
			return present(3) && value(1) === 0 ? hit(t('vba.diag.runtimeValues.pmtOver0PeriodsNper0'), slotSpan(1)) : undefined;
		case 'ipmt':
		case 'ppmt': {
			if (!present(4)) {
				return undefined;
			}
			const per = value(1);
			const nper = value(2);
			const label = call.displayName;
			if (nper !== undefined && nper <= 0) {
				return hit(t('vba.diag.runtimeValues.sNperIsItMustBe', { label, nper }), slotSpan(2));
			}
			if (per !== undefined && per <= 0) {
				return hit(t('vba.diag.runtimeValues.sPerIsItMustBe', { label, per }), slotSpan(1));
			}
			if (per !== undefined && nper !== undefined && per >= nper + 1) {
				return hit(t('vba.diag.runtimeValues.sPerIsPastTheLast', { label, per, nper }), slotSpan(1));
			}
			return undefined;
		}
		case 'sln':
			return present(3) && value(2) === 0 ? hit(t('vba.diag.runtimeValues.slnOverALifeOf0'), slotSpan(2)) : undefined;
		case 'syd':
		case 'ddb': {
			if (!present(4)) {
				return undefined;
			}
			const life = value(2);
			const period = value(3);
			const label = call.displayName;
			if (life !== undefined && life <= 0) {
				return hit(t('vba.diag.runtimeValues.sLifeIsItMustBe', { label, life }), slotSpan(2));
			}
			if (period !== undefined && period <= 0) {
				return hit(t('vba.diag.runtimeValues.sPeriodIsItMustBe', { label, period }), slotSpan(3));
			}
			if (period !== undefined && life !== undefined && period > life) {
				return hit(t('vba.diag.runtimeValues.sPeriodIsPastItsLife', { label, period, life }), slotSpan(3));
			}
			if (name === 'ddb' && present(5)) {
				const factor = value(4);
				if (factor !== undefined && factor <= 0) {
					return hit(t('vba.diag.runtimeValues.ddbSFactorIsItMust', { factor }), slotSpan(4));
				}
			}
			return undefined;
		}
		case 'nper': {
			if (!present(3) || call.slots.length > 5) {
				return undefined;
			}
			const [rate, pmt, pv] = [value(0), value(1), value(2)];
			const fv = call.slots.length >= 4 && call.slots[3].length > 0 ? value(3) : 0;
			const type = call.slots.length >= 5 && call.slots[4].length > 0 ? value(4) : 0;
			if (rate === undefined || pmt === undefined || pv === undefined || fv === undefined || type === undefined) {
				return undefined;
			}
			if (rate === 0) {
				return pmt === 0 ? hit(t('vba.diag.runtimeValues.nperWithARateAndA'), slotSpan(0, 1)) : undefined;
			}
			if (rate <= -1) {
				return hit(t('vba.diag.runtimeValues.nperSRateIsTheLogarithm', { rate }), slotSpan(0));
			}
			const a = pmt * (1 + rate * (type !== 0 ? 1 : 0)) / rate;
			const ratio = (a - fv) / (a + pv);
			return Number.isFinite(ratio) && ratio > 0
				? undefined
				: hit(t('vba.diag.runtimeValues.noNumberOfPeriodsBringsThese'), slotSpan(0, Math.min(call.slots.length, 5) - 1));
		}
		case 'rate': {
			const nper = present(3) ? value(0) : undefined;
			return nper !== undefined && Number.isInteger(nper) && nper <= 0
				? hit(t('vba.diag.runtimeValues.rateSNperIsItMust', { nper }), slotSpan(0))
				: undefined;
		}
		case 'pv': {
			if (!present(3)) {
				return undefined;
			}
			const [rate, nper] = [value(0), value(1)];
			return rate === -1 && nper !== undefined && nper > 0
				? hit(t('vba.diag.runtimeValues.pvWithARateOf1'), slotSpan(0), 11)
				: undefined;
		}
		case 'lbound':
		case 'ubound': {
			if (call.slots.length !== 2 || !present(2)) {
				return undefined;
			}
			const array = call.slots[0].filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
			const callee = tokenName(array[0])?.toLowerCase();
			const oneDimension = (callee === 'array' || callee === 'split') && array[1]?.rawText === '(' && matchParenFrom(array, 1) === array.length - 1;
			const dimension = value(1);
			return oneDimension && dimension !== undefined && bankersRound(dimension) !== 1
				? hit(t('vba.diag.runtimeValues.sDimensionIsButHasOne', { displayName: call.displayName, dimension, token: array[0].rawText }), slotSpan(1), 9)
				: undefined;
		}
		case 'switch':
			// Switch takes condition-value pairs; an odd count compiles and
			// raises 5 whatever the conditions are (issue #219).
			return call.slots.length % 2 === 1
				? hit(t('vba.diag.runtimeValues.switchTakesItsArgumentsInPairs', { count: call.slots.length }), slotSpan(0, call.slots.length - 1))
				: undefined;
		case 'join':
		case 'filter': {
			// Join needs only its array (issue #239): `Join(5)`, `Join(Null)`
			// and Join of a Long or String local raise 13, as Filter of one
			// does (issue #242).
			const join = name === 'join';
			if (!present(join ? 1 : 2)) {
				return undefined;
			}
			const first = call.slots[0].filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
			const scalar = first.length === 1 && (first[0].kind === 'stringLiteral' || first[0].kind === 'integerLiteral' || first[0].kind === 'floatLiteral'
				|| (join && (first[0].kind === 'dateLiteral' || ['null', 'true', 'false'].includes(tokenText(first[0])))));
			if (scalar) {
				return hit(t('vba.diag.runtimeValues.takesAnArrayButIsNot', { displayName: call.displayName, token: first[0].rawText }), slotSpan(0), 13);
			}
			const declared = first.length === 1 && first[0].kind === 'identifier' ? declarationOf(first[0].rawText.toLowerCase()) : undefined;
			if (!declared) {
				return undefined;
			}
			if (declared.dimensions === 0) {
				return hit(t('vba.diag.runtimeValues.takesAnArrayButIsDeclared', { displayName: call.displayName, token: first[0].rawText, asType: declared.asType }), slotSpan(0), 13);
			}
			// Join reads one dimension of Strings or Variants: an array of Long,
			// or of two dimensions, raises 5 (measured in Excel 16.0).
			// Filter refuses the same arrays with 13 (issue #242).
			const verb = join ? t('vba.phrase.runtimeValuesRelations.verbJoins') : t('vba.phrase.runtimeValuesRelations.verbFilters');
			const error = join ? 5 : 13;
			if (declared.dimensions > 1) {
				return hit(t('vba.diag.runtimeValues.anArrayOfOneDimensionBut', { displayName: call.displayName, verb, token: first[0].rawText, dimensions: declared.dimensions }), slotSpan(0), error);
			}
			const element = normalizeType(declared.asType);
			return element !== 'string' && element !== 'variant'
				? hit(t('vba.diag.runtimeValues.stringsOrVariantsButIsAn', { displayName: call.displayName, verb, token: first[0].rawText, asType: declared.asType }), slotSpan(0), error)
				: undefined;
		}
		default:
			return undefined;
	}
}

/**
 * `DateAdd("d", 1, #12/31/9999#)` and `DateAdd("yyyy", -1, #1/1/100#)`:
 * adding to a date past the last date VBA has (December 31, 9999) or before
 * the first (January 1, 100) raises error 5 (issues #118 and #262, measured
 * in Excel 16.0 for every interval). The date is a literal or a DateSerial
 * of literals from year 100 on; the count is a whole number. Months,
 * quarters and years keep the day where the month has it, so only the month
 * they reach decides.
 */
export function dateAddPastMaximum(
	source: string,
	span: Span,
	call: { displayName: string; slots: VbaToken[][] },
	constants: IntegerConstantLookup,
	stringCalls?: KnownStringCallContext,
): RuntimeArgumentValueHit | undefined {
	if (call.displayName !== 'DateAdd' || call.slots.length < 3) {
		return undefined;
	}
	const [intervalSlot, numberSlot, dateSlot] = call.slots.map((slot) => unwrapOuterParens(slot.filter((t) => t.kind !== 'comment')));
	if (intervalSlot.length !== 1 || intervalSlot[0].kind !== 'stringLiteral' || dateSlot.length === 0) {
		return undefined;
	}
	const interval = stringLiteralValue(intervalSlot[0].rawText).toLowerCase();
	// A count or a date another call gives: `Year(#6/15/5000#)`,
	// `DateValue("12/31/9999")` (issue #510, measured in Excel 16.0).
	const folded = stringCalls && numberSlot.length > 0 ? foldKnownStringCalls(numberSlot, stringCalls) : undefined;
	const count = folded !== undefined
		? evaluateIntegerConstantExpression(folded, constants)
		: integerGroupValue(source, span, numberSlot, constants) ?? truncated(numericLiteralGroupValue(numberSlot));
	if (count === undefined || count === 0) {
		return undefined;
	}
	// The count is held as a Long: outside [-2147483648, 2147483647] overflows
	// (issue #332, measured in Excel 16.0).
	if (count < -2147483648 || count > 2147483647) {
		const first = numberSlot[0];
		const last = numberSlot[numberSlot.length - 1];
		return {
			displayName: 'DateAdd',
			parameterName: 'Number',
			value: String(count),
			message: t('vba.diag.runtimeValues.dateaddCountsItsIntervalsInA', { text: source.slice(span.start + first.start, span.start + last.end) }),
			span: { start: span.start + first.start, end: span.start + last.end },
			error: 6,
		};
	}
	const date = dateSlot.length === 1 && dateSlot[0].kind === 'dateLiteral'
		? parseDateLiteral(dateSlot[0].rawText)
		: dateSerialOfLiterals(source, span, dateSlot, constants) ?? knownDate(dateSlot, (group) => integerGroupValue(source, span, group, constants), stringCalls?.dateOf);
	if (!date) {
		return undefined;
	}
	const MS_PER_DAY = 86400000;
	const units: Readonly<Record<string, number>> = { d: MS_PER_DAY, y: MS_PER_DAY, w: MS_PER_DAY, ww: 7 * MS_PER_DAY, h: 3600000, n: 60000, s: 1000 };
	const months: Readonly<Record<string, number>> = { m: 1, q: 3, yyyy: 12 };
	let past: 'pastMax' | 'beforeMin' | undefined;
	if (units[interval] !== undefined) {
		const result = date.getTime() + count * units[interval];
		past = result >= Date.UTC(10000, 0, 1) ? 'pastMax' : result < Date.UTC(100, 0, 1) ? 'beforeMin' : undefined;
	} else if (months[interval] !== undefined) {
		// The months are counted in a Long that wraps: DateAdd("yyyy",
		// 2147483647, #1/1/2000#) gives 1/1/1999 (issue #332, measured).
		const month = date.getUTCFullYear() * 12 + date.getUTCMonth() + (((count * months[interval]) % 2 ** 32) + 2 ** 32 + 2 ** 31) % 2 ** 32 - 2 ** 31;
		past = month > 9999 * 12 + 11 ? 'pastMax' : month < 100 * 12 ? 'beforeMin' : undefined;
	}
	if (!past) {
		return undefined;
	}
	const first = dateSlot[0];
	const last = dateSlot[dateSlot.length - 1];
	const dateText = source.slice(span.start + first.start, span.start + last.end);
	return {
		displayName: 'DateAdd',
		parameterName: 'Date',
		value: past === 'pastMax'
			? t('vba.phrase.runtimeValuesRelations.dateAddCarryPastMax', { date: dateText, count, interval })
			: t('vba.phrase.runtimeValuesRelations.dateAddCarryBeforeMin', { date: dateText, count, interval }),
		span: { start: span.start + first.start, end: span.start + last.end },
	};
}

/** `DateSerial(y, m, d)` of integer literals, year 100 or later, as a UTC date. */
function dateSerialOfLiterals(source: string, span: Span, toks: readonly VbaToken[], constants: IntegerConstantLookup): Date | undefined {
	let index = 0;
	if (tokenText(toks[0]) === 'vba' && toks[1]?.rawText === '.') {
		index = 2;
	}
	if (tokenText(toks[index]) !== 'dateserial' || toks[index + 1]?.rawText !== '(' || matchParenFrom(toks, index + 1) !== toks.length - 1) {
		return undefined;
	}
	const parts = splitTopLevelTokenGroups(toks.slice(index + 2, toks.length - 1), 0, ',').map((group) => integerGroupValue(source, span, group, constants));
	if (parts.length !== 3 || parts.some((part) => part === undefined || part < -32768 || part > 32767)) {
		return undefined;
	}
	const [year, month, day] = parts as number[];
	if (year < 100) {
		return undefined; // read as 19xx or 20xx
	}
	const date = new Date(0);
	date.setUTCFullYear(year, month - 1, 1);
	date.setUTCDate(day);
	return date;
}

/**
 * `DateSerial(9999, 13, 1)`: the month and day carry into the year, and a
 * date past December 31, 9999 raises error 5 (issue #189, measured in Excel
 * 16.0). The year alone decides nothing: DateSerial(10000, 0, 1) runs and is
 * December 1, 9999. A year from 0 to 99, after the month carries, is read as
 * 19xx or 20xx, and is judged only where both readings agree.
 */
export function dateSerialPastMaximum(
	source: string,
	span: Span,
	call: { displayName: string; slots: VbaToken[][] },
	constants: IntegerConstantLookup,
): RuntimeArgumentValueHit | undefined {
	if (call.displayName.replace(/^VBA\./i, '').toLowerCase() !== 'dateserial' || call.slots.length !== 3) {
		return undefined;
	}
	const [year, month, day] = call.slots.map((slot) => {
		const toks = slot.filter((t) => t.kind !== 'comment');
		return toks.length === 0 ? undefined : integerGroupValue(source, span, toks, constants);
	});
	if (year === undefined || month === undefined || day === undefined) {
		return undefined;
	}
	// A part past the Integer range overflows first (issue #218).
	if ([year, month, day].some((part) => part < -32768 || part > 32767)) {
		return undefined;
	}
	// VBA carries the month into the year first, then reads the year: 0 to
	// 99 as 19xx or 20xx by the system's cut, below 0 counted from 2000. A
	// year past 9999 then raises 5 before the day is added; otherwise the
	// day carries from the first of the month, and the date must fall from
	// January 1, 100 to December 31, 9999. DateSerial(100, 0, 1) is year 99,
	// December, and runs; DateSerial(9999, 13, 0) raises 5 (issues #559 and
	// #604, measured in Excel 16.0 over a 1,716-call grid).
	const carried = year + Math.floor((month - 1) / 12);
	const monthIndex = (((month - 1) % 12) + 12) % 12;
	let before = false;
	if (carried <= 9999) {
		const readings = carried < 0 ? [carried + 2000] : carried < 100 ? [carried + 1900, carried + 2000] : [carried];
		const outside = readings.map((reading) => {
			const date = new Date(0);
			date.setUTCFullYear(reading, monthIndex, 1);
			date.setUTCDate(day);
			const early = date.getUTCFullYear() < 100;
			return { early, outside: early || date.getUTCFullYear() > 9999 };
		});
		// A two-digit year is judged only where both readings agree.
		if (!outside.every((reading) => reading.outside)) {
			return undefined;
		}
		before = outside[0].early;
	}
	const first = call.slots[0].find((t) => t.kind !== 'comment')!;
	const last = [...call.slots[2]].reverse().find((t) => t.kind !== 'comment')!;
	return {
		displayName: call.displayName,
		parameterName: 'Year',
		value: before
			? t('vba.phrase.runtimeValuesRelations.dateSerialBeforeMin', { year, month, day })
			: t('vba.phrase.runtimeValuesRelations.dateSerialPastMax', { year, month, day }),
		span: { start: span.start + first.start, end: span.start + last.end },
	};
}
