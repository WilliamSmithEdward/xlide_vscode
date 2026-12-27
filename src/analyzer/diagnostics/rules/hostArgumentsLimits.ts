// Host argument limits, Word/Excel named-argument rules, and insertion position checks (issues #204, #244, #245, #308, #309, #311, #610).

import { columnToIndex as columnNumber, MAX_ROW as EXCEL_MAX_ROW, MAX_COLUMN as EXCEL_MAX_COLUMN } from '../../../vba/excelAddress';
import { resolveReceiverTypeAt, type MemberCompletionContext } from '../../completion/memberAccess';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { Span } from '../../parser/nodes';
import type { PushFn } from '../analysisContext';
import {
	matchParenFrom,
	tokenName,
	tokenText,
} from '../walker';
import { WORD_BUILTIN_STYLES } from '../../host/wordBuiltinStyles';
import {
	argSpan,
	firstExecutableTokenIndexOfMemberCall,
	literalRangeAt,
	literalRangeReceiver,
	receiverStart,
	splitTopLevel,
	type HostCallee,
} from './hostArgumentsExcel';
import { t } from '../../i18n';

/**
 * Counts a host method refuses (issue #204, measured in Excel and Word 16.0):
 * `Worksheets.Add Count:=0` raises 1004, and Word's Tables.Add takes 1 to
 * 32767 rows and 1 to 63 columns (5148). Each argument is found by name or
 * by position.
 */
const ARGUMENT_LIMITS: ReadonlyArray<{
	receivers: readonly string[];
	member: string;
	parameter: string;
	position: number;
	runs: () => string;
	refused: ReadonlyArray<{ from?: number; to?: number }>;
	error: { number: string; text: () => string };
}> = [
	{
		receivers: ['Excel.Sheets', 'Excel.Worksheets'], member: 'add', parameter: 'Count', position: 2, runs: () => t('vba.phrase.hostArgumentsLimits.runsOneOrMore'),
		refused: [{ to: 0 }], error: { number: '1004', text: () => t('vba.phrase.hostArgumentsLimits.errMethodAddSheetsFailed') },
	},
	// Enum arguments (issue #244), swept from -100 to 999 in Excel 16.0 as
	// hostPropertyValues.ts's enum properties were.
	{
		receivers: ['Excel.Range'], member: 'borders', parameter: 'Index', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 12, constant: 'xlBordersIndex' }),
		refused: [{ from: -100, to: 0 }, { from: 13, to: 999 }], error: { number: '1004', text: () => t('vba.phrase.hostArgumentsLimits.errUnableGetItemBorders') },
	},
	{
		receivers: ['Excel.Range'], member: 'end', parameter: 'Direction', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 4, constant: 'xlDirection' }),
		refused: [{ from: -100, to: 0 }, { from: 5, to: 999 }], error: { number: '1004', text: () => t('vba.vbeError.applicationDefinedOrObjectDefinedError') },
	},
	{
		receivers: ['Excel.Range'], member: 'specialcells', parameter: 'Type', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsAnConstant', { constant: 'xlCellType' }),
		refused: [{ from: -100, to: 0 }, { from: 13, to: 13 }, { from: 17, to: 999 }], error: { number: '1004', text: () => t('vba.vbeError.applicationDefinedOrObjectDefinedError') },
	},
	{
		receivers: ['Excel.Range'], member: 'sort', parameter: 'Order1', position: 1, runs: () => t('vba.phrase.hostArgumentsLimits.runsSortOrder'),
		refused: [{ from: -100, to: 0 }, { from: 3, to: 999 }], error: { number: '1004', text: () => t('vba.vbeError.applicationDefinedOrObjectDefinedError') },
	},
	{
		receivers: ['Excel.Range'], member: 'pastespecial', parameter: 'Paste', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsAnConstant', { constant: 'xlPasteType' }),
		refused: [{ from: -100, to: 0 }, { from: 9, to: 10 }, { from: 15, to: 999 }], error: { number: '1004', text: () => t('vba.vbeError.applicationDefinedOrObjectDefinedError') },
	},
	{
		receivers: ['Excel.Range'], member: 'insert', parameter: 'Shift', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 4, constant: 'xlInsertShiftDirection' }),
		refused: [{ from: -100, to: 0 }, { from: 5, to: 999 }], error: { number: '1004', text: () => t('vba.vbeError.applicationDefinedOrObjectDefinedError') },
	},
	{
		receivers: ['Excel.Range'], member: 'delete', parameter: 'Shift', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 1, max: 4, constant: 'xlDeleteShiftDirection' }),
		refused: [{ from: -100, to: 0 }, { from: 5, to: 999 }], error: { number: '1004', text: () => t('vba.vbeError.applicationDefinedOrObjectDefinedError') },
	},
	{
		receivers: ['Excel.Range'], member: 'autofill', parameter: 'Type', position: 1, runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeOrConstant', { min: 0, max: 12, constant: 'xlAutoFillType' }),
		refused: [{ from: -100, to: -1 }, { from: 13, to: 999 }], error: { number: '1004', text: () => t('vba.vbeError.applicationDefinedOrObjectDefinedError') },
	},
	// Word and PowerPoint (issue #245), swept from -100 to 999 in 16.0.
	{
		receivers: ['Word.Selection'], member: 'moveright', parameter: 'Unit', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsMoveRightUnit'),
		refused: [{ from: -100, to: 0 }, { from: 4, to: 11 }, { from: 13, to: 15 }, { from: 17, to: 999 }], error: { number: '4120', text: () => t('vba.vbeError.badParameter') },
	},
	{
		receivers: ['Word.Selection'], member: 'collapse', parameter: 'Direction', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsCollapseDirection'),
		refused: [{ from: -100, to: -1 }, { from: 2, to: 999 }], error: { number: '4120', text: () => t('vba.vbeError.badParameter') },
	},
	{
		receivers: ['Word.Selection'], member: 'insertbreak', parameter: 'Type', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsBreakType'),
		refused: [{ from: -100, to: -1 }, { from: 12, to: 999 }], error: { number: '9118', text: () => t('vba.phrase.hostArgumentsLimits.errParamValueOutOfAcceptableRange') },
	},
	{
		receivers: ['PowerPoint.Shapes'], member: 'addshape', parameter: 'Type', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeAnConstant', { min: 1, max: 183, constant: 'msoAutoShapeType' }),
		refused: [{ from: -100, to: 0 }, { from: 184, to: 999 }], error: { number: '-2147024809', text: () => t('vba.vbeError.specifiedValueOutOfRange') },
	},
	{
		receivers: ['PowerPoint.Slides'], member: 'add', parameter: 'Layout', position: 1, runs: () => t('vba.phrase.hostArgumentsLimits.runsSlideLayout'),
		refused: [{ from: -100, to: 0 }, { from: 37, to: 999 }], error: { number: '-2147024809', text: () => t('vba.phrase.hostArgumentsLimits.errInvalidEnumValue') },
	},
	{
		receivers: ['PowerPoint.Shapes'], member: 'addtable', parameter: 'NumRows', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 1, max: 75 }),
		refused: [{ from: -100, to: 0 }, { from: 76, to: 999 }], error: { number: '-2147188160', text: () => t('vba.phrase.hostArguments.integerOutOfRange') },
	},
	{
		receivers: ['PowerPoint.Shapes'], member: 'addtable', parameter: 'NumColumns', position: 1, runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 1, max: 75 }),
		refused: [{ from: -100, to: 0 }, { from: 76, to: 999 }], error: { number: '-2147188160', text: () => t('vba.phrase.hostArguments.integerOutOfRange') },
	},
	{
		receivers: ['PowerPoint.Slides'], member: 'range', parameter: 'Index', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsOneOrMore'),
		refused: [{ from: -100, to: 0 }], error: { number: '-2147188160', text: () => t('vba.phrase.hostArgumentsLimits.errInvalidRequest') },
	},
	// Issue #311, measured in PowerPoint 16.0.
	{
		receivers: ['PowerPoint.Shapes'], member: 'addtextbox', parameter: 'Width', position: 3, runs: () => t('vba.phrase.hostArgumentsLimits.runsZeroOrMore'),
		refused: [{ to: -1 }], error: { number: '-2147024809', text: () => t('vba.vbeError.specifiedValueOutOfRange') },
	},
	{
		receivers: ['PowerPoint.Shapes'], member: 'addtextbox', parameter: 'Height', position: 4, runs: () => t('vba.phrase.hostArgumentsLimits.runsZeroOrMore'),
		refused: [{ to: -1 }], error: { number: '-2147024809', text: () => t('vba.vbeError.specifiedValueOutOfRange') },
	},
	{
		receivers: ['PowerPoint.Slide', 'PowerPoint.SlideRange'], member: 'moveto', parameter: 'ToPos', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsOneOrMore'),
		refused: [{ to: 0 }], error: { number: '-2147188160', text: () => t('vba.phrase.hostArguments.integerOutOfRange') },
	},
	// Issue #610, measured in PowerPoint 16.0: orientations 1 and 6 run, 0,
	// -2 (mixed), 7 and 9 do not; a width or height of 0 runs.
	{
		receivers: ['PowerPoint.Shapes'], member: 'addtextbox', parameter: 'Orientation', position: 0, runs: () => t('vba.phrase.hostArgumentsLimits.runsRangeAnConstant', { min: 1, max: 6, constant: 'msoTextOrientation' }),
		refused: [{ to: 0 }, { from: 7 }], error: { number: '-2147024809', text: () => t('vba.vbeError.specifiedValueOutOfRange') },
	},
	{
		receivers: ['PowerPoint.Shapes'], member: 'addshape', parameter: 'Width', position: 3, runs: () => t('vba.phrase.hostArgumentsLimits.runsZeroOrMore'),
		refused: [{ to: -1 }], error: { number: '-2147024809', text: () => t('vba.vbeError.specifiedValueOutOfRange') },
	},
	{
		receivers: ['PowerPoint.Shapes'], member: 'addshape', parameter: 'Height', position: 4, runs: () => t('vba.phrase.hostArgumentsLimits.runsZeroOrMore'),
		refused: [{ to: -1 }], error: { number: '-2147024809', text: () => t('vba.vbeError.specifiedValueOutOfRange') },
	},
	{
		receivers: ['Word.Tables'], member: 'add', parameter: 'NumRows', position: 1, runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 1, max: 32767 }),
		refused: [{ to: 0 }, { from: 32768 }], error: { number: '5148', text: () => t('vba.phrase.hostArgumentsLimits.errNumberMustBeBetween', { min: 1, max: 32767 }) },
	},
	{
		receivers: ['Word.Tables'], member: 'add', parameter: 'NumColumns', position: 2, runs: () => t('vba.phrase.hostArgumentsLimits.runsMinToMax', { min: 1, max: 63 }),
		refused: [{ to: 0 }, { from: 64 }], error: { number: '5148', text: () => t('vba.phrase.hostArgumentsLimits.errNumberMustBeBetween', { min: 1, max: 63 }) },
	},
];

export function checkArgumentLimits(
	span: Span,
	callee: HostCallee,
	valueOf: (arg: readonly VbaToken[]) => number | undefined,
	push: PushFn,
): void {
	const lower = callee.name.toLowerCase();
	for (const limit of ARGUMENT_LIMITS) {
		if (limit.member !== lower || !limit.receivers.includes(callee.receiver)) {
			continue;
		}
		const arg = argumentByNameOrPosition(callee.args, limit.parameter, limit.position);
		const value = arg && arg.length > 0 ? valueOf(arg) : undefined;
		if (value === undefined || !limit.refused.some((range) => (range.from === undefined || value >= range.from) && (range.to === undefined || value <= range.to))) {
			continue;
		}
		push(
			'hostArgumentOutOfRange',
			t('vba.diag.hostArguments.takesIsOutsideThatThisWill', { text: callee.receiver.slice(callee.receiver.indexOf('.') + 1), name: callee.name, parameter: limit.parameter, runs: limit.runs(), value, number: limit.error.number, token: limit.error.text() }),
			argSpan(span, arg!),
		);
	}
}

/**
 * Names Word refuses (issue #311, measured in Word 16.0): a bookmark name
 * that is empty, starts with a digit, or holds anything but letters, digits
 * and underscores (5828), and an empty style name (5167). A bookmark name
 * past 40 letters is shortened, not refused. Issue #610 adds a style name of
 * blanks (5167) and a built-in style's name in any case (5173), and an empty
 * Variables name (-2147467259).
 */
export function checkWordNames(
	span: Span,
	callee: HostCallee,
	stringOf: (arg: readonly VbaToken[]) => string | undefined,
	push: PushFn,
): void {
	if (callee.name.toLowerCase() !== 'add') {
		return;
	}
	const arg = argumentByNameOrPosition(callee.args, 'Name', 0);
	const name = arg?.length ? stringOf(arg) : undefined;
	if (name === undefined) {
		return;
	}
	if (callee.receiver === 'Word.Bookmarks') {
		const why = name === ''
			? t('vba.phrase.hostArgumentsLimits.bookmarkIsEmpty')
			: /^\d/.test(name)
				? t('vba.phrase.hostArgumentsLimits.startsWithDigit')
				: /[^\p{L}\p{N}_]/u.test(name)
					? t('vba.phrase.hostArgumentsLimits.bookmarkInvalidChar')
					: undefined;
		if (why) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.theBookmarkNameABookmarkName', { name, why }), argSpan(span, arg!));
		}
	} else if (callee.receiver === 'Word.Styles' && name.trim() === '') {
		push('hostArgumentOutOfRange', t('vba.diag.hostArguments.aStyleNeedsANameAnd', { name }), argSpan(span, arg!));
	} else if (callee.receiver === 'Word.Styles' && WORD_BUILTIN_STYLES.has(name.toLowerCase())) {
		push('hostArgumentOutOfRange', t('vba.diag.hostArguments.isTheNameOfABuilt', { name }), argSpan(span, arg!));
	} else if (callee.receiver === 'Word.Variables' && name === '') {
		push('hostArgumentOutOfRange', t('vba.diag.hostArguments.aDocumentVariableNeedsAName'), argSpan(span, arg!));
	}
}

/**
 * Excel methods whose 1004 the arguments prove (issue #308, measured in
 * Excel 16.0): AutoFill into a range that does not hold its source, a Sort
 * of several cells keyed on a column outside them, and Names.Add of a name
 * Excel cannot hold.
 */
export function checkExcelMethodArguments(
	span: Span,
	toks: readonly VbaToken[],
	callee: HostCallee,
	stringOf: (arg: readonly VbaToken[]) => string | undefined,
	push: PushFn,
): void {
	const lower = callee.name.toLowerCase();
	const given = (name: string, position: number): VbaToken[] | undefined => {
		const arg = argumentByNameOrPosition(callee.args, name, position);
		return arg && arg.length > 0 ? arg : undefined;
	};
	if (callee.receiver === 'Excel.Range' && lower === 'autofill') {
		const from = literalRangeReceiver(toks, callee.nameIndex - 1);
		const destination = given('Destination', 0);
		const to = destination ? literalRangeArgument(destination) : undefined;
		const holds = from && to && to.row <= from.row && to.column <= from.column && to.row + to.rows >= from.row + from.rows && to.column + to.width >= from.column + from.width;
		const same = holds && to.rows === from.rows && to.width === from.width;
		if (from && to && (!holds || same)) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.autofillFillsFromIntoWhichThe', { from: from.text, to: to.text, arg: same ? t('vba.phrase.hostArgumentsLimits.isSourceItself') : t('vba.phrase.hostArgumentsLimits.doesNotTakeItIn') }), argSpan(span, destination!));
		}
		return;
	}
	if (callee.receiver === 'Excel.Range' && lower === 'sort' && !given('Orientation', 10)) {
		const block = literalRangeReceiver(toks, callee.nameIndex - 1);
		if (!block || (block.rows === 1 && block.width === 1)) {
			return; // one cell sorts its current region, which the data decides
		}
		for (const [name, position] of [['Key1', 0], ['Key2', 2], ['Key3', 5]] as const) {
			const key = given(name, position);
			const at = key ? literalRangeArgument(key) : undefined;
			if (at && (at.column + at.width <= block.column || at.column >= block.column + block.width)) {
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.liesOutsideTheColumnsOfWhich', { name, at: at.text, block: block.text }), argSpan(span, key!));
				return;
			}
		}
		return;
	}
	if (callee.receiver === 'Excel.Names' && lower === 'add') {
		const arg = given('Name', 0);
		const name = arg ? stringOf(arg) : undefined;
		const why = name === undefined ? undefined : refusedName(name);
		if (why) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.soExcelHoldsNoNameOf', { name, why }), argSpan(span, arg!));
		}
	}
}

/**
 * Why Excel refuses a name, where it is plain (issue #308, measured in
 * Excel 16.0): a space, a digit first, or the spelling of a cell, A1 or
 * R1C1. A0, XFE1 and A1048577 are names it accepts.
 */
function refusedName(name: string): string | undefined {
	if (/\s/.test(name)) {
		return t('vba.phrase.hostArgumentsLimits.holdsSpace');
	}
	if (/^\d/.test(name)) {
		return t('vba.phrase.hostArgumentsLimits.startsWithDigit');
	}
	const cell = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(name);
	if (cell && columnNumber(cell[1]) <= EXCEL_MAX_COLUMN && Number(cell[2]) >= 1 && Number(cell[2]) <= EXCEL_MAX_ROW) {
		return t('vba.phrase.hostArgumentsLimits.isCellAddress');
	}
	if (/^[Rr]\d+[Cc]\d+$/.test(name)) {
		return t('vba.phrase.hostArgumentsLimits.isR1C1Address');
	}
	return undefined;
}

/** `Range("B1:B3")` as a whole argument: its top-left cell and its size. */
function literalRangeArgument(arg: readonly VbaToken[]): { row: number; column: number; rows: number; width: number; text: string } | undefined {
	const toks = arg.filter((tok) => tok.kind !== 'comment');
	return toks.length === 4 ? literalRangeAt(toks, 0) : undefined;
}

const BEFORE_AND_AFTER_TYPES: ReadonlySet<string> = new Set(['Excel.Sheets', 'Excel.Worksheets', 'Excel.Charts', 'Excel.Worksheet', 'Excel.Chart']);

/**
 * `Worksheets.Add Before:=..., After:=...` and Move or Copy of a sheet
 * given both: the sheet goes before one or after one, never both (issue
 * #308, measured in Excel 16.0: 1004).
 */
export function checkBeforeAndAfter(source: string, span: Span, toks: readonly VbaToken[], memberCtx: MemberCompletionContext, push: PushFn): void {
	for (let i = 1; i < toks.length; i++) {
		const lower = tokenText(toks[i]);
		if (toks[i - 1].rawText !== '.' || (lower !== 'add' && lower !== 'move' && lower !== 'copy')) {
			continue;
		}
		const open = toks[i + 1]?.rawText === '(' ? i + 1 : -1;
		const close = open > 0 ? matchParenFrom(toks, open) : toks.length;
		if (open < 0 && i !== firstExecutableTokenIndexOfMemberCall(toks, i)) {
			continue;
		}
		const args = close > (open > 0 ? open + 1 : i + 1) ? splitTopLevel(toks.slice(open > 0 ? open + 1 : i + 1, close)) : [];
		const before = argumentByNameOrPosition(args, 'Before', 0);
		const after = argumentByNameOrPosition(args, 'After', 1);
		if (!before?.length || !after?.length) {
			continue;
		}
		const parts = (resolveReceiverTypeAt(source, span.start + toks[i - 1].end, memberCtx) ?? '').replace(/^union:/, '').split('|');
		if (parts.every((part) => BEFORE_AND_AFTER_TYPES.has(part))) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.takesBeforeOrAfterNotBoth', { token: toks[i].rawText }), { start: span.start + toks[i].start, end: span.start + toks[close === toks.length ? close - 1 : close].end });
		}
	}
}

/**
 * Methods that insert at a position from 1 to Count + 1 (issue #309,
 * measured in Excel and PowerPoint 16.0): 0 and below, and Count + 2 or
 * more written against the collection's own Count, are refused.
 */
const INSERTIONS: ReadonlyArray<{ receiver: string; member: string; parameter: string; noun: () => string; error: { number: string; text: () => string } }> = [
	{ receiver: 'PowerPoint.Slides', member: 'add', parameter: 'Index', noun: () => t('vba.phrase.hostArgumentsLimits.nounSlide'), error: { number: '-2147188160', text: () => t('vba.phrase.hostArguments.integerOutOfRange') } },
	{ receiver: 'PowerPoint.Slides', member: 'addslide', parameter: 'Index', noun: () => t('vba.phrase.hostArgumentsLimits.nounSlide'), error: { number: '-2147188160', text: () => t('vba.phrase.hostArguments.integerOutOfRange') } },
	{ receiver: 'Excel.ListRows', member: 'add', parameter: 'Position', noun: () => t('vba.phrase.hostArgumentsLimits.nounRow'), error: { number: '9', text: () => t('vba.vbeError.subscriptOutOfRange') } },
	{ receiver: 'Excel.ListColumns', member: 'add', parameter: 'Position', noun: () => t('vba.phrase.hostArgumentsLimits.nounColumn'), error: { number: '9', text: () => t('vba.vbeError.subscriptOutOfRange') } },
];

export function checkInsertionPosition(
	span: Span,
	toks: readonly VbaToken[],
	callee: HostCallee,
	valueOf: (arg: readonly VbaToken[]) => number | undefined,
	push: PushFn,
): void {
	const lower = callee.name.toLowerCase();
	const insertion = INSERTIONS.find((entry) => entry.member === lower && entry.receiver === callee.receiver);
	const arg = insertion ? argumentByNameOrPosition(callee.args, insertion.parameter, 0) : undefined;
	if (!insertion || !arg?.length) {
		return;
	}
	const value = valueOf(arg);
	const chain = chainText(toks, receiverStart(toks, callee.nameIndex), callee.nameIndex - 2);
	const past = chain ? countOffset(arg, chain) : undefined;
	const shown = value !== undefined && value < 1 ? `${value}` : past !== undefined && past >= 2 ? `${chain}.Count + ${past}` : undefined;
	if (shown) {
		const type = callee.receiver.slice(callee.receiver.indexOf('.') + 1);
		push(
			'hostArgumentOutOfRange',
			t('vba.diag.hostArguments.putsTheNewAtFrom1', { type, name: callee.name, noun: insertion.noun(), parameter: insertion.parameter, shown, number: insertion.error.number, token: insertion.error.text() }),
			argSpan(span, arg),
		);
	}
}

/** The text of `toks[from..to]` when it is names and dots only: `d.Paragraphs`. */
export function chainText(toks: readonly VbaToken[], from: number, to: number): string | undefined {
	const part = toks.slice(from, to + 1);
	return part.length > 0 && part.every((tok, k) => (k % 2 === 0 ? tokenName(tok) !== undefined : tok.rawText === '.')) && part.length % 2 === 1
		? part.map((tok) => tok.rawText).join('')
		: undefined;
}

/** `k` for an argument written `<chain>.Count + k` (0 for `<chain>.Count`), or undefined. */
export function countOffset(arg: readonly VbaToken[], chain: string): number | undefined {
	const toks = arg.filter((tok) => tok.kind !== 'comment');
	const count = toks.findIndex((tok, k) => tokenText(tok) === 'count' && toks[k - 1]?.rawText === '.');
	if (count < 2 || chainText(toks, 0, count - 2)?.toLowerCase() !== chain.toLowerCase()) {
		return undefined;
	}
	const rest = toks.slice(count + 1);
	if (rest.length === 0) {
		return 0;
	}
	const k = rest.length === 2 && rest[1].kind === 'integerLiteral' ? Number(rest[1].rawText) : undefined;
	return k === undefined ? undefined : rest[0].rawText === '+' ? k : rest[0].rawText === '-' ? -k : undefined;
}

/** An argument's value tokens, named (`Count:=0`) or at its position before any named one. */
function argumentByNameOrPosition(args: readonly VbaToken[][], name: string, position: number): VbaToken[] | undefined {
	for (const [index, arg] of args.entries()) {
		const toks = arg.filter((tok) => tok.kind !== 'comment');
		if (toks[1]?.rawText === ':=') {
			if (tokenName(toks[0])?.toLowerCase() === name.toLowerCase()) {
				return toks.slice(2);
			}
			continue;
		}
		if (index === position) {
			return toks;
		}
	}
	return undefined;
}
