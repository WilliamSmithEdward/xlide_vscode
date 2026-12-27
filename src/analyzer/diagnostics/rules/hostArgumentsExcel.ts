// Excel Range/Cells/Offset/Resize/multi-cell checks and A1/token utilities (issues #122, #182, #275, #454, #508).

import { columnToIndex as columnNumber, MAX_ROW as EXCEL_MAX_ROW, MAX_COLUMN as EXCEL_MAX_COLUMN } from '../../../vba/excelAddress';
import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { Span } from '../../parser/nodes';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { PushFn } from '../analysisContext';
import { normalizeType, stringLiteralValue } from '../typeInference';
import { VBA_SCALAR_OPERATORS as SCALAR_OPERATORS } from '../vbaRuleTables';
import {
	bareAssignmentTarget,
	firstExecutableTokenIndex,
	matchParenFrom,
	tokenName,
	tokenText,
} from '../walker';
import { worksheetFunctionRefusal } from './worksheetFunctionArguments';
import { t } from '../../i18n';

/**
 * Range members whose arguments are a cell address, a row and column, an
 * offset or a size, not an index into the range they return. Each has its
 * own check. `Range("A2").Offset(0)` and `Offset(-1)` run (issue #182).
 */
export const RANGE_COORDINATE_MEMBERS: ReadonlySet<string> = new Set(['cells', 'range', 'offset', 'resize']);

/** The members that count from a range's own top-left cell (issue #275). */
export const RANGE_RELATIVE_MEMBERS: ReadonlySet<string> = new Set(['cells', 'item', 'rows', 'columns']);

const SCALAR_TYPES: ReadonlySet<string> = new Set([
	'string', 'long', 'integer', 'double', 'single', 'boolean', 'date', 'byte', 'currency', 'longlong',
]);


export interface HostCallee {
	/** The member's own name as written. */
	name: string;
	/** Qualified host type the callee's value has, when the model says. */
	returns: string | undefined;
	/** Qualified host type of the receiver, or 'global' for a bare name. */
	receiver: string;
	/** Index of the name token. */
	nameIndex: number;
	/** Index of the `(` after the name, or -1 for a paren-less statement call. */
	openIndex: number;
	/** Index of the matching `)`, or the last token for a paren-less call. */
	closeIndex: number;
	/** Top-level argument groups. */
	args: VbaToken[][];
}

/** The member call's name index when the statement is `a.b.Name args`, else -1. */
export function firstExecutableTokenIndexOfMemberCall(toks: readonly VbaToken[], nameIndex: number): number {
	// Back over each `.` to the name before it, stepping over a call's
	// parentheses: `Range("A1").Insert Shift:=9` (issue #244).
	let j = nameIndex;
	while (j >= 2 && toks[j - 1].rawText === '.') {
		let k = j - 2;
		if (toks[k].rawText === ')') {
			const close = k;
			const open = toks.findIndex((tok, m) => tok.rawText === '(' && matchParenFrom(toks, m) === close);
			if (open < 1) {
				return -1;
			}
			k = open - 1;
		}
		j = k;
	}
	// Inside a With, `.Add "a b", ...` starts at its leading dot (issue #610).
	const first = firstExecutableTokenIndex(toks);
	return j === first || (toks[j - 1]?.rawText === '.' && j - 1 === first) ? nameIndex : -1;
}

export function checkExcelCallee(
	source: string,
	span: Span,
	toks: readonly VbaToken[],
	callee: HostCallee,
	calleeSpan: Span,
	env: ReadonlyMap<string, string>,
	arrays: ReadonlySet<string>,
	sourceNames: ReadonlySet<string>,
	valueOf: (arg: readonly VbaToken[]) => number | undefined,
	push: PushFn,
	stringOf: (arg: readonly VbaToken[]) => string | undefined = literalString,
): void {
	const lower = callee.name.toLowerCase();
	if (callee.openIndex < 0) {
		return;
	}
	const argsSpan = callee.closeIndex > callee.openIndex + 1
		? { start: span.start + toks[callee.openIndex + 1].start, end: span.start + toks[callee.closeIndex - 1].end }
		: calleeSpan;
	if (callee.receiver === 'Excel.WorksheetFunction') {
		const why = worksheetFunctionRefusal(lower, callee.args);
		if (why) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.worksheetfunctionTheWorksheetErrorIsRaised', { name: callee.name, why }), argsSpan);
		}
		return;
	}
	// A range counts its Cells, Rows and Columns from its own top-left cell,
	// so a literal `Range("B2")` receiver moves the far edge in. Any other
	// receiver starts at A1 or below, so the count alone past the edge is
	// already off the sheet (issue #182).
	const origin = singleCellReceiver(toks, callee.nameIndex - 1);
	// A chain from a literal range, or a block of several cells: each step
	// moves or resizes the block, and one that leaves the sheet raises 1004
	// (issue #508, measured in Excel 16.0). One step from one literal cell
	// is the checks below.
	const oneStep = origin !== undefined && lower !== 'item';
	if (callee.receiver === 'Excel.Range' && CHAIN_MEMBERS.has(lower) && !oneStep) {
		const block = rangeChainReceiver(toks, callee.nameIndex - 1, valueOf, sourceNames);
		const next = block ? chainStep(block, lower, callee.args, valueOf) : undefined;
		if (block && next && offSheet(next)) {
			const rows = next.rows === 1
				? t('vba.phrase.hostArgumentsExcel.singleRow', { row: next.row })
				: t('vba.phrase.hostArgumentsExcel.rowRange', { from: next.row, to: next.row + next.rows - 1 });
			const columns = next.width === 1
				? t('vba.phrase.hostArgumentsExcel.singleColumn', { column: next.column })
				: t('vba.phrase.hostArgumentsExcel.columnRange', { from: next.column, to: next.column + next.width - 1 });
			push(
				'hostArgumentOutOfRange',
				t('vba.diag.hostArguments.onReachesOffTheSheetThis', { name: callee.name, list: callee.args.map((arg) => (arg.length === 0 ? '' : valueOf(arg) ?? '...')).join(', '), block: block.text, rows, columns }),
				argsSpan,
			);
			return;
		}
	}
	// On a range, 0 and below reach above or left of it, and are judged
	// only on a range the code spells out (issue #275).
	if (callee.receiver === 'Excel.Range' && RANGE_RELATIVE_MEMBERS.has(lower) && checkBeforeRange(span, toks, callee, valueOf, push)) {
		return;
	}
	const fromRow = origin?.row ?? 1;
	const fromColumn = origin?.column ?? 1;
	const from = origin ? t('vba.phrase.hostArgumentsExcel.fromOrigin', { origin: origin.text }) : '';
	if (lower === 'cells' && callee.returns === 'Excel.Range') {
		// A column given by its letters: "AB" and "$a" run; "XFE", "AAAA", ""
		// and "A " raise 13; "A1" and "5" raise 1004 (issue #243).
		const column = callee.args[1];
		const columnText = column ? stringOf(column) : undefined;
		if (column?.length === 1 && columnText !== undefined) {
			const text = columnText;
			const letters = /^\$?([A-Za-z]{1,3})$/.exec(text);
			if (!letters || columnNumber(letters[1]) > EXCEL_MAX_COLUMN) {
				const digits = /\d/.test(text);
				push(
					'hostArgumentOutOfRange',
					digits ? t('vba.diag.hostArguments.cellsTakesAColumnAsA', { text }) : t('vba.diag.hostArguments.namesNoColumnTheLettersRun', { text }),
					argSpan(span, column),
				);
				return;
			}
		}
		for (const arg of callee.args) {
			const value = valueOf(arg);
			if (value !== undefined && value < 1) {
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.cellsTakesARowAndA', { value }), argSpan(span, arg));
				return;
			}
		}
		if (callee.args.length === 2) {
			const row = valueOf(callee.args[0]);
			const column = valueOf(callee.args[1]);
			const edge = pastSheetEdge(row === undefined ? undefined : fromRow + row - 1, column === undefined ? undefined : fromColumn + column - 1);
			if (edge) {
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.cellsThisWillRaiseRunTime', { arg: row ?? '...', arg2: column ?? '...', from, edge }), argsSpan);
			}
		}
		return;
	}
	if ((lower === 'rows' || lower === 'columns') && callee.returns === 'Excel.Range' && callee.args.length === 1) {
		// `Columns("XFE")`: a letter past XFD names no column (issue #276,
		// measured in Excel 16.0: 13).
		const letters = lower === 'columns' ? stringOf(callee.args[0]) : undefined;
		if (letters !== undefined && /^[A-Za-z]{1,3}$/.test(letters) && fromColumn + columnNumber(letters) - 1 > EXCEL_MAX_COLUMN) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.columnsNamesAColumnPastXfd', { letters, from }), argsSpan);
			return;
		}
		const index = valueOf(callee.args[0]);
		const edge = index === undefined ? undefined : lower === 'rows' ? pastSheetEdge(fromRow + index - 1, undefined) : pastSheetEdge(undefined, fromColumn + index - 1);
		if (edge) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.thisWillRaiseRunTimeError', { name: callee.name, index, from, edge }), argsSpan);
		} else if (index !== undefined && index >= 1) {
			// A whole row or column is many cells (issue #454).
			checkMultiCellAsScalar(source, span, toks, callee, `${callee.name}(${index})`, env, arrays, push);
		}
		return;
	}
	if (lower === 'resize' && callee.receiver === 'Excel.Range') {
		for (const arg of callee.args) {
			const value = valueOf(arg);
			if (value !== undefined && value < 1) {
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.resizeNeedsAtLeastOneRow', { value }), argSpan(span, arg));
				return;
			}
		}
		const rows = callee.args[0] ? valueOf(callee.args[0]) : undefined;
		const columns = callee.args[1] ? valueOf(callee.args[1]) : undefined;
		const edge = pastSheetEdge(rows === undefined ? undefined : fromRow + rows - 1, columns === undefined ? undefined : fromColumn + columns - 1);
		if (edge) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.resizeThisWillRaiseRunTime', { list: callee.args.map((arg) => valueOf(arg) ?? '...').join(', '), from, edge }), argsSpan);
		}
		return;
	}
	if (lower === 'offset' && callee.receiver === 'Excel.Range') {
		const origin = singleCellReceiver(toks, callee.nameIndex - 1);
		if (!origin) {
			return;
		}
		const rowOffset = callee.args[0] ? valueOf(callee.args[0]) : 0;
		const columnOffset = callee.args[1] ? valueOf(callee.args[1]) : 0;
		if (rowOffset === undefined || columnOffset === undefined) {
			return;
		}
		const row = origin.row + rowOffset;
		const column = origin.column + columnOffset;
		if (row < 1 || column < 1 || row > EXCEL_MAX_ROW || column > EXCEL_MAX_COLUMN) {
			push('hostArgumentOutOfRange', t('vba.diag.hostArguments.offsetFromLandsAtRowColumn', { rowOffset, columnOffset, origin: origin.text, row, column }), argsSpan);
		}
		return;
	}
	if (lower === 'range' && callee.returns === 'Excel.Range') {
		const areas = callee.args.map((arg) => {
			const text = stringOf(arg);
			return text === undefined ? undefined : parseA1Address(text);
		});
		for (let k = 0; k < callee.args.length; k++) {
			const area = areas[k];
			if (area?.blank) {
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.rangeTakesAnAddressOrA', { area: area.text }), argSpan(span, callee.args[k]));
				return;
			}
			if (area && !area.valid && !area.mayBeName) {
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.isNotACellAddressExcel', { area: area.text, EXCEL_MAX_ROW }), argSpan(span, callee.args[k]));
				return;
			}
		}
		if (callee.args.length === 1 && areas[0]?.valid && areas[0].multiCell) {
			checkMultiCellAsScalar(source, span, toks, callee, `Range("${areas[0].text}")`, env, arrays, push);
		}
		// `Range("A1", "B2")`: two different cells span a block (issue #454).
		const [a, b] = areas;
		if (callee.args.length === 2 && a?.valid && b?.valid && !a.multiCell && !b.multiCell && a.row !== undefined && b.row !== undefined
			&& (a.row !== b.row || a.column !== b.column)) {
			checkMultiCellAsScalar(source, span, toks, callee, `Range("${a.text}", "${b.text}")`, env, arrays, push);
		}
		// `Range(Cells(1, 1), Cells(2, 1))` the same way (issue #492).
		const [from, to] = callee.args.length === 2 ? callee.args.map((arg) => cellsCall(arg, valueOf)) : [];
		if (from && to && (from.row !== to.row || from.column !== to.column)) {
			checkMultiCellAsScalar(source, span, toks, callee, `Range(Cells(${from.row}, ${from.column}), Cells(${to.row}, ${to.column}))`, env, arrays, push);
		}
	}
}

/**
 * `Range("A1:B2")` read as a value is a two-dimensional array (issue #122):
 * assigned to a scalar variable, or combined with a scalar operator, it is a
 * type mismatch. `.Value` after it changes nothing.
 */
function checkMultiCellAsScalar(
	source: string,
	span: Span,
	toks: readonly VbaToken[],
	callee: HostCallee,
	display: string,
	env: ReadonlyMap<string, string>,
	arrays: ReadonlySet<string>,
	push: PushFn,
): void {
	let end = callee.closeIndex;
	if (toks[end + 1]?.rawText === '.' && ['value', 'value2'].includes(tokenText(toks[end + 2]))) {
		end += 2;
	}
	if (toks[end + 1]?.rawText === '.' || toks[end + 1]?.rawText === '(') {
		return; // a member or an index: not the range read as a value
	}
	const start = callee.receiver === 'global' ? callee.nameIndex : receiverStart(toks, callee.nameIndex);
	const valueSpan = { start: span.start + toks[start].start, end: span.start + toks[end].end };
	// `Len(Range("A1:A2"))`, `InStr(1, Range("A1:A2"), "a")`: a whole
	// argument of a built-in that takes a single value (issue #454).
	const wholeArgument = ['(', ','].includes(toks[start - 1]?.rawText ?? '') && [')', ','].includes(toks[end + 1]?.rawText ?? '');
	const call = wholeArgument ? enclosingBuiltin(toks, start) : undefined;
	if (call && SCALAR_ARGUMENT_BUILTINS.has(call.lower)) {
		push('multiCellRangeAsScalar', t('vba.phrase.hostArgumentsExcel.multiCellBuiltin', { display, builtin: call.display }), valueSpan);
		return;
	}
	// `Select Case Range("A1:A2")` compares the array with each Case.
	const head = firstExecutableTokenIndex(toks);
	if (tokenText(toks[head]) === 'select' && tokenText(toks[head + 1]) === 'case' && start === head + 2 && end === toks.length - 1) {
		push('multiCellRangeAsScalar', t('vba.phrase.hostArgumentsExcel.multiCellSelectCase', { display }), valueSpan);
		return;
	}
	const bare = bareAssignmentTarget(source, span);
	if (bare) {
		const eq = toks.findIndex((tok) => tok.rawText === '=');
		if (eq === start - 1 && end === toks.length - 1) {
			const target = normalizeType(env.get(bare.name.toLowerCase()));
			if (target && SCALAR_TYPES.has(target)) {
				// Into an array of another element type it is its Variant
				// elements that do not fit (issue #194).
				const declared = env.get(bare.name.toLowerCase());
				push(
					'multiCellRangeAsScalar',
					arrays.has(bare.name.toLowerCase())
						? t('vba.phrase.hostArgumentsExcel.multiCellTypedArray', { display, type: declared })
						: t('vba.phrase.hostArgumentsExcel.multiCellScalarVar', { display, type: declared }),
					valueSpan,
				);
			}
			return;
		}
		if (eq < 0 || start <= eq) {
			return;
		}
	} else {
		const head = tokenText(toks[firstExecutableTokenIndex(toks)]);
		if (head !== 'if' && head !== 'elseif' && head !== 'while' && head !== 'until' && head !== 'do' && head !== 'loop' && head !== 'select' && head !== 'case') {
			return;
		}
		// Only the condition of a one-line If is judged here: a range after
		// Then or Else belongs to that branch's own statement, `If r Is
		// Nothing Then Set r = ws.Range("A1:P36")` (issue #140).
		const then = head === 'if' ? toks.findIndex((tok) => tokenText(tok) === 'then') : -1;
		if (then > 0 && start > then) {
			return;
		}
	}
	// The whole condition: `If ws.Range("A1:A2") Then` reads the array as
	// True or False (issue #492, measured in Excel 16.0).
	const opener = tokenText(toks[start - 1]);
	if (!bare && ['if', 'elseif', 'while', 'until'].includes(opener) && (end === toks.length - 1 || tokenText(toks[end + 1]) === 'then')) {
		const keyword = opener === 'elseif' ? 'ElseIf' : opener === 'if' ? 'If' : opener === 'while' ? 'While' : 'Until';
		push('multiCellRangeAsScalar', t('vba.phrase.hostArgumentsExcel.multiCellCondition', { display, keyword }), valueSpan);
		return;
	}
	// The operator on either side, never the assignment's own `=`.
	const eqIndex = bare ? toks.findIndex((tok) => tok.rawText === '=') : -1;
	const before = start - 1 === eqIndex ? undefined : toks[start - 1];
	const after = toks[end + 1];
	const operator = [after, before].find((tok) => tok && ((tok.kind === 'operator' && SCALAR_OPERATORS.has(tok.rawText)) || tokenText(tok) === 'mod'));
	if (operator) {
		push('multiCellRangeAsScalar', t('vba.phrase.hostArgumentsExcel.multiCellOperator', { display, operator: operator.rawText }), valueSpan);
	}
}

/**
 * VBA built-ins that read each argument as one value, so a multi-cell Range
 * given whole raises 13 (issue #454, measured in Excel 16.0: CStr, Len,
 * LenB, Val, CLng, CDbl, CBool, Trim, UCase, Left, InStr, Abs, Int, Format
 * and Hex; the others here take the same kind of argument). IsEmpty,
 * IsNumeric, IsArray, TypeName, VarType and UBound take the array and run.
 */
const SCALAR_ARGUMENT_BUILTINS: ReadonlySet<string> = new Set([
	'cstr', 'len', 'lenb', 'val', 'clng', 'cint', 'cdbl', 'csng', 'ccur', 'cbyte', 'cbool', 'cdate',
	'trim', 'ltrim', 'rtrim', 'ucase', 'lcase', 'left', 'right', 'mid', 'instr', 'abs', 'int', 'fix', 'format', 'hex', 'oct',
]);

/** The VBA built-in whose argument list holds the token at `index`, bare or VBA-qualified, `$` spellings included. */
function enclosingBuiltin(toks: readonly VbaToken[], index: number): { lower: string; display: string } | undefined {
	let depth = 0;
	for (let i = index - 1; i >= 0; i--) {
		const raw = toks[i].rawText;
		if (raw === ')') {
			depth++;
		} else if (raw === '(') {
			if (depth === 0) {
				const nameAt = toks[i - 1]?.rawText === '$' ? i - 2 : i - 1;
				const name = tokenName(toks[nameAt]);
				const qualified = toks[nameAt - 1]?.rawText === '.';
				if (!name || (qualified && tokenText(toks[nameAt - 2]) !== 'vba')) {
					return undefined;
				}
				return { lower: name.toLowerCase(), display: toks.slice(nameAt, i).map((tok) => tok.rawText).join('') };
			}
			depth--;
		}
	}
	return undefined;
}

/** Where a row or column past the bottom or right edge of the sheet lands, in words. */
function pastSheetEdge(row: number | undefined, column: number | undefined): string | undefined {
	if (row !== undefined && row > EXCEL_MAX_ROW) {
		return t('vba.phrase.hostArgumentsExcel.reachesPastLastRow', { row, maxRow: EXCEL_MAX_ROW });
	}
	if (column !== undefined && column > EXCEL_MAX_COLUMN) {
		return t('vba.phrase.hostArgumentsExcel.reachesPastLastColumn', { column, maxColumn: EXCEL_MAX_COLUMN });
	}
	return undefined;
}

/** The single-cell literal `Range("B2")` ending at `toks[closeIndex]`, when that is the receiver. */
function singleCellReceiver(toks: readonly VbaToken[], dotIndex: number): { row: number; column: number; text: string } | undefined {
	const block = literalRangeReceiver(toks, dotIndex);
	return block && block.rows === 1 && block.width === 1 ? block : undefined;
}

/** `Cells(1, 1)` or `ws.Cells(1, 1)` with known numbers, as an argument of Range. */
function cellsCall(arg: readonly VbaToken[], valueOf: (arg: readonly VbaToken[]) => number | undefined): { row: number; column: number } | undefined {
	const toks = arg.filter((tok) => tok.kind !== 'comment');
	const at = toks.length > 2 && toks[1]?.rawText === '.' ? 2 : 0;
	if (tokenText(toks[at]) !== 'cells' || toks[at + 1]?.rawText !== '(' || matchParenFrom(toks, at + 1) !== toks.length - 1) {
		return undefined;
	}
	const args = splitTopLevelTokenGroups(toks, at + 2, ',', toks.length - 1);
	const row = args.length === 2 ? valueOf(args[0]) : undefined;
	const column = args.length === 2 ? valueOf(args[1]) : undefined;
	return row !== undefined && column !== undefined && row >= 1 && column >= 1 ? { row, column } : undefined;
}

/** A block of cells: its top-left row and column and its size. */
interface CellBlock {
	row: number;
	column: number;
	rows: number;
	width: number;
	/** The expression that names it, as written. */
	text: string;
	/**
	 * Rows or columns from EntireRow, EntireColumn, Rows(n) or Columns(n): one
	 * index in Item then counts rows or columns: `Columns(4).EntireColumn.Item(0)`
	 * is column C (issue #556, measured in Excel 16.0).
	 */
	mode?: 'rows' | 'columns';
}

/** The Range members a chain follows (issue #508). */
const CHAIN_MEMBERS: ReadonlySet<string> = new Set(['offset', 'resize', 'cells', 'item', 'rows', 'columns', 'entirerow', 'entirecolumn']);

/**
 * The block of cells the Range expression before the dot at `dotIndex`
 * names, followed through Offset, Resize, Cells, Item, Rows, Columns,
 * EntireRow and EntireColumn from a literal `Range("B2:C3")` (issue #508,
 * measured in Excel 16.0). Undefined where any step is not known, and
 * where a step already lands off the sheet, which that step reports.
 */
function rangeChainReceiver(
	toks: readonly VbaToken[],
	dotIndex: number,
	valueOf: (arg: readonly VbaToken[]) => number | undefined,
	sourceNames: ReadonlySet<string>,
): CellBlock | undefined {
	if (toks[dotIndex]?.rawText !== '.') {
		return undefined;
	}
	const last = toks[dotIndex - 1];
	const word = tokenText(last);
	if ((word === 'entirerow' || word === 'entirecolumn') && toks[dotIndex - 2]?.rawText === '.') {
		const inner = rangeChainReceiver(toks, dotIndex - 2, valueOf, sourceNames);
		if (!inner) {
			return undefined;
		}
		const text = `${inner.text}.${last.rawText}`;
		return word === 'entirerow'
			? { row: inner.row, column: 1, rows: inner.rows, width: EXCEL_MAX_COLUMN, text, mode: 'rows' }
			: { row: 1, column: inner.column, rows: EXCEL_MAX_ROW, width: inner.width, text, mode: 'columns' };
	}
	// `Cells`, `Rows` and `Columns` of a sheet, without an index: the whole
	// sheet (issue #628, measured in Excel 16.0).
	if ((word === 'cells' || word === 'rows' || word === 'columns') && ofSheet(toks, dotIndex - 1, sourceNames)) {
		const mode = word === 'rows' ? 'rows' : word === 'columns' ? 'columns' : undefined;
		return { row: 1, column: 1, rows: EXCEL_MAX_ROW, width: EXCEL_MAX_COLUMN, text: last.rawText, ...(mode ? { mode } : {}) };
	}
	if (last?.rawText !== ')') {
		return undefined;
	}
	const close = dotIndex - 1;
	const open = toks.findIndex((tok, k) => tok.rawText === '(' && matchParenFrom(toks, k) === close);
	const name = tokenText(toks[open - 1]);
	if (open < 1) {
		return undefined;
	}
	if (name === 'range') {
		// A Range on a range counts from that range: not followed.
		if (toks[open - 2]?.rawText === '.' && rangeChainReceiver(toks, open - 2, valueOf, sourceNames)) {
			return undefined;
		}
		const block = literalRangeReceiver(toks, dotIndex) ?? wholeLinesAt(toks, open - 1);
		return block ? { ...block } : undefined;
	}
	// `Cells(1, 2)`, `Rows(3)`, `Columns(2)` of the sheet: a cell, a whole row
	// or a whole column (issues #308 and #628, measured in Excel 16.0).
	if (ofSheet(toks, open - 1, sourceNames) && (name === 'cells' || name === 'rows' || name === 'columns')) {
		const args = close > open + 1 ? splitTopLevelTokenGroups(toks, open + 1, ',', close) : [];
		const first = args[0] ? valueOf(args[0]) : undefined;
		const text = toks.slice(open - 1, close + 1).map((tok) => tok.rawText).join('');
		if (name === 'cells' && args.length === 2) {
			const column = valueOf(args[1]);
			return first !== undefined && column !== undefined && first >= 1 && column >= 1 && first <= EXCEL_MAX_ROW && column <= EXCEL_MAX_COLUMN
				? { row: first, column, rows: 1, width: 1, text } : undefined;
		}
		if (args.length !== 1 || first === undefined || first < 1) {
			return undefined;
		}
		// Item on a row counts rows: `Rows(5).Item(2)` is row 6.
		if (name === 'rows') {
			return first <= EXCEL_MAX_ROW ? { row: first, column: 1, rows: 1, width: EXCEL_MAX_COLUMN, text, mode: 'rows' } : undefined;
		}
		return name === 'columns' && first <= EXCEL_MAX_COLUMN ? { row: 1, column: first, rows: EXCEL_MAX_ROW, width: 1, text, mode: 'columns' } : undefined;
	}
	if (!CHAIN_MEMBERS.has(name) || toks[open - 2]?.rawText !== '.') {
		return undefined;
	}
	const inner = rangeChainReceiver(toks, open - 2, valueOf, sourceNames);
	if (!inner) {
		return undefined;
	}
	const args = close > open + 1 ? splitTopLevelTokenGroups(toks, open + 1, ',', close) : [];
	const next = chainStep(inner, name, args, valueOf);
	if (!next || offSheet(next)) {
		return undefined;
	}
	return { ...next, text: `${inner.text}.${toks.slice(open - 1, close + 1).map((tok) => tok.rawText).join('')}` };
}

/**
 * Whether the member at `toks[at]` is the sheet's own: unqualified, or
 * after `ActiveSheet`, `Worksheets(...)` or `Sheets(...)` (issue #628).
 * Unqualified, a name the code declares is its own.
 */
function ofSheet(toks: readonly VbaToken[], at: number, sourceNames: ReadonlySet<string>): boolean {
	if (toks[at - 1]?.rawText !== '.') {
		return !sourceNames.has(tokenText(toks[at]));
	}
	const before = toks[at - 2];
	if (tokenText(before) === 'activesheet') {
		return true;
	}
	if (before?.rawText !== ')') {
		return false;
	}
	const open = toks.findIndex((tok, k) => tok.rawText === '(' && matchParenFrom(toks, k) === at - 2);
	const name = tokenText(toks[open - 1]);
	return open >= 1 && (name === 'worksheets' || name === 'sheets');
}

/** `Range("5:6")` or `Range("C:D")` starting at `toks[at]`: whole rows or whole columns (issue #628). */
function wholeLinesAt(toks: readonly VbaToken[], at: number): CellBlock | undefined {
	if (tokenText(toks[at]) !== 'range' || toks[at + 1]?.rawText !== '(' || toks[at + 2]?.kind !== 'stringLiteral' || toks[at + 3]?.rawText !== ')') {
		return undefined;
	}
	const text = stringLiteralValue(toks[at + 2].rawText);
	const rows = /^\$?(\d+):\$?(\d+)$/.exec(text);
	if (rows) {
		const [top, bottom] = [Number(rows[1]), Number(rows[2])].sort((a, b) => a - b);
		return top >= 1 && bottom <= EXCEL_MAX_ROW ? { row: top, column: 1, rows: bottom - top + 1, width: EXCEL_MAX_COLUMN, text: `Range("${text}")` } : undefined;
	}
	const columns = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/.exec(text);
	if (columns) {
		const [left, right] = [columnNumber(columns[1]), columnNumber(columns[2])].sort((a, b) => a - b);
		return right <= EXCEL_MAX_COLUMN ? { row: 1, column: left, rows: EXCEL_MAX_ROW, width: right - left + 1, text: `Range("${text}")` } : undefined;
	}
	return undefined;
}

/** One member applied to a block: the block it names, or undefined where an argument is not known. */
function chainStep(
	block: CellBlock,
	name: string,
	args: readonly VbaToken[][],
	valueOf: (arg: readonly VbaToken[]) => number | undefined,
): Omit<CellBlock, 'text'> | undefined {
	const value = (k: number, missing: number): number | undefined => (args[k] === undefined || args[k].length === 0 ? missing : valueOf(args[k]));
	switch (name) {
		case 'offset': {
			const rows = value(0, 0);
			const columns = value(1, 0);
			return rows === undefined || columns === undefined ? undefined : { ...block, row: block.row + rows, column: block.column + columns };
		}
		case 'resize': {
			const rows = value(0, block.rows);
			const width = value(1, block.width);
			return rows === undefined || width === undefined || rows < 1 || width < 1 ? undefined : { ...block, rows, width };
		}
		case 'cells':
		case 'item': {
			if (args.length === 2) {
				const row = value(0, 1);
				const column = value(1, 1);
				return row === undefined || column === undefined ? undefined : { row: block.row + row - 1, column: block.column + column - 1, rows: 1, width: 1 };
			}
			const index = args.length === 1 ? value(0, 1) : undefined;
			if (index === undefined) {
				return undefined;
			}
			if (name === 'item' && block.mode === 'columns') {
				return { ...block, column: block.column + index - 1, width: 1 };
			}
			if (name === 'item' && block.mode === 'rows') {
				return { ...block, row: block.row + index - 1, rows: 1 };
			}
			const k = index - 1;
			return { row: block.row + Math.trunc(k / block.width), column: block.column + (k % block.width), rows: 1, width: 1 };
		}
		case 'rows': {
			const index = args.length === 1 ? value(0, 1) : undefined;
			return index === undefined ? undefined : { ...block, row: block.row + index - 1, rows: 1, mode: 'rows' };
		}
		case 'columns': {
			const index = args.length === 1 ? value(0, 1) : undefined;
			return index === undefined ? undefined : { ...block, column: block.column + index - 1, width: 1, mode: 'columns' };
		}
	}
	return undefined;
}

/** Whether any cell of the block is off the sheet. */
function offSheet(block: Omit<CellBlock, 'text'>): boolean {
	return block.row < 1 || block.column < 1 || block.row + block.rows - 1 > EXCEL_MAX_ROW || block.column + block.width - 1 > EXCEL_MAX_COLUMN;
}

/** The literal `Range("B2:C3")` before the dot at `dotIndex`: its top-left cell and its size. */
export function literalRangeReceiver(toks: readonly VbaToken[], dotIndex: number): { row: number; column: number; rows: number; width: number; text: string } | undefined {
	if (toks[dotIndex]?.rawText !== '.' || toks[dotIndex - 1]?.rawText !== ')') {
		return undefined;
	}
	const close = dotIndex - 1;
	const open = toks.findIndex((tok, k) => tok.rawText === '(' && matchParenFrom(toks, k) === close);
	return open < 1 ? undefined : literalRangeAt(toks, open - 1);
}

/** `Range("B2:C3")` starting at `toks[at]`: its top-left cell and its size. */
export function literalRangeAt(toks: readonly VbaToken[], at: number): { row: number; column: number; rows: number; width: number; text: string } | undefined {
	if (tokenText(toks[at]) !== 'range' || toks[at + 1]?.rawText !== '(' || toks[at + 2]?.kind !== 'stringLiteral' || toks[at + 3]?.rawText !== ')') {
		return undefined;
	}
	const area = parseA1Address(stringLiteralValue(toks[at + 2].rawText));
	if (!area?.valid || area.row === undefined || area.column === undefined) {
		return undefined;
	}
	const endRow = area.endRow ?? area.row;
	const endColumn = area.endColumn ?? area.column;
	return {
		row: Math.min(area.row, endRow),
		column: Math.min(area.column, endColumn),
		rows: Math.abs(endRow - area.row) + 1,
		width: Math.abs(endColumn - area.column) + 1,
		text: `Range("${area.text}")`,
	};
}

/**
 * Cells, Item, Rows or Columns on a range at 0 or below (issue #275,
 * measured in Excel 16.0). They count from the range's top-left cell,
 * so they raise 1004 only where they land above row 1 or left of
 * column A, which is known for a literal `Range("B2")` receiver alone.
 * One index over a range w columns wide is Cells((i - 1) \ w + 1,
 * (i - 1) Mod w + 1), with VBA's truncating \ and Mod. Returns true
 * when an index is 0 or below, reported or not, so the caller's checks
 * for a sheet's own Cells do not run.
 */
function checkBeforeRange(
	span: Span,
	toks: readonly VbaToken[],
	callee: HostCallee,
	valueOf: (arg: readonly VbaToken[]) => number | undefined,
	push: PushFn,
): boolean {
	const values = callee.args.map((arg) => valueOf(arg));
	if (!values.some((value) => value !== undefined && value < 1)) {
		return false;
	}
	const block = literalRangeReceiver(toks, callee.nameIndex - 1);
	const lower = callee.name.toLowerCase();
	if (!block || callee.args.length > 2 || ((lower === 'rows' || lower === 'columns') && callee.args.length !== 1)) {
		return true;
	}
	let row: number | undefined;
	let column: number | undefined;
	if (lower === 'rows') {
		row = block.row + values[0]! - 1;
	} else if (lower === 'columns') {
		column = block.column + values[0]! - 1;
	} else if (callee.args.length === 2) {
		row = values[0] === undefined ? undefined : block.row + values[0] - 1;
		column = values[1] === undefined ? undefined : block.column + values[1] - 1;
	} else {
		const k = values[0]! - 1;
		row = block.row + Math.trunc(k / block.width);
		column = block.column + (k % block.width);
	}
	if ((row !== undefined && row < 1) || (column !== undefined && column < 1)) {
		const where = row !== undefined && row < 1
			? t('vba.phrase.hostArgumentsExcel.aboveRow1', { row })
			: t('vba.phrase.hostArgumentsExcel.leftOfColumnA', { column });
		push(
			'hostArgumentOutOfRange',
			t('vba.diag.hostArguments.countsFromTheTopLeftCell', { name: callee.name, list: values.map((value) => value ?? '...').join(', '), block: block.text, where }),
			{ start: span.start + toks[callee.openIndex + 1].start, end: span.start + toks[callee.closeIndex - 1].end },
		);
	}
	return true;
}

/** Index of the first token of the receiver chain that ends at the dot before `nameIndex`. */
export function receiverStart(toks: readonly VbaToken[], nameIndex: number): number {
	let j = nameIndex;
	while (j >= 2 && toks[j - 1].rawText === '.') {
		j -= 1;
		if (toks[j - 1]?.rawText === ')') {
			let depth = 0;
			let open = -1;
			for (let k = j - 1; k >= 0; k--) {
				const raw = toks[k].rawText;
				if (raw === ')') { depth++; }
				else if (raw === '(') {
					depth--;
					if (depth === 0) { open = k; break; }
				}
			}
			j = open >= 1 ? open : j;
		}
		j -= 1;
	}
	return j;
}

export interface A1Area {
	text: string;
	valid: boolean;
	multiCell: boolean;
	/** Empty or spaces only: no address and no name (issue #276). */
	blank?: boolean;
	/**
	 * Every part past the sheet could be a workbook name: it starts with a
	 * letter and holds no `$`. A0, XFE1, A1048577 and XFE are names Excel
	 * accepts, and Range finds them, alone, in `A0:D4` or after `Sheet1!`.
	 */
	mayBeName?: boolean;
	row?: number;
	column?: number;
	/** The second cell of `A1:B2`. */
	endRow?: number;
	endColumn?: number;
}

/**
 * Parses an A1-style address literal: `A1`, `$A$1`, `A1:B2`, `A:A`, `1:1`,
 * with an optional `Sheet1!` or `'My Sheet'!` prefix. Anything else (a name,
 * an R1C1 address, a union) is not judged.
 */
export function parseA1Address(text: string): A1Area | undefined {
	if (text.trim() === '') {
		return { text, valid: false, multiCell: false, blank: true };
	}
	const body = text.replace(/^(?:'[^']*'|[^!'\s]+)!/, '');
	// "R1C1" is an R1C1-style reference, which Range does not read and no
	// workbook name may be (issue #276, measured in Excel 16.0: 1004).
	if (/^R\d+C\d+$/i.test(body)) {
		return { text, valid: false, multiCell: false };
	}
	const cell = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
	const parts = body.split(':');
	if (parts.length > 2) {
		return undefined;
	}
	// "A1:", ":A1" and ":" leave a side empty (issue #243).
	if (parts.length === 2 && parts.some((part) => part === '')) {
		return { text, valid: false, multiCell: false };
	}
	const cells = parts.map((part) => cell.exec(part));
	if (cells.every((match) => match)) {
		const rows = cells.map((match) => Number(match![2]));
		const columns = cells.map((match) => columnNumber(match![1]));
		const inRange = parts.map((_, k) => rows[k] >= 1 && rows[k] <= EXCEL_MAX_ROW && columns[k] >= 1 && columns[k] <= EXCEL_MAX_COLUMN);
		const valid = inRange.every((ok) => ok);
		const mayBeName = parts.every((part, k) => inRange[k] || !part.includes('$'));
		const multiCell = cells.length === 2 && (rows[0] !== rows[1] || columns[0] !== columns[1]);
		return { text, valid, multiCell, mayBeName, row: rows[0], column: columns[0], endRow: rows[1], endColumn: columns[1] };
	}
	if (parts.length === 2) {
		const columnsOnly = parts.map((part) => /^\$?([A-Za-z]{1,3})$/.exec(part));
		if (columnsOnly.every((match) => match)) {
			const inRange = columnsOnly.map((match) => columnNumber(match![1]) <= EXCEL_MAX_COLUMN);
			const valid = inRange.every((ok) => ok);
			const mayBeName = parts.every((part, k) => inRange[k] || !part.includes('$'));
			return { text, valid, multiCell: true, mayBeName };
		}
		const rowsOnly = parts.map((part) => /^\$?(\d+)$/.exec(part));
		if (rowsOnly.every((match) => match)) {
			const valid = rowsOnly.every((match) => Number(match![1]) >= 1 && Number(match![1]) <= EXCEL_MAX_ROW);
			return { text, valid, multiCell: true };
		}
	}
	return undefined;
}

/** The text of an argument that is one string literal. */
export function literalString(arg: readonly VbaToken[]): string | undefined {
	const toks = arg.filter((tok) => tok.kind !== 'comment');
	return toks.length === 1 && toks[0].kind === 'stringLiteral' ? stringLiteralValue(toks[0].rawText) : undefined;
}

/** The whole-number value of an argument that is a literal, optionally negated. */
export function integerLiteralValue(arg: readonly VbaToken[]): number | undefined {
	const toks = arg.filter((tok) => tok.kind !== 'comment');
	if (toks.length === 1 && toks[0].kind === 'integerLiteral') {
		return parseVbaIntegerLiteral(toks[0].rawText);
	}
	if (toks.length === 2 && toks[0].rawText === '-' && toks[1].kind === 'integerLiteral') {
		const value = parseVbaIntegerLiteral(toks[1].rawText);
		return value === undefined ? undefined : -value;
	}
	return undefined;
}

export function splitTopLevel(toks: readonly VbaToken[]): VbaToken[][] {
	const out: VbaToken[][] = [];
	let current: VbaToken[] = [];
	let depth = 0;
	for (const tok of toks) {
		if (tok.rawText === '(') {
			depth++;
		} else if (tok.rawText === ')') {
			depth--;
		}
		if (tok.rawText === ',' && depth === 0) {
			out.push(current);
			current = [];
			continue;
		}
		current.push(tok);
	}
	if (current.length > 0 || out.length > 0) {
		out.push(current);
	}
	return out;
}

export function argSpan(span: Span, arg: readonly VbaToken[]): Span {
	return { start: span.start + arg[0].start, end: span.start + arg[arg.length - 1].end };
}
