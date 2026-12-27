// Excel sheet facts, workbook/sheet protection tracking, and sheet-name validation (issues #122, #276, #471, #472, #680, #684).

import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import { resolveReceiverTypeAt, type MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ProcedureNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { jumpTargetLabelDeclaration } from '../../flow/procedureLabels';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { PushFn } from '../analysisContext';
import { stringLiteralValue } from '../typeInference';
import {
	matchParenFrom,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { parseA1Address, type A1Area } from './hostArgumentsExcel';
import { t } from '../../i18n';

const SHEET_NAME_MAX = 31;
const SHEET_NAME_FORBIDDEN = /[:\\/?*[\]]/;

// Active-sheet identity is runtime state. Calls, property getters and Excel
// activation events can change it even after a sheet is added. Do not infer
// cross-sheet Range failures from a prior active-sheet snapshot.

/** The sheets each statement knows: those a new one differs from. */
export interface SheetFacts {
	/** Pairs of sheet variables known to be different sheets, `a|b`. */
	distinct: ReadonlySet<string>;
}

/**
 * What each statement knows of the sheets the code just added (issue #472,
 * measured in Excel 16.0): `Set w2 = Worksheets.Add` gives a new sheet,
 * different from every sheet the code held before. Contents may be populated
 * by new-sheet events, so emptiness is never inferred. A statement that may
 * write to it, a call, a label, or a block ends what is known.
 */
export function sheetFactsAt(source: string, proc: ProcedureNode, activity: ConditionalActivityTracker | undefined): Map<BodyNode, SheetFacts> {
	const out = new Map<BodyNode, SheetFacts>();
	// A handled failure may leave the variable pointing to an older sheet.
	if (/\bon\s+error\b/i.test(source.slice(proc.span.start, proc.span.end))) {
		return out;
	}
	const held = new Set<string>();
	let distinct = new Set<string>();
	const visit = (list: readonly BodyNode[]): void => {
		for (const node of list) {
			if (activity?.isInactive(node.span)) {
				continue;
			}
			if (!isLeafStatement(node)) {
				// A condition or loop header may populate or rebind a sheet before
				// its body runs, including through a helper's return value.
				distinct.clear();
				held.clear();
				if ('body' in node && Array.isArray(node.body)) {
					visit(node.body as BodyNode[]);
				}
				distinct = new Set();
				continue;
			}
			if (jumpTargetLabelDeclaration(source, node.span)) {
				distinct = new Set();
			}
			if (distinct.size > 0) {
				out.set(node, { distinct: new Set(distinct) });
			}
			const toks = statementTokensAfterLeadingLabel(source, node.span);
			const words = toks.map((tok) => tok.rawText.toLowerCase());
			if (words[0] === 'set' && words[2] === '=') {
				const target = words[1];
				const value = words.slice(3).join('');
				for (const pair of [...distinct]) {
					if (pair.split('|').includes(target)) {
						distinct.delete(pair);
					}
				}
				// Add(Type:=template) can contain existing data. Only a host Add
				// establishes a distinct sheet here. Emptiness is never inferred.
				if (/^(?:(?:thisworkbook|activeworkbook|application)\.)?(?:worksheets|sheets)\.add(?:\(\))?$/.test(value)) {
					if (held.size < 32) {
						for (const sheet of held) {
							if (sheet !== target) {
								distinct.add([sheet, target].sort().join('|'));
							}
						}
					}
				} else {
					// An alias or an unknown RHS can write through another reference.
					distinct.clear();
				}
				if ((value === 'activesheet' || /^(?:\w+\.)*(?:worksheets|sheets)/.test(value)) && held.size < 32) {
					held.add(target);
				}
				continue;
			}
			// A write through ActiveSheet or a collection need not mention the
			// tracked variable. Unknown calls can also mutate or rebind sheets.
			// Keep no sheet facts across statements we do not model.
			distinct.clear();
			held.clear();
		}
	};
	visit(proc.body);
	return out;
}

/**
 * Errors the literals and a new sheet prove (issue #472, measured in Excel
 * 16.0): Intersect of literal ranges that do not meet is Nothing (91 at its
 * member), Union across two sheets raises 1004, and on a sheet just added
 * ShowAllData, SpecialCells of constants, formulas, blanks or comments,
 * AutoFilter and TextToColumns raise 1004 and Find is Nothing (91).
 */
export function checkSheetFacts(span: Span, toks: readonly VbaToken[], facts: SheetFacts | undefined, push: PushFn): void {
	const at = (from: number, to: number): Span => ({ start: span.start + toks[from].start, end: span.start + toks[to].end });
	for (let i = 0; i + 1 < toks.length; i++) {
		const word = tokenText(toks[i]);
		const owner = rangeMethodOwner(toks, i);
		if ((word === 'intersect' || word === 'union') && toks[i + 1].rawText === '(' && owner) {
			const close = matchParenFrom(toks, i + 1);
			const args = close > i + 2 ? splitTopLevelTokenGroups(toks, i + 2, ',', close) : [];
			const areas = args.map((arg) => sheetLiteralRange(arg));
			if (args.length !== 2 || areas.some((area) => !area)) {
				continue;
			}
			const [a, b] = areas as Array<{ sheet: string; area: A1Area }>;
			// Intersect raises it too (issue #680, measured in Excel 16.0).
			if (a.sheet !== b.sheet && facts?.distinct.has([a.sheet, b.sheet].sort().join('|'))) {
				const method = word === 'union' ? 'Union' : 'Intersect';
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.takesRangesOfOneSheetAnd', { method, sheet: a.sheet, sheet2: b.sheet, owner }), at(i, close));
			} else if (word === 'intersect' && a.sheet === b.sheet && toks[close + 1]?.rawText === '.' && !overlaps(a.area, b.area)) {
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.doNotMeetSoIntersectIs', { list: toks.slice(i + 2, close).map((tok) => tok.rawText).join(''), arg: toks[close + 2]?.rawText ?? '' }), at(i, close));
			}
			continue;
		}
	}
}

/**
 * The object an Intersect or Union at `i` is a method of, as Excel names it
 * in its errors: `_Global` for the bare name, `_Application` after
 * `Application.` or `Excel.Application.`. Undefined after any other dot.
 */
export function rangeMethodOwner(toks: readonly VbaToken[], i: number): string | undefined {
	if (toks[i - 1]?.rawText !== '.') {
		return '_Global';
	}
	if (tokenText(toks[i - 2]) !== 'application') {
		return undefined;
	}
	const qualified = toks[i - 3]?.rawText === '.';
	return !qualified || (tokenText(toks[i - 4]) === 'excel' && toks[i - 5]?.rawText !== '.') ? '_Application' : undefined;
}

/**
 * Whether a Set's value is an Intersect of two literal ranges of one sheet
 * that share no cell, which is Nothing: `Intersect(ws.Range("A1"),
 * ws.Range("C3"))`, through Application too (issue #680, measured in
 * Excel 16.0).
 */
export function literalIntersectIsNothing(value: readonly VbaToken[]): boolean {
	const toks = value.filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline');
	const i = toks.findIndex((tok) => tokenText(tok) === 'intersect');
	if (i < 0 || toks[i + 1]?.rawText !== '(' || rangeMethodOwner(toks, i) === undefined
		|| toks.slice(0, i).some((tok) => tok.rawText !== '.' && !['application', 'excel'].includes(tokenText(tok)))
		|| matchParenFrom(toks, i + 1) !== toks.length - 1) {
		return false;
	}
	const args = splitTopLevelTokenGroups(toks, i + 2, ',', toks.length - 1);
	const areas = args.map((arg) => sheetLiteralRange(arg));
	if (args.length !== 2 || areas.some((area) => !area)) {
		return false;
	}
	const [a, b] = areas as Array<{ sheet: string; area: A1Area }>;
	return a.sheet === b.sheet && !overlaps(a.area, b.area);
}

/** `w2.Range("A1:B2")` or `Range("A1")`: the sheet variable (or "" for none) and the area. */
function sheetLiteralRange(arg: readonly VbaToken[]): { sheet: string; area: A1Area } | undefined {
	const toks = arg.filter((tok) => tok.kind !== 'comment');
	const at = toks.length === 6 && toks[1].rawText === '.' ? 2 : toks.length === 4 ? 0 : -1;
	if (at < 0 || tokenText(toks[at]) !== 'range' || toks[at + 1]?.rawText !== '(' || toks[at + 2]?.kind !== 'stringLiteral' || toks[at + 3]?.rawText !== ')') {
		return undefined;
	}
	const area = parseA1Address(stringLiteralValue(toks[at + 2].rawText));
	return area?.valid && area.row !== undefined && area.column !== undefined ? { sheet: at === 2 ? tokenName(toks[0])?.toLowerCase() ?? '' : '', area } : undefined;
}

/** Whether two A1 areas share a cell. */
function overlaps(a: A1Area, b: A1Area): boolean {
	const box = (area: A1Area): [number, number, number, number] => [
		Math.min(area.row!, area.endRow ?? area.row!), Math.max(area.row!, area.endRow ?? area.row!),
		Math.min(area.column!, area.endColumn ?? area.column!), Math.max(area.column!, area.endColumn ?? area.column!),
	];
	const [ar1, ar2, ac1, ac2] = box(a);
	const [br1, br2, bc1, bc2] = box(b);
	return ar1 <= br2 && br1 <= ar2 && ac1 <= bc2 && bc1 <= ac2;
}

/** What each change to a workbook's sheets raises while its structure is protected (issue #684, measured in Excel 16.0). */
const STRUCTURE_ERRORS: Readonly<Record<string, () => string>> = {
	add: () => t('vba.phrase.hostArgumentsLimits.errMethodAddSheetsFailed'),
	name: () => t('vba.phrase.hostArgumentsSheets.errMethodWorksheetFailed', { method: 'Name' }),
	delete: () => t('vba.phrase.hostArgumentsSheets.errMethodWorksheetFailed', { method: 'Delete' }),
	visible: () => t('vba.phrase.hostArgumentsSheets.errMethodWorksheetFailed', { method: 'Visible' }),
	copy: () => t('vba.phrase.hostArgumentsSheets.errWorkbookProtected'),
};

/** The Protect or Unprotect arguments at `toks[3]`: its password, '' for none, undefined when not a literal. */
function protectArguments(toks: readonly VbaToken[]): { args: VbaToken[][]; named: (name: string) => VbaToken[] | undefined; passwordArg: VbaToken[] | undefined; password: string | undefined } {
	const args = toks.length > 3 ? splitTopLevelTokenGroups(toks, toks[3].rawText === '(' ? 4 : 3, ',', toks[3].rawText === '(' ? matchParenFrom(toks, 3) : toks.length) : [];
	const named = (name: string): VbaToken[] | undefined => args.find((arg) => tokenText(arg[0]) === name && arg[1]?.rawText === ':=')?.slice(2);
	const passwordArg = named('password') ?? (args[0] && args[0][1]?.rawText !== ':=' ? args[0] : undefined);
	const password = passwordArg === undefined ? '' : passwordArg.length === 1 && passwordArg[0].kind === 'stringLiteral' ? stringLiteralValue(passwordArg[0].rawText) : undefined;
	return { args, named, passwordArg, password };
}

/**
 * The sheets the code just protected, with their password, and the faults
 * that follow (issue #471, measured in Excel 16.0): `w2.Unprotect` with
 * another password raises 1004. Cell write checks are retired: locked flags,
 * editable ranges and runtime aliases are not established by Protect alone.
 * Unprotect through any reference or an unmodeled operation ends all facts.
 *
 * The workbooks whose structure the code protected (issue #684, measured
 * in Excel 16.0): `wb.Protect "pw"`, Structure True unless given False.
 * Adding a sheet to it raises 1004, and so does renaming, deleting, hiding
 * or copying a sheet the code took from it, until Unprotect.
 */
export function checkProtectedSheets(source: string, proc: ProcedureNode, activity: ConditionalActivityTracker | undefined, push: PushFn): void {
	// A failed Protect/Unprotect can leave a different state under a handler.
	if (/\bon\s+error\b/i.test(source.slice(proc.span.start, proc.span.end))) { return; }
	let protectedSheets = new Map<string, string>();
	let protectedBooks = new Map<string, string>();
	// The workbooks by name, and which one each sheet variable was taken from.
	const books = new Set(['activeworkbook', 'thisworkbook']);
	let sheetBooks = new Map<string, string>();
	const forgetAll = (): void => {
		protectedSheets = new Map();
		protectedBooks = new Map();
		sheetBooks = new Map();
	};
	const visit = (list: readonly BodyNode[]): void => {
		for (const node of list) {
			if (activity?.isInactive(node.span)) {
				continue;
			}
			if (!isLeafStatement(node)) {
				// Conditions and loop headers can change protection through calls.
				forgetAll();
				if ('body' in node && Array.isArray(node.body)) {
					visit(node.body as BodyNode[]);
				}
				forgetAll();
				continue;
			}
			if (jumpTargetLabelDeclaration(source, node.span)) {
				forgetAll();
			}
			const toks = statementTokensAfterLeadingLabel(source, node.span);
			const words = toks.map((tok) => tok.rawText.toLowerCase());
			const sheet = words[0];
			const at = (from: number, to: number): Span => ({ start: node.span.start + toks[from].start, end: node.span.start + toks[to].end });
			// A bare getter on an assignment RHS can change protection too.
			const eq = toks.findIndex(tok => tok.rawText === '=');
			if (words[0] !== 'set' && eq >= 0 && toks.slice(eq + 1).some(tok => tok.kind === 'identifier'
				&& !['xlsheethidden', 'xlsheetveryhidden', 'xlsheetvisible'].includes(tokenText(tok)))) {
				forgetAll();
				continue;
			}
			// An argument or RHS helper may unprotect before the operation runs.
			// Only sheet collection lookups are modeled across parentheses here.
			if (toks.some((tok, i) => tokenName(tok) && toks[i + 1]?.rawText === '(' && !['sheets', 'worksheets'].includes(tokenText(tok)))) {
				forgetAll();
				continue;
			}
			// Another workbook made active: what ActiveWorkbook was is not known.
			if (words.includes('activate') || words.includes('workbooks')) {
				protectedBooks.delete('activeworkbook');
				for (const [name, book] of [...sheetBooks]) {
					if (book === 'activeworkbook') {
						sheetBooks.delete(name);
					}
				}
			}
			// Adding a sheet to a workbook whose structure is protected.
			for (let i = 0; i + 2 < toks.length; i++) {
				if ((words[i] === 'worksheets' || words[i] === 'sheets') && words[i + 1] === '.' && words[i + 2] === 'add') {
					const book = words[i - 1] === '.' ? (books.has(words[i - 2]) && words[i - 3] !== '.' ? words[i - 2] : undefined) : 'activeworkbook';
					if (book && protectedBooks.has(book)) {
						push('hostArgumentOutOfRange', t('vba.diag.hostArguments.hasItsStructureProtectedHereSo', { arg: book === 'activeworkbook' && words[i - 1] !== '.' ? t('vba.phrase.hostArgumentsSheets.theActiveWorkbook') : `'${toks[i - 2].rawText}'`, add: STRUCTURE_ERRORS.add() }), at(words[i - 1] === '.' ? i - 2 : i, i + 2));
					}
				}
			}
			if (words[0] === 'set' && words[2] === '=') {
				const target = words[1];
				const value = words.slice(3);
				// A Set RHS may call a helper or expose an alias of a protected
				// object. Do not preserve protection facts across it.
				forgetAll();
				books.delete(target);
				if (value[0] === 'workbooks' || ((value[0] === 'activeworkbook' || value[0] === 'thisworkbook') && value.length === 1)) {
					books.add(target);
				}
				// `Set ws = wb.Worksheets(1)`, `Worksheets.Add`, `ActiveSheet`.
				const qualified = books.has(value[0]) && value[1] === '.';
				const rest = qualified ? value.slice(2) : value;
				if (rest[0] === 'activesheet' ? rest.length === 1 : (rest[0] === 'worksheets' || rest[0] === 'sheets') && (rest[1] === '(' || (rest[1] === '.' && rest[2] === 'add'))) {
					sheetBooks.set(target, qualified ? value[0] : 'activeworkbook');
				}
				continue;
			}
			if (books.has(sheet) && words[1] === '.' && (words[2] === 'protect' || words[2] === 'unprotect')) {
				const { args, named, passwordArg, password } = protectArguments(toks);
				if (words[2] === 'protect') {
					const structureArg = named('structure') ?? (args[1] && args[1][1]?.rawText !== ':=' ? args[1] : undefined);
					const structure = structureArg === undefined ? 'true' : structureArg.length === 1 ? tokenText(structureArg[0]) : undefined;
					if (password !== undefined && structure === 'true') {
						protectedBooks.set(sheet, password);
					} else {
						protectedBooks.delete(sheet);
					}
				} else {
					const held = protectedBooks.get(sheet);
					// Another variable may name the same workbook or one of its sheets.
					forgetAll();
					if (held !== undefined && held !== '' && password !== undefined && password !== held && passwordArg) {
						push('hostArgumentOutOfRange', t('vba.diag.hostArguments.wasProtectedWithAnotherPasswordWhich', { token: toks[0].rawText }), at(2, toks.length - 1));
						continue;
					}
					protectedBooks.delete(sheet);
				}
				continue;
			}
			// Renaming, deleting, hiding or copying a sheet of a protected workbook.
			const book = sheetBooks.get(sheet);
			if (book && protectedBooks.has(book) && words[1] === '.') {
				const change = (words[2] === 'name' || words[2] === 'visible') && words[3] === '=' ? words[2]
					: words[2] === 'delete' && toks.length === 3 ? 'delete'
						: words[2] === 'copy' ? 'copy' : undefined;
				if (change) {
					push('hostArgumentOutOfRange', t('vba.diag.hostArguments.isASheetOfAWorkbook', { token: toks[0].rawText, arg: STRUCTURE_ERRORS[change]() }), at(0, 2));
					continue;
				}
			}
			if (words[1] === '.' && (words[2] === 'protect' || words[2] === 'unprotect')) {
				const { named, passwordArg, password } = protectArguments(toks);
				if (words[2] === 'protect') {
					const uiOnly = named('userinterfaceonly');
					if (password === undefined || (uiOnly && tokenText(uiOnly[0]) !== 'false')) {
						protectedSheets.delete(sheet);
					} else {
						protectedSheets.set(sheet, password);
					}
				} else {
					const held = protectedSheets.get(sheet);
					// Unprotect through ActiveSheet or an alias invalidates every fact.
					forgetAll();
					// A sheet protected with no password takes any (issue #684).
					if (held !== undefined && held !== '' && password !== undefined && password !== held && passwordArg) {
						push('hostArgumentOutOfRange', t('vba.diag.hostArguments.wasProtectedWithAnotherPasswordWhich', { token: toks[0].rawText }), at(2, toks.length - 1));
						continue;
					}
					protectedSheets.delete(sheet);
				}
				continue;
			}
			// Locked flags, editable ranges and other references are not known.
			// Do not infer that cell writes fail from Protect alone, and keep no
			// protection facts across operations we do not model.
			forgetAll();
		}
	};
	visit(proc.body);
}

/** `Worksheets(1).Name = "a:b"`: the receiver's type and the literal decide. */
export function checkSheetNameAssignment(
	source: string,
	span: Span,
	toks: readonly VbaToken[],
	memberCtx: MemberCompletionContext,
	sourceNames: ReadonlySet<string>,
	push: PushFn,
): void {
	const n = toks.length;
	const eq = toks.findIndex((tok) => tok.rawText === '=');
	if (eq < 2 || eq === n - 1 || tokenText(toks[eq - 1]) !== 'name' || toks[eq - 2].rawText !== '.') {
		return;
	}
	// Only assignments (`Worksheets(1).Name = ""`, `Let ws.Name = ""`), not
	// comparisons in calls/Print (`Debug.Print Worksheets(1).Name = ""`, `MsgBox ActiveSheet.Name = "History"`).
	let lhs = tokenText(toks[0]) === 'let' ? 1 : 0;
	if (toks[lhs]?.rawText === '.') {
		lhs++;
	}
	while (lhs < eq) {
		if (!tokenName(toks[lhs])) {
			return;
		}
		lhs++;
		while (lhs < eq && toks[lhs]?.rawText === '(') {
			const close = matchParenFrom(toks, lhs);
			if (close < 0 || close >= eq) {
				return;
			}
			lhs = close + 1;
		}
		if (lhs === eq) {
			break;
		}
		if ((toks[lhs]?.rawText !== '.' && toks[lhs]?.rawText !== '!') || toks[lhs].start > toks[lhs - 1].end) {
			return;
		}
		lhs++;
	}
	const name = spelledOutText(toks.slice(eq + 1), sourceNames);
	if (name === undefined) {
		return;
	}
	const resolved = resolveReceiverTypeAt(source, span.start + toks[eq - 2].end, memberCtx);
	// `Worksheets(1)` is a one-part union, `Sheets(1)` a Worksheet-or-Chart union: both are sheets.
	const parts = resolved ? (resolved.startsWith('union:') ? resolved.slice('union:'.length).split('|') : [resolved]) : [];
	if (parts.length === 0 || !parts.every((part) => part === 'Excel.Worksheet' || part === 'Excel.Chart')) {
		return;
	}
	let problem: string | undefined;
	let error = t('vba.phrase.hostArgumentsSheets.errInvalidSheetName');
	if (name.length === 0) {
		problem = t('vba.phrase.hostArgumentsSheets.sheetNameBlank');
	} else if (name.length > SHEET_NAME_MAX) {
		problem = t('vba.phrase.hostArgumentsSheets.sheetNameTooLong', { max: SHEET_NAME_MAX, length: name.length });
	} else if (SHEET_NAME_FORBIDDEN.test(name)) {
		problem = t('vba.phrase.hostArgumentsSheets.sheetNameForbiddenChars');
	} else if (name.toLowerCase() === 'history') {
		problem = t('vba.phrase.hostArgumentsSheets.sheetNameReservedHistory');
		error = t('vba.phrase.hostArgumentsSheets.errHistoryReserved');
	} else if (name.startsWith("'") || name.endsWith("'")) {
		problem = t('vba.phrase.hostArgumentsSheets.sheetNameApostrophe');
	}
	if (problem) {
		push('sheetNameInvalid', t('vba.diag.hostArguments.excelRefusesThisNameThisWill', { problem, error }), { start: span.start + toks[eq + 1].start, end: span.start + toks[n - 1].end });
	}
}

/**
 * The text an expression spells out from literals alone: a string
 * literal, `String$(32, "a")`, `Space$(3)`, and `&` between them (issue
 * #276). Undefined for anything else, or when the module declares its
 * own String or Space.
 */
function spelledOutText(toks: readonly VbaToken[], sourceNames: ReadonlySet<string>): string | undefined {
	const parts: VbaToken[][] = [[]];
	let depth = 0;
	for (const tok of toks) {
		if (tok.kind === 'comment') {
			continue;
		}
		depth += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
		if (depth === 0 && tok.rawText === '&') {
			parts.push([]);
		} else {
			parts[parts.length - 1].push(tok);
		}
	}
	let out = '';
	for (const written of parts) {
		// `String$` lexes as String and a `$`.
		const part = written[1]?.rawText === '$' ? [written[0], ...written.slice(2)] : written;
		if (part.length === 1 && part[0].kind === 'stringLiteral') {
			out += stringLiteralValue(part[0].rawText);
			continue;
		}
		const fn = tokenText(part[0]).replace(/\$$/, '');
		const count = part[2]?.kind === 'integerLiteral' ? parseVbaIntegerLiteral(part[2].rawText) : undefined;
		if (sourceNames.has(fn) || part[1]?.rawText !== '(' || count === undefined || count < 0 || count > 1000) {
			return undefined;
		}
		if (fn === 'space' && part.length === 4 && part[3].rawText === ')') {
			out += ' '.repeat(count);
		} else if (fn === 'string' && part.length === 6 && part[3].rawText === ',' && part[4].kind === 'stringLiteral' && part[5].rawText === ')' && stringLiteralValue(part[4].rawText) !== '') {
			out += stringLiteralValue(part[4].rawText)[0].repeat(count);
		} else {
			return undefined;
		}
	}
	return out;
}
