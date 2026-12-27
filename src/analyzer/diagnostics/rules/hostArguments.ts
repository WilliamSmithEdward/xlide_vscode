// Rule family: host object model arguments the code proves wrong (issue #122).
//
// Office collections are 1-based, a cell has a row and a column of at least
// 1, and a sheet name has a spelling Excel enforces. Every case here was
// measured through pyVBAharness on 2026-09-26 in Excel, Word and PowerPoint
// 16.0 (build 20326): each compiles and raises every time it runs, whatever
// the document holds.
//
//  - host-argument-out-of-range
//      Index 0 or below into a host collection: Worksheets(0), Sheets(0),
//      Workbooks(0), Names(0), Charts(0), Windows(0), ListObjects(0),
//      Comments(0), Hyperlinks(0), CommandBars(0), AddIns(0), Worksheets.Item(0)
//      -> 9 in Excel; Shapes(0) -> -2147024809; PivotTables(0) -> 1004; a
//      Range-valued collection (Rows, Columns, Areas, Cells) -> 1004.
//      Paragraphs(0), Documents(0), Tables(0), Sections(0), Words(0), ...
//      -> 5941 in Word (Shapes(0) -> -2147024809). Slides(0), Presentations(0),
//      Shapes(0), Designs(0), Slides.Add 0 -> -2147188160 in PowerPoint.
//      Cells(0, 1), Cells(1, 0), Cells(0) -> 1004. Range("$A$0"),
//      Range("A$0"), Range("Sheet1!$A$0"), Range("0:0"), Range("$XFE:$XFE")
//      -> 1004; Range("A:A") and Range("XFD1048576") run. Range("A0"),
//      Range("A1048577") and Range("XFE1") raise 1004 too, but only while
//      no workbook name is spelled that way, so they are not judged (measured
//      2026-10-01): A0, XFE1, A1048577 and XFE are names Names.Add accepts,
//      and Range then finds them, alone, in "A0:D4", in Range("A0", "D4")
//      and after "Sheet1!". A name cannot hold `$` or start with a digit.
//      Range("A1").Offset(-1, 0), Range("A1").Offset(0, -1) -> 1004;
//      Range("B2").Offset(-1, -1) runs. Resize(0, 1), Resize(1, 0), Resize(0),
//      Resize(-1, 1) -> 1004. Past the bottom and right edges (issue #182,
//      measured 2026-09-29): Cells(1048577, 1), Cells(1, 16385), Rows(1048577),
//      Columns(16385), Range("A1048576").Offset(1, 0),
//      Range("A2").Resize(1048576), Range("B2").Cells(1048576, 1) and
//      Range("A5").Rows(1048573) -> 1004; Cells(1048576, 16384) and
//      Range("A2").Offset(0) or Offset(-1) run. On a range, Cells, Item, Rows
//      and Columns count from its top-left cell (issue #275, measured
//      2026-10-01): Range("C3").Cells(-1, -1) is A1, Range("B2:C3").Rows(0)
//      is B1:C1, and one index w columns wide is Cells((i - 1) \ w + 1,
//      (i - 1) Mod w + 1), so Range("B2:C3").Cells(0) is A2. Each raises
//      1004 only where it lands above row 1 or left of column A:
//      Range("A1").Cells(0), Range("B2").Cells(-1). A range the code does not
//      spell out, a variable or ActiveCell, is not judged.
//      ActiveDocument.Range(-1, 0), Range(0, -1),
//      Range(1, 0) -> 4608 in Word; Range(0, 0) runs.
//      Range("") and Range(" ") -> 1004 (issue #276). A name that looks
//      like an address past the sheet, ZZZZ1, may be a workbook name, and
//      Range("A1:ZZZZ1") then runs, so it is not judged.
//      ActiveSheet.Shapes(0) and Sheets(1).Shapes(0) -> -2147024809: a
//      Worksheet and a Chart both have Shapes (issue #276).
//  - sheet-name-invalid
//      Worksheets(1).Name = "a:b", "", a 32-character name, or a name holding
//      any of : \ / ? * [ ] -> 1004. A 31-character name runs. "History" in
//      any case, and an apostrophe first or last, -> 1004, and so does a
//      name String$, Space$ or & spell out (issue #276, measured
//      2026-10-01); "History ", "History1" and "a'b" run.
//  - multi-cell-range-as-scalar
//      A multi-cell address literal is an array when read as a value:
//      `s = Range("A1:B2")` with s As String (or Long, Integer, Double,
//      Boolean, Date), `s = Range("A1:B2").Value`, `Range("A1:B2") = 5`,
//      `< 5`, `+ 1`, `& "x"` -> 13. A single-cell address runs.

import type { HostObjectModel } from '../../host/excelObjectModel';
import {
	getHostMembers,
	getHostType,
	resolveHostGlobal,
	resolveHostGlobalMember,
	resolveHostMember,
} from '../../host/hostModel';
import { resolveReceiverTypeAt, type MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { ProcedureNode, Span } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { checkEachCounterPass, loopCountersAt } from '../loopCounters';
import { knownLocalLiteralValuesAt, typeEnvironmentFor, type KnownLocalValue } from '../typeInference';
import {
	matchParenFrom,
	statementTokens,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import {
	checkExcelCallee,
	firstExecutableTokenIndexOfMemberCall,
	integerLiteralValue,
	literalString,
	parseA1Address,
	RANGE_COORDINATE_MEMBERS,
	RANGE_RELATIVE_MEMBERS,
	receiverStart,
	splitTopLevel,
	type HostCallee,
} from './hostArgumentsExcel';
import {
	checkProtectedSheets,
	checkSheetFacts,
	checkSheetNameAssignment,
	literalIntersectIsNothing,
	rangeMethodOwner,
	sheetFactsAt,
} from './hostArgumentsSheets';
import {
	chainText,
	checkArgumentLimits,
	checkBeforeAndAfter,
	checkExcelMethodArguments,
	checkInsertionPosition,
	checkWordNames,
	countOffset,
} from './hostArgumentsLimits';
import { t } from '../../i18n';

export { literalIntersectIsNothing, rangeMethodOwner };

export function checkHostArguments(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	memberCtx: MemberCompletionContext,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): ProcedureStatementVisitor {
	const model = memberCtx.model;
	const host = model?.hostName ?? 'Excel';
	if (host !== 'Excel' && host !== 'Word' && host !== 'PowerPoint') {
		return () => undefined;
	}
	const moduleNames = new Set<string>();
	const moduleArrays = new Set<string>();
	for (const child of symbols.root.children ?? []) {
		if (child.isArray) {
			moduleArrays.add(child.name.toLowerCase());
		}
	}
	for (const child of symbols.root.children ?? []) {
		moduleNames.add(child.name.toLowerCase());
	}
	// A Public procedure of another module named Cells, Worksheets or Range
	// takes the call from Excel's (issue #280, measured in Excel 16.0).
	for (const type of memberCtx.projectClassMembers ?? []) {
		if (type.kind === 'standardModule') {
			for (const member of type.members) {
				moduleNames.add(member.name.toLowerCase());
			}
		}
	}
	return (proc: ProcedureNode) => {
		const env = typeEnvironmentFor(symbols, proc);
		const sourceNames = new Set(moduleNames);
		for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
			sourceNames.add(child.name.toLowerCase());
		}
		// A single-line If is one span here: its branches would otherwise be
		// walked twice, once inside the whole statement and once on their own.
		// Array variables, so a range read into one is named as an array. A
		// local shadows a module-level name.
		const arrays = new Set(moduleArrays);
		for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
			if (child.isArray) {
				arrays.add(child.name.toLowerCase());
			} else {
				arrays.delete(child.name.toLowerCase());
			}
		}
		// `Cells(r, 1)` inside `For r = 0 To 3`: each pass's value (issue #200).
		const counters = loopCountersAt(source, proc.body, activity);
		// A local known to hold one value here: `r = 0` then `Cells(r, 1)`
		// (issue #345, measured in Excel 16.0).
		let valuesAt: ReturnType<typeof knownLocalLiteralValuesAt> | undefined;
		let factsAt: ReturnType<typeof sheetFactsAt> | undefined;
		// A sheet the code just protected (issue #471).
		if (host === 'Excel' && /\.\s*protect\b/i.test(source.slice(proc.span.start, proc.span.end))) {
			checkProtectedSheets(source, proc, activity, push);
		}
		return (stmt) => {
			const stmtCounters = counters.get(stmt);
			const known = (valuesAt ??= knownLocalLiteralValuesAt(source, proc, symbols, activity))(stmt);
			const heldBy = (arg: readonly VbaToken[]): KnownLocalValue | undefined => {
				const toks = arg.filter((tok) => tok.kind !== 'comment');
				const held = toks.length === 1 ? known.get(tokenName(toks[0])?.toLowerCase() ?? '') : undefined;
				return held && !held.contentMutated ? held : undefined;
			};
			const knownNumber = (arg: readonly VbaToken[]): number | undefined => {
				const held = heldBy(arg);
				return held?.kind === 'number' && Number.isInteger(held.value) ? held.value as number : undefined;
			};
			const stringOf = (arg: readonly VbaToken[]): string | undefined => {
				const held = heldBy(arg);
				return literalString(arg) ?? (held?.kind === 'string' ? held.value as string : undefined);
			};
			const literalOrKnown = (arg: readonly VbaToken[]): number | undefined => integerLiteralValue(arg) ?? knownNumber(arg);
			// Intersect and Union of literal ranges, and a sheet the code just added (issue #472).
			if (host === 'Excel' && !['intersect', 'union', 'range', 'worksheets', 'sheets', 'thisworkbook', 'activeworkbook', 'application'].some(name => sourceNames.has(name))) {
				checkSheetFacts(stmt.span, statementTokens(source, stmt.span), (factsAt ??= sheetFactsAt(source, proc, activity)).get(stmt), push);
			}
			if (!stmtCounters) {
				checkSpan(source, stmt.span, host, model, memberCtx, env, arrays, sourceNames, literalOrKnown, push, stringOf);
				return;
			}
			checkEachCounterPass(source, stmt.span, stmtCounters, () => undefined, (values, report) => {
				const valueOf = (arg: readonly VbaToken[]): number | undefined => {
					const literal = integerLiteralValue(arg);
					if (literal !== undefined || values.size === 0) {
						return literal ?? knownNumber(arg);
					}
					const toks = arg.filter((tok) => tok.kind !== 'comment');
					return toks.length === 1 ? values.get(tokenName(toks[0])?.toLowerCase() ?? '') ?? knownNumber(arg) : undefined;
				};
				checkSpan(source, stmt.span, host, model, memberCtx, env, arrays, sourceNames, valueOf, report, stringOf);
			}, push);
		};
	};
}

// Word collection contents and character limits are runtime state. A new
// document can inherit template contents and be edited through other references.
// Do not infer positive indexing bounds from Documents.Add or Content.Text.

function checkSpan(
	source: string,
	span: Span,
	host: 'Excel' | 'Word' | 'PowerPoint',
	model: HostObjectModel | undefined,
	memberCtx: MemberCompletionContext,
	env: ReadonlyMap<string, string>,
	arrays: ReadonlySet<string>,
	sourceNames: ReadonlySet<string>,
	valueOf: (arg: readonly VbaToken[]) => number | undefined,
	push: PushFn,
	stringOf: (arg: readonly VbaToken[]) => string | undefined = literalString,
): void {
	const toks = statementTokens(source, span);
	const at = (from: number, to: number): Span => ({ start: span.start + toks[from].start, end: span.start + toks[to].end });
	if (host === 'Excel') {
		checkSheetNameAssignment(source, span, toks, memberCtx, sourceNames, push);
		// `Range("A1:B2").Areas(2)`: an address with no comma is one area
		// (issue #278, measured in Excel 16.0: 1004).
		for (let i = 0; i + 8 < toks.length; i++) {
			if (tokenText(toks[i]) !== 'range' || (sourceNames.has('range') && toks[i - 1]?.rawText !== '.') || toks[i + 1].rawText !== '(' || toks[i + 2].kind !== 'stringLiteral' || toks[i + 3].rawText !== ')' || toks[i + 4].rawText !== '.'
				|| tokenText(toks[i + 5]) !== 'areas' || toks[i + 6].rawText !== '(' || toks[i + 7].kind !== 'integerLiteral' || toks[i + 8].rawText !== ')') {
				continue;
			}
			const address = toks[i + 2].rawText.slice(1, -1);
			const index = Number(toks[i + 7].rawText.replace(/[%&^]$/, ''));
			const callee = hostCalleeAt(source, span, toks, i, model, memberCtx, sourceNames);
			const excelRange = callee && ['global', 'Excel.Worksheet', 'Excel.Application', 'Excel.Range'].includes(callee.receiver);
			// Out-of-grid spellings such as A0 or XFE1 can be defined names
			// referring to multiple areas; a source-defined Range can do so too.
			if (excelRange && parseA1Address(address)?.valid === true && /^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/.test(address) && index > 1) {
				push('hostArgumentOutOfRange', t('vba.diag.hostArguments.rangeIsOneAreaSoAreas', { address, index }), at(i + 7, i + 7));
			}
		}
		checkBeforeAndAfter(source, span, toks, memberCtx, push);
	}
	for (let i = 0; i < toks.length; i++) {
		const callee = hostCalleeAt(source, span, toks, i, model, memberCtx, sourceNames);
		if (!callee) {
			continue;
		}
		const calleeSpan = at(callee.nameIndex, callee.closeIndex);
		const lower = callee.name.toLowerCase();
		// Index 0 into a 1-based collection, `Worksheets(0)` or `Worksheets.Item(0)`.
		const collection = lower === 'item' && isCollectionType(callee.receiver, model)
			? callee.receiver
			: callee.returns && isCollectionType(callee.returns, model) && callee.openIndex > 0 ? callee.returns : undefined;
		const relative = host === 'Excel' && callee.receiver === 'Excel.Range' && RANGE_RELATIVE_MEMBERS.has(lower);
		if (collection && callee.args.length === 1 && !RANGE_COORDINATE_MEMBERS.has(lower) && !relative) {
			const index = valueOf(callee.args[0]);
			// Word.Styles (WdBuiltinStyle) and Word.Borders (WdBorderType) accept
			// negative enum indices (-1, -2, ...); only 0 is out of range.
			const allowsNegativeIndex = collection === 'Word.Styles' || collection === 'Word.Borders';
			if (index !== undefined && (allowsNegativeIndex ? index === 0 : index < 1)) {
				const error = collectionIndexError(host, collection, model);
				push(
					'hostArgumentOutOfRange',
					t('vba.diag.hostArguments.indexIsNeverAnElementCollections', { index, host, number: error.number, error: error.text }),
					at(callee.openIndex + 1, callee.closeIndex - 1),
				);
				continue;
			}
			// `Worksheets(Worksheets.Count + 1)`: past the last element (issue
			// #309, measured in Excel and Word 16.0).
			const chain = chainText(toks, receiverStart(toks, callee.nameIndex), lower === 'item' ? callee.nameIndex - 2 : callee.nameIndex);
			const past = chain ? countOffset(callee.args[0], chain) : undefined;
			if (past !== undefined && past >= 1) {
				const error = collectionIndexError(host, collection, model);
				push(
					'hostArgumentOutOfRange',
					t('vba.diag.hostArguments.countIsPastTheLastElement', { chain, past, number: error.number, error: error.text }),
					at(callee.openIndex + 1, callee.closeIndex - 1),
				);
				continue;
			}
		}
		checkArgumentLimits(span, callee, valueOf, push);
		checkInsertionPosition(span, toks, callee, valueOf, push);
		if (host === 'Word') {
			checkWordNames(span, callee, stringOf, push);
		}
		if (host === 'Excel') {
			checkExcelMethodArguments(span, toks, callee, stringOf, push);
			checkExcelCallee(source, span, toks, callee, calleeSpan, env, arrays, sourceNames, valueOf, push, stringOf);
		} else if (host === 'Word') {
			if (lower === 'range' && callee.receiver === 'Word.Document' && callee.openIndex > 0) {
				const start = callee.args[0] ? valueOf(callee.args[0]) : undefined;
				const end = callee.args[1] ? valueOf(callee.args[1]) : undefined;
				const bad = (start !== undefined && start < 0) || (end !== undefined && end < 0) || (start !== undefined && end !== undefined && end < start);
				if (bad) {
					push(
						'hostArgumentOutOfRange',
						t('vba.diag.hostArguments.documentRangeTakesCharacterPositionsFrom'),
						at(callee.openIndex + 1, callee.closeIndex - 1),
					);
				}
			}
		}
	}
}

/**
 * The host member a name-with-arguments at `toks[i]` calls: a bare host
 * global (`Worksheets(0)`, `Cells(0, 1)`), a member of the hidden Global
 * interface (`Rows(0)`, `Names(0)`), or a member of a resolved receiver
 * (`ActiveDocument.Paragraphs(0)`, `Range("A1").Offset(-1, 0)`). A name the
 * module or procedure declares is the source's, not the host's.
 */
function hostCalleeAt(
	source: string,
	span: Span,
	toks: readonly VbaToken[],
	i: number,
	model: HostObjectModel | undefined,
	memberCtx: MemberCompletionContext,
	sourceNames: ReadonlySet<string>,
): HostCallee | undefined {
	const name = tokenName(toks[i]);
	if (!name) {
		return undefined;
	}
	const qualified = toks[i - 1]?.rawText === '.';
	const parenthesized = toks[i + 1]?.rawText === '(';
	let openIndex = -1;
	let closeIndex: number;
	let args: VbaToken[][];
	if (parenthesized) {
		openIndex = i + 1;
		closeIndex = matchParenFrom(toks, openIndex);
		if (closeIndex < 0) {
			return undefined;
		}
		args = splitTopLevel(toks.slice(openIndex + 1, closeIndex));
	} else if (qualified && i === firstExecutableTokenIndexOfMemberCall(toks, i) && toks[i + 1] && toks[i + 1].rawText !== '.' && toks[i + 1].rawText !== '=') {
		// Statement form: `ActivePresentation.Slides.Add 0, ppLayoutBlank`.
		closeIndex = toks.length - 1;
		args = splitTopLevel(toks.slice(i + 1));
	} else {
		return undefined;
	}
	if (!qualified) {
		if (sourceNames.has(name.toLowerCase()) || !parenthesized) {
			return undefined;
		}
		const globalType = resolveHostGlobal(name, model);
		if (globalType) {
			return { name, returns: globalType, receiver: 'global', nameIndex: i, openIndex, closeIndex, args };
		}
		const member = resolveHostGlobalMember(name, model);
		if (member) {
			return { name, returns: member.returns, receiver: 'global', nameIndex: i, openIndex, closeIndex, args };
		}
		return undefined;
	}
	const typed = hostReceiverTypes(resolveReceiverTypeAt(source, span.start + toks[i - 1].end, memberCtx), model);
	const resolved = typed.length > 0 ? typed : hostReceiverTypes(rangeItemType(source, span, toks, i - 1, memberCtx), model);
	// Of a union, only a part that has the member can run the call: the
	// member is judged on the one part that has it. `ActiveSheet` is a
	// Worksheet or a Chart, and only a Worksheet has Cells (issue #182).
	const having = resolved.filter((part) => resolveHostMember(part, name, model));
	// Parts that share the member and its type are judged as one:
	// `ActiveSheet.Shapes(0)` on a Worksheet or a Chart (issue #276).
	const returns = new Set(having.map((part) => resolveHostMember(part, name, model)!.returns));
	if (having.length === 0 || (having.length > 1 && (returns.size !== 1 || returns.has(undefined)))) {
		return undefined;
	}
	const receiver = having[0];
	const member = resolveHostMember(receiver, name, model)!;
	return { name, returns: member.returns, receiver, nameIndex: i, openIndex, closeIndex, args };
}

/**
 * `r.Item(1)` before the dot at `dotIndex`, with r a Range: a Range too,
 * though the model types Item as a Variant (issue #559, measured in Excel
 * 16.0).
 */
function rangeItemType(source: string, span: Span, toks: readonly VbaToken[], dotIndex: number, memberCtx: MemberCompletionContext): string | undefined {
	if (toks[dotIndex]?.rawText !== '.' || toks[dotIndex - 1]?.rawText !== ')') {
		return undefined;
	}
	const close = dotIndex - 1;
	const open = toks.findIndex((tok, k) => tok.rawText === '(' && matchParenFrom(toks, k) === close);
	if (open < 3 || tokenText(toks[open - 1]) !== 'item' || toks[open - 2].rawText !== '.') {
		return undefined;
	}
	return resolveReceiverTypeAt(source, span.start + toks[open - 2].end, memberCtx) === 'Excel.Range' ? 'Excel.Range' : undefined;
}

/**
 * The host types a resolved receiver may be. A one-part union - what a
 * collection's Object-declared Item gives, `Worksheets(1)` (issue #114) - is
 * its part. A union with any part the model does not know is not judged.
 */
function hostReceiverTypes(resolved: string | undefined, model: HostObjectModel | undefined): string[] {
	if (!resolved) {
		return [];
	}
	const parts = resolved.startsWith('union:') ? resolved.slice('union:'.length).split('|') : [resolved];
	return parts.every((part) => getHostType(part, model)) ? parts : [];
}

function isCollectionType(type: string, model: HostObjectModel | undefined): boolean {
	const members = getHostMembers(type, model);
	return members.some((m) => m.name === 'Item') && members.some((m) => m.name === 'Count');
}

function collectionIndexError(
	host: 'Excel' | 'Word' | 'PowerPoint',
	collection: string,
	model: HostObjectModel | undefined,
): { number: string; text: string } {
	const bare = collection.slice(collection.indexOf('.') + 1);
	if (host === 'PowerPoint') {
		return { number: '-2147188160', text: t('vba.phrase.hostArguments.integerOutOfRange') };
	}
	if (bare === 'Shapes') {
		return { number: '-2147024809', text: t('vba.phrase.hostArguments.indexIntoCollectionOutOfBounds') };
	}
	if (host === 'Word') {
		return { number: '5941', text: t('vba.phrase.hostArguments.requestedCollectionMemberNotExist') };
	}
	if (bare === 'PivotTables' || bare === 'Range' || resolveHostMember(collection, 'Item', model)?.returns === 'Excel.Range') {
		return { number: '1004', text: t('vba.vbeError.applicationDefinedOrObjectDefinedError') };
	}
	return { number: '9', text: t('vba.vbeError.subscriptOutOfRange') };
}
