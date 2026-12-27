// Rule: an object used after the statement that deletes or closes it (issue
// #294, each measured in Excel 16.0).
//
// `ws.Delete` leaves the variable referring to a sheet that is gone: a
// member of it then raises -2147221080, "Method 'Name' of object
// '_Worksheet' failed", and a Range taken from it before raises 424. A
// closed Workbook raises the same -2147221080; a deleted Shape or Name 424;
// an Unlisted ListObject 1004. `ws Is Nothing` still runs and gives False,
// and a new `Set` ends what is known.
//
// A sheet or Range taken from a workbook before it closed is gone with it,
// and so are a closed Word document (5825) and the Ranges taken from it, a
// closed PowerPoint presentation, a deleted Slide and a Slide of a closed
// presentation (-2147188720) (issue #683, measured in Excel, Word and
// PowerPoint 16.0).
//
// What Erase leaves in a Variant that held an array is the array rules'
// (issue #420).
//
// Only a straight run of a procedure's statements is followed: a block that
// names a variable ends what is known of it.

import { lineIndexOf, lineStartOffsets } from '../../../vbaSourceScan';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ModuleNode , ProcedureNode } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { normalizeType } from '../typeInference';
import { statementLabelDeclaration } from '../../flow/procedureLabels';
import { selectArms } from '../blockHeaders';
import { activeModuleMembers, isInactiveNode, matchParenFrom, statementTokensAfterLeadingLabel, tokenName, tokenText } from '../walker';
import { t } from '../../i18n';

type EndingAction = 'closed' | 'unlisted' | 'deleted';
type DerivedKind = 'range' | 'sheet' | 'slide';

/** What a successful deletion/closure raises. Cancellable operations cannot
 * establish ended-object state: Excel prompts and Office BeforeClose events
 * can leave the object alive without raising an error. */
const ENDINGS: Readonly<Record<string, { verb: string; error: (member: string) => string; cancellable?: boolean }>> = {
	worksheet: { cancellable: true, verb: 'delete', error: (member) => t('vba.phrase.deletedObjects.errWorksheetMethodFailed', { member }) },
	workbook: { cancellable: true, verb: 'close', error: (member) => t('vba.phrase.deletedObjects.errWorkbookMethodFailed', { member }) },
	shape: { verb: 'delete', error: () => t('vba.vbeError.runtimeError424Code') },
	name: { verb: 'delete', error: () => t('vba.vbeError.runtimeError424Code') },
	listobject: { verb: 'unlist', error: () => t('vba.vbeError.runtimeError1004Code') },
	// Word and PowerPoint (issue #683, measured in Word and PowerPoint 16.0).
	document: { cancellable: true, verb: 'close', error: () => t('vba.phrase.deletedObjects.errDocumentDeleted') },
	presentation: { cancellable: true, verb: 'close', error: () => t('vba.phrase.deletedObjects.errPresentationDoesNotExist') },
	slide: { verb: 'delete', error: () => t('vba.phrase.deletedObjects.errSlideDoesNotExist') },
};

/** Members of a sheet that give a Range of it. */
const SHEET_RANGES: ReadonlySet<string> = new Set(['range', 'cells', 'rows', 'columns', 'usedrange']);

/** Members of a workbook that give one of its sheets. */
const WORKBOOK_SHEETS: ReadonlySet<string> = new Set(['sheets', 'worksheets', 'activesheet']);

/**
 * What an object taken from another becomes when that one ends, by the
 * owner's type and its own (issues #294 and #683, measured in Excel, Word
 * and PowerPoint 16.0): a Range of a deleted sheet or of a closed
 * workbook's sheet raises 424, the sheet itself the Worksheet's error; a
 * Range of a closed document 5825; a Slide of a closed presentation the
 * Slide's error. `chain` is the member names after the owner, `ws.Range`
 * as ['range'].
 */
function derivedEnding(ownerType: string, type: string, chain: readonly string[]): { kind: DerivedKind; error: (member: string) => string } | undefined {
	if (ownerType === 'worksheet' && type === 'range' && SHEET_RANGES.has(chain[0])) {
		return { kind: 'range', error: () => t('vba.vbeError.runtimeError424Code') };
	}
	if (ownerType === 'workbook' && WORKBOOK_SHEETS.has(chain[0])) {
		if (type === 'worksheet' && chain.length === 1) {
			return { kind: 'sheet', error: ENDINGS.worksheet.error };
		}
		if (type === 'range' && chain.length === 2 && SHEET_RANGES.has(chain[1])) {
			return { kind: 'range', error: () => t('vba.vbeError.runtimeError424Code') };
		}
	}
	if (ownerType === 'document' && type === 'range') {
		return { kind: 'range', error: ENDINGS.document.error };
	}
	if (ownerType === 'presentation' && type === 'slide' && chain[0] === 'slides') {
		return { kind: 'slide', error: ENDINGS.slide.error };
	}
	return undefined;
}

interface Ended {
	action: EndingAction;
	line: number;
	derived?: { kind: DerivedKind; ownerShown: string };
	error: (member: string) => string;
}

interface Derived {
	owner: string;
	kind: DerivedKind;
	error: (member: string) => string;
}

export function checkDeletedObjects(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	// Build only when a delete/close actually needs a location. Recounting the
	// entire source prefix for every statement was quadratic on large modules.
	let lineStarts: number[] | undefined;
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		// Delete/Close/Unlist may fail and execution may continue in a handler.
		// Until successful mutations are tracked through error flow, infer no
		// ended-object state in procedures that install an error handler.
		if (/\bon\s+error\b/i.test(source.slice(member.span.start, member.span.end))) { continue; }
		const locals = (procedureSymbolFor(symbols, member)?.children ?? []).filter((child) => child.kind === 'localVariable' && child.visibility !== 'Static');
		const typeOf = new Map(locals.filter((child) => !child.isArray).map((child) => [child.name.toLowerCase(), normalizeType(child.asType) ?? 'variant']));
		if (![...typeOf.values()].some((type) => ENDINGS[type] || type === 'range' || type === 'variant')) {
			continue;
		}
		const run = (body: readonly BodyNode[]): void => {
			const ended = new Map<string, Ended>();
			const rangesOf = new Map<string, Derived>();
			const forget = (lower: string): void => {
				ended.delete(lower);
			};
			for (const node of body) {
				if (isInactiveNode(activity, node)) {
					continue;
				}
				if (!isLeafStatement(node)) {
					// A block may change what it names; its own run starts afresh.
					const text = source.slice(node.span.start, node.span.end).toLowerCase();
					for (const lower of [...ended.keys(), ...rangesOf.keys()]) {
						if (new RegExp(`\\b${lower.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`).test(text)) {
							forget(lower);
							rangesOf.delete(lower);
						}
					}
					if (node.kind === 'IfBlock') {
						for (const branch of node.branches) {
							run(branch.body);
						}
					} else if (node.kind === 'SelectBlock') {
						for (const arm of selectArms(source, node.body)) {
							run(arm);
						}
					} else if ('body' in node && Array.isArray(node.body)) {
						run(node.body as BodyNode[]);
					}
					continue;
				}
				// A label is reached from wherever a jump to it runs: an error
				// handler from any line after its On Error GoTo, the Delete's
				// included (issue #584). Nothing known before it holds there.
				if (statementLabelDeclaration(source, node.span)) {
					ended.clear();
					rangesOf.clear();
				}
				if (node.kind === 'Statement' && node.singleLineIfBranches?.length) {
					for (const branch of node.singleLineIfBranches) {
						for (const bTok of statementTokensAfterLeadingLabel(source, branch)) {
							const bLower = tokenName(bTok)?.toLowerCase();
							if (bLower) {
								forget(bLower);
								rangesOf.delete(bLower);
							}
						}
					}
					continue;
				}
				const toks = statementTokensAfterLeadingLabel(source, node.span);
				const head = tokenText(toks[0]);
				// `Set x = ...` gives x a new object.
				if (head === 'set' && tokenName(toks[1]) && toks[2]?.rawText === '=') {
					const target = toks[1].rawText.toLowerCase();
					forget(target);
					const owner = tokenName(toks[3])?.toLowerCase();
					const derived = owner ? derivedEnding(typeOf.get(owner) ?? '', typeOf.get(target) ?? '', memberChain(toks, 4)) : undefined;
					if (owner && derived) {
						rangesOf.set(target, { owner, ...derived });
					} else {
						rangesOf.delete(target);
					}
					continue;
				}
				// `ws.Delete`, `wb.Close False`, `lo.Unlist`.
				const subject = tokenName(toks[0])?.toLowerCase();
				const ending = subject ? ENDINGS[typeOf.get(subject) ?? ''] : undefined;
				if (subject && ending && !ending.cancellable && toks[1]?.rawText === '.' && tokenText(toks[2]) === ending.verb && (toks.length === 3 || ending.verb === 'close')) {
					const line = lineIndexOf(lineStarts ??= lineStartOffsets(source), node.span.start) + 1;
					const action: EndingAction = ending.verb === 'close' ? 'closed' : ending.verb === 'unlist' ? 'unlisted' : 'deleted';
					ended.set(subject, { action, line, error: ending.error });
					// What was taken from it, and from that in turn: a sheet of a
					// closed workbook and a range of that sheet.
					const endFrom = (owner: string, shown: string): void => {
						for (const [taken, derived] of rangesOf) {
							if (derived.owner === owner && !ended.has(taken)) {
								ended.set(taken, { action, line, derived: { kind: derived.kind, ownerShown: shown }, error: derived.error });
								endFrom(taken, shown);
							}
						}
					};
					endFrom(subject, toks[0].rawText);
					continue;
				}
				// Bare call arguments can be rebound ByRef, including the first
				// argument (`Restore n`, `Me.Restore n`, `Restore target:=n`).
				// Forget them before inspecting uses.
				for (let i = 0; i < toks.length; i++) {
					const lower = tokenName(toks[i])?.toLowerCase();
					const prev = toks[i - 1];
					const afterCallee = prev !== undefined && (prev.kind === 'identifier' || prev.kind === 'bracketedIdentifier') && toks[i].start > prev.end;
					if (lower && (prev?.rawText === '(' || prev?.rawText === ',' || prev?.rawText === ':=' || afterCallee)
						&& (toks[i + 1]?.rawText === ')' || toks[i + 1]?.rawText === ',' || !toks[i + 1])) {
						forget(lower);
						rangesOf.delete(lower);
					}
				}
				report(toks, node.span.start, ended, push);
				// What the statement assigns or passes whole is no longer known.
				const assigned = tokenName(toks[head === 'let' ? 1 : 0])?.toLowerCase();
				const assignAt = head === 'let' ? 2 : 1;
				if (assigned && toks[assignAt]?.rawText === '=') {
					forget(assigned);
				}
				toks.forEach((tok, i) => {
					const lower = tokenName(tok)?.toLowerCase();
					if (lower && (toks[i - 1]?.rawText === '(' || toks[i - 1]?.rawText === ',') && (toks[i + 1]?.rawText === ')' || toks[i + 1]?.rawText === ',' || !toks[i + 1])) {
						forget(lower);
					}
				});
			}
		};
		run(member.body);
	}
}

/** The member names of the chain starting at `.` at `from`, arguments skipped: `.Sheets(1).Range("A1")` gives ['sheets', 'range']. */
function memberChain(toks: readonly VbaToken[], from: number): string[] {
	const out: string[] = [];
	let i = from;
	while (toks[i]?.rawText === '.' && tokenName(toks[i + 1])) {
		out.push(tokenText(toks[i + 1]));
		i += 2;
		if (toks[i]?.rawText === '(') {
			const close = matchParenFrom(toks, i);
			if (close < 0) {
				return [];
			}
			i = close + 1;
		}
	}
	return i === toks.length ? out : [];
}

function report(toks: readonly VbaToken[], start: number, ended: Map<string, Ended>, push: PushFn): void {
	toks.forEach((tok, i) => {
		const lower = tokenName(tok)?.toLowerCase();
		if (!lower || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			return;
		}
		const at = { start: start + tok.start, end: start + tok.end };
		const gone = ended.get(lower);
		if (gone && toks[i + 1]?.rawText === '.' && tokenName(toks[i + 2])) {
			const name = toks[i + 2].rawText;
			const how = gone.action === 'closed'
				? t('vba.phrase.deletedObjects.closedOnLine', { line: gone.line })
				: gone.action === 'unlisted'
					? t('vba.phrase.deletedObjects.unlistedOnLine', { line: gone.line })
					: t('vba.phrase.deletedObjects.deletedOnLine', { line: gone.line });
			const what = gone.derived
				? (gone.derived.kind === 'range'
					? t('vba.phrase.deletedObjects.isRangeOfEnded', { name: tok.rawText, owner: gone.derived.ownerShown, how })
					: gone.derived.kind === 'sheet'
						? t('vba.phrase.deletedObjects.isSheetOfEnded', { name: tok.rawText, owner: gone.derived.ownerShown, how })
						: t('vba.phrase.deletedObjects.isSlideOfEnded', { name: tok.rawText, owner: gone.derived.ownerShown, how }))
				: t('vba.phrase.deletedObjects.wasEnded', { name: tok.rawText, how });
			push('objectUsedAfterDelete', t('vba.diag.deletedObjects.soItsIsGoneThisWill', { what, name, name2: gone.error(name) }), at);
			ended.delete(lower);
		}
	});
}
