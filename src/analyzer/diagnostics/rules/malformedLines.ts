// Rule family: lines the VBE cannot parse, as typing leaves them (issue #234).
// Measured in Excel 16.0 (build 20326, 2026-09-30) with a full compile.
//
//  - malformed-statement:
//      `#asdf`, a directive that is not #If, #ElseIf, #Else, #End If or
//      #Const -> "Syntax error" in a procedure and after one, "Expected: If
//      or Else or ElseIf or End or EndIf or Const" above the first.
//      `[asdf`, a bracket never closed -> "Syntax error", "Missing end
//      bracket" in an Enum.
//      `Sub` or `Function` with no name -> "Expected: identifier" above the
//      first procedure, "Syntax error" after one.
//      `Private Sub S(a b c)`, `S(x Property)`: a parameter followed by
//      another word -> "Expected: list separator or )".
//      An Enum line that is not `name [= value]`: `asdf qwer`, `.asdf` ->
//      "Invalid inside Enum"; `asdf & qwer` -> "Expected: expression".
//  - reserved-keyword-in-expression: a statement keyword where a value
//      goes: `Array(1, Const, 3)`, `Debug.Print RaiseEvent`, `Case Open`,
//      `Dim a(Implements) As Long` -> "Syntax error"; `Const K = Dim` ->
//      "Expected: expression".
//  - statement-outside-procedure: a lone `:` after a procedure -> "Only
//      comments may appear after End Sub, End Function, or End Property". It
//      compiles above the first procedure.
//
//  - malformed-statement, issue #1321 (Excel 16.0, 2026-10-12): `Rem` on a
//      directive line, which the VBE does not read as a comment there.
//      `#If Win64 Then Rem note`, `#If True Rem note Then`, `#Else Rem note`
//      and `#End If Rem note` are no directives at all: a later #Else has no
//      #If, an #If is left open, and in a compiled arm the line is a "Syntax
//      error". `#Const A = True Rem note` -> "Expected: end of statement",
//      `#Const A = Rem note` -> "Expected: expression", `#Const Rem = 1` ->
//      "Expected: identifier". So is a reserved word as the name, as
//      `#Const Empty = 1`, `#Const Debug = 1` or `#Const String = 1`, while
//      `#Const Error = 1` and `#Const Win64 = 1` compile: the words are
//      isReservedIdentifier's, all 30 measured.
//
// None of it is judged in an inactive #If branch, which the VBE does not
// parse.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { tokenizeCached } from '../../lexer/tokenize';
import { isReservedIdentifier } from '../../lexer/keywordTable';
import { drawingForms } from '../drawingForms';
import {
	DIRECTIVE_WORDS,
	RELATIONAL_OPERATORS as CASE_IS_OPERATORS,
	VBA_PARAMETER_MODIFIERS as PARAMETER_MODIFIERS,
	colonDirectiveStarts,
	directiveRem,
	firstTokenAtOrAfter,
	isDecimalLineNumber,
	misplacedDirectiveStarts,
	remDirectiveStarts,
} from '../../lexer/tokenHelpers';
import { VBA_END_BLOCK_WORDS as END_BLOCK_WORDS } from '../vbaRuleTables';
import { isThenOrElseKeywordAt } from '../../parser/parserState';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { EnumNode, ModuleNode, ProcedureNode, Span, VariableGroupNode } from '../../parser/nodes';
import type { PushFn } from '../analysisContext';
import {
	activeModuleMembers,
	bareAssignmentTarget,
	forEachStatement,
	forEachVariableGroup,
	matchParenFrom,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';


/**
 * Statement keywords that can never stand where a value goes. `To`, `Is`,
 * `Else`, `As` and `New` are left out: each has a place inside a value's
 * statement (`Case 1 To 3`, `Case Is > 1`, `Case Else`, `Set x = New C`).
 */
const STATEMENT_KEYWORDS: ReadonlySet<string> = new Set([
	'const', 'raiseevent', 'open', 'close', 'implements', 'dim', 'redim', 'static', 'sub', 'function',
	'declare', 'enum', 'event', 'option', 'call', 'goto', 'gosub', 'exit', 'resume', 'do',
	'loop', 'wend', 'while', 'until', 'with', 'select', 'case', 'next', 'for', 'each', 'then', 'elseif',
	'if', 'end', 'public', 'private', 'friend', 'global', 'let', 'set', 'stop', 'return', 'lock',
	'unlock', 'preserve', 'withevents', 'type', 'put', 'get', 'kill', 'step',
]);


/** True for a member's name, `o.To`, `o!In`: the word after a `.`, or after a `!` touching it. */
function isMemberName(words: readonly VbaToken[], k: number): boolean {
	const previous = words[k - 1];
	return previous !== undefined && (previous.rawText === '.' || (previous.rawText === '!' && previous.end === words[k].start));
}


type Place = 'procedure' | 'top' | 'after';

export function checkMalformedLines(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const procedures = mod.members.filter((m): m is ProcedureNode => m.kind === 'Procedure');
	const namedProcedures = procedures.filter((p) => p.name !== '');
	const firstNamed = namedProcedures[0];
	const place = (offset: number): Place => {
		if (insideMember(namedProcedures, offset)) {
			return 'procedure';
		}
		return !firstNamed || offset < firstNamed.span.start ? 'top' : 'after';
	};
	const enums = mod.members.filter((m): m is EnumNode => m.kind === 'Enum');
	const inEnum = (offset: number): boolean => insideMember(enums, offset);
	const active = (span: Span): boolean => !activity?.isInactive(span);
	const toks = tokenizeCached(source);
	const misplaced = misplacedDirectiveStarts(source);
	const colonLines = misplaced.size > 0 ? colonDirectiveStarts(source) : misplaced;

	for (let i = 0; i < toks.length; i++) {
		const tok = toks[i];
		const span = { start: tok.start, end: tok.end };
		if (misplaced.has(tok.start)) {
			// After a directive's colon the line is directive-trailing-statement's.
			if (active(span) && !colonLines.has(logicalLineStart(toks, i))) {
				const where = tok.kind === 'operator' ? t('vba.phrase.malformedLines.aLineNumber') : t('vba.phrase.malformedLines.aColon');
				const error = place(tok.start) === 'top' ? t('vba.vbeError.expectedLineNumberOrLabel') : t('vba.vbeError.syntaxError');
				push('malformedStatement', t('vba.diag.malformedLines.aCompilerDirectiveMustStartIts', { where, token: toks[i + 1].rawText, error }), { start: tok.start, end: toks[i + 1].end });
			}
			continue;
		}
		if (tok.kind === 'directive' && active(span)) {
			const word = toks[i + 1] && toks[i + 1].kind !== 'newline' ? toks[i + 1] : undefined;
			if (!word || !DIRECTIVE_WORDS.has(tokenText(word))) {
				const error = place(tok.start) === 'top' ? t('vba.phrase.malformedLines.expectedDirectiveKeyword') : t('vba.vbeError.syntaxError');
				const shown = word ? `#${word.rawText}` : '#';
				push('malformedStatement', t('vba.diag.malformedLines.isNoCompilerDirectiveOnlyIf', { shown, error }), word ? { start: tok.start, end: word.end } : span);
			} else if (!checkConstName(toks, i, push)) {
				checkDirectiveRem(source, toks, i, push);
			}
		} else if (tok.kind === 'bracketedIdentifier' && !tok.rawText.endsWith(']') && active(span)) {
			const error = inEnum(tok.start) ? t('vba.phrase.malformedLines.missingEndBracket') : t('vba.vbeError.syntaxError');
			push('malformedStatement', t('vba.diag.malformedLines.opensABracketedNameThatNever', { tok: tok.rawText, error }), span);
		} else if (tok.kind === 'colon' && lineHoldsOnlyColons(toks, i) && place(tok.start) === 'after' && active(span)) {
			push('statementOutsideProcedure', t('vba.diag.malformedLines.aAfterAProcedureSeparatesNothing'), span);
		}
	}

	checkStatementForms(toks, (span) => active(span) && place(span.start) === 'procedure', push);

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			checkProcedureHeader(toks, member, place, push);
			forEachStatement(member.body, (stmt) => {
				checkValueKeywords(source, stmt.span, 'statement', push);
				checkKeywordQualifiers(source, stmt.span, push);
				checkValueWords(source, stmt.span, push);
			}, activity);
			forEachVariableGroup(member.body, (group) => {
				checkDeclarationKeywords(source, group, push);
			}, activity);
		} else if (member.kind === 'VariableGroup') {
			checkDeclarationKeywords(source, member, push);
		} else if (member.kind === 'Enum') {
			checkEnumLines(source, member, activity, push);
		}
	}

	// A drawing method's special form the VBE refuses: `Me.Line (0, 0)`,
	// `Me.Circle 100, 50`, `.Line` in a With block (drawingForms.ts).
	for (const form of drawingForms(source).values()) {
		if (form.refused && active(form.statement) && place(form.statement.start) === 'procedure') {
			push('malformedStatement', form.refused, form.statement);
		}
	}
}

/** Members are source-ordered and non-overlapping; their boundary tokens are outside. */
function insideMember(members: readonly { span: Span }[], offset: number): boolean {
	let lo = 0;
	let hi = members.length;
	while (lo < hi) {
		const mid = lo + Math.floor((hi - lo) / 2);
		if (members[mid].span.start < offset) {
			lo = mid + 1;
		} else {
			hi = mid;
		}
	}
	return lo > 0 && offset < members[lo - 1].span.end;
}

/**
 * The operators a VB.NET-style compound assignment puts before `=`: `x += 1`.
 * The other operators are an operator run, invalid-expression-syntax's.
 */
const COMPOUND_ASSIGNMENT_OPERATORS: ReadonlySet<string> = new Set(['+', '-']);

/**
 * Statement forms the VBE refuses (issue #369, measured in Excel 16.0):
 * `Else If b Then` on its own line, `x += 1`, `Exit While`,
 * `Call Debug.Print(...)` and any Call of Debug, a Case after Case Else, a
 * Loop with a condition after a Do with one, a Loop with both While and
 * Until, and `Case Is` with To or Like. Each statement of each line is read
 * in order; `inProcedure` says whether a span is active code inside a
 * procedure.
 */
function checkStatementForms(
	toks: readonly VbaToken[],
	inProcedure: (span: Span) => boolean,
	push: PushFn,
): void {
	const selects: Array<{ sawElse: boolean }> = [];
	const dos: boolean[] = [];
	const at = (first: VbaToken, last: VbaToken): Span => ({ start: first.start, end: last.end });
	const report = (first: VbaToken, last: VbaToken, what: string, error = t('vba.vbeError.syntaxError')): void => {
		push('malformedStatement', t('vba.diag.fileStatements.thisIsAVbeCompileError', { what, error }), at(first, last));
	};
	let line: VbaToken[] = [];
	const flushLine = (): void => {
		const words = line.filter((tok) => tok.kind !== 'comment');
		line = [];
		// Read statement by statement: `Sub Main(): Stop 1: End Sub` has
		// statements of the procedure on the line that declares it.
		checkStatementShapes(words, (first, last) => inProcedure(at(first, last)), report);
		if (words.length === 0 || !inProcedure(at(words[0], words[words.length - 1]))) {
			return;
		}
		// `Else If b Then` with nothing after Then: Else and a block If header.
		if (tokenText(words[0]) === 'else' && tokenText(words[1]) === 'if' && tokenText(words[words.length - 1]) === 'then') {
			report(words[0], words[words.length - 1], t('vba.phrase.malformedLines.elseIfThenStartsBlockIf'));
		}
		for (const statement of splitStatements(words)) {
			checkStatement(statement);
		}
	};
	const checkStatement = (words: readonly VbaToken[]): void => {
		const head = tokenText(words[0]);
		for (let k = 0; k + 1 < words.length; k++) {
			if (tokenText(words[k]) === 'exit' && tokenText(words[k + 1]) === 'while') {
				report(words[k], words[k + 1], t('vba.phrase.malformedLines.exitWhileNoStatement'));
			}
			if (tokenText(words[k]) === 'call' && tokenText(words[k + 1]) === 'debug' && words[k + 2]?.rawText === '.' && words[k + 3] !== undefined) {
				report(words[k], words[k + 3], t('vba.phrase.malformedLines.callCannotRunDebugMember', { member: words[k + 3].rawText }));
			}
		}
		// `x += 1`: an operator glued to the assignment's `=`.
		if (words[0].kind === 'identifier') {
			const eq = words.findIndex((tok) => tok.rawText === '=');
			const op = words[eq - 1];
			if (eq > 1 && op.end === words[eq].start && COMPOUND_ASSIGNMENT_OPERATORS.has(op.rawText) && words.slice(1, eq - 1).every((tok) => tok.rawText === '.' || tok.kind === 'identifier')) {
				const target = words.slice(0, eq - 1).map((tok) => tok.rawText).join('');
				report(op, words[eq], t('vba.phrase.malformedLines.compoundAssignmentNotOperator', { op: op.rawText, target }));
			}
		}
		if (head === 'select' && tokenText(words[1]) === 'case') {
			selects.push({ sawElse: false });
		} else if (head === 'end' && tokenText(words[1]) === 'select') {
			selects.pop();
		} else if (head === 'case') {
			const select = selects[selects.length - 1];
			if (tokenText(words[1]) === 'else') {
				if (select) {
					select.sawElse = true;
				}
			} else {
				if (select?.sawElse) {
					report(words[0], words[words.length - 1], t('vba.phrase.malformedLines.caseAfterCaseElse'), t('vba.phrase.malformedLines.caseWithoutSelectCase'));
				}
				checkCaseItems(words.slice(1));
			}
		} else if (head === 'do') {
			dos.push(words.length > 1 && (tokenText(words[1]) === 'while' || tokenText(words[1]) === 'until'));
			checkCondition(words, 1);
		} else if (head === 'loop') {
			const conditioned = dos.pop();
			// A member named While or Until, `o.Until`, is no condition keyword.
			const kinds = words.filter((tok, k) => k > 0 && !isMemberName(words, k) && (tokenText(tok) === 'while' || tokenText(tok) === 'until'));
			if (kinds.length > 1) {
				report(kinds[0], kinds[1], t('vba.phrase.malformedLines.loopTakesOneCondition'));
			} else if (kinds.length === 1 && conditioned) {
				report(words[0], kinds[0], t('vba.phrase.malformedLines.loopWithConditionOnConditionedDo'), t('vba.phrase.malformedLines.loopWithoutDo'));
			} else {
				checkCondition(words, 1);
			}
		} else if (head === 'while' && words.length === 1) {
			report(words[0], words[0], t('vba.phrase.malformedLines.whileNeedsCondition'));
		} else if (head === 'for') {
			checkForHeader(words);
		}
	};
	/** `Do While` or `Loop Until` at `words[at]` with no condition after it. */
	const checkCondition = (words: readonly VbaToken[], at: number): void => {
		const kind = tokenText(words[at]);
		if ((kind === 'while' || kind === 'until') && words.length === at + 1) {
			report(words[0], words[at], t('vba.phrase.malformedLines.doOrLoopKeywordNeedsCondition', { head: words[0].rawText, kind: words[at].rawText }));
		}
	};
	/** A For or For Each header without one of its parts: `For n = 1`, `For Each v`. */
	const checkForHeader = (words: readonly VbaToken[]): void => {
		const last = words[words.length - 1];
		const at = (word: string): number => {
			let depth = 0;
			for (let k = 1; k < words.length; k++) {
				const raw = words[k].rawText;
				if (raw === '(') {
					depth++;
				} else if (raw === ')') {
					depth--;
				} else if (depth === 0 && words[k].kind === 'keyword' && !isMemberName(words, k) && tokenText(words[k]) === word) {
					return k;
				}
			}
			return -1;
		};
		if (tokenText(words[1]) === 'each') {
			const inAt = at('in');
			if (inAt === 2) {
				report(words[0], words[2], t('vba.phrase.malformedLines.forEachNeedsLoopVariable'));
			} else if (inAt < 0) {
				report(words[0], last, t('vba.phrase.malformedLines.forEachNeedsInClause'));
			} else if (inAt === words.length - 1) {
				report(words[0], last, t('vba.phrase.malformedLines.forEachInNeedsSource'));
			}
			return;
		}
		const toAt = at('to');
		const stepAt = at('step');
		if (toAt < 0) {
			report(words[0], last, t('vba.phrase.malformedLines.forLoopNeedsTo'));
		} else if (toAt === words.length - 1) {
			report(words[0], words[toAt], t('vba.phrase.malformedLines.forToNeedsEndValue'));
		} else if (stepAt === words.length - 1) {
			report(words[0], words[stepAt], t('vba.phrase.malformedLines.stepNeedsValue'));
		}
	};
	const checkCaseItems = (items: readonly VbaToken[]): void => {
		if (items.length === 0) {
			return;
		}
		let depth = 0;
		let start = 0;
		for (let k = 0; k <= items.length; k++) {
			const tok = items[k];
			if (tok?.rawText === '(') {
				depth++;
			} else if (tok?.rawText === ')') {
				depth--;
			}
			if (tok !== undefined && (depth > 0 || tok.rawText !== ',')) {
				continue;
			}
			const item = items.slice(start, k);
			if (item.length === 0) {
				const comma = tok ?? items[k - 1];
				if (comma) {
					report(comma, comma, tok
						? t('vba.phrase.expressionsSyntax.hasNothingBeforeIt', { token: comma.rawText })
						: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: comma.rawText }));
					return;
				}
			}
			start = k + 1;
			if (tokenText(item[0]) !== 'is') {
				continue;
			}
			if (tokenText(item[1]) === 'like') {
				report(item[0], item[1], t('vba.phrase.malformedLines.caseIsLikeNotComparison'));
			} else if (item.some((t, k) => tokenText(t) === 'to' && !isMemberName(item, k))) {
				const to = item.find((t, k) => tokenText(t) === 'to' && !isMemberName(item, k))!;
				report(item[0], to, t('vba.phrase.malformedLines.caseIsNoToRange'));
			} else if (!CASE_IS_OPERATORS.has(item[1]?.canonicalText ?? item[1]?.rawText ?? '')) {
				report(item[0], item[1] ?? item[0], t('vba.phrase.malformedLines.caseIsNeedsComparisonOperator'));
			}
		}
	};
	for (const tok of toks) {
		if (tok.kind === 'newline') {
			flushLine();
		} else {
			line.push(tok);
		}
	}
	flushLine();
}


/**
 * End, Stop, Error, On Error and On ... GoTo in a shape the VBE refuses, each
 * a Syntax error (measured in Excel, Word, PowerPoint and Access 16.0, build
 * 20527):
 *
 *  - `End 1`, `End n`, `End (1)`, and `If v Then End Else Beep`: nothing may
 *    follow End but the block it closes, not even a one-line If's Else.
 *  - `Stop 1`: Stop takes nothing, though a one-line If's Else may follow it.
 *  - `Error`, with no number, also before a one-line If's Else, and
 *    `Error 5, 6`. `Error: Beep` at the start of a line is the label Error.
 *  - `On Error GoTo` with no target, a negative one but -1 (`-2`, `-0`), or
 *    anything after its target (`On Error GoTo 0 1`).
 *  - `On Error Resume` followed by anything but Next, by nothing, or by
 *    anything after Next (`On Error Resume Next 1`).
 *    A reserved word after GoTo or Resume, a one-line If's Else among them,
 *    is the jump-target check's (controlFlow.ts), which reports it as a label.
 *  - `On n GoTo A, , B`: an empty place in the list, first, last or between.
 *
 * `words` is one line's tokens without comments. Its statements end at its
 * colons, and from a one-line If on, also at each Then and Else, past any
 * colon: in `If v Then Beep: Stop Else Beep`, Stop is a statement of its own.
 * A block If's Else line starts its statement after the Else, and an ElseIf
 * line with more after its Then is read as a one-line If is.
 */
function checkStatementShapes(
	words: readonly VbaToken[],
	inProcedure: (first: VbaToken, last: VbaToken) => boolean,
	report: (first: VbaToken, last: VbaToken, what: string, error?: string) => void,
): void {
	const lineStart = isDecimalLineNumber(words[0]) ? 1 : 0;
	let inIf = false;
	let from = lineStart;
	let depth = 0;
	for (let k = lineStart; k <= words.length; k++) {
		const tok = words[k];
		// A block If's Else line may carry a statement: `Else If n Then Stop`.
		if (k === from && !inIf && isThenOrElseKeywordAt(words, k, 'else')) {
			from = k + 1;
			continue;
		}
		// An If or ElseIf whose Then ends the line heads a block; with more
		// after its Then, its statements follow on this line.
		if (k === from && !inIf && (tokenText(tok) === 'if' || tokenText(tok) === 'elseif') && !endsAtItsThen(words, k)) {
			inIf = true;
		}
		if (tok?.rawText === '(') {
			depth++;
		} else if (tok?.rawText === ')') {
			depth--;
		}
		const colon = tok?.kind === 'colon';
		const branch = tok !== undefined && inIf && depth === 0
			&& (isThenOrElseKeywordAt(words, k, 'then') || isThenOrElseKeywordAt(words, k, 'else'));
		if (tok !== undefined && !colon && !branch) {
			continue;
		}
		// A name and a colon at the line's start, past a line number, is a label.
		const label = from === lineStart && k === from + 1 && colon;
		if (!label && k > from && inProcedure(words[from], words[k - 1])) {
			checkShape(words, from, k, report);
		}
		if (colon) {
			depth = 0;
		}
		from = k + 1;
	}
}

/** True when the If or ElseIf at `at` heads a block: its Then, outside parentheses, is the line's last word. */
function endsAtItsThen(words: readonly VbaToken[], at: number): boolean {
	let depth = 0;
	for (let k = at + 1; k < words.length; k++) {
		const raw = words[k].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth--;
		} else if (depth === 0 && isThenOrElseKeywordAt(words, k, 'then')) {
			return k === words.length - 1;
		}
	}
	return false;
}

/** Checks the statement `words[from..to)`, which ends at a colon, a one-line If's Then or Else, or the line's end. */
function checkShape(
	words: readonly VbaToken[],
	from: number,
	to: number,
	report: (first: VbaToken, last: VbaToken, what: string, error?: string) => void,
): void {
	const head = words[from];
	if (head.kind !== 'keyword') {
		return;
	}
	const last = words[to - 1];
	switch (tokenText(head)) {
		case 'end': {
			// Not even the Else of a one-line If may follow End; a colon may.
			const next = words[from + 1]?.kind === 'colon' ? undefined : words[from + 1];
			if (next && tokenText(next) === 'while') {
				report(head, next, t('vba.phrase.malformedLines.endWhileNoStatement'));
			} else if (next && !END_BLOCK_WORDS.has(tokenText(next))) {
				report(head, next, t('vba.phrase.malformedLines.endTakesNothingAfter', { token: next.rawText }));
			}
			return;
		}
		case 'stop':
			if (to > from + 1) {
				report(head, last, t('vba.phrase.malformedLines.stopTakesNoArgument'));
			}
			return;
		case 'error': {
			// `Error$ 5` compiles; this check leaves the function's spelling alone.
			if (words[from + 1]?.rawText === '$' && words[from + 1].start === head.end) {
				return;
			}
			if (to === from + 1) {
				report(head, head, t('vba.phrase.malformedLines.errorNeedsNumber'));
			} else if (topLevelCommas(words, from + 1, to).length > 0) {
				report(head, last, t('vba.phrase.malformedLines.errorTakesOneNumber'));
			}
			return;
		}
		case 'on':
			checkOnStatement(words, from, to, report);
			return;
		case 'set': {
			if (to === from + 1) {
				report(head, head, t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: head.rawText }));
				return;
			}
			let depth = 0;
			let hasTopLevelEquals = false;
			for (let k = from + 1; k < to; k++) {
				const raw = words[k].rawText;
				if (raw === '(') {
					depth++;
				} else if (raw === ')' && depth > 0) {
					depth--;
				} else if (depth === 0 && raw === '=') {
					hasTopLevelEquals = true;
					break;
				}
			}
			if (!hasTopLevelEquals) {
				report(head, last, t('vba.phrase.malformedLines.setNeedsEquals'));
			}
			return;
		}
		case 'call': {
			if (to === from + 1) {
				report(head, head, t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: head.rawText }));
				return;
			}
			const target = words[from + 1];
			if (!tokenName(target) && target.rawText !== '.' && target.rawText !== '!') {
				report(target, target, t('vba.phrase.malformedLines.callNeedsTarget', { token: target.rawText }));
			}
			return;
		}
		case 'erase': {
			if (to === from + 1) {
				report(head, head, t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: head.rawText }));
				return;
			}
			let start = from + 1;
			for (const comma of [...topLevelCommas(words, from + 1, to), to]) {
				if (comma === start) {
					const tok = comma < to ? words[comma] : words[comma - 1];
					report(tok, tok, comma < to
						? t('vba.phrase.expressionsSyntax.hasNothingBeforeIt', { token: tok.rawText })
						: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: tok.rawText }));
					return;
				}
				start = comma + 1;
			}
			return;
		}
		case 'goto':
		case 'gosub':
		case 'exit':
			if (to === from + 1) {
				report(head, head, t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: head.rawText }));
			}
			return;
		default:
			return;
	}
}

/** `On [Local] Error GoTo|Resume ...` and `On n GoTo|GoSub a, b, ...`. */
function checkOnStatement(
	words: readonly VbaToken[],
	from: number,
	to: number,
	report: (first: VbaToken, last: VbaToken, what: string, error?: string) => void,
): void {
	let k = from + 1;
	if (tokenText(words[k]) === 'local') {
		k++;
	}
	const last = words[to - 1];
	if (tokenText(words[k]) === 'error') {
		const verb = k + 1 < to ? tokenText(words[k + 1]) : undefined;
		// `On Error Resume Stop`, and `Resume Else` in a one-line If: the
		// jump-target check (controlFlow.ts) reports the reserved word as a
		// label. Resume Next is the statement's own; GoTo Next is no target.
		const after = words[k + 2];
		const resumeNext = verb === 'resume' && tokenText(after) === 'next';
		if (after && after.kind !== 'integerLiteral' && isReservedIdentifier(after.rawText) && !resumeNext) {
			return;
		}
		if (!verb) {
			report(words[k], words[k], t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: words[k].rawText }));
			return;
		}
		if (verb === 'goto') {
			// One label or line number, or -1 (a minus and 1, spaced or not).
			const target = words.slice(k + 2, to);
			const minusOne = target.length === 2 && target[0].rawText === '-' && target[1].kind === 'integerLiteral' && target[1].rawText === '1';
			if (target.length !== 1 && !minusOne) {
				report(words[from], last, t('vba.phrase.malformedLines.onErrorGoToShape'));
			}
		} else if (verb === 'resume' && (k + 3 !== to || tokenText(words[k + 2]) !== 'next')) {
			report(words[from], last, t('vba.phrase.malformedLines.onErrorResumeShape'));
		}
		return;
	}
	let depth = 0;
	let jump = -1;
	for (let j = k; j < to; j++) {
		const raw = words[j].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth--;
		} else if (depth === 0 && (tokenText(words[j]) === 'goto' || tokenText(words[j]) === 'gosub')) {
			jump = j;
			break;
		}
	}
	if (jump < 0) {
		return;
	}
	let start = jump + 1;
	for (const comma of [...topLevelCommas(words, jump + 1, to), to]) {
		if (comma === start) {
			report(words[jump], last, t('vba.phrase.malformedLines.onJumpNeedsTargetInEachSlot', { jump: words[jump].rawText }));
			return;
		}
		start = comma + 1;
	}
}

/** The indices of the commas in `words[from..to)` outside parentheses. */
function topLevelCommas(words: readonly VbaToken[], from: number, to: number): number[] {
	const out: number[] = [];
	let depth = 0;
	for (let k = from; k < to; k++) {
		const raw = words[k].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth--;
		} else if (raw === ',' && depth === 0) {
			out.push(k);
		}
	}
	return out;
}

/** A line's statements, split at top-level colons; a label's colon ends the label. */
function splitStatements(words: readonly VbaToken[]): VbaToken[][] {
	const out: VbaToken[][] = [[]];
	for (const tok of words) {
		if (tok.kind === 'colon') {
			out.push([]);
		} else {
			out[out.length - 1].push(tok);
		}
	}
	// A line number is no part of the statement after it: `10 For n = 1`.
	if (isDecimalLineNumber(out[0][0])) {
		out[0].shift();
	}
	return out.filter((statement) => statement.length > 0);
}

/** True when the colon at `index` stands on a line with nothing else but colons and a comment. */
function lineHoldsOnlyColons(toks: readonly VbaToken[], index: number): boolean {
	for (let j = index - 1; j >= 0 && toks[j].kind !== 'newline'; j--) {
		if (toks[j].kind !== 'colon') {
			return false;
		}
	}
	for (let j = index + 1; j < toks.length && toks[j].kind !== 'newline'; j++) {
		if (toks[j].kind !== 'colon' && toks[j].kind !== 'comment') {
			return false;
		}
	}
	return true;
}

/** `Sub` with no name, and a parameter followed by another word. */
function checkProcedureHeader(
	toks: readonly VbaToken[],
	proc: ProcedureNode,
	place: (offset: number) => Place,
	push: PushFn,
): void {
	let i = firstTokenAtOrAfter(toks, proc.span.start);
	if (i === toks.length) {
		return;
	}
	const header: VbaToken[] = [];
	for (; i < toks.length && toks[i].kind !== 'newline' && toks[i].kind !== 'comment'; i++) {
		header.push(toks[i]);
	}
	if (proc.name === '') {
		const keyword = header.find((tok) => ['sub', 'function', 'property'].includes(tokenText(tok)));
		if (keyword) {
			const error = place(proc.span.start) === 'top' ? t('vba.phrase.malformedLines.expectedIdentifier') : t('vba.vbeError.syntaxError');
			push('malformedStatement', t('vba.diag.malformedLines.needsANameAfterItThis', { keyword: keyword.rawText, error }), { start: keyword.start, end: keyword.end });
		}
		return;
	}
	const nameAt = header.findIndex((tok) => proc.nameSpan !== undefined && tok.start === proc.nameSpan.start);
	const open = nameAt >= 0 && header[nameAt + 1]?.rawText === '(' ? nameAt + 1 : -1;
	if (open < 0) {
		return;
	}
	const close = matchParenFrom(header, open);
	if (close < 0) {
		return;
	}
	let from = open + 1;
	for (let k = open + 1; k <= close; k++) {
		if (k < close && header[k].rawText !== ',') {
			continue;
		}
		const junk = parameterJunk(header.slice(from, k));
		if (junk) {
			push('malformedStatement', t('vba.diag.malformedLines.followsAParameterSNameWhere', { junk: junk.rawText }), { start: junk.start, end: junk.end });
			return;
		}
		from = k + 1;
	}
}

/** The token after a parameter's name that no parameter form allows there. */
function parameterJunk(param: readonly VbaToken[]): VbaToken | undefined {
	let i = 0;
	while (i < param.length && PARAMETER_MODIFIERS.has(tokenText(param[i]))) {
		i++;
	}
	const name = param[i];
	if (!name) {
		return undefined;
	}
	i++;
	// A type character glued to the name, `s$` / `x^`, and an array's `()`.
	if (param[i] && param[i].start === name.end && /^[$%&!#@^]$/.test(param[i].rawText)) {
		i++;
	}
	if (param[i]?.rawText === '(' && param[i + 1]?.rawText === ')') {
		i += 2;
	}
	const next = param[i];
	if (!next || next.kind === 'comment' || tokenText(next) === 'as' || next.rawText === '=') {
		return undefined;
	}
	return next;
}

/** Index of the `Print` token when a statement (or a single-line If's Then arm) is a Print statement. */
function findPrintStatementHead(toks: readonly VbaToken[], head: number): number {
	const checkAt = (start: number): number => {
		if (start < toks.length && tokenText(toks[start]) === 'print') {
			return start;
		}
		if (start + 2 < toks.length && toks[start + 1].rawText === '.' && tokenText(toks[start + 2]) === 'print') {
			return start + 2;
		}
		return -1;
	};
	if (tokenText(toks[head]) !== 'if') {
		return checkAt(head);
	}
	let depth = 0;
	for (let i = head + 1; i < toks.length; i++) {
		const raw = toks[i].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth--;
		} else if (depth === 0 && tokenText(toks[i]) === 'then' && toks[i - 1]?.rawText !== '.' && toks[i - 1]?.rawText !== '!') {
			return checkAt(i + 1);
		}
	}
	return -1;
}

/**
 * A statement keyword where a value goes: inside parentheses, after an
 * assignment's `=`, after Print, and after Case.
 */
function checkValueKeywords(source: string, span: Span, context: 'statement' | 'const', push: PushFn): void {
	const toks = statementTokens(source, span);
	const head = isDecimalLineNumber(toks[0]) ? 1 : 0;
	const print = findPrintStatementHead(toks, head);
	let valueFrom: number;
	if (context === 'const') {
		valueFrom = 0;
	} else if (tokenText(toks[0]) === 'case') {
		valueFrom = 1;
	} else if (print >= 0) {
		valueFrom = print + 1;
	} else {
		valueFrom = valueStart(source, span, toks);
	}
	let depth = 0;
	for (let i = 0; i < toks.length; i++) {
		const raw = toks[i].rawText;
		if (raw === '(') {
			depth++;
			continue;
		}
		if (raw === ')') {
			depth--;
			continue;
		}
		// A one-line If's Else ends the Print list or the value before it, and
		// a statement follows: `If x Then Debug.Print 1 Else Set c = Nothing`
		// compiles (measured in Excel, Word, PowerPoint and Access 16.0).
		if (depth === 0 && i >= valueFrom && valueFrom >= 0 && toks[i].kind === 'keyword' && tokenText(toks[i]) === 'else') {
			return;
		}
		if (toks[i].kind !== 'keyword' || !STATEMENT_KEYWORDS.has(tokenText(toks[i]))) {
			continue;
		}
		if (depth === 0 && (valueFrom < 0 || i < valueFrom)) {
			continue;
		}
		// `.Open`, `!Close` and `Type:=1` name a member or an argument.
		const prev = toks[i - 1]?.rawText;
		if (prev === '.' || prev === '!' || toks[i + 1]?.rawText === ':=') {
			continue;
		}
		const error = context === 'const' ? t('vba.phrase.malformedLines.expectedExpression') : t('vba.vbeError.syntaxError');
		push('reservedKeywordInExpression', t('vba.diag.malformedLines.isAStatementKeywordAndCannot', { token: toks[i].rawText, error }), { start: span.start + toks[i].start, end: span.start + toks[i].end });
		return;
	}
}

/**
 * Words with a statement's or a print list's meaning only, named where a value
 * goes (issue #318, measured in Excel 16.0): `TypeName(Tab)`, `Main = Print`,
 * `1 + Shared` are a Syntax error, and so are `Tab(5)` and `Spc(5)` outside a
 * Print list. Input, Len and Array take an argument list, and Seek
 * needs its argument: bare, the first three are a Syntax error and
 * Seek is "Argument not optional". So are LenB, Abs, Int, Fix, Sgn and
 * the C-conversions below, after `=`, in a Print list and in an If's
 * condition, `If Len Is Nothing Then` (issue #1419, measured in Excel,
 * Word, PowerPoint and Access 16.0).
 */
export const VALUE_WORD_ERRORS: ReadonlyMap<string, 'syntax' | 'argumentNotOptional'> = new Map(Object.entries({
	tab: 'syntax',
	spc: 'syntax',
	print: 'syntax',
	write: 'syntax',
	shared: 'syntax',
	input: 'syntax',
	len: 'syntax',
	array: 'syntax',
	seek: 'argumentNotOptional',
	lenb: 'syntax',
	abs: 'syntax',
	int: 'syntax',
	fix: 'syntax',
	sgn: 'syntax',
	cdbl: 'syntax',
	cstr: 'syntax',
	clng: 'syntax',
	cint: 'syntax',
	cbool: 'syntax',
	cvar: 'syntax',
	cdate: 'syntax',
}));

/** The words of VALUE_WORD_ERRORS that are functions, fine with their argument list. */
const ARGUMENT_LIST_WORDS: ReadonlySet<string> = new Set([...VALUE_WORD_ERRORS.keys()]
	.filter((word) => !['tab', 'spc', 'print', 'write', 'shared'].includes(word)));

function checkValueWords(source: string, span: Span, push: PushFn): void {
	const toks = statementTokens(source, span);
	const head = isDecimalLineNumber(toks[0]) ? 1 : 0;
	const isIf = tokenText(toks[head]) === 'if';
	// A Print list, `Debug.Print "a"; Tab(5)` or `Print #1, Spc(2)`, takes Tab and Spc.
	const print = findPrintStatementHead(toks, head);
	const assigned = valueStart(source, span, toks);
	// After `=`; failing that, a Print list's items and an If's condition.
	const condition = assigned < 0 && print < 0 && isIf;
	const valueFrom = assigned >= 0 ? assigned : print >= 0 ? print + 1 : condition ? head + 1 : -1;
	// The condition ends at Then; the arms are statements of their own.
	const valueEnd = condition ? toks.findIndex((tok) => tokenText(tok) === 'then') : -1;
	// Open's `Len = 128` clause is the record length, in an If's arm too.
	const open = toks.findIndex((tok) => tokenText(tok) === 'open');
	let depth = 0;
	for (let i = 0; i < toks.length; i++) {
		depth += toks[i].rawText === '(' ? 1 : toks[i].rawText === ')' ? -1 : 0;
		const word = tokenText(toks[i]);
		if (depth === 0 && i >= valueFrom && valueFrom >= 0 && toks[i].kind === 'keyword' && word === 'else') {
			return;
		}
		const errorKind = VALUE_WORD_ERRORS.get(word);
		const next = toks[i + 1]?.rawText;
		if (!errorKind || (depth === 0 && (valueFrom < 0 || i < valueFrom)) || (valueEnd >= 0 && i >= valueEnd) || ['.', '!'].includes(toks[i - 1]?.rawText ?? '') || ['.', '!', ':='].includes(next ?? '')) {
			continue;
		}
		if ((word === 'tab' || word === 'spc') && print >= 0 && i > print) {
			continue;
		}
		if (ARGUMENT_LIST_WORDS.has(word) && (next === '(' || next === '$')) {
			continue;
		}
		if (word === 'len' && open >= 0 && open < i) {
			continue;
		}
		const error = errorKind === 'argumentNotOptional' ? t('vba.vbeError.argumentNotOptional') : t('vba.vbeError.syntaxError');
		const what = word === 'seek' ? t('vba.phrase.malformedLines.seekNeedsFileNumber') : word === 'tab' || word === 'spc' ? t('vba.phrase.malformedLines.belongsToPrintList') : t('vba.phrase.malformedLines.isReservedWord');
		push(word === 'seek' ? 'argumentCount' : 'reservedKeywordInExpression', t('vba.diag.malformedLines.andCannotStandHereAsA', { token: toks[i].rawText, what, error }), { start: span.start + toks[i].start, end: span.start + toks[i].end });
		return;
	}
}

/**
 * Words that cannot qualify a member: `Main = Print.Hi()` is a Syntax error
 * whether or not a module of that name exists (issue #247, measured in Excel
 * 16.0). Get, Put, Open and Stop are statement keywords, reported above.
 */
const NO_QUALIFIER_WORDS: ReadonlySet<string> = new Set(['circle', 'pset', 'scale', 'print', 'input', 'tab', 'spc', 'array', 'lbound', 'date']);

function checkKeywordQualifiers(source: string, span: Span, push: PushFn): void {
	const toks = statementTokens(source, span);
	for (let i = 0; i + 1 < toks.length; i++) {
		const word = tokenText(toks[i]);
		const prev = toks[i - 1]?.rawText;
		// Opening a statement, `Date.Hi` compiles and raises 424 at run time.
		if (!NO_QUALIFIER_WORDS.has(word) || toks[i + 1].rawText !== '.' || prev === '.' || prev === '!' || (i === 0 && word === 'date')) {
			continue;
		}
		const error = i === 0 && word === 'print' ? t('vba.vbeError.methodNotValidWithoutSuitableObject') : t('vba.vbeError.syntaxError');
		push('reservedKeywordInExpression', t('vba.diag.malformedLines.isAReservedWordAndCannot', { token: toks[i].rawText, error }), { start: span.start + toks[i].start, end: span.start + toks[i].end });
		return;
	}
}

/** Where an assignment's value starts, or -1 for any other statement. */
function valueStart(source: string, span: Span, toks: readonly VbaToken[]): number {
	const bare = bareAssignmentTarget(source, span);
	if (!bare || bare.valueTokens.length === 0) {
		return -1;
	}
	// Both are relative to the statement's start.
	const first = bare.valueTokens[0];
	return toks.findIndex((tok) => tok.start === first.start);
}

/** Array bounds and a Const's value: `Dim a(Implements) As Long`, `Const K = Dim`. */
function checkDeclarationKeywords(source: string, group: VariableGroupNode, push: PushFn): void {
	for (const decl of group.declarations) {
		const toks = statementTokens(source, decl.span);
		const eq = group.isConst ? toks.findIndex((tok) => tok.rawText === '=') : -1;
		if (eq >= 0) {
			const value = toks.slice(eq + 1);
			if (value.length > 0) {
				checkValueKeywords(source, { start: decl.span.start + value[0].start, end: decl.span.end }, 'const', push);
			}
			continue;
		}
		checkValueKeywords(source, decl.span, 'statement', push);
	}
}

/** An Enum line that is not `name [= value]`. */
function checkEnumLines(source: string, member: EnumNode, activity: ConditionalActivityTracker | undefined, push: PushFn): void {
	for (const line of member.members) {
		if (activity?.isInactive(line.span)) {
			continue;
		}
		const toks = statementTokens(source, line.span);
		const name = toks[0];
		if (!name) {
			continue;
		}
		// `.asdf`. A number, `123 = 2`, is invalid-identifier-start's.
		if (name.kind === 'punctuation' || name.kind === 'operator' || name.kind === 'unknown') {
			push('malformedStatement', t('vba.diag.malformedLines.isNoEnumMemberAMember', { arg: source.slice(line.span.start, line.span.end).trim() }), line.span);
			continue;
		}
		const next = toks[1];
		if (!next || next.rawText === '=' || (next.start === name.end && /^[$%&!#@]$/.test(next.rawText))) {
			continue;
		}
		const operator = next.kind === 'operator';
		push(
			'malformedStatement',
			operator ? t('vba.diag.malformedLines.followsEnumMemberWhereOnlyCan', { next: next.rawText, name: name.rawText }) : t('vba.diag.malformedLines.followsEnumMemberAMemberIs', { next: next.rawText, name: name.rawText }),
			{ start: line.span.start + next.start, end: line.span.start + next.end },
		);
	}
}

function remDirectiveEffect(keyword: string): string | undefined {
	switch (keyword) {
		case 'if':
			return t('vba.phrase.malformedLines.remEffectIf');
		case 'elseif':
		case 'else':
			return t('vba.phrase.malformedLines.remEffectElseArm');
		case 'end':
		case 'endif':
			return t('vba.phrase.malformedLines.remEffectEndIf');
		default:
			return undefined;
	}
}

/** `Rem` on a directive line: the VBE does not read it as a comment there (issue #1321). */
function checkDirectiveRem(source: string, toks: readonly VbaToken[], hash: number, push: PushFn): void {
	// The lines the parser reads as no directive; one after a colon is
	// directive-trailing-statement's.
	const rem = directiveRem(toks, hash);
	if (!rem || !remDirectiveStarts(source).has(toks[hash].start)) {
		return;
	}
	const keyword = tokenText(toks[hash + 1]);
	const span = { start: toks[hash].start, end: rem.start + 'Rem'.length };
	const effect = remDirectiveEffect(keyword);
	if (effect) {
		push('malformedStatement', t('vba.diag.malformedLines.remDoesNotStartAComment', { effect }), span);
		return;
	}
	const at = toks.indexOf(rem, hash);
	const error = at === hash + 2
		? t('vba.phrase.malformedLines.expectedIdentifier')
		: toks[at - 1]?.rawText === '=' ? t('vba.phrase.malformedLines.expectedExpression') : t('vba.vbeError.expectedEndOfStatement');
	push('malformedStatement', t('vba.diag.malformedLines.remDoesNotStartAComment2', { error }), span);
}

/**
 * `#Const Empty = 1`: a reserved word cannot name a #Const (issue #1321).
 * True when reported, which is then the line's one error.
 */
function checkConstName(toks: readonly VbaToken[], hash: number, push: PushFn): boolean {
	const name = toks[hash + 2];
	// The lexer reads the attribute names and LineInput as identifiers, but
	// the VBE refuses them too: `#Const vb_name = 1`. A bracketed name is
	// allowed, `#Const [Rem] = 1` (both measured in Excel 16.0).
	if (tokenText(toks[hash + 1]) !== 'const' || (name?.kind !== 'keyword' && name?.kind !== 'identifier') || !isReservedIdentifier(name.rawText)) {
		return false;
	}
	push('malformedStatement', t('vba.diag.malformedLines.isAReservedWordSoIt', { name: name.rawText }), { start: name.start, end: name.end });
	return true;
}

/** The start of the first token of the logical line holding `tokens[i]`: a continuation leaves no newline. */
function logicalLineStart(tokens: readonly VbaToken[], i: number): number {
	let first = i;
	while (first > 0 && tokens[first - 1].kind !== 'newline') {
		first--;
	}
	return tokens[first].start;
}
