// Rule family: constant declaration, procedure body, statement, and For-counter overflow checks.

import { MAX_EXPRESSION_DEPTH } from '../../parser/expressionLimits';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ForBlockNode, ProcedureNode, Span, VariableGroupNode } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { jumpTargetLabelDeclaration } from '../../flow/procedureLabels';
import { type PushFn } from '../analysisContext';
import { bankersRound, bodyMayLeaveLoop, isBareOrVbaQualifiedIntrinsicCall, namesIn } from './shared';
import { checkEachCounterPass, loopCountersAt } from '../loopCounters';
import { blockHeaderLeaves, isLoopBlock, selectArms } from '../blockHeaders';
import { fieldChain, variableRoot, variableSymbolIn, type ModuleTypes } from '../typeFields';
import { defTypeOf, normalizeType, stringLiteralValue } from '../typeInference';
import {
	bareAssignmentTarget,
	blockHeaderLineSpan,
	blockHeaderStatements,
	firstExecutableTokenIndex,
	matchParenFrom,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { formatLocalizedIndefinite, t } from '../../i18n';
import {
	BINARY_ON_NUMBERS,
	CONVERSIONS,
	type ChainSegment,
	type NameLookup,
	type NumericType,
	type Overflow,
	RANGES,
	type Typed,
	WHOLE_TYPES,
	WITH_SHEET,
	article,
	chainSegments,
	exactOf,
	inRange,
	isOverflow,
	namesSheet,
	numberInString,
	numericTypeOf,
	rangeText,
	showNumber,
	storedValue,
} from './overflowNumerics';
import { TypedFolder } from './overflowFolder';

export function checkConstDeclarations(
	source: string,
	groups: readonly VariableGroupNode[],
	constants: Pick<ReadonlyMap<string, Typed>, 'get'>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const group of groups) {
		if (!group.isConst || activity?.isInactive(group.span)) {
			continue;
		}
		for (const decl of group.declarations) {
			if (decl.defaultRaw === undefined) {
				continue;
			}
			const toks = statementTokens(source, decl.span);
			const eq = toks.findIndex((tok) => tok.rawText === '=');
			if (eq < 0) {
				continue;
			}
			const value = toks.slice(eq + 1).filter((tok) => tok.kind !== 'comment');
			let divided: Span | undefined;
			const folded = new TypedFolder(value, decl.span.start, (lower) => constants.get(lower), (span) => {
				divided ??= span;
			}).fold();
			if (divided) {
				push('constEvaluationError', t('vba.diag.overflow.constDividesByZeroWhileIt', { name: decl.name }), divided);
				continue;
			}
			const refused = stringConstRefusal(value, decl.asType, decl.span.start);
			if (refused) {
				push(refused.overflow ? 'constOverflow' : 'constEvaluationError', t('vba.diag.overflow.constThisIsAVbeCompile', { name: decl.name, detail: refused.detail, type: refused.overflow ? t('vba.vbeError.overflow') : t('vba.vbeError.typeMismatch') }), refused.span);
				continue;
			}
			if (isOverflow(folded)) {
				push('constOverflow', t('vba.diag.overflow.constOverflowsWhileItIsEvaluated', { name: decl.name, detail: folded.detail }), folded.span);
				continue;
			}
			const declared = numericTypeOf(decl.asType);
			const kept = folded && declared ? storedValue(folded, declared) : undefined;
			if (folded && declared && kept && !inRange(kept.value, declared, kept.exact)) {
				const label = normalizeType(decl.asType) === 'longptr' ? 'LongPtr' : RANGES[declared].label;
				const shown = folded.exact !== undefined ? String(folded.exact) : String(folded.value);
				push('constOverflow', t('vba.diag.overflow.constIsDeclaredAsButIts', { name: decl.name, label, shown, arg: label === 'LongPtr' ? t('vba.phrase.overflowBody.evenLongLongRange') : t('vba.phrase.overflowBody.thatRange') }), { start: decl.span.start + value[0].start, end: decl.span.start + value[value.length - 1].end });
			}
		}
	}
}

/**
 * A Const whose value is a string the declared type cannot take (issue #235,
 * measured in Excel 16.0): `As Long = "abc"`, `As Long = ""`,
 * `As Boolean = "abc"`, `= -"abc"` and `Not ""` are "Type mismatch", and
 * `As Integer = "40000"` is "Overflow". `As Long = "12"`, `As Boolean =
 * "True"` and `-"12"` compile. A string with a digit in it is read by the
 * locale, so only one with none is judged a mismatch.
 */
function stringConstRefusal(
	value: readonly VbaToken[],
	asType: string | undefined,
	base: number,
): { detail: string; span: Span; overflow?: boolean } | undefined {
	// `"" + 1`, `"abc" < 1`, `1 / ""`: a string with no digit beside a number
	// or a Date in arithmetic or a comparison (issue #367, measured in Excel
	// 16.0). `"2" * 2`, `"a" & 1` and `"a" = "b"` compile.
	if (value.length === 3 && BINARY_ON_NUMBERS.has(tokenText(value[1]) || value[1].rawText)) {
		const [a, b] = [value[0], value[2]];
		const text = a.kind === 'stringLiteral' ? a : b.kind === 'stringLiteral' ? b : undefined;
		const other = text === a ? b : a;
		const numberOrDate = other.kind === 'integerLiteral' || other.kind === 'floatLiteral' || other.kind === 'dateLiteral';
		if (text && numberOrDate && !/\d/.test(stringLiteralValue(text.rawText))) {
			return { detail: t('vba.phrase.overflowBody.stringNotNumberBeside', { text: text.rawText, operator: value[1].rawText, other: other.rawText }), span: { start: base + value[0].start, end: base + value[2].end } };
		}
	}
	const operator = value.length === 2 && (value[0].rawText === '-' || tokenText(value[0]) === 'not') ? value[0] : undefined;
	const literal = value[operator ? 1 : 0];
	if (value.length !== (operator ? 2 : 1) || literal?.kind !== 'stringLiteral') {
		return undefined;
	}
	const span = { start: base + value[0].start, end: base + literal.end };
	const text = stringLiteralValue(literal.rawText);
	const hasDigit = /\d/.test(text);
	if (operator) {
		return hasDigit ? undefined : { detail: t('vba.phrase.overflowBody.operatorCannotWorkOnString', { operator: operator.rawText, literal: literal.rawText }), span };
	}
	const declared = normalizeType(asType);
	if (declared === 'boolean') {
		return hasDigit || /^\s*(true|false)\s*$/i.test(text) ? undefined : { detail: t('vba.phrase.overflowBody.notABoolean', { literal: literal.rawText }), span };
	}
	const numeric = numericTypeOf(asType);
	if (!numeric || numeric === 'date') {
		return undefined;
	}
	if (!hasDigit) {
		const typeLabel = RANGES[numeric].label;
		return {
			detail: article(typeLabel) === 'an'
				? t('vba.phrase.overflowBody.notNumberForTypeAn', { literal: literal.rawText, type: typeLabel })
				: t('vba.phrase.overflowBody.notNumberForTypeA', { literal: literal.rawText, type: typeLabel }),
			span,
		};
	}
	const read = numberInString(text);
	if (read === 'overflow') {
		return { detail: t('vba.phrase.overflowBody.spellsPastDoubleRange', { literal: literal.rawText }), span, overflow: true };
	}
	if (read && WHOLE_TYPES.has(numeric) && !inRange(bankersRound(read.value), numeric)) {
		return { detail: t('vba.phrase.overflowBody.outsideTypeRange', { literal: literal.rawText, type: RANGES[numeric].label }), span, overflow: true };
	}
	return undefined;
}

export function checkProcedureBody(
	source: string,
	proc: ProcedureNode,
	env: ReadonlyMap<string, string>,
	outerNames: NameLookup,
	justAssigned: Map<string, Typed>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	memberTarget?: (span: Span) => AssignmentTarget | undefined,
	reached: (node: BodyNode | undefined) => void = () => undefined,
): void {
	// Whether each enclosing With names a sheet, innermost last (issue #411),
	// and its subject's chain (issue #685).
	const withSheets: boolean[] = [];
	const withSubjects: Array<readonly ChainSegment[] | undefined> = [];
	const names: NameLookup = Object.assign(
		(lower: string): Typed | undefined => (lower === WITH_SHEET
			? (withSheets[withSheets.length - 1] ? { value: 0, type: 'long' as const } : undefined)
			: outerNames(lower)),
		outerNames.declares ? { declares: outerNames.declares } : {},
		outerNames.wholeSheetCells ? { wholeSheetCells: outerNames.wholeSheetCells } : {},
		{ withSubject: () => withSubjects[withSubjects.length - 1] },
	);
	const withSubjectOf = (node: BodyNode): readonly ChainSegment[] | undefined => {
		const header = blockHeaderStatements(source, node).before;
		const toks = header ? statementTokens(source, header.span) : [];
		const segments = tokenText(toks[0]) === 'with' ? chainSegments(toks.slice(1)) : undefined;
		// Only a chain from the sheet or Application: a leading `.` would read an outer With.
		return segments && segments.length > 0 && !toks[1]?.rawText.startsWith('.') ? segments : undefined;
	};
	const withNamesSheet = (node: BodyNode): boolean => {
		const header = blockHeaderStatements(source, node).before;
		const toks = header ? statementTokens(source, header.span) : [];
		const segments = tokenText(toks[0]) === 'with' ? chainSegments(toks.slice(1)) : undefined;
		return segments !== undefined && segments.length > 0 && namesSheet(segments, names);
	};
	// Every name a block mentions, its own lines included: `For i = ...` and
	// `If Store(k, n) Then` change what they name as well (issue #237).
	const touchedIn = (node: BodyNode): Set<string> => namesIn(source, node.span);
	const counters = loopCountersAt(source, proc.body, activity);
	const forget = (touched: ReadonlySet<string>): void => {
		for (const lower of touched) {
			forgetName(justAssigned, lower);
		}
	};
	// `loopTouched`: names an enclosing loop changes, which a block nested in
	// it forgets, since it may run on a later pass.
	const visit = (body: readonly BodyNode[], loopTouched: ReadonlySet<string>): void => {
		for (const node of body) {
			if (activity?.isInactive(node.span)) {
				continue;
			}
			if (node.kind === 'ForBlock') {
				checkForCounter(source, node, env, names, push);
			}
			if ('body' in node && Array.isArray(node.body)) {
				// Its header line is evaluated as it is entered: `For i = 1 To
				// CInt(40000)`, `Select Case CInt(40000)` (issue #233). Its body
				// is entered with what is known then: each If arm and each Case
				// from there, a loop's body as its first pass runs it. After it,
				// only what it never names is still known (issue #237).
				const { before, after } = blockHeaderStatements(source, node);
				if (before) {
					reached(node);
					checkStatement(source, before.span, env, names, push, memberTarget);
				}
				// Each If and ElseIf condition, from the state the block is
				// entered with: `If d And 1 Then` (issue #407).
				if (node.kind === 'IfBlock') {
					for (const header of blockHeaderLeaves(source, node)) {
						checkStatement(source, header.span, env, names, push, memberTarget);
					}
				}
				const touched = touchedIn(node);
				forget(loopTouched);
				// Its own lines run first: `If Store(k, n) Then` changes n.
				for (const header of blockHeaderLeaves(source, node)) {
					forget(namesIn(source, header.span));
				}
				const entry = new Map(justAssigned);
				const restore = (): void => {
					justAssigned.clear();
					for (const [lower, value] of entry) {
						justAssigned.set(lower, value);
					}
				};
				if (node.kind === 'IfBlock') {
					for (const branch of node.branches) {
						restore();
						visit(branch.body, loopTouched);
					}
				} else if (node.kind === 'SelectBlock') {
					for (const arm of selectArms(source, node.body)) {
						restore();
						visit(arm, loopTouched);
					}
				} else if (node.kind === 'WithBlock') {
					withSheets.push(withNamesSheet(node));
					withSubjects.push(withSubjectOf(node));
					visit(node.body as BodyNode[], loopTouched);
					withSheets.pop();
					withSubjects.pop();
				} else {
					visit(node.body as BodyNode[], isLoopBlock(node) ? new Set([...loopTouched, ...touched]) : loopTouched);
				}
				restore();
				forget(touched);
				if (after) {
					// A Loop line runs after the body, which may have changed it.
					reached(undefined);
					checkStatement(source, after.span, env, names, push, memberTarget);
				}
				continue;
			}
			if (!isLeafStatement(node)) {
				continue;
			}
			reached(node);
			const spans = statementAndBranchSpans(node);
			const straightLine = spans.length === 1 && !(node.kind === 'Statement' && node.singleLineIfBranches);
			if (!straightLine) {
				justAssigned.clear();
			}
			for (const span of spans) {
				// A loop counter on its first and last passes as well:
				// `For i = 32760 To 32770` then `CInt(i)` overflows on the last
				// (issue #263).
				let stored: ReturnType<typeof checkStatement>;
				checkEachCounterPass(source, span, counters.get(node), () => undefined, (values, report) => {
					if (values.size === 0) {
						stored = checkStatement(source, span, env, names, report, memberTarget);
						return;
					}
					const passNames: NameLookup = (lower) => {
						const value = values.get(lower);
						const type = value === undefined ? undefined : numericTypeOf(env.get(lower));
						return type ? { value: value!, type } : names(lower);
					};
					checkStatement(source, span, env, passNames, report, memberTarget);
				}, push);
				if (!straightLine) {
					continue;
				}
				// Any other mention of a tracked name (a ByRef pass, a label a
				// GoTo could reach) ends what is known about it.
				const toks = statementTokens(source, span);
				if (jumpTargetLabelDeclaration(source, span) || tokenText(toks[firstExecutableTokenIndex(toks)]) === 'gosub') {
					justAssigned.clear();
					continue;
				}
				for (const tok of toks) {
					const lower = tokenName(tok)?.toLowerCase();
					if (lower) {
						forgetName(justAssigned, lower);
					}
				}
				if (stored) {
					justAssigned.set(stored.name, stored.value);
				}
			}
		}
	};
	visit(proc.body, new Set());
}

/** A name, and every member path under it: `t` forgets `t.i`. */
function forgetName(justAssigned: Map<string, Typed>, lower: string): void {
	justAssigned.delete(lower);
	for (const key of justAssigned.keys()) {
		if (key.startsWith(`${lower}.`)) {
			justAssigned.delete(key);
		}
	}
}

/** What a statement assigns: a name, or a member path or array element with its declared type. */
export interface AssignmentTarget {
	name: string;
	valueTokens: VbaToken[];
	asType?: string;
	/** An array element, whose value is not the name's. */
	element?: boolean;
}

/**
 * `t.i = value`, `t.v(2) = value` and `v(2) = value` (issue #253): a numeric
 * member of a Type value, or an element of an array variable or member.
 */
export function memberAssignmentTarget(
	source: string,
	span: Span,
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	types: ModuleTypes,
): AssignmentTarget | undefined {
	const toks = statementTokens(source, span);
	const first = firstExecutableTokenIndex(toks);
	const at = tokenText(toks[first]) === 'let' ? first + 1 : first;
	const lower = tokenName(toks[at])?.toLowerCase();
	const variable = lower ? variableSymbolIn(symbols, proc, lower) : undefined;
	// `ReDim a(2)` with nothing declaring a declares it (issue #685).
	const redimmed = !variable && lower && toks[at + 1]?.rawText === '(' ? implicitReDimType(source, proc, symbols, lower) : undefined;
	if ((variable?.isArray || redimmed) && toks[at + 1]?.rawText === '(') {
		const close = matchParenFrom(toks, at + 1);
		const asType = variable ? variable.asType?.replace(/\(\s*\)\s*$/, '') : redimmed!.asType;
		return close > 0 && toks[close + 1]?.rawText === '='
			? { name: toks[at].rawText, valueTokens: toks.slice(close + 2), asType, element: true }
			: undefined;
	}
	const root = variableRoot(toks, at, variable, types);
	const step = root ? fieldChain(toks, root, types).at(-1) : undefined;
	const end = step ? step.close ?? step.at : -1;
	if (!step || toks[end + 1]?.rawText !== '=' || (step.field.isArray && step.open === undefined) || (!step.field.isArray && !step.path)) {
		return undefined;
	}
	return { name: step.path ?? step.display, valueTokens: toks.slice(end + 2), asType: step.field.typeName, element: step.field.isArray };
}

/**
 * The element type of an array a ReDim in the procedure declares, nothing
 * else declaring it: `ReDim a(2) As Integer`, or `ReDim a(2)` under
 * `DefInt A-Z` (issue #685, measured in Excel 16.0). Undefined when no
 * ReDim declares the name.
 */
function implicitReDimType(source: string, proc: ProcedureNode, symbols: ReturnType<typeof buildModuleSymbols>, lower: string): { asType?: string } | undefined {
	const text = source.slice(proc.span.start, proc.span.end);
	for (const match of text.matchAll(/^[ \t]*(?:\d+[ \t]+)?ReDim[ \t]+(?:Preserve[ \t]+)?([^'\r\n]*)/gim)) {
		let depth = 0;
		let from = 0;
		const items: string[] = [];
		for (let i = 0; i <= match[1].length; i++) {
			const ch = match[1][i];
			if (ch === '(') {
				depth++;
			} else if (ch === ')') {
				depth--;
			} else if ((ch === ',' && depth === 0) || i === match[1].length) {
				items.push(match[1].slice(from, i));
				from = i + 1;
			}
		}
		for (const item of items) {
			const parts = /^\s*([A-Za-z]\w*)\s*\(.*\)\s*(?:As\s+([A-Za-z]\w*))?\s*$/i.exec(item);
			if (parts?.[1].toLowerCase() === lower) {
				return { asType: parts[2] ?? defTypeOf(symbols, parts[1]) };
			}
		}
	}
	return undefined;
}

/** The value a bare assignment provably stores, when the rule can tell. */
function checkStatement(
	source: string,
	span: Span,
	env: ReadonlyMap<string, string>,
	names: NameLookup,
	push: PushFn,
	memberTarget?: (span: Span) => AssignmentTarget | undefined,
): { name: string; value: Typed } | undefined {
	const toks = statementTokens(source, span);
	const first = firstExecutableTokenIndex(toks);
	const head = tokenText(toks[first]);
	if (head === 'const' || head === 'dim' || head === 'static' || head === 'redim') {
		return undefined;
	}
	const reported = new Set<string>();
	const report = (folded: Overflow): void => {
		const key = `${folded.span.start}:${folded.span.end}`;
		if (!reported.has(key)) {
			reported.add(key);
			push('arithmeticOverflow', t('vba.diag.overflow.thisWillRaiseRunTimeError', { detail: folded.detail }), folded.span);
		}
	};
	let stored: { name: string; value: Typed } | undefined;
	const bare: AssignmentTarget | undefined = bareAssignmentTarget(source, span) ?? memberTarget?.(span);
	if (bare) {
		const value = bare.valueTokens.filter((tok) => tok.kind !== 'comment');
		const folded = new TypedFolder(value, span.start, names).fold();
		const declared = bare.asType ?? env.get(bare.name.toLowerCase());
		const target = numericTypeOf(declared);
		if (isOverflow(folded)) {
			report(folded);
		} else if (folded?.pastDate !== undefined && target === 'date') {
			// A Date local holds it without raising (issue #405).
			if (!bare.element) {
				stored = { name: bare.name.toLowerCase(), value: folded };
			}
		} else if (folded && !target && !bare.element && env.has(bare.name.toLowerCase()) && (normalizeType(declared) ?? 'variant') === 'variant') {
			// A Variant holds the value with its own type: `v = 2147483648#`
			// then `v Mod 7` converts a Double to Long and raises 6 (issue #480).
			stored = { name: bare.name.toLowerCase(), value: { ...folded, variant: true } };
		} else if (folded && target) {
			const kept = storedValue(folded, target);
			if (!inRange(kept.value, target, kept.exact)) {
				const shown = kept.exact !== undefined ? String(kept.exact) : showNumber(kept.value);
				const rounded = kept.value !== folded.value ? t('vba.phrase.overflowBody.roundsTo', { from: showNumber(folded.value), to: showNumber(kept.value) }) : '';
				const isLongPtr = normalizeType(declared) === 'longptr';
				const label = formatLocalizedIndefinite(
					isLongPtr ? t('vba.phrase.overflowBody.longPtrMaxLongLong') : RANGES[target].label,
					isLongPtr ? 'LongPtr' : RANGES[target].label,
				);
				const into = bare.element ? t('vba.phrase.overflowBody.elementOf', { name: bare.name }) : `'${bare.name}'`;
				// A Variant's number past the Date range is a Type mismatch, where
				// a typed one's is an Overflow (issue #329, measured in Excel 16.0).
				const variantDate = target === 'date' && folded.variant === true;
				push(variantDate ? 'assignmentTypeMismatch' : 'arithmeticOverflow', t('vba.diag.overflow.assignmentToStoresInWhoseRange', { into, shown, rounded, label, arg2: rangeText(target), type: variantDate ? t('vba.vbeError.runtimeError13Code') : t('vba.phrase.overflowBody.runtimeError6Code') }), {
					start: span.start + value[0].start,
					end: span.start + value[value.length - 1].end,
				});
				return undefined;
			}
			if (!bare.element) {
				stored = { name: bare.name.toLowerCase(), value: { value: kept.value, type: target, ...(kept.exact !== undefined ? { exact: kept.exact } : {}) } };
			}
		}
	}
	// A condition is evaluated whole: `If d And 1 Then` with d past the Long
	// range converts it for And and raises 6 (issue #407, measured in Excel
	// 16.0), as `x = d And 1` does.
	const doCondition = (head === 'do' || head === 'loop') && ['while', 'until'].includes(tokenText(toks[first + 1]));
	const conditionFrom = head === 'if' || head === 'elseif' || head === 'while' ? first + 1 : doCondition ? first + 2 : -1;
	if (conditionFrom > 0) {
		const then = toks.findIndex((tok, k) => k >= conditionFrom && tokenText(tok) === 'then');
		const condition = toks.slice(conditionFrom, then < 0 ? toks.length : then).filter((tok) => tok.kind !== 'comment');
		const folded = condition.length > 0 ? new TypedFolder(condition, span.start, names).fold() : undefined;
		if (isOverflow(folded)) {
			report(folded);
		}
	}
	// Every other part the statement evaluates on its own: a call's
	// arguments, an operand of & or a comparison, an array index, a
	// conversion anywhere (issue #232). `Main = CStr(CInt(40000))` and
	// `IIf(True, 0, CInt(40000))` overflow as `Main = CInt(40000)` does.
	const reportPastDate = (folded: Typed, at: Span): void => {
		const key = `${at.start}:${at.end}`;
		if (!reported.has(key)) {
			reported.add(key);
			push('runtimeArgumentValue', t('vba.diag.overflow.isADateOutsideTheDate', { pastDate: folded.pastDate, value: showNumber(folded.value) }), at);
		}
	};
	checkParts(toks, span.start, names, report, reportPastDate);
	return stored;
}

/**
 * Keywords that stand between separately evaluated parts: the operators the
 * folder does not fold, and the statement words around an expression. A
 * keyword that is an operand or a function, `Date` or `CInt`, is not one:
 * `Date - 32767% - 2%` is Date arithmetic, and its tail is no Integer sum.
 */
const PART_KEYWORDS: ReadonlySet<string> = new Set([
	'and', 'or', 'xor', 'eqv', 'imp', 'not', 'like', 'is', 'if', 'then', 'else', 'elseif',
	'to', 'step', 'print', 'call', 'set', 'let', 'return', 'while', 'until', 'case', 'with',
	'select', 'each', 'in', 'goto', 'gosub', 'on',
]);

/**
 * Tokens that end one separately evaluated part of an expression: a comma,
 * `:=`, every operator the folder does not fold (&, comparisons), and the
 * keywords above, so `Debug.Print 200 * 200` leaves `200 * 200` to fold.
 */
function endsPart(tok: VbaToken): boolean {
	if (tok.rawText === ',' || tok.rawText === ';' || tok.rawText === ':=') {
		return true;
	}
	if (tok.kind === 'operator') {
		return !['+', '-', '*', '/', '\\', '^', '(', ')', '.', '!'].includes(tok.rawText);
	}
	return tok.kind === 'keyword' && PART_KEYWORDS.has(tokenText(tok));
}

/**
 * Folds each part of `toks` that is evaluated on its own; a part that does not
 * fold is searched for parenthesized parts that do, so an argument nested at
 * any depth is reached.
 */
function checkParts(
	toks: readonly VbaToken[],
	base: number,
	names: NameLookup,
	report: (folded: Overflow) => void,
	reportPastDate?: (folded: Typed, span: Span) => void,
	callee?: string,
	nesting = 0,
): void {
	if (nesting >= MAX_EXPRESSION_DEPTH) { return; }
	let from = 0;
	const part = (to: number): void => {
		const start = from;
		const piece = toks.slice(from, to).filter((tok) => tok.kind !== 'comment');
		from = to + 1;
		if (piece.length === 0) {
			return;
		}
		const folded = new TypedFolder(piece, base, names).fold();
		if (isOverflow(folded)) {
			report(folded);
			return;
		}
		if (folded !== undefined) {
			if (folded.pastDate !== undefined && readsPastDate(toks, start, to, callee)) {
				reportPastDate?.(folded, { start: base + piece[0].start, end: base + piece[piece.length - 1].end });
			}
			return;
		}
		for (let i = 0; i < piece.length; i++) {
			if (piece[i].rawText !== '(') {
				continue;
			}
			const close = matchParenFrom(piece, i);
			if (close < 0) {
				return;
			}
			// A conversion folds with its call: `CInt(40000)` overflows though 40000 does not.
			const callee = tokenText(piece[i - 1]);
			if (CONVERSIONS.has(callee) && isBareOrVbaQualifiedIntrinsicCall(piece, i - 1)) {
				const start = piece[i - 2]?.rawText === '.' ? i - 3 : i - 1;
				const call = new TypedFolder(piece.slice(start, close + 1), base, names).fold();
				if (isOverflow(call)) {
					report(call);
					i = close;
					continue;
				}
			}
			checkParts(piece.slice(i + 1, close), base, names, report, reportPastDate, tokenText(piece[i - 1]), nesting + 1);
			i = close;
		}
	};
	let depth = 0;
	for (let i = 0; i < toks.length; i++) {
		const raw = toks[i].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth--;
		} else if (depth === 0 && endsPart(toks[i])) {
			part(i);
		}
	}
	part(toks.length);
}

/**
 * The built-ins that raise 5 when given a Date past the Date range (issue
 * #405, measured in Excel 16.0). CDate, CVar, CLng, CDbl, CCur, IsDate,
 * IsNumeric, TypeName, VarType and a comparison take it and run.
 */
const PAST_DATE_READERS: ReadonlySet<string> = new Set([
	'cstr', 'str', 'format', 'formatdatetime', 'year', 'month', 'day', 'weekday', 'hour', 'minute', 'second',
	'dateadd', 'datepart', 'datediff', 'datevalue', 'ucase', 'mid', 'left', 'val', 'instr', 'replace',
]);

/**
 * Whether the part `toks[start..to)` is read as text or as a date: an
 * argument of one of the built-ins above, an operand of `&`, or what
 * `Debug.Print` prints.
 */
function readsPastDate(toks: readonly VbaToken[], start: number, to: number, callee: string | undefined): boolean {
	if (callee !== undefined && PAST_DATE_READERS.has(callee)) {
		return true;
	}
	if (toks[start - 1]?.rawText === '&' || toks[to]?.rawText === '&') {
		return true;
	}
	return tokenText(toks[start - 1]) === 'print' && toks[start - 2]?.rawText === '.' && tokenText(toks[start - 3]) === 'debug';
}

/**
 * `For i = 1 To 32767` with i an Integer: the counter is incremented past its
 * last value before the exit test, and the increment overflows (measured:
 * `To 32767` raises, `To 32766` runs; `For b = 0 To 255` raises for a Byte).
 */
function checkForCounter(
	source: string,
	node: ForBlockNode,
	env: ReadonlyMap<string, string>,
	names: NameLookup,
	push: PushFn,
): void {
	if (node.each || !node.controlVariable) {
		return;
	}
	const type = numericTypeOf(env.get(node.controlVariable.toLowerCase()));
	if (!type || type === 'single' || type === 'double' || type === 'currency' || type === 'date') {
		return;
	}
	// The header with any lines a ` _` continues it onto (issue #289).
	const header = blockHeaderLineSpan(source, node.span);
	const toks = statementTokensAfterLeadingLabel(source, header);
	const to = toks.findIndex((tok) => tokenText(tok) === 'to');
	if (to < 0) {
		return;
	}
	const step = toks.findIndex((tok) => tokenText(tok) === 'step');
	const limitToks = toks.slice(to + 1, step > 0 ? step : toks.length).filter((tok) => tok.kind !== 'comment');
	// The For line converts its start, limit and step to the counter's type
	// as it runs, before the first pass (issue #263, measured in Excel 16.0):
	// `For b = 5 To 3 Step -1` on a Byte raises 6 there, and so does a limit
	// past the type, whatever Exit For the body holds.
	if (type !== 'longlong') {
		const eqAt = toks.findIndex((tok) => tok.rawText === '=');
		const parts: Array<[string, readonly VbaToken[]]> = [
			[t('vba.phrase.overflowBody.forPartStart'), eqAt > 0 ? toks.slice(eqAt + 1, to) : []],
			[t('vba.phrase.overflowBody.forPartLimit'), limitToks],
			[t('vba.phrase.overflowBody.forPartStep'), step > 0 ? toks.slice(step + 1) : []],
		];
		for (const [which, part] of parts) {
			const value = part.filter((tok) => tok.kind !== 'comment');
			const folded = value.length === 0 ? undefined : new TypedFolder(value, header.start, names).fold();
			if (!folded || isOverflow(folded) || inRange(bankersRound(folded.value), type)) {
				continue;
			}
			push(
				'forCounterOverflow',
				t('vba.diag.overflow.counterIsAndTheForLine', { controlVariable: node.controlVariable, label: RANGES[type].label, which, value: folded.value }),
				{ start: header.start + value[0].start, end: header.start + value[value.length - 1].end },
			);
			return;
		}
	}
	const limit = new TypedFolder(limitToks, header.start, names).fold();
	const stepValue = step > 0 ? new TypedFolder(toks.slice(step + 1).filter((tok) => tok.kind !== 'comment'), header.start, names).fold() : { value: 1, type: 'integer' as NumericType };
	if (!limit || isOverflow(limit) || !stepValue || isOverflow(stepValue) || stepValue.value === 0 || !Number.isInteger(stepValue.value)) {
		return;
	}
	// VBA converts start, limit and step to the counter's integer type using
	// banker's rounding before the loop runs (`For b = 0 To 254.4` ends at 254).
	const limitVal = type === 'longlong' ? limit.value : bankersRound(limit.value);
	// The counter's last value is the start plus whole steps: `For i = 1 To
	// 32766 Step 2` ends at 32765 and runs (measured). A step of 1 or -1 ends
	// at the limit whatever the start.
	const eq = toks.findIndex((tok) => tok.rawText === '=');
	const start = eq > 0 ? new TypedFolder(toks.slice(eq + 1, to).filter((tok) => tok.kind !== 'comment'), header.start, names).fold() : undefined;
	let last: number;
	if (Math.abs(stepValue.value) === 1) {
		last = limitVal;
	} else if (start && !isOverflow(start)) {
		const startVal = type === 'longlong' ? start.value : bankersRound(start.value);
		const passes = Math.floor((limitVal - startVal) / stepValue.value);
		if (passes < 0) {
			return; // the loop body never runs and the counter stays at the start
		}
		last = startVal + passes * stepValue.value;
	} else {
		return;
	}
	const range = RANGES[type];
	let lastShown = String(last);
	let overflows = stepValue.value > 0 ? last + stepValue.value > range.max : last + stepValue.value < range.min;
	if (type === 'longlong') {
		// Exactly: a double cannot tell 2^63 - 1 from 2^63 (issue #232).
		const exactLast = Math.abs(stepValue.value) === 1 ? exactOf(limit) : undefined;
		const exactStep = exactOf(stepValue);
		if (exactLast === undefined || exactStep === undefined) {
			return;
		}
		overflows = !inRange(0, 'longlong', exactLast + exactStep);
		lastShown = String(exactLast);
	}
	if (!overflows || bodyMayLeaveLoop(source, node.body)) {
		return;
	}
	push(
		'forCounterOverflow',
		t('vba.diag.overflow.counterIsAfterItsLastPass', { controlVariable: node.controlVariable, label: range.label, lastShown, value: stepValue.value }),
		{ start: header.start + limitToks[0].start, end: header.start + limitToks[limitToks.length - 1].end },
	);
}
