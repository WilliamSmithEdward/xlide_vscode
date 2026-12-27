// Rule family: non-numeric string operands in arithmetic and comparison expressions.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { RELATIONAL_OPERATORS as COMPARISON_OPERATORS } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, LeafStatementNode, ModuleNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { type PushFn } from '../analysisContext';
import {
	isNumericType,
	isProvablyNonNumericString,
	stringConstantsInScope,
	knownLocalLiteralValuesAt,
	unreachableStatementsIn,
	type KnownLocalValue,
	nonnumericStringArithmeticOperand,
	normalizeType,
	stringLiteralValue,
	typeEnvironmentFor,
} from '../typeInference';
import { isInvalidBooleanString, isInvalidDateString } from '../stringConversion';
import { isBareOrVbaQualifiedIntrinsicCall } from './shared';
import {
	elementOperandEndingAt,
	elementsWrittenIn,
	elementOperandStartingAt,
	knownArrayShapesAt,
	moduleOptionBase,
	type ElementOperand,
	type FixedArrayBound,
} from './arrays';
import {
	absoluteSpan,
	bareAssignmentTarget,
	blockFooterLineSpan,
	blockHeaderLineSpan,
	firstExecutableTokenIndex,
	matchParenFrom,
	statementTokens,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import { straightLineAssignments } from '../straightLineValues';
import { t } from '../../i18n';

/**
 * Rule: an arithmetic operator raises error 13 for a nonnumeric string operand
 * whatever the result goes into (issue #119; each measured in Excel 16.0):
 * `v = "abc" + 1` into a Variant, `Main = "abc" + 1` as a function result,
 * `Not "abc"`, `-"abc"`, `If "abc" = 1 Then`, and `s * 2` with s holding
 * "abc". The assignment and argument rules only saw the numeric-target case.
 * `+` and the comparisons need a NUMBER on the other side, because two strings
 * concatenate and compare as text; `- * / \ ^ Mod` and the unary forms
 * always coerce.
 */
export function checkStringArithmeticOperands(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): ProcedureStatementVisitor {
	const optionBase = moduleOptionBase(mod, activity);
	return (member) => {
		const env = typeEnvironmentFor(symbols, member);
		const valuesAt = knownLocalLiteralValuesAt(source, member, symbols, activity);
		// A statement a known guard keeps from running (issue #273).
		const unreachable = unreachableStatementsIn(source, member, symbols, activity);
		let known: ReadonlyMap<string, KnownLocalValue> = new Map();
		// The arrays the locals hold at the statement, read only when an
		// operand indexes one: `v(1) + 1` with v = Array("1", "b") (issue #260).
		let shapesAt: ((stmt: LeafStatementNode) => ReadonlyMap<string, FixedArrayBound>) | undefined;
		let current: LeafStatementNode | undefined;
		let shapes: ReadonlyMap<string, FixedArrayBound> | undefined;
		let written: ReadonlySet<string> | undefined;
		const shapesHere = (): ReadonlyMap<string, FixedArrayBound> => {
			if (!current) {
				return EMPTY_SHAPES;
			}
			if (!shapes) {
				shapesAt ??= knownArrayShapesAt(source, symbols, member, activity, optionBase);
				written ??= elementsWrittenIn(source, member, activity);
				const all = shapesAt(current);
				shapes = written.size === 0 ? all : new Map([...all].filter(([lower]) => !written!.has(lower)));
			}
			return shapes;
		};
		const elementSpan = (spanStart: number, toks: readonly VbaToken[], element: ElementOperand): Span => ({
			start: spanStart + toks[element.first].start,
			end: spanStart + toks[element.last].end,
		});
		const elementString = (spanStart: number, toks: readonly VbaToken[], element: ElementOperand | undefined): string | undefined => {
			if (typeof element?.value !== 'string' || !isProvablyNonNumericString(element.value)) {
				return undefined;
			}
			const span = elementSpan(spanStart, toks, element);
			return t('vba.phrase.expressionsArithmetic.holdsValue', { name: source.slice(span.start, span.end), value: JSON.stringify(element.value) });
		};
		const stringConsts = stringConstantsInScope(symbols, member);
		const constantOf = (tok: VbaToken): string | undefined => {
			const name = tokenName(tok)?.toLowerCase();
			return name && !known.has(name) ? stringConsts.get(name) : undefined;
		};
		const nonnumericString = (tok: VbaToken | undefined): string | undefined => {
			if (!tok) {
				return undefined;
			}
			if (tok.kind === 'stringLiteral') {
				const value = stringLiteralValue(tok.rawText);
				return isProvablyNonNumericString(value) ? t('vba.phrase.expressionsArithmetic.stringLiteral', { token: tok.rawText }) : undefined;
			}
			const name = tokenName(tok)?.toLowerCase();
			const local = name ? known.get(name) : undefined;
			if (local?.kind === 'string' && !local.contentMutated && isProvablyNonNumericString(local.value as string)) {
				return t('vba.phrase.expressionsArithmetic.holdsValue', { name: tok.rawText, value: JSON.stringify(local.value) });
			}
			const constant = constantOf(tok);
			return constant !== undefined && isProvablyNonNumericString(constant)
				? t('vba.phrase.expressionsArithmetic.constantIsValue', { name: tok.rawText, value: JSON.stringify(constant) })
				: undefined;
		};
		// A condition converts to Boolean: "True" and numbers run, "yes"
		// and " True " raise 13 (issue #191).
		const nonBooleanString = (tok: VbaToken | undefined): string | undefined => {
			if (tok?.kind === 'stringLiteral') {
				return isInvalidBooleanString(stringLiteralValue(tok.rawText)) ? t('vba.phrase.expressionsArithmetic.stringLiteral', { token: tok.rawText }) : undefined;
			}
			const name = tok ? tokenName(tok)?.toLowerCase() : undefined;
			const local = name ? known.get(name) : undefined;
			if (local?.kind === 'string' && !local.contentMutated && isInvalidBooleanString(local.value as string)) {
				return t('vba.phrase.expressionsArithmetic.holdsValue', { name: tok!.rawText, value: JSON.stringify(local.value) });
			}
			return undefined;
		};
		const numeric = (tok: VbaToken | undefined): boolean => {
			if (!tok) {
				return false;
			}
			// A date adds and compares as a number: #1/1/2000# + "abc" raises.
			if (tok.kind === 'integerLiteral' || tok.kind === 'floatLiteral' || tok.kind === 'dateLiteral') {
				return true;
			}
			const name = tokenName(tok)?.toLowerCase();
			if (!name) {
				return false;
			}
			if (known.get(name)?.kind === 'number') {
				return true;
			}
			const type = normalizeType(env.get(name));
			return type !== undefined && isNumericType(type);
		};
		// A comparison converts only between typed operands: a Variant on
		// either side compares without converting, so `v = "abc"` with v
		// holding 5 is False and `v = 5` with v holding "abc" is False too
		// (issue #268, measured in Excel 16.0). The number side is a literal
		// or a name declared a number type, and the string side a literal,
		// a String or a Const.
		const declaredType = (tok: VbaToken | undefined): string | undefined => {
			const name = tok ? tokenName(tok)?.toLowerCase() : undefined;
			return name ? normalizeType(env.get(name)) : undefined;
		};
		const typedNumber = (tok: VbaToken | undefined): boolean => {
			if (tok?.kind === 'integerLiteral' || tok?.kind === 'floatLiteral') {
				return true;
			}
			const type = declaredType(tok);
			return type !== undefined && isNumericType(type);
		};
		const typedString = (tok: VbaToken | undefined): boolean => {
			if (!tok || tok.kind === 'stringLiteral') {
				return tok !== undefined;
			}
			const type = declaredType(tok);
			return type === 'string' || (type === undefined && constantOf(tok) !== undefined);
		};
		/** The string a typed string operand holds, for a Date or Boolean comparison. */
		const typedStringValue = (tok: VbaToken | undefined): { value: string; what: string } | undefined => {
			if (!tok || !typedString(tok)) {
				return undefined;
			}
			if (tok.kind === 'stringLiteral') {
				return { value: stringLiteralValue(tok.rawText), what: t('vba.phrase.expressionsArithmetic.stringLiteral', { token: tok.rawText }) };
			}
			const local = known.get(tokenName(tok)!.toLowerCase());
			if (local?.kind === 'string' && !local.contentMutated) {
				return { value: local.value as string, what: t('vba.phrase.expressionsArithmetic.holdsValue', { name: tok.rawText, value: JSON.stringify(local.value) }) };
			}
			const constant = constantOf(tok);
			return constant === undefined ? undefined : { value: constant, what: t('vba.phrase.expressionsArithmetic.constantIsValue', { name: tok.rawText, value: JSON.stringify(constant) }) };
		};
		/** A typed Date or Boolean compared with a string it cannot read: `d = "abc"`, `b = "yes"`. */
		const unreadableAs = (typed: VbaToken | undefined, other: VbaToken | undefined): { what: string; as: string } | undefined => {
			const type = declaredType(typed);
			const string = type === 'date' || type === 'boolean' ? typedStringValue(other) : undefined;
			if (!string) {
				return undefined;
			}
			const invalid = type === 'date' ? isInvalidDateString(string.value) : isInvalidBooleanString(string.value);
			return invalid
				? { what: string.what, as: type === 'date' ? t('vba.phrase.expressionsArithmetic.aDate') : t('vba.phrase.expressionsArithmetic.aBoolean') }
				: undefined;
		};
		const reportConversion = (span: Span, arg: string): void => {
			push('stringArithmeticCoercion', t('vba.diag.expressions.thisWillRaiseRunTimeError', { arg }), span);
		};
		// A condition that is one string: `If answer Then`, `Do While "abc"`.
		const checkCondition = (spanStart: number, toks: readonly VbaToken[], from: number, to: number, keyword: string): void => {
			if (to - from !== 1) {
				return;
			}
			const what = nonBooleanString(toks[from]);
			if (what) {
				reportConversion(
					absoluteSpan({ start: spanStart, end: spanStart }, toks[from]),
					t('vba.phrase.expressionsArithmetic.keywordConvertsToBoolean', { keyword, what }),
				);
			}
		};
		const conditionEnd = (toks: readonly VbaToken[], from: number): number => {
			const then = toks.findIndex((tok, k) => k >= from && tokenText(tok) === 'then');
			const comment = toks.findIndex((tok, k) => k >= from && tok.kind === 'comment');
			return then >= 0 ? then : comment >= 0 ? comment : toks.length;
		};
		// Block headers and footers are no statements of their own, so the
		// walk reads them here: If, Do and Loop conditions, While, a For
		// loop's bounds and Case values against a number (issue #191).
		known = valuesAt(undefined);
		// Only a string literal, or a local known to hold a string, can be
		// reported; a header with neither is not read.
		const knowsStrings = [...known.values()].some((value) => value.kind === 'string');
		const mayHoldString = (span: Span): boolean => knowsStrings || source.slice(span.start, span.end).includes('"');
		let forReaching: ReturnType<typeof straightLineAssignments> | undefined;
		const visitBlocks = (body: readonly BodyNode[]): void => {
			for (const node of body) {
				if (activity?.isInactive(node.span) || unreachable.has(node) || !('body' in node) || !Array.isArray(node.body)) {
					continue;
				}
				// `For i = 1 To v` with v a Variant the straight line just set to
				// Null: a bound must be a number (issue #332, measured: 94).
				if (node.kind === 'ForBlock' && !node.each) {
					const header = blockHeaderLineSpan(source, node.span);
					const headToks = statementTokens(source, header);
					const to = headToks.findIndex((tok) => tokenText(tok) === 'to');
					const step = headToks.findIndex((tok) => tokenText(tok) === 'step');
					const eq = headToks.findIndex((tok) => tok.rawText === '=');
					for (const [from, until] of [[eq + 1, to], [to + 1, step > 0 ? step : headToks.length], [step + 1, step > 0 ? headToks.length : -1]]) {
						const lower = until - from === 1 && from > 0 ? tokenName(headToks[from])?.toLowerCase() : undefined;
						const held = lower ? (forReaching ??= straightLineAssignments(source, member.body, activity)).get(node)?.get(lower)?.filter((tok) => tok.kind !== 'comment') : undefined;
						if (held?.length === 1 && tokenText(held[0]) === 'null') {
							push('variantValueMisuse', t('vba.diag.expressions.holdsNullHereAndForNeeds', { token: headToks[from].rawText }), absoluteSpan(header, headToks[from]));
						}
					}
				}
				// The opening line sees what reaches the block: `x = "abc"` then
				// `While x`, though the body assigns x again (issue #424).
				known = valuesAt(node);
				const reachingString = [...known.values()].some((value) => value.kind === 'string');
				if (node.kind !== 'SelectBlock' && !reachingString && !mayHoldString(blockHeaderLineSpan(source, node.span)) && !(node.kind === 'DoBlock' && mayHoldString(blockFooterLineSpan(source, node.span)))) {
					known = valuesAt(undefined);
					visitBlocks(node.body as BodyNode[]);
					continue;
				}
				const header = blockHeaderLineSpan(source, node.span);
				const headToks = statementTokens(source, header);
				const head = tokenText(headToks[0]);
				scanOperators(header.start, headToks, -1);
				if (node.kind === 'IfBlock' && head === 'if') {
					checkCondition(header.start, headToks, 1, conditionEnd(headToks, 1), 'If');
				} else if ((node.kind === 'DoBlock' || node.kind === 'WhileBlock') && headToks.length > 1) {
					const keyword = tokenText(headToks[head === 'do' ? 1 : 0]);
					if (keyword === 'while' || keyword === 'until') {
						const from = head === 'do' ? 2 : 1;
						checkCondition(header.start, headToks, from, conditionEnd(headToks, from), keyword === 'while' ? 'While' : 'Until');
					}
				}
				if (node.kind === 'DoBlock') {
					const footer = blockFooterLineSpan(source, node.span);
					const footToks = statementTokens(source, footer);
					if (tokenText(footToks[0]) === 'loop' && (tokenText(footToks[1]) === 'while' || tokenText(footToks[1]) === 'until')) {
						// The Loop line runs after the body, with what the body leaves.
						const entering = known;
						known = valuesAt(undefined);
						scanOperators(footer.start, footToks, -1);
						checkCondition(footer.start, footToks, 2, conditionEnd(footToks, 2), tokenText(footToks[1]) === 'while' ? 'While' : 'Until');
						known = entering;
					}
				}
				if (node.kind === 'ForBlock' && !node.each && node.controlVariable && numeric({ kind: 'identifier', rawText: node.controlVariable, start: 0, end: 0 } as VbaToken)) {
					checkForBounds(header.start, headToks);
				}
				// The selector is judged with each value: a typed number, Date or
				// Boolean converts; a Variant does not.
				if (node.kind === 'SelectBlock' && head === 'select' && conditionEnd(headToks, 2) === 3) {
					for (const item of node.body) {
						if (isLeafStatement(item) && !activity?.isInactive(item.span)) {
							checkCaseValues(item.span, headToks[2]);
						}
					}
				}
				visitBlocks(node.body as BodyNode[]);
			}
		};
		// `For i = 1 To "abc"`: a bound converts to the counter's number.
		const checkForBounds = (spanStart: number, toks: readonly VbaToken[]): void => {
			const eq = toks.findIndex((tok) => tok.rawText === '=');
			const to = toks.findIndex((tok) => tokenText(tok) === 'to');
			const step = toks.findIndex((tok) => tokenText(tok) === 'step');
			const end = conditionEnd(toks, 0);
			const bounds: Array<[number, number, 'start' | 'end' | 'step']> = [[eq + 1, to, 'start'], [to + 1, step > 0 ? step : end, 'end'], ...(step > 0 ? [[step + 1, end, 'step'] as [number, number, 'start' | 'end' | 'step']] : [])];
			for (const [from, until, which] of bounds) {
				const what = until - from === 1 && from > 0 ? nonnumericString(toks[from]) : undefined;
				if (what) {
					const detail = which === 'start'
						? t('vba.phrase.expressionsArithmetic.forConvertsStart', { what })
						: which === 'end'
							? t('vba.phrase.expressionsArithmetic.forConvertsEnd', { what })
							: t('vba.phrase.expressionsArithmetic.forConvertsStep', { what });
					reportConversion(absoluteSpan({ start: spanStart, end: spanStart }, toks[from]), detail);
				}
			}
		};
		// `Select Case 1` then `Case "abc"`: each value is compared as a number.
		// The selector is a typed number, Date or Boolean: a Variant selector
		// compares without converting (issue #268).
		const checkCaseValues = (span: Span, selector: VbaToken): void => {
			const toks = statementTokens(source, span);
			if (tokenText(toks[0]) !== 'case' || tokenText(toks[1]) === 'else') {
				return;
			}
			const end = conditionEnd(toks, 1);
			const judge = (value: VbaToken | undefined): boolean => {
				if (!value) {
					return false;
				}
				const unreadable = unreadableAs(selector, value);
				if (unreadable) {
					reportConversion(
						absoluteSpan(span, value),
						t('vba.phrase.expressionsArithmetic.caseComparesUnreadable', { what: unreadable.what, as: unreadable.as }),
					);
					return true;
				}
				// A Case value converts to the selector's type even from a
				// Variant: `Select Case n` on a Long with `Case w`, w holding
				// "abc", raises 13 (measured), where `w = n` runs.
				const what = typedNumber(selector) ? nonnumericString(value) : undefined;
				if (what) {
					reportConversion(absoluteSpan(span, value), t('vba.phrase.expressionsArithmetic.caseComparesNumber', { what }));
				}
				return what !== undefined;
			};
			let from = 1;
			for (let k = 1; k <= end; k++) {
				if (k === end || toks[k].rawText === ',') {
					if (k - from === 1) {
						judge(toks[from]);
					} else if (k - from === 3 && tokenText(toks[from]) === 'is' && toks[from + 1].kind === 'operator') {
						// `Case Is > "abc"` compares the same way (issue #243).
						judge(toks[from + 2]);
					} else if (k - from === 3 && tokenText(toks[from + 1]) === 'to') {
						// `Case "a" To "z"`: the first end that fails (issue #268).
						if (!judge(toks[from])) {
							judge(toks[from + 2]);
						}
					}
					from = k + 1;
				}
			}
		};
		// Logical operators convert a string operand to a number, and bind
		// loosest: in `s = "yes" Or t` the string is the `=`'s. An operand is
		// judged only when it stands alone between the operator and a
		// boundary.
		const standsAlone = (toks: readonly VbaToken[], index: number): boolean => {
			const tok = toks[index];
			if (!tok) {
				return true;
			}
			const word = tokenText(tok);
			return tok.rawText === '(' || tok.rawText === ')' || tok.rawText === ',' || tok.rawText === ':' || tok.kind === 'comment'
				|| LOGICAL_OPERATORS.has(word) || word === 'then' || word === 'if' || word === 'elseif' || word === 'while'
				|| word === 'until' || word === 'not';
		};
		function scanOperators(spanStart: number, toks: readonly VbaToken[], assignIndex: number, branchAssigns: ReadonlySet<number> = new Set()): void {
			const at = (tok: VbaToken): Span => absoluteSpan({ start: spanStart, end: spanStart }, tok);
			for (let i = 0; i < toks.length; i++) {
				if (i === assignIndex || branchAssigns.has(i)) {
					continue;
				}
				const tok = toks[i];
				const word = tokenText(tok);
				const rawLeft = toks[i - 1];
				const left = toks[i - 2]?.rawText === '.' || toks[i - 2]?.rawText === '!' ? undefined : rawLeft;
				const right = toks[i + 1];
				const report = (span: Span, what: string): void => {
					push(
						'stringArithmeticCoercion',
						t('vba.diag.expressions.operatorCoercesToANumberThis', { tok: tok.rawText, what }),
						span,
					);
				};
				if (LOGICAL_OPERATORS.has(word) && tok.kind === 'keyword') {
					const leftString = i - 1 !== assignIndex && !branchAssigns.has(i - 1) && (i - 2 === assignIndex || branchAssigns.has(i - 2) || standsAlone(toks, i - 2)) ? nonnumericString(left) : undefined;
					const rightString = standsAlone(toks, i + 2) ? nonnumericString(right) : undefined;
					if (leftString) {
						report(at(rawLeft!), leftString);
					} else if (rightString) {
						report(at(right!), rightString);
					}
					continue;
				}
				const isBinary = tok.kind === 'operator'
					? ['+', '-', '*', '/', '\\', '^', '=', '<', '>', '<=', '>=', '<>'].includes(tok.rawText)
					: word === 'mod';
				// A keyword ends an operand unless the statement's words start
				// one there: `If Not s` (issue #268).
				const leftEndsOperand = rawLeft !== undefined && (rawLeft.kind === 'identifier'
					|| (rawLeft.kind === 'keyword' && !OPERAND_STARTING_KEYWORDS.has(tokenText(rawLeft)))
					|| rawLeft.kind === 'integerLiteral' || rawLeft.kind === 'floatLiteral' || rawLeft.kind === 'stringLiteral'
					|| rawLeft.kind === 'dateLiteral' || rawLeft.rawText === ')');
				// An element operand: `v(1)` or `Split("1 b")(1)` (issue #260).
				const rightElement = tokenName(right) !== undefined && toks[i + 2]?.rawText === '('
					? elementOperandStartingAt(toks, i + 1, shapesHere(), optionBase)
					: undefined;
				const rightOperand = (): { span: Span; what: string } | undefined => {
					const what = nonnumericString(right) ?? elementString(spanStart, toks, rightElement);
					return what ? { span: rightElement ? elementSpan(spanStart, toks, rightElement) : at(right!), what } : undefined;
				};
				if (word === 'not' && !leftEndsOperand) {
					// Not binds below the comparisons: `Not s = "y"` is
					// Not (s = "y"), a Boolean (issue #361).
					if (notOperandCompares(toks, i + 1)) {
						continue;
					}
					// `Not (v)` coerces v as well.
					const inner = right?.rawText === '(' && toks[i + 3]?.rawText === ')' ? toks[i + 2] : undefined;
					const innerWhat = inner ? nonnumericString(inner) : undefined;
					const operand = innerWhat ? { span: at(inner!), what: innerWhat } : rightOperand();
					if (operand) {
						report(operand.span, operand.what);
					}
					continue;
				}
				if (!isBinary) {
					continue;
				}
				if (!leftEndsOperand) {
					// Unary `-"abc"` (a leading `+` too).
					if ((tok.rawText === '-' || tok.rawText === '+')) {
						const operand = rightOperand();
						if (operand) {
							report(operand.span, operand.what);
						}
					}
					continue;
				}
				const leftElement = rawLeft.rawText === ')' ? elementOperandEndingAt(toks, i - 1, shapesHere(), optionBase) : undefined;
				const alwaysCoerces = ['-', '*', '/', '\\', '^'].includes(tok.rawText) || word === 'mod';
				const leftWhat = nonnumericString(left) ?? elementString(spanStart, toks, leftElement);
				const leftString = leftWhat ? { span: leftElement ? elementSpan(spanStart, toks, leftElement) : at(rawLeft), what: leftWhat } : undefined;
				const rightString = rightOperand();
				if (alwaysCoerces) {
					if (leftString) {
						report(leftString.span, leftString.what);
					} else if (rightString) {
						report(rightString.span, rightString.what);
					}
					continue;
				}
				if (tok.rawText !== '+') {
					// `&` and arithmetic operators bind tighter than comparisons
					// (`"a" & n = "a1"` parses as `("a" & n) = "a1"`), so do not
					// treat an adjacent token as the entire operand when attached
					// to a tighter-binding operator.
					const leftAttached = toks[i - 2]?.rawText === '&';
					const rightAttached = toks[i + 2]?.rawText === '&';
					if (leftAttached || rightAttached) {
						continue;
					}
					// A comparison: typed operands only (issue #268).
					if (leftString && !leftElement && typedString(left) && typedNumber(right) && !rightElement) {
						report(leftString.span, leftString.what);
					} else if (rightString && !rightElement && typedString(right) && typedNumber(left) && !leftElement) {
						report(rightString.span, rightString.what);
					} else {
						const fromLeft = unreadableAs(left, right);
						const unreadable = fromLeft ?? unreadableAs(right, left);
						if (unreadable) {
							push('stringArithmeticCoercion', t('vba.diag.expressions.operatorComparesWithWhichCannotRead', { tok: tok.rawText, what: unreadable.what, as: unreadable.as }), fromLeft ? at(right!) : at(rawLeft));
						}
					}
					continue;
				}
				// `+`: a string against a NUMBER, True and False included:
				// `s + True` with s = "True" raises 13, and `"1" + True` is 0
				// (issue #331, measured in Excel 16.0).
				const truth = (operand: VbaToken | undefined): boolean => tokenText(operand) === 'true' || tokenText(operand) === 'false';
				if (leftString && (numeric(right) || truth(right) || typeof rightElement?.value === 'number')) {
					report(leftString.span, leftString.what);
				} else if (rightString && (numeric(left) || truth(left) || typeof leftElement?.value === 'number')) {
					report(rightString.span, rightString.what);
				} else {
					// `s + d`, `s + b`: a String a Date or Boolean cannot read
					// (issue #331, measured in Excel 16.0).
					const fromLeft = unreadableAs(left, right);
					const unreadable = fromLeft ?? unreadableAs(right, left);
					if (unreadable) {
						push('stringArithmeticCoercion', t('vba.diag.expressions.operatorAddsToWhichCannotRead', { what: unreadable.what, as: unreadable.as }), fromLeft ? at(right!) : at(rawLeft));
					}
				}
			}
		}
		visitBlocks(member.body);
		return (stmt) => {
			if (unreachable.has(stmt)) {
				return;
			}
			known = valuesAt(stmt);
			current = stmt;
			shapes = undefined;
			const toks = statementTokens(source, stmt.span);
			const first = firstExecutableTokenIndex(toks);
			const head = tokenText(toks[first]);
			if (head === 'const') {
				return;
			}
			// A one-line If and an ElseIf line are statements; so is IIf.
			if (head === 'if' || head === 'elseif') {
				checkCondition(stmt.span.start, toks, first + 1, conditionEnd(toks, first + 1), head === 'if' ? 'If' : 'ElseIf');
			}
			for (let k = 0; k + 1 < toks.length; k++) {
				if (toks[k].rawText.length === 3 && toks[k + 1].rawText === '(' && tokenText(toks[k]) === 'iif' && isBareOrVbaQualifiedIntrinsicCall(toks, k)) {
					const close = matchParenFrom(toks, k + 1);
					const comma = toks.findIndex((tok, j) => j > k + 1 && tok.rawText === ',');
					if (close > 0 && comma > 0 && comma < close) {
						checkCondition(stmt.span.start, toks, k + 2, comma, 'IIf');
					}
				}
			}
			// A string literal in arithmetic into a numeric variable is the
			// assignment rule's: it already names the target, and one report per
			// line is enough. A local holding the string is this rule's, since
			// the assignment rule reads only literals: `x = s + 1` into a Long
			// with s holding "abc" (issue #180).
			const bare = bareAssignmentTarget(source, stmt.span);
			if (bare) {
				const targetType = env.get(bare.name.toLowerCase());
				if (targetType && nonnumericStringArithmeticOperand(targetType, bare.valueTokens, 0)) {
					return;
				}
			}
			// The assignment's own `=` stores; it compares nothing. So does the
			// `=` of an assignment in a one-line If's branch: `If L > 0 Then
			// tb = s` (issue #342).
			const branchAssigns = new Set<number>();
			for (const branch of stmt.kind === 'Statement' ? stmt.singleLineIfBranches ?? [] : []) {
				if (bareAssignmentTarget(source, branch)) {
					const at = toks.findIndex((tok) => tok.rawText === '=' && stmt.span.start + tok.start >= branch.start);
					if (at >= 0) {
						branchAssigns.add(at);
					}
				}
			}
			// `LSet s = 2` and `RSet s = n` store too: the `=` compares nothing
			// (measured in Excel 16.0).
			const copies = tokenText(toks[0]) === 'lset' || tokenText(toks[0]) === 'rset';
			scanOperators(stmt.span.start, toks, bare || copies ? toks.findIndex((tok) => tok.rawText === '=') : -1, branchAssigns);
		};
	};
}

/** The operators that convert both operands to numbers and bind loosest. */
const LOGICAL_OPERATORS: ReadonlySet<string> = new Set(['and', 'or', 'xor', 'eqv', 'imp']);

const EMPTY_SHAPES: ReadonlyMap<string, FixedArrayBound> = new Map();


/**
 * Whether the operand of a Not starting at `from` holds a comparison: Not
 * takes everything up to the next And, Or, Xor, Eqv or Imp, a closing
 * parenthesis, a comma or Then, and a comparison inside makes it a Boolean
 * (issue #361, measured in Excel 16.0).
 */
function notOperandCompares(toks: readonly VbaToken[], from: number): boolean {
	let depth = 0;
	for (let k = from; k < toks.length; k++) {
		const tok = toks[k];
		const word = tokenText(tok);
		if (tok.rawText === '(') {
			depth++;
		} else if (tok.rawText === ')') {
			if (depth === 0) {
				return false;
			}
			depth--;
		} else if (depth === 0) {
			if (LOGICAL_OPERATORS.has(word) || word === 'then' || tok.rawText === ',' || tok.rawText === ':') {
				return false;
			}
			if ((tok.kind === 'operator' && COMPARISON_OPERATORS.has(tok.rawText)) || word === 'like' || word === 'is') {
				return true;
			}
		}
	}
	return false;
}

/** Keywords after which an operand starts, so a `Not` or a sign there is unary. */
const OPERAND_STARTING_KEYWORDS: ReadonlySet<string> = new Set([
	'if', 'elseif', 'then', 'else', 'while', 'until', 'case', 'to', 'step', 'and', 'or', 'xor', 'eqv', 'imp',
	'not', 'mod', 'like', 'is', 'call', 'set', 'let', 'return',
]);
