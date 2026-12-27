// Rule family: typed VBA arithmetic and conversion expression folder for overflow analysis.

import { MAX_EXPRESSION_DEPTH } from '../../parser/expressionLimits';
import { DATE_EPOCH_MS, DAY_MS } from '../../constants/dateLiteral';
import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { Span } from '../../parser/nodes';
import { bankersRound } from './shared';
import { stringLiteralValue } from '../typeInference';
import { matchParenFrom, tokenName, tokenText } from '../walker';
import { t } from '../../i18n';
import {
	ARITHMETIC_BESIDE,
	CONVERSION_NAMES,
	CONVERSIONS,
	DECIMAL_LIMIT,
	type Folded,
	LOGICAL_PRECEDENCE,
	LONGLONG_LIMIT,
	NOT_LOGICAL,
	NULL_OPERAND,
	type NameLookup,
	type NumericType,
	RANGES,
	RESULT_FUNCTIONS,
	type Typed,
	VARIANT_WIDENING,
	WITH_SHEET,
	arithmeticResultType,
	combineLongLong,
	currencyScaled,
	decimalFits,
	describe,
	exactOf,
	inRange,
	isOverflow,
	literalTyped,
	literalValue,
	notOf,
	numberInString,
	scaledOf,
	sheetSizeOf,
	showNumber,
	spelledWhole,
	storedValue,
	valOfString,
} from './overflowNumerics';

/**
 * Folds an arithmetic expression over literals, Consts and known locals with
 * VBA's result typing, stopping at the first operation whose result its type
 * cannot hold.
 */
export class TypedFolder {
	private index = 0;

	constructor(
		private readonly toks: readonly VbaToken[],
		private readonly base: number,
		private readonly names: NameLookup,
		/** Told of a division by zero, which a Const cannot hold: "Division by zero" while compiling. */
		private readonly divisionByZero?: (span: Span) => void,
		private readonly nesting = 0,
	) {}

	fold(): Folded {
		// Parsing already treats deeper expressions as recovery input. Keep an
		// untypable expression from aborting the rest of the overflow rule.
		if (this.nesting >= MAX_EXPRESSION_DEPTH) { return undefined; }
		if (this.toks.length === 0) {
			return undefined;
		}
		const logical = this.logical();
		if (logical !== NOT_LOGICAL) {
			return logical;
		}
		// `Not` binds below every arithmetic operator: `Not 255 + 256` is
		// Not 511 (issue #235, measured in Excel 16.0).
		if (this.toks[0].kind === 'keyword' && tokenText(this.toks[0]) === 'not') {
			const operand = new TypedFolder(this.toks.slice(1), this.base, this.names, this.divisionByZero, this.nesting + 1).fold();
			return operand === undefined || isOverflow(operand) ? operand : notOf(operand, this.span(0, this.toks.length - 1));
		}
		const result = this.additive();
		if (isOverflow(result)) {
			return result;
		}
		return this.index === this.toks.length ? result : undefined;
	}

	/**
	 * `a And b`, Or, Xor, Eqv and Imp follow VBA precedence and left
	 * associativity. Each operand is converted to a Long first, so one
	 * outside the Long range overflows: `1E10 And 1` is "Overflow" in a Const
	 * (issue #367, measured in Excel 16.0) and error 6 at run time (#323).
	 */
	private logical(): Folded | typeof NOT_LOGICAL {
		let depth = 0;
		let operators: { at: number; rank: number; word: string }[] | undefined;
		for (let i = 0; i < this.toks.length; i++) {
			const tok = this.toks[i];
			depth += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
			if (depth !== 0 || i === 0 || tok.kind !== 'keyword') { continue; }
			const word = tokenText(tok);
			const rank = LOGICAL_PRECEDENCE.get(word);
			if (rank !== undefined) { (operators ??= []).push({ at: i, rank, word }); }
		}
		if (!operators) { return NOT_LOGICAL; }
		// Consume disjoint operands from left to right. Reducing higher or equal
		// precedence before the next operator preserves the recursive evaluator's
		// left associativity and its first unknown/overflow result.
		const values: { value: Typed; from: number; to: number }[] = [];
		const pending: typeof operators = [];
		let from = 0;
		for (let i = 0; i <= operators.length; i++) {
			const incoming = operators[i];
			const to = incoming?.at ?? this.toks.length;
			const operand = this.toks.slice(from, to);
			// A Null operand makes the result Null, but the other is still
			// converted to a Long: `Null And 1E10` overflows (issue #685).
			const isNull = operand.length === 1 && tokenText(operand[0]) === 'null';
			const folded = isNull ? NULL_OPERAND : this.stringOperand(operand) ?? new TypedFolder(operand, this.base, this.names, this.divisionByZero, this.nesting).fold();
			if (folded === undefined || isOverflow(folded)) { return folded; }
			values.push({ value: folded, from, to: to - 1 });
			while (pending.length > 0 && (!incoming || pending[pending.length - 1].rank >= incoming.rank)) {
				const op = pending.pop()!;
				const right = values.pop()!;
				const left = values.pop()!;
				const combined = left.value === NULL_OPERAND || right.value === NULL_OPERAND
					? this.nullLogical(left.value, right.value, op.at, left.from, right.to)
					: this.logicalValue(left.value, right.value, op.word, op.at, left.from, right.to);
				if (combined === undefined || isOverflow(combined)) { return combined; }
				values.push({ value: combined, from: left.from, to: right.to });
			}
			if (incoming) { pending.push(incoming); from = incoming.at + 1; }
		}
		return values[0].value;
	}

	/** A logical operator with a Null side: the other side past the Long range overflows; otherwise the result is not followed. */
	private nullLogical(left: Typed, right: Typed, at: number, from: number, to: number): Folded {
		const other = left === NULL_OPERAND ? right : left;
		if (other === NULL_OPERAND || other.type === 'longlong' || inRange(bankersRound(other.value), 'long')) {
			return undefined;
		}
		return { overflow: true, span: this.span(from, to), detail: t('vba.phrase.overflowFolder.outsideLongRangeForOp', { operand: describe(other), operator: this.toks[at].rawText }) };
	}

	private logicalValue(left: Typed, right: Typed, word: string, at: number, from: number, to: number): Folded {
		if (left.type === 'longlong' || right.type === 'longlong') {
			return undefined;
		}
		const span = this.span(from, to);
		const operands = [left, right].map((operand) => bankersRound(operand.value));
		const outside = [left, right].find((_, k) => !inRange(operands[k], 'long'));
		if (outside) {
			return { overflow: true, span, detail: t('vba.phrase.overflowFolder.outsideLongRangeForOp', { operand: describe(outside), operator: this.toks[at].rawText }) };
		}
		const [a, b] = operands;
		const value = word === 'and' ? a & b : word === 'or' ? a | b : word === 'xor' ? a ^ b : word === 'eqv' ? ~(a ^ b) : ~a | b;
		const small = (operand: Typed): boolean => operand.type === 'byte' || operand.type === 'integer';
		const type: NumericType = left.type === 'byte' && right.type === 'byte' ? 'byte' : small(left) && small(right) ? 'integer' : 'long';
		const kept = type === 'byte' ? value & 0xff : value;
		return {
			value: kept,
			type,
			...(left.constant && right.constant ? { constant: true } : {}),
			...(left.boolean && right.boolean ? { boolean: true } : {}),
		};
	}

	/**
	 * A string literal operand of an operator that converts to a number
	 * first, a logical one, `\` or Mod, read as the number it spells:
	 * `"3E9" Or 0` overflows the Long and `"1" \ False` divides by zero in a
	 * Const (issue #458, measured in Excel 16.0). Undefined for anything
	 * else, and for a string that spells no number.
	 */
	private stringOperand(toks: readonly VbaToken[]): Folded {
		const tok = toks[0];
		if (toks.length !== 1 || tok.kind !== 'stringLiteral') {
			return undefined;
		}
		const read = numberInString(stringLiteralValue(tok.rawText));
		const span = { start: this.base + tok.start, end: this.base + tok.end };
		return read === 'overflow'
			? { overflow: true, span, detail: t('vba.phrase.overflowBody.spellsPastDoubleRange', { literal: tok.rawText }) }
			: read === undefined ? undefined : { ...read, constant: true };
	}

	private span(from: number, to: number): Span {
		return { start: this.base + this.toks[from].start, end: this.base + this.toks[to].end };
	}

	private additive(): Folded {
		const start = this.index;
		let left = this.multiplicative();
		while (left !== undefined && !isOverflow(left)) {
			const op = this.toks[this.index];
			if (!op || op.kind !== 'operator' || (op.rawText !== '+' && op.rawText !== '-')) {
				break;
			}
			this.index++;
			const right = this.multiplicative();
			if (right === undefined || isOverflow(right)) {
				return right;
			}
			left = this.combine(left, right, op.rawText, start, this.index - 1);
		}
		return left;
	}

	// MS-VBAL 5.6.9 arithmetic precedence, highest first: ^, unary minus,
	// * and /, \, Mod, + and -. Folding *, /, \, Mod and ^ at one level read
	// `32000 \ 2 * 4` as 16000 * 4 and reported an overflow on code that
	// runs, and missed `1 Mod 200 * 200`, which does overflow (issue #145).
	private leftAssociative(operators: readonly string[], left: () => Folded, right: () => Folded = left): Folded {
		const start = this.index;
		let value = left();
		while (value !== undefined && !isOverflow(value)) {
			const op = this.toks[this.index];
			if (!op) {
				break;
			}
			const word = op.kind === 'operator' ? op.rawText : tokenText(op);
			if (!operators.includes(word)) {
				break;
			}
			this.index++;
			const operand = right();
			if (operand === undefined || isOverflow(operand)) {
				return operand;
			}
			value = this.combine(value, operand, word, start, this.index - 1);
		}
		return value;
	}

	private multiplicative(): Folded {
		return this.leftAssociative(['mod'], () => this.integerDivision());
	}

	private integerDivision(): Folded {
		return this.leftAssociative(['\\'], () => this.product());
	}

	private product(): Folded {
		return this.leftAssociative(['*', '/'], () => this.unary());
	}

	/** `a ^ b` binds above unary minus (`-2 ^ 2` is -4); the exponent may carry its own sign. */
	private power(): Folded {
		return this.leftAssociative(['^'], () => this.primary(), () => this.signedPrimary());
	}

	private signedPrimary(depth = 0): Folded {
		const tok = this.toks[this.index];
		if (tok?.kind === 'operator' && (tok.rawText === '-' || tok.rawText === '+')) {
			if (depth + this.nesting >= MAX_EXPRESSION_DEPTH) { return undefined; }
			const start = this.index;
			this.index++;
			const operand = this.signedPrimary(depth + 1);
			return this.applyUnary(tok.rawText, start, operand);
		}
		return this.primary();
	}

	private unary(depth = 0): Folded {
		const tok = this.toks[this.index];
		if (tok?.kind === 'operator' && (tok.rawText === '-' || tok.rawText === '+')) {
			if (depth + this.nesting >= MAX_EXPRESSION_DEPTH) { return undefined; }
			const start = this.index;
			this.index++;
			const operand = this.unary(depth + 1);
			return this.applyUnary(tok.rawText, start, operand);
		}
		return this.power();
	}

	private applyUnary(op: string, start: number, operand: Folded): Folded {
		if (operand === undefined || isOverflow(operand)) {
			return operand;
		}
		if (op === '+') {
			return operand;
		}
		// `-&H80000000` and `-(-2147483647 - 1)` are folded while compiling
		// and give the Long minimum back; `l = -l` overflows (issue #235).
		if (operand.constant && operand.type === 'long' && operand.value === RANGES.long.min) {
			return operand;
		}
		const value = -operand.value;
		const exact = operand.exact !== undefined ? -operand.exact : undefined;
		// Negating a Byte gives an Integer: `-b` with b = 200 is -200
		// (issue #362, measured in Excel 16.0).
		const type: NumericType = operand.type === 'byte' ? 'integer' : operand.type;
		if (!inRange(value, type, exact)) {
			return { overflow: true, span: this.span(start, this.index - 1), detail: t('vba.phrase.overflowFolder.negatingDoesNotFit', { value: exact !== undefined ? String(operand.exact) : showNumber(operand.value), negated: exact !== undefined ? String(exact) : showNumber(-operand.value), type: RANGES[type].label }) };
		}
		return { value, type, ...(exact !== undefined ? { exact } : {}), ...(operand.constant ? { constant: true } : {}) };
	}

	private primary(): Folded {
		const tok = this.toks[this.index];
		if (!tok) {
			return undefined;
		}
		if (tok.rawText === '(') {
			const close = matchParenFrom(this.toks, this.index);
			if (close < 0) {
				return undefined;
			}
			const inner = new TypedFolder(this.toks.slice(this.index + 1, close), this.base, this.names, this.divisionByZero, this.nesting + 1);
			const value = inner.fold();
			this.index = close + 1;
			return value;
		}
		const literal = literalTyped(tok);
		if (literal) {
			this.index++;
			return literal;
		}
		const date = this.currentDate() ?? this.dateSerial();
		if (date) {
			return date;
		}
		// `"1" \ False`: the string is an operand of `\` or Mod itself, not
		// of a `*`, `/` or `^` that binds tighter.
		const word = (at: number): string => (this.toks[at]?.kind === 'operator' ? this.toks[at].rawText : tokenText(this.toks[at]));
		const before = word(this.index - 1);
		const after = word(this.index + 1);
		if (tok.kind === 'stringLiteral' && (before === '\\' || before === 'mod' || after === '\\' || after === 'mod')
			&& !['*', '/', '^'].includes(after) && !['*', '/', '^', '-', '+'].includes(before)) {
			this.index++;
			return this.stringOperand([tok]);
		}
		// `^` takes both operands as Doubles, a string literal too:
		// `"12" ^ 32767` overflows (issue #331, measured in Excel 16.0).
		if (tok.kind === 'stringLiteral' && (before === '^' || after === '^')) {
			const read = numberInString(stringLiteralValue(tok.rawText));
			if (read === 'overflow') {
				return { overflow: true, span: this.span(this.index, this.index), detail: t('vba.phrase.overflowBody.spellsPastDoubleRange', { literal: tok.rawText }) };
			}
			if (read !== undefined) {
				this.index++;
				return { value: read.value, type: 'double' };
			}
		}
		// In a Const, a string beside a number in `+`, `-`, `*` or `/` is the
		// number it spells, a Double: `1 - "1E3"` is -999, and
		// `&H7FFFFFFF * "2"` is 4294967294 (issue #556). Beside a Currency it
		// is a Currency: `922337203685477.5807@ + "2"` overflows (issue #494,
		// measured in Excel 16.0). Two strings under `+` join instead.
		const beside = ARITHMETIC_BESIDE.has(before) ? this.toks[this.index - 2] : ARITHMETIC_BESIDE.has(after) ? this.toks[this.index + 2] : undefined;
		const besideType = beside && beside.kind !== 'stringLiteral' ? literalValue(beside)?.type : undefined;
		if (tok.kind === 'stringLiteral' && this.divisionByZero && besideType) {
			const read = numberInString(stringLiteralValue(tok.rawText));
			if (read === 'overflow' || read === undefined) {
				return read === undefined ? undefined : { overflow: true, span: this.span(this.index, this.index), detail: t('vba.phrase.overflowBody.spellsPastDoubleRange', { literal: tok.rawText }) };
			}
			this.index++;
			const type: NumericType = besideType === 'currency' ? 'currency' : 'double';
			if (!inRange(read.value, type)) {
				return { overflow: true, span: this.span(this.index - 1, this.index - 1), detail: t('vba.phrase.overflowBody.outsideTypeRange', { literal: tok.rawText, type: RANGES[type].label }) };
			}
			const scaled = type === 'currency' ? currencyScaled(String(Math.abs(read.value))) : undefined;
			return { value: read.value, type, constant: true, ...(scaled !== undefined ? { scaled: read.value < 0 ? -scaled : scaled } : {}) };
		}
		// A With member at an operand's start: `.Rows.Count` (issue #411).
		const leading = this.index === 0 || ['(', ',', '='].includes(this.toks[this.index - 1].rawText) || this.toks[this.index - 1].kind === 'operator' || this.toks[this.index - 1].kind === 'keyword';
		if (tok.rawText === '.' && leading && (this.names(WITH_SHEET) !== undefined || this.names.withSubject?.() !== undefined)) {
			return this.sheetSize(true);
		}
		const name = tokenName(tok);
		if (!name) {
			return undefined;
		}
		const size = this.sheetSize();
		if (size) {
			return size;
		}
		// A String local known to hold a number, beside -, *, /, \, ^ or Mod,
		// is that number as a Double: `s ^ 32767` with s = "12" overflows
		// (issue #331, measured in Excel 16.0). Beside + two Strings join.
		const numericBeside = (word: string): boolean => ['-', '*', '/', '\\', '^', 'mod'].includes(word);
		const lone = this.toks[this.index + 1]?.rawText !== '(' && this.toks[this.index + 1]?.rawText !== '.' && this.toks[this.index - 1]?.rawText !== '.';
		// A `-` at the start is a sign, not an operator.
		if (lone && (numericBeside(after) || (numericBeside(before) && (before !== '-' || this.index >= 2)))) {
			const spelled = this.names(`"${name.toLowerCase()}`);
			if (spelled) {
				this.index++;
				return { value: spelled.value, type: 'double' };
			}
		}
		// `VBA.CInt(...)` and `CInt(...)`.
		let calleeIndex = this.index;
		if (name.toLowerCase() === 'vba' && this.toks[this.index + 1]?.rawText === '.' && tokenName(this.toks[this.index + 2])) {
			calleeIndex = this.index + 2;
		}
		const callee = tokenName(this.toks[calleeIndex])!.toLowerCase();
		if (this.toks[calleeIndex + 1]?.rawText === '(' && (CONVERSIONS.has(callee) || callee === 'val')) {
			const close = matchParenFrom(this.toks, calleeIndex + 1);
			if (close < 0) {
				return undefined;
			}
			const start = this.index;
			const argument = this.toks.slice(calleeIndex + 2, close);
			this.index = close + 1;
			// A string literal is read as the number it spells (issue #184):
			// `CInt("&H10000")` is CInt(65536), `Val("1e400")` is past a Double.
			if (argument.length === 1 && argument[0].kind === 'stringLiteral') {
				const text = stringLiteralValue(argument[0].rawText);
				const read = callee === 'val' ? valOfString(text) : numberInString(text);
				if (read === 'overflow') {
					return { overflow: true, span: this.span(start, close), detail: t('vba.phrase.overflowBody.spellsPastDoubleRange', { literal: argument[0].rawText }) };
				}
				if (read === undefined || callee === 'val') {
					return read;
				}
				return this.convert(callee, read, this.span(start, close), argument[0].rawText);
			}
			// `CInt(s)` with s a String local known to hold "40000" (issue
			// #407): the lookup answers a `"` key with the number it spells.
			const held = argument.length === 1 && tokenName(argument[0]) ? this.names(`"${tokenName(argument[0])!.toLowerCase()}`) : undefined;
			if (held && callee !== 'val') {
				return this.convert(callee, held, this.span(start, close), argument[0].rawText);
			}
			if (callee === 'val') {
				return undefined;
			}
			const inner = new TypedFolder(argument, this.base, this.names, undefined, this.nesting + 1).fold();
			if (inner === undefined || isOverflow(inner)) {
				return inner;
			}
			return this.convert(callee, inner, this.span(start, close));
		}
		// `Round(c)` of a Currency comes back a Currency, rounded half to even:
		// Round(922337203685477.5807@) is past the Currency range and raises 6
		// (issue #332, measured in Excel 16.0).
		if (callee === 'round' && this.toks[calleeIndex + 1]?.rawText === '(') {
			const close = matchParenFrom(this.toks, calleeIndex + 1);
			const args = close < 0 ? [] : splitTopLevelTokenGroups(this.toks, calleeIndex + 2, ',', close);
			const inner = args.length === 1 ? new TypedFolder(args[0], this.base, this.names, undefined, this.nesting + 1).fold() : undefined;
			if (inner && !isOverflow(inner) && inner.type === 'currency') {
				const rounded = bankersRound(inner.value);
				if (rounded < RANGES.currency.min || rounded > RANGES.currency.max) {
					return { overflow: true, span: this.span(calleeIndex, close), detail: t('vba.phrase.overflowFolder.roundPastCurrencyRange', { value: showNumber(inner.value), rounded: showNumber(rounded) }) };
				}
			}
		}
		if (this.toks[calleeIndex + 1]?.rawText === '(' && RESULT_FUNCTIONS.has(callee)) {
			const close = matchParenFrom(this.toks, calleeIndex + 1);
			const result = close < 0 ? undefined : this.functionResult(callee, splitTopLevelTokenGroups(this.toks, calleeIndex + 2, ',', close));
			if (result !== undefined) {
				this.index = close + 1;
				return result;
			}
			return undefined;
		}
		if (this.toks[this.index + 1]?.rawText === '.') {
			// `Rows.Count`: a two-part member the lookup may know as a constant.
			const member = tokenName(this.toks[this.index + 2]);
			const after = this.toks[this.index + 3]?.rawText;
			if (member && after !== '.' && after !== '(') {
				const known = this.names(`${name.toLowerCase()}.${member.toLowerCase()}`);
				if (known) {
					this.index += 3;
					return known;
				}
			}
			return undefined;
		}
		if (this.toks[this.index + 1]?.rawText === '(') {
			// `F()`, a Function of the module whose result is known (issue #448).
			const result = this.toks[this.index + 2]?.rawText === ')' && this.toks[this.index - 1]?.rawText !== '.' ? this.names(`${name.toLowerCase()}()`) : undefined;
			if (result) {
				this.index += 3;
			}
			return result; // undefined for a call the folder does not know
		}
		const known = this.names(name.toLowerCase());
		if (!known) {
			return undefined;
		}
		this.index++;
		return known;
	}

	/**
	 * A size Excel fixes, read from a member chain at the current token (issue
	 * #411, measured in Excel 16.0): a worksheet's `Rows.Count` (1048576) or
	 * `Columns.Count` (16384) through ActiveSheet, Application, Worksheets(n)
	 * or a Worksheet local; `Cells(r, c).Row` and `.Column`; and the Row,
	 * Column, Count, Rows.Count and Columns.Count of `Range("A1:B2")`, a
	 * literal address. A Long each. Undefined, and nothing consumed, for any
	 * other chain.
	 */
	private sheetSize(withSubject = false): Folded {
		// `.Rows.Count` inside `With ActiveSheet` reads the With's sheet (issue
		// #411), and inside `With ActiveSheet.Range("A1:A40000")` its range
		// (issue #685).
		const subject = withSubject && this.names(WITH_SHEET) === undefined ? this.names.withSubject?.() : undefined;
		const segments: Array<{ name: string; args?: VbaToken[][] }> = !withSubject ? [] : subject ? [...subject] : [{ name: WITH_SHEET }];
		let i = withSubject ? this.index + 1 : this.index;
		for (;;) {
			const name = tokenName(this.toks[i]);
			if (!name) {
				return undefined;
			}
			let end = i;
			let args: VbaToken[][] | undefined;
			if (this.toks[i + 1]?.rawText === '(') {
				const close = matchParenFrom(this.toks, i + 1);
				if (close < 0) {
					return undefined;
				}
				args = splitTopLevelTokenGroups(this.toks, i + 2, ',', close);
				end = close;
			}
			segments.push({ name: name.toLowerCase(), ...(args ? { args } : {}) });
			if (this.toks[end + 1]?.rawText !== '.') {
				i = end + 1;
				break;
			}
			i = end + 2;
		}
		if (segments.length < 2 || this.toks[i]?.rawText === '(') {
			return undefined;
		}
		const value = sheetSizeOf(segments, (expr) => {
			const folded = new TypedFolder(expr, this.base, this.names, this.divisionByZero, this.nesting + 1).fold();
			return folded && !isOverflow(folded) ? folded.value : undefined;
		}, this.names);
		if (value === undefined) {
			return undefined;
		}
		const start = this.index;
		this.index = i;
		// Range.Count is a Long, and a sheet has 17,179,869,184 cells:
		// `Cells.Count` raises 6 (issue #278, measured in Excel 16.0).
		if (value > 2147483647) {
			return { overflow: true, span: this.span(start, i - 1), detail: t('vba.phrase.overflowFolder.rangeCountPastLong', { expr: this.toks.slice(start, i).map((tok) => tok.rawText).join(''), count: value }) };
		}
		return { value, type: 'long' };
	}

	/**
	 * What a VBA function returns for arguments the folder can read (issue
	 * #407, measured in Excel 16.0): Sgn is an Integer, -1, 0 or 1; Choose
	 * and IIf give the argument they pick; Len of `String(n, c)` or of a
	 * literal is a Long; Asc or AscW of a literal, and AscW of `ChrW(n)`, an
	 * Integer. Undefined for anything else.
	 */
	private functionResult(callee: string, args: VbaToken[][]): Folded {
		// Every argument is evaluated, the ones Choose and IIf do not pick
		// too: an overflow in any of them raises (issue #258).
		const values = new Map<readonly VbaToken[], Typed | undefined>();
		for (const arg of args) {
			const folded = arg.length > 0 ? new TypedFolder(arg, this.base, this.names, this.divisionByZero, this.nesting + 1).fold() : undefined;
			if (isOverflow(folded)) {
				return folded;
			}
			values.set(arg, folded);
		}
		const fold = (toks: VbaToken[] | undefined): Typed | undefined => {
			// Original arguments were already checked above, including unknowns.
			if (toks && values.has(toks)) { return values.get(toks); }
			const folded = toks && toks.length > 0 ? new TypedFolder(toks, this.base, this.names, this.divisionByZero, this.nesting + 1).fold() : undefined;
			return folded && !isOverflow(folded) ? folded : undefined;
		};
		const call = (toks: VbaToken[] | undefined, name: string): VbaToken[][] | undefined => {
			const head = toks && toks.length >= 3 ? tokenText(toks[0]) : '';
			const open = toks?.[1]?.rawText === '$' ? 2 : 1;
			return toks && head === name && toks[open]?.rawText === '(' && matchParenFrom(toks, open) === toks.length - 1
				? splitTopLevelTokenGroups(toks, open + 1, ',', toks.length - 1) : undefined;
		};
		switch (callee) {
			case 'sgn': {
				const value = args.length === 1 ? fold(args[0]) : undefined;
				return value ? { value: Math.sign(value.value), type: 'integer' } : undefined;
			}
			case 'choose': {
				const index = fold(args[0]);
				const k = index ? Math.trunc(index.value) : undefined;
				return k !== undefined && k >= 1 && k < args.length ? fold(args[k]) : undefined;
			}
			case 'iif': {
				const word = args.length === 3 && args[0].length === 1 ? tokenText(args[0][0]) : '';
				return word === 'true' ? fold(args[1]) : word === 'false' ? fold(args[2]) : undefined;
			}
			case 'len': {
				const only = args.length === 1 ? args[0] : undefined;
				if (only?.length === 1 && only[0].kind === 'stringLiteral') {
					return { value: stringLiteralValue(only[0].rawText).length, type: 'long' };
				}
				const made = call(only, 'string');
				const count = made?.length === 2 ? fold(made[0]) : undefined;
				return count && Number.isInteger(count.value) && count.value >= 0 ? { value: count.value, type: 'long' } : undefined;
			}
			case 'asc':
			case 'ascw': {
				// `Asc("a")` is 97, an Integer (issue #351, measured in Excel 16.0).
				const only = args.length === 1 ? args[0] : undefined;
				if (only?.length === 1 && only[0].kind === 'stringLiteral') {
					const text = stringLiteralValue(only[0].rawText);
					return text.length > 0 && text.charCodeAt(0) < 128 ? { value: text.charCodeAt(0), type: 'integer' } : undefined;
				}
				if (callee === 'asc') {
					return undefined;
				}
				const made = call(only, 'chrw');
				const code = made?.length === 1 ? fold(made[0]) : undefined;
				if (!code || !Number.isInteger(code.value) || code.value < -32768 || code.value > 65535) {
					return undefined;
				}
				return { value: code.value > 32767 ? code.value - 65536 : code.value, type: 'integer' };
			}
		}
		return undefined;
	}

	/**
	 * `Date` and `Now`, a Date whose serial is today's: past an Integer's
	 * 32767 on any clock set after May 1989, so `i = Now` with i As Integer
	 * overflows (issue #327, measured in Excel 16.0). Not when a name of the
	 * procedure's or a call hides them.
	 */
	private currentDate(): Typed | undefined {
		const word = tokenText(this.toks[this.index]);
		const next = this.toks[this.index + 1]?.rawText;
		if ((word !== 'date' && word !== 'now') || next === '(' || next === '.' || next === '$' || this.toks[this.index - 1]?.rawText === '.' || this.names(word) !== undefined) {
			return undefined;
		}
		this.index++;
		const today = Math.floor((Date.now() - DATE_EPOCH_MS) / DAY_MS);
		return { value: word === 'now' ? today + 0.5 : today, type: 'date' };
	}

	/**
	 * `DateSerial(2020, 1, 1)` with whole-number literal arguments: the Date
	 * it names, with month and day rolling over as VBA rolls them (issue
	 * #327, measured in Excel 16.0).
	 */
	private dateSerial(): Typed | undefined {
		if (tokenText(this.toks[this.index]) !== 'dateserial' || this.toks[this.index + 1]?.rawText !== '(' || this.toks[this.index - 1]?.rawText === '.') {
			return undefined;
		}
		const close = matchParenFrom(this.toks, this.index + 1);
		const args = close < 0 ? [] : splitTopLevelTokenGroups(this.toks, this.index + 2, ',', close);
		const parts = args.map((arg) => (arg.length === 1 && arg[0].kind === 'integerLiteral' ? parseVbaIntegerLiteral(arg[0].rawText) : undefined));
		if (parts.length !== 3 || parts.some((part) => part === undefined) || parts[0]! < 100 || parts[0]! > 9999) {
			return undefined;
		}
		const ms = Date.UTC(parts[0]!, parts[1]! - 1, parts[2]!);
		this.index = close + 1;
		return { value: Math.round((ms - DATE_EPOCH_MS) / DAY_MS), type: 'date' };
	}

	private convert(callee: string, inner: Typed, span: Span, shown = showNumber(inner.value)): Folded {
		const target = CONVERSIONS.get(callee)!;
		if (target === 'abs') {
			// Abs of the smallest Long hands it back unchanged: Abs(CLng(-2147483647
			// - 1)) is -2147483648, where Abs(CInt(-32768)) overflows (issue #218,
			// measured in Excel 16.0).
			if (inner.type === 'long' && inner.value === RANGES.long.min) {
				return inner;
			}
			const value = Math.abs(inner.value);
			return inRange(value, inner.type)
				? { value, type: inner.type }
				: { overflow: true, span, detail: t('vba.phrase.overflowFolder.conversionDoesNotFit', { fn: 'Abs', value: showNumber(inner.value), type: RANGES[inner.type].label }) };
		}
		// Int and Fix of that Date are a Date still past the range, and raise 6;
		// CDate hands it back unchanged (issue #405, measured in Excel 16.0).
		if (inner.pastDate !== undefined && (target === 'int' || target === 'fix')) {
			return { overflow: true, span, detail: t('vba.phrase.overflowFolder.intOrFixPastDate', { fn: target === 'int' ? 'Int' : 'Fix', expr: inner.pastDate }) };
		}
		if (inner.pastDate !== undefined && target === 'date') {
			return inner;
		}
		if (target === 'int' || target === 'fix') {
			const value = target === 'int' ? Math.floor(inner.value) : Math.trunc(inner.value);
			// A LongLong stays one: `Fix(q) Mod 7` works in LongLong (issue #480).
			return { value, type: inner.type === 'byte' || inner.type === 'integer' || inner.type === 'long' || inner.type === 'longlong' ? inner.type : 'double' };
		}
		if (target === 'exp') {
			const value = Math.exp(inner.value);
			return inRange(value, 'double')
				? { value, type: 'double' }
				: { overflow: true, span, detail: t('vba.phrase.overflowFolder.expExceedsDouble', { value: showNumber(inner.value) }) };
		}
		if (target === 'decimal') {
			// A Decimal holds up to 2^96 - 1: CDec("1E28") runs, CDec("1E30") and
			// CDec(1E+30) overflow (issue #218). A whole one is followed exactly,
			// as a Double too wide to tell its neighbours apart (issue #502).
			if (!decimalFits(inner.value, shown)) {
				return { overflow: true, span, detail: t('vba.phrase.overflowFolder.conversionDoesNotFit', { fn: 'CDec', value: shown, type: 'Decimal' }) };
			}
			const decimal = spelledWhole(shown) ?? (Number.isSafeInteger(inner.value) ? BigInt(inner.value) : undefined);
			return decimal === undefined ? undefined : { value: Number(decimal), type: 'double', decimal };
		}
		if (target === 'hex' || target === 'oct') {
			// Hex and Oct take a value that fits a Long, or a LongLong on 64-bit
			// once rounded: Hex(3000000000.5) runs there (issue #332, measured in
			// Excel 16.0); 1E+20 fits neither.
			return inRange(inner.value, 'long') || Math.abs(bankersRound(inner.value)) < 9.2e18
				? undefined
				: { overflow: true, span, detail: t('vba.phrase.overflowFolder.hexOrOctOutsideLong', { fn: callee === 'hex' ? 'Hex' : 'Oct', value: inner.value }) };
		}
		if (target === 'longlong' || target === 'longptr') {
			const value = bankersRound(inner.value);
			const exact = inner.exact ?? spelledWhole(shown) ?? (Number.isSafeInteger(value) ? BigInt(value) : undefined);
			return inRange(value, 'longlong', exact)
				? { value, type: 'longlong', ...(exact !== undefined ? { exact } : {}) }
				: {
					overflow: true,
					span,
					detail: target === 'longptr'
						? t('vba.phrase.overflowFolder.conversionDoesNotFitLongPtr', { fn: CONVERSION_NAMES[callee], value: shown })
						: t('vba.phrase.overflowFolder.conversionDoesNotFit', { fn: CONVERSION_NAMES[callee], value: shown, type: 'LongLong' }),
				};
		}
		const type = target as NumericType;
		const value = type === 'single' || type === 'double' || type === 'currency' || type === 'date' ? inner.value : storedValue(inner, type, false).value;
		// A conversion to the type the constant already has is folded away:
		// `-CLng(&H80000000)` wraps, `-CLng(-2147483648#)` overflows (issue #235).
		const constant = inner.constant && inner.type === type ? { constant: true } : {};
		return inRange(value, type)
			? { value, type, ...constant }
			: { overflow: true, span, detail: t('vba.phrase.overflowFolder.conversionDoesNotFit', { fn: CONVERSION_NAMES[callee], value: shown, type: RANGES[type].label }) };
	}

	private combine(left: Typed, right: Typed, op: string, from: number, to: number): Folded {
		const folded = this.combineValues(left, right, op, from, to);
		// Both halves folded while compiling: so is the result.
		return folded && !isOverflow(folded) && left.constant && right.constant ? { ...folded, constant: true } : folded;
	}

	private combineValues(left: Typed, right: Typed, op: string, from: number, to: number): Folded {
		const span = this.span(from, to);
		// `\` and Mod convert both operands to a Long before they divide, so a
		// Decimal past the Long range overflows first: `m Mod 0` raises 6, not
		// 11 (issue #502, measured in Excel 16.0).
		if ((op === '\\' || op === 'mod') && left.type !== 'longlong' && !inRange(bankersRound(left.value), 'long')) {
			return { overflow: true, span, detail: t('vba.phrase.overflowFolder.outsideLongRangeForOp', { operand: describe(left), operator: op === 'mod' ? 'Mod' : op }) };
		}
		// `1 / 0`, `1 \ 0.4` and `1 Mod False` divide by zero; outside a Const
		// that is division-by-zero's to report.
		const divisor = op === '/' ? right.value : op === '\\' || op === 'mod' ? bankersRound(right.value) : undefined;
		if (divisor === 0) {
			this.divisionByZero?.(span);
			return undefined;
		}
		// A whole Decimal with a whole number: `+`, `-` and `*` stay exact and
		// overflow past 2^96 - 1 (issue #502, measured in Excel 16.0).
		if ((left.decimal !== undefined || right.decimal !== undefined) && (op === '+' || op === '-' || op === '*')) {
			const a = left.decimal ?? exactOf(left);
			const b = right.decimal ?? exactOf(right);
			if (a === undefined || b === undefined) {
				return undefined;
			}
			const result = op === '+' ? a + b : op === '-' ? a - b : a * b;
			return result < DECIMAL_LIMIT && result > -DECIMAL_LIMIT
				? { value: Number(result), type: 'double', decimal: result }
				: { overflow: true, span, detail: t('vba.phrase.overflowFolder.exprPastTypeRange', { left: describe(left), op, right: describe(right), type: 'Decimal' }) };
		}
		if ((left.type === 'longlong' || right.type === 'longlong') && op !== '/' && op !== '^') {
			return combineLongLong(left, right, op, span);
		}
		// A Currency sum in ten-thousandths, exactly: a double cannot tell
		// 922337203685477.5807 from one past it (issue #494, measured in Excel 16.0).
		if ((op === '+' || op === '-') && arithmeticResultType(left.type, right.type, op) === 'currency') {
			const a = scaledOf(left);
			const b = scaledOf(right);
			if (a !== undefined && b !== undefined) {
				const sum = op === '+' ? a + b : a - b;
				return sum >= -LONGLONG_LIMIT && sum < LONGLONG_LIMIT
					? { value: Number(sum) / 10000, type: 'currency', scaled: sum }
					: { overflow: true, span, detail: t('vba.phrase.overflowFolder.exprPastTypeRange', { left: describe(left), op, right: describe(right), type: 'Currency' }) };
			}
		}
		let type: NumericType;
		let value: number;
		switch (op) {
			case '/':
				if (right.value === 0) {
					return undefined; // division by zero is another rule's
				}
				type = 'double';
				value = left.value / right.value;
				break;
			case '^':
				type = 'double';
				value = Math.pow(left.value, right.value);
				if (Number.isNaN(value) || (left.value === 0 && right.value < 0)) {
					// 0 ^ -1 raises 5, Invalid procedure call: runtime-value-out-of-range reports it.
					return undefined;
				}
				break;
			case '\\':
			case 'mod': {
				const rawType = arithmeticResultType(left.type, right.type, op);
				type = rawType === 'byte' || rawType === 'integer' || rawType === 'long' ? rawType : 'long';
				const a = bankersRound(left.value);
				const b = bankersRound(right.value);
				if (b === 0) {
					return undefined;
				}
				// Both operands are converted to a Long first: `1E10 \ 2` and
				// `7 Mod 922337203685477@` overflow (issue #458, measured in
				// Excel 16.0).
				const outside = [left, right].find((_, k) => !inRange([a, b][k], 'long'));
				if (outside) {
					return { overflow: true, span, detail: t('vba.phrase.overflowFolder.outsideLongRangeForOp', { operand: describe(outside), operator: op === 'mod' ? 'Mod' : op }) };
				}
				value = op === 'mod' ? a % b : Math.trunc(a / b);
				break;
			}
			default:
				type = arithmeticResultType(left.type, right.type, op);
				value = op === '+' ? left.value + right.value : op === '-' ? left.value - right.value : left.value * right.value;
				break;
		}
		// `number + Date` and `number - Date` hold a serial past the Date range
		// without raising; only a later use fails (issue #330, measured in
		// Excel 16.0). `Date + number` raises 6.
		if (!inRange(value, type) && type === 'date' && left.type !== 'date') {
			return { value, type, pastDate: `${describe(left)} ${op} ${describe(right)}` };
		}
		if ((left.variant || right.variant) && (op === '+' || op === '-' || op === '*')) {
			let widened: NumericType | undefined = type;
			while (widened && !inRange(value, widened)) {
				widened = VARIANT_WIDENING.get(widened);
			}
			return widened ? { value, type: widened, variant: true } : undefined;
		}
		if (!inRange(value, type)) {
			const displayOp = op === 'mod' ? 'Mod' : op;
			if (type === 'date') {
				return {
					overflow: true,
					span,
					detail: value > 0
						? t('vba.phrase.overflowFolder.exprAfterMaxDate', { left: describe(left), op: displayOp, right: describe(right) })
						: t('vba.phrase.overflowFolder.exprBeforeMinDate', { left: describe(left), op: displayOp, right: describe(right) }),
				};
			}
			return {
				overflow: true,
				span,
				detail: t('vba.phrase.overflowFolder.exprOutsideTypeRange', { left: describe(left), op: displayOp, right: describe(right), value: showNumber(value), type: RANGES[type].label }),
			};
		}
		return { value, type };
	}
}
