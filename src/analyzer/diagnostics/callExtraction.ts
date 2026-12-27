// Call-statement extraction and arity validation shared by diagnostics rules.
//
// Extracted verbatim from `analyzeModule.ts`: the CallArguments model, the
// bare/qualified call-statement extractors, top-level argument-slot splitting,
// and the arity validator with its quick-fix placeholder data builders. The
// callable signature shapes (CallableTypeSignature et al.) live here because
// extraction and validation define the call contract; the signature *tables*
// are built by the type-inference module.

import type { VbaToken } from '../lexer/tokenKinds';
import { tokenizeCached } from '../lexer/tokenize';
import type { Span } from '../parser/nodes';
import { matchParenFrom } from '../lexer/tokenHelpers';
import { isThenOrElseKeywordAt } from '../parser/parserState';
import { bareCallStatementTarget as callStatementTarget } from '../call/callContext';
import { qualifiedProcedureKey } from '../symbols/symbolModel';
import { t } from '../i18n';
import type { PushFn, VbaDiagnosticData } from './analysisContext';
import {
	firstExecutableTokenIndex,
	statementTokens,
	stripHeaderBrackets,
	tokenName,
	tokenText,
} from './walker';

/** A resolved call statement: callee plus its top-level argument slots. */
export interface CallArguments {
	/** Callee identifier text. */
	name: string;
	/** Optional module qualifier for `ModuleName.MemberName` calls. */
	qualifier?: string;
	/** `VBA.Len(...)`: the qualifier is VBA's own library, and only its function is meant. */
	vbaLibrary?: boolean;
	/** Lowercased signature lookup key; defaults to lowercased `name`. */
	lookupKey?: string;
	/** Absolute span of the callee identifier. */
	nameSpan: Span;
	/** True for the explicit `Call name...` form. */
	explicitCall?: boolean;
	/**
	 * True for `Take (i)` as a statement: the space makes the parentheses part
	 * of the one argument, which is then passed as a copy, so ByRef exactness
	 * does not apply to it (issue #111).
	 */
	argumentsParenthesized?: boolean;
	/**
	 * Top-level, comma-separated argument groups. An empty list means no
	 * arguments were supplied; an empty inner array is an omitted positional
	 * argument (`Foo 1, , 3`).
	 */
	slots: VbaToken[][];
	/** Absolute spans for each argument slot; empty slots use the separator span. */
	slotSpans?: Span[];
	/** Absolute offset of the statement slice the slot tokens are relative to. */
	sliceStart: number;
}

export interface CallableParamType {
	name: string;
	type?: string;
	optional: boolean;
	paramArray: boolean;
	/** True when the parameter is declared as an array (`value() As T`). */
	isArray?: boolean;
	byRef?: boolean;
	/** A Variant parameter the function refuses Null for (error 94). */
	nullRaises?: boolean;
}

export interface CallableTypeSignature {
	name: string;
	params: CallableParamType[];
	returnType?: string;
	/** A Function or Property Get, which gives a value; absent where unknown. */
	valued?: boolean;
	/** VBA's own function, not a project procedure of the same name. */
	runtime?: boolean;
}

/**
 * `Arr(1)` with `Function Arr() As Variant`: a call that takes no argument,
 * then an index into what it returns, when that is a Variant or an object.
 * VBA compiles it and indexes the result, as a statement too, `Arr 1` and
 * `Call Arr(1)` (issue #609, measured in Excel 16.0). A scalar or a typed
 * array result refuses the argument at compile.
 */
function callThenIndex(sig: CallableTypeSignature, call: CallArguments): boolean {
	// VBA's own Now, Time and Command give a Variant, which `v = Now(1)`
	// indexes: it compiles, and raises 13 when it runs. Date is a keyword
	// there, and Timer, Time$, Command$, Erl and DoEvents refuse the
	// argument; so does a project Function Now, and the statement `Now (1)`
	// is refused too (measured in Excel 16.0). Only an expression's call
	// leaves explicitCall unset.
	if (sig.runtime && !call.qualifier && call.explicitCall === undefined && !call.argumentsParenthesized
		&& sig.params.length === 0 && call.slots.length > 0
		&& INDEXED_PARAMETERLESS_BUILT_INS.has(sig.name.toLowerCase())) {
		return true;
	}
	if (sig.valued !== true || sig.params.length > 0 || call.slots.length === 0) {
		return false;
	}
	const type = sig.returnType?.trim().toLowerCase();
	if (type === undefined || type === 'variant') {
		return true;
	}
	return !/\(\s*\)$/.test(type) && !['string', 'boolean', 'date', 'byte', 'integer', 'long', 'longlong', 'longptr', 'single', 'double', 'currency', 'decimal'].includes(type.replace(/^vba\./, ''));
}

export interface InferredArgumentType {
	type: string;
	label: string;
	span: Span;
	stringValue?: string;
	numericValue?: number;
	numericText?: string;
	/**
	 * Set when `numericValue` comes from a resolved named constant (e.g. xlChart)
	 * rather than a literal, so overflow messages can name the constant instead
	 * of calling its display name a "numeric literal".
	 */
	numericConstantName?: string;
	/**
	 * A float literal's value (`3000000000#`, `2.5`). Kept apart from
	 * `numericValue`, whose range checks assume a whole number exactly held.
	 */
	floatValue?: number;
	/**
	 * The local whose known value `numericValue` or `floatValue` is, so the
	 * range checks say whose value it is rather than call it a literal
	 * (issue #332).
	 */
	heldBy?: string;
}

/**
 * The tokens strictly inside the parenthesis pair opening at `openIndex`, or
 * undefined when it never closes (the parentheses rule reports that).
 */
function tokensInsideParens(toks: readonly VbaToken[], openIndex: number): VbaToken[] | undefined {
	let depth = 0;
	const inner: VbaToken[] = [];
	for (let k = openIndex; k < toks.length; k++) {
		const t = toks[k];
		if (t.kind === 'punctuation' && t.rawText === '(') {
			depth++;
			if (depth === 1) {
				continue; // skip the opening paren itself
			}
		} else if (t.kind === 'punctuation' && t.rawText === ')') {
			depth--;
			if (depth === 0) {
				return inner;
			}
		}
		if (depth >= 1) {
			inner.push(t);
		}
	}
	return undefined;
}

/**
 * A statement's tokens up to its first colon or a one-line If's Else, which
 * no argument holds: in `If ok Then Beep: Beep Else Beep` the first Beep ends
 * at the colon, and the second at Else. A member named Else, `d.Else` or
 * `d!Else`, is a name, but `x! Else` is a Single and then Else, as the
 * parser reads it.
 */
function untilColonOrElse(toks: VbaToken[]): VbaToken[] {
	const end = toks.findIndex((tok, i) => tok.kind === 'colon' || isThenOrElseKeywordAt(toks, i, 'else'));
	return end < 0 ? toks : toks.slice(0, end);
}

/**
 * If the statement spanning `span` is a bare call statement, returns the callee
 * and its top-level argument slots; otherwise undefined. Reuses
 * {@link callStatementTarget} for the safe call-detection gating, then peels off
 * the argument region (the parenless tail, or the contents of the `Call`
 * statement's parentheses).
 */
export function extractCall(source: string, span: Span): CallArguments | undefined {
	const hit = callStatementTarget(source, span);
	if (!hit) {
		return undefined;
	}
	const sliceStart = span.start;
	// Reuse the per-pass statement-token cache (slice-relative offsets, byte-
	// identical to a raw tokenize of the slice) so a call statement is not
	// re-lexed once per call-validation rule on every keystroke.
	const toks = statementTokens(source, span);
	const startIndex = firstExecutableTokenIndex(toks);
	const relCalleeStart = hit.span.start - sliceStart;
	const calleeIdx = toks.findIndex((t) => t.start === relCalleeStart);
	if (calleeIdx < 0) {
		return undefined;
	}

	const explicitCall = tokenText(toks[startIndex]) === 'call';
	const suffixTok = toks[calleeIdx + 1];
	const afterCalleeIdx = suffixTok && suffixTok.start === toks[calleeIdx].end && /^[$%&!#@^]$/.test(suffixTok.rawText)
		? calleeIdx + 2
		: calleeIdx + 1;
	const next = toks[afterCalleeIdx];
	let argToks: VbaToken[];
	if (explicitCall) {
		if (next && next.kind === 'punctuation' && next.rawText === '(') {
			const inner = tokensInsideParens(toks, afterCalleeIdx);
			if (!inner) {
				return undefined; // unbalanced - the parentheses rule reports this
			}
			argToks = inner;
		} else {
			argToks = []; // `Call Foo` with no parameter list
		}
	} else {
		argToks = untilColonOrElse(toks.slice(afterCalleeIdx));
	}

	const split = argToks.length === 0 ? emptyArgSplit() : splitArgSlots(argToks, sliceStart);
	return {
		name: hit.name,
		nameSpan: hit.span,
		explicitCall,
		slots: split.slots,
		slotSpans: split.spans,
		sliceStart,
	};
}

/** Whether only blanks and a line number stand between `offset` and the start of its line, past a CR or an LF. */
function atLineStart(source: string, offset: number): boolean {
	let i = offset - 1;
	while (i >= 0 && source[i] !== '\n' && source[i] !== '\r') {
		i--;
	}
	return /^[ \t]*(?:\d+[ \t]+)?$/.test(source.slice(i + 1, offset));
}

/**
 * `Kill "a", "b"`, `Load c, c`: one of the statements the call extractor does
 * not read as calls, read as the call it also is, for its argument count.
 */
export function argumentListStatementCall(
	source: string,
	span: Span,
	names: ReadonlySet<string>,
): CallArguments | undefined {
	const toks = statementTokens(source, span);
	let at = firstExecutableTokenIndex(toks);
	// `Call Load` with no argument list is the statement's call too.
	const explicitCall = tokenText(toks[at]) === 'call';
	if (explicitCall) {
		at++;
	}
	const name = tokenName(toks[at]);
	const next = toks[at + 1]?.rawText;
	if (!name || !names.has(name.toLowerCase()) || next === '=' || next === '.' || next === ':' || (explicitCall && next !== undefined)) {
		return undefined;
	}
	// `Kill("a")` and `Load (o)` are one parenthesized argument, which the
	// expression rules read; `Load (o), o` goes on past it, a list of two.
	if (next === '(') {
		const close = matchParenFrom(toks, at + 1);
		if (close < 0 || close === toks.length - 1) {
			return undefined;
		}
	}
	// `Kill:` at the start of a line is a line label of that name (issue
	// #272), and the colon ends the statement's span, so look past it in the
	// source. After another statement and a colon, `Beep: Load: Beep`, it is
	// the statement.
	const nameStart = span.start + toks[at].start;
	if (/^[ \t]*:/.test(source.slice(span.start + toks[at].end, span.start + toks[at].end + 64)) && atLineStart(source, nameStart)) {
		return undefined;
	}
	const argToks = untilColonOrElse(toks.slice(at + 1));
	const split = argToks.length === 0 ? emptyArgSplit() : splitArgSlots(argToks, span.start);
	return {
		name,
		nameSpan: { start: nameStart, end: span.start + toks[at].end },
		...(explicitCall ? { explicitCall: true } : {}),
		slots: split.slots,
		slotSpans: split.spans,
		sliceStart: span.start,
	};
}

/**
 * Whether `Qualifier.Member` reaches a variable rather than the standard
 * module named Qualifier. A local, a parameter or a variable of the current
 * module takes the name, even in that module itself, so `Other.Foo()` is a
 * member call on the variable and Other's Foo is never checked against it.
 * A Public variable of a third module does not take it. Both measured in
 * Excel, Word, PowerPoint and Access 16.0 (issue #1411).
 */
export function moduleQualifierShadowed(
	qualifier: string,
	sourceNames: { variableShadows: { has(lowerName: string): boolean } } | undefined,
): boolean {
	return sourceNames?.variableShadows.has(qualifier.toLowerCase()) === true;
}

/**
 * Extracts a module-qualified call statement (`ModuleName.Procedure ...`) only
 * when the project signature map proves that `ModuleName.Procedure` is an
 * exported project procedure, and no variable in `sourceNames` takes the
 * module's name. This keeps host/object member calls out of the arity/type
 * validator.
 */
export function extractQualifiedCall(
	source: string,
	span: Span,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: Parameters<typeof moduleQualifierShadowed>[1],
): CallArguments | undefined {
	const sliceStart = span.start;
	// Reuse the per-pass statement-token cache (slice-relative offsets, byte-
	// identical to a raw tokenize of the slice) so a call statement is not
	// re-lexed once per call-validation rule on every keystroke.
	const toks = statementTokens(source, span);
	if (toks.length === 0) {
		return undefined;
	}

	let qualifierIdx = firstExecutableTokenIndex(toks);
	const explicitCall = tokenText(toks[qualifierIdx]) === 'call';
	if (explicitCall) {
		qualifierIdx += 1;
	}
	const qualifier = tokenName(toks[qualifierIdx]);
	const dot = toks[qualifierIdx + 1];
	const callee = toks[qualifierIdx + 2];
	const name = callee ? tokenName(callee) : undefined;
	if (!qualifier || dot?.rawText !== '.' || !name) {
		return undefined;
	}
	const lookupKey = qualifiedProcedureKey(qualifier, name);
	if (!moduleSignatures.has(lookupKey) || moduleQualifierShadowed(qualifier, sourceNames)) {
		return undefined;
	}

	const suffixTok = toks[qualifierIdx + 3];
	const afterCalleeIdx = suffixTok && suffixTok.start === callee.end && /^[$%&!#@^]$/.test(suffixTok.rawText)
		? qualifierIdx + 4
		: qualifierIdx + 3;
	const next = toks[afterCalleeIdx];
	let argToks: VbaToken[];
	if (explicitCall) {
		if (next && next.kind === 'punctuation' && next.rawText === '(') {
			const inner = tokensInsideParens(toks, afterCalleeIdx);
			if (!inner) {
				return undefined;
			}
			argToks = inner;
		} else {
			argToks = [];
		}
	} else {
		if (next?.rawText === '(') {
			const close = matchParenFrom(toks, afterCalleeIdx);
			// `M2.Two (1), 2` is a call statement with a parenthesized first argument,
			// not a single parenthesized call expression.
			if (close < 0 || toks[close + 1]?.rawText !== ',') {
				return undefined; // expressionCalls handles parenthesized forms.
			}
		}
		if (next) {
			const prevEnd = afterCalleeIdx === qualifierIdx + 4 ? suffixTok.end : callee.end;
			const gap = source.slice(span.start + prevEnd, span.start + next.start);
			if (!/\s/.test(gap)) {
				return undefined;
			}
		}
		argToks = untilColonOrElse(toks.slice(afterCalleeIdx));
	}

	let depth = 0;
	for (let k = qualifierIdx + 3; k < toks.length; k++) {
		const raw = toks[k].rawText;
		if (raw === '(' || raw === '[') {
			depth++;
		} else if (raw === ')' || raw === ']') {
			depth--;
		} else if (depth === 0 && raw === '=') {
			return undefined;
		}
	}

	const split = argToks.length === 0 ? emptyArgSplit() : splitArgSlots(argToks, sliceStart);
	return {
		name,
		qualifier,
		lookupKey,
		nameSpan: { start: span.start + callee.start, end: span.start + callee.end },
		explicitCall,
		slots: split.slots,
		slotSpans: split.spans,
		sliceStart,
	};
}

export interface ArgSplit {
	slots: VbaToken[][];
	spans: Span[];
}

/** Splits an argument token run into top-level (depth-0) comma-separated slots. */
export function splitArgSlots(toks: VbaToken[], sliceStart: number): ArgSplit {
	const slots: VbaToken[][] = [[]];
	const spans: Span[] = [];
	let depth = 0;
	let emptyMarker: VbaToken | undefined;
	const finishSlot = (nextSeparator?: VbaToken): void => {
		const slot = slots[slots.length - 1];
		spans.push(argumentSlotSpan(slot, emptyMarker, nextSeparator, sliceStart));
	};
	for (const t of toks) {
		if (t.kind === 'punctuation' && t.rawText === '(') {
			depth++;
		} else if (t.kind === 'punctuation' && t.rawText === ')') {
			depth--;
		}
		if (t.kind === 'punctuation' && t.rawText === ',' && depth === 0) {
			finishSlot(t);
			slots.push([]);
			emptyMarker = t;
		} else {
			slots[slots.length - 1].push(t);
			emptyMarker = undefined;
		}
	}
	finishSlot();
	return { slots, spans };
}

export function emptyArgSplit(): ArgSplit {
	return { slots: [], spans: [] };
}

function argumentSlotSpan(
	slot: VbaToken[],
	emptyMarker: VbaToken | undefined,
	nextSeparator: VbaToken | undefined,
	sliceStart: number,
): Span {
	if (slot.length > 0) {
		return {
			start: sliceStart + slot[0].start,
			end: sliceStart + slot[slot.length - 1].end,
		};
	}
	if (emptyMarker) {
		return { start: sliceStart + emptyMarker.start, end: sliceStart + emptyMarker.end };
	}
	if (nextSeparator) {
		return { start: sliceStart + nextSeparator.start, end: sliceStart + nextSeparator.end };
	}
	return { start: sliceStart, end: sliceStart };
}

/**
 * True if a slot is a named argument (`name := value`).
 *
 * The name may spell a keyword. `:=` has exactly one meaning in VBA, so whatever
 * word precedes it is a parameter name, and the Office libraries are full of
 * parameters named Type, Date, String, Left and Error. Requiring an `identifier`
 * token here read `Type:=xlLinkTypeExcelLinks` as POSITIONAL, so
 * `BreakLink Name:="test", Type:=xlLinkTypeExcelLinks` - correct VBA - reported
 * a positional argument following a named one.
 */
export function isNamedSlot(slot: VbaToken[]): boolean {
	return (
		slot.length >= 2 &&
		(slot[0].kind === 'identifier'
			|| slot[0].kind === 'bracketedIdentifier'
			|| slot[0].kind === 'keyword') &&
		slot[1].kind === 'operator' &&
		slot[1].rawText === ':='
	);
}

export function callableAcceptsZeroArguments(sig: CallableTypeSignature): boolean {
	return sig.params.every((param) => param.optional || param.paramArray);
}

/** Builds a localized wrong-argument-count diagnostic for a procedure's acceptable arity range. */
function wrongArgumentCountMessage(displayName: string, required: number, max: number, actual: number): string {
	if (max === Infinity) {
		return required === 1
			? t('vba.direct.callExtraction.wrongArgCountAtLeastOne', { displayName, actual })
			: t('vba.direct.callExtraction.wrongArgCountAtLeastMany', { displayName, required, actual });
	}
	if (required === max) {
		return required === 1
			? t('vba.direct.callExtraction.wrongArgCountExactOne', { displayName, actual })
			: t('vba.direct.callExtraction.wrongArgCountExactMany', { displayName, required, actual });
	}
	return t('vba.direct.callExtraction.wrongArgCountRange', { displayName, required, max, actual });
}

/**
 * Validates one call's argument list against a procedure's parameters. When the
 * call uses named arguments, each name is checked against the parameter names
 * and the positional count check is skipped (positional/named mixing is too
 * subtle to count safely); otherwise the supplied slot count is checked against
 * the required minimum and the maximum implied by `Optional`/`ParamArray`.
 */
export function validateArity(
	source: string,
	sig: CallableTypeSignature,
	call: CallArguments,
	push: PushFn,
): void {
	if (callThenIndex(sig, call)) {
		return;
	}
	const displayName = callDisplayName(sig, call);
	const params = sig.params;
	const required = params.filter((p) => !p.optional && !p.paramArray).length;
	const hasParamArray = params.some((p) => p.paramArray);
	const max = hasParamArray ? Infinity : params.length;

	const named = call.slots.filter(isNamedSlot);
	if (named.length > 0) {
		// PCEC_008 + omitted-after-named: nothing positional may follow a named
		// argument. VBE rejects at compile (regardless of the signature) both a
		// positional VALUE after a named arg (oracle positional_after_named_argument_compile
		// - `f(a:=1, 2)` fires on the `2`) and an OMITTED/empty slot after a named arg
		// (oracle omit_trailing_after_named_compile `f(a:=1, )` and
		// omit_middle_between_named_compile `f(a:=1, , c:=3)`). Pure slot-order syntax:
		// once a named slot is seen, the first subsequent NON-named slot is the
		// violation. Omissions BEFORE the first named arg stay legal (oracle
		// omit_leading_before_named_compile `f(, b:=2)`, omit_positional_then_omit_then_named_compile
		// `f(1, , c:=3)`), as does the `f(1, b:=2)` positional-then-named ordering.
		let sawNamed = false;
		let slotOrderReported = false;
		for (let i = 0; i < call.slots.length; i++) {
			const slot = call.slots[i];
			if (isNamedSlot(slot)) {
				sawNamed = true;
				continue;
			}
			if (!sawNamed) {
				continue;
			}
			if (slot.length > 0) {
				push(
					'argumentCount',
					t('vba.direct.callExtraction.positionalAfterNamed', { displayName }),
					{
						start: call.sliceStart + slot[0].start,
						end: call.sliceStart + slot[slot.length - 1].end,
					},
				);
			} else {
				push(
					'argumentCount',
					t('vba.direct.callExtraction.omittedAfterNamed', { displayName }),
					call.slotSpans?.[i] ?? call.nameSpan,
				);
			}
			slotOrderReported = true;
			break; // one syntax error per call, matching VBE
		}
		const paramNames = new Set(
			params.map((p) => stripHeaderBrackets(p.name).toLowerCase()),
		);
		// A procedure with a ParamArray takes no named argument at all, its
		// fixed parameters' names included: `PA(p0:=1)` (issue #647,
		// measured in Excel 16.0).
		const paramArray = params.find((p) => p.paramArray);
		const firstName = named.length > 0 ? stripHeaderBrackets(named[0][0].rawText).toLowerCase() : undefined;
		if (paramArray && firstName && paramNames.has(firstName) && firstName !== stripHeaderBrackets(paramArray.name).toLowerCase()) {
			push(
				'argumentCount',
				t('vba.direct.callExtraction.namedArgWithParamArray', { displayName, paramArray: stripHeaderBrackets(paramArray.name) }),
				{
					start: call.sliceStart + named[0][0].start,
					end: call.sliceStart + named[0][0].end,
				},
			);
			return;
		}
		const firstNamed = call.slots.findIndex(isNamedSlot);
		const positionalBound = new Set<string>();
		for (let k = 0; k < firstNamed && k < params.length; k++) {
			if (call.slots[k].length > 0 && !params[k].paramArray) {
				positionalBound.add(stripHeaderBrackets(params[k].name).toLowerCase());
			}
		}
		const seen = new Set<string>();
		for (const slot of named) {
			const raw = stripHeaderBrackets(slot[0].rawText);
			const lower = raw.toLowerCase();
			if (!paramNames.has(lower)) {
				push(
					'argumentCount',
					t('vba.direct.callExtraction.namedArgNotFound', { name: raw, displayName }),
					{
						start: call.sliceStart + slot[0].start,
						end: call.sliceStart + slot[0].end,
					},
				);
				continue;
			}
			// `Many(p:=1)`: a ParamArray takes no name (issue #223, measured).
			if (params.find((p) => stripHeaderBrackets(p.name).toLowerCase() === lower)?.paramArray) {
				push(
					'argumentCount',
					t('vba.direct.callExtraction.namedParamArrayArg', { name: raw, displayName }),
					{
						start: call.sliceStart + slot[0].start,
						end: call.sliceStart + slot[0].end,
					},
				);
				continue;
			}
			if (seen.has(lower) || positionalBound.has(lower)) {
				push(
					'argumentCount',
					t('vba.direct.callExtraction.duplicateNamedArg', { name: raw, displayName }),
					{
						start: call.sliceStart + slot[0].start,
						end: call.sliceStart + slot[0].end,
					},
				);
				continue;
			}
			seen.add(lower);
		}
		if (!slotOrderReported && !hasParamArray && firstNamed > params.length) {
			const extra = call.slots[params.length];
			const extraSpan = extra.length > 0
				? { start: call.sliceStart + extra[0].start, end: call.sliceStart + extra[extra.length - 1].end }
				: call.slotSpans?.[params.length] ?? call.nameSpan;
			push(
				'argumentCount',
				t('vba.direct.callExtraction.tooManyArgsNamedCall', { displayName, max: params.length }),
				extraSpan,
			);
			return;
		}
		// `TTwo a:=1` leaves b out: every parameter that is not Optional needs
		// an argument, by position or by name (issue #410, measured in Excel
		// 16.0). The names were all good, or a report above stands instead.
		if (!slotOrderReported && seen.size === named.length) {
			const missing = params.find((p, k) => !p.optional && !p.paramArray
				&& !(k < firstNamed && call.slots[k].length > 0)
				&& !seen.has(stripHeaderBrackets(p.name).toLowerCase()));
			if (missing) {
				push(
					'argumentCount',
					t('vba.direct.callExtraction.missingRequiredNamedCall', {
						param: stripHeaderBrackets(missing.name),
						displayName,
						error: syntaxWhenShort(source, sig, call) ? t('vba.vbeError.syntaxError') : t('vba.vbeError.argumentNotOptional'),
					}),
					call.nameSpan,
				);
			}
		}
		return; // positional count is not validated alongside named arguments
	}

	const n = call.slots.length;
	// `Opt(1, )`, `Many(1, )`, `Two(1, 2, )`: a list may not end in an empty
	// argument, whatever the parameters (issue #223, measured in Excel 16.0).
	// `TwoSub 1,` and `Call TwoSub(1, )` too. Print is the exception:
	// `Debug.Print n,` ends in a separator of its own syntax.
	if (n > 1 && call.slots[n - 1].length === 0 && sig.name.toLowerCase() !== 'print') {
		const param = params[n - 1];
		push(
			'argumentCount',
			t('vba.direct.callExtraction.trailingEmptyArg', { displayName }),
			call.slotSpans?.[n - 1] ?? call.nameSpan,
			param && !param.optional && !param.paramArray ? omittedArgumentPlaceholderData(source, call, param, n - 1) : undefined,
		);
		return;
	}
	// Per-slot 'Argument not optional' is only reported when the slot count is
	// in range: when it already violates min/max, the count check below emits the
	// single arity diagnostic instead, matching the named-arg path's one-error
	// policy (e.g. `Foo(, 2, 3)` against `Sub Foo(a, b)` yields one diagnostic).
	if (n >= required && n <= max) {
		for (let i = 0; i < Math.min(call.slots.length, params.length); i++) {
			const param = params[i];
			if (call.slots[i].length === 0 && !param.optional && !param.paramArray) {
				const name = stripHeaderBrackets(param.name);
				const placeholder = omittedArgumentPlaceholderData(source, call, param, i);
				push(
					'argumentCount',
					t('vba.direct.callExtraction.omittedRequiredArg', { name, displayName }),
					call.slotSpans?.[i] ?? call.nameSpan,
					placeholder,
				);
			}
		}
	}

	// A parameterless Function of the project named Left, InStr, InStrB or
	// StrComp does not hide VBA's when the call gives VBA's argument count:
	// `Left("abc", 1)` gives "a" (issue #645, measured in Excel 16.0). Every
	// other VBA name, and Left with one or three arguments, is refused.
	if (params.length === 0 && !call.qualifier && BUILT_INS_PAST_PARAMETERLESS.get(sig.name.toLowerCase())?.includes(n)) {
		return;
	}
	if (n < required || n > max) {
		// `Call MsgBox "hello"`: an explicit Call with its arguments outside
		// parentheses is a Syntax error, whatever the count, and
		// call-requires-parens reports it, as a statement of its own and in a
		// one-line If's branch (issue #1726).
		if (call.explicitCall && n === 0 && callArgumentsOutsideParentheses(source, call)) {
			return;
		}
		const missingParam = n < required
			? (params.slice(n).find((p) => !p.optional && !p.paramArray) ?? params.find((p) => !p.optional && !p.paramArray))
			: undefined;
		const placeholder = missingParam
			? trailingMissingArgumentPlaceholderData(source, call, missingParam)
			: undefined;
		// Too few is "Argument not optional", except for the VBA functions
		// the VBE parses as its own syntax, where it is a Syntax error
		// (measured in Excel, Word, PowerPoint and Access 16.0).
		const message = !missingParam
			? wrongArgumentCountMessage(displayName, required, max, n)
			: syntaxWhenShort(source, sig, call)
				? (required === 1
					? t('vba.direct.callExtraction.shortCallSyntaxOne', { displayName, actual: n })
					: t('vba.direct.callExtraction.shortCallSyntaxMany', { displayName, actual: n, required }))
				: (n === 1
					? t('vba.direct.callExtraction.missingRequiredArgGotOne', { param: stripHeaderBrackets(missingParam.name), displayName })
					: t('vba.direct.callExtraction.missingRequiredArgGotMany', { param: stripHeaderBrackets(missingParam.name), displayName, actual: n }));
		push('argumentCount', message, call.nameSpan, placeholder);
	}
}

/**
 * VBA's functions that the VBE parses as its own syntax, so that a call with
 * too few arguments is a Syntax error, not "Argument not optional": `CInt()`,
 * `Len()`, `InStr("a")`. Measured in Excel, Word, PowerPoint and Access 16.0
 * (build 20527), where the other VBA functions measured with a required
 * parameter give "Argument not optional", but for CallByName and MIRR, whose
 * arguments' types are checked first ("Type mismatch"), and FileAttr, whose
 * second argument the VBE does not require.
 */
const SYNTAX_WHEN_SHORT: ReadonlySet<string> = new Set([
	'len', 'lenb', 'instr', 'instrb', 'strcomp', 'string', 'string$',
	'cbool', 'cbyte', 'ccur', 'cdate', 'cdbl', 'cint', 'clng', 'clnglng', 'clngptr', 'csng', 'cstr', 'cvar', 'cverr',
	'abs', 'int', 'fix', 'sgn', 'lbound', 'ubound',
]);

/**
 * Whether a call with too few arguments is a Syntax error in the VBE: a bare
 * call of one of SYNTAX_WHEN_SHORT (`VBA.CLng()` is "Argument not optional"),
 * a Mid statement's target, `Mid(s) = "x"`, and `Debug.Assert` (measured in
 * Excel, Word, PowerPoint and Access 16.0). Read from the module's tokens, so
 * spacing, line numbers, continuations and strings don't mislead.
 */
function syntaxWhenShort(source: string, sig: CallableTypeSignature, call: CallArguments): boolean {
	const lower = sig.name.toLowerCase();
	// A bracketed name, `[Len]()`, is an ordinary identifier, not the VBE's syntax.
	if (source[call.nameSpan.start] === '[') {
		return false;
	}
	if (sig.runtime && !call.qualifier && !call.vbaLibrary && SYNTAX_WHEN_SHORT.has(lower)) {
		return true;
	}
	const isAssert = lower === 'assert';
	const isMid = /^midb?\$?$/.test(lower) && !call.qualifier;
	if (!isAssert && !isMid) {
		return false;
	}
	const toks = tokenizeCached(source);
	const at = tokenIndexAt(toks, call.nameSpan.start);
	if (at < 0) {
		return false;
	}
	if (isAssert) {
		// VBA's Debug object, not a member reached through one: `h.Debug.Assert`.
		return toks[at - 1]?.rawText === '.' && toks[at - 2]?.rawText.toLowerCase() === 'debug'
			&& toks[at - 3]?.rawText !== '.' && toks[at - 3]?.rawText !== '!';
	}
	// A Mid statement: Mid heads its statement, and `(...) =` follows it.
	if (!statementHeadBefore(toks, at)) {
		return false;
	}
	// `Mid$` lexes as Mid and a `$` of its own.
	const open = toks[at + 1]?.rawText === '$' ? at + 2 : at + 1;
	const close = matchingParenthesis(toks, open);
	return close >= 0 && toks[close + 1]?.rawText === '=';
}

/**
 * Where an explicit Call with an argument after its name, outside
 * parentheses, stands: heading a statement of its own, or as a one-line If's
 * branch. Undefined when the Call has no such argument.
 */
function callArgumentsOutsideParentheses(source: string, call: CallArguments): 'statement' | 'branch' | undefined {
	const toks = tokenizeCached(source);
	const at = tokenIndexAt(toks, call.nameSpan.start);
	const next = at < 0 ? undefined : toks[at + 1];
	if (next === undefined || next.kind === 'newline' || next.kind === 'colon' || next.kind === 'comment'
		|| next.rawText === '(' || (next.kind === 'keyword' && next.rawText.toLowerCase() === 'else')) {
		return undefined;
	}
	let callAt = at;
	while (callAt > 0 && toks[callAt].rawText.toLowerCase() !== 'call' && toks[callAt].kind !== 'newline') {
		callAt--;
	}
	if (toks[callAt].rawText.toLowerCase() !== 'call') {
		return undefined;
	}
	const before = toks[callAt - 1];
	return before?.kind === 'keyword' && ['then', 'else'].includes(before.rawText.toLowerCase()) ? 'branch' : 'statement';
}

/** The index of the token that starts at `offset`, or -1. */
function tokenIndexAt(toks: readonly VbaToken[], offset: number): number {
	for (let low = 0, high = toks.length - 1; low <= high;) {
		const mid = (low + high) >> 1;
		if (toks[mid].start < offset) { low = mid + 1; } else if (toks[mid].start > offset) { high = mid - 1; } else { return mid; }
	}
	return -1;
}

/** Whether the token at `at` heads a statement: after a line's start, a line number, a colon, or a one-line If's Then or Else. */
function statementHeadBefore(toks: readonly VbaToken[], at: number): boolean {
	let prev = at - 1;
	if (toks[prev]?.kind === 'integerLiteral' && (prev === 0 || toks[prev - 1].kind === 'newline')) {
		prev--;
	}
	const tok = toks[prev];
	if (tok === undefined || tok.kind === 'newline' || tok.kind === 'colon') {
		return true;
	}
	return tok.kind === 'keyword' && ['then', 'else'].includes(tok.rawText.toLowerCase())
		&& toks[prev - 1]?.rawText !== '.' && toks[prev - 1]?.rawText !== '!';
}

/** The index of the `)` closing the `(` at `open`, or -1. */
function matchingParenthesis(toks: readonly VbaToken[], open: number): number {
	if (toks[open]?.rawText !== '(') {
		return -1;
	}
	for (let i = open, depth = 0; i < toks.length; i++) {
		if (toks[i].kind === 'newline') { return -1; }
		if (toks[i].rawText === '(') { depth++; }
		if (toks[i].rawText === ')' && --depth === 0) { return i; }
	}
	return -1;
}

/** VBA's parameterless functions whose result `Now(1)` indexes (measured in Excel 16.0). */
const INDEXED_PARAMETERLESS_BUILT_INS: ReadonlySet<string> = new Set(['now', 'time', 'command']);

/** VBA functions a parameterless project Function does not hide, by the argument counts that reach them (issue #645). */
const BUILT_INS_PAST_PARAMETERLESS: ReadonlyMap<string, readonly number[]> = new Map([
	['left', [2]],
	['instr', [2, 3]],
	['instrb', [2]],
	['strcomp', [2]],
]);

function callDisplayName(sig: CallableTypeSignature, call: CallArguments): string {
	return call.qualifier ? `${call.qualifier}.${sig.name}` : sig.name;
}

function omittedArgumentPlaceholderData(
	source: string,
	call: CallArguments,
	param: CallableParamType,
	slotIndex: number,
): VbaDiagnosticData | undefined {
	const separator = call.slotSpans?.[slotIndex];
	if (!separator || source.slice(separator.start, separator.end) !== ',') {
		return undefined;
	}
	const parameterName = stripHeaderBrackets(param.name);
	const placeholder = placeholderNameForParameter(parameterName);
	return {
		missingRequiredArgumentPlaceholder: {
			parameterName,
			edit: {
				span: separatorWithFollowingHorizontalSpace(source, separator),
				newText: slotIndex === 0 ? `${placeholder}, ` : `, ${placeholder}`,
			},
		},
	};
}

function trailingMissingArgumentPlaceholderData(
	source: string,
	call: CallArguments,
	param: CallableParamType,
): VbaDiagnosticData | undefined {
	const parameterName = stripHeaderBrackets(param.name);
	const placeholder = placeholderNameForParameter(parameterName);
	if (call.slots.length === 0) {
		const innerSpan = emptyParenthesizedArgumentSpan(source, call);
		if (innerSpan) {
			return missingArgumentPlaceholderData(parameterName, innerSpan, placeholder);
		}
		const newText = call.explicitCall ? `(${placeholder})` : ` ${placeholder}`;
		return missingArgumentPlaceholderData(
			parameterName,
			{ start: call.nameSpan.end, end: call.nameSpan.end },
			newText,
		);
	}
	const lastSpan = call.slotSpans?.[call.slotSpans.length - 1];
	if (!lastSpan) {
		return undefined;
	}
	return missingArgumentPlaceholderData(
		parameterName,
		{ start: lastSpan.end, end: lastSpan.end },
		`, ${placeholder}`,
	);
}

function missingArgumentPlaceholderData(
	parameterName: string,
	span: Span,
	newText: string,
): VbaDiagnosticData {
	return {
		missingRequiredArgumentPlaceholder: {
			parameterName,
			edit: { span, newText },
		},
	};
}

function placeholderNameForParameter(name: string): string {
	const safe = name.replace(/[^A-Za-z0-9_]/g, '_').replace(/^[^A-Za-z_]+/, '');
	return `TODO_${safe || 'Argument'}`;
}

function separatorWithFollowingHorizontalSpace(source: string, separator: Span): Span {
	let end = separator.end;
	while (end < source.length && (source[end] === ' ' || source[end] === '\t')) {
		end++;
	}
	return { start: separator.start, end };
}

function emptyParenthesizedArgumentSpan(source: string, call: CallArguments): Span | undefined {
	let open = call.nameSpan.end;
	while (open < source.length && (source[open] === ' ' || source[open] === '\t')) {
		open++;
	}
	if (source[open] !== '(') {
		return undefined;
	}
	let close = open + 1;
	while (close < source.length && (source[close] === ' ' || source[close] === '\t')) {
		close++;
	}
	if (source[close] !== ')') {
		return undefined;
	}
	return { start: open + 1, end: close };
}
