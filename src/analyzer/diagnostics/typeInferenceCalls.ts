// Expression/member call extraction and argument-type / ByRef validation.

import type { VbaToken } from '../lexer/tokenKinds';
import { VBA_ARITHMETIC_OPERATORS as ARITHMETIC_OPERATORS } from './vbaRuleTables';
import { matchParenFrom } from '../lexer/tokenHelpers';
import { resolveHostAlias, resolveHostGlobal } from '../host/hostModel';
import { resolveRuntimeFunction } from '../runtime/vbaRuntime';
import { resolveScalarPrimitiveType } from '../runtime/vbaScalarAliases';
import { standaloneEmptyParenthesizedCallStatement } from '../call/callContext';
import type { Span } from '../parser/nodes';
import { type VbaProcedureParam, qualifiedProcedureKey } from '../symbols/symbolModel';
import type { MemberCompletion, MemberCompletionContext } from '../completion/memberAccess';
import { t } from '../i18n';
import type { PushFn } from './analysisContext';
import {
	emptyArgSplit,
	moduleQualifierShadowed,
	splitArgSlots,
	type CallArguments,
	type CallableParamType,
	type CallableTypeSignature,
	type InferredArgumentType,
} from './callExtraction';
import { operatorYieldsNull } from './nullOperators';
import {
	firstExecutableTokenIndex,
	statementTokens,
	statementTokensAfterLeadingLabel,
	stripHeaderBrackets,
	tokenName,
	tokenText,
	topLevelOperatorIndex,
} from './walker';
import {
	isKnownScalarType,
	normalizeType,
	resolveExactMemberCompletion,
	unwrapOuterParens,
} from './typeInferencePrimitives';
import {
	type SourceDeclaredTypeResolver,
	type SourceNameScope,
	type SourceQualifiedDeclaredTypeResolver,
	runtimeCallableSourceShadowed,
} from './typeInferenceEnvironments';
import {
	callableSignatureFor,
	callableSignatureForCall,
	isByRefProcedureParam,
	namedArgumentSlot,
	parenthesizedCallNameAt,
	parseRuntimeDisplaySignature,
} from './typeInferenceSignatures';
import {
	createObjectAssignmentTypeResolver,
	createObjectDefaultQueries,
	createObjectTypeImplementationLookup,
	createProjectInterfaceSharingLookup,
	incompatibilityReason,
	isKnownObjectAssignmentType,
	objectAssignmentIncompatibilityReason,
	objectValueNeedsIndex,
} from './typeInferenceCompatibility';
import { inferExpressionType, nonnumericStringArithmeticOperand } from './typeInferenceExpressions';

export function expressionCalls(
	source: string,
	span: Span,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
	options: { vbaLibrary?: boolean } = {},
): CallArguments[] {
	const toks = statementTokens(source, span);
	const out: CallArguments[] = [];
	const firstExecutable = firstExecutableTokenIndex(toks);
	const statementHead = tokenText(toks[firstExecutable]);
	for (let i = 0; i < toks.length - 1; i++) {
		const callName = parenthesizedCallNameAt(toks, i);
		if (!callName) {
			continue;
		}
		const { parenIndex, nameEndIndex } = callName;
		// `S$(1)` with S a Function of the project calls S (issue #1752).
		const calleeQualifier = i >= 2 && toks[i - 1].rawText === '.' ? tokenName(toks[i - 2]) : undefined;
		const declared = (candidate: string): boolean => calleeQualifier
			? moduleSignatures.has(qualifiedProcedureKey(calleeQualifier, candidate))
			: callableSignatureFor(candidate, moduleSignatures, sourceNames) !== undefined;
		const name = callName.baseName && callName.baseName !== callName.name && !declared(callName.name) && declared(callName.baseName)
			? callName.baseName
			: callName.name;
		// `Take (i)` as a statement passes `(i)` as its one argument: the space
		// makes the parentheses part of the argument, which is then a copy
		// (issue #111). `Take(i)` glued, and `x = Take (i)` inside an
		// expression, are calls with a list.
		// A qualified statement reads the same: `Module1.Take (i)` passes a
		// copy (measured in Excel 16.0).
		let chainStart = i;
		while (chainStart - 2 >= firstExecutable && toks[chainStart - 1].rawText === '.' && tokenName(toks[chainStart - 2])) {
			chainStart -= 2;
		}
		const argumentsParenthesized = chainStart === firstExecutable
			&& toks[parenIndex].start > toks[nameEndIndex].end;
		// `ReDim Three(2)` inside Function Three sizes the return array, and a
		// ReDim target anywhere is a variable, never a call (issue #115).
		if (statementHead === 'redim' && isRedimTargetAt(toks, i, firstExecutable)) {
			continue;
		}
		const qualifier =
			i >= 2 && toks[i - 1].rawText === '.'
				? tokenName(toks[i - 2])
				: undefined;
		const lookupKey = qualifier ? qualifiedProcedureKey(qualifier, name) : undefined;
		// `VBA.Len()` names VBA's own function, whatever the project calls Len,
		// for a caller that asks for these calls (issue #1414).
		const vbaLibrary = options.vbaLibrary === true && qualifier?.toLowerCase() === 'vba' && toks[i - 3]?.rawText !== '.'
			&& !moduleSignatures.has(lookupKey!) && !moduleQualifierShadowed(qualifier, sourceNames)
			&& (
				resolveRuntimeFunction(name) !== undefined
				|| name.toLowerCase() === 'string'
				|| (name.endsWith('$') && resolveRuntimeFunction(name.slice(0, -1)) !== undefined)
			);
		if (qualifier && !vbaLibrary && (!moduleSignatures.has(lookupKey!) || moduleQualifierShadowed(qualifier, sourceNames))) {
			continue; // host/member calls need receiver binding before checking
		}
		if (!qualifier && i > 0 && toks[i - 1].rawText === '.') {
			continue;
		}
		if (
			!vbaLibrary && (lookupKey
				? !moduleSignatures.has(lookupKey)
				: !callableSignatureFor(name, moduleSignatures, sourceNames))
		) {
			continue;
		}
		const close = matchParenFrom(toks, parenIndex);
		if (close < 0) {
			continue;
		}
		// `Two (1), 2` / `M2.Two (1), 2`: parenthesized first argument of a call
		// statement, not a single-argument expression call; extractCall /
		// extractQualifiedCall handles the full argument list.
		if (argumentsParenthesized && toks[close + 1]?.rawText === ',') {
			continue;
		}
		const inner = toks.slice(parenIndex + 1, close);
		const split = inner.length === 0 ? emptyArgSplit() : splitArgSlots(inner, span.start);
		out.push({
			name,
			qualifier,
			...(vbaLibrary ? { vbaLibrary: true } : { lookupKey }),
			nameSpan: { start: span.start + toks[i].start, end: span.start + toks[nameEndIndex].end },
			slots: split.slots,
			slotSpans: split.spans,
			sliceStart: span.start,
			...(argumentsParenthesized ? { argumentsParenthesized: true } : {}),
		});
	}
	return out;
}

/**
 * Whether the name at `index` is a target of the ReDim statement the tokens
 * spell: at depth 0, right after `ReDim`, `Preserve`, or a separating comma.
 */
function isRedimTargetAt(toks: readonly VbaToken[], index: number, firstExecutable: number): boolean {
	let depth = 0;
	for (let k = firstExecutable + 1; k < index; k++) {
		const raw = toks[k].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth--;
		}
	}
	if (depth !== 0) {
		return false;
	}
	const prev = tokenText(toks[index - 1]);
	return prev === 'redim' || prev === 'preserve' || prev === ',';
}

export interface BoundMemberCall {
	/** Parameter contracts originate from source declarations. */
	sourceParameters?: boolean;
	call: CallArguments;
	signature: CallableTypeSignature;
}

// Source parameter arrays are immutable contributions; a declaration edit
// supplies a new identity. Preserve passing/default types without reparsing
// the display label, and reuse conversion across statements and rule walks.
const SOURCE_MEMBER_PARAMS = new WeakMap<readonly VbaProcedureParam[], CallableParamType[]>();
function memberCallableSignature(member: MemberCompletion): CallableTypeSignature {
	const kind = member.kind === 'method' ? (member.sub ? 'sub' : 'function') : 'propertyGet';
	const source = member.procedureParams?.[kind];
	if (!source) { return parseRuntimeDisplaySignature(member.name, member.signature!); }
	let params = SOURCE_MEMBER_PARAMS.get(source);
	if (!params) {
		params = source.map(param => ({name:stripHeaderBrackets(param.name),type:param.type,
			optional:Boolean(param.optional),paramArray:Boolean(param.paramArray),isArray:param.isArray,byRef:isByRefProcedureParam(param)}));
		SOURCE_MEMBER_PARAMS.set(source,params);
	}
	return {name:member.name,params,returnType:member.returns ?? member.declaredType,valued:kind !== 'sub'};
}

export function memberExpressionCalls(
	source: string,
	span: Span,
	memberCtx: MemberCompletionContext,
): BoundMemberCall[] {
	const toks = statementTokens(source, span);
	const standaloneEmptyCall = standaloneEmptyParenthesizedCallStatement(source, span);
	const out: BoundMemberCall[] = [];
	for (let i = 1; i < toks.length - 1; i++) {
		const name = tokenName(toks[i]);
		if (!name || toks[i - 1]?.rawText !== '.' || toks[i + 1]?.rawText !== '(') {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		if (close < 0) {
			continue;
		}
		const member = resolveExactMemberCompletion(
			source,
			name,
			span.start + toks[i].end,
			memberCtx,
		);
		if (!member?.signature) {
			continue;
		}
		const inner = toks.slice(i + 2, close);
		const callSpan = {
			start: span.start + toks[i].start,
			end: span.start + toks[close].end,
		};
		if (
			standaloneEmptyCall?.isMember &&
			standaloneEmptyCall.span.start === callSpan.start &&
			standaloneEmptyCall.span.end === callSpan.end
		) {
			continue;
		}
		const parsed = memberCallableSignature(member);
		if (isPropertyResultIndexing(member, parsed, inner)) {
			continue;
		}
		// A Function of a project class gives a value, and `k.Items(1)` may
		// index it (issue #609).
		const signature = member.kind === 'method' && !member.sub && (member.definitions?.length ?? 0) > 0
			? { ...parsed, valued: true, returnType: member.returns ?? parsed.returnType }
			: parsed;
		const split = inner.length === 0 ? emptyArgSplit() : splitArgSlots(inner, span.start);
		const copiedArgument = member.kind === 'method' && tokenText(toks[0]) !== 'call'
			&& close === toks.length - 1
			&& isMemberStatementChainThrough(toks,firstExecutableTokenIndex(toks),i);
		out.push({
			...(member.procedureParams ? {sourceParameters:true} : {}),
			signature,
			call: {
				name: member.name,
				...(member.procedureParams ? {qualifier:member.owner} : {}),
				...(copiedArgument ? {argumentsParenthesized:true} : {}),
				nameSpan: { start: callSpan.start, end: span.start + toks[i].end },
				slots: split.slots,
				slotSpans: split.spans,
				sliceStart: span.start,
			},
		});
	}
	return out;
}

export function memberStatementCalls(
	source: string,
	span: Span,
	memberCtx: MemberCompletionContext,
): BoundMemberCall[] {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (toks.length === 0 || topLevelOperatorIndex(toks, '=') >= 0) {
		return [];
	}
	const explicitCall = tokenText(toks[0]) === 'call';
	const chainStart = explicitCall ? 1 : 0;
	if (!tokenName(toks[chainStart]) && toks[chainStart]?.rawText !== '.') {
		return [];
	}
	const out: BoundMemberCall[] = [];
	const firstMemberIndex = toks[chainStart]?.rawText === '.' ? chainStart + 1 : chainStart + 2;
	for (let i = firstMemberIndex; i < toks.length; i++) {
		const name = tokenName(toks[i]);
		if (!name || toks[i - 1]?.rawText !== '.') {
			continue;
		}
		if (!isMemberStatementChainThrough(toks, chainStart, i)) {
			continue;
		}
		const next = toks[i + 1];
		if (next?.rawText === '(') {
			continue; // parenthesized member calls are handled by memberExpressionCalls
		}
		if (explicitCall && next) {
			continue; // Call p.Save arg is a call-requires-parens syntax error
		}
		if (next) {
			const gap = source.slice(span.start + toks[i].end, span.start + next.start);
			if (!/\s/.test(gap) || !isMemberParenlessArgumentStart(next)) {
				continue;
			}
		}
		const member = resolveExactMemberCompletion(
			source,
			name,
			span.start + toks[i].end,
			memberCtx,
		);
		if (!member?.signature) {
			continue;
		}
		const argToks = toks.slice(i + 1);
		const split = argToks.length === 0 ? emptyArgSplit() : splitArgSlots(argToks, span.start);
		out.push({
			...(member.procedureParams ? {sourceParameters:true} : {}),
			signature: memberCallableSignature(member),
			call: {
				name: member.name,
				...(member.procedureParams ? {qualifier:member.owner} : {}),
				nameSpan: { start: span.start + toks[i].start, end: span.start + toks[i].end },
				explicitCall,
				slots: split.slots,
				slotSpans: split.spans,
				sliceStart: span.start,
			},
		});
		break;
	}
	return out;
}

function isPropertyResultIndexing(
	member: MemberCompletion,
	signature: CallableTypeSignature,
	inner: readonly VbaToken[],
): boolean {
	return member.kind === 'property' &&
		signature.params.length === 0 &&
		inner.length > 0;
}

export function isMemberStatementChainThrough(
	toks: readonly VbaToken[],
	startIdx: number,
	memberIdx: number,
): boolean {
	if (toks[startIdx]?.rawText === '.') {
		if (!tokenName(toks[startIdx + 1])) {
			return false;
		}
		if (startIdx + 1 === memberIdx) {
			return true;
		}
		return isMemberStatementChainThrough(toks, startIdx + 1, memberIdx);
	}
	if (!tokenName(toks[startIdx])) {
		return false;
	}
	// A keyword spaced off a dot is a statement's keyword before a With
	// member, not a receiver: `If .Count = 0 Then .Add 1` (issue #198).
	const next = toks[startIdx + 1];
	if (toks[startIdx].kind === 'keyword' && next?.rawText === '.' && next.start > toks[startIdx].end) {
		return false;
	}
	let i = startIdx + 1;
	while (i < toks.length) {
		const raw = toks[i]?.rawText;
		if (raw === '(') {
			const close = matchParenFrom(toks, i);
			if (close < 0 || close >= memberIdx) {
				return false;
			}
			i = close + 1;
			continue;
		}
		if (raw !== '.') {
			return false;
		}
		const nameIdx = i + 1;
		if (!tokenName(toks[nameIdx])) {
			return false;
		}
		if (nameIdx === memberIdx) {
			return true;
		}
		i = nameIdx + 1;
	}
	return false;
}

function isMemberParenlessArgumentStart(tok: VbaToken): boolean {
	if (
		tok.kind === 'identifier' ||
		tok.kind === 'keyword' ||
		tok.kind === 'bracketedIdentifier' ||
		tok.kind === 'stringLiteral' ||
		tok.kind === 'dateLiteral' ||
		tok.kind === 'integerLiteral' ||
		tok.kind === 'floatLiteral'
	) {
		return true;
	}
	return tok.rawText === ',' || tok.rawText === '+' || tok.rawText === '-';
}

export interface ArgumentObjectQueries {
	resolveType: ReturnType<typeof createObjectAssignmentTypeResolver>;
	shareInterfaces: ReturnType<typeof createProjectInterfaceSharingLookup>;
	implementsType: ReturnType<typeof createObjectTypeImplementationLookup>;
	needsIndex?: ReturnType<typeof createObjectDefaultQueries>['needsIndex'];
}

export function validateArgumentTypes(
	call: CallArguments,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames: SourceNameScope | undefined,
	source: string,
	memberCtx: MemberCompletionContext,
	push: PushFn,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
	heldClassOf?: (lower: string) => string | undefined,
	heldNull?: (lower: string) => boolean,
	heldNumber?: (lower: string) => number | string | undefined,
	objectQueries?: ArgumentObjectQueries,
): void {
	const sig = callableSignatureForCall(call, moduleSignatures, sourceNames);
	if (!sig || sig.params.length === 0) {
		return;
	}
	validateArgumentTypesForSignature(
		sig,
		call,
		env,
		moduleSignatures,
		sourceNames,
		source,
		memberCtx,
		push,
		resolveExpressionType,
		resolveQualifiedExpressionType,
		heldClassOf,
		heldNull,
		heldNumber,
		objectQueries,
	);
}

export function validateArgumentTypesForSignature(
	sig: CallableTypeSignature,
	call: CallArguments,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames: SourceNameScope | undefined,
	source: string,
	memberCtx: MemberCompletionContext,
	push: PushFn,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
	heldClassOf?: (lower: string) => string | undefined,
	heldNull?: (lower: string) => boolean,
	heldNumber?: (lower: string) => number | string | undefined,
	objectQueries?: ArgumentObjectQueries,
): void {
	if (sig.params.length === 0) {
		return;
	}
	const paramsByName = new Map(
		sig.params.map((p) => [stripHeaderBrackets(p.name).toLowerCase(), p]),
	);
	let positionalIndex = 0;
	for (let i = 0; i < call.slots.length; i++) {
		const named = namedArgumentSlot(call.slots[i]);
		let param: CallableParamType | undefined;
		let valueSlot = call.slots[i];
		if (named) {
			param = paramsByName.get(named.name.toLowerCase());
			valueSlot = named.value;
		} else {
			param = sig.params[Math.min(positionalIndex, sig.params.length - 1)];
			if (!param || (positionalIndex >= sig.params.length && !param.paramArray)) {
				continue;
			}
			positionalIndex++;
		}
		if (!param) {
			continue;
		}
		const expected = param.type;
		if (!expected) {
			continue;
		}
		const byRefMismatch = call.argumentsParenthesized
			? undefined
			: byRefVariableTypeMismatch(
				param,
				valueSlot,
				call.sliceStart,
				env,
				resolveExpressionType,
				resolveQualifiedExpressionType,
			);
		if (byRefMismatch) {
			push(
				'byRefArgumentTypeMismatch',
				t('vba.direct.typeInferenceCalls.byRefTypeMismatch', {
					param: param.name,
					callee: sig.name,
					expected,
					actualName: byRefMismatch.name,
					actualType: byRefMismatch.actual,
				}),
				byRefMismatch.span,
			);
			continue;
		}
		// An array parameter takes an array variable; anything else is
		// argument-shape-mismatch's, not a value to convert (issue #410).
		if (param.isArray) {
			continue;
		}
		// `TakeL(1 + Null)`: an operator on Null gives Null, which a typed
		// parameter refuses (issue #324, measured in Excel 16.0).
		const nullSlot = valueSlot.filter((tok) => tok.kind !== 'comment');
		const scalarExpected = normalizeType(expected);
		if (nullSlot.length > 1 && scalarExpected && scalarExpected !== 'variant' && isKnownScalarType(scalarExpected)
			&& operatorYieldsNull(nullSlot, (tok) => tokenText(tok) === 'null' || heldNull?.(tokenName(tok)?.toLowerCase() ?? '') === true)) {
			push(
				'argumentTypeMismatch',
				t('vba.direct.typeInferenceCalls.nullOperatorArg', {
					param: param.name,
					callee: sig.name,
					expected,
					expr: nullSlot.map((tok) => tok.rawText).join(' ').replace(/ ?([()]) ?/g, '$1'),
				}),
				{ start: call.sliceStart + nullSlot[0].start, end: call.sliceStart + nullSlot[nullSlot.length - 1].end },
			);
			continue;
		}
		const stringArithmetic = nonnumericStringArithmeticOperand(
			expected,
			valueSlot,
			call.sliceStart,
		);
		if (stringArithmetic) {
			push(
				'stringArithmeticCoercion',
				t('vba.direct.typeInferenceCalls.stringArithmeticArg', {
					param: param.name,
					callee: sig.name,
					expected,
					label: stringArithmetic.label,
				}),
				stringArithmetic.span,
			);
			continue;
		}
		let actual = inferArgumentType(
			valueSlot,
			call.sliceStart,
			env,
			moduleSignatures,
			sourceNames,
			source,
			memberCtx,
			resolveExpressionType,
			resolveQualifiedExpressionType,
		);
		const kindProblem = objectValueArgumentProblem(expected, valueSlot, actual, memberCtx, sourceNames, (name) =>
			env.has(name.toLowerCase()) || resolveExpressionType?.(name).resolved === true, heldClassOf,
			param.byRef === false || call.argumentsParenthesized === true, env, objectQueries);
		if (kindProblem) {
			push(
				kindProblem.rule,
				t('vba.direct.typeInferenceCalls.argumentExpectsButGot', {
					param: param.name,
					callee: sig.name,
					expected,
					actual: kindProblem.what,
					reason: kindProblem.reason,
				}),
				{ start: call.sliceStart + kindProblem.tokens[0].start, end: call.sliceStart + kindProblem.tokens[kindProblem.tokens.length - 1].end },
			);
			continue;
		}
		// A Variant local a straight line has just set to Null is Null here,
		// for both checks below, whether or not it was given a type, and so
		// is an element `a(0)` or `a(i)` (issue #332, measured in Excel 16.0).
		const element = valueSlot.length === 4 && valueSlot[1].rawText === '(' && valueSlot[3].rawText === ')' ? tokenName(valueSlot[0]) : undefined;
		const heldName = valueSlot.length === 1 ? tokenName(valueSlot[0])?.toLowerCase()
			: element !== undefined ? `${element.toLowerCase()}(${valueSlot[2].rawText.toLowerCase()})` : undefined;
		// Mid hands a Null string back without reading its Length: `Mid(n0,
		// 1, n2)` with both Null runs (issue #664, measured in Excel 16.0).
		const first = call.slots[0]?.filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline') ?? [];
		const nullString = sig.name.toLowerCase() === 'mid' && param.name.toLowerCase() === 'length' && first.length === 1
			&& (tokenText(first[0]) === 'null' || heldNull?.(tokenName(first[0])?.toLowerCase() ?? '') === true);
		const heldNullHere = !nullString && heldName !== undefined && heldNull?.(heldName) === true && [undefined, 'variant'].includes(normalizeType(actual?.type));
		if (heldNullHere) {
			const last = valueSlot[valueSlot.length - 1];
			const span = { start: call.sliceStart + valueSlot[0].start, end: call.sliceStart + last.end };
			const text = valueSlot.map((tok) => tok.rawText).join('');
			actual = { ...(actual ?? { span }), type: 'Null', label: t('vba.direct.typeInferenceCalls.holdsNullHere', { expr: text }) };
		}
		if (!actual) {
			continue;
		}
		// A local known to hold a number that is not whole is range-checked as
		// that number: `Dim c As Currency: c = 922337203685477.5807@: Space(c)`
		// overflows (issue #332). A whole one past the Long range is
		// runtime-argument-value's (issue #336).
		const heldValue = heldName !== undefined && actual.numericValue === undefined && actual.floatValue === undefined ? heldNumber?.(heldName) : undefined;
		if (typeof heldValue === 'number' && !Number.isInteger(heldValue)) {
			actual = { ...actual, heldBy: valueSlot[0].rawText, floatValue: heldValue };
		}
		// A local's whole number or String passed by value to the project's own
		// procedure converts as a literal does: `v = -3` then `S v` with
		// `ByVal p As Byte` raises 6, and "abc" into an Integer 13 (issue #558,
		// measured in Excel 16.0). `S (v)` passes a copy whatever p is.
		const inParens = valueSlot.length === 3 && valueSlot[0].rawText === '(' && valueSlot[2].rawText === ')' ? tokenName(valueSlot[1])?.toLowerCase() : undefined;
		const copiedName = (param.byRef === false || call.argumentsParenthesized === true) && heldName !== undefined ? heldName : inParens;
		const ownProcedure = moduleSignatures.get(call.lookupKey ?? call.name.toLowerCase()) === sig;
		// A Boolean's True is no -1 here: into a Byte it is 255 (issue #664,
		// measured in Excel 16.0, as #624 measured for a Let).
		const boolean = copiedName !== undefined && normalizeType(env.get(copiedName)) === 'boolean';
		const copied = ownProcedure && copiedName !== undefined && !boolean && actual.numericValue === undefined && actual.floatValue === undefined && actual.stringValue === undefined
			? heldNumber?.(copiedName) : undefined;
		const holder = inParens !== undefined && copiedName === inParens ? valueSlot[1].rawText : valueSlot[0].rawText;
		if (typeof copied === 'number') {
			actual = Number.isInteger(copied) ? { ...actual, heldBy: holder, numericValue: copied } : { ...actual, heldBy: holder, floatValue: copied };
		} else if (typeof copied === 'string') {
			actual = { ...actual, heldBy: holder, type: 'String', stringValue: copied };
		}
		// A Variant parameter the function still refuses Null for: CStr(Null),
		// Chr(Null), Asc(Null) raise 94 where Left(Null, 1) hands Null back
		// (issue #104).
		if (param.nullRaises && normalizeType(actual.type) === 'null') {
			push(
				'argumentTypeMismatch',
				heldNullHere
					? t('vba.direct.typeInferenceCalls.argumentCannotBeNullHeld', { param: param.name, callee: sig.name, actual: actual.label })
					: t('vba.direct.typeInferenceCalls.argumentCannotBeNull', { param: param.name, callee: sig.name }),
				actual.span,
			);
			continue;
		}
		const reason = incompatibilityReason(expected, actual, memberCtx);
		if (!reason) {
			continue;
		}
		const rule =
			normalizeType(expected) === 'object'
				? 'argumentObjectTypeMismatch'
				: 'argumentTypeMismatch';
		push(
			rule,
			t('vba.direct.typeInferenceCalls.argumentExpectsButGot', {
				param: param.name,
				callee: sig.name,
				expected,
				actual: actual.label,
				reason,
			}),
			actual.span,
		);
	}
}

/** The workbooks a Worksheets or Charts property is read from: `ThisWorkbook.Worksheets`. */
const SHEETS_RECEIVERS: ReadonlySet<string> = new Set(['application', 'thisworkbook', 'activeworkbook']);

/**
 * Excel's Worksheets and Charts properties, bare, on Application or a
 * workbook, or given an Array of names, hand back a Sheets object (issue
 * #404, measured in Excel 16.0): TypeName(Worksheets) is "Sheets", and Set
 * into a variable As Worksheets or As Charts raises 13. The model types the
 * property by what it holds, so `Worksheets(1)` stays a Worksheet; this
 * names the property when the target is one of those two collections.
 */
export function sheetsFromCollectionProperty(
	value: readonly VbaToken[],
	expected: string | undefined,
	sourceNames: SourceNameScope,
	memberCtx: MemberCompletionContext,
): { text: string; collection: 'Worksheets' | 'Charts' } | undefined {
	const target = resolveHostAlias(expected ?? '', memberCtx.model)?.toLowerCase();
	const collection = target === 'excel.worksheets' ? 'Worksheets' : target === 'excel.charts' ? 'Charts' : undefined;
	if (!collection || value.length === 0) {
		return undefined;
	}
	// `Worksheets(Array("Sheet1"))` is a Sheets object too; `Worksheets(1)` is a sheet.
	let end = value.length - 1;
	if (value[end].rawText === ')') {
		const open = value.findIndex((tok, i) => tok.rawText === '(' && matchParenFrom(value, i) === end);
		if (open < 1 || tokenText(value[open + 1]) !== 'array' || value[open + 2]?.rawText !== '(' || matchParenFrom(value, open + 2) !== end - 1) {
			return undefined;
		}
		end = open - 1;
	}
	const property = tokenText(value[end]);
	if (property !== 'worksheets' && property !== 'charts') {
		return undefined;
	}
	const qualifier = value.slice(0, end);
	const bare = qualifier.length === 0 && !sourceNames.runtimeShadows.has(property);
	const onWorkbook = qualifier.length === 2 && qualifier[1].rawText === '.' && SHEETS_RECEIVERS.has(tokenText(qualifier[0]));
	return bare || onWorkbook ? { text: value.map((tok) => tok.rawText).join(''), collection } : undefined;
}

/** What a held-class lookup gives for a Variant known to hold Empty, a number or a String: no object. */
export const VALUE_HELD = '(value)';

/**
 * An object where a parameter takes a value, or a value where it takes an
 * object (issue #223, measured in Excel 16.0):
 *
 *  - Nothing into a Long or String parameter: "Invalid use of object".
 *  - New Collection there: "Argument not optional", since its default
 *    member Item needs an index.
 *  - A literal, True, False, a date, or an expression of a known scalar
 *    type into a Collection or other known object parameter: "Type
 *    mismatch". So is a scalar variable passed by value (issue #410).
 *    Each is a compile error.
 *  - A Variant holding no object, passed by value to one: 424 when the
 *    call runs (issue #410).
 *  - Array(...) or Split(...) into a Long or String parameter: an array,
 *    which raises 13 when the call runs.
 */

/**
 * Whether the tokens are an arithmetic expression of number literals and
 * locals declared a scalar type, `b + 0` or `d * 2`, with no call, member
 * or parenthesis in it: its value is a scalar (issue #647).
 */
function arithmeticOfScalars(toks: readonly VbaToken[], env: ReadonlyMap<string, string>): boolean {
	let operand = true;
	let operators = 0;
	for (const tok of toks) {
		if (operand) {
			const lower = tokenName(tok)?.toLowerCase();
			const declared = lower !== undefined && tok.kind === 'identifier' ? normalizeType(env.get(lower)) : undefined;
			if (tok.kind !== 'integerLiteral' && tok.kind !== 'floatLiteral' && !(declared && isKnownScalarType(declared))) {
				return false;
			}
		} else if (!ARITHMETIC_OPERATORS.has(tokenText(tok) || tok.rawText)) {
			return false;
		} else {
			operators++;
		}
		operand = !operand;
	}
	return !operand && operators > 0;
}

function objectValueArgumentProblem(
	expected: string,
	slot: readonly VbaToken[],
	actual: InferredArgumentType | undefined,
	memberCtx: MemberCompletionContext,
	sourceNames: SourceNameScope | undefined,
	isDeclared: (name: string) => boolean,
	heldClassOf?: (lower: string) => string | undefined,
	byValue = false,
	env: ReadonlyMap<string, string> = new Map(),
	objectQueries?: ArgumentObjectQueries,
): { rule: 'argumentObjectTypeMismatch' | 'argumentTypeMismatch'; what: string; reason: string; tokens: readonly VbaToken[] } | undefined {
	const toks = unwrapOuterParens(slot.filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline'));
	if (toks.length === 0) {
		return undefined;
	}
	const expectedType = normalizeType(expected);
	if (expectedType && isKnownScalarType(expectedType)) {
		const needsIndex = objectQueries?.needsIndex ?? ((type: string | undefined) => objectValueNeedsIndex(type, memberCtx));
		if (toks.length === 1 && tokenText(toks[0]) === 'nothing') {
			return { rule: 'argumentObjectTypeMismatch', what: 'Nothing', reason: t('vba.vbeError.compileErrorWithDetailSentence', { error: t('vba.vbeError.invalidUseOfObject') }), tokens: toks };
		}
		if (toks.length === 2 && tokenText(toks[0]) === 'new' && needsIndex(toks[1].rawText)) {
			return { rule: 'argumentObjectTypeMismatch', what: t('vba.direct.typeInferenceCalls.newDefaultMemberNeedsIndex', { type: toks[1].rawText }), reason: t('vba.vbeError.compileErrorWithDetailSentence', { error: t('vba.vbeError.argumentNotOptional') }), tokens: toks };
		}
		// A Collection variable passed by value is read for its value, the
		// same way (issue #647, measured in Excel 16.0). ByRef it is
		// byref-argument-type-mismatch's.
		const passedName = toks.length === 1 ? tokenName(toks[0])?.toLowerCase() : undefined;
		const passedType = passedName ? env.get(passedName) : undefined;
		if (byValue && passedType && isDeclared(toks[0].rawText) && needsIndex(passedType)) {
			return { rule: 'argumentObjectTypeMismatch', what: t('vba.direct.typeInferenceCalls.varDefaultMemberNeedsIndex', { name: toks[0].rawText, type: passedType }), reason: t('vba.vbeError.compileErrorWithDetailSentence', { error: t('vba.vbeError.argumentNotOptional') }), tokens: toks };
		}
		const callee = tokenText(toks[0]);
		if ((callee === 'array' || callee === 'split') && toks[1]?.rawText === '(' && matchParenFrom(toks, 1) === toks.length - 1
			&& !runtimeCallableSourceShadowed(toks[0].rawText, sourceNames)) {
			return { rule: 'argumentTypeMismatch', what: t('vba.direct.typeInferenceCalls.callReturnsArray', { name: toks[0].rawText }), reason: t('vba.vbeError.runtimeError13Sentence'), tokens: toks };
		}
		return undefined;
	}
	// A literal, True, False or a date, and an expression of a known scalar
	// type such as `v + 0` (issue #410, measured in Excel 16.0).
	const atom = toks[0].rawText === '-' ? toks.slice(1) : toks;
	const literal = atom.length === 1 && (['integerLiteral', 'floatLiteral', 'stringLiteral', 'dateLiteral'].includes(atom[0].kind)
		|| (toks.length === 1 && ['true', 'false'].includes(tokenText(atom[0]))));
	// `b + 0` and `d + 0` with b a Boolean and d a Date too (issue #647).
	const scalarExpression = toks.length > 1 && !literal
		&& ((actual !== undefined && isKnownScalarType(normalizeType(actual.type) ?? '')) || arithmeticOfScalars(toks, env));
	if ((literal || scalarExpression) && expectedType !== 'object' && isKnownObjectAssignmentType(expected, memberCtx, objectQueries?.resolveType)) {
		return { rule: 'argumentObjectTypeMismatch', what: actual?.label ?? toks.map((tok) => tok.rawText).join(' '), reason: t('vba.direct.typeInferenceCalls.objectParamRequiresObjectCompile'), tokens: toks };
	}
	// An object of another class, as a Set of it would be: TakeWs(Range("A1"))
	// and TakeWs(ThisWorkbook) into a Worksheet raise 13 when the call runs
	// (issue #223). ActiveSheet and Sheets(1), declared Object, run. A
	// declared variable is judged by what it holds, not its declared class:
	// one still Nothing passes, and one known to hold another class raises 13
	// ByVal or ByRef (issue #246, measured in Excel 16.0).
	const declaredName = toks.length === 1 && tokenName(toks[0]) !== undefined && isDeclared(toks[0].rawText);
	const held = declaredName ? heldClassOf?.(tokenName(toks[0])!.toLowerCase()) : undefined;
	// A scalar variable passed by value is a value, as a literal is; ByRef it
	// is byref-argument-type-mismatch's. A Variant holding Empty or a value
	// raises 424 (issue #410, measured in Excel 16.0).
	if (declaredName && byValue && expectedType !== 'object' && isKnownObjectAssignmentType(expected, memberCtx, objectQueries?.resolveType)) {
		const declared = normalizeType(env.get(tokenName(toks[0])!.toLowerCase()));
		if (declared && isKnownScalarType(declared)) {
			return { rule: 'argumentObjectTypeMismatch', what: t('vba.direct.typeInferenceCalls.declaredAsVar', { name: toks[0].rawText, type: env.get(tokenName(toks[0])!.toLowerCase()) }), reason: t('vba.direct.typeInferenceCalls.objectParamRequiresObjectCompile'), tokens: toks };
		}
		if (held === VALUE_HELD) {
			return { rule: 'argumentTypeMismatch', what: t('vba.direct.typeInferenceCalls.variantHoldsNoObject', { name: toks[0].rawText }), reason: t('vba.direct.typeInferenceCalls.objectParamRequiresObjectRuntime424'), tokens: toks };
		}
	}
	if (held && held !== VALUE_HELD && expectedType !== 'object' && isKnownObjectAssignmentType(expected, memberCtx, objectQueries?.resolveType)) {
		const holding = { type: held, label: t('vba.direct.typeInferenceCalls.holdsClassHere', { name: toks[0].rawText, held }), span: { start: toks[0].start, end: toks[0].end } };
		const reason = objectAssignmentIncompatibilityReason(expected, holding, memberCtx, objectQueries?.resolveType, objectQueries?.shareInterfaces, objectQueries?.implementsType);
		if (reason) {
			return { rule: 'argumentTypeMismatch', what: holding.label, reason: t('vba.direct.typeInferenceCalls.reasonWithRuntime13', { reason }), tokens: toks };
		}
	}
	// `TakeC(ActiveSheet)` into a Collection, as the Object holding it (issue #685).
	if (!declaredName && toks.length === 1 && tokenText(toks[0]) === 'activesheet' && !isDeclared(toks[0].rawText)
		&& resolveHostGlobal('ActiveSheet', memberCtx.model) !== undefined && expectedType !== 'object' && isKnownObjectAssignmentType(expected, memberCtx, objectQueries?.resolveType)) {
		const sheet = { type: 'Worksheet or Chart', label: t('vba.direct.typeInferenceCalls.worksheetOrChart', { name: toks[0].rawText }), span: { start: toks[0].start, end: toks[0].end } };
		const reason = objectAssignmentIncompatibilityReason(expected, sheet, memberCtx, objectQueries?.resolveType, objectQueries?.shareInterfaces, objectQueries?.implementsType);
		if (reason) {
			return { rule: 'argumentTypeMismatch', what: sheet.label, reason: t('vba.direct.typeInferenceCalls.reasonWithRuntime13', { reason }), tokens: toks };
		}
	}
	// `TakeW(Worksheets)` into a parameter As Worksheets (issue #404).
	const sheets = !declaredName && sourceNames ? sheetsFromCollectionProperty(toks, expected, sourceNames, memberCtx) : undefined;
	if (sheets) {
		return { rule: 'argumentTypeMismatch', what: t('vba.direct.typeInferenceCalls.returnsSheetsObject', { expr: sheets.text }), reason: t('vba.direct.typeInferenceCalls.sheetsPropertyMismatch', { collection: sheets.collection }), tokens: toks };
	}
	if (actual && !declaredName && expectedType !== 'object' && isKnownObjectAssignmentType(expected, memberCtx, objectQueries?.resolveType)
		&& !isKnownScalarType(normalizeType(actual.type) ?? '')) {
		const reason = objectAssignmentIncompatibilityReason(expected, actual, memberCtx, objectQueries?.resolveType, objectQueries?.shareInterfaces, objectQueries?.implementsType);
		if (reason) {
			return { rule: 'argumentTypeMismatch', what: actual.label, reason: t('vba.direct.typeInferenceCalls.reasonWithRuntime13', { reason }), tokens: toks };
		}
	}
	return undefined;
}

export function byRefVariableTypeMismatch(
	param: CallableParamType,
	slot: VbaToken[],
	sliceStart: number,
	env: ReadonlyMap<string, string>,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
): { name: string; actual: string; span: Span } | undefined {
	if (!param.byRef || !param.type) {
		return undefined;
	}
	const expected = normalizeType(param.type);
	if (!byRefExact(expected)) {
		return undefined;
	}
	const toks = slot.filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
	let name: string | undefined;
	let actualRaw: string | undefined;
	let span: Span | undefined;
	if (toks.length === 1) {
		name = tokenName(toks[0]);
		if (!name) {
			return undefined;
		}
		const declaredType = resolveExpressionType?.(name);
		// A Const is passed as a temporary copy, so its type never has to
		// match (issue #111: `Take(K)` with K an Integer Const compiles).
		if (declaredType?.resolved && declaredType.kind === 'constant') {
			return undefined;
		}
		// A non-array into an array parameter is argument-shape-mismatch's.
		if (param.isArray && declaredType?.resolved && !declaredType.isArray) {
			return undefined;
		}
		actualRaw = declaredType?.resolved
			? declaredType.asType
			: env.get(name.toLowerCase());
		span = { start: sliceStart + toks[0].start, end: sliceStart + toks[0].end };
		// A VARIABLE declared Variant (or with no type) passed ByRef to a typed
		// parameter is the compile error itself (issue #111): the VBE refuses
		// `Take v` with `Dim v As Variant` for `x As Long`, `x As String` and
		// `x As Object` alike (measured 2026-09-26). Only a variable or
		// parameter: a parameterless Function's name here is a call result,
		// which passes as a copy.
		const variantVariable = !param.isArray
			&& declaredType?.resolved
			&& (declaredType.kind === 'localVariable' || declaredType.kind === 'moduleVariable' || declaredType.kind === 'parameter')
			&& (normalizeType(declaredType.asType) ?? 'variant') === 'variant';
		if (variantVariable) {
			return { name, actual: declaredType?.asType ?? 'Variant', span };
		}
	} else if (toks.length >= 4 && toks[1].rawText === '(' && toks[toks.length - 1].rawText === ')' && matchParenFrom(toks, 1) === toks.length - 1) {
		// An element of an array variable passes ByRef as the variable itself
		// does: `Take a(1)` with `Dim a(1) As Variant` for `n As Long` is
		// "ByRef argument type mismatch" (issue #216, measured in Excel 16.0).
		name = tokenName(toks[0]);
		const declaredType = name ? resolveExpressionType?.(name) : undefined;
		if (
			!name || !declaredType?.resolved || !declaredType.isArray
			|| !(declaredType.kind === 'localVariable' || declaredType.kind === 'moduleVariable' || declaredType.kind === 'parameter')
		) {
			return undefined;
		}
		span = { start: sliceStart + toks[0].start, end: sliceStart + toks[toks.length - 1].end };
		const element = normalizeType(declaredType.asType) ?? 'variant';
		if (element === 'variant' && !param.isArray) {
			return { name: `${name}(...)`, actual: 'Variant', span };
		}
		actualRaw = declaredType.asType;
		name = `${name}(...)`;
	} else if (toks.length === 3 && toks[1].rawText === '.') {
		const qualifier = tokenName(toks[0]);
		const member = tokenName(toks[2]);
		if (!qualifier || !member) {
			return undefined;
		}
		const declaredType = resolveQualifiedExpressionType?.(qualifier, member);
		if (!declaredType?.resolved) {
			return undefined;
		}
		if (declaredType.kind === 'constant') {
			return undefined;
		}
		name = `${qualifier}.${member}`;
		span = { start: sliceStart + toks[0].start, end: sliceStart + toks[2].end };
		if (
			declaredType.kind === 'moduleVariable' &&
			!declaredType.isArray &&
			!param.isArray &&
			(normalizeType(declaredType.asType) ?? 'variant') === 'variant'
		) {
			return { name, actual: 'Variant', span };
		}
		actualRaw = declaredType.asType;
	} else {
		return undefined;
	}
	const actual = normalizeType(actualRaw);
	if (!byRefExact(actual) || sameByRefType(actual, expected)) {
		return undefined;
	}
	// An Object passes ByRef to `c As Collection`, and a Collection to
	// `o As Object`: both compile, and the wrong object raises 13 at run time
	// (issue #343, measured in Excel 16.0).
	if ([actual, expected].includes('object') && [actual, expected].includes('collection')) {
		return undefined;
	}
	return {
		name,
		actual: actualRaw ?? name,
		span,
	};
}

/**
 * A type a ByRef argument must match exactly: a scalar, Object, or a
 * Collection. A Collection into `p As Long`, and a Long, String or Variant
 * into `p As Collection`, are "ByRef argument type mismatch" (issue #410,
 * measured in Excel 16.0).
 */
function byRefExact(type: string | undefined): boolean {
	return isKnownByRefExactType(type) || type === 'collection';
}

/**
 * Whether a ByRef argument's type is the parameter's. LongPtr is LongLong in
 * 64-bit Office, the platform the analyzer assumes: stdVBA passes a LongLong
 * array element to DispCallFunc's `paValues As LongPtr`, and it compiles.
 * Scalar type-library aliases (`LONG_PTR`, `OLE_COLOR`, `MsoRGBType`,
 * `FONTNAME`, ...) match their underlying primitive for scalar ByRef passing
 * (measured in Excel 16.0); array ByRef calls are kept distinct in
 * argumentShape.ts.
 */
export function sameByRefType(actual: string | undefined, expected: string | undefined): boolean {
	const widen = (type: string | undefined): string | undefined => {
		if (!type) {
			return type;
		}
		const primitive = resolveScalarPrimitiveType(type);
		return primitive === 'longptr' ? 'longlong' : primitive;
	};
	return widen(actual) === widen(expected);
}

function isKnownByRefExactType(type: string | undefined): boolean {
	if (!type || type === 'variant') {
		return false;
	}
	return type === 'object' || isKnownScalarType(type);
}

export function inferArgumentType(
	slot: VbaToken[],
	sliceStart: number,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
	source?: string,
	memberCtx?: MemberCompletionContext,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
): InferredArgumentType | undefined {
	const toks = slot.filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
	return inferExpressionType(
		toks,
		sliceStart,
		env,
		moduleSignatures,
		sourceNames,
		source,
		memberCtx,
		resolveExpressionType,
		resolveQualifiedExpressionType,
	);
}
