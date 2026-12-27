// Expression, member, arithmetic, and string-concatenation type inference.

import { t } from '../i18n';
import type { VbaToken } from '../lexer/tokenKinds';
import { matchParenBackward as matchingOpenParenIndex } from '../lexer/tokenHelpers';
import { matchParenFrom } from '../lexer/tokenHelpers';
import { parseDecimalIntegerLiteral } from '../constants/integerConstantExpression';
import { getHostMembers, resolveHostGlobalMember } from '../host/hostModel';
import { qualifiedProcedureKey } from '../symbols/symbolModel';
import {
	type MemberCompletion,
	type MemberCompletionContext,
	isExplicitElementAccessor,
	memberTakesOwnArguments,
} from '../completion/memberAccess';
import {
	callableAcceptsZeroArguments,
	moduleQualifierShadowed,
	splitArgSlots,
	type CallableTypeSignature,
	type InferredArgumentType,
} from './callExtraction';
import { tokenName, tokenText } from './walker';
import {
	isNumericType,
	isProvablyNonNumericString,
	normalizeType,
	resolveExactMemberCompletion,
	spanForTokens,
	stringLiteralValue,
	unwrapOuterParens,
} from './typeInferencePrimitives';
import {
	type SourceDeclaredTypeResolver,
	type SourceNameScope,
	type SourceQualifiedDeclaredTypeResolver,
	bareCallableSourceShadowed,
	inferBareExternalConstantExpressionType,
	inferBareExternalObjectExpressionType,
	inferQualifiedExternalConstantExpressionType,
	runtimeCallableSourceShadowed,
} from './typeInferenceEnvironments';
import {
	callableSignatureFor,
	parenthesizedCallNameAt,
	parseRuntimeDisplaySignature,
} from './typeInferenceSignatures';
import { documentModuleNamed } from './typeInferenceCompatibility';

/**
 * Runtime functions that return Null for a Null first argument, where the
 * $ spellings raise 94 at the call (issue #184, measured in Excel 16.0).
 */
const NULL_PROPAGATING_RUNTIME_FUNCTIONS: ReadonlySet<string> = new Set([
	'len', 'lenb', 'left', 'right', 'mid', 'ucase', 'lcase', 'trim', 'ltrim', 'rtrim',
]);

const MAX_INFER_EXPRESSION_DEPTH = 64;
let inferExpressionDepth = 0;

export function inferExpressionType(
	toks: VbaToken[],
	sliceStart: number,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
	source?: string,
	memberCtx?: MemberCompletionContext,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
): InferredArgumentType | undefined {
	if (inferExpressionDepth >= MAX_INFER_EXPRESSION_DEPTH) {
		return undefined;
	}
	inferExpressionDepth++;
	try {
		return inferExpressionTypeInner(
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
	} finally {
		inferExpressionDepth--;
	}
}

function inferExpressionTypeInner(
	toks: VbaToken[],
	sliceStart: number,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
	source?: string,
	memberCtx?: MemberCompletionContext,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
): InferredArgumentType | undefined {
	const first = toks[0];
	if (!first) {
		return undefined;
	}
	const unwrapped = unwrapOuterParens(toks);
	if (unwrapped !== toks) {
		return inferExpressionType(
			unwrapped,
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
	const signedNumericLiteral = inferSignedNumericLiteral(toks, sliceStart);
	if (signedNumericLiteral) {
		return signedNumericLiteral;
	}
	const concatenation = inferStringConcatenationExpressionType(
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
	if (concatenation) {
		return concatenation;
	}
	const arithmetic = inferArithmeticExpressionType(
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
	if (arithmetic) {
		return arithmetic;
	}
	return inferAtomicExpressionType(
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

function inferSignedNumericLiteral(
	toks: VbaToken[],
	sliceStart: number,
): InferredArgumentType | undefined {
	if (toks.length !== 2 || toks[0].kind !== 'operator') {
		return undefined;
	}
	const sign = toks[0].rawText;
	if (sign !== '+' && sign !== '-') {
		return undefined;
	}
	const literal = toks[1];
	if (literal.kind === 'floatLiteral') {
		// `-2147483649#` overflows a Long as its unsigned twin does (issue #223).
		const magnitude = Number(literal.rawText.replace(/[!#@]$/, ''));
		if (!Number.isFinite(magnitude)) {
			return undefined;
		}
		return {
			type: 'Double',
			label: t('vba.direct.typeInferenceExpressions.numericLiteral', { value: `${sign}${literal.rawText}` }),
			span: { start: sliceStart + toks[0].start, end: sliceStart + literal.end },
			numericText: `${sign}${literal.rawText}`,
			floatValue: sign === '-' ? -magnitude : magnitude,
		};
	}
	if (literal.kind !== 'integerLiteral') {
		return undefined;
	}
	const value = parseDecimalIntegerLiteral(literal.rawText);
	if (value === undefined) {
		return undefined;
	}
	const signed = sign === '-' ? -value : value;
	const text = `${sign}${literal.rawText}`;
	return {
		type: 'Double',
		label: t('vba.direct.typeInferenceExpressions.numericLiteral', { value: text }),
		span: { start: sliceStart + toks[0].start, end: sliceStart + literal.end },
		numericValue: signed,
		numericText: text,
	};
}

function inferAtomicExpressionType(
	toks: VbaToken[],
	sliceStart: number,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
	source?: string,
	memberCtx?: MemberCompletionContext,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
): InferredArgumentType | undefined {
	const first = toks[0];
	if (!first) {
		return undefined;
	}
	const span = { start: sliceStart + first.start, end: sliceStart + first.end };
	if (toks.length === 1) {
		switch (first.kind) {
			case 'stringLiteral': {
				const value = stringLiteralValue(first.rawText);
				return { type: 'String', label: t('vba.direct.typeInferenceExpressions.stringLiteral', { value: first.rawText }), span, stringValue: value };
			}
			case 'integerLiteral':
			case 'floatLiteral': {
				const numericValue =
					first.kind === 'integerLiteral'
						? parseDecimalIntegerLiteral(first.rawText)
						: undefined;
				const floatValue = first.kind === 'floatLiteral'
					? Number(first.rawText.replace(/[!#@]$/, ''))
					: undefined;
				return {
					type: 'Double',
					label: t('vba.direct.typeInferenceExpressions.numericLiteral', { value: first.rawText }),
					span,
					numericValue,
					numericText: first.rawText,
					...(floatValue !== undefined && Number.isFinite(floatValue) ? { floatValue } : {}),
				};
			}
			case 'dateLiteral':
				return { type: 'Date', label: t('vba.direct.typeInferenceExpressions.dateLiteral'), span };
			case 'keyword': {
				const word = first.rawText.toLowerCase();
				if (word === 'true' || word === 'false') {
					return { type: 'Boolean', label: t('vba.direct.typeInferenceExpressions.booleanLiteral'), span };
				}
				if (word === 'nothing') {
					return { type: 'Nothing', label: 'Nothing', span };
				}
				if (word === 'null') {
					return { type: 'Null', label: 'Null', span };
				}
				break;
			}
			default:
				break;
		}
	}
	const name = tokenName(first);
	if (name && toks.length === 1) {
		const declaredType = resolveExpressionType?.(name);
		// A Const that holds a string literal converts as the literal does (issue #255).
		if (declaredType?.resolved && declaredType.stringValue !== undefined) {
			return { type: 'String', label: t('vba.direct.typeInferenceExpressions.constantWithValue', { name, value: JSON.stringify(declaredType.stringValue) }), span, stringValue: declaredType.stringValue };
		}
		const type = declaredType?.resolved
			? declaredType.asType
			: env.get(name.toLowerCase());
		if (type) {
			return { type, label: `${name} As ${type}`, span };
		}
		const sig = parameterlessValueSignature(name, moduleSignatures, sourceNames);
		if (sig?.returnType) {
			return { type: sig.returnType, label: `${name} As ${sig.returnType}`, span };
		}
		// A document module named bare is its module's object, ahead of a host
		// global of the same name: `Set ws = ThisWorkbook` (issue #1494).
		const document = documentModuleNamed(name, memberCtx);
		if (document) {
			return { type: document, label: t('vba.direct.typeInferenceExpressions.documentModule', { name: document }), span };
		}
		const externalObject = inferBareExternalObjectExpressionType(
			name,
			span,
			sourceNames,
			memberCtx,
		);
		if (externalObject) {
			return externalObject;
		}
		const external = inferBareExternalConstantExpressionType(name, span, sourceNames, memberCtx?.model);
		if (external) {
			return external;
		}
		return undefined;
	}
	if (tokenText(first) === 'new' && toks.length === 2) {
		const typeName = tokenName(toks[1]);
		if (typeName) {
			return {
				type: typeName,
				label: `New ${typeName}`,
				span: { start: sliceStart + toks[1].start, end: sliceStart + toks[1].end },
			};
		}
	}
	if (name) {
		const callName = parenthesizedCallNameAt(toks, 0);
		const errorVariant = callName?.parenIndex === 1
			? inferIntrinsicCverrErrorVariant(
				toks,
				sliceStart,
				moduleSignatures,
				sourceNames,
			)
			: undefined;
		if (errorVariant) {
			return errorVariant;
		}
		// `Len(Null)` and `UCase(Null)` return Null, whatever type they
		// otherwise return (issue #184, measured in Excel 16.0).
		if (
			callName
			&& NULL_PROPAGATING_RUNTIME_FUNCTIONS.has(callName.name.toLowerCase())
			&& !moduleSignatures.has(callName.name.toLowerCase())
			&& !bareCallableSourceShadowed(callName.name, sourceNames)
			&& !runtimeCallableSourceShadowed(callName.name, sourceNames)
			&& matchParenFrom(toks, callName.parenIndex) === toks.length - 1
		) {
			const first = splitArgSlots(toks.slice(callName.parenIndex + 1, -1), sliceStart).slots[0] ?? [];
			if (first.length === 1 && tokenText(first[0]) === 'null') {
				return {
					type: 'Null',
					label: t('vba.direct.typeInferenceExpressions.callNullIsNull', { name: callName.name }),
					span: { start: span.start, end: sliceStart + toks[toks.length - 1].end },
				};
			}
		}
		if (callName) {
			const sig = callableSignatureFor(callName.name, moduleSignatures, sourceNames);
			if (sig?.returnType && matchParenFrom(toks, callName.parenIndex) === toks.length - 1) {
				return {
					type: sig.returnType,
					label: `${callName.name}(...) As ${sig.returnType}`,
					span: { start: span.start, end: sliceStart + toks[callName.nameEndIndex].end },
				};
			}
			const hostGlobal = inferBareHostGlobalCallType(toks, callName, sliceStart, moduleSignatures, sourceNames, memberCtx);
			if (hostGlobal) {
				return hostGlobal;
			}
		}
	}
	// A variable named like a module is the receiver; member typing below reads it.
	if (name && toks[1]?.rawText === '.' && !moduleQualifierShadowed(name, sourceNames)) {
		const member = tokenName(toks[2]);
		const errorVariant = inferIntrinsicCverrErrorVariant(
			toks,
			sliceStart,
			moduleSignatures,
			sourceNames,
		);
		if (errorVariant) {
			return errorVariant;
		}
		if (member && toks.length === 3) {
			const lookupKey = qualifiedProcedureKey(name, member);
			const sig = parameterlessValueSignature(lookupKey, moduleSignatures);
			if (sig?.returnType) {
				return {
					type: sig.returnType,
					label: `${name}.${member} As ${sig.returnType}`,
					span: { start: sliceStart + toks[2].start, end: sliceStart + toks[2].end },
				};
			}
			const declaredType = resolveQualifiedExpressionType?.(name, member);
			if (declaredType?.resolved) {
				return declaredType.asType
					? {
						type: declaredType.asType,
						label: `${name}.${member} As ${declaredType.asType}`,
						span: { start: sliceStart + toks[2].start, end: sliceStart + toks[2].end },
					}
					: undefined;
			}
			const external = inferQualifiedExternalConstantExpressionType(
				name,
				member,
				{ start: sliceStart + toks[2].start, end: sliceStart + toks[2].end },
				memberCtx?.model,
			);
			if (external) {
				return external;
			}
		}
		if (member && toks[3]?.rawText === '(' && matchParenFrom(toks, 3) === toks.length - 1) {
			const lookupKey = qualifiedProcedureKey(name, member);
			const sig = moduleSignatures.get(lookupKey);
			if (sig?.returnType) {
				return {
					type: sig.returnType,
					label: `${name}.${member}(...) As ${sig.returnType}`,
					span: { start: sliceStart + toks[2].start, end: sliceStart + toks[2].end },
				};
			}
		}
	}
	const memberType = source && memberCtx
		? inferMemberExpressionType(source, toks, sliceStart, memberCtx)
		: undefined;
	if (memberType) {
		return memberType;
	}
	return undefined;
}

/**
 * `Range("A1")`, `Cells(1, 1)`, `Names(1)`: a member of the host's hidden
 * Global interface called bare, which the member chains never see because
 * nothing precedes it. Its arguments index what it returns the way any
 * member call's do (issue #202).
 */
function inferBareHostGlobalCallType(
	toks: readonly VbaToken[],
	callName: { name: string; parenIndex: number },
	sliceStart: number,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames: SourceNameScope | undefined,
	memberCtx: MemberCompletionContext | undefined,
): InferredArgumentType | undefined {
	const lower = callName.name.toLowerCase();
	if (
		!memberCtx
		|| callName.parenIndex !== 1
		|| matchParenFrom(toks, 1) !== toks.length - 1
		|| moduleSignatures.has(lower)
		|| bareCallableSourceShadowed(callName.name, sourceNames)
		|| runtimeCallableSourceShadowed(callName.name, sourceNames)
	) {
		return undefined;
	}
	const member = resolveHostGlobalMember(callName.name, memberCtx.model);
	if (!member?.returns) {
		return undefined;
	}
	const owner = memberCtx.model?.globalType ?? '';
	const type = memberExpressionReturnType({ ...member, owner }, toks.slice(2, -1), memberCtx);
	return {
		type,
		label: `${callName.name}(...) As ${type}`,
		span: { start: sliceStart + toks[0].start, end: sliceStart + toks[toks.length - 1].end },
	};
}

function inferIntrinsicCverrErrorVariant(
	toks: readonly VbaToken[],
	sliceStart: number,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
): InferredArgumentType | undefined {
	const firstName = tokenName(toks[0]);
	if (!firstName) {
		return undefined;
	}
	let parenIndex = -1;
	let displayName = '';
	if (firstName.toLowerCase() === 'cverr' && toks[1]?.rawText === '(') {
		if (
			moduleSignatures.has(firstName.toLowerCase()) ||
			bareCallableSourceShadowed(firstName, sourceNames) ||
			runtimeCallableSourceShadowed(firstName, sourceNames)
		) {
			return undefined;
		}
		parenIndex = 1;
		displayName = firstName;
	} else if (
		firstName.toLowerCase() === 'vba' &&
		toks[1]?.rawText === '.' &&
		tokenName(toks[2])?.toLowerCase() === 'cverr' &&
		toks[3]?.rawText === '('
	) {
		parenIndex = 3;
		displayName = `${firstName}.${toks[2].rawText}`;
	}
	if (parenIndex < 0) {
		return undefined;
	}
	const close = matchParenFrom(toks, parenIndex);
	if (close !== toks.length - 1) {
		return undefined;
	}
	const inner = toks.slice(parenIndex + 1, close);
	if (inner.length === 0) {
		return undefined;
	}
	const split = splitArgSlots(inner, sliceStart);
	if (split.slots.length !== 1 || split.slots[0].length === 0) {
		return undefined;
	}
	return {
		type: 'Error',
		label: t('vba.direct.typeInferenceExpressions.cverrErrorVariant', { name: displayName }),
		span: spanForTokens(toks, sliceStart),
	};
}

export function inferMemberExpressionType(
	source: string,
	toks: VbaToken[],
	sliceStart: number,
	memberCtx: MemberCompletionContext,
): InferredArgumentType | undefined {
	if (hasTopLevelOperator(toks)) {
		return undefined;
	}
	const resolved = finalMemberTokenInExpression(toks);
	if (!resolved) {
		return undefined;
	}
	const member = resolveExactMemberCompletion(
		source,
		resolved.name,
		sliceStart + resolved.token.end,
		memberCtx,
	);
	if (!member?.returns) {
		return undefined;
	}
	if (!resolved.called && member.kind === 'method' && !memberAcceptsZeroArguments(member)) {
		return undefined;
	}
	const returnType = memberExpressionReturnType(member, resolved.argumentTokens, memberCtx);
	const labelStart = toks[0]?.start ?? resolved.token.start;
	const labelEnd = resolved.called ? toks[toks.length - 1].end : resolved.token.end;
	const labelText = source.slice(sliceStart + labelStart, sliceStart + labelEnd).trim();
	return {
		type: returnType,
		label: `${labelText} As ${returnType}`,
		span: { start: sliceStart + resolved.token.start, end: sliceStart + resolved.token.end },
	};
}

function memberExpressionReturnType(
	member: MemberCompletion,
	argumentTokens: readonly VbaToken[] | undefined,
	memberCtx: MemberCompletionContext,
): string {
	// Calling a member with arguments indexes into it. When the member returns a
	// host collection (one whose Item resolves to an element type), the call
	// yields that element - e.g. ws.ChartObjects(1) is a ChartObject, pt.PivotFields(1)
	// is a PivotField - not the collection itself. This holds regardless of how the
	// accessor is modelled (method- or property-kind, signed or not), so it covers
	// the whole `Collection([Index])` family. defaultHostItemReturnType returns
	// undefined for any non-collection return, so a concrete-typed call keeps its
	// declared type: Application.Intersect(a, b) stays Range, Workbooks.Add(t) stays
	// Workbook, ws.Range("A1") stays Range. Item/_Default/Add are excluded because
	// they already return the resolved element/result (see isExplicitElementAccessor).
	// A member that takes an argument of its own is what it returns:
	// Shapes.Range(Array("A")) is a ShapeRange, not a Shape (issue #197).
	if (
		member.returns &&
		argumentTokens &&
		argumentTokens.length > 0 &&
		!isExplicitElementAccessor(member.name) &&
		!memberTakesOwnArguments(member.signature)
	) {
		// VBA's Collection holds Variants: `acc.children(i)` may be anything.
		if (normalizeType(member.returns) === 'collection') {
			return 'Variant';
		}
		return defaultHostItemReturnType(member.returns, memberCtx) ?? member.returns;
	}
	return member.returns ?? 'Variant';
}

function defaultHostItemReturnType(
	typeName: string,
	memberCtx: MemberCompletionContext,
): string | undefined {
	const members = getHostMembers(typeName, memberCtx.model);
	const item = members.find((member) => member.name.toLowerCase() === 'item');
	if (item?.returns) {
		// The library declares most Item accessors `As Object` and the model
		// repairs the type from the reference prose, which is right for
		// completion and chaining. It is not a compile-time binding: the VBE
		// compiles `Worksheets(1).NoSuchMember` and `Workbooks(1).NoSuchMember`
		// (measured in Excel 16.0, issue #114), so the item's members are late
		// bound. A one-part union carries the type without closing it. The
		// hand-written collections carry the repaired type on Item, so the
		// library's word is read off `_Default` too.
		const defaultMember = members.find((member) => member.name === '_Default');
		const declaredObject = [item, defaultMember].some((member) =>
			member?.declaredType === 'Object' || /\bAs Object\s*$/i.test(member?.signature ?? ''));
		return declaredObject ? `union:${item.returns}` : item.returns;
	}
	// A mixed-element collection - e.g. Sheets, whose Item is a Worksheet OR a
	// Chart - carries `returnsAnyOf` instead of a single `returns`. Its indexed
	// element is a late-bound Object in VBA, so resolve to Object: a generic
	// object is assignable to any specific object target, which avoids a false
	// assignment-object-type-mismatch on `Set ws = ThisWorkbook.Sheets("x")`,
	// while single-typed collections (Worksheets -> Worksheet) stay strict.
	if (item?.returnsAnyOf?.length) {
		return 'Object';
	}
	return undefined;
}

function finalMemberTokenInExpression(
	toks: readonly VbaToken[],
): { name: string; token: VbaToken; called: boolean; argumentTokens?: readonly VbaToken[] } | undefined {
	const last = toks[toks.length - 1];
	if (!last) {
		return undefined;
	}
	if (tokenName(last) && toks[toks.length - 2]?.rawText === '.') {
		return { name: tokenName(last)!, token: last, called: false };
	}
	if (last.rawText !== ')') {
		return undefined;
	}
	const open = matchingOpenParenIndex(toks, toks.length - 1);
	if (open < 2) {
		return undefined;
	}
	const member = toks[open - 1];
	if (!tokenName(member) || toks[open - 2]?.rawText !== '.') {
		return undefined;
	}
	return {
		name: tokenName(member)!,
		token: member,
		called: true,
		argumentTokens: toks.slice(open + 1, -1),
	};
}


function hasTopLevelOperator(toks: readonly VbaToken[]): boolean {
	let depth = 0;
	for (const tok of toks) {
		const raw = tok.rawText;
		if (raw === '(' || raw === '[') {
			depth++;
		} else if (raw === ')' || raw === ']') {
			depth--;
		} else if (depth === 0 && tok.kind === 'operator') {
			return true;
		}
	}
	return false;
}

function memberAcceptsZeroArguments(member: MemberCompletion): boolean {
	if (!member.signature) {
		return false;
	}
	return callableAcceptsZeroArguments(parseRuntimeDisplaySignature(member.name, member.signature));
}

function parameterlessValueSignature(
	name: string,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
): CallableTypeSignature | undefined {
	const sig = callableSignatureFor(name, moduleSignatures, sourceNames);
	return sig?.returnType && callableAcceptsZeroArguments(sig) ? sig : undefined;
}

function inferArithmeticExpressionType(
	toks: VbaToken[],
	sliceStart: number,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
	source?: string,
	memberCtx?: MemberCompletionContext,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
): InferredArgumentType | undefined {
	const parts = splitTopLevelArithmeticOperands(toks);
	if (parts.length < 2) {
		return undefined;
	}
	for (const part of parts) {
		const inferred = inferExpressionType(
			part,
			sliceStart,
			env,
			moduleSignatures,
			sourceNames,
			source,
			memberCtx,
			resolveExpressionType,
			resolveQualifiedExpressionType,
		);
		const normalized = normalizeType(inferred?.type);
		if (!normalized || !isNumericType(normalized)) {
			return undefined;
		}
	}
	return {
		type: 'Double',
		label: t('vba.direct.typeInferenceExpressions.numericExpression'),
		span: spanForTokens(toks, sliceStart),
	};
}

export function nonnumericStringArithmeticOperand(
	expectedRaw: string,
	slot: VbaToken[],
	sliceStart: number,
): InferredArgumentType | undefined {
	const expected = normalizeType(expectedRaw);
	if (!expected || !isNumericType(expected)) {
		return undefined;
	}
	const toks = slot.filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
	return findNonnumericStringInArithmeticExpression(toks, sliceStart);
}

function findNonnumericStringInArithmeticExpression(
	toks: VbaToken[],
	sliceStart: number,
	depth = 0,
): InferredArgumentType | undefined {
	if (depth >= MAX_INFER_EXPRESSION_DEPTH) {
		return undefined;
	}
	const unwrapped = unwrapOuterParens(toks);
	if (unwrapped !== toks) {
		return findNonnumericStringInArithmeticExpression(unwrapped, sliceStart, depth + 1);
	}
	const parts = splitTopLevelArithmeticOperands(toks);
	if (parts.length < 2) {
		return undefined;
	}
	// In VBA, `String + String` concatenates strings rather than coercing each
	// operand to a number (`"-" + "5"` -> `"-5"`, `"&H" + "10"` -> `"&H10"`).
	// When every top-level operator is `+` and every operand is a string literal,
	// skip flagging individual non-numeric pieces.
	const allStringLiterals = parts.every((part) => {
		const op = unwrapOuterParens(part);
		return op.length === 1 && op[0].kind === 'stringLiteral';
	});
	if (allStringLiterals) {
		let depth = 0;
		let allPlus = true;
		for (let i = 0; i < toks.length; i++) {
			const raw = toks[i].rawText;
			if (raw === '(') { depth++; continue; }
			if (raw === ')') { if (depth > 0) { depth--; } continue; }
			if (depth === 0 && (raw === '-' || raw === '*' || raw === '/' || raw === '\\' || raw === '^' || tokenText(toks[i]) === 'mod')) {
				if (raw !== '-' || (i > 0 && toks[i - 1].kind !== 'operator' && toks[i - 1].rawText !== '(')) {
					allPlus = false;
					break;
				}
			}
		}
		if (allPlus) {
			return undefined;
		}
	}
	for (const part of parts) {
		const nested = findNonnumericStringInArithmeticExpression(part, sliceStart, depth + 1);
		if (nested) {
			return nested;
		}
		const operand = unwrapOuterParens(part);
		if (operand.length === 1 && operand[0].kind === 'stringLiteral') {
			const value = stringLiteralValue(operand[0].rawText);
			if (isProvablyNonNumericString(value)) {
				return {
					type: 'String',
					label: t('vba.direct.typeInferenceExpressions.nonnumericStringLiteral', { value: operand[0].rawText }),
					span: { start: sliceStart + operand[0].start, end: sliceStart + operand[0].end },
					stringValue: value,
				};
			}
		}
	}
	return undefined;
}

function inferStringConcatenationExpressionType(
	toks: VbaToken[],
	sliceStart: number,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
	source?: string,
	memberCtx?: MemberCompletionContext,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
): InferredArgumentType | undefined {
	const parts = splitTopLevelOperands(toks, '&');
	if (parts.length < 2) {
		return undefined;
	}
	for (const part of parts) {
		const inferred = inferExpressionType(
			part,
			sliceStart,
			env,
			moduleSignatures,
			sourceNames,
			source,
			memberCtx,
			resolveExpressionType,
			resolveQualifiedExpressionType,
		);
		const normalized = normalizeType(inferred?.type);
		if (!normalized || !isStringConcatenationOperandType(normalized)) {
			return undefined;
		}
	}
	return {
		type: 'String',
		label: t('vba.direct.typeInferenceExpressions.stringConcatenationExpression'),
		span: spanForTokens(toks, sliceStart),
	};
}

function splitTopLevelArithmeticOperands(toks: VbaToken[]): VbaToken[][] {
	const parts = splitTopLevelOperands(toks, '+', '-', '*', '/', '\\', '^');
	if (parts.length < 2) {
		return [];
	}
	return parts;
}

function splitTopLevelOperands(toks: VbaToken[], ...operators: string[]): VbaToken[][] {
	const allowed = new Set(operators);
	const parts: VbaToken[][] = [];
	let start = 0;
	let depth = 0;
	for (let i = 0; i < toks.length; i++) {
		const raw = toks[i].rawText;
		if (raw === '(' || raw === '[') {
			depth++;
			continue;
		}
		if (raw === ')' || raw === ']') {
			depth--;
			continue;
		}
		if (depth !== 0) {
			continue;
		}
		if (toks[i].kind !== 'operator' || !allowed.has(toks[i].rawText)) {
			if (toks[i].kind === 'operator') {
				return [];
			}
			continue;
		}
		// A +/- at the start of an operand is a unary sign (e.g. `2 * -3`,
		// `x + -1`); fold it into the following operand rather than treating it
		// as a separator. Any other operator at the operand start is malformed.
		if (i === start) {
			if (toks[i].rawText === '+' || toks[i].rawText === '-') {
				continue;
			}
			return [];
		}
		if (i === toks.length - 1) {
			return [];
		}
		parts.push(toks.slice(start, i));
		start = i + 1;
	}
	if (parts.length === 0) {
		return [];
	}
	parts.push(toks.slice(start));
	return parts;
}

function isStringConcatenationOperandType(type: string): boolean {
	return (
		type === 'string' ||
		type === 'boolean' ||
		type === 'date' ||
		isNumericType(type)
	);
}
