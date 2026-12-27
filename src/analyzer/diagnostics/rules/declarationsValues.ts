// Declaration-site rules: parameter order/defaults, Const/Enum values, Option statements, and empty Types.

import type { MemberCompletionContext } from '../../completion/memberAccess';
import { VBA_SUFFIX_TYPES as SUFFIX_CONST_TYPES } from '../../runtime/vbaScalarAliases';
import {
	type ConditionalActivityTracker
} from '../../conditional/conditionalCompilation';
import { t } from '../../i18n';
import { OPERATOR_IDENTIFIERS } from '../../lexer/keywordTable';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	ModuleNode,
	ParameterNode,
	Span,
	VariableDeclNode,
	VariableGroupNode
} from '../../parser/nodes';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import {
	type AnalyzeModuleOptions,
	isObjectModuleKind,
	type PushFn,
} from '../analysisContext';
import type { InferredArgumentType } from '../callExtraction';
import {
	reportRepeatedKeys
} from '../rules/shared';
import {
	createObjectAssignmentTypeResolver,
	defTypeOf,
	incompatibilityReason,
	inferArgumentType,
	isKnownScalarType,
	normalizeType,
	spanForTokens,
} from '../typeInference';
import {
	absoluteSpan,
	activeModuleMembers,
	declaredNameSpan,
	firstTokenSpan,
	forEachVariableGroup,
	isInactiveNode,
	matchParenFrom,
	statementTokens,
	tokenText,
	topLevelOperatorIndex
} from '../walker';
import { consumeDeclarationTypeName } from './declarationsPlacement';

/**
 * Rule: parameter-list constraints. A required parameter may not follow an
 * `Optional` one, `ParamArray` must be the final parameter, `ParamArray` cannot
 * be combined with Optional parameters in the same list, and explicitly typed
 * `ParamArray` elements must be Variant. These are read straight off the parsed
 * parameter flags, so they are deterministic.
 */
export function checkParameterOrder(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	symbols?: ReturnType<typeof buildModuleSymbols>,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure' && member.kind !== 'Declare') {
			continue;
		}
		const params = member.params;
		const hasOptional = params.some((p) => p.optional);
		// The final parameter of a Property Let/Set is the assigned value: it is
		// mandatory by definition and exempt from the "required-after-optional"
		// constraint, so an Optional index parameter may legally precede it
		// (MS-VBAL 5.3.1.5). Only the index parameters obey the ordering rule.
		const lastIsValueParameter =
			member.kind === 'Procedure' &&
			(member.procKind === 'PropertyLet' || member.procKind === 'PropertySet');
		let optionalSeen = false;
		for (let i = 0; i < params.length; i++) {
			const p = params[i];
			const arrayAsType = parameterArrayAsTypeSyntaxHit(source, p);
			if (arrayAsType) {
				push(
					'parameterArrayAsTypeSyntax',
					t('vba.diag.declarations.arrayParameterMustPlaceParenthesesAfter', { name: p.name, typeName: arrayAsType.typeName }),
					arrayAsType.span,
				);
				if (p.optional) {
					optionalSeen = true;
				}
				continue;
			}
			if (p.paramArray) {
				const impliedDefType = !p.asType && !p.typeSuffix && symbols ? defTypeOf(symbols, p.name) : undefined;
				if (p.asType && normalizeType(p.asType) !== 'variant') {
					push(
						'paramArrayNonVariant',
						t('vba.diag.declarations.paramarrayElementsMustBeVariantBut', { name: p.name, asType: p.asType }),
						declaredNameSpan(source, p.span, p.name),
					);
				} else if (p.typeSuffix) {
					push(
						'paramArrayNonVariant',
						t('vba.diag.declarations.paramarrayElementsMustBeVariantNot', { name: p.name, typeSuffix: p.typeSuffix }),
						declaredNameSpan(source, p.span, p.name),
					);
				} else if (impliedDefType && normalizeType(impliedDefType) !== 'variant') {
					push(
						'paramArrayNonVariant',
						t('vba.diag.declarations.paramarrayElementsMustBeVariantBut2', { name: p.name, impliedDefType }),
						declaredNameSpan(source, p.span, p.name),
					);
				}
				if (hasOptional) {
					push(
						'paramArrayWithOptional',
						t('vba.diag.declarations.paramarrayCannotBeUsedInThe', { name: p.name }),
						declaredNameSpan(source, p.span, p.name),
					);
				}
				// A Property Let or Set takes its value after the ParamArray:
				// `Property Let P(ParamArray v() As Variant, ByVal x As Long)`
				// compiles (issue #266, measured in Excel 16.0).
				if (i !== params.length - 1 && !(lastIsValueParameter && i === params.length - 2)) {
					push(
						'paramArrayNotLast',
						t('vba.diag.declarations.paramarrayMustBeTheLastParameter', { name: p.name }),
						declaredNameSpan(source, p.span, p.name),
					);
				}
				continue;
			}
			if (p.optional) {
				optionalSeen = true;
				continue;
			}
			if (optionalSeen && !(lastIsValueParameter && i === params.length - 1)) {
				push(
					'requiredParamAfterOptional',
					t('vba.diag.declarations.parameterMustBeOptionalBecauseIt', { name: p.name }),
					declaredNameSpan(source, p.span, p.name),
				);
			}
		}
	}
}

export function parameterArrayAsTypeSyntaxHit(
	source: string,
	param: ParameterNode,
): { span: Span; typeName: string } | undefined {
	const toks = statementTokens(source, param.span);
	const asIndex = toks.findIndex((t) => tokenText(t) === 'as');
	if (asIndex < 0) {
		return undefined;
	}
	let typeStart = asIndex + 1;
	if (tokenText(toks[typeStart]) === 'new') {
		typeStart++;
	}
	const typeEnd = consumeDeclarationTypeName(toks, typeStart);
	if (typeEnd === typeStart) {
		return undefined;
	}
	const open = toks[typeEnd];
	const close = toks[typeEnd + 1];
	if (!open || !close || open.rawText !== '(' || close.rawText !== ')') {
		return undefined;
	}
	return {
		span: {
			start: param.span.start + open.start,
			end: param.span.start + close.end,
		},
		typeName: source.slice(param.span.start + toks[typeStart].start, param.span.start + toks[typeEnd - 1].end),
	};
}

/**
 * Rule: Optional parameter defaults must be compile-time compatible with their
 * declared type when the default expression is deterministic. VBE oracle
 * evidence rejects nonnumeric string defaults for numeric and Boolean
 * parameters as compile-time Type mismatch, while numeric strings remain valid.
 * Array parameters cannot be initialized from scalar defaults. An object
 * parameter takes any constant default (measured in Excel 16.0).
 */
export function checkParameterDefaultValues(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	memberCtx: MemberCompletionContext,
	push: PushFn,
): void {
	const objectType = createObjectAssignmentTypeResolver(memberCtx);
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		for (const param of member.params) {
			if (!param.defaultRaw || !param.asType) {
				continue;
			}
			const defaultTokens = parameterDefaultTokens(source, param);
			if (!defaultTokens) {
				continue;
			}
			const actual = inferArgumentType(defaultTokens.tokens, param.span.start, new Map(), new Map());
			if (!actual) {
				continue;
			}
			const reason = parameterDefaultIncompatibilityReason(param, actual, objectType);
			if (!reason) {
				continue;
			}
			push(
				'parameterDefaultTypeMismatch',
				t('vba.diag.declarations.optionalParameterExpectsButItsDefault', { name: param.name, detail: parameterDefaultExpectedLabel(param), label: actual.label, reason }),
				defaultTokens.span,
			);
		}
	}
}

/**
 * Optional parameter defaults must be constant expressions (MS-VBAL 5.3.1.5 /
 * VBE "Constant expression required"). Flags a default that is provably
 * non-constant - a function/array call (`name(...)`), `New`, or `AddressOf`.
 * Bare identifiers and member references (`Module.CONST`, `MyEnum.Value`) are
 * left alone because they may be constants, so this stays no-false-positive.
 * An object parameter's default is held to the same: any constant compiles
 * there (measured in Excel 16.0), a call does not.
 */
export function checkNonConstantParameterDefaults(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		for (const param of member.params) {
			if (!param.defaultRaw) {
				continue;
			}
			const defaultTokens = parameterDefaultTokens(source, param);
			if (!defaultTokens) {
				continue;
			}
			const nonConstant = nonConstantDefaultElement(defaultTokens.tokens, param.span.start, 'enumOrOptional');
			if (!nonConstant) {
				continue;
			}
			push(
				'parameterDefaultNotConstant',
				t('vba.diag.declarations.optionalParameterDefaultMustBeA', { name: param.name, label: nonConstant.label }),
				nonConstant.span,
			);
		}
	}
}

/** The intrinsic types a Const can have, whose Nothing is Invalid use of object. */
const CONST_VALUE_TYPES: ReadonlySet<string> = new Set([
	'byte', 'boolean', 'integer', 'long', 'longlong', 'longptr', 'currency', 'single', 'double', 'date', 'string',
]);


/**
 * The VBE's error for a Const whose value is Nothing, parentheses and all:
 * one of VBA's types refuses it as Invalid use of object, an untyped Const
 * as Invalid data type for constant, and a Variant one as Object variable or
 * With block variable not set (issue #1413, measured in Excel, Word,
 * PowerPoint and Access 16.0). Other types were not measured.
 */
function constNothingError(decl: VariableDeclNode, value: readonly VbaToken[]): string | undefined {
	const words = value.filter((tok) => tok.kind !== 'comment' && tok.rawText !== '(' && tok.rawText !== ')');
	if (words.length !== 1 || tokenText(words[0]) !== 'nothing') {
		return undefined;
	}
	const type = decl.asType?.trim().toLowerCase() ?? (decl.typeSuffix ? SUFFIX_CONST_TYPES[decl.typeSuffix] : undefined);
	if (type === undefined) {
		return t('vba.phrase.declarationsValues.invalidDataTypeForConstant');
	}
	if (type === 'variant') {
		return t('vba.vbeError.objectVariableOrWithBlockNotSet');
	}
	return CONST_VALUE_TYPES.has(type) ? t('vba.vbeError.invalidUseOfObject') : undefined;
}

/**
 * The value of a Const declaration must be a constant expression (MS-VBAL 5.2.4
 * / VBE "Constant expression required"). Flags a Const value that is provably
 * non-constant - a function/array call (`name(...)`), `New`, or `AddressOf` -
 * at module level and procedure-local (including nested blocks). Bare and
 * qualified identifiers (`OTHER_CONST`, `Module.CONST`, `MyEnum.Value`) are
 * left alone because they may reference constants, so this stays
 * no-false-positive. Literals, string concatenation, and arithmetic/grouping
 * are constant expressions and never flagged. VBA's functions that take no
 * argument, `Now`, `Date`, `Time`, `Timer` and `Rnd`, are calls without the
 * parentheses unless the module declares the name (issue #255, measured).
 */
export function checkNonConstantConstValues(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const declared = new Set<string>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			member.declarations.forEach((decl) => declared.add(decl.name.toLowerCase()));
		} else if (member.kind === 'Enum') {
			declared.add(member.name.toLowerCase());
			for (const item of member.members) {
				if (!isInactiveNode(activity, item)) {
					declared.add(item.name.toLowerCase());
				}
			}
		} else if ('name' in member && typeof member.name === 'string') {
			declared.add(member.name.toLowerCase());
		}
	}
	const inspectGroup = (group: VariableGroupNode, scopeDeclared: ReadonlySet<string>): void => {
		if (!group.isConst) {
			return;
		}
		for (const decl of group.declarations) {
			if (decl.defaultRaw === undefined || isInactiveNode(activity, decl)) {
				continue;
			}
			const valueTokens = valueTokensAfterEquals(source, decl.span);
			if (!valueTokens) {
				continue;
			}
			const nothing = constNothingError(decl, valueTokens.tokens);
			if (nothing) {
				const at = valueTokens.tokens.find((tok) => tokenText(tok) === 'nothing')!;
				push(
					'constValueNotConstant',
					t('vba.diag.declarations.constCannotBeNothingWhichIs', { name: decl.name, nothing }),
					{ start: decl.span.start + at.start, end: decl.span.start + at.end },
				);
				continue;
			}
			const nonConstant = nonConstantDefaultElement(valueTokens.tokens, decl.span.start, 'const')
				?? argumentlessFunction(valueTokens.tokens, decl.span.start, scopeDeclared);
			if (!nonConstant) {
				continue;
			}
			push(
				'constValueNotConstant',
				t('vba.diag.declarations.constValueMustBeAConstant', { name: decl.name, label: nonConstant.label }),
				nonConstant.span,
			);
		}
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspectGroup(member, declared);
			continue;
		}
		if (member.kind === 'Procedure') {
			const procDeclared = new Set(declared);
			for (const param of member.params) {
				procDeclared.add(param.name.toLowerCase());
			}
			forEachVariableGroup(member.body, (g) => {
				for (const d of g.declarations) {
					procDeclared.add(d.name.toLowerCase());
				}
			}, activity);
			forEachVariableGroup(member.body, (g) => inspectGroup(g, procDeclared), activity);
		}
	}
}

/** VBA's functions measured as refused in a Const without parentheses (issue #255). */
const ARGUMENTLESS_FUNCTIONS: ReadonlySet<string> = new Set(['now', 'date', 'time', 'timer', 'rnd']);

/** `Const K = Now`: a VBA function named without parentheses, which still calls it. */
function argumentlessFunction(
	toks: readonly VbaToken[],
	base: number,
	declared: ReadonlySet<string>,
): { label: string; span: Span } | undefined {
	for (let i = 0; i < toks.length; i++) {
		const word = tokenText(toks[i]);
		if (ARGUMENTLESS_FUNCTIONS.has(word) && !declared.has(word) && toks[i - 1]?.rawText !== '.') {
			return { label: t('vba.phrase.declarationsValues.runtimeVbaFunction', { name: toks[i].rawText }), span: { start: base + toks[i].start, end: base + toks[i].end } };
		}
	}
	return undefined;
}

/**
 * Enum member values must be constant expressions (MS-VBAL 5.2.3.4 / VBE
 * "Constant expression required"). Flags a member initializer that is provably
 * non-constant - a function/array call (`name(...)`), `New`, or `AddressOf`.
 * Bare and qualified identifiers stay quiet (they may be constants). Implicit
 * members (no `=`) are auto-numbered and never checked. No-false-positive by the
 * same gating as the Optional-default and Const rules.
 */
export function checkNonConstantEnumMemberValues(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	let stringConsts: Map<string, string | undefined> | undefined;
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Enum') {
			continue;
		}
		stringConsts ??= moduleStringConstants(source, mod, activity);
		for (const enumMember of member.members) {
			// Skip members in an inactive #If branch (the parser models Enum-body
			// directives, so the activity tracker resolves these by offset).
			if (enumMember.valueRaw === undefined || isInactiveNode(activity, enumMember)) {
				continue;
			}
			const valueTokens = valueTokensAfterEquals(source, enumMember.span);
			if (!valueTokens) {
				continue;
			}
			const nonConstant = nonConstantDefaultElement(valueTokens.tokens, enumMember.span.start, 'enumOrOptional');
			if (nonConstant) {
				push(
					'enumMemberNotConstant',
					t('vba.diag.declarations.enumMemberValueMustBeA', { name: enumMember.name, label: nonConstant.label }),
					nonConstant.span,
				);
				continue;
			}
			const text = constantStringValue(valueTokens.tokens, stringConsts);
			if (text !== undefined && stringIsNeverNumeric(text)) {
				push(
					'enumMemberTypeMismatch',
					t('vba.diag.declarations.enumMemberIsTheStringAnd', { name: enumMember.name, text }),
					valueTokens.span,
				);
			}
		}
	}
}

/**
 * The module's Consts whose value is a string: `Const S As String = "x"` or
 * one built from others with `&`. Keyed by lowercased name; a name declared
 * twice maps to undefined.
 */
function moduleStringConstants(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
): Map<string, string | undefined> {
	const out = new Map<string, string | undefined>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'VariableGroup' || !member.isConst) {
			continue;
		}
		for (const decl of member.declarations) {
			const tokens = decl.defaultRaw === undefined ? undefined : valueTokensAfterEquals(source, decl.span)?.tokens;
			const key = decl.name.toLowerCase();
			out.set(key, out.has(key) || !tokens ? undefined : constantStringValue(tokens, out));
		}
	}
	return out;
}

/**
 * A constant expression's value when it is a string: a literal, a Const that
 * is one, or those joined with `&`. Undefined for anything else.
 */
function constantStringValue(
	tokens: readonly VbaToken[],
	stringConsts: ReadonlyMap<string, string | undefined> | undefined,
): string | undefined {
	const parts = tokens.filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline');
	let out = '';
	for (let i = 0; i < parts.length; i++) {
		const tok = parts[i];
		if (i % 2 === 1) {
			if (tok.rawText !== '&') {
				return undefined;
			}
			continue;
		}
		if (tok.kind === 'stringLiteral') {
			out += tok.rawText.slice(1, -1).replace(/""/g, '"');
		} else if (tok.kind === 'identifier') {
			const value = stringConsts?.get(tok.rawText.toLowerCase());
			if (value === undefined) {
				return undefined;
			}
			out += value;
		} else {
			return undefined;
		}
	}
	return parts.length % 2 === 1 ? out : undefined;
}

/**
 * Whether no locale could read the string as a number: it has no digit and is
 * not a `&H`/`&O` literal. Measured in Excel 16.0 (issue #210): `"1"` and
 * `"&H10"` are Longs to VBA, and `"x"`, `""` and `"True"` are a Type mismatch,
 * though CLng("True") runs.
 */
function stringIsNeverNumeric(text: string): boolean {
	const trimmed = text.trim();
	return !/\d/.test(trimmed) && !trimmed.startsWith('&');
}

/**
 * Operator keywords (And, Or, Not, Mod, Xor, Eqv, Imp, Is, Like, TypeOf, plus
 * New/AddressOf) lex as `keyword` but are never callable names. They must be
 * excluded from the call heuristic below, otherwise a legal constant expression
 * like `6 And (3)` reads as a bogus call `And(...)`. New/AddressOf are still
 * flagged by the dedicated branch above this set's use.
 */
const OPERATOR_KEYWORD_WORDS = new Set(OPERATOR_IDENTIFIERS.map((word) => word.toLowerCase()));

/**
 * The intrinsic functions the VBE folds inside an Enum member value and an
 * Optional parameter default, where it refuses every call in a Const. Measured
 * one by one in Excel 16.0 (build 20326, 2026-09-26; issue #112): these
 * sixteen compile in both positions, while Asc, AscW, Chr, Val, Sqr, RGB,
 * Round, IIf, Hex, Oct, InStr, StrComp, CDec, DateSerial, Choose, Mid, Left,
 * UCase, Str, Trim, Format, Replace, String, Space, Now, Timer, Rnd and Array
 * are "Constant expression required" there too.
 */
const CONSTANT_FOLDED_INTRINSICS: ReadonlySet<string> = new Set([
	'len', 'lenb', 'abs', 'int', 'fix', 'sgn',
	'cint', 'clng', 'clnglng', 'clngptr', 'cbyte', 'cbool', 'cdbl', 'csng', 'ccur', 'cstr', 'cvar', 'cdate',
]);

function nonConstantDefaultElement(
	tokens: VbaToken[],
	baseOffset: number,
	position: 'const' | 'enumOrOptional',
): { label: string; span: Span } | undefined {
	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		const word = (tok.canonicalText ?? tok.rawText).toLowerCase();
		if (tok.kind === 'keyword' && (word === 'new' || word === 'addressof')) {
			return {
				label: `'${tok.rawText}'`,
				span: { start: baseOffset + tok.start, end: baseOffset + tokens[tokens.length - 1].end },
			};
		}
		const isName =
			tok.kind === 'identifier' || tok.kind === 'keyword' || tok.kind === 'bracketedIdentifier';
		const isOperatorKeyword = tok.kind === 'keyword' && OPERATOR_KEYWORD_WORDS.has(word);
		if (
			position === 'enumOrOptional'
			&& CONSTANT_FOLDED_INTRINSICS.has(word)
			&& tokens[i - 1]?.rawText !== '.'
		) {
			continue;
		}
		if (isName && !isOperatorKeyword && tokens[i + 1]?.rawText === '(') {
			const closeIndex = matchParenFrom(tokens, i + 1);
			const endTok = closeIndex >= 0 ? tokens[closeIndex] : tokens[i + 1];
			return {
				label: t('vba.phrase.declarationsValues.theCall', { name: tok.rawText }),
				span: { start: baseOffset + tok.start, end: baseOffset + endTok.end },
			};
		}
	}
	return undefined;
}

function parameterDefaultTokens(
	source: string,
	param: ParameterNode,
): { tokens: VbaToken[]; span: Span } | undefined {
	return valueTokensAfterEquals(source, param.span);
}

/**
 * Tokenizes the slice for `span`, finds the top-level `=`, and returns the
 * tokens after it (the value/default expression) plus their absolute span.
 * Shared by the Optional-default, Const, and Enum-member constant-expression
 * rules. Returns undefined when there is no top-level `=` or nothing follows it.
 */
function valueTokensAfterEquals(
	source: string,
	span: Span,
): { tokens: VbaToken[]; span: Span } | undefined {
	const toks = statementTokens(source, span);
	const eq = topLevelOperatorIndex(toks, '=');
	if (eq < 0 || eq + 1 >= toks.length) {
		return undefined;
	}
	const tokens = toks.slice(eq + 1);
	return {
		tokens,
		span: spanForTokens(tokens, span.start),
	};
}

function parameterDefaultIncompatibilityReason(
	param: ParameterNode,
	actual: InferredArgumentType,
	objectType: ReturnType<typeof createObjectAssignmentTypeResolver>,
): string | undefined {
	if (param.isArray && isKnownScalarDefaultType(actual.type)) {
		return t('vba.phrase.declarationsValues.optionalArrayDefaultScalar');
	}
	const expectedRaw = param.asType;
	if (!expectedRaw) {
		return undefined;
	}
	const reason = incompatibilityReason(expectedRaw, actual);
	if (!reason || !/string literal/i.test(actual.label)) {
		return undefined;
	}
	// An object parameter takes any constant default: `Optional c As
	// Collection = 5`, `= "a"`, `= True` and `= Null` compile, and a call
	// that leaves the argument out runs (measured in Excel 16.0). Asked last,
	// as resolving the type can read the project's metadata.
	if (objectType(expectedRaw)) {
		return undefined;
	}
	return t('vba.vbeError.compileErrorWithDetailSentence', { error: t('vba.vbeError.typeMismatch') });
}

function parameterDefaultExpectedLabel(param: ParameterNode): string {
	const base = param.asType ?? 'Variant';
	return param.isArray ? `${base}()` : base;
}

function isKnownScalarDefaultType(type: string | undefined): boolean {
	const normalized = normalizeType(type);
	return !!normalized && isKnownScalarType(normalized);
}

/**
 * Rule: an `Option` statement may not follow a procedure.
 *
 * Only a procedure closes the window. Measured in Excel 16.0 (build 20326,
 * 2026-09-26): each of Option Explicit, Base, Compare and Private Module
 * compiles after a Const, a module variable, a Type, an Enum, a Declare and a
 * Deftype statement (issue #113 opened with `DefLng A-Z` above
 * `Option Explicit`), and is refused only after `End Sub` / `End Function`
 * with "Only comments may appear after End Sub, End Function, or End
 * Property". The rule used to treat every declaration as closing the window.
 */
export function checkOptionPlacement(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	// Procedures that precede the Option under test AND could be compiled
	// beside it: a procedure in the other arm of a chain closes no window,
	// because only one arm is ever built (issues/58).
	const proceduresAbove: Span[] = [];
	// `Option Base` alone has a second closer: a module-level array already
	// dimensioned above it ("Array already dimensioned", measured 2026-09-26).
	const arraysAbove: Span[] = [];
	const compiledWith = (priors: readonly Span[], member: Span): boolean =>
		priors.some((prior) => !activity?.mutuallyExclusive(prior, member));
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Option') {
			if (compiledWith(proceduresAbove, member.span)) {
				push(
					'optionAfterDeclaration',
					t('vba.diag.declarations.optionStatementsMustAppearBeforeThe'),
					firstTokenSpan(source, member.span),
				);
			} else if (/^base\b/i.test(member.optionText.trim()) && compiledWith(arraysAbove, member.span)) {
				push(
					'optionAfterDeclaration',
					t('vba.diag.declarations.optionBaseMustComeBeforeAny'),
					firstTokenSpan(source, member.span),
				);
			}
			continue;
		}
		if (member.kind === 'Procedure') {
			proceduresAbove.push(member.span);
		} else if (member.kind === 'VariableGroup' && member.declarations.some((decl) => decl.isArray)) {
			arraysAbove.push(member.span);
		}
	}
}

/**
 * Rule: a user-defined Type must declare at least one member. VBE rejects an
 * empty Type with "User-defined type without members not allowed" (MS-VBAL
 * 5.2.3.3; oracle-verified `empty_type_block_compile`). A Type whose only fields
 * sit in an inactive `#If` branch is also empty at compile time; an unknown
 * branch keeps the field active, so the block stays quiet (no false positive).
 * Unclosed Type blocks are left to the missing-`End Type` parse diagnostic.
 */
export function checkEmptyType(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Type' || !member.closed) {
			continue;
		}
		if (member.fields.some((field) => !isInactiveNode(activity, field))) {
			continue;
		}
		push(
			'emptyType',
			t('vba.diag.declarations.typeMustDeclareAtLeastOne', { name: member.name }),
			member.nameSpan ?? member.span,
		);
	}
}

/**
 * Rule: a module may declare each Option only once. VBE rejects a repeated
 * Option statement with "Duplicate Option statement" (MS-VBAL 5.2.1;
 * oracle-verified `duplicate_option_explicit_compile`). Keyed by Option category
 * (Explicit / Compare / Base / Private), so two `Option Compare` collide even
 * with different arguments, while distinct Options never do.
 */
export function checkDuplicateOptions(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	// Two Options in different arms of one `#If` chain are alternatives, so
	// only the arm matters, not whether the branch can be decided. Skipping
	// every undecidable branch went blind to a real repeat inside one arm.
	const options = [...activeModuleMembers(mod, activity)].filter((m) => m.kind === 'Option');
	reportRepeatedKeys(options, activity, {
		keyOf: (member) => {
			if (activity?.isInactive(member.span)) {
				return undefined;
			}
			const category = optionCategory(member).toLowerCase();
			return category || undefined;
		},
		spanOf: (member) => member.span,
		report: (repeat) => push(
			'duplicateOption',
			t('vba.diag.declarations.duplicateOptionStatementOnlyOneOption', { arg: optionCategory(repeat) }),
			firstTokenSpan(source, repeat.span),
		),
	});
}

/** The word after `Option`, which is what may appear at most once. */
function optionCategory(member: { optionText: string }): string {
	return member.optionText.trim().split(/\s+/)[0] ?? '';
}

/**
 * Rule: an Option statement names one of the four directives VBA has, takes the
 * argument that one takes, and ends there. The parser kept whatever followed
 * `Option` without reading it, so `Option Explicit()` analyzed clean while the
 * module would not compile (issue #74).
 *
 * Every message below is the live VBE's own wording, read off the compile
 * dialog for each malformed form (Excel oracle probes, 2026-09-13):
 *
 *   Option                   Expected: Base or Compare or Explicit or Private
 *   Option Nonsense          Expected: Base or Compare or Explicit or Private
 *   Option Explicit()        Expected: end of statement
 *   Option Explicit Foo      Expected: end of statement
 *   Option Base              Expected: 0 or 1
 *   Option Base 2            Expected: 0 or 1
 *   Option Base 1 Extra      Expected: end of statement
 *   Option Compare Sideways  Expected: Text or Binary
 *   Option Private           Expected: Module
 *
 * `Option Compare Database` is the one the host decides. Access writes it into
 * every module it creates, and Excel refuses it with the same "Text or Binary"
 * as any other unknown argument, so it is reported only where the project names
 * a host that is not Access. A file no project claims names no host and is left
 * alone, the way issue #73 left a loose module's kind alone.
 */
export function checkOptionStatementForm(
	source: string,
	mod: ModuleNode,
	opts: AnalyzeModuleOptions,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const host = opts.host?.toLowerCase();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Option') {
			continue;
		}
		// A trailing comment is not trailing junk, and a line continuation is
		// trivia the lexer already attached to the token that follows it.
		const toks = statementTokens(source, member.span);
		const report = (index: number, message: string): void => {
			const tok = toks[index];
			push(
				'invalidOptionStatement',
				message,
				tok ? absoluteSpan(member.span, tok) : firstTokenSpan(source, member.span),
			);
		};
		/** True when the statement ends where the directive's form says it should. */
		const endsHere = (index: number, form: string): boolean => {
			if (toks.length > index) {
				report(index, t('vba.diag.declarations.isCompleteHereVbaExpectsThe', { form }));
				return false;
			}
			return true;
		};
		const argument = (index: number): string | undefined => (
			toks[index] ? tokenText(toks[index]) : undefined
		);
		// toks[0] is `Option` itself; the directive it names follows it.
		const directive = argument(1);
		if (directive === undefined) {
			report(0, t('vba.diag.declarations.optionNamesNoDirectiveVbaExpects'));
			continue;
		}
		switch (directive) {
			case 'explicit':
				endsHere(2, 'Option Explicit');
				break;
			case 'base': {
				const arg = argument(2);
				if (arg !== '0' && arg !== '1') {
					report(arg === undefined ? 1 : 2, t('vba.diag.declarations.optionBaseTakes0Or1'));
					break;
				}
				endsHere(3, 'Option Base');
				break;
			}
			case 'compare': {
				const arg = argument(2);
				if (arg === 'database') {
					if (host !== undefined && host !== 'access') {
						report(2, t('vba.diag.declarations.optionCompareDatabaseIsAnAccess'));
						break;
					}
				} else if (arg !== 'binary' && arg !== 'text') {
					report(arg === undefined ? 1 : 2, t('vba.diag.declarations.optionCompareTakesBinaryOrText'));
					break;
				}
				endsHere(3, 'Option Compare');
				break;
			}
			case 'private':
				if (argument(2) === 'module' && isObjectModuleKind(opts.moduleKind)) {
					// Measured in Excel 16.0 (issue #124): "Option Private Module
					// not permitted in an object module".
					report(2, t('vba.diag.declarations.optionPrivateModuleIsNotPermitted'));
					break;
				}
				if (argument(2) !== 'module') {
					report(
						argument(2) === undefined ? 1 : 2,
						t('vba.diag.declarations.optionPrivateIsWrittenOptionPrivate'),
					);
					break;
				}
				endsHere(3, 'Option Private Module');
				break;
			default:
				report(
					1,
					t('vba.diag.declarations.optionIsNotAnOptionStatement', { arg: toks[1].canonicalText ?? toks[1].rawText }),
				);
				break;
		}
	}
}
