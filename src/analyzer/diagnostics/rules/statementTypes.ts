// Rule family: statements the VBE refuses by their form or by the type of
// what they name (issue #213); statementForms.ts holds the #125 family.
// Each verdict is a full project compile in 64-bit Excel 16.0 (build 20326,
// 2026-09-30):
//
//  - for-variable-in-use: a For or For Each inside another on the same
//    control variable, "For control variable already in use".
//  - for-counter-type: a For counter that is a String, Boolean, object or
//    user-defined type, "Type mismatch". Variant, Date and the numbers take.
//  - for-each-source-type: For Each over an array of a user-defined type or
//    of fixed-length strings, fixed or dynamic.
//  - statement-before-first-case: a statement or label between Select Case
//    and its first Case; a comment is fine.
//  - return-with-value: `Return 5`, "Syntax error". A bare Return is GoSub's.
//  - with-scalar-target: With on a number, a string or a scalar variable,
//    "With object must be user-defined type, Object, or Variant".
//  - set-requires-object: Set of a user-defined type variable.
//  - paramarray-passing-mode: ByVal or ByRef on a ParamArray, "Expected:
//    identifier".
//  - udt-value-mismatch and udt-variant-coercion: a user-defined type where
//    a single value is needed, and one handed to a Variant.
//
// Issue #216, measured the same way:
//
//  - const-value-not-constant and array-bound-not-constant: a Const value or
//    a Dim bound that names a variable, "Constant expression required".
//    ReDim takes one.
//  - variable-required: a Const as a For counter or a Mid target, "Variable
//    required - can't assign to this expression".
//  - type-suffix-mismatch: `n% = 2` with n As Long, "Type-declaration
//    character does not match declared data type". The suffix of the
//    declared type is fine.
//  - named-argument-not-allowed: InStr, Len, StrComp, Abs, Int, Fix, Sgn and
//    the C-conversions but CDec take no named arguments, "Syntax error".
//
// Issue #253, measured the same way:
//
//  - lset-type-mismatch: LSet between two different user-defined types,
//    either of which holds a variable-length String, a dynamic array, an
//    object or a Variant, "Type mismatch". Two Types of fixed-size
//    members, and two values of one Type, take it.
//  - udt-variant-coercion: a user-defined type passed to a method of a
//    Collection, an Object or a Variant, `c.Add t`, `o.Add t`.
//
// Issue #1417, measured in Excel, Word, PowerPoint and Access 16.0 (build
// 20430, 2026-10-22):
//
//  - for-bound-array: an array variable, fixed or dynamic and in parentheses
//    or not, as a For start, end or Step value, "Type mismatch", whatever the
//    counter's type. An element, UBound(a) and a Variant that is not declared
//    as an array take.
//
// Issue #1412, measured the same way (2026-10-23):
//
//  - redim-bound-array: an array variable as a ReDim bound, lower or upper,
//    in parentheses or not, with Preserve or not, in any dimension, "Type
//    mismatch". An element, UBound(a) and a Variant take.
//
// Measured in Excel, Word, PowerPoint and Access 16.0 (build 20527,
// 2026-11-15) through the VBE oracle:
//
//  - statement-operand-type: a statement handed a variable of a type it
//    refuses. Line Input # and the Mid statement write into a String or a
//    Variant, and anything else, a whole array included, is "Type
//    mismatch". Load and Unload take an object or a Variant, and a
//    literal, a scalar, a user-defined type or a whole array is "Type
//    mismatch". Get and Put refuse what is known to be an object and a
//    user-defined type holding one at any depth, and Put refuses Nothing,
//    "Can not Get or Put an object reference variable or a variable of
//    user-defined type containing an object reference"; a whole array of
//    objects takes.

import { uncheckedAggregateOperators } from './typeMembers';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ExprNode, ModuleNode, ProcedureNode, Span } from '../../parser/nodes';
import { statementOperandRoots } from '../statementOperands';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import type { ProjectTypeName } from '../../completion/typeCompletion';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { defTypeOf, isKnownScalarType, normalizeType, sourceIdentifierBinding } from '../typeInference';
import { resolveRuntimeFunction, resolveVbaLibraryQualifier } from '../../runtime/vbaRuntime';
import { resolveHostEnum } from '../../host/hostModel';
import { fieldChain, isFixedArrayField, moduleTypes, variableRoot, type ModuleTypes } from '../typeFields';
import {
	absoluteSpan,
	activeModuleMembers,
	isInactiveNode,
	matchParenFrom,
	rawExpressionTokens,
	conditionAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';

/** What a variable holds, as far as these rules care. */
type Category = 'variant' | 'number' | 'date' | 'string' | 'boolean' | 'object' | 'udt' | 'class';

const NUMBER_TYPES = new Set(['byte', 'integer', 'long', 'longlong', 'longptr', 'currency', 'single', 'double', 'decimal']);

/** Words that join two operands, so a user-defined type beside one is used as a value. */
const OPERATOR_WORDS = new Set(['and', 'or', 'xor', 'eqv', 'imp', 'mod', 'like', 'not', 'is']);

interface Context {
	source: string;
	symbols: ReturnType<typeof buildModuleSymbols>;
	projectVisibleSymbols: readonly VbaSymbol[] | undefined;
	activity: ConditionalActivityTracker | undefined;
	push: PushFn;
	udts: ReadonlySet<string>;
	enums: ReadonlySet<string>;
	/** Whether an untyped variable is a Variant, which a Deftype line changes. */
	untypedIsVariant: boolean;
	/** The Types this module declares, with their fields. */
	types: ModuleTypes;
	/** The project's class, document and UserForm names. */
	classes: ReadonlySet<string>;
	/** Whether each module Type holds an object, as far as it has been read. */
	holdsObject: Map<string, boolean | undefined>;
	/** First variable-size member of each module Type, memoized to break UDT cycles/DAGs. */
	variableSize: Map<string, string | undefined>;
	/** The Types and Enums this module declares, lowercased. */
	ownTypes: ReadonlySet<string>;
}

export function checkStatementTypes(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	projectTypes: readonly ProjectTypeName[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	const udts = new Set<string>();
	const enums = new Set<string>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Type') {
			udts.add(member.name.toLowerCase());
		} else if (member.kind === 'Enum') {
			enums.add(member.name.toLowerCase());
		}
	}
	const ownTypes = new Set([...udts, ...enums]);
	const classes = new Set<string>();
	for (const type of projectTypes ?? []) {
		if (type.kind === 'userType') {
			udts.add(type.name.toLowerCase());
		} else if (type.kind === 'enum') {
			enums.add(type.name.toLowerCase());
		} else {
			classes.add(type.name.toLowerCase());
		}
	}
	const ctx: Context = {
		source,
		symbols,
		projectVisibleSymbols,
		activity,
		push,
		udts,
		enums,
		untypedIsVariant: !/^[ \t]*Def(?:Bool|Byte|Int|Lng|LngLng|LngPtr|Cur|Sng|Dbl|Dec|Date|Str|Obj|Var)\b/im.test(source),
		types: moduleTypes(source, mod, activity),
		classes,
		holdsObject: new Map(),
		variableSize: new Map(),
		ownTypes,
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind === 'VariableGroup') {
			checkDeclarationGroup(ctx, undefined, member);
		}
		if (member.kind === 'Procedure' || member.kind === 'Declare') {
			for (const param of member.params) {
				if (param.paramArray && (param.byVal || param.byRef)) {
					push(
						'paramArrayPassingMode',
						`A ParamArray is always passed ByRef, and takes neither ByVal nor ByRef: '${param.name}'. This is a VBE compile error: Expected: identifier.`,
						param.nameSpan ?? param.span,
					);
				}
			}
		}
		if (member.kind === 'Procedure') {
			const procSym = procedureSymbolFor(symbols, member);
			walkBody(ctx, member, procSym, member.body, []);
		}
	}
}

/** The single variable a bare name binds to, or undefined. */
function variableNamed(ctx: Context, procSym: VbaSymbol | undefined, name: string): VbaSymbol | undefined {
	const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'expression');
	if (binding.scope === 'unresolved' || binding.scope === 'ambiguous' || binding.definitions.length !== 1) {
		return undefined;
	}
	const [definition] = binding.definitions;
	return definition.kind === 'localVariable' || definition.kind === 'moduleVariable' || definition.kind === 'parameter'
		? definition
		: undefined;
}

/**
 * The type a Function of the module or project returns, where it returns no
 * array and its type is known: its As clause, or Variant for one of this
 * module with none when no Deftype line could type it. Another module's
 * Function with no As clause is left unknown, since a Deftype line there may
 * type it.
 */
function functionReturnTypeNamed(ctx: Context, procSym: VbaSymbol | undefined, name: string): string | undefined {
	const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'expression');
	if (binding.scope === 'unresolved' || binding.scope === 'ambiguous' || binding.definitions.length !== 1) {
		return undefined;
	}
	const [definition] = binding.definitions;
	if (definition.kind !== 'function' || definition.isArray) {
		return undefined;
	}
	return definition.asType
		?? (ctx.untypedIsVariant && definition.moduleName === ctx.symbols.moduleName ? 'Variant' : undefined);
}

/** The scalar type a Function of the module or project returns, when the name is one. */
function scalarFunctionNamed(ctx: Context, procSym: VbaSymbol | undefined, name: string): string | undefined {
	const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'expression');
	// VBA's own `CStr(1)`, where no name of the project hides it (issue #612,
	// measured in Excel 16.0).
	if (binding.scope === 'unresolved') {
		const runtime = resolveRuntimeFunction(name);
		const type = runtime?.kind === 'function' ? normalizeType(runtime.returns) : undefined;
		return type && type !== 'variant' && isKnownScalarType(type) ? runtime!.returns : undefined;
	}
	if (binding.scope === 'ambiguous' || binding.definitions.length !== 1) {
		return undefined;
	}
	const [definition] = binding.definitions;
	const type = normalizeType(definition.asType);
	return (definition.kind === 'function' || (definition.kind === 'declare' && definition.declareKind === 'Function'))
		&& !definition.isArray && type && type !== 'variant' && type !== 'object' && isKnownScalarType(type)
		? definition.asType
		: undefined;
}

function category(ctx: Context, symbol: VbaSymbol | undefined): Category | undefined {
	if (!symbol || symbol.isArray) {
		return undefined;
	}
	const type = normalizeType(symbol.asType);
	if (!type) {
		return ctx.untypedIsVariant ? 'variant' : undefined;
	}
	if (type === 'variant') {
		return 'variant';
	}
	const bareType = type.includes('.') ? type.slice(type.lastIndexOf('.') + 1) : type;
	if (
		NUMBER_TYPES.has(type)
		|| ctx.enums.has(type)
		|| ctx.enums.has(bareType)
		|| resolveVbaLibraryQualifier(bareType)?.constants !== undefined
		|| resolveHostEnum(symbol.asType ?? type) !== undefined
	) {
		return 'number';
	}
	if (type === 'date' || type === 'string' || type === 'boolean' || type === 'object') {
		return type;
	}
	if (ctx.udts.has(type)) {
		return 'udt';
	}
	// A name no scalar type or Enum claims is a class: Collection, Range, a
	// class module.
	return isKnownScalarType(type) ? undefined : 'class';
}

function walkBody(
	ctx: Context,
	member: ProcedureNode,
	procSym: VbaSymbol | undefined,
	body: readonly BodyNode[],
	counters: readonly string[],
): void {
	for (const node of body) {
		if (isInactiveNode(ctx.activity, node)) {
			continue;
		}
		let inner = counters;
		switch (node.kind) {
			case 'VariableGroup':
				checkDeclarationGroup(ctx, procSym, node);
				break;
			case 'ForBlock':
				inner = checkFor(ctx, procSym, node, counters);
				break;
			case 'SelectBlock':
				checkSelectHead(ctx, node.body);
				break;
			case 'WithBlock':
				checkWithTarget(ctx, procSym, node.span);
				break;
			case 'IfBlock':
				for (const branch of node.branches) {
					checkCondition(ctx, procSym, branch.conditionRaw, branch.headerSpan);
				}
				break;
			case 'Statement':
			case 'Assignment':
			case 'Call':
				if (node.kind === 'Statement') {
					checkRedimBounds(ctx, procSym, node);
				}
				// A single-line If's branches are statements of their own, and
				// its condition is read up to Then.
				for (const span of conditionAndBranchSpans(ctx.source, node)) {
					checkStatement(ctx, procSym, span);
				}
				break;
			default:
				break;
		}
		if ('body' in node && Array.isArray((node as { body?: unknown }).body)) {
			walkBody(ctx, member, procSym, (node as { body: BodyNode[] }).body, inner);
		}
	}
}

/** The name of the array variable `expr` is, bare or in parentheses, or undefined. */
function arrayVariableValue(ctx: Context, procSym: VbaSymbol | undefined, expr: ExprNode): string | undefined {
	let value = expr;
	while (value.exprKind === 'ParenExpr') {
		value = value.inner;
	}
	return value.exprKind === 'IdentifierExpr' && variableNamed(ctx, procSym, value.name)?.isArray ? value.name : undefined;
}

/** `ReDim d(a)`, `ReDim d(1 To (a))`: an array variable as a bound (issue #1412). */
function checkRedimBounds(ctx: Context, procSym: VbaSymbol | undefined, node: Extract<BodyNode, { kind: 'Statement' }>): void {
	if (node.singleLineIfBranches?.length || !/^\s*(?:\d+\s+)?ReDim\b/i.test(node.raw)) {
		return;
	}
	for (const bound of statementOperandRoots(node)) {
		const array = arrayVariableValue(ctx, procSym, bound);
		if (array) {
			ctx.push(
				'redimBoundArray',
				`'${array}' is an array, and a ReDim bound must be a single number. This is a VBE compile error: Type mismatch.`,
				bound.span,
			);
		}
	}
}

function checkFor(
	ctx: Context,
	procSym: VbaSymbol | undefined,
	node: Extract<BodyNode, { kind: 'ForBlock' }>,
	counters: readonly string[],
): readonly string[] {
	const name = node.controlVariable?.trim();
	if (!name || !/^[\p{L}_][\p{L}\p{N}_]*$/u.test(name) || !node.controlVariableSpan) {
		return counters;
	}
	const key = name.toLowerCase();
	if (isConstantName(ctx, procSym, name)) {
		variableRequired(ctx, name, node.controlVariableSpan);
	}
	if (counters.includes(key)) {
		ctx.push(
			'forVariableInUse',
			`'${name}' is already the control variable of an enclosing For. This is a VBE compile error: For control variable already in use.`,
			node.controlVariableSpan,
		);
	}
	const variable = variableNamed(ctx, procSym, name);
	for (const bound of node.boundExpressions ?? []) {
		const array = arrayVariableValue(ctx, procSym, bound);
		if (array) {
			ctx.push(
				'forBoundArray',
				`'${array}' is an array, and a For start, end or Step value must be a single value. This is a VBE compile error: Type mismatch.`,
				bound.span,
			);
		}
	}
	if (!node.each) {
		const kind = category(ctx, variable);
		if (variable?.isArray) {
			ctx.push(
				'forCounterType',
				`A For counter must be a number, a Date or a Variant, and '${name}' is an array. This is a VBE compile error: Type mismatch.`,
				node.controlVariableSpan,
			);
		} else if (kind === 'string' || kind === 'boolean' || kind === 'object' || kind === 'udt' || kind === 'class') {
			ctx.push(
				'forCounterType',
				`A For counter must be a number, a Date or a Variant, and '${name}' is declared As ${variable!.asType}. This is a VBE compile error: Type mismatch.`,
				node.controlVariableSpan,
			);
		}
	} else if (node.sourceExpression && node.sourceExpressionSpan) {
		const sourceTokens = rawExpressionTokens(node.sourceExpression);
		const sourceName = sourceTokens.length === 1 ? tokenName(sourceTokens[0]) : undefined;
		const array = sourceName ? variableNamed(ctx, procSym, sourceName) : undefined;
		const element = normalizeType(array?.asType);
		if (array?.isArray && (array.fixedLength !== undefined || (element !== undefined && ctx.udts.has(element)))) {
			ctx.push(
				'forEachSourceType',
				`For Each cannot walk '${sourceName}', an array of ${array.fixedLength !== undefined ? 'fixed-length strings' : `the user-defined type ${array.asType}`}. This is a VBE compile error: For Each may not be used on array of user-defined type or fixed-length strings.`,
				node.sourceExpressionSpan,
			);
		}
	}
	return [...counters, key];
}

/** A statement or label between `Select Case` and its first `Case`. */
function checkSelectHead(ctx: Context, body: readonly BodyNode[]): void {
	for (const node of body) {
		if (isInactiveNode(ctx.activity, node) || node.kind === 'ConditionalDirective') {
			continue;
		}
		const toks = statementTokens(ctx.source, node.span);
		if (toks.length === 0) {
			continue;
		}
		if (tokenText(toks[0]) === 'case') {
			return;
		}
		ctx.push(
			'statementBeforeFirstCase',
			'Nothing but comments may come between Select Case and its first Case. This is a VBE compile error: Statements and labels invalid between Select Case and first Case.',
			{ start: node.span.start + toks[0].start, end: node.span.start + toks[toks.length - 1].end },
		);
		return;
	}
}

/** The `With` line's tokens, up to the end of that physical line. */
function headerTokens(source: string, span: Span): VbaToken[] {
	const lineEnd = source.slice(span.start, span.end).search(/\r|\n/);
	const toks = statementTokens(source, lineEnd < 0 ? span : { start: span.start, end: span.start + lineEnd });
	const end = toks.findIndex((tok) => tok.kind === 'comment' || tok.kind === 'colon');
	return end < 0 ? toks : toks.slice(0, end);
}

function checkWithTarget(ctx: Context, procSym: VbaSymbol | undefined, span: Span): void {
	const toks = headerTokens(ctx.source, span);
	if (tokenText(toks[0]) !== 'with') {
		return;
	}
	// `With a(1)` on an array of Long, `With TakeL(1)` on a Function that
	// returns one (issue #325, measured in Excel 16.0).
	if (toks.length > 3 && toks[2].rawText === '(' && matchParenFrom(toks, 2) === toks.length - 1 && tokenName(toks[1])) {
		const name = toks[1].rawText;
		const array = variableNamed(ctx, procSym, name);
		const element = array?.isArray ? category(ctx, { ...array, isArray: false }) : undefined;
		const fn = array ? undefined : scalarFunctionNamed(ctx, procSym, name);
		if (element === 'number' || element === 'string' || element === 'boolean' || element === 'date' || fn) {
			ctx.push(
				'withScalarTarget',
				`With needs an object, a user-defined type or a Variant, and '${toks.slice(1).map((tok) => tok.rawText).join('')}' is ${fn ? `a ${fn}, what the Function returns` : 'an element of a scalar array'}. This is a VBE compile error: With object must be user-defined type, Object, or Variant.`,
				{ start: span.start + toks[1].start, end: span.start + toks[toks.length - 1].end },
			);
		}
		return;
	}
	if (toks.length !== 2) {
		return;
	}
	const target = toks[1];
	const targetWord = tokenText(target);
	const literal = target.kind === 'stringLiteral' || target.kind === 'integerLiteral' || target.kind === 'floatLiteral' || target.kind === 'dateLiteral' || targetWord === 'true' || targetWord === 'false';
	const name = literal ? undefined : tokenName(target);
	const variable = name ? variableNamed(ctx, procSym, name) : undefined;
	const kind = variable ? category(ctx, variable) : undefined;
	if (literal || variable?.isArray || kind === 'number' || kind === 'string' || kind === 'boolean' || kind === 'date') {
		ctx.push(
			'withScalarTarget',
			`With needs an object, a user-defined type or a Variant, and '${target.rawText}' is ${literal ? 'a literal' : variable?.isArray ? 'an array' : 'a scalar'}. This is a VBE compile error: With object must be user-defined type, Object, or Variant.`,
			absoluteSpan(span, target),
		);
	}
}

function checkCondition(ctx: Context, procSym: VbaSymbol | undefined, conditionRaw: string | undefined, headerSpan: Span): void {
	const toks = conditionRaw ? rawExpressionTokens(conditionRaw) : [];
	const name = toks.length === 1 ? tokenName(toks[0]) : undefined;
	if (name && category(ctx, variableNamed(ctx, procSym, name)) === 'udt') {
		const at = ctx.source.indexOf(conditionRaw!.trim(), headerSpan.start);
		udtMismatch(ctx, name, at < 0 ? headerSpan : { start: at, end: at + name.length });
	}
}

function udtMismatch(ctx: Context, name: string, span: Span): void {
	ctx.push(
		'udtValueMismatch',
		`'${name}' is a user-defined type, which cannot be used as a single value here. This is a VBE compile error: Type mismatch.`,
		span,
	);
}

function udtCoercion(ctx: Context, name: string, span: Span): void {
	ctx.push(
		'udtVariantCoercion',
		`'${name}' is a user-defined type, and a Variant cannot hold one declared in a standard module or a private class. This is a VBE compile error: Only user-defined types defined in public object modules can be coerced to or from a variant or passed to late-bound functions.`,
		span,
	);
}

function checkStatement(ctx: Context, procSym: VbaSymbol | undefined, span: Span): void {
	const toks = statementTokensAfterLeadingLabel(ctx.source, span);
	if (toks.length === 0) {
		return;
	}
	checkTypeSuffixes(ctx, procSym, toks, span);
	checkNamedArguments(ctx, procSym, toks, span);
	checkMidTarget(ctx, procSym, toks, span);
	checkOperandTypes(ctx, procSym, toks, span);
	const first = tokenText(toks[0]);
	if (first === 'return' && toks.length > 1 && toks[1].kind !== 'colon') {
		ctx.push(
			'returnWithValue',
			'Return takes no value in VBA: it goes back from a GoSub. Assign the function name instead. This is a VBE compile error: Syntax error.',
			{ start: span.start + toks[0].start, end: span.start + toks[toks.length - 1].end },
		);
		return;
	}
	const udtAt = (i: number): string | undefined => {
		const tok = toks[i];
		const name = tok ? tokenName(tok) : undefined;
		if (!name || toks[i - 1]?.rawText === '.' || toks[i + 1]?.rawText === '.' || toks[i + 1]?.rawText === '(') {
			return undefined;
		}
		return category(ctx, variableNamed(ctx, procSym, name)) === 'udt' ? name : undefined;
	};
	const at = (i: number): Span => absoluteSpan(span, toks[i]);

	if (first === 'set') {
		// Me always names this object: it can be a value, and a Let reaches its
		// default member, but nothing can Set it (measured in Excel 16.0). A
		// standard module has no Me, which me-outside-object-module reports.
		if (tokenText(toks[1]) === 'me' && toks[2]?.rawText === '=' && ctx.symbols.moduleKind !== 'standard') {
			ctx.push(
				'invalidAssignmentTarget',
				`'Me' always refers to this object and cannot be Set to another. This is a VBE compile error: Invalid use of Me keyword.`,
				at(1),
			);
			return;
		}
		const name = udtAt(1);
		if (name && toks[2]?.rawText === '=') {
			ctx.push(
				'setRequiresObject',
				`'${name}' is a user-defined type, not an object, so Set cannot assign it. This is a VBE compile error: Object required.`,
				at(1),
			);
		}
		return;
	}
	if (first === 'debug' && toks[1]?.rawText === '.' && tokenText(toks[2]) === 'print') {
		// The open parentheses around each token, by whether they hold the
		// arguments of a call. A Type is a value to Print, and so inside
		// grouping parentheses and as an array index, but an argument passes
		// by reference: `Debug.Print Len(t)`, `LenB(t)` and a user Function
		// taking the Type compile (measured in Excel 16.0). The innermost call
		// or index decides, with grouping between them transparent: in
		// `Len(a(t))` the Type is an index, `Len((t))` compiles. Through a
		// variable, `rec.a(t)` indexes a field and `c.Item(t)` coerces the Type
		// to a Variant, each refused; a module name or a project class's
		// variable before the dot may name a procedure that takes the Type.
		const throughValue = (dot: number): boolean => {
			const qualifier = toks[dot - 1] ? tokenName(toks[dot - 1]) : undefined;
			const variable = qualifier !== undefined && toks[dot - 2]?.rawText !== '.' ? variableNamed(ctx, procSym, qualifier) : undefined;
			return variable !== undefined && !ctx.classes.has((normalizeType(variable.asType) ?? '').replace(/^.*\./, ''));
		};
		const opens: Array<'call' | 'index' | 'group'> = [];
		for (let i = 3; i < toks.length; i++) {
			const raw = toks[i].rawText;
			if (raw === '(') {
				const before = toks[i - 1];
				const callee = i - 1 > 2 && before !== undefined ? tokenName(before) : undefined;
				const qualified = toks[i - 2]?.rawText === '.';
				opens.push(before?.rawText === ')' ? 'call'
					: callee === undefined ? 'group'
						: (qualified ? throughValue(i - 2) : variableNamed(ctx, procSym, callee)?.isArray) ? 'index' : 'call');
				continue;
			}
			if (raw === ')') {
				opens.pop();
				continue;
			}
			const name = udtAt(i);
			if (name && [...opens].reverse().find((open) => open !== 'group') !== 'call' && isArgumentBoundary(toks[i - 1]) && isArgumentBoundary(toks[i + 1])) {
				udtMismatch(ctx, name, at(i));
			}
		}
	}
	// `LSet n = 5` on a Long, `RSet a = b` on a Type (issue #451, measured
	// in Excel 16.0). LSet takes a String or a Type, and runs on a Variant;
	// RSet takes a String or a Variant only.
	if ((first === 'lset' || first === 'rset') && toks[2]?.rawText === '=') {
		const target = variableNamed(ctx, procSym, tokenName(toks[1]) ?? '');
		const kind = category(ctx, target);
		const refused = kind === 'number' || kind === 'boolean' || kind === 'date' || (first === 'rset' && kind === 'udt');
		if (target && refused && !target.isArray) {
			ctx.push(
				'lsetTypeMismatch',
				`'${toks[1].rawText}' is ${/^[aeiou]/i.test(target.asType ?? '') ? 'an' : 'a'} ${target.asType}, which ${toks[0].rawText} cannot fill. This is a VBE compile error: ${first === 'lset' ? 'LSet allowed only on strings and user-defined types' : 'RSet allowed only on strings'}.`,
				{ start: span.start + toks[0].start, end: span.start + toks[1].end },
			);
			return;
		}
	}
	if (first === 'lset' && toks.length === 4 && toks[2].rawText === '=') {
		checkLSet(ctx, procSym, toks, span);
		return;
	}
	checkMethodArguments(ctx, procSym, toks, span);
	if (first === 'msgbox') {
		const start = toks[1]?.rawText === '(' ? 2 : 1;
		const name = udtAt(start);
		if (name && isArgumentBoundary(toks[start + 1])) {
			udtCoercion(ctx, name, at(start));
		}
		return;
	}

	// `a = b`: the target and the value's kinds, when each is a bare name or a
	// literal.
	const eq = first === 'let' ? 2 : 1;
	if (toks[eq]?.rawText === '=' && toks.length === eq + 2 && tokenName(toks[eq - 1])) {
		const targetName = tokenName(toks[eq - 1])!;
		const target = variableNamed(ctx, procSym, targetName);
		const targetKind = category(ctx, target);
		const value = toks[eq + 1];
		const valueName = tokenName(value);
		const valueSymbol = valueName ? variableNamed(ctx, procSym, valueName) : undefined;
		const valueKind = category(ctx, valueSymbol);
		const literal = value.kind === 'stringLiteral' || value.kind === 'integerLiteral' || value.kind === 'floatLiteral' || value.kind === 'dateLiteral';
		if (targetKind === 'udt') {
			const otherType = valueKind === 'udt' && normalizeType(valueSymbol!.asType) !== normalizeType(target!.asType);
			if (literal || otherType || valueKind === 'number' || valueKind === 'string' || valueKind === 'boolean' || valueKind === 'date') {
				udtMismatch(ctx, targetName, at(eq - 1));
			}
		} else if (valueKind === 'udt') {
			if (targetKind === 'variant') {
				udtCoercion(ctx, valueName!, at(eq + 1));
			} else if (targetKind === 'number' || targetKind === 'string' || targetKind === 'boolean' || targetKind === 'date') {
				udtMismatch(ctx, valueName!, at(eq + 1));
			}
		}
		return;
	}

	// A user-defined type beside an operator is used as a value: `t + 1`,
	// `t = u` in an expression. The assignment's own `=` is not one, however
	// long its target: `parents(depth) = cInfo`, `.Items(0).Id = rec`.
	const assignmentEq = startsAssignment(toks) ? firstTopLevelEquals(toks) : -1;
	for (let i = 0; i < toks.length; i++) {
		const name = udtAt(i);
		if (!name) {
			continue;
		}
		const before = toks[i - 1];
		const after = toks[i + 1];
		const operatorBefore = !!before && i - 1 !== assignmentEq && isOperator(before);
		const operatorAfter = !!after && i + 1 !== assignmentEq && isOperator(after);
		if ((operatorBefore || operatorAfter) && !uncheckedAggregateOperators(toks, i - 1, operatorBefore, i + 1, operatorAfter)) {
			udtMismatch(ctx, name, at(i));
		}
	}
}

/**
 * Whether a statement is an assignment by its first token: a name, a
 * `.member`, Let, Set, or LSet and RSet, which copy one user-defined type
 * into another.
 */
function startsAssignment(toks: readonly VbaToken[]): boolean {
	const first = toks[0];
	if (!first) {
		return false;
	}
	const word = tokenText(first);
	return first.rawText === '.' || ['let', 'set', 'lset', 'rset'].includes(word)
		|| first.kind === 'identifier' || first.kind === 'bracketedIdentifier';
}

function firstTopLevelEquals(toks: readonly VbaToken[]): number {
	let depth = 0;
	for (let i = 0; i < toks.length; i++) {
		const raw = toks[i].rawText;
		depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
		if (depth === 0 && raw === '=') {
			return i;
		}
	}
	return -1;
}

function isOperator(tok: VbaToken): boolean {
	// `Item:=t` names an argument, which udt-variant-coercion reads.
	return tok.kind === 'operator' ? tok.rawText !== '.' && tok.rawText !== '!' && tok.rawText !== ':=' : OPERATOR_WORDS.has(tokenText(tok));
}

/**
 * `LSet a = b` between two Types (issue #253): refused when they differ and
 * either holds a member that is not of fixed size.
 */
function checkLSet(ctx: Context, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	const target = variableNamed(ctx, procSym, tokenName(toks[1]) ?? '');
	const value = variableNamed(ctx, procSym, tokenName(toks[3]) ?? '');
	const targetType = normalizeType(target?.asType);
	const valueType = normalizeType(value?.asType);
	if (category(ctx, target) !== 'udt' || category(ctx, value) !== 'udt' || !targetType || !valueType || targetType === valueType) {
		return;
	}
	const held = variableSizeMember(ctx, targetType, 0) ?? variableSizeMember(ctx, valueType, 0);
	if (!held) {
		return;
	}
	ctx.push(
		'lsetTypeMismatch',
		`LSet copies '${toks[3].rawText}' (${value!.asType}) into '${toks[1].rawText}' (${target!.asType}), two different user-defined types, and the member ${held}. LSet copies between two types only when every member is of fixed size. This is a VBE compile error: Type mismatch.`,
		{ start: span.start + toks[0].start, end: span.start + toks[3].end },
	);
}

/** A member of a module Type that is not of fixed size, described; undefined when every member is, or one is unknown. */
function variableSizeMember(ctx: Context, type: string, depth: number): string | undefined {
	if (ctx.variableSize.has(type)) {
		return ctx.variableSize.get(type);
	}
	const fields = ctx.types.get(type);
	if (!fields || depth > 8) {
		return undefined;
	}
	// Mark before recursing to break cyclic UDT references (`Type A: x As A`).
	ctx.variableSize.set(type, undefined);
	let result: string | undefined;
	for (const field of fields.values()) {
		const fieldType = normalizeType(field.type);
		if (field.isArray && !isFixedArrayField(field)) {
			result = `'${field.name}' is a dynamic array`;
			break;
		}
		if (!fieldType || fieldType === 'variant') {
			result = `'${field.name}' is a Variant`;
			break;
		}
		if (fieldType === 'string' && field.fixedLength === undefined) {
			result = `'${field.name}' is a variable-length String`;
			break;
		}
		if (ctx.types.has(fieldType)) {
			const nested = variableSizeMember(ctx, fieldType, depth + 1);
			if (nested) {
				result = nested;
				break;
			}
		} else if (fieldType === 'object' || fieldType === 'collection') {
			result = `'${field.name}' is an object`;
			break;
		}
	}
	ctx.variableSize.set(type, result);
	return result;
}

/** VBA's functions measured to refuse a user-defined type for their Variant parameter (issue #253). */
const VARIANT_FUNCTIONS: ReadonlySet<string> = new Set([
	'array', 'choose', 'cvar', 'format', 'iif', 'isarray', 'isdate', 'isempty', 'iserror', 'ismissing',
	'isnull', 'isnumeric', 'isobject', 'typename', 'vartype',
]);

/**
 * `VBA.TypeName(t)`: the qualified forms of VBA's functions refuse a Type as
 * the bare ones do; argument-shape-mismatch reads the bare ones.
 */
function checkQualifiedLibraryArguments(ctx: Context, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	for (let i = 0; i + 3 < toks.length; i++) {
		if (tokenText(toks[i]) !== 'vba' || toks[i - 1]?.rawText === '.' || toks[i + 1].rawText !== '.' || !VARIANT_FUNCTIONS.has(tokenText(toks[i + 2])) || toks[i + 3].rawText !== '(') {
			continue;
		}
		let depth = 0;
		for (let j = i + 4; j < toks.length; j++) {
			const raw = toks[j].rawText;
			if (raw === '(') {
				depth++;
			} else if (raw === ')') {
				if (depth-- === 0) {
					break;
				}
			} else if (depth === 0 && tokenName(toks[j]) && [',', '('].includes(toks[j - 1].rawText) && [',', ')'].includes(toks[j + 1]?.rawText ?? '')
				&& category(ctx, variableNamed(ctx, procSym, tokenName(toks[j])!)) === 'udt') {
				udtCoercion(ctx, toks[j].rawText, absoluteSpan(span, toks[j]));
			}
		}
	}
}

/**
 * `c.Add t`, `o.Add Item:=t`, `Call c.Add(t)`: a user-defined type passed to
 * a method of a Collection, an Object or a Variant (issue #253).
 */
function checkMethodArguments(ctx: Context, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	checkQualifiedLibraryArguments(ctx, procSym, toks, span);
	const at = tokenText(toks[0]) === 'call' ? 1 : 0;
	const receiver = tokenName(toks[at]) ? variableNamed(ctx, procSym, tokenName(toks[at])!) : undefined;
	const receiverType = normalizeType(receiver?.asType) ?? (ctx.untypedIsVariant ? 'variant' : undefined);
	if (!receiver || receiver.isArray || !['collection', 'object', 'variant'].includes(receiverType ?? '') || toks[at + 1]?.rawText !== '.' || !tokenName(toks[at + 2])) {
		return;
	}
	let start = at + 3;
	let end = toks.length;
	if (toks[start]?.rawText === '(' && toks[toks.length - 1]?.rawText === ')') {
		start++;
		end--;
	}
	let depth = 0;
	let slotStart = start;
	for (let i = start; i <= end; i++) {
		const raw = toks[i]?.rawText;
		if (i < end && raw !== ',') {
			depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
			continue;
		}
		if (depth > 0) {
			continue;
		}
		const slot = toks.slice(slotStart, i);
		slotStart = i + 1;
		const value = slot[1]?.rawText === ':=' ? slot.slice(2) : slot;
		const name = value.length === 1 ? tokenName(value[0]) : undefined;
		if (name && category(ctx, variableNamed(ctx, procSym, name)) === 'udt') {
			udtCoercion(ctx, name, absoluteSpan(span, value[0]));
		}
	}
}

/** Whether a token ends or begins a Print or MsgBox argument. */
function isArgumentBoundary(tok: VbaToken | undefined): boolean {
	return !tok || tok.rawText === ',' || tok.rawText === ';' || tok.rawText === ')' || tok.rawText === '(' || tok.kind === 'colon'
		|| tokenText(tok) === 'print';
}

/** A name that binds to a Const or an Enum member. */
function isConstantName(ctx: Context, procSym: VbaSymbol | undefined, name: string): boolean {
	const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'expression');
	return binding.scope !== 'ambiguous' && binding.scope !== 'unresolved'
		&& binding.definitions.length > 0
		&& binding.definitions.every((definition) => definition.kind === 'constant' || definition.kind === 'enumMember');
}

function variableRequired(ctx: Context, name: string, span: Span): void {
	ctx.push(
		'variableRequired',
		`'${name}' is a constant, and a constant cannot be assigned to here. This is a VBE compile error: Variable required - can't assign to this expression.`,
		span,
	);
}

/**
 * A Const whose value, or a Dim whose bounds, name a variable: "Constant
 * expression required". A ReDim is a statement and never reaches here.
 */
function checkDeclarationGroup(
	ctx: Context,
	procSym: VbaSymbol | undefined,
	group: Extract<BodyNode, { kind: 'VariableGroup' }>,
): void {
	for (const decl of group.declarations) {
		if (isInactiveNode(ctx.activity, decl)) {
			continue;
		}
		const toks = statementTokens(ctx.source, decl.span);
		let read: VbaToken[] = [];
		if (group.isConst) {
			const eq = toks.findIndex((tok) => tok.rawText === '=');
			read = eq < 0 ? [] : toks.slice(eq + 1);
		} else {
			if (decl.fixedLength !== undefined) {
				// `Dim s As String * L` (issue #451, measured in Excel 16.0).
				const star = toks.findIndex((tok) => tok.rawText === '*');
				if (star >= 0) {
					read.push(...toks.slice(star + 1));
				}
			}
			if (decl.isArray && (decl.arrayBounds ?? '').trim() !== '') {
				const open = toks.findIndex((tok) => tok.rawText === '(');
				let depth = 0;
				for (let i = open; open >= 0 && i < toks.length; i++) {
					depth += toks[i].rawText === '(' ? 1 : toks[i].rawText === ')' ? -1 : 0;
					if (depth === 0) {
						read.push(...toks.slice(open + 1, i));
						break;
					}
				}
			}
		}
		for (let i = 0; i < read.length; i++) {
			const name = tokenName(read[i]);
			if (!name || read[i - 1]?.rawText === '.' || read[i + 1]?.rawText === '.' || read[i + 1]?.rawText === '(') {
				continue;
			}
			if (!variableNamed(ctx, procSym, name)) {
				continue;
			}
			ctx.push(
				group.isConst ? 'constValueNotConstant' : 'arrayBoundNotConstant',
				group.isConst
					? `Const '${decl.name}' takes its value from the variable '${name}'. This is a VBE compile error: Constant expression required.`
					: decl.fixedLength !== undefined
						? `The length of the fixed-length String '${decl.name}' names the variable '${name}'; it must be a constant. This is a VBE compile error: Constant expression required.`
						: `The bounds of '${decl.name}' name the variable '${name}'; a Dim needs constants there, and ReDim takes a variable. This is a VBE compile error: Constant expression required.`,
				absoluteSpan(decl.span, read[i]),
			);
		}
	}
}

/** The type each type-declaration character stands for. */
const SUFFIX_TYPES: Readonly<Record<string, string>> = {
	'%': 'integer', '&': 'long', '^': 'longlong', '@': 'currency', '!': 'single', '#': 'double', '$': 'string',
};

/** `n% = 2` with n As Long: the character names another type than the declaration. */
function checkTypeSuffixes(ctx: Context, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	for (let i = 0; i + 1 < toks.length; i++) {
		const nameTok = toks[i];
		const suffixTok = toks[i + 1];
		const suffixType = SUFFIX_TYPES[suffixTok.rawText];
		const name = tokenName(nameTok);
		if (!suffixType || !name || suffixTok.start !== nameTok.end || toks[i - 1]?.rawText === '.') {
			continue;
		}
		// `rs!Field` is a member, not a suffix.
		const after = toks[i + 2];
		if (after && after.start === suffixTok.end && (tokenName(after) || after.kind === 'integerLiteral')) {
			continue;
		}
		// `L1$:` alone at the start of its statement is a label, not the variable.
		if (i === 0 && (toks.length === 2 || toks[2]?.kind === 'colon') && /^\s*:/.test(ctx.source.slice(span.start + suffixTok.end))) {
			continue;
		}
		const variable = variableNamed(ctx, procSym, name);
		if (!variable) {
			// `n = F&(1, 2)` with F a Function As Double, and `W$(1)` with W
			// one with no As clause (issue #1752, measured in Excel, Word,
			// PowerPoint and Access 16.0). `Left$` is VBA's own Left$ whatever
			// Left the project declares (issue #645).
			const vbaDollarFunction = suffixTok.rawText === '$' && resolveRuntimeFunction(`${name}$`) !== undefined;
			const returnsAs = vbaDollarFunction ? undefined : functionReturnTypeNamed(ctx, procSym, name);
			const returns = normalizeType(returnsAs);
			if (returns && returns !== suffixType) {
				ctx.push(
					'typeSuffixMismatch',
					`'${name}${suffixTok.rawText}' says ${suffixType}, but the Function '${name}' returns ${returnsAs}. This is a VBE compile error: Type-declaration character does not match declared data type.`,
					{ start: span.start + nameTok.start, end: span.start + suffixTok.end },
				);
			}
			continue;
		}
		if (variable.isArray) {
			continue;
		}
		const declared = normalizeType(variable.asType) ?? (ctx.untypedIsVariant ? 'variant' : undefined);
		if (!declared || declared === suffixType) {
			continue;
		}
		ctx.push(
			'typeSuffixMismatch',
			`'${name}${suffixTok.rawText}' says ${suffixType}, but '${name}' is declared ${variable.asType ?? 'Variant'}. This is a VBE compile error: Type-declaration character does not match declared data type.`,
			{ start: span.start + nameTok.start, end: span.start + suffixTok.end },
		);
	}
}

/** The functions that take no named arguments: the ones VBA compiles as keywords. */
const NO_NAMED_ARGUMENTS = new Set([
	'instr', 'instrb', 'len', 'lenb', 'strcomp', 'abs', 'int', 'fix', 'sgn',
	'cstr', 'cint', 'clng', 'cdbl', 'cbool', 'cdate', 'cvar', 'cbyte', 'ccur', 'csng', 'clnglng', 'clngptr',
]);

function checkNamedArguments(ctx: Context, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	for (let i = 0; i + 1 < toks.length; i++) {
		const name = tokenName(toks[i]);
		if (!name || !NO_NAMED_ARGUMENTS.has(name.toLowerCase()) || toks[i + 1].rawText !== '(' || toks[i - 1]?.rawText === '.') {
			continue;
		}
		// A project procedure of the same name takes named arguments like any other.
		const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'call');
		if (binding.scope !== 'unresolved') {
			continue;
		}
		let depth = 0;
		for (let j = i + 1; j < toks.length; j++) {
			depth += toks[j].rawText === '(' ? 1 : toks[j].rawText === ')' ? -1 : 0;
			if (depth === 0) {
				break;
			}
			if (depth === 1 && toks[j].rawText === ':=') {
				ctx.push(
					'namedArgumentNotAllowed',
					`${name} takes its arguments by position only. This is a VBE compile error: Syntax error.`,
					{ start: span.start + toks[j - 1].start, end: span.start + toks[j].end },
				);
				break;
			}
		}
	}
}

/** The index of the `(` after a statement's Mid or MidB, with `$` or not; undefined for another statement. */
function midStatementOpen(toks: readonly VbaToken[]): number | undefined {
	const head = tokenText(toks[0]);
	if (head !== 'mid' && head !== 'midb') {
		return undefined;
	}
	const open = toks[1]?.rawText === '$' ? 2 : 1;
	return toks[open]?.rawText === '(' ? open : undefined;
}

/** `Mid$(S, 1, 1) = "x"` with S a Const. */
function checkMidTarget(ctx: Context, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	const open = midStatementOpen(toks);
	if (open === undefined) {
		return;
	}
	const target = toks[open + 1];
	const name = target ? tokenName(target) : undefined;
	if (!name || toks[open + 2]?.rawText !== ',') {
		return;
	}
	let depth = 0;
	for (let j = open; j < toks.length; j++) {
		depth += toks[j].rawText === '(' ? 1 : toks[j].rawText === ')' ? -1 : 0;
		if (depth === 0) {
			if (toks[j + 1]?.rawText === '=' && isConstantName(ctx, procSym, name)) {
				variableRequired(ctx, name, absoluteSpan(span, target!));
			}
			return;
		}
	}
}

/** A variable, an element of one or a field reached from one, by its declared type. */
interface Operand {
	/** What it holds; 'array' for a whole array. */
	kind: Category | 'array';
	/** What each element holds, for a whole array. */
	elementKind?: Category;
	/** The module Type it is a value of, lowercased, when its fields are this module's to read. */
	type?: string;
	/** The declared type as written, for a message. */
	typeName: string;
	/** Known to hold an object reference: an Object, a Collection, a class of the project, a variable declared As New. */
	object: boolean;
}

/**
 * What a declared type is, as `category` reads a variable's, and whether it
 * is known to be an object. A type name no scalar or Type claims is called a
 * class there, and is one here only when known: a library's Enum, such as
 * VbMsgBoxResult, is no object. `type` is its name, lowercased, unless it is
 * qualified by another module, `Module2.T1`, or `owned` says the declaration
 * is another module's, whose Types this module cannot read. Such a name that
 * this module also gives a Type or Enum of its own is not known at all:
 * Module2's Enum T1 is no Type, though this module's T1 is one.
 */
function typeOf(ctx: Context, written: string, owned: boolean): { kind: Category | undefined; type: string | undefined; object: boolean } {
	const dot = written.lastIndexOf('.');
	const bare = written.slice(dot + 1).trim();
	const qualifier = dot < 0 ? undefined : written.slice(0, dot).trim().toLowerCase();
	const lower = bare.toLowerCase();
	const ownModule = qualifier === ctx.symbols.moduleName.toLowerCase();
	if ((qualifier === undefined ? !owned : !ownModule) && ctx.ownTypes.has(lower)) {
		return { kind: undefined, type: undefined, object: false };
	}
	const kind = category(ctx, { asType: bare, isArray: false } as VbaSymbol);
	const object = kind === 'object' || (kind === 'class' && ((lower === 'collection' && (qualifier === undefined || qualifier === 'vba')) || (qualifier === undefined && ctx.classes.has(lower))));
	return { kind, type: ownModule || (owned && qualifier === undefined) ? normalizeType(bare) : undefined, object };
}

/**
 * What `toks` name when they are exactly a variable, `s` or `s$`, an element
 * of an array variable, `a(1)`, or a field of a module Type reached from one,
 * `t.n`, `ts(1).t.o`. Anything else, an expression or a call, is undefined.
 */
function operandOf(ctx: Context, procSym: VbaSymbol | undefined, toks: readonly VbaToken[]): Operand | undefined {
	const name = toks[0] ? tokenName(toks[0]) : undefined;
	const variable = name && toks[0].kind !== 'keyword' ? variableNamed(ctx, procSym, name) : undefined;
	if (!variable) {
		return undefined;
	}
	const owned = variable.moduleName.toLowerCase() === ctx.symbols.moduleName.toLowerCase();
	// No type and no type character: the module's DefType lines decide. A
	// ParamArray they would type is refused where it is declared, "ParamArray
	// must be declared as an array of Variant", and is read as one here.
	const declared = variable.asType
		?? (ctx.untypedIsVariant || variable.paramArray ? 'Variant' : owned ? defTypeOf(ctx.symbols, variable.name) ?? 'Variant' : undefined);
	// A type character glued to the name, `s$`. One that names another type
	// than the declaration is type-suffix-mismatch's.
	const suffix = toks.length === 2 && toks[1].start === toks[0].end ? SUFFIX_TYPES[toks[1].rawText] : undefined;
	if (declared === undefined || (suffix !== undefined && suffix !== normalizeType(declared))) {
		return undefined;
	}
	// A fixed-length String, `s As String * 3`, is a String.
	const value = (isArray: boolean, written: string, fixedLength: boolean, autoInstance: boolean): Operand | undefined => {
		const read = fixedLength ? { kind: 'string' as const, type: undefined, object: false } : typeOf(ctx, written, owned);
		const typeName = fixedLength ? 'String' : written;
		if (isArray) {
			return { kind: 'array', elementKind: read.kind, type: read.type, typeName, object: false };
		}
		return read.kind ? { kind: read.kind, type: read.type, typeName, object: read.object || autoInstance } : undefined;
	};
	const fixed = variable.fixedLength !== undefined;
	const autoInstance = variable.isAutoInstantiated === true;
	if (toks.length === 1 || suffix !== undefined) {
		return value(variable.isArray === true, declared, fixed, autoInstance);
	}
	// Inside a procedure, its own name followed by anything is not read: with
	// arguments, `Fo(1)` in `Function Fo(i As Long) As Object()`, it is a
	// call, not an element of its result; nor is a member, `Ft.o`, followed.
	if (procSym && variable.name.toLowerCase() === procSym.name.toLowerCase()) {
		return undefined;
	}
	const close = variable.isArray && toks[1].rawText === '(' ? matchParenFrom(toks, 1) : -1;
	if (close === toks.length - 1) {
		// `a()` with nothing between the parentheses is the whole array.
		return value(close === 2, declared, fixed, autoInstance);
	}
	// The fields of a Type of another module are not known here, even where
	// this module has a Type of the same name.
	const root = typeOf(ctx, declared, owned).type === undefined ? undefined : variableRoot(toks, 0, variable, ctx.types);
	const steps = root ? fieldChain(toks, root, ctx.types) : [];
	const last = steps.at(-1);
	if (!last || (last.close ?? last.at) !== toks.length - 1 || steps.slice(0, -1).some((step) => typeOf(ctx, step.field.typeName ?? 'Variant', true).type === undefined)) {
		return undefined;
	}
	// A field with no As is a Variant, whatever the DefType lines say.
	const { field } = last;
	const whole = field.isArray && (last.open === undefined || last.close === last.open + 1);
	return value(whole, field.typeName ?? 'Variant', field.fixedLength !== undefined, false);
}

/**
 * Whether a value of the module Type holds an object at any depth, an array
 * field counting as its elements: `oa(2) As Object` holds objects. Undefined
 * when a member's type is not known.
 */
function typeHoldsObject(ctx: Context, type: string): boolean | undefined {
	const fields = ctx.types.get(type);
	// Each Type is read once; one met again while it is being read, `x As A`
	// inside Type A, is unknown.
	if (!fields || ctx.holdsObject.has(type)) {
		return ctx.holdsObject.get(type);
	}
	ctx.holdsObject.set(type, undefined);
	let result: boolean | undefined = false;
	for (const field of fields.values()) {
		const read = field.fixedLength !== undefined ? { kind: 'string', type: undefined, object: false } : typeOf(ctx, field.typeName ?? 'Variant', true);
		const nested = read.kind === 'udt' && read.type ? typeHoldsObject(ctx, read.type) : undefined;
		if (read.object || nested === true) {
			result = true;
			break;
		}
		if (read.kind === undefined || (read.kind === 'class' && !read.object) || (read.kind === 'udt' && nested === undefined)) {
			result = undefined;
		}
	}
	ctx.holdsObject.set(type, result);
	return result;
}

/**
 * Whether a name the module can see takes the statement's place: `Sub
 * Unload(a)` in it or a Public one in another module; another module's
 * Private one is not seen. No name takes the Mid statement's: with
 * `Function Mid(a, b)` or `Dim Mid As Variant`, `Mid(n, 1) = "x"` is still
 * the statement.
 */
function isProjectName(ctx: Context, procSym: VbaSymbol | undefined, name: string): boolean {
	return sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'call').scope !== 'unresolved';
}

/** The parts of `toks` from `start` to `end`, split at the commas outside parentheses. */
function topLevelParts(toks: readonly VbaToken[], start: number, end: number): VbaToken[][] {
	const parts: VbaToken[][] = [[]];
	let depth = 0;
	for (let i = start; i < end; i++) {
		const raw = toks[i].rawText;
		depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
		if (depth === 0 && raw === ',') {
			parts.push([]);
		} else {
			parts[parts.length - 1].push(toks[i]);
		}
	}
	return parts;
}

function describe(operand: Operand): string {
	return operand.kind === 'array' ? 'an array' : `declared As ${operand.typeName}`;
}

function isLiteral(tok: VbaToken | undefined): boolean {
	return !!tok && (tok.kind === 'stringLiteral' || tok.kind === 'integerLiteral' || tok.kind === 'floatLiteral' || tok.kind === 'dateLiteral'
		|| tokenText(tok) === 'true' || tokenText(tok) === 'false');
}

/** The statement words this rule reads: Line Input, Mid, MidB, Load, Unload, Get and Put. */
const OPERAND_STATEMENTS: ReadonlySet<string> = new Set(['line', 'mid', 'midb', 'load', 'unload', 'get', 'put']);

/**
 * `Line Input #f, n` and `Mid(n, 1) = "x"` with n a Long, `Unload "x"`,
 * `Put #f, , o` with o an object: an operand of a type the statement
 * refuses (statement-operand-type).
 */
function checkOperandTypes(ctx: Context, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	const head = tokenText(toks[0]);
	if (!OPERAND_STATEMENTS.has(head)) {
		return;
	}
	const end = toks.findIndex((tok) => tok.kind === 'colon' || tok.kind === 'comment');
	const stmt = end < 0 ? toks : toks.slice(0, end);
	const report = (operand: readonly VbaToken[], message: string): void => {
		ctx.push('statementOperandType', message, { start: span.start + operand[0].start, end: span.start + operand[operand.length - 1].end });
	};
	const display = (operand: readonly VbaToken[]): string => operand.map((tok) => tok.rawText).join('');
	const stringTarget = (operand: readonly VbaToken[], statement: string, verb: string, typeReported: boolean): void => {
		const target = operand.length > 0 ? operandOf(ctx, procSym, operand) : undefined;
		if (target && target.kind !== 'string' && target.kind !== 'variant' && !(typeReported && target.kind === 'udt' && operand.length === 1)) {
			report(operand, `${statement} ${verb} a String or a Variant, and '${display(operand)}' is ${describe(target)}. This is a VBE compile error: Type mismatch.`);
		}
	};

	if (head === 'line' && tokenText(stmt[1]) === 'input' && stmt[2]?.rawText === '#') {
		const parts = topLevelParts(stmt, 3, stmt.length);
		if (parts.length === 2) {
			stringTarget(parts[1], 'Line Input #', 'reads a line into', false);
		}
		return;
	}
	const midOpen = midStatementOpen(stmt);
	if (midOpen !== undefined) {
		const close = matchParenFrom(stmt, midOpen);
		if (close < 0 || stmt[close + 1]?.rawText !== '=') {
			return;
		}
		const parts = topLevelParts(stmt, midOpen + 1, close);
		if (parts.length >= 2 && parts.length <= 3) {
			// A Type variable as the target is udt-variant-coercion's, which reads
			// it as the Mid function's argument.
			stringTarget(parts[0], 'The Mid statement', 'writes into', true);
		}
		// The value goes into a String, which a Type cannot (udt-value-mismatch).
		const value = stmt.slice(close + 2);
		if (value.length > 0 && operandOf(ctx, procSym, value)?.kind === 'udt') {
			udtMismatch(ctx, display(value), { start: span.start + value[0].start, end: span.start + value[value.length - 1].end });
		}
		return;
	}
	if ((head === 'load' || head === 'unload') && stmt.length > 1 && !isProjectName(ctx, procSym, stmt[0].rawText)) {
		const operand = stmt.slice(1);
		if (['.', '!', '=', '('].includes(operand[0].rawText) && !(operand[0].rawText === '(' && matchParenFrom(operand, 0) === operand.length - 1)) {
			return;
		}
		// Grouping parentheses make a value of what they hold: `Unload (n)`.
		const inner = operand[0].rawText === '(' ? operand.slice(1, -1) : operand;
		const literal = (inner.length === 1 && isLiteral(inner[0])) || (inner.length === 2 && inner[0].rawText === '-' && isLiteral(inner[1]));
		const target = literal ? undefined : operandOf(ctx, procSym, inner);
		// A whole array is no object, even one of objects.
		if (literal || (target && target.kind !== 'variant' && target.kind !== 'object' && target.kind !== 'class')) {
			const word = head === 'load' ? 'Load' : 'Unload';
			report(operand, `${word} takes an object, such as a UserForm, and '${display(operand)}' is ${literal ? 'a literal' : describe(target!)}. This is a VBE compile error: Type mismatch.`);
		}
		return;
	}
	if ((head === 'get' || head === 'put') && stmt[1]?.rawText === '#') {
		const parts = topLevelParts(stmt, 2, stmt.length);
		const operand = parts[2];
		if (parts.length !== 3 || operand.length === 0) {
			return;
		}
		const word = head === 'get' ? 'Get' : 'Put';
		const message = (what: string): string => `${word} cannot ${head === 'get' ? 'read into' : 'write'} an object, and '${display(operand)}' is ${what}. This is a VBE compile error: Can not Get or Put an object reference variable or a variable of user-defined type containing an object reference.`;
		if (head === 'put' && operand.length === 1 && tokenText(operand[0]) === 'nothing') {
			report(operand, message('an object reference'));
			return;
		}
		const target = operandOf(ctx, procSym, operand);
		if (!target) {
			return;
		}
		const elementKind = target.kind === 'array' ? target.elementKind : target.kind;
		if (target.object) {
			report(operand, message(describe(target)));
		} else if (elementKind === 'udt' && target.type && typeHoldsObject(ctx, target.type)) {
			report(operand, message(`${target.kind === 'array' ? 'an array of' : 'declared As'} ${target.typeName}, a user-defined type holding an object`));
		}
	}
}
