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

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { ProjectTypeName } from '../../completion/typeCompletion';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ExprNode, ModuleNode, ProcedureNode, Span } from '../../parser/nodes';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { statementOperandRoots } from '../statementOperands';
import { moduleTypes } from '../typeFields';
import { normalizeType } from '../typeInference';
import {
	absoluteSpan,
	activeModuleMembers,
	conditionAndBranchSpans,
	isInactiveNode,
	matchParenFrom,
	rawExpressionTokens,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';
import {
	category,
	isConstantName,
	scalarFunctionNamed,
	udtMismatch,
	variableNamed,
	variableRequired,
	type StatementTypesContext,
} from './statementTypesContext';
import { checkDeclarationGroup, checkStatement } from './statementTypesChecks';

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
	const ctx: StatementTypesContext = {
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
						t('vba.diag.statementTypes.aParamarrayIsAlwaysPassedByref', { name: param.name }),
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

function walkBody(
	ctx: StatementTypesContext,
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
function arrayVariableValue(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, expr: ExprNode): string | undefined {
	let value = expr;
	while (value.exprKind === 'ParenExpr') {
		value = value.inner;
	}
	return value.exprKind === 'IdentifierExpr' && variableNamed(ctx, procSym, value.name)?.isArray ? value.name : undefined;
}

/** `ReDim d(a)`, `ReDim d(1 To (a))`: an array variable as a bound (issue #1412). */
function checkRedimBounds(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, node: Extract<BodyNode, { kind: 'Statement' }>): void {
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
	ctx: StatementTypesContext,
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
function checkSelectHead(ctx: StatementTypesContext, body: readonly BodyNode[]): void {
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

function checkWithTarget(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, span: Span): void {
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

function checkCondition(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, conditionRaw: string | undefined, headerSpan: Span): void {
	const toks = conditionRaw ? rawExpressionTokens(conditionRaw) : [];
	const name = toks.length === 1 ? tokenName(toks[0]) : undefined;
	if (name && category(ctx, variableNamed(ctx, procSym, name)) === 'udt') {
		const at = ctx.source.indexOf(conditionRaw!.trim(), headerSpan.start);
		udtMismatch(ctx, name, at < 0 ? headerSpan : { start: at, end: at + name.length });
	}
}
