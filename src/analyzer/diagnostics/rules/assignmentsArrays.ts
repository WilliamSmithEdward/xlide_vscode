// Rule family: array assignment shape and compatibility helpers.

import { type MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { matchParenFrom, splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { ModuleNode, Span } from '../../parser/nodes';
import { resolveRuntimeFunction } from '../../runtime/vbaRuntime';
import type { VbaProjectClassMembers } from '../../symbols/symbolModel';
import { type PushFn } from '../analysisContext';
import { type InferredArgumentType } from '../callExtraction';
import {
	type DeclaredValueShape,
	objectLetAssignmentVerdict,
	inferArgumentType,
	isKnownScalarType,
	normalizeType,
	resolveExactMemberCompletion,
	runtimeCallableSourceShadowed,
	type SourceDeclaredShape,
	type SourceDeclaredTypeResolver,
	type SourceNameScope,
	type SourceQualifiedDeclaredTypeResolver,
	unwrapOuterParens,
} from '../typeInference';
import {
	activeModuleMembers,
	bareAssignmentTarget,
	forEachStatement,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';

/** A Let's final array parameter is subject to compile-time shape rules. */
export function checkArraySetterValue(
	label: string, expected: string | undefined, tokens: readonly VbaToken[], baseOffset: number,
	actual: ReturnType<typeof inferArgumentType>, coercionType: (type: string) => string,
	resolveType: SourceDeclaredTypeResolver | undefined,
	resolveQualifiedType: SourceQualifiedDeclaredTypeResolver | undefined, push: PushFn,
	sourceNames: SourceNameScope, projectDeclaresCollection: () => boolean,
	objectVerdict: (type: string | undefined) => ReturnType<typeof objectLetAssignmentVerdict>,
	variantValue: (name: string) => ArrayValue | undefined,
	arrayByRefIdentity: (type: string | undefined) => string = elementType,
): void {
	const raw = tokens.filter(token => token.kind !== 'comment' && token.kind !== 'newline');
	if (!raw.length) { return; }
	let value = raw;
	if (raw[0].rawText === '(') {
		// Collect pairs once: peeling N nested groups with N scans is quadratic.
		const opens: number[] = [], pairs = new Map<number, number>();
		for (let i = 0; i < raw.length; i++) {
			if (raw[i].rawText === '(') { opens.push(i); }
			else if (raw[i].rawText === ')') { const open = opens.pop(); if (open !== undefined) { pairs.set(open, i); } }
		}
		let first = 0, last = raw.length - 1;
		while (pairs.get(first) === last) { first++; last--; }
		value = raw.slice(first, last + 1);
	}
	const expectedType = normalizeType(expected), actualType = normalizeType(actual?.type);
	const typedArray = actual && /\(\s*\)\s*$/.test(actual.type);
	const expectedArrayType = arrayByRefIdentity(expected), actualArrayType = arrayByRefIdentity(actual?.type);
	const sameBuiltInPtr = (a: string, b: string): boolean => (a === 'longptr' ? 'longlong' : a) === (b === 'longptr' ? 'longlong' : b);
	const wrongElement = typedArray && expectedArrayType !== actualArrayType
		&& !sameBuiltInPtr(actualArrayType, expectedArrayType);
	const indexed = value[1]?.rawText === '(' && matchParenFrom(value, 1) === value.length - 1;
	const name = value.length === 1 || indexed ? tokenName(value[0]) : undefined;
	const qualified = value.length === 3 && value[1].rawText === '.' && tokenName(value[0]) && tokenName(value[2]);
	const declared = name ? resolveType?.(name) : qualified ? resolveQualifiedType?.(value[0].rawText, value[2].rawText) : undefined;
	const span = { start: baseOffset + raw[0].start, end: baseOffset + raw[raw.length - 1].end };
	const arrayVariable = declared?.isArray && ['localVariable', 'moduleVariable', 'parameter'].includes(declared.kind ?? '');
	if (arrayVariable && (!indexed || value.length === 3)) {
		push('arrayTargetAssignment', t('vba.diag.assignments.assignmentToPassesAWholeArray', { label }), span);
		return;
	}
	// Byte-array assignments convert a String value, but not a whole String array.
	const stringElement = arrayVariable && indexed && value.length > 3 && normalizeType(declared?.asType) === 'string';
	if (expectedType === 'byte' && ((actualType === 'string' && !typedArray) || stringElement)) { return; }
	if (value.length === 2 && tokenText(value[0]) === 'new' && normalizeType(value[1].rawText) === 'collection' && !projectDeclaresCollection()) {
		push('argumentCount', t('vba.diag.assignments.assignmentToReadsTheCollectionS', { label }), span);
		return;
	}
	const variantVariable = declared?.resolved && !declared.isArray
		&& ['localVariable', 'moduleVariable', 'parameter'].includes(declared.kind ?? '')
		&& (normalizeType(declared.asType) ?? 'variant') === 'variant';
	if (expectedType === 'byte' && (variantVariable || arrayProducedBy(value, sourceNames))) {
		const problem = arrayAssignmentProblem({ name: label, span, valueTokens: value }, baseOffset,
			{ asType: 'Byte', isArray: true, isFixedArray: false },
			name => { const binding = resolveType?.(name); return binding?.resolved ? { asType: binding.asType, isArray: !!binding.isArray, isFixedArray: false } : undefined; },
			variantValue, () => actual, sourceNames);
		if (problem) { push(problem.code, problem.message, problem.span); }
		return;
	}
	if (wrongElement || (arrayVariable && indexed && value.length > 3) || variantVariable
		|| (actual && !/\(\s*\)\s*$/.test(actual.type) && isKnownScalarType(normalizeType(coercionType(actual.type)) ?? ''))
		|| arrayProducedBy(value, sourceNames) || (actual && !typedArray && objectVerdict(actual.type) === 'noDefault')) {
		push('argumentShapeMismatch', t('vba.diag.assignments.assignmentToPassesButTheProperty', { label, arg: actual?.label ?? t('vba.phrase.assignmentsArrays.anArrayElement') }), span);
	}
}

/**
 * A Choose, Switch or IIf whose literal arguments make it return Null
 * (issue #243, measured in Excel 16.0): `Choose(5, 1, 2)` and
 * `Choose(0, "a")` name no choice, `Switch(False, 1)` finds no True
 * condition, and `IIf(False, 1, Null)` takes its Null. `Str(Null)` gives
 * its Null back, which a String refuses with 94 (measured in Excel 16.0). A
 * module procedure of the same name is the module's.
 */
export function nullFromChoice(
	valueTokens: readonly VbaToken[],
	moduleNameDeclared: (lower: string) => boolean,
): { why: string; first: VbaToken; last: VbaToken } | undefined {
	const toks = valueTokens.filter((tok) => tok.kind !== 'comment');
	const start = tokenText(toks[0]) === 'vba' && toks[1]?.rawText === '.' ? 2 : 0;
	const fn = tokenText(toks[start]);
	if ((fn !== 'choose' && fn !== 'switch' && fn !== 'iif' && fn !== 'str') || toks[start + 1]?.rawText !== '(' || matchParenFrom(toks, start + 1) !== toks.length - 1) {
		return undefined;
	}
	if (start === 0 && moduleNameDeclared(fn)) {
		return undefined;
	}
	const args = splitTopLevelTokenGroups(toks, start + 2, ',', toks.length - 1);
	const literal = (arg: readonly VbaToken[]): number | undefined => {
		const word = arg.length === 1 ? tokenText(arg[0]) : '';
		if (word === 'true' || word === 'false') {
			return word === 'true' ? -1 : 0;
		}
		const signed = arg.length === 2 && arg[0].rawText === '-';
		const number = signed ? arg[1] : arg.length === 1 ? arg[0] : undefined;
		const value = number?.kind === 'integerLiteral' ? Number(number.rawText.replace(/[%&^]$/, '')) : undefined;
		return value === undefined || !Number.isFinite(value) ? undefined : signed ? -value : value;
	};
	const shown = toks.slice(start).map((tok) => tok.rawText).join('').replace(/,/g, ', ');
	const result = { first: toks[0], last: toks[toks.length - 1] };
	if (fn === 'str') {
		return args.length === 1 && args[0].length === 1 && tokenText(args[0][0]) === 'null'
			? { ...result, why: t('vba.phrase.assignmentsArrays.strReturnsNull', { shown }) }
			: undefined;
	}
	if (fn === 'choose') {
		const index = args.length > 1 ? literal(args[0]) : undefined;
		const choices = args.length - 1;
		return index !== undefined && (index < 1 || index > choices)
			? { ...result, why: t('vba.phrase.assignmentsArrays.chooseIndexOutOfRange', { shown, index, choices }) }
			: undefined;
	}
	if (fn === 'switch') {
		const conditions = args.filter((_arg, i) => i % 2 === 0);
		return args.length % 2 === 0 && conditions.every((arg) => literal(arg) === 0)
			? { ...result, why: t('vba.phrase.assignmentsArrays.switchNoTrueCondition', { shown }) }
			: undefined;
	}
	const condition = args.length === 3 ? literal(args[0]) : undefined;
	const chosen = condition === undefined ? undefined : args[condition === 0 ? 2 : 1];
	return chosen?.length === 1 && tokenText(chosen[0]) === 'null'
		? { ...result, why: t('vba.phrase.assignmentsArrays.iifNullBranch', { shown }) }
		: undefined;
}

/** An array value, by its element type, or an Empty Variant. */
export interface ArrayValue {
	element: string;
	text: string;
}

/**
 * What an array target takes, and what an array value goes into (issue #194,
 * each measured in Excel 16.0):
 *
 *  - A fixed array takes no assignment, and a dynamic array takes no scalar:
 *    `a = b` into `Dim a(1)`, `a = "abc"`, `a = 5`, `a = Join(...)` do not
 *    compile ("Can't assign to array"). A Byte array takes a String.
 *  - A dynamic array takes an array variable of its own element type only:
 *    Long() from Integer(), and Variant() from Long(), do not compile.
 *  - Array() gives Variant() and Split and Filter give String(), so either
 *    into another element type raises 13: `Dim a() As String: a = Array("x")`.
 *    So does an Empty Variant, and so does an array into a scalar.
 */
export function arrayAssignmentProblem(
	assignment: { name: string; span: Span; valueTokens: VbaToken[] },
	baseOffset: number,
	targetShape: DeclaredValueShape | undefined,
	sourceShape: (name: string) => DeclaredValueShape | undefined,
	variantValue: (name: string) => ArrayValue | undefined,
	scalarType: (tokens: VbaToken[]) => InferredArgumentType | undefined,
	sourceNames: SourceNameScope,
	returnsVariantArray: (name: string) => boolean = () => false,
	memberCtx?: MemberCompletionContext,
	source?: string,
	arrayFailurePhase: 'compile' | 'runtime' = 'compile',
	arrayElementIdentity: (type: string | undefined) => string = elementType,
): { code: 'arrayTargetAssignment' | 'assignmentTypeMismatch' | 'arrayAssignmentToScalar'; message: string; span: Span } | undefined {
	const value = unwrapOuterParens(assignment.valueTokens.filter((tok) => tok.kind !== 'comment'));
	if (value.length === 0) {
		return undefined;
	}
	const valueSpan = { start: baseOffset + value[0].start, end: baseOffset + value[value.length - 1].end };
	const shown = value.length === 1 ? value[0].rawText : t('vba.phrase.assignmentsArrays.thisValue');
	const name = value.length === 1 ? tokenName(value[0]) : undefined;
	const named = name ? sourceShape(name) : undefined;
	// Only into an array: into a scalar, Empty would run.
	const called = targetShape?.isArray && isWholeCall(value) && returnsVariantArray(value[0].rawText)
		? { element: 'variant', text: t('vba.phrase.assignmentsArrays.returnsArrayOrEmpty', { name: value[0].rawText }) }
		: undefined;
	const produced = arrayProducedBy(value, sourceNames) ?? called ?? (name && !named?.isArray ? variantValue(name) : undefined);
	const last = value.at(-1);
	const memberName = last && tokenName(last);
	const member = source && memberCtx && memberName && value.at(-2)?.rawText === '.'
		? resolveExactMemberCompletion(source,memberName,baseOffset+last!.end,memberCtx) : undefined;
	const targetType = arrayElementIdentity(targetShape?.asType);
	if (targetShape?.isArray) {
		const elements = t('vba.phrase.assignmentsArrays.anArrayOf', { type: (targetShape.asType ?? 'Variant').replace(/\s*\(\s*\)\s*$/, '') });
		const cannot = (what: string): { code: 'arrayTargetAssignment'; message: string; span: Span } => ({
			code: 'arrayTargetAssignment',
			message: t('vba.diag.assignments.canTAssignToArrayIs', { name: assignment.name, elements, what }),
			span: assignment.span,
		});
		if (targetShape.isFixedArray) {
			return cannot(t('vba.phrase.assignmentsArrays.fixedSizeArrayNoWholeAssign'));
		}
		if (named?.isArray) {
			return arrayElementIdentity(named.asType) === targetType ? undefined : cannot(t('vba.phrase.assignmentsArrays.namedIsArrayOf', { name, type: named.asType ?? 'Variant' }));
		}
		if (member?.isArray) {
			const element = member.returns ?? member.declaredType;
			return arrayElementIdentity(element) === targetType ? undefined : cannot(t('vba.phrase.assignmentsArrays.namedIsArrayOf', { name: `${member.owner}.${member.name}`, type: element ?? 'Variant' }));
		}
		// A Function declared to return a typed array is held to the same
		// rule as an array variable: `a = StrArr()` into Long() or Variant()
		// does not compile (issue #222, measured in Excel 16.0).
		const returned = !produced ? scalarType(value) : undefined;
		if (returned && /\(\s*\)\s*$/.test(returned.type)) {
			const element = returned.type.replace(/\s*\(\s*\)\s*$/, '');
			return arrayElementIdentity(element) === targetType ? undefined : cannot(t('vba.phrase.assignmentsArrays.returnsArrayOf', { label: returned.label, type: element }));
		}
		if (produced) {
			if (produced.element === targetType) {
				return undefined;
			}
			const what = produced.element === 'empty'
				? produced.text
				: t('vba.phrase.assignmentsArrays.holdsElements', { text: produced.text, elementType: produced.element === 'string' ? 'String' : 'Variant' });
			return {
				code: 'assignmentTypeMismatch',
				message: t('vba.diag.assignments.assignmentToExpectsButThisWill', { name: assignment.name, elements, what }),
				span: valueSpan,
			};
		}
		// A scalar is a literal, or a VBA function that returns one: an
		// expression's inferred type can miss an array (a UDT field, a
		// Function returning Byte()).
		const literal = value.length === 1 && ['stringLiteral', 'integerLiteral', 'floatLiteral'].includes(value[0].kind);
		const runtimeCall = scalarRuntimeCall(value, sourceNames);
		const scalar = literal || runtimeCall ? scalarType(value) : undefined;
		const scalarKind = normalizeType(scalar?.type);
		if (scalar && scalarKind && !/\(\s*\)\s*$/.test(scalar.type) && isKnownScalarType(scalarKind) && !(targetType === 'byte' && scalarKind === 'string')) {
			return cannot(t('vba.phrase.assignmentsArrays.isScalarNotArray', { shown, type: scalar.type }));
		}
		return undefined;
	}
	if (targetShape && isKnownScalarType(targetType)) {
		const typedCall = value.at(-1)?.rawText === ')' ? scalarType(value) : undefined;

		const arrayType = named?.isArray ? named.asType : member?.isArray ? member.returns ?? member.declaredType : typedCall?.type;
		// VBA supports whole Byte-array conversion to String (including function returns).
		if (targetType === 'string' && elementType(arrayType) === 'byte') { return undefined; }
		if (named?.isArray || /\(\s*\)\s*$/.test(named?.asType ?? '') || member?.isArray
			|| /\(\s*\)\s*$/.test(member?.returns ?? member?.declaredType ?? '') || (!produced && typedCall && /\(\s*\)\s*$/.test(typedCall.type))) {
			return {code:arrayFailurePhase === 'compile' ? 'arrayAssignmentToScalar' : 'assignmentTypeMismatch',
				message:t('vba.diag.assignments.typeMismatchAssignmentToExpectsBut', { name: assignment.name, asType: targetShape.asType, type: arrayFailurePhase === 'compile' ? t('vba.vbeError.compileErrorSentence') : t('vba.vbeError.runtimeError13Sentence') }), span:valueSpan};
		}
	}
	if (produced && produced.element !== 'empty' && targetShape && isKnownScalarType(targetType)) {
		return {
			code: 'assignmentTypeMismatch',
			message: t('vba.diag.assignments.assignmentToExpectsButIsAn', { name: assignment.name, asType: targetShape.asType, produced: produced.text }),
			span: valueSpan,
		};
	}
	return undefined;
}

/**
 * The module's Functions declared As Variant whose every assignment to their
 * own name is `Array(...)`: each returns an array of Variant, or Empty when
 * no assignment runs. Into an array of another element type both raise 13
 * (issue #222, measured in Excel 16.0: `a = VarArr()` into Long()).
 */
export function arrayOnlyVariantFunctions(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
): Set<string> {
	const out = new Set<string>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure' || member.procKind !== 'Function' || member.typeSuffix) {
			continue;
		}
		const returns = normalizeType(member.returnType);
		if (returns !== undefined && returns !== 'variant') {
			continue;
		}
		const lower = member.name.toLowerCase();
		let onlyArrays = true;
		forEachStatement(member.body, (stmt) => {
			if (!onlyArrays) {
				return;
			}
			for (const span of statementAndBranchSpans(stmt)) {
				let toks = statementTokens(source, span);
				// A one-line If's own span runs to its branches, which come next
				// as spans of their own; only its condition is read here.
				const branches = stmt.kind === 'Statement' && stmt.singleLineIfBranches;
				if (branches && span === stmt.span) {
					const then = toks.findIndex((tok) => tokenText(tok) === 'then');
					toks = then >= 0 ? toks.slice(0, then) : toks;
					if (toks.some((tok) => tokenName(tok)?.toLowerCase() === lower)) {
						onlyArrays = false;
						return;
					}
					continue;
				}
				if (!toks.some((tok) => tokenName(tok)?.toLowerCase() === lower)) {
					continue;
				}
				const target = bareAssignmentTarget(source, span);
				// A one-line If's Then branch runs to its Else.
				const value = (target?.valueTokens.filter((tok) => tok.kind !== 'comment') ?? [])
					.filter((tok, index, all) => !(index === all.length - 1 && tokenText(tok) === 'else'));
				const isArrayCall = tokenText(value[0]) === 'array' && value[1]?.rawText === '(' && matchParenFrom(value, 1) === value.length - 1;
				const readsSelf = value.some((tok) => tokenName(tok)?.toLowerCase() === lower);
				if (target?.name.toLowerCase() !== lower || !isArrayCall || readsSelf) {
					onlyArrays = false;
					return;
				}
			}
		}, activity);
		if (onlyArrays) {
			out.add(lower);
		}
	}
	return out;
}

/** Query one project kind without repeating scans, preserving early matches. */
export function projectTypeNameLookup(
	memberCtx: MemberCompletionContext,
	kind: VbaProjectClassMembers['kind'],
	caseSensitive: boolean,
): (name: string) => boolean {
	let names: Set<string> | undefined;
	let nextIndex = 0;
	return (name) => {
		names ??= new Set();
		const query = caseSensitive ? name : name.toLowerCase();
		if (names.has(query)) { return true; }
		const surfaces = memberCtx.projectClassMembers ?? [];
		// Metadata is stable within this rule pass. Resume after the last examined
		// surface; a successful query need not inspect the remaining project.
		while (nextIndex < surfaces.length) {
			const type = surfaces[nextIndex++];
			if (type.kind !== kind) { continue; }
			const declared = caseSensitive ? type.name : type.name.toLowerCase();
			names.add(declared);
			if (declared === query) { return true; }
		}
		return false;
	};
}

/** Whether the value is one call and nothing more: `F()`, `F(1, 2)`. */
function isWholeCall(value: readonly VbaToken[]): boolean {
	return tokenName(value[0]) !== undefined && value[1]?.rawText === '(' && matchParenFrom(value, 1) === value.length - 1;
}

/** An array's element type, normalized: "Byte()" and "Byte" are both byte. */
export function elementType(asType: string | undefined): string {
	return normalizeType(asType?.replace(/\s*\(\s*\)\s*$/, '')) ?? 'variant';
}

/** Whether the value is one call to a VBA runtime function that returns a scalar: `Join(...)`. */
function scalarRuntimeCall(value: readonly VbaToken[], sourceNames: SourceNameScope): boolean {
	let index = 0;
	if (tokenText(value[0]) === 'vba' && value[1]?.rawText === '.') {
		index = 2;
	}
	const name = tokenName(value[index]);
	let paren = index + 1;
	if (value[paren]?.rawText === '$') {
		paren++;
	}
	if (!name || value[paren]?.rawText !== '(' || matchParenFrom(value, paren) !== value.length - 1) {
		return false;
	}
	if (index === 0 && runtimeCallableSourceShadowed(name, sourceNames)) {
		return false;
	}
	const returns = normalizeType(resolveRuntimeFunction(name)?.returns);
	return returns !== undefined && isKnownScalarType(returns);
}

/** The array a call returns, by element type: Array() is Variant(), Split and Filter are String(). */
function arrayProducedBy(value: readonly VbaToken[], sourceNames: SourceNameScope): ArrayValue | undefined {
	let index = 0;
	if (tokenText(value[0]) === 'vba' && value[1]?.rawText === '.') {
		index = 2;
	}
	const callee = tokenText(value[index]);
	if (value[index + 1]?.rawText !== '(' || matchParenFrom(value, index + 1) !== value.length - 1) {
		return undefined;
	}
	if (index === 0 && runtimeCallableSourceShadowed(value[0].rawText, sourceNames)) {
		return undefined;
	}
	const text = `${value.slice(0, index + 1).map((tok) => tok.rawText).join('')}(...)`;
	if (callee === 'array') {
		return { element: 'variant', text };
	}
	if (callee === 'split' || callee === 'filter') {
		return { element: 'string', text };
	}
	return undefined;
}


export function arrayAssignmentToScalarSource(
	assignment: { name: string; valueTokens: VbaToken[] },
	baseOffset: number,
	expectedType: string,
	shapes: ReadonlyMap<string, DeclaredValueShape>,
	resolveTargetShape?: (name: string) => SourceDeclaredShape,
	resolveSourceShape?: (name: string) => SourceDeclaredShape,
): { name: string; span: Span } | undefined {
	const targetScalarType = knownScalarAssignmentTargetType(
		assignment.name,
		expectedType,
		shapes,
		resolveTargetShape,
	);
	if (!targetScalarType) {
		return undefined;
	}
	if (assignment.valueTokens.length !== 1) {
		return undefined;
	}
	const tok = assignment.valueTokens[0];
	const sourceName = tokenName(tok);
	if (!sourceName) {
		return undefined;
	}
	const resolvedSourceShape = resolveSourceShape?.(sourceName);
	const sourceShape = resolvedSourceShape?.resolved
		? resolvedSourceShape.shape
		: shapes.get(sourceName.toLowerCase());
	if (!sourceShape?.isArray) {
		return undefined;
	}
	// VBA special case (MS-VBAL Let-statement rules): a Byte array is directly
	// assignable to a String scalar - the idiomatic encoding-conversion pattern
	// (`s = bytes`). Only Byte element types are exempt; every other element
	// type remains a compile error.
	if (targetScalarType === 'string' && normalizeType(sourceShape.asType) === 'byte') {
		return undefined;
	}
	return {
		name: sourceName,
		span: { start: baseOffset + tok.start, end: baseOffset + tok.end },
	};
}

function knownScalarAssignmentTargetType(
	name: string,
	expectedType: string,
	shapes: ReadonlyMap<string, DeclaredValueShape>,
	resolveShape?: (name: string) => SourceDeclaredShape,
): string | undefined {
	const resolvedTargetShape = resolveShape?.(name);
	const targetShape = resolvedTargetShape?.resolved
		? resolvedTargetShape.shape
		: shapes.get(name.toLowerCase());
	if (targetShape?.isArray) {
		return undefined;
	}
	const normalized = normalizeType(targetShape?.asType ?? expectedType);
	return normalized && isKnownScalarType(normalized) ? normalized : undefined;
}
