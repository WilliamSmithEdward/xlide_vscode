// Rule family: member assignment type checks and object/array element assignment helpers.

import { sourceSetterAssignment, invalidSetterAssignmentArity } from '../setterAssignment';
import { memberParameterCounts } from '../memberParameterCounts';
import { isLeafStatement } from '../../parser/nodes';
import {
	isLateBoundTypeKey,
	resolveReceiverTypeAt,
	signatureDeclaresParameters,
	type MemberCompletion,
	type MemberCompletionContext,
} from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { getHostType, isDispatchOnlyHostType, resolveHostEnum } from '../../host/hostModel';
import { HOST_PROPERTY_ARGUMENTS } from '../../host/hostPropertyArguments';
import { formulaStringProblem, hostPropertyValueProblem, hostUnionPropertyValueProblem } from './hostPropertyValues';
import { matchParenFrom } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, LeafStatementNode, ProcedureNode, Span } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { resolveRuntimeObject } from '../../runtime/vbaRuntime';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { type CallableTypeSignature, type InferredArgumentType } from '../callExtraction';
import {
	createObjectAssignmentTypeResolver,
	declaredShapeForSourceBinding,
	incompatibilityReason,
	getterMayReturnObject,
	parseRuntimeDisplaySignature,
	objectLetAssignmentVerdict,
	inferArgumentType,
	isKnownObjectAssignmentType,
	isKnownScalarType,
	knownLocalLiteralValuesAt,
	nonnumericStringArithmeticOperand,
	normalizeType,
	SCALAR_OBJECT_ASSIGNMENT_REASON,
	resolveExactMemberCompletion,
	type SourceDeclaredTypeResolver,
	type SourceNameScope,
	type SourceQualifiedDeclaredTypeResolver,
} from '../typeInference';
import {
	firstExecutableTokenIndex,
	forEachStatement,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';
import { invalidGetterArgumentCount, memberAssignmentTarget } from './assignmentsTargets';
import { type ArrayValue, arrayAssignmentProblem, checkArraySetterValue, elementType } from './assignmentsArrays';

// These getter-only Variant properties return scalar values, never an object
// whose default property could receive a Let. Their assignments compile but
// cannot execute. Keep object-valued getters (e.g. Worksheet.UsedRange) alone.
// https://learn.microsoft.com/en-us/office/vba/api/excel.range.height
const RANGE_READONLY_VALUES = new Set(['height', 'width', 'left', 'top', 'text', 'countlarge', 'hasarray', 'hasformula']);

/**
 * The compile error the VBE gives an assignment to a read-only host property,
 * or undefined when the assignment compiles or the models cannot say which
 * error it is. Measured in Excel, Word and PowerPoint 16.0 (issue #198):
 *
 * - A property of type Variant or Object takes either statement: the value
 *   goes to whatever the property returns when the code runs.
 * - A Let to a scalar property is "Can't assign to read-only property", except
 *   on Excel's dispatch-only interfaces (Range, Shape, Font, ...), where it is
 *   "Wrong number of arguments or invalid property assignment", or
 *   "Assignment to constant not permitted" when the property takes
 *   parameters (Range.Address).
 * - A Set to an object property is "Invalid use of property". A Let to one
 *   goes to the returned object's default member, so it is not decided here.
 * - A Set to a scalar property gives the Let's error on a dispatch-only
 *   interface and "Invalid use of property" on a dual one, but "Type mismatch"
 *   when a dual property takes parameters (Word's Range.XML), and the Word,
 *   PowerPoint and Office models do not record a property's parameters. So a
 *   Set is judged on Excel's types only, whose parameters the model has.
 */
function hostReadOnlyAssignmentError(
	target: MemberCompletion,
	usesSet: boolean,
	memberCtx: MemberCompletionContext,
): string | undefined {
	if (target.kind !== 'property') {
		return undefined;
	}
	const declared = target.declaredType?.trim() ?? '';
	if (!declared || /^(?:Variant|Object)$/i.test(declared)) {
		return undefined;
	}
	const scalar = isKnownScalarType(normalizeType(declared) ?? '')
		|| resolveHostEnum(declared, memberCtx.model) !== undefined;
	const dispatchOnly = isDispatchOnlyHostType(target.owner, memberCtx.model);
	const withParameters = signatureDeclaresParameters(target.signature);
	if (!scalar) {
		return usesSet && target.returns && !withParameters ? t('vba.vbeError.invalidUseOfProperty') : undefined;
	}
	if (dispatchOnly) {
		return withParameters
			? t('vba.phrase.assignmentsMembers.assignmentToConstantNotPermitted')
			: t('vba.vbeError.wrongNumberOfArgumentsOrInvalidPropertyAssignment');
	}
	if (!usesSet) {
		return t('vba.vbeError.cantAssignToReadOnlyProperty');
	}
	const hasArgs = withParameters || HOST_PROPERTY_ARGUMENTS.has(`${target.owner}.${target.name}`.toLowerCase());
	return !hasArgs ? t('vba.vbeError.invalidUseOfProperty') : undefined;
}

/** Whether the receiver of the member ending at `offset` binds only at run time. */
export function lateBoundReceiver(source: string, offset: number, memberCtx: MemberCompletionContext): boolean {
	const receiver = resolveReceiverTypeAt(source, offset, memberCtx);
	return receiver === undefined || isLateBoundTypeKey(receiver);
}

/** A late-bound host chain with one known runtime class still has that scalar setter contract. */
function knownScalarSetterReceiver(source: string, offset: number, memberCtx: MemberCompletionContext): boolean {
	const receiver = resolveReceiverTypeAt(source, offset, memberCtx);
	if (receiver === undefined) { return false; }
	if (!isLateBoundTypeKey(receiver)) { return true; }
	const alternatives = receiver.slice('union:'.length).split('|');
	return alternatives.length === 1 && getHostType(alternatives[0], memberCtx.model) !== undefined;
}


/**
 * A Set whose value cannot be the target's type. A scalar value is refused
 * when the module compiles: "Type mismatch" into a variable (`Set r = 5`),
 * "Object required" through a Property Set (`Set h.Item = 5`). An object of
 * the wrong class compiles, and raises 13 when the Set runs, so under On
 * Error Resume Next it is handled (issue #202, measured in Excel 16.0).
 */
export function pushObjectAssignmentMismatch(
	push: PushFn,
	label: string,
	expected: string | undefined,
	actual: { label: string; span?: Span } | undefined,
	reason: string,
	fallback: Span,
	scalarError: 'typeMismatch' | 'objectRequired',
): void {
	if (reason === SCALAR_OBJECT_ASSIGNMENT_REASON) {
		const errorText = scalarError === 'typeMismatch'
			? t('vba.vbeError.typeMismatch')
			: t('vba.vbeError.objectRequired');
		push(
			'setRequiresObject',
			t('vba.diag.assignments.setAssignsAnObjectToWhich', { label, expected, arg: actual?.label, scalarError: errorText }),
			actual?.span ?? fallback,
		);
		return;
	}
	push(
		'assignmentObjectTypeMismatch',
		t('vba.diag.assignments.objectAssignmentToExpectsButGot', { label, expected, arg: actual?.label, reason }),
		actual?.span ?? fallback,
	);
}

export function checkMemberAssignmentTypes(
	source: string,
	member: ProcedureNode,
	env: ReadonlyMap<string, string>,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames: SourceNameScope,
	memberCtx: MemberCompletionContext,
	coercionType: (declared: string) => string,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	projectDeclaresCollection: () => boolean,
	isFormOwner: (name: string) => boolean,
	objectAssignmentReason: (expected: string | undefined, actual: ReturnType<typeof inferArgumentType>) => string | undefined,
	resolveObjectType: ReturnType<typeof createObjectAssignmentTypeResolver>,
	objectVerdict: (type: string | undefined) => ReturnType<typeof objectLetAssignmentVerdict>,
	checkReturnedObjectDefault: (type: string, label: string, span: Span) => boolean,
	arrayValueAt: (stmt: LeafStatementNode, name: string) => ArrayValue | undefined,
	resolveExpressionType?: SourceDeclaredTypeResolver,
	resolveQualifiedExpressionType?: SourceQualifiedDeclaredTypeResolver,
	symbols?: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols?: readonly VbaSymbol[],
	arrayByRefIdentity: (type: string | undefined) => string = elementType,
): void {
	const projectClasses = (memberCtx.projectClassMembers?.length ?? 0) > 0;
	let valuesAt: ReturnType<typeof knownLocalLiteralValuesAt> | undefined;
	let booleanNames: Set<string> | undefined;
	const checkStatement = (span: Span, stmt: BodyNode): void => {
		// A local known to hold a number, for a host property's limits (issue
		// #346). A Boolean holding True is no -1 there: Excel takes True where
		// it refuses -1, and refuses False as it does 0 (issue #630, measured
		// in Excel 16.0).
		const known = (tokens: readonly VbaToken[]): number | undefined => {
			const value = tokens.filter((tok) => tok.kind !== 'comment');
			const lower = value.length === 1 ? tokenName(value[0])?.toLowerCase() : undefined;
			const held = lower && symbols ? (valuesAt ??= knownLocalLiteralValuesAt(source, member, symbols, activity))(stmt).get(lower) : undefined;
			if (held?.kind !== 'number') {
				return undefined;
			}
			// Any direct child with this exact declared type counts, including a
			// later duplicate. Held values still come from the current statement.
			if (!booleanNames) {
				booleanNames = new Set();
				for (const child of procedureSymbolFor(symbols!, member)?.children ?? []) {
					if (child.asType?.toLowerCase() === 'boolean') {
						booleanNames.add(child.name.toLowerCase());
					}
				}
			}
			const boolean = booleanNames.has(lower!);
			return boolean && held.value !== 0 ? undefined : held.value as number;
		};
		const assignment = memberAssignmentTarget(source, span);
		if (symbols) {
			const setter = sourceSetterAssignment(source, span, symbols, procedureSymbolFor(symbols, member), undefined, memberCtx);
			if (setter && invalidSetterAssignmentArity(setter, source, () => {})) { return; }
		}
		if (!assignment) {
			return;
		}
		// `c.Count = 2` on a local Collection: Count is a Long Function (issue
		// #305, measured in Excel 16.0).
		const collectionCount = /^([A-Za-z]\w*)\.count$/i.exec(assignment.label);
		if (collectionCount && !assignment.withArguments && normalizeType(env.get(collectionCount[1].toLowerCase())) === 'collection'
			&& !projectDeclaresCollection()) {
			push(
				'readonlyMemberAssignment',
				t('vba.diag.assignments.cannotAssignToACollectionS', { label: assignment.label }),
				assignment.memberSpan,
			);
			return;
		}
		const target = resolveExactMemberCompletion(
			source,
			assignment.member,
			assignment.memberSpan.end,
			memberCtx,
		);
		if (target?.kind === 'method' && !target.sub && !assignment.usesSet
			&& !lateBoundReceiver(source, assignment.memberSpan.end, memberCtx)
			&& getterMayReturnObject(target.returns ?? target.declaredType, memberCtx)) {
			const parameters = memberParameterCounts(target.signature);
			const resultIndexed = assignment.withArguments && parameters.total === 0 && assignment.hasArguments;
			const params = target.procedureParams?.function ?? (target.signature
				? parseRuntimeDisplaySignature(target.name,target.signature).params : undefined);
			if (!resultIndexed && params && invalidGetterArgumentCount(source,target.name,assignment.memberSpan,params,assignment.argumentTokens,span.start)) { return; }
			const returned = target.returns ?? target.declaredType;
			if (!resultIndexed && returned && checkReturnedObjectDefault(returned,assignment.label,assignment.memberSpan)) { return; }
		}
		if (target?.access === 'read-only' && target.writable === undefined) {
			const vbeError = hostReadOnlyAssignmentError(target, assignment.usesSet, memberCtx);
			if (vbeError && !lateBoundReceiver(source, assignment.memberSpan.end, memberCtx)) {
				push(
					'readonlyMemberAssignment',
					t('vba.diag.assignments.cannotAssignToReadOnlyProperty', { label: assignment.label, vbeError }),
					assignment.memberSpan,
				);
			} else if (!vbeError && target.kind === 'property' && target.owner === 'Excel.Range'
				&& RANGE_READONLY_VALUES.has(target.name.toLowerCase())) {
				const alternative = /^(height|width)$/i.test(target.name)
					? ` ${t('vba.phrase.assignmentsMembers.usePropertyToChange', { property: target.name.toLowerCase() === 'height' ? 'RowHeight' : 'ColumnWidth' })}` : '';
				push('hostReadonlyValueAssignment',
					t('vba.diag.assignments.cannotAssignToReadOnlyProperty2', { label: assignment.label, alternative }),
					assignment.memberSpan);
			}
			return;
		}
		// `Range("A1").Formula = "=SUM(B1"`: a formula Excel cannot parse
		// (issue #276). A warning: a cell formatted as Text takes it.
		const formula = target && !assignment.usesSet && !assignment.withArguments ? formulaStringProblem(target, assignment.valueTokens) : undefined;
		if (formula) {
			const value = assignment.valueTokens.filter((tok) => tok.kind !== 'comment');
			push('formulaStringUnparsed', formula, { start: span.start + value[0].start, end: span.start + value[value.length - 1].end });
			return;
		}
		// `Range("A1").Font.Size = 500`: a value the host refuses (issue #204).
		if (target && target.writable === undefined && !assignment.usesSet && !assignment.withArguments) {
			const booleanFalseAccepted = (target.owner === 'Excel.Window' && target.name.toLowerCase() === 'zoom')
				|| (target.owner === 'Excel.Font' && target.name.toLowerCase() === 'underline');
			const knownForTarget = (tokens: readonly VbaToken[]): number | undefined => {
				const num = known(tokens);
				if (num === 0 && booleanFalseAccepted) {
					const val = tokens.filter((tok) => tok.kind !== 'comment');
					const lwr = val.length === 1 ? tokenName(val[0])?.toLowerCase() : undefined;
					if (lwr && booleanNames?.has(lwr)) {
						return undefined;
					}
				}
				return num;
			};
			const problem = hostPropertyValueProblem(target, assignment.valueTokens, knownForTarget);
			const value = assignment.valueTokens.filter((tok) => tok.kind !== 'comment');
			if (problem && value.length > 0) {
				push('hostPropertyValueOutOfRange', problem, { start: span.start + value[0].start, end: span.start + value[value.length - 1].end });
				return;
			}
		}
		// Host scalar setters use the same provable VBA coercions as variables.
		// Variant, Object and object-valued getters need host-specific knowledge.
		if (target?.kind === 'property' && target.access === 'read/write' && target.writable === undefined
			&& !assignment.usesSet && !assignment.withArguments && target.declaredType
			&& (isKnownScalarType(normalizeType(target.declaredType) ?? '') || resolveHostEnum(target.declaredType, memberCtx.model))
			&& knownScalarSetterReceiver(source, assignment.memberSpan.end, memberCtx)) {
			const actual = inferArgumentType(assignment.valueTokens, span.start, env, moduleSignatures,
				sourceNames, source, memberCtx, resolveExpressionType, resolveQualifiedExpressionType);
			const expected = resolveHostEnum(target.declaredType, memberCtx.model) ? 'Long' : target.declaredType;
			const arrayProblem = arrayAssignmentProblem({ name: assignment.label, span: assignment.memberSpan, valueTokens: assignment.valueTokens }, span.start,
				{ asType: expected, isArray: false, isFixedArray: false }, name => symbols ? declaredShapeForSourceBinding(symbols,procedureSymbolFor(symbols,member),projectVisibleSymbols,name,'expression').shape : undefined,
				name => isLeafStatement(stmt) ? arrayValueAt(stmt, name) : undefined, () => actual, sourceNames,undefined,memberCtx,source,'runtime');
			if (arrayProblem) { push(arrayProblem.code, arrayProblem.message, arrayProblem.span); return; }
			const reason = actual && incompatibilityReason(target.declaredType, actual);
			if (reason) {
				push('assignmentTypeMismatch', t('vba.diag.assignments.assignmentToExpectsButGot3', { label: assignment.label, declaredType: target.declaredType, label2: actual!.label, reason }), actual!.span);
				return;
			}
		}
		// `ActiveSheet.Visible = "abc"`: a receiver of several host types,
		// each refusing the value alike (issue #416).
		if ((!target || !target.owner.includes('.')) && target?.writable === undefined && !assignment.usesSet && !assignment.withArguments) {
			const resolved = resolveReceiverTypeAt(source, assignment.memberSpan.start, memberCtx);
			const parts = resolved?.startsWith('union:') ? resolved.slice('union:'.length).split('|') : [];
			const problem = parts.length > 0 ? hostUnionPropertyValueProblem(parts, assignment.member, assignment.valueTokens) : undefined;
			const value = assignment.valueTokens.filter((tok) => tok.kind !== 'comment');
			if (problem && value.length > 0) {
				push('hostPropertyValueOutOfRange', problem, { start: span.start + value[0].start, end: span.start + value[value.length - 1].end });
				return;
			}
		}
		// `Set f.T1 = Nothing`: a form's control is no variable to Set (issue
		// #226, measured in Excel 16.0: "Invalid use of property").
		if (assignment.usesSet && !assignment.withArguments && target && target.writable === undefined
			&& /^MSForms\./i.test(target.returns ?? '')
			&& isFormOwner(target.owner)) {
			push(
				'setRequiresObject',
				t('vba.diag.assignments.isAControlOnTheForm', { label: assignment.label, owner: target.owner }),
				assignment.memberSpan,
			);
			return;
		}
		// Source accessors accept their value after the index arguments as well.
		// An indexed field or array-valued property belongs to typeMembers.ts
		// and propertyUse.ts, rather than a scalar setter-value check.
		const indexedAccessor = target && (assignment.usesSet ? target.setAccessor : (target.letAccessor
			|| (target.writable === false && target.signature !== undefined
				&& (signatureDeclaresParameters(target.signature) || normalizeType(target.returns ?? target.declaredType) !== 'string'))));
		const runtimeTarget = target && resolveRuntimeObject(target.owner)?.members.some(member => member.name.toLowerCase() === target.name.toLowerCase());
		if ((!projectClasses && !runtimeTarget) || (assignment.withArguments && !indexedAccessor) || !target || target.writable === undefined || (target.isArray && !target.writeIsArray)) {
			return;
		}
		if (target.writable === false) {
			// A Let can write through the object returned by Get; it does not replace the property.
			if (!assignment.usesSet && getterMayReturnObject(target.returns ?? target.declaredType, memberCtx)) {
				const parameters = memberParameterCounts(target.signature);
				if (assignment.withArguments && parameters.total === 0 && assignment.hasArguments) { return; } // Result indexing has its own value diagnostic.
				if (!assignment.withArguments && parameters.required > 0) { return; } // Argument-count owns this target.

				const returned = target.returns ?? target.declaredType;
				const getterParams = target.procedureParams?.propertyGet;
				if (getterParams && invalidGetterArgumentCount(source,target.name,assignment.memberSpan,getterParams,assignment.argumentTokens,span.start)) { return; }
				if (returned && checkReturnedObjectDefault(returned,assignment.label,assignment.memberSpan)) { return; }
				const type = normalizeType(returned);
				if ((!type || type === 'variant') && (target.knownValue === 'scalar' || target.knownValue === 'empty')) {
					push('variantValueMisuse', t('vba.diag.assignments.hasOnlyAPropertyGetReturning2', { label: assignment.label }), assignment.memberSpan);
				}
				return;
			}
			push(
				'readonlyMemberAssignment',
				t('vba.diag.assignments.cannotAssignToReadOnlyProperty3', { label: assignment.label, arg: runtimeTarget ? ` ${t('vba.vbeError.compileErrorWithDetailSentence', { error: t('vba.vbeError.cantAssignToReadOnlyProperty') })}` : '' }),
				assignment.memberSpan,
			);
			return;
		}
		if (!assignment.usesSet && target.writeIsArray) {
			const actual = inferArgumentType(assignment.valueTokens, span.start, env, moduleSignatures, sourceNames,
				source, memberCtx, resolveExpressionType, resolveQualifiedExpressionType);
			checkArraySetterValue(assignment.label, target.writeType, assignment.valueTokens, span.start, actual, coercionType,
				resolveExpressionType, resolveQualifiedExpressionType, push, sourceNames, projectDeclaresCollection, objectVerdict, (name) => isLeafStatement(stmt) ? arrayValueAt(stmt, name) : undefined, arrayByRefIdentity);
			return; // The value is an array parameter, never a scalar value to coerce.
		}
		const declaredExpected = target.writeType ?? target.returns;
		const expected = declaredExpected ? coercionType(declaredExpected) : undefined;
		if (assignment.usesSet) {
			// A Property Set takes the Set whatever the Let and Get are typed:
			// `Set c.M = New Collection` runs beside a Long Let (issue #414).
			if (expected && isKnownScalarType(normalizeType(expected) ?? '') && !target.setAccessor) {
				push(
					'setRequiresObject',
					t('vba.diag.assignments.setAssignmentRequiresAnObjectValued', { label: assignment.label, expected }),
					assignment.memberSpan,
				);
				return;
			}
			// `Set h.Item = x` needs a Property Set; with only a Property Let
			// the VBE refuses it, "Invalid use of property" (issue #107).
			if (target.letAccessor && !target.setAccessor) {
				push(
					'setRequiresObject',
					t('vba.diag.assignments.setAssignmentToNeedsAProperty', { label: assignment.label }),
					assignment.memberSpan,
				);
				return;
			}
			const actual = inferArgumentType(
				assignment.valueTokens,
				span.start,
				env,
				moduleSignatures,
				sourceNames,
				source,
				memberCtx,
				resolveExpressionType,
				resolveQualifiedExpressionType,
			);
			const reason = objectAssignmentReason(expected, actual);
			if (reason) {
				pushObjectAssignmentMismatch(push, assignment.label, expected, actual, reason, assignment.memberSpan, 'objectRequired');
			}
			return;
		}
		// A bare `=` to a project property calls its Property Let, whatever the
		// value's type: `h.Item = New Collection` compiles with `Property Let
		// Item(ByVal v As Object)` (issue #107). Only a property with a Set
		// and no Let refuses it: "Invalid use of property".
		if (target.setAccessor && !target.letAccessor) {
			push(
				'setRequired',
				t('vba.diag.assignments.assignmentToRequiresSetTheProperty', { label: assignment.label }),
				assignment.memberSpan,
			);
			return;
		}
		if (!target.letAccessor && isKnownObjectAssignmentType(expected, memberCtx, resolveObjectType)) {
			push(
				'setRequired',
				t('vba.diag.assignments.objectAssignmentToRequiresSetBecause', { label: assignment.label, expected }),
				assignment.memberSpan,
			);
			return;
		}
		if (!expected || !isKnownScalarType(normalizeType(expected) ?? '')) {
			return; // a Let of an object or unknown type: nothing provable about the value
		}
		let inferred: InferredArgumentType | undefined;
		let inferredKnown = false;
		const inferAssignment = () => {
			if (!inferredKnown) {
				inferredKnown = true;
				inferred = inferArgumentType(assignment.valueTokens,span.start,env,moduleSignatures,sourceNames,source,memberCtx,resolveExpressionType,resolveQualifiedExpressionType);
			}
			return inferred;
		};
		const arrayProblem = arrayAssignmentProblem({ name: assignment.label, span: assignment.memberSpan, valueTokens: assignment.valueTokens }, span.start,
			{ asType: expected, isArray: false, isFixedArray: false }, name => symbols ? declaredShapeForSourceBinding(symbols,procedureSymbolFor(symbols,member),projectVisibleSymbols,name,'expression').shape : undefined,
			name => isLeafStatement(stmt) ? arrayValueAt(stmt, name) : undefined,
			() => inferAssignment(), sourceNames,undefined,memberCtx,source);
		if (arrayProblem) { push(arrayProblem.code, arrayProblem.message, arrayProblem.span); return; }
		const stringArithmetic = nonnumericStringArithmeticOperand(
			expected,
			assignment.valueTokens,
			span.start,
		);
		if (stringArithmetic) {
			push(
				'stringArithmeticCoercion',
				t('vba.diag.assignments.assignmentToExpectsButThisNumeric2', { label: assignment.label, expected, label2: stringArithmetic.label }),
				stringArithmetic.span,
			);
			return;
		}
		const actual = inferAssignment();
		if (!actual) {
			return;
		}
		const reason = incompatibilityReason(expected, actual);
		if (!reason) {
			return;
		}
		push(
			'assignmentTypeMismatch',
			t('vba.diag.assignments.assignmentToExpectsButGot4', { label: assignment.label, declaredExpected, label2: actual.label, reason }),
			actual.span,
		);
	};
	// This rule reads a statement structurally - what precedes its first `=`
	// is the target - so it takes a single-line If's branches as statements of
	// their own. Read whole, `If ok Then w.Part = 1` had the target
	// `If ok Then w.Part`, and `If w.Part = 1 Then Exit Sub`, which assigns
	// nothing, had `If w.Part`.
	forEachStatement(member.body, (stmt) => {
		for (const span of statementAndBranchSpans(stmt)) {
			checkStatement(span, stmt);
		}
	}, activity);
}

/**
 * `v(0) = x` or `Set v(0) = x` where v is a declared array: the element as
 * an assignment target, with the array's name, the span from the name to
 * the closing parenthesis, and the value.
 */
export function arrayElementTarget(
	source: string,
	span: Span,
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
): { name: string; label: string; span: Span; valueTokens: VbaToken[]; usesSet: boolean } | undefined {
	const toks = statementTokens(source, span);
	let i = firstExecutableTokenIndex(toks);
	const head = tokenText(toks[i]);
	if (head === 'set' || head === 'let') {
		i++;
	}
	const name = tokenName(toks[i]);
	if (!name || toks[i + 1]?.rawText !== '(') {
		return undefined;
	}
	const close = matchParenFrom(toks, i + 1);
	if (close < 0 || toks[close + 1]?.rawText !== '=' || close + 2 >= toks.length) {
		return undefined;
	}
	const shape = declaredShapeForSourceBinding(symbols, procSym, projectVisibleSymbols, name, 'assignmentTarget');
	if (!shape.resolved || shape.shape?.isArray !== true) {
		return undefined;
	}
	return {
		name,
		label: toks.slice(i, close + 1).map((tok) => tok.rawText).join(''),
		span: { start: span.start + toks[i].start, end: span.start + toks[close].end },
		valueTokens: toks.slice(close + 2),
		usesSet: head === 'set',
	};
}
