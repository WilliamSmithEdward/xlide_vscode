// Rule family: variable and member assignment type compatibility checks.

import { sourceSetterAssignment, invalidSetterAssignmentArity } from '../setterAssignment';
import { classMemberValues } from '../../symbols/classMemberFacts';
import { projectSetterValueType, projectGetterKnownValue } from '../../completion/projectSetterValueType';
import { createAssignmentCoercionType } from '../assignmentCoercionType';
import { assignmentTargetFromTokens, assignmentTargetName } from '../../completion/assignmentTarget';
import { type MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { resolveHostEnum, hostDisplayName } from '../../host/hostModel';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, LeafStatementNode, ModuleNode, ProcedureNode, Span } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { objectLetStateAt } from './objectState';
import {
	elementOperandStartingAt,
	elementsWrittenIn,
	knownArrayShapesAt,
	moduleOptionBase,
	type FixedArrayBound,
} from './arrays';
import { functionResultAt, knownFunctionResults } from '../functionResults';
import { straightLineAssignments } from '../straightLineValues';
import { resolveVbaLibraryQualifier } from '../../runtime/vbaRuntime';
import {
	canonicalArrayElementAliasKey,
	resolveScalarPrimitiveType,
	resolveStdoleEnum,
} from '../../runtime/vbaScalarAliases';
import { procedureParamsFromSymbol } from '../../symbols/symbolModel';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { type InferredArgumentType } from '../callExtraction';
import {
	buildModuleTypeSignatures,
	createObjectDefaultQueries,
	createObjectTypeImplementationLookup,
	createProjectInterfaceSharingLookup,
	declarationShapeEnvironmentFor,
	declaredShapeForSourceBinding,
	declaredTypeForSourceBinding,
	incompatibilityReason,
	objectHoldingDefault,
	readOnlyHostDefault,
	getterMayReturnObject,
	objectLetAssignmentVerdict,
	inferArgumentType,
	defTypeOf,
	isKnownScalarType,
	knownLocalLiteralValuesAt,
	type KnownLocalValue,
	nonnumericStringArithmeticOperand,
	numericLiteralBounds,
	normalizeType,
	objectAssignmentIncompatibilityReason,
	sourceBindingTypeResolvers,
	sourceIdentifierBinding,
	sourceNameScopeFor,
	typeEnvironmentFor,
	unreachableStatementsIn,
	unwrapOuterParens,
} from '../typeInference';
import {
	activeModuleMembers,
	bareAssignmentTarget,
	firstExecutableTokenIndex,
	forEachStatement,
	statementAndBranchSpans,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
	topLevelOperatorIndex,
} from '../walker';
import { nameMentions } from './shared';
import { operatorYieldsNull } from '../nullOperators';
import { formatLocalizedIndefinite, t } from '../../i18n';
import { invalidGetterArgumentCount, readOnlyProjectDefault } from './assignmentsTargets';
import {
	type ArrayValue,
	arrayAssignmentProblem,
	arrayAssignmentToScalarSource,
	arrayOnlyVariantFunctions,
	checkArraySetterValue,
	nullFromChoice,
	projectTypeNameLookup,
} from './assignmentsArrays';
import { arrayElementTarget, checkMemberAssignmentTypes } from './assignmentsMembers';
import { spelledText } from './assignmentsText';

export function checkAssignmentTypes(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	memberCtx: MemberCompletionContext,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	const isDocumentModule = projectTypeNameLookup(memberCtx, 'document', false);
	const isFormOwner = projectTypeNameLookup(memberCtx, 'userform', true);
	const defaultQueries = createObjectDefaultQueries(memberCtx);
	const resolveObjectType = defaultQueries.resolveType;
	const shareInterfaces = createProjectInterfaceSharingLookup(memberCtx);
	const implementsType = createObjectTypeImplementationLookup();
	const objectAssignmentReason = (expected: string | undefined, actual: ReturnType<typeof inferArgumentType>) =>
		objectAssignmentIncompatibilityReason(expected, actual, memberCtx, resolveObjectType, shareInterfaces, implementsType);
	// Declared-type facts are stable within this rule invocation. Value and
	// object-state facts below still depend on the individual statement.
	const objectTypes = new Map<string, {
		isObject: boolean;
		verdict: ReturnType<typeof objectLetAssignmentVerdict>;
		holding: ReturnType<typeof objectHoldingDefault>;
		readOnlyDefault: string | undefined;
	}>();
	const objectFactsFor = (type: string) => {
		let facts = objectTypes.get(type);
		if (!facts) {
			const isObject = resolveObjectType(type) !== undefined;
			const verdict = isObject ? defaultQueries.verdictFor(type) : 'unknown';
			const holding = isObject && verdict !== 'noDefault' ? objectHoldingDefault(type, memberCtx) : undefined;
			const readOnlyDefault = isObject && !holding
				? readOnlyProjectDefault(type, defaultQueries.projectClassNamed) ?? readOnlyHostDefault(type, memberCtx)
				: undefined;
			facts = { isObject, verdict, holding, readOnlyDefault };
			objectTypes.set(type, facts);
		}
		return facts;
	};
	const checkReturnedObjectDefault = (type: string, label: string, span: Span): boolean => {
		const facts = objectFactsFor(type);
		if (facts.holding || facts.readOnlyDefault) {
			const member = facts.holding?.name ?? facts.readOnlyDefault;
			push('invalidPropertyUse', t('vba.diag.assignments.assignmentThroughReachesTheDefaultMember', { label, member, type }), span);
			return true;
		}
		if (facts.verdict === 'argument') {
			push('argumentCount', t('vba.diag.assignments.argumentNotOptionalReturnsWhoseDefault', { label, type }), span);
			return true;
		}
		if (facts.verdict === 'noDefault') {
			push('runtimeMemberNotFound', t('vba.diag.assignments.returnsWhichHasNoDefaultMember', { label, type }), span);
			return true;
		}
		return false;
	};
	// Base depends on this module/activity pass, not on a procedure or value.
	// Resolve it only when array folding needs it; zero is a cached result too.
	let optionBase: number | undefined;
	const optionBaseFor = (): number => optionBase ??= moduleOptionBase(mod, activity);
	// Null-choice shadowing checks only direct module names, not the broader
	// local/project runtime scope. At most three names are queried per pass.
	let choiceModuleNames: Map<string, boolean> | undefined;
	const choiceModuleNameDeclared = (lower: string): boolean => {
		choiceModuleNames ??= new Map();
		if (!choiceModuleNames.has(lower)) {
			choiceModuleNames.set(lower, (symbols.root.children ?? []).some((child) => child.name.toLowerCase() === lower));
		}
		return choiceModuleNames.get(lower)!;
	};
	// The Collection.Count guard considers any project surface named Collection.
	// Resolve this exact predicate only when queried, across the whole rule pass.
	let projectCollection: boolean | undefined;
	const projectDeclaresCollection = (): boolean => projectCollection ??=
		(memberCtx.projectClassMembers ?? []).some((type) => type.name.toLowerCase() === 'collection');
	const moduleSignatures = buildModuleTypeSignatures(symbols);
	// Enum assignment compatibility is a name query, not a full symbol scan
	// per assignment. Keep this index within the current rule pass.
	const enumNames = new Set([...(symbols.root.children ?? []), ...(projectVisibleSymbols ?? [])]
		.filter((symbol) => symbol.kind === 'enum')
		.flatMap(symbol => [symbol.name.toLowerCase(), `${symbol.moduleName}.${symbol.name}`.toLowerCase()]));
	const coercionType = createAssignmentCoercionType(memberCtx, enumNames);
	const arrayElementIdentity = (type: string | undefined): string => {
		const element = (type ?? 'Variant').replace(/\s*\(\s*\)\s*$/, '');
		const valueType = coercionType(element);
		const object = resolveObjectType(valueType);
		const scalar = resolveScalarPrimitiveType(normalizeType(valueType) ?? 'variant');
		// Match the existing 64-bit Office assumption used by ByRef type checks
		// and dynamic array assignment (`LONG_PTR()` = `LongPtr()`, `OLE_COLOR()` = `Long()`).
		return object ? `${object.kind}:${object.key}` : scalar === 'longptr' ? 'longlong' : scalar;
	};
	const arrayByRefIdentity = (type: string | undefined): string => {
		const element = (type ?? 'Variant').replace(/\s*\(\s*\)\s*$/, '').trim();
		const key = element.toLowerCase();
		if (enumNames.has(key)) { return `source-enum:${key.split('.').at(-1)}`; }
		const enumeration = resolveHostEnum(element.split('.').at(-1)!, memberCtx.model);
		const prefix = element.includes('.') ? element.slice(0,element.lastIndexOf('.')).toLowerCase() : undefined;
		if (enumeration && (!prefix || prefix === (enumeration.library ?? hostDisplayName(memberCtx.model)).toLowerCase())) {
			return `host-enum:${enumeration.library ?? hostDisplayName(memberCtx.model)}.${enumeration.displayName}`.toLowerCase();
		}
		const runtime = resolveVbaLibraryQualifier(element.replace(/^VBA\./i,''));
		if (runtime?.constants?.some(c => c.type === runtime.name)) { return `runtime-enum:${runtime.name.toLowerCase()}`; }
		const stdoleEnum = resolveStdoleEnum(element);
		if (stdoleEnum) { return `stdole-enum:${stdoleEnum.toLowerCase()}`; }
		const object = resolveObjectType(element);
		return object ? `${object.kind}:${object.key}` : canonicalArrayElementAliasKey(normalizeType(element) ?? 'variant');
	};
	const memberCoercionType = createAssignmentCoercionType(memberCtx);
	const setterNames = new Set([...(symbols.root.children ?? []), ...(projectVisibleSymbols ?? [])]
		.filter(symbol => symbol.kind === 'propertyLet').map(symbol => symbol.name.toLowerCase()));
	const variantArrayFunctions = arrayOnlyVariantFunctions(source, mod, activity);
	const getterNames = new Set([...(symbols.root.children ?? []), ...(projectVisibleSymbols ?? [])].filter(symbol => symbol.kind === 'propertyGet' || symbol.kind === 'function').map(symbol => symbol.name.toLowerCase()));
	let ownGetterValues: ReturnType<typeof classMemberValues> | undefined;

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		const procedure = member;
		const env = typeEnvironmentFor(symbols, member);
		const shapes = declarationShapeEnvironmentFor(symbols, member);
		const sourceNames = sourceNameScopeFor(symbols, member, projectVisibleSymbols);
		const procSym = procedureSymbolFor(symbols, member);
		// These value helpers inspect the same direct child declaration. Preserve
		// first-match semantics, but share queried names (and misses) per procedure.
		let localSymbols: Map<string, VbaSymbol> | undefined;
		const localSymbolNamed = (lower: string): VbaSymbol | undefined => {
			if (!localSymbols) {
				localSymbols = new Map();
				for (const child of procSym?.children ?? []) {
					const key = child.name.toLowerCase();
					if (!localSymbols.has(key)) { localSymbols.set(key, child); }
				}
			}
			return localSymbols.get(lower);
		};
		const { resolveExpressionType, resolveQualifiedExpressionType } =
			sourceBindingTypeResolvers(symbols, procSym, projectVisibleSymbols);
		// What a Variant holds at a statement, and how often each name is
		// written anywhere: a Variant named once is never assigned, so Empty.
		let shapesAt: ((stmt: LeafStatementNode) => ReadonlyMap<string, FixedArrayBound>) | undefined;
		let mentions: Map<string, number> | undefined;
		let reaching: ReturnType<typeof straightLineAssignments> | undefined;
		let valuesAt: ((stmt: LeafStatementNode) => ReadonlyMap<string, KnownLocalValue>) | undefined;
		let unreachable: ReadonlySet<BodyNode> | undefined;
		let written: ReadonlySet<string> | undefined;
		const arrayValueAt = (stmt: LeafStatementNode, name: string): ArrayValue | undefined => {
			const lower = name.toLowerCase();
			const local = localSymbolNamed(lower);
			const type = normalizeType(local?.asType);
			if (local?.kind !== 'localVariable' || local.visibility === 'Static' || local.isArray || (type !== undefined && type !== 'variant')) {
				return undefined;
			}
			const shape = (shapesAt ??= knownArrayShapesAt(source, symbols, procedure, activity, optionBaseFor()))(stmt).get(lower);
			if (shape) {
				return { element: shape.origin === 'Split(...)' ? 'string' : 'variant', text: t('vba.phrase.assignmentsTypes.holdsArrayFrom', { name, origin: shape.origin }) };
			}
			mentions ??= nameMentions(source, procedure, activity);
			return mentions.get(lower) === 1 ? { element: 'empty', text: t('vba.phrase.assignmentsTypes.neverAssignedEmpty', { name }) } : undefined;
		};
		forEachStatement(member.body, (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				checkAssignmentSpan(span, stmt);
			}
		}, activity);

		// `v = Null` then `s = v`: the Null a Variant local holds here, from
		// its last assignment in a straight line (issue #239). A single-line
		// If's branch sees what held before the If, less whatever the If
		// touches.
		function nullHeldAt(stmt: LeafStatementNode, span: Span, valueTokens: readonly VbaToken[]): { name: string; span: Span; returns?: boolean } | undefined {
			const value = valueTokens.filter((tok) => tok.kind !== 'comment');
			// `n = F()` with F a Function of the module returning Null (issue #448).
			const called = value.length > 0 ? functionResultAt(value, 0, knownFunctionResults(source, mod, activity), procedure, symbols) : undefined;
			if (called && called.end === value.length - 1) {
				const at = { start: span.start + value[0].start, end: span.start + value[called.end].end };
				return called.result.kind === 'null' ? { name: source.slice(at.start, at.end), span: at, returns: true } : undefined;
			}
			const name = value.length === 1 ? tokenName(value[0]) : undefined;
			if (!name) {
				return undefined;
			}
			const lower = name.toLowerCase();
			const local = localSymbolNamed(lower);
			const type = normalizeType(local?.asType);
			if (local?.kind !== 'localVariable' || local.visibility === 'Static' || local.isArray || (type !== undefined && type !== 'variant')) {
				return undefined;
			}
			reaching ??= straightLineAssignments(source, procedure.body, activity);
			const held = reaching.get(stmt)?.get(lower)?.filter((tok) => tok.kind !== 'comment');
			return held?.length === 1 && tokenText(held[0]) === 'null'
				? { name, span: { start: span.start + value[0].start, end: span.start + value[0].end } }
				: undefined;
		}

		// `n = 1 + Null`, `s = "a" + v` with v holding Null: arithmetic, `+`,
		// unary minus, Not, a comparison and Abs give Null when an operand is
		// Null, and so do Xor and Eqv; And, Or and Imp are judged only with
		// Null on every side; `&` never does (issues #324 and #556, measured
		// in Excel 16.0).
		function nullExpressionAt(stmt: LeafStatementNode, span: Span, valueTokens: readonly VbaToken[]): { text: string; span: Span } | undefined {
			const value = unwrapOuterParens(valueTokens.filter((tok) => tok.kind !== 'comment'));
			if (value.length < 2) {
				return undefined;
			}
			const holdsNull = (tok: VbaToken): boolean => tokenText(tok) === 'null'
				|| nullHeldAt(stmt, span, [tok]) !== undefined;
			const yieldsNull = (toks: readonly VbaToken[]): boolean => operatorYieldsNull(toks, holdsNull);
			return yieldsNull(value)
				? { text: value.map((tok) => tok.rawText).join(' ').replace(/ ?([()]) ?/g, '$1'), span: { start: span.start + value[0].start, end: span.start + value[value.length - 1].end } }
				: undefined;
		}

		// `s = "b"` then `n = s`: the String a local or an array element
		// is known to hold here, from its last assignment in a straight line.
		function knownStringAt(stmt: LeafStatementNode, span: Span, valueTokens: readonly VbaToken[], expected: string): InferredArgumentType | undefined {
			const value = unwrapOuterParens(valueTokens.filter((tok) => tok.kind !== 'comment'));
			if (value.length === 0 || (unreachable ??= unreachableStatementsIn(source, procedure, symbols, activity)).has(stmt)) {
				return undefined;
			}
			const valueSpan = { start: span.start + value[0].start, end: span.start + value[value.length - 1].end };
			const exprText = source.slice(valueSpan.start, valueSpan.end);
			// `n = F()` with F a Function of the module returning "abc" (issue #448).
			const called = functionResultAt(value, 0, knownFunctionResults(source, mod, activity), procedure, symbols);
			if (called && called.end === value.length - 1) {
				return called.result.kind === 'string'
					? { type: 'String', label: t('vba.phrase.assignmentsTypes.exprReturnsValue', { expr: exprText, value: JSON.stringify(called.result.value) }), span: valueSpan, stringValue: called.result.value }
					: undefined;
			}
			if (value.length === 1) {
				const lower = tokenName(value[0])?.toLowerCase();
				const known = lower ? (valuesAt ??= knownLocalLiteralValuesAt(source, procedure, symbols, activity))(stmt).get(lower) : undefined;
				if (known?.kind === 'string' && !known.contentMutated) {
					return { type: 'String', label: t('vba.phrase.assignmentsTypes.exprHoldsValue', { expr: exprText, value: JSON.stringify(known.value) }), span: valueSpan, stringValue: known.value as string };
				}
				// A `String * 3` local named nowhere else holds three Chr(0),
				// which convert to no number, Boolean or date (issue #451,
				// measured in Excel 16.0).
				const local = lower ? localSymbolNamed(lower) : undefined;
				const length = local?.kind === 'localVariable' && local.visibility !== 'Static' && !local.isArray && /^\d+$/.test(local.fixedLength ?? '') ? Number(local.fixedLength) : undefined;
				if (length !== undefined && length >= 1 && length <= 65535 && (mentions ??= nameMentions(source, procedure, activity)).get(lower!) === 1) {
					return { type: 'String', label: t('vba.phrase.assignmentsTypes.fixedStringNeverAssigned', { name: value[0].rawText, length }), span: valueSpan, stringValue: '\u0000'.repeat(length) };
				}
				return undefined;
			}
			// `"a" & "b"`, `Left("abc", 1)`, `o & 5` (issue #405). A Date written
			// as text converts back to a Date, so that target is left alone.
			const knownAt = (valuesAt ??= knownLocalLiteralValuesAt(source, procedure, symbols, activity))(stmt);
			const spelled = spelledText(value, (lower) => knownAt.get(lower), env, sourceNames, true);
			if (spelled) {
				return spelled.standIn && normalizeType(expected) === 'date'
					? undefined
					: {
						type: 'String',
						label: spelled.standIn
							? t('vba.phrase.assignmentsTypes.exprHoldsDateAsText', { expr: exprText })
							: spelled.named !== undefined
								? t('vba.phrase.assignmentsTypes.exprHoldsValue', { expr: exprText, value: spelled.named })
								: t('vba.phrase.assignmentsTypes.exprHoldsValue', { expr: exprText, value: JSON.stringify(spelled.text) }),
						span: valueSpan,
						stringValue: spelled.text,
					};
			}
			// `v = Array("1", "b")` then `n = v(1)` (issue #260).
			written ??= elementsWrittenIn(source, procedure, activity);
			if (written.has(tokenName(value[0])?.toLowerCase() ?? '')) {
				return undefined;
			}
			const shapes = (shapesAt ??= knownArrayShapesAt(source, symbols, procedure, activity, optionBaseFor()))(stmt);
			const element = elementOperandStartingAt(value, 0, shapes, optionBaseFor());
			return element && element.last === value.length - 1 && typeof element.value === 'string'
				? { type: 'String', label: t('vba.phrase.assignmentsTypes.exprHoldsValue', { expr: exprText, value: JSON.stringify(element.value) }), span: valueSpan, stringValue: element.value }
				: undefined;
		}

		// `a(0) = New Collection` with a an array As Collection: a Let into the
		// element reaches the default member Item, which needs an argument, as
		// it does into a variable (issue #306, measured in Excel 16.0).
		function checkElementLet(span: Span): void {
			const element = arrayElementTarget(source, span, symbols, procSym, projectVisibleSymbols);
			if (!element || element.usesSet) {
				return;
			}
			const declared = declaredTypeForSourceBinding(symbols, procSym, projectVisibleSymbols, element.name, 'assignmentTarget');
			const expected = declared.resolved ? declared.asType : undefined;
			const facts = expected ? objectFactsFor(expected) : undefined;
			if (facts?.readOnlyDefault) {
				push('readonlyMemberAssignment', t('vba.diag.assignments.assignmentToReachesTheDefaultMember', { label: element.label, readOnlyDefault: facts.readOnlyDefault, expected }), element.span);
				return;
			}
			if (expected && objectFactsFor(expected).verdict === 'argument') {
				push(
					'setRequired',
					t('vba.diag.assignments.assignmentToRequiresSetTheDefault', { label: element.label, expected, arg: normalizeType(expected) === 'collection' ? t('vba.vbeError.argumentNotOptional') : t('vba.vbeError.invalidUseOfProperty') }),
					element.span,
				);
			}
		}

		function checkBareGetter(span: Span): boolean {
			if (!getterNames.size) { return false; }
			const tokens = statementTokensAfterLeadingLabel(source, span);
			let first = firstExecutableTokenIndex(tokens);
			if (tokenText(tokens[first]) === 'let') { first++; }
			const root = tokenName(tokens[first]);
			if (!root || !getterNames.has(root.toLowerCase())) { return false; }
			const equals = topLevelOperatorIndex(tokens, '=');
			if (equals < 0) { return false; }
			const target = assignmentTargetFromTokens(tokens.slice(0, equals + 1)), named = target && assignmentTargetName(target);
			if (!target || named?.index !== 0) { return false; }
			const binding = sourceIdentifierBinding(symbols, procSym, projectVisibleSymbols, root, 'assignmentTarget');
			if (binding.scope === 'ambiguous' || binding.definitions.some(def => def.kind === 'propertyLet' || def.kind === 'propertySet')) { return false; }
			const getter = binding.definitions.find(def => def.kind === 'propertyGet' || def.kind === 'function');
			if (!getter || getter === procSym) { return false; }
			const declared = getter.asType ?? (getter.moduleName.toLowerCase() === symbols.moduleName.toLowerCase() ? defTypeOf(symbols, getter.name) : 'Variant');
			if (getter.kind === 'function' && !resolveObjectType(declared)) { return false; }
			const parameters = procedureParamsFromSymbol(getter);
			if (!named.indexed && parameters.some(param => !param.optional && !param.paramArray)) {
				push('argumentCount', t('vba.diag.assignments.argumentNotOptionalRequiresAGetter', { root }), {start:span.start+target[0].start,end:span.start+target[0].end});
				return true;
			}
			const resultIndexed = named.indexed && target.length > named.index + 3 && parameters.length === 0;
			const nameSpan = {start:span.start+target[0].start,end:span.start+target[0].end};
			if (!resultIndexed && invalidGetterArgumentCount(source,root,nameSpan,parameters,named.indexed?target.slice(named.index+2,-1):[],span.start)) { return true; }
			if (declared && getterMayReturnObject(declared,memberCtx) && !resultIndexed && checkReturnedObjectDefault(declared,root,nameSpan)) { return true; }
			if (getter.kind === 'function' || normalizeType(declared) !== 'variant') { return false; }

			const value = getter.moduleName.toLowerCase() === symbols.moduleName.toLowerCase()
				? (ownGetterValues ??= classMemberValues(source, symbols.root.children ?? [])).get(getter.name.toLowerCase())
				: projectGetterKnownValue(memberCtx, getter.moduleName, getter.name);
			if (value !== 'scalar' && value !== 'empty') { return false; }
			push('variantValueMisuse', t('vba.diag.assignments.hasOnlyAPropertyGetReturning', { root }), { start: span.start + target[0].start, end: span.start + target[0].end });
			return true;
		}

		function checkBareSetter(span: Span, stmt: LeafStatementNode): boolean {
			if (!setterNames.size) { return false; }
			const tokens = statementTokensAfterLeadingLabel(source, span);
			// Only names known to have a Let need syntax/binding work. If branches
			// are visited separately, so the full If span is not an assignment here.
			let first = firstExecutableTokenIndex(tokens);
			if (tokens[first]?.kind === 'keyword' && tokenText(tokens[first]) === 'if') { return false; }
			if (tokens[first]?.kind === 'keyword' && tokenText(tokens[first]) === 'let') { first++; }
			const root = tokenName(tokens[first]);
			if (!root || !setterNames.has(root.toLowerCase())) { return false; }
			const equals = topLevelOperatorIndex(tokens, '=');
			if (equals < 0) { return false; }
			const target = assignmentTargetFromTokens(tokens.slice(0, equals + 1));
			const named = target && assignmentTargetName(target);
			if (!target || named?.index !== 0) { return false; }
			const name = tokenName(target[0]);
			if (!name || !setterNames.has(name.toLowerCase())) { return false; }
			const binding = sourceIdentifierBinding(symbols, procSym, projectVisibleSymbols, name, 'assignmentTarget');
			if (binding.scope === 'ambiguous') { return false; }
			const setter = binding.definitions.find(definition => definition.kind === 'propertyLet');
			const parameter = setter?.children?.filter(child => child.kind === 'parameter').at(-1);
			const declared = parameter?.asType ?? (parameter?.moduleName.toLowerCase() === symbols.moduleName.toLowerCase() ? defTypeOf(symbols, parameter.name) : undefined)
				?? (setter && projectSetterValueType(memberCtx, setter.moduleName, setter.name));
			if (parameter?.isArray) {
				const value = tokens.slice(equals + 1);
				const actual = inferArgumentType(value, span.start, env, moduleSignatures, sourceNames,
					source, memberCtx, resolveExpressionType, resolveQualifiedExpressionType);
				checkArraySetterValue(name, declared, value, span.start, actual, coercionType, resolveExpressionType, resolveQualifiedExpressionType, push, sourceNames, projectDeclaresCollection, defaultQueries.verdictFor, (name) => arrayValueAt(stmt, name), arrayByRefIdentity);
				return true;
			}
			if (!declared) { return false; }
			const expected = coercionType(declared);
			if (!isKnownScalarType(normalizeType(expected) ?? '')) { return false; }
			const actual = inferArgumentType(tokens.slice(equals + 1), span.start, env, moduleSignatures, sourceNames,
				source, memberCtx, resolveExpressionType, resolveQualifiedExpressionType);
			const problem = arrayAssignmentProblem({ name, span: actual?.span ?? span, valueTokens: tokens.slice(equals + 1) }, span.start,
				{ asType: expected, isArray: false, isFixedArray: false }, name => declaredShapeForSourceBinding(symbols,procSym,projectVisibleSymbols,name,'expression').shape,
				name => arrayValueAt(stmt, name), () => actual, sourceNames,undefined,memberCtx,source);
			if (problem) { push(problem.code, problem.message, problem.span); return true; }
			const reason = actual && incompatibilityReason(expected, actual);
			if (reason) {
				push('assignmentTypeMismatch', t('vba.diag.assignments.assignmentToExpectsButGot', { name, declared, label: actual!.label, reason }), actual!.span);
			}
			return true;
		}

		function checkAssignmentSpan(span: Span, stmt: LeafStatementNode): void {
			const setter = sourceSetterAssignment(source, span, symbols, procSym, projectVisibleSymbols, memberCtx);
			if (setter && invalidSetterAssignmentArity(setter, source, push)) { return; }
			if (checkBareSetter(span, stmt) || checkBareGetter(span)) { return; }
			const assignment = bareAssignmentTarget(source, span);
			if (!assignment) {
				checkElementLet(span);
				return;
			}
			const targetType = declaredTypeForSourceBinding(
				symbols,
				procSym,
				projectVisibleSymbols,
				assignment.name,
				'assignmentTarget',
			);
			// `Dim a()` with no As clause is an array of Variant (issue #222).
			const untypedArray = !targetType.asType && (() => {
				const shape = declaredShapeForSourceBinding(symbols, procSym, projectVisibleSymbols, assignment.name, 'assignmentTarget');
				return shape.resolved && shape.shape?.isArray === true;
			})();
			const declaredExpected = (targetType.resolved
				? targetType.asType ?? (untypedArray ? undefined : defTypeOf(symbols, assignment.name))
				: env.get(assignment.name.toLowerCase())) ?? (untypedArray ? 'Variant' : undefined);
			// A variable As an Enum is a Long: `x = "abc"` raises 13 and
			// `x = 3000000000#` 6 (issue #436, measured in Excel 16.0).
			const expected = declaredExpected ? coercionType(declaredExpected) : undefined;
			// `Sheet1 = 5` compiles as a Let through the document's default
			// member, and a Worksheet or Workbook has none (issue #225).
			if (!expected && !targetType.resolved && isDocumentModule(assignment.name)) {
				// Word refuses `ThisDocument = 5` while compiling (issue #228).
				if (memberCtx.model?.hostName === 'Word') {
					push(
						'setRequiresObject',
						t('vba.diag.assignments.namesTheDocumentModuleItselfWhich', { name: assignment.name }),
						assignment.span,
					);
					return;
				}
				push(
					'setRequired',
					t('vba.diag.assignments.namesTheDocumentModuleItselfA', { name: assignment.name }),
					assignment.span,
				);
				return;
			}
			if (!expected) {
				return;
			}
			const resolvedTargetShape = declaredShapeForSourceBinding(
				symbols,
				procSym,
				projectVisibleSymbols,
				assignment.name,
				'assignmentTarget',
			);
			const targetShape = resolvedTargetShape.resolved
				? resolvedTargetShape.shape
				: shapes.get(assignment.name.toLowerCase());
			const objectType = targetShape?.isArray ? undefined : objectFactsFor(expected);
			if (objectType?.isObject) {
				// The VBE compiles a bare `=` to an object variable as a Let
				// through the type's default member (issue #107): `r = 5`
				// writes the Range's Value. What is reported is what the
				// default member makes of it.
				const verdict = objectType.verdict;
				// `x = 5` on a Word Paragraph: its default member Range holds an
				// object, which a Let cannot write (issue #462, measured in Word 16.0).
				// A DAO Recordset's Fields holds an object too (issue #464).
				const holding = objectType.holding;
				if (holding) {
					push(
						'invalidPropertyUse',
						t('vba.diag.assignments.assignmentToReachesTheDefaultMember2', { name: assignment.name, name2: holding.name, expected, returns: holding.returns }),
						assignment.span,
					);
					return;
				}
				// A class whose default member is a Property Get with no Let:
				// `c = 5` does not compile (issue #256, measured in Excel 16.0).
				// So does a Word Document, whose Name takes none (issue #438).
				const readOnlyDefault = objectType.readOnlyDefault;
				if (readOnlyDefault) {
					push(
						'readonlyMemberAssignment',
						t('vba.diag.assignments.assignmentToReachesTheDefaultMember3', { name: assignment.name, readOnlyDefault, expected }),
						assignment.span,
					);
					return;
				}
				if (verdict === 'argument') {
					push(
						'setRequired',
						// A Collection says "Argument not optional"; Excel's
						// collections, Hyperlinks and Workbooks among them, say
						// "Invalid use of property" (issue #221, measured).
						t('vba.diag.assignments.assignmentToRequiresSetTheDefault2', { name: assignment.name, expected, arg: normalizeType(expected) === 'collection' ? t('vba.vbeError.argumentNotOptional') : t('vba.vbeError.invalidUseOfProperty') }),
						assignment.span,
					);
				} else if (verdict === 'noDefault') {
					// While the object is Nothing the Let raises 91, and 438 only
					// once it holds one (issue #193). The object-state walk says
					// which; this rule owns the report either way, since the fix is
					// the Set.
					const state = objectLetStateAt(source, mod, procedure, symbols, memberCtx, activity, assignment.span.start, defaultQueries);
					const lower = assignment.name.toLowerCase();
					const declared = procSym?.children?.find((child) => child.name.toLowerCase() === lower)
						?? symbols.root.children?.find((child) => child.name.toLowerCase() === lower);
					const error = state === 'unset'
						? t('vba.phrase.assignmentsTypes.stillNothingError91')
						: state === 'set' || declared?.isAutoInstantiated
							? t('vba.vbeError.runtimeError438Sentence')
							: t('vba.phrase.assignmentsTypes.error438Or91WhileNothing');
					push(
						'setRequired',
						t('vba.diag.assignments.assignmentToRequiresSetHasNo', { name: assignment.name, expected, error }),
						assignment.span,
					);
				}
				return;
			}
			const arraySource = arrayAssignmentToScalarSource(
				assignment,
				span.start,
				expected,
				shapes,
				(name) => declaredShapeForSourceBinding(
					symbols,
					procSym,
					projectVisibleSymbols,
					name,
					'assignmentTarget',
				),
				(name) => declaredShapeForSourceBinding(
					symbols,
					procSym,
					projectVisibleSymbols,
					name,
					'expression',
				),
			);
			if (arraySource) {
				push(
					'arrayAssignmentToScalar',
					t('vba.diag.assignments.arrayVariableCannotBeAssignedTo', { name: arraySource.name, name2: assignment.name }),
					arraySource.span,
				);
				return;
			}
			// A dynamic Byte array takes a String whole - `b = "abc"` copies the
			// string's bytes, and a String takes the array back (issue #105,
			// measured in Excel 16.0). The element type is not what the value
			// is checked against there.

			let inferred: InferredArgumentType | undefined;
			let inferredKnown = false;
			const inferAssignment = () => {
				if (!inferredKnown) {
					inferredKnown = true;
					inferred = inferArgumentType(assignment.valueTokens,span.start,env,moduleSignatures,sourceNames,source,memberCtx,resolveExpressionType,resolveQualifiedExpressionType);
				}
				return inferred;
			};
			const arrayProblem = arrayAssignmentProblem(
				assignment,
				span.start,
				targetShape,
				(name) => {
					const resolved = declaredShapeForSourceBinding(symbols, procSym, projectVisibleSymbols, name, 'expression');
					return resolved.resolved ? resolved.shape : shapes.get(name.toLowerCase());
				},
				(name) => arrayValueAt(stmt, name),
				() => inferAssignment(),
				sourceNames,
				(name) => variantArrayFunctions.has(name.toLowerCase())
					&& !procSym?.children?.some((child) => child.name.toLowerCase() === name.toLowerCase()),
				memberCtx,source,undefined,arrayElementIdentity,
			);
			if (arrayProblem) {
				push(arrayProblem.code, arrayProblem.message, arrayProblem.span);
				return;
			}
			if (targetShape?.isArray && normalizeType(targetShape.asType) === 'byte') {
				return;
			}
			const stringArithmetic = nonnumericStringArithmeticOperand(
				expected,
				assignment.valueTokens,
				span.start,
			);
			if (stringArithmetic) {
				push(
					'stringArithmeticCoercion',
					t('vba.diag.assignments.assignmentToExpectsButThisNumeric', { name: assignment.name, expected, label: stringArithmetic.label }),
					stringArithmetic.span,
				);
				return;
			}
			const actual = inferAssignment();
			const nullCall = nullFromChoice(assignment.valueTokens, choiceModuleNameDeclared);
			if (nullCall && isKnownScalarType(normalizeType(expected) ?? '')) {
				push(
					'assignmentTypeMismatch',
					t('vba.diag.assignments.assignmentToExpectsButSoIt', { name: assignment.name, expected, why: nullCall.why }),
					{ start: span.start + nullCall.first.start, end: span.start + nullCall.last.end },
				);
				return;
			}
			const nullSource = nullHeldAt(stmt, span, assignment.valueTokens);
			if (nullSource && isKnownScalarType(normalizeType(expected) ?? '')) {
				push(
					'assignmentTypeMismatch',
					t('vba.diag.assignments.assignmentToExpectsButNullCannot', { name: assignment.name, expected, name2: nullSource.name, arg: nullSource.returns ? t('vba.phrase.assignmentsTypes.returnsNull') : t('vba.phrase.assignmentsTypes.holdsNullHere') }),
					nullSource.span,
				);
				return;
			}
			const nullValue = isKnownScalarType(normalizeType(expected) ?? '') ? nullExpressionAt(stmt, span, assignment.valueTokens) : undefined;
			if (nullValue) {
				push(
					'assignmentTypeMismatch',
					t('vba.diag.assignments.assignmentToExpectsButIsNull', { name: assignment.name, expected, nullValue: nullValue.text }),
					nullValue.span,
				);
				return;
			}
			const knownString = isKnownScalarType(normalizeType(expected) ?? '') ? knownStringAt(stmt, span, assignment.valueTokens, expected) : undefined;
			if (knownString) {
				const reason = incompatibilityReason(expected, knownString);
				if (reason) {
					push(
						'assignmentTypeMismatch',
						t('vba.diag.assignments.assignmentToExpectsButHere', { name: assignment.name, expected, label: knownString.label, arg: reason.replace(t('vba.phrase.assignmentsTypes.thisStringLiteral'), t('vba.phrase.assignmentsTypes.thisString')) }),
						knownString.span,
					);
				}
				return;
			}
			if (!actual) {
				return;
			}
			const reason = incompatibilityReason(expected, actual);
			if (!reason) {
				return;
			}
			// A constant out of the target's range overflows; its type is no
			// mismatch: `b = vbTrue` stores -1 in a Byte (issue #326).
			const bounds = actual.numericConstantName !== undefined && actual.numericValue !== undefined ? numericLiteralBounds(normalizeType(expected) ?? '') : undefined;
			push(
				'assignmentTypeMismatch',
				bounds ? t('vba.diag.assignments.assignmentToStoresWhichIsIn', { name: assignment.name, numericConstantName: actual.numericConstantName, numericValue: actual.numericValue, label: formatLocalizedIndefinite(bounds.label), min: bounds.min, max: bounds.max }) : t('vba.diag.assignments.assignmentToExpectsButGot2', { name: assignment.name, expected, label: actual.label, reason }),
				actual.span,
			);
		}
		checkMemberAssignmentTypes(
			source,
			member,
			env,
			moduleSignatures,
			sourceNames,
			memberCtx,
			memberCoercionType,
			activity,
			push,
			projectDeclaresCollection,
			isFormOwner,
			objectAssignmentReason,
			resolveObjectType,
			defaultQueries.verdictFor,
			checkReturnedObjectDefault,
			arrayValueAt,
			resolveExpressionType,
			resolveQualifiedExpressionType,
			symbols,
			projectVisibleSymbols,
			arrayByRefIdentity,
		);
	}
}
