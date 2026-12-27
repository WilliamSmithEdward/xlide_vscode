// Per-statement object-variable-not-set checks and tracked local discovery.

import type { MemberCompletionContext } from '../../completion/memberAccess';
import { VBA_SCALAR_OPERATORS as OPERAND_OPERATORS } from '../vbaRuleTables';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	BodyNode,
	LeafStatementNode,
	ProcedureNode,
	Span,
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { conditionOperands } from '../conditionOperands';
import { builtinNameBefore, resolveExhaustiveMemberSurface, ONE_VALUE_BUILTINS } from '../rules/shared';
import {
	defTypeOf,
	normalizeType,
	objectHoldingDefault,
	readOnlyHostDefault,
	returnAssignmentTypeFor,
	typeEnvironmentFor,
} from '../typeInference';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import { literalIntersectIsNothing, rangeMethodOwner } from './hostArguments';
import {
	bareAssignmentTarget,
	blockHeaderLineSpan,
	localsNamedWhole,
	matchParenFrom,
	setAssignmentTarget,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import type {
	LocalObjectVariable,
	ModuleObjectFacts,
	ObjectDefaultQueries,
	ObjectTypeResolver,
	ObjectVariableState,
} from './objectStateFacts';
import {
	unsetElementAccesses,
	updateElements,
	type ObjectArrayElements,
} from './objectStateArrays';
import { formatLocalizedIndefinite, t } from '../../i18n';


/** Intrinsics that read an object argument and never Set it. */
export const OBJECT_READ_ONLY_INTRINSICS: ReadonlySet<string> = new Set([
	'typename', 'vartype', 'isobject', 'isnull', 'isempty', 'ismissing', 'objptr',
]);

const MODULE_OBJECT_VARIABLE_CANDIDATES = new WeakMap<ReturnType<typeof buildModuleSymbols>, readonly VbaSymbol[]>();

function moduleObjectVariableCandidates(symbols: ReturnType<typeof buildModuleSymbols>): readonly VbaSymbol[] {
	let candidates = MODULE_OBJECT_VARIABLE_CANDIDATES.get(symbols);
	if (!candidates) {
		candidates = (symbols.root.children ?? []).filter(child =>
			child.kind === 'moduleVariable' && !child.isArray && !child.isAutoInstantiated && !!child.asType);
		MODULE_OBJECT_VARIABLE_CANDIDATES.set(symbols, candidates);
	}
	return candidates;
}

export function localObjectVariablesFor(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	resolveObjectType: ObjectTypeResolver,
): Map<string, LocalObjectVariable> {
	const out = new Map<string, LocalObjectVariable>();
	const procSym = procedureSymbolFor(symbols, proc);
	for (const child of procSym?.children ?? []) {
		// `DefObj O` then `Dim o` is an Object (issue #285).
		const asType = child.asType ?? (child.kind === 'localVariable' ? defTypeOf(symbols, child.name) : undefined);
		if (
			child.kind !== 'localVariable' ||
			child.visibility === 'Static' ||
			child.isArray === true ||
			// `Dim x As New Invoice` is instantiated on ANY access, including
			// the first one and including after `Set x = Nothing`, so it can
			// never be Nothing when a member is touched. Tracking it produced
			// error 91 warnings on code that runs.
			child.isAutoInstantiated === true ||
			resolveObjectType(asType) === undefined ||
			!asType
		) {
			continue;
		}
		out.set(child.name.toLowerCase(), { name: child.name, asType });
	}
	// `DefObj A-Z` then `o = 5` with nothing declaring o: an Object local,
	// Nothing until a Set (issue #685, measured in Excel 16.0).
	const implicit = symbols.implicitLocals?.get(proc.span.start);
	if (implicit) {
		const env = typeEnvironmentFor(symbols, proc);
		for (const lower of implicit) {
			if (!out.has(lower) && normalizeType(env.get(lower)) === 'object') {
				out.set(lower, { name: lower, asType: 'Object' });
			}
		}
	}
	// A Variant is followed only where the procedure sets it to Nothing.
	const text = source.slice(proc.span.start, proc.span.end);
	// Avoid constructing a per-variable regex when the required Set or
	// Nothing-assignment text is absent. These are necessary
	// conditions only; candidate names still use the original exact check.
	const setsNothing = /\bset\s+/i.test(text) && /=\s*nothing\b/i.test(text);
	for (const child of setsNothing ? (procSym?.children ?? []) : []) {
		const type = normalizeType(child.asType);
		if (child.kind === 'localVariable' && child.visibility !== 'Static' && !child.isArray && (type === undefined || type === 'variant')
			&& new RegExp(`\\bset\\s+${child.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*=\\s*nothing\\b`, 'i').test(text)) {
			out.set(child.name.toLowerCase(), { name: child.name, asType: 'Variant', variant: true });
		}
	}
	// A module's object variable, where the procedure sets it to Nothing and
	// no local or parameter hides it (issue #618, measured in Excel 16.0).
	const hidden = new Set([...(procSym?.children ?? []).map((child) => child.name.toLowerCase()), proc.name.toLowerCase()]);
	for (const child of setsNothing ? moduleObjectVariableCandidates(symbols) : []) {
		if (!hidden.has(child.name.toLowerCase()) && child.asType
			&& resolveObjectType(child.asType) !== undefined && new RegExp(`\\bset\\s+${child.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*=\\s*nothing\\b`, 'i').test(text)) {
			out.set(child.name.toLowerCase(), { name: child.name, asType: child.asType, module: true });
		}
	}
	const result = returnAssignmentTypeFor(proc);
	if (result && !/\(\s*\)\s*$/.test(result) && resolveObjectType(result) !== undefined && !out.has(proc.name.toLowerCase())) {
		out.set(proc.name.toLowerCase(), { name: proc.name, asType: result, letOnly: true });
	}
	return out;
}

/**
 * The Then and Else arms of a single-line If, as offsets. A nested one-line If
 * sits inside the outer Then arm, and an Else belongs to the innermost If still
 * open: in `If A Then If B Then X Else Y`, Y is B's (issue #575).
 */
function singleLineIfArms(toks: readonly VbaToken[], thenIndex: number, span: Span): { thenArm: Span; elseArm?: Span } {
	const start = span.start + toks[thenIndex].end;
	let open = 0;
	for (let i = thenIndex + 1; i < toks.length; i++) {
		const word = tokenText(toks[i]);
		if (word === 'if') {
			open++;
		} else if (word === 'else') {
			if (open === 0) {
				return { thenArm: { start, end: span.start + toks[i].start }, elseArm: { start: span.start + toks[i].end, end: span.end } };
			}
			open--;
		}
	}
	return { thenArm: { start, end: span.end } };
}

/**
 * The tracked names a single-line If's condition guards: `Not d Is Nothing`
 * guards the Then arm, `d Is Nothing` the Else arm (issue #108: the block
 * form already read the guard, the one-line form did not).
 */
function nothingGuardNames(condition: readonly VbaToken[]): { thenArm: Set<string>; elseArm: Set<string> } {
	const thenArm = new Set<string>();
	const elseArm = new Set<string>();
	for (let i = 0; i + 2 < condition.length; i++) {
		if (tokenText(condition[i + 1]) !== 'is' || tokenText(condition[i + 2]) !== 'nothing') {
			continue;
		}
		const name = tokenName(condition[i])?.toLowerCase();
		if (!name) {
			continue;
		}
		let beforeIdx = i - 1;
		while (beforeIdx >= 0 && condition[beforeIdx].rawText === '(') {
			beforeIdx--;
		}
		if (tokenText(condition[beforeIdx]) === 'not') {
			thenArm.add(name);
		} else {
			elseArm.add(name);
		}
	}
	return { thenArm, elseArm };
}

export function checkObjectVariableNotSetStatement(
	source: string,
	stmt: LeafStatementNode,
	locals: ReadonlyMap<string, LocalObjectVariable>,
	state: Map<string, ObjectVariableState>,
	setAnywhere: ReadonlySet<string>,
	memberCtx: MemberCompletionContext,
	push: PushFn,
	lets: Map<number, ObjectVariableState>,
	facts: ModuleObjectFacts,
	defaultQueries: ObjectDefaultQueries,
	elements: ObjectArrayElements = { arrays: new Map(), keys: new Map() },
): void {
	const toks = statementTokensAfterLeadingLabel(source, stmt.span);
	const head = tokenText(toks[0]);
	// `GoSub Label` runs the subroutine, which may Set any of the locals,
	// before the statement after it (issue #108).
	if (head === 'gosub' || (head === 'on' && toks.some((tok) => tokenText(tok) === 'gosub'))) {
		for (const lower of [...setAnywhere, ...elements.keys.keys()]) {
			if (state.get(lower) === 'unset') {
				state.set(lower, 'unknown');
			}
		}
		return;
	}
	// `a(0).Count` on an element never set (issue #489, measured in Excel 16.0).
	if (elements.keys.size > 0) {
		for (const hit of unsetElementAccesses(toks, elements, state)) {
			push(
				'objectVariableNotSet',
				t('vba.diag.objectState.elementOfIsNothingBeforeMember', { hit: hit.text, name: elements.arrays.get(hit.text.slice(0, hit.text.indexOf('(')).toLowerCase())?.name ?? hit.text }),
				{ start: stmt.span.start + hit.start, end: stmt.span.start + hit.end },
			);
		}
		updateElements(toks, elements, state);
	}
	// The arms of a single-line If and what its condition proves about them.
	const branches = statementAndBranchSpans(stmt);
	let guards = { thenArm: new Set<string>(), elseArm: new Set<string>() };
	let arms: { thenArm: Span; elseArm?: Span } | undefined;
	if (head === 'if' && branches.length > 1) {
		const thenIndex = toks.findIndex((tok, index) => index > 0 && tokenText(tok) === 'then');
		if (thenIndex > 0) {
			guards = nothingGuardNames(toks.slice(1, thenIndex));
			arms = singleLineIfArms(toks, thenIndex, stmt.span);
		}
	}
	const guardedAt = (name: string, offset: number): boolean => {
		const within = (span: Span | undefined): boolean =>
			span !== undefined && offset >= span.start && offset < span.end;
		return (guards.thenArm.has(name) && within(arms?.thenArm))
			|| (guards.elseArm.has(name) && within(arms?.elseArm));
	};
	// A bare `obj = value` is a Let through the object's default member
	// (issue #107), which needs an object to reach: on a variable still
	// Nothing it raises 91, the same as a member access would.
	for (const span of branches) {
		const let_ = bareAssignmentTarget(source, span);
		const lower = let_?.name.toLowerCase();
		if (!let_ || !lower || !locals.has(lower) || locals.get(lower)!.variant) {
			continue;
		}
		const letState = guardedAt(lower, let_.span.start) ? 'unknown' : state.get(lower) ?? 'unknown';
		lets.set(let_.span.start, letState);
		// A type with no default member for the Let, or one that needs an
		// argument, is set-required's to report, with the 91 when it is still
		// Nothing (issue #193): the fix there is the Set.
		const verdict = defaultQueries.verdictFor(locals.get(lower)!.asType);
		if (letState === 'unset' && verdict !== 'noDefault' && verdict !== 'argument'
			&& !objectHoldingDefault(locals.get(lower)!.asType, memberCtx) && !readOnlyHostDefault(locals.get(lower)!.asType, memberCtx)) {
			const what = locals.get(lower)!.letOnly
				? t('vba.phrase.objectStateStatement.theResult', { name: let_.name })
				: t('vba.phrase.objectStateStatement.objectVariable', { name: let_.name });
			push(
				'objectVariableNotSet',
				t('vba.diag.objectState.isNothingBeforeTheDefaultMember', { what }),
				let_.span,
			);
		}
	}
	// `If c Then` reads c's value for the condition: on c still Nothing that
	// raises 91 whatever its type's default member (issue #268, measured in
	// Excel 16.0 on a Collection). A type with no default member is
	// object-default-value's, 438 or 91 (issue #415).
	// So do a loop's condition, Select Case, IIf, Not and And (issue #424).
	for (const { index, form } of conditionOperands(toks)) {
		const lower = toks[index].rawText.toLowerCase();
		const local = locals.get(lower);
		if (local && !local.letOnly && !local.variant && state.get(lower) === 'unset' && !guardedAt(lower, stmt.span.start + toks[index].start)
			&& defaultQueries.verdictFor(local.asType) !== 'noDefault') {
			const reads = form === 'condition'
				? t('vba.phrase.objectStateStatement.readsCondition')
				: form === 'select'
					? t('vba.phrase.objectStateStatement.readsSelectCase')
					: form === 'iif'
						? t('vba.phrase.objectStateStatement.readsIif')
						: form === 'not'
							? t('vba.phrase.objectStateStatement.readsNot')
							: t('vba.phrase.objectStateStatement.readsBooleanOp');
			push(
				'objectVariableNotSet',
				t('vba.diag.objectState.objectVariableIsNothingWhenIts', { token: toks[index].rawText, reads }),
				{ start: stmt.span.start + toks[index].start, end: stmt.span.start + toks[index].end },
			);
		} else if (local && !local.variant && (form === 'condition' || form === 'iif') && state.get(lower) === 'set'
			&& normalizeType(local.asType) !== 'collection' && defaultQueries.needsIndex(local.asType)) {
			// Set, a Word Paragraphs or Tables has an Item that needs an index,
			// as a Collection's does (issue #438, measured in Word 16.0). A
			// Collection is condition-values'.
			push(
				'objectDefaultValue',
				t('vba.diag.objectState.isItsDefaultMemberItemNeeds', { token: toks[index].rawText, asType: formatLocalizedIndefinite(local.asType ?? ''), arg2: form === 'iif' ? 'IIf' : t('vba.phrase.objectStateStatement.theCondition') }),
				{ start: stmt.span.start + toks[index].start, end: stmt.span.start + toks[index].end },
			);
		}
	}
	// `x = c` reads c's default member, which needs an object: on c still
	// Nothing it raises 91 (issue #256, measured in Excel 16.0). A type with
	// no default member, or one that needs an argument, is object-default-value's.
	for (const span of branches) {
		const target = bareAssignmentTarget(source, span);
		const value = target?.valueTokens.filter((tok) => tok.kind !== 'comment') ?? [];
		const lower = value.length === 1 ? tokenName(value[0])?.toLowerCase() : undefined;
		const local = lower ? locals.get(lower) : undefined;
		if (!target || !local || local.letOnly || local.variant || locals.has(target.name.toLowerCase()) || state.get(lower!) !== 'unset'
			|| guardedAt(lower!, span.start + value[0].start) || defaultQueries.verdictFor(local.asType) !== 'lets') {
			continue;
		}
		push(
			'objectVariableNotSet',
			t('vba.diag.objectState.objectVariableIsNothingWhenIts2', { token: value[0].rawText }),
			{ start: span.start + value[0].start, end: span.start + value[0].end },
		);
	}
	// `x + 1`, `x & "a"` read x's default member as an operand: on x still
	// Nothing that raises 91 (issue #462, measured in Word and PowerPoint
	// 16.0 on a Range, the Selection and a TextRange).
	for (const span of branches) {
		const operandToks = statementTokens(source, span);
		// A Set's `=` is no operator: `Set x = y` reads neither value. Its
		// value indexed, `Set p = o(1)`, calls o's default member, which
		// needs o (issue #296, measured in Excel 16.0: 91).
		if (tokenText(operandToks[0]) === 'set' || setAssignmentTarget(source, span)) {
			const eq = operandToks.findIndex((tok) => tok.rawText === '=');
			const value = operandToks[eq + 1];
			const lower = tokenName(value)?.toLowerCase();
			const local = lower ? locals.get(lower) : undefined;
			if (eq > 0 && local && !local.letOnly && !local.variant && operandToks[eq + 2]?.rawText === '(' && state.get(lower!) === 'unset'
				&& !guardedAt(lower!, span.start + value.start) && matchParenFrom(operandToks, eq + 2) === operandToks.length - 1
				&& defaultQueries.verdictFor(local.asType) !== 'noDefault') {
				push(
					'objectVariableNotSet',
					t('vba.diag.objectState.objectVariableIsNothingWhenIts3', { value: value.rawText }),
					{ start: span.start + value.start, end: span.start + value.end },
				);
			}
			continue;
		}
		const target = bareAssignmentTarget(source, span);
		const eq = target ? operandToks.findIndex((tok) => tok.rawText === '=') : -1;
		const then = span === stmt.span && branches.length > 1 ? operandToks.findIndex((tok) => tokenText(tok) === 'then') : -1;
		const limit = then > 0 ? then : operandToks.length;
		const isOperator = (index: number): boolean => index !== eq && operandToks[index] !== undefined
			&& ((operandToks[index].kind === 'operator' && OPERAND_OPERATORS.has(operandToks[index].rawText)) || tokenText(operandToks[index]) === 'mod');
		for (let i = 0; i < limit; i++) {
			const lower = tokenName(operandToks[i])?.toLowerCase();
			const local = lower ? locals.get(lower) : undefined;
			if (!local || local.letOnly || local.variant || i === eq - 1 || operandToks[i - 1]?.rawText === '.' || operandToks[i + 1]?.rawText === '.'
				|| state.get(lower!) !== 'unset' || guardedAt(lower!, span.start + operandToks[i].start) || objectHoldingDefault(local.asType, memberCtx)) {
				continue;
			}
			const verdict = defaultQueries.verdictFor(local.asType);
			// `CStr(x)`, `Len(x)`: a whole argument of a built-in that reads one
			// value (issue #415, measured in Excel 16.0). A Collection or Names
			// there does not compile, which is collection-operand's; a type with
			// no default member is object-default-value's, 438 or 91.
			const argument = ['(', ','].includes(operandToks[i - 1]?.rawText ?? '') && [')', ','].includes(operandToks[i + 1]?.rawText ?? '')
				&& ONE_VALUE_BUILTINS.has(tokenText(operandToks[builtinNameBefore(operandToks, i)])) && verdict === 'lets';
			// `x(1)` passes the index to the default member: an Excel Range's
			// takes one, an Object is late bound, and a Collection's needs one.
			// A default that takes none, as Application's Name, does not
			// compile; a type with none is object-default-value's.
			const type = normalizeType(local.asType);
			const close = operandToks[i + 1]?.rawText === '(' ? matchParenFrom(operandToks, i + 1) : -1;
			const indexed = close > i + 2 && operandToks[close + 1]?.rawText !== '.' && (verdict === 'argument' || type === 'object' || (type === 'range' && memberCtx.model?.hostName !== 'Word' && memberCtx.model?.hostName !== 'PowerPoint'));
			const operand = operandToks[i + 1]?.rawText !== '(' && (isOperator(i - 1) || isOperator(i + 1)) && verdict === 'lets';
			if (!argument && !indexed && !operand) {
				continue;
			}
			push(
				'objectVariableNotSet',
				t('vba.diag.objectState.objectVariableIsNothingWhenIts4', { token: operandToks[i].rawText, value: indexed ? t('vba.phrase.objectStateStatement.defaultMemberIndexed') : argument ? t('vba.phrase.objectStateStatement.valueIsRead') : t('vba.phrase.objectStateStatement.defaultMemberReadOperand') }),
				{ start: span.start + operandToks[i].start, end: span.start + operandToks[i].end },
			);
		}
	}
	const passedWhole = localsNamedWhole(source, stmt.span, locals, OBJECT_READ_ONLY_INTRINSICS);
	for (const hit of unsetObjectMemberAccesses(source, stmt.span, locals, state, memberCtx)) {
		// An access after a whole pass in the same statement, as in
		// `If TryGet(obj) Then obj.Name`, runs after the callee had its chance
		// to Set it. One before the pass, as in `Load(obj.Name)`, does not.
		const passAt = passedWhole.get(hit.name.toLowerCase());
		if (passAt !== undefined && hit.span.start > passAt) {
			continue;
		}
		if (guardedAt(hit.name.toLowerCase(), hit.span.start)) {
			continue;
		}
		push(
			'objectVariableNotSet',
			t('vba.diag.objectState.objectVariableIsNothingBeforeMember', { name: hit.name }),
			hit.span,
		);
	}
	// Nothing passed to a procedure of the module that reads a member of the
	// parameter first raises 91 there (issue #343, measured in Excel 16.0).
	for (const span of branches) {
		for (const pass of nothingPassedToMemberRead(statementTokens(source, span), locals, state, facts.memberFirst)) {
			if (guardedAt(pass.name.toLowerCase(), span.start + pass.start)) {
				continue;
			}
			push(
				'objectVariableNotSet',
				t('vba.diag.objectState.objectVariableIsNothingAndReads', { name: pass.name, callee: pass.callee, read: pass.read }),
				{ start: span.start + pass.start, end: span.start + pass.end },
			);
		}
	}
	// Excel's Union takes no Nothing, first argument or any other (issue
	// #680, measured in Excel 16.0).
	if (facts.excelRangeMethods.has('union')) {
		for (const span of branches) {
			for (const hit of nothingPassedToUnion(statementTokens(source, span), locals, state)) {
				if (!guardedAt(hit.name.toLowerCase(), span.start + hit.start)) {
					push(
						'objectVariableNotSet',
						t('vba.diag.objectState.objectVariableIsNothingAndUnion', { name: hit.name }),
						{ start: span.start + hit.start, end: span.start + hit.end },
					);
				}
			}
		}
	}
	const target = setAssignmentTarget(source, stmt.span);
	if (target) {
		const lower = target.name.toLowerCase();
		if (locals.has(lower)) {
			state.set(lower, setValueState(target, locals.get(lower)!, locals, state, facts));
			return;
		}
	}
	// A Let gives a Variant a value that is no object.
	const let_ = bareAssignmentTarget(source, stmt.span)?.name.toLowerCase();
	if (let_ && locals.get(let_)?.variant) {
		state.set(let_, 'unknown');
	}
	for (const lower of passedWhole.keys()) {
		if (state.get(lower) === 'unset') {
			state.set(lower, 'unknown');
		}
	}
	// A Set in a single-line If's branch runs on one path only, so it moves an
	// unset object to 'unknown' the way a block If without Else does, not to
	// 'set' - as unallocated-dynamic-array-access reads a conditional ReDim.
	for (const branch of statementAndBranchSpans(stmt).slice(1)) {
		const lower = setAssignmentTarget(source, branch)?.name.toLowerCase();
		if (lower && locals.has(lower) && state.get(lower) === 'unset') {
			state.set(lower, 'unknown');
		}
		const letTarget = bareAssignmentTarget(source, branch)?.name.toLowerCase();
		if (letTarget && locals.get(letTarget)?.variant && state.get(letTarget) === 'unset') {
			state.set(letTarget, 'unknown');
		}
	}
}

/**
 * What a Set leaves in its target: Nothing from `Nothing`, from a local
 * still Nothing, from a Function of the module that returns Nothing
 * (issue #343), or from an Intersect of literal ranges that do not meet
 * (issue #680); a local's own state from a local; otherwise an object.
 */
function setValueState(
	target: { valueTokens: readonly VbaToken[] },
	into: LocalObjectVariable,
	locals: ReadonlyMap<string, LocalObjectVariable>,
	state: ReadonlyMap<string, ObjectVariableState>,
	facts: ModuleObjectFacts,
): ObjectVariableState {
	if (setAssignmentValueIsNothing(target)
		|| (facts.excelRangeMethods.has('intersect') && literalIntersectIsNothing(target.valueTokens))) {
		return 'unset';
	}
	const toks = target.valueTokens.filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline');
	const lower = tokenName(toks[0])?.toLowerCase() ?? '';
	const local = locals.get(lower);
	if (toks.length === 1 && local && !local.letOnly) {
		// A late-bound copy of a typed variable is runtime-member-not-found's,
		// which names the 91 with the 438 its members raise.
		const lateBound = (type: string): boolean => ['object', 'variant'].includes(normalizeType(type) ?? 'variant');
		const copied = state.get(lower) ?? 'unknown';
		return copied === 'unset' && lateBound(into.asType) && !lateBound(local.asType) ? 'unknown' : copied;
	}
	const fn = facts.nothingFunctions.get(lower);
	const called = toks.length === 1 ? fn?.params.length === 0 : toks[1]?.rawText === '(' && matchParenFrom(toks, 1) === toks.length - 1;
	return fn && called ? 'unset' : 'set';
}

/**
 * The locals still Nothing that a statement passes whole to a procedure of
 * the module whose parameter there is read with a member first:
 * `TakeC(o)`, `TakeC o`, `Call TakeC(o)`. Offsets are the statement's.
 */
function nothingPassedToMemberRead(
	toks: readonly VbaToken[],
	locals: ReadonlyMap<string, LocalObjectVariable>,
	state: ReadonlyMap<string, ObjectVariableState>,
	memberFirst: ReadonlyMap<string, ReadonlyMap<number, string>>,
): Array<{ name: string; callee: string; read: string; start: number; end: number }> {
	const out: Array<{ name: string; callee: string; read: string; start: number; end: number }> = [];
	const code = toks.filter((tok) => tok.kind !== 'comment');
	for (let i = 0; i < code.length; i++) {
		const reads = memberFirst.get(tokenName(code[i])?.toLowerCase() ?? '');
		if (!reads || code[i - 1]?.rawText === '.' || code[i - 1]?.rawText === '!') {
			continue;
		}
		// Parenthesized anywhere, or bare as the statement's first word.
		const paren = code[i + 1]?.rawText === '(' ? matchParenFrom(code, i + 1) : -1;
		const bare = paren < 0 && (i === 0 || (i === 1 && tokenText(code[0]) === 'call'));
		if (paren < 0 && !bare) {
			continue;
		}
		const args = paren > 0
			? splitTopLevelTokenGroups(code, i + 2, ',', paren)
			: splitTopLevelTokenGroups(code, i + 1, ',', code.length);
		for (const [k, read] of reads) {
			const arg = args[k];
			const lower = arg?.length === 1 ? tokenName(arg[0])?.toLowerCase() : undefined;
			const local = lower ? locals.get(lower) : undefined;
			if (!local || local.letOnly || state.get(lower!) !== 'unset') {
				continue;
			}
			out.push({ name: arg![0].rawText, callee: code[i].rawText, read, start: arg![0].start, end: arg![0].end });
		}
	}
	return out;
}

function unsetObjectMemberAccesses(
	source: string,
	span: Span,
	locals: ReadonlyMap<string, LocalObjectVariable>,
	state: ReadonlyMap<string, ObjectVariableState>,
	memberCtx: MemberCompletionContext,
): Array<{ name: string; span: Span }> {
	const toks = statementTokens(source, span);
	const out: Array<{ name: string; span: Span }> = [];
	for (let i = 0; i < toks.length - 1; i++) {
		if (toks[i + 1].rawText !== '.' || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		const name = tokenName(toks[i]);
		if (!name) {
			continue;
		}
		const lower = name.toLowerCase();
		if (!locals.has(lower) || locals.get(lower)!.letOnly || state.get(lower) !== 'unset') {
			continue;
		}
		const member = toks[i + 2] ? tokenName(toks[i + 2]) : undefined;
		if (
			member &&
			hasDefiniteMissingMember(source, span.start + toks[i + 1].end, member, memberCtx)
		) {
			continue;
		}
		out.push({
			name,
			span: { start: span.start + toks[i].start, end: span.start + toks[i].end },
		});
	}
	return out;
}

function hasDefiniteMissingMember(
	source: string,
	dotEndOffset: number,
	memberName: string,
	memberCtx: MemberCompletionContext,
): boolean {
	const surface = resolveExhaustiveMemberSurface(source, dotEndOffset, memberCtx);
	return surface !== undefined && !surface.hasMember(memberName);
}

/**
 * `With o` on an object never set, or `With a(0)` on an element of a fixed
 * array never set, whose body reaches it by a leading dot on a line that
 * always runs. `With o` alone runs; the first `.Count` raises 91 (issue
 * #295, measured in Excel 16.0).
 */
export function unsetWithObjectReceiver(
	source: string,
	node: BodyNode,
	locals: ReadonlyMap<string, LocalObjectVariable>,
	state: ReadonlyMap<string, ObjectVariableState>,
	elements: ObjectArrayElements,
): { name: string; element?: string; span: Span } | undefined {
	const header = blockHeaderLineSpan(source, node.span);
	const toks = statementTokensAfterLeadingLabel(source, header);
	if (tokenText(toks[0]) !== 'with') {
		return undefined;
	}
	const name = tokenName(toks[1]);
	if (!name) {
		return undefined;
	}
	const lower = name.toLowerCase();
	let found: { name: string; element?: string; span: Span } | undefined;
	if (toks.length === 2 && locals.has(lower) && !locals.get(lower)!.letOnly && state.get(lower) === 'unset') {
		found = { name, span: { start: header.start + toks[1].start, end: header.start + toks[1].end } };
	} else if (toks.length === 5 && toks[2].rawText === '(' && toks[3].kind === 'integerLiteral' && toks[4].rawText === ')' && elements.arrays.has(lower)
		&& state.get(`${lower}(${Number(toks[3].rawText.replace(/[%&^]$/, ''))})`) === 'unset') {
		found = { name: toks.slice(1).map((tok) => tok.rawText).join(''), element: elements.arrays.get(lower)!.name, span: { start: header.start + toks[1].start, end: header.start + toks[4].end } };
	}
	if (!found || !('body' in node) || !Array.isArray(node.body)) {
		return undefined;
	}
	const reached = (node.body as BodyNode[]).some((child) => isLeafStatement(child) && !(child.kind === 'Statement' && child.singleLineIfBranches)
		&& statementTokensAfterLeadingLabel(source, child.span).some((tok, i, line) => tok.rawText === '.' && tokenName(line[i + 1]) !== undefined
			&& (i === 0 || (line[i - 1].kind !== 'identifier' && line[i - 1].kind !== 'bracketedIdentifier' && line[i - 1].rawText !== ')' && line[i - 1].rawText !== ']' && tokenText(line[i - 1]) !== 'me'))));
	return reached ? found : undefined;
}

/** The locals still Nothing passed whole to Excel's Union: `Union(n, c)`, `Application.Union(c, n)`. */
function nothingPassedToUnion(
	toks: readonly VbaToken[],
	locals: ReadonlyMap<string, LocalObjectVariable>,
	state: ReadonlyMap<string, ObjectVariableState>,
): { name: string; start: number; end: number }[] {
	const out: { name: string; start: number; end: number }[] = [];
	for (let i = 0; i + 1 < toks.length; i++) {
		if (tokenText(toks[i]) !== 'union' || toks[i + 1].rawText !== '(' || rangeMethodOwner(toks, i) === undefined) {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		for (const arg of close > i + 2 ? splitTopLevelTokenGroups(toks, i + 2, ',', close) : []) {
			const named = arg.filter((tok) => tok.kind !== 'comment');
			const lower = named.length === 1 ? tokenName(named[0])?.toLowerCase() : undefined;
			const local = lower ? locals.get(lower) : undefined;
			if (local && !local.letOnly && !local.variant && state.get(lower!) === 'unset') {
				out.push({ name: named[0].rawText, start: named[0].start, end: named[0].end });
			}
		}
	}
	return out;
}

function setAssignmentValueIsNothing(
	target: { valueTokens: readonly VbaToken[] },
): boolean {
	const toks = target.valueTokens.filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline');
	return toks.length === 1 && tokenText(toks[0]) === 'nothing';
}
