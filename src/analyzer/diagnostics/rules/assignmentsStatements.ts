// Rule family: missing return assignments, Set assignments, and Mid statement targets.

import { type MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { resolveHostEnum } from '../../host/hostModel';
import { matchParenFrom, splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, LeafStatementNode, ModuleNode, ProcedureNode, Span } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { heldObjectsAt } from '../heldObjects';
import { resolveVbaLibraryQualifier } from '../../runtime/vbaRuntime';
import { resolveStdoleEnum } from '../../runtime/vbaScalarAliases';
import type { VbaProcedureSignature, VbaProjectClassMember, VbaProjectClassMembers, VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import {
	type CallableParamType,
	type CallableTypeSignature,
	type CallArguments,
	extractCall,
	extractQualifiedCall,
} from '../callExtraction';
import {
	buildModuleTypeSignatures,
	createObjectAssignmentTypeResolver,
	createObjectTypeImplementationLookup,
	createProjectInterfaceSharingLookup,
	callableSignatureForCall,
	callableTypeSignaturesFor,
	declaredTypeForSourceBinding,
	inferArgumentType,
	defTypeOf,
	isKnownScalarType,
	namedArgumentSlot,
	normalizeType,
	objectAssignmentIncompatibilityReason,
	sourceBindingTypeResolvers,
	sheetsFromCollectionProperty,
	sourceNameScopeFor,
	typeEnvironmentFor,
} from '../typeInference';
import {
	activeModuleMembers,
	bareAssignmentTarget,
	declaredNameSpan,
	firstExecutableTokenIndex,
	forEachStatement,
	setAssignmentTarget,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	stripHeaderBrackets,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import { t } from '../../i18n';
import { isScalarLiteralToken } from './assignmentsTargets';
import { projectTypeNameLookup } from './assignmentsArrays';
import { arrayElementTarget, pushObjectAssignmentMismatch } from './assignmentsMembers';

/**
 * Rule: a Function/Property Get returns through its hidden return variable.
 * Falling through without assigning that variable is legal VBA, but it silently
 * returns the default value, and the VBE says nothing at all.
 *
 * Typed returns were skipped for a long time, on the reasoning that a typed
 * default might be intentional. The case that matters says otherwise: a
 * `Function ... As Double` that never names itself hands 0 to every caller, and
 * that surfaces as a wrong number rather than an error. Widening it was measured
 * over 67 modules of third-party code - 40 findings, almost all false - so it
 * arrived with the three things that made those false: a return whose FIELDS are
 * assigned counts, a class's empty body is an unimplemented interface member,
 * and a body whose work is to raise owes no return. That leaves 2.
 */
export function checkMissingReturnAssignments(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	activity: ConditionalActivityTracker | undefined,
	moduleName: string | undefined,
	implementedInterfaces: ReadonlySet<string> | undefined,
	push: PushFn,
): void {
	const moduleSignatures = callableTypeSignaturesFor(symbols, projectProcedures);
	const isInterface = moduleName !== undefined
		&& implementedInterfaces?.has(moduleName.toLowerCase()) === true;
	for (const member of activeModuleMembers(mod, activity)) {
		if (
			member.kind !== 'Procedure' ||
			(member.procKind !== 'Function' && member.procKind !== 'PropertyGet')
		) {
			continue;
		}
		if (!member.closed) {
			continue;
		}
		if (procedureHasReturnAssignment(source, member, activity, moduleSignatures)) {
			continue;
		}
		if (returnIsNotExpected(source, member, activity, isInterface)) {
			continue;
		}
		const procLabel = member.procKind === 'PropertyGet' ? 'Property Get' : 'Function';
		push(
			'missingReturnAssignment',
			t('vba.diag.assignments.hasNoReturnAssignmentVbaWill', { procLabel, name: member.name }),
			declaredNameSpan(source, member.span, member.name),
		);
	}
}

function procedureHasReturnAssignment(
	source: string,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
): boolean {
	const lower = proc.name.toLowerCase();
	let found = false;
	const assignsIn = (span: { start: number; end: number }): boolean => {
		const bare = bareAssignmentTarget(source, span);
		if (bare?.name.toLowerCase() === lower) {
			return true;
		}
		const set = setAssignmentTarget(source, span);
		if (set?.name.toLowerCase() === lower) {
			return true;
		}
		if (returnAssignedByStatementForm(source, span, lower)) {
			return true;
		}
		const call = extractCall(source, span);
		const qualifiedCall = call
			? undefined
			: extractQualifiedCall(source, span, moduleSignatures);
		const effectiveCall = call ?? qualifiedCall;
		return Boolean(
			effectiveCall && callPassesNameToByRefParam(effectiveCall, lower, moduleSignatures),
		);
	};
	forEachStatement(proc.body, (stmt) => {
		if (found) {
			return;
		}
		// The branch spans cover a single-line If, whose statements the walk
		// itself does not reach (issue #46).
		for (const span of statementAndBranchSpans(stmt)) {
			if (assignsIn(span) || assignsOwnField(source, span, lower)) {
				found = true;
				return;
			}
		}
	}, activity);
	// `For Count3 = 1 To 3` assigns the return variable as its counter (issue
	// #115): the loop is a block, not a statement the walk above visits.
	return found || forLoopAssigns(proc.body, lower, activity);
}

function forLoopAssigns(
	body: readonly BodyNode[],
	lower: string,
	activity: ConditionalActivityTracker | undefined,
): boolean {
	for (const node of body) {
		if (activity?.isInactive(node.span)) {
			continue;
		}
		if (node.kind === 'ForBlock' && node.controlVariable?.toLowerCase() === lower) {
			return true;
		}
		if ('body' in node && Array.isArray(node.body) && forLoopAssigns(node.body, lower, activity)) {
			return true;
		}
	}
	return false;
}

/**
 * The statement forms besides `Name = value` that assign a Function's return
 * variable (issue #115, each measured in Excel 16.0): `For Name = 1 To 3`
 * leaves the counter's final value, `ReDim Name(2)` sizes an array return,
 * `Line Input #f, Name`, `Input #f, Name` and `Get #f, 1, Name` read into it,
 * and `Name$ = "hi"` names it with its type-declaration character.
 */
function returnAssignedByStatementForm(source: string, span: Span, lower: string): boolean {
	const toks = statementTokens(source, span);
	const i = firstExecutableTokenIndex(toks);
	const head = tokenText(toks[i]);
	const isName = (tok: VbaToken | undefined): boolean => tokenName(tok)?.toLowerCase() === lower;
	if (head === 'for') {
		return tokenText(toks[i + 1]) === 'each' ? isName(toks[i + 2]) : isName(toks[i + 1]);
	}
	if (head === 'redim') {
		let k = i + 1;
		if (tokenText(toks[k]) === 'preserve') {
			k++;
		}
		let depth = 0;
		for (; k < toks.length; k++) {
			const raw = toks[k].rawText;
			if (raw === '(') {
				depth++;
			} else if (raw === ')') {
				depth--;
			} else if (depth === 0 && isName(toks[k]) && (k === i + 1 || tokenText(toks[k - 1]) === 'preserve' || toks[k - 1].rawText === ',')) {
				return true;
			}
		}
		return false;
	}
	if (head === 'line' || head === 'input' || head === 'get') {
		// Everything after the file number is a target (Line Input / Input) or
		// the third slot is (Get #f, rec, var); a plain name in one of them
		// is the assignment.
		return toks.slice(i + 1).some((tok, index, rest) => isName(tok) && (rest[index - 1]?.rawText === ',' ));
	}
	// `Name$ = value`: the suffix is glued to the name and the `=` follows.
	if (isName(toks[i]) && toks[i + 1] && toks[i + 1].start === toks[i].end
		&& /^[$%&!#@]$/.test(toks[i + 1].rawText) && toks[i + 2]?.rawText === '=') {
		return true;
	}
	return false;
}

/**
 * True for `Name.Field = value`, which fills in a UDT or object return field by
 * field. `utc_DateToSystemTime.utc_wYear = ...` IS the return assignment, and
 * reading only bare `Name =` counted 16 such functions in the test corpus as
 * never assigning anything.
 */
function assignsOwnField(source: string, span: Span, lower: string): boolean {
	const toks = statementTokens(source, span);
	let i = firstExecutableTokenIndex(toks);
	if (toks[i] && tokenText(toks[i]).toLowerCase() === 'let') {
		i += 1;
	}
	const name = toks[i];
	if (!name || name.rawText.toLowerCase() !== lower || toks[i + 1]?.rawText !== '.') {
		return false;
	}
	return toks.slice(i + 2).some((token) => token.kind === 'operator' && token.rawText === '=');
}

/**
 * True for a procedure that is not expected to assign a return: an empty body in
 * a CLASS (a member of an interface the class declares and does not implement)
 * or one whose work is to raise. Measured on the test corpus these account for
 * 16 of the 40 typed functions that never name themselves, every one deliberate.
 */
function returnIsNotExpected(
	source: string,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
	isInterface: boolean,
): boolean {
	let executable = 0;
	let raises = false;
	forEachStatement(proc.body, (stmt) => {
		if (raises) {
			return;
		}

		const text = source.slice(stmt.span.start, stmt.span.end).trim();
		if (!text || text.startsWith("'") || /^(Dim|Const|Static|ReDim)\b/i.test(text)) {
			return;
		}
		executable += 1;
		if (/\bErr\s*\.\s*Raise\b/i.test(text) || /^Error\s/i.test(text)) {
			raises = true;
		}
	}, activity);
	// An empty body is a stub where the module is a contract: a class that
	// another module declares with `Implements` states its members for the
	// implementer to fill in, so every one of them is empty on purpose
	// (stdICallable and stdEnumerator in the test corpus are exactly that).
	// An empty Function anywhere else is unfinished code and still reports.
	//
	// This used to ask the PARSED module kind, which only says `class` when the
	// source carries `Attribute VB_Exposed` and friends. Module text read out of
	// a project carries no attribute lines, so it never said `class` for a real
	// class module and the carve-out never fired
	// (github.com/WilliamSmithEdward/xlide_vscode/issues/60).
	return (executable === 0 && isInterface) || raises;
}

function callPassesNameToByRefParam(
	call: CallArguments,
	lowerName: string,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
): boolean {
	const sig = callableSignatureForCall(call, moduleSignatures);
	if (!sig) {
		return false;
	}
	let positionalIndex = 0;
	for (const slot of call.slots) {
		const named = namedArgumentSlot(slot);
		let param: CallableParamType | undefined;
		let valueSlot = slot;
		if (named) {
			param = sig.params.find((p) => stripHeaderBrackets(p.name).toLowerCase() === named.name.toLowerCase());
			valueSlot = named.value;
		} else {
			param = sig.params[Math.min(positionalIndex, sig.params.length - 1)];
			positionalIndex++;
		}
		if (!param?.byRef || !singleSlotNameEquals(valueSlot, lowerName)) {
			continue;
		}
		return true;
	}
	return false;
}

function singleSlotNameEquals(slot: readonly VbaToken[], lowerName: string): boolean {
	const toks = slot.filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
	return toks.length === 1 && tokenName(toks[0])?.toLowerCase() === lowerName;
}

export function checkSetAssignments(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	memberCtx: MemberCompletionContext,
	push: PushFn,
	activity?: ConditionalActivityTracker,
): ProcedureStatementVisitor {
	const isDocumentModule = projectTypeNameLookup(memberCtx, 'document', false);
	const isProjectClass = projectTypeNameLookup(memberCtx, 'class', false);
	const resolveObjectType = createObjectAssignmentTypeResolver(memberCtx);
	const shareInterfaces = createProjectInterfaceSharingLookup(memberCtx);
	const implementsType = createObjectTypeImplementationLookup();
	// Form metadata is stable within this rule invocation; query only the names
	// actually used, retaining the first matching control and missing results.
	let formResolved = false;
	let currentForm: VbaProjectClassMembers | undefined;
	let controls: Map<string, VbaProjectClassMember | undefined> | undefined;
	function formControl(lower: string): VbaProjectClassMember | undefined {
		if (!memberCtx.meProjectType) { return undefined; }
		if (!formResolved) {
			const formName = memberCtx.meProjectType.toLowerCase();
			currentForm = memberCtx.projectClassMembers?.find((type) => type.kind === 'userform' && type.name.toLowerCase() === formName);
			formResolved = true;
		}
		if (!currentForm) { return undefined; }
		controls ??= new Map();
		if (!controls.has(lower)) {
			controls.set(lower, currentForm.members.find((member) => member.name.toLowerCase() === lower && /^MSForms\./i.test(member.returns ?? '')));
		}
		return controls.get(lower);
	}
	const moduleSignatures = buildModuleTypeSignatures(symbols);
	let moduleDeclaredNames: ReadonlySet<string> | undefined;
	return (member) => {
		const env = typeEnvironmentFor(symbols, member);
		const sourceNames = sourceNameScopeFor(symbols, member, projectVisibleSymbols);
		const procSym = procedureSymbolFor(symbols, member);
		let procedureDeclaredNames: ReadonlySet<string> | undefined;
		const { resolveExpressionType, resolveQualifiedExpressionType } =
			sourceBindingTypeResolvers(symbols, procSym, projectVisibleSymbols);
		// What an Object or Variant local holds at a statement (issue #246).
		let heldAt: ReturnType<typeof heldObjectsAt> | undefined;
		return (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				checkSetSpan(span, stmt);
			}
		};

		function checkSetSpan(span: Span, stmt: LeafStatementNode): void {
			// `Set v(0) = x` into an element of a declared array is judged as
			// a Set into a variable of its element type (issue #306).
			const element = arrayElementTarget(source, span, symbols, procSym, projectVisibleSymbols);
			const target = setAssignmentTarget(source, span) ?? (element?.usesSet ? element : undefined);
			if (!target) {
				return;
			}
			const targetDeclaredType = declaredTypeForSourceBinding(
				symbols,
				procSym,
				projectVisibleSymbols,
				target.name,
				'assignmentTarget',
			);
			// `Set Sheet1 = Nothing`: a document's name is no variable to Set
			// (issue #225, measured in Excel 16.0).
			if (!targetDeclaredType.resolved && isDocumentModule(target.name)) {
				push(
					'setRequiresObject',
					t('vba.diag.assignments.namesTheDocumentModuleItselfWhich2', { name: target.name }),
					target.span,
				);
				return;
			}
			// `Set Answer = Nothing` inside the form: a control is no
			// variable to Set (issue #315, measured in Excel 16.0).
			const lowerTarget = target.name.toLowerCase();
			// Only a form context needs this exact direct-declaration shadow check.
			// Keep it local to this invocation: project names and enum members
			// in the broader runtime shadow scope do not count as declarations here.
			const declaredHere = !!memberCtx.meProjectType && (
				(procedureDeclaredNames ??= new Set((procSym?.children ?? []).map((symbol) => symbol.name.toLowerCase()))).has(lowerTarget)
				|| (moduleDeclaredNames ??= new Set((symbols.root.children ?? []).map((symbol) => symbol.name.toLowerCase()))).has(lowerTarget)
			);
			const control = declaredHere ? undefined : formControl(lowerTarget);
			if (control) {
				push(
					'setRequiresObject',
					t('vba.diag.assignments.isAControlOnThisForm', { name: target.name }),
					target.span,
				);
				return;
			}
			const expected = (targetDeclaredType.resolved
				? targetDeclaredType.asType
				: env.get(target.name.toLowerCase())) ?? defTypeOf(symbols, target.name);
			const targetType = normalizeType(expected);
			// `Set t = Prompt` with t As MSForms.TextBox and Prompt a Label on
			// this form (issue #315, measured in Excel 16.0: 13).
			const controlClass = /^(?:msforms\.)?(textbox|label|listbox|combobox|checkbox|optionbutton|togglebutton|commandbutton|frame|multipage|tabstrip|scrollbar|spinbutton|image)$/i.exec(expected?.trim() ?? '')?.[1]?.toLowerCase();
			// Both target extractors slice significant statement tokens.
			const value = target.valueTokens;
			const valueControl = controlClass && value.length === 1 && tokenName(value[0]) && !env.has(tokenName(value[0])!.toLowerCase())
				? formControl(tokenName(value[0])!.toLowerCase())
				: undefined;
			const valueClass = valueControl?.returns?.slice('MSForms.'.length).toLowerCase();
			if (valueControl && valueClass && valueClass !== controlClass) {
				push(
					'assignmentObjectTypeMismatch',
					t('vba.diag.assignments.objectAssignmentToExpectsButIs', { name: target.name, expected, token: value[0].rawText, returns: valueControl.returns }),
					{ start: span.start + value[0].start, end: span.start + value[0].end },
				);
				return;
			}
			// `Set v = 5` and `Set v = n` (where n is scalar) are refused whatever v is
			// ("Object required", issue #125, measured in Excel 16.0).
			if (!targetType || targetType === 'variant') {
				const signedScalarLiteral = value.length === 2
					&& (value[0].rawText === '-' || value[0].rawText === '+')
					&& isScalarLiteralToken(value[1]);
				if ((value.length === 1 && isScalarLiteralToken(value[0])) || signedScalarLiteral) {
					const lastTok = value[value.length - 1];
					const shown = value.map((t) => t.rawText).join('');
					push(
						'setRequiresObject',
						t('vba.diag.assignments.setAssignsAnObjectReferenceBut', { shown }),
						{ start: span.start + value[0].start, end: span.start + lastTok.end },
					);
					return;
				}
				if (value.length === 1 && value[0].kind === 'identifier') {
					const rhsType = normalizeType(env.get(value[0].rawText.toLowerCase()));
					if (rhsType && isKnownScalarType(rhsType)) {
						push(
							'setRequiresObject',
							t('vba.diag.assignments.setAssignsAnObjectReferenceBut2', { token: value[0].rawText, value: env.get(value[0].rawText.toLowerCase()) }),
							{ start: span.start + value[0].start, end: span.start + value[0].end },
						);
						return;
					}
				}
			}
			const isNonObjectUserType = targetType !== undefined && expected !== undefined && (
				(symbols.root.children ?? []).some((child) => (child.kind === 'enum' || child.kind === 'type') && child.name.toLowerCase() === targetType)
				|| (projectVisibleSymbols ?? []).some((sym) => (sym.kind === 'enum' || sym.kind === 'type') && sym.name.toLowerCase() === targetType)
				|| resolveHostEnum(expected, memberCtx.model) !== undefined
				|| resolveVbaLibraryQualifier(expected.replace(/^VBA\./i, ''))?.constants !== undefined
				|| resolveStdoleEnum(expected) !== undefined
			);
			if (isNonObjectUserType) {
				push(
					'setRequiresObject',
					t('vba.diag.assignments.setAssignsAnObjectReferenceBut3', { name: target.name, expected }),
					target.span,
				);
				return;
			}
			if (!targetType || !isKnownScalarType(targetType)) {
				if (!resolveObjectType(expected)) {
					return;
				}
				const actual = inferArgumentType(
					target.valueTokens,
					span.start,
					env,
					moduleSignatures,
					sourceNames,
					source,
					memberCtx,
					resolveExpressionType,
					resolveQualifiedExpressionType,
				);
				let shown = actual;
				let reason = objectAssignmentIncompatibilityReason(
					expected,
					actual,
					memberCtx,
					resolveObjectType,
					shareInterfaces,
					implementsType,
				);
				// `Set o = New Flat1` then `Set c = o`: the class an Object holds
				// is checked as the Set runs (issue #246, measured in Excel 16.0).
				if (!reason && value.length === 1 && tokenName(value[0])) {
					heldAt ??= heldObjectsAt(source, member, symbols, activity);
					const held = heldAt(stmt).classes.get(tokenName(value[0])!.toLowerCase());
					if (held) {
						shown = { type: held, label: t('vba.phrase.assignmentsStatements.holdsClassHere', { name: value[0].rawText, className: held }), span: { start: span.start + value[0].start, end: span.start + value[0].end } };
						reason = objectAssignmentIncompatibilityReason(expected, shown, memberCtx, resolveObjectType, shareInterfaces, implementsType);
					}
				}
				// `Set c = ActiveSheet`: a Worksheet or a Chart, never a
				// Collection or a class of the project (issue #306, measured in
				// Excel 16.0: 13).
				if (!reason && value.length === 1 && tokenText(value[0]) === 'activesheet' && !sourceNames.runtimeShadows.has('activesheet')
					&& (targetType === 'collection' || (targetType !== undefined && isProjectClass(targetType)))) {
					shown = { type: 'Object', label: t('vba.phrase.assignmentsStatements.activeSheetLabel'), span: { start: span.start + value[0].start, end: span.start + value[0].end } };
					reason = t('vba.phrase.assignmentsStatements.activeSheetNever', { expected });
				}
				const sheets = reason ? undefined : sheetsFromCollectionProperty(value, expected, sourceNames, memberCtx);
				if (sheets) {
					shown = { type: 'Excel.Sheets', label: t('vba.phrase.assignmentsStatements.returnsSheetsObject', { text: sheets.text }), span: { start: span.start + value[0].start, end: span.start + value[value.length - 1].end } };
					reason = t('vba.phrase.assignmentsStatements.worksheetsChartsReturnSheets', { collection: sheets.collection });
				}
				if (reason) {
					pushObjectAssignmentMismatch(push, target === element ? element.label : target.name, expected, shown, reason, target.span, 'typeMismatch');
				}
				return;
			}
			if (target === element) {
				return; // an element of a scalar array, which the VBE has not been asked about
			}
			push(
				'setRequiresObject',
				t('vba.diag.assignments.setAssignmentRequiresAnObjectVariable', { name: target.name, expected }),
				target.span,
			);
		}
	};
}

/**
 * Rule: the target of a `Mid`/`Mid$`/`MidB`/`MidB$` replacement statement
 * (MS-VBAL §5.4.3.4) must be a writable String variable. A string-literal
 * target - `Mid$("abc", 2, 3) = "XY"` - is a compile error (oracle-verified
 * `mid_stmt_literal_target_probe`, `mid_stmt_no_suffix_literal_target_probe`,
 * `midb_stmt_literal_target_probe`; the variable-target control
 * `mid_stmt_variable_target_probe` is accepted).
 *
 * No-FP scope: fires only when a statement's first executable token is
 * `mid`/`midb` (optionally followed by the `$` type-character), immediately
 * followed by `(`, whose matching `)` is followed by a top-level `=`, and whose
 * first argument slot is exactly one string-literal token.
 *
 * Conservative shadowing guard: if the module names `mid`/`midb` in ANY
 * declaration form - a symbol-table entry (Dim/Static/Const/parameter/Function/
 * Property) or an implicit `ReDim` array declaration - the rule stays silent for
 * the whole module. The oracle confirms no shadow form makes a literal-target
 * Mid valid (`mid_shadow_dim_array_probe`, `mid_shadow_redim_implicit_probe`,
 * `mid_shadow_property_let_probe` all compile-error), so this guard is belt-and-
 * suspenders: it cannot prevent a real false positive, but it keeps the rule from
 * touching any module that even mentions a user `Mid` without a binder.
 */
export function checkMidStatementLiteralTarget(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	if (moduleShadowsMidIntrinsic(symbols) || moduleRedimDeclaresMidIntrinsic(source, mod, activity)) {
		return;
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachStatement(member.body, (stmt) => {
			const hit = midStatementLiteralTargetViolation(source, stmt.span);
			if (hit) {
				push('midStatementLiteralTarget', hit.message, hit.span);
			}
		}, activity);
	}
}

/** Suffix-stripped, lower-cased word for a token (keyword or identifier). */
function midBaseWord(tok: VbaToken | undefined): string {
	if (!tok) {
		return '';
	}
	return (tokenName(tok) ?? tok.rawText).toLowerCase().replace(/[$%&!#@]$/, '');
}

/** True when a module declares any symbol that shadows the Mid/MidB intrinsic. */
function moduleShadowsMidIntrinsic(symbols: ReturnType<typeof buildModuleSymbols>): boolean {
	return symbols.all.some((sym) => {
		const base = sym.name.toLowerCase().replace(/[$%&!#@]$/, '');
		return base === 'mid' || base === 'midb';
	});
}

/**
 * True when a module implicitly declares an array named `mid`/`midb` via a
 * `ReDim` with no prior `Dim` (the symbol builder models declared variable groups
 * only, so a ReDim-only name is absent from `symbols.all`).
 */
function moduleRedimDeclaresMidIntrinsic(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
): boolean {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		let found = false;
		forEachStatement(member.body, (stmt) => {
			if (found) {
				return;
			}
			const toks = statementTokensAfterLeadingLabel(source, stmt.span);
			if (midBaseWord(toks[0]) !== 'redim') {
				return;
			}
			const start = midBaseWord(toks[1]) === 'preserve' ? 2 : 1;
			for (const group of splitTopLevelTokenGroups(toks, start, ',')) {
				const base = midBaseWord(group[0]);
				if (base === 'mid' || base === 'midb') {
					found = true;
					return;
				}
			}
		}, activity);
		if (found) {
			return true;
		}
	}
	return false;
}

function midStatementLiteralTargetViolation(
	source: string,
	span: Span,
): { span: Span; message: string } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (toks.length === 0) {
		return undefined;
	}
	// Strip a trailing type-character so both lexings of `Mid$` are handled: a
	// single `Mid$` token, or `Mid` followed by a separate `$` token (below).
	const head = midBaseWord(toks[0]);
	if (head !== 'mid' && head !== 'midb') {
		return undefined;
	}
	let parenIndex = 1;
	if (toks[parenIndex]?.rawText === '$') {
		parenIndex = 2;
	}
	if (toks[parenIndex]?.rawText !== '(') {
		return undefined;
	}
	const close = matchParenFrom(toks, parenIndex);
	if (close <= parenIndex + 1) {
		return undefined; // empty or unbalanced argument list
	}
	// The Mid replacement-statement form: the matching `)` is followed by `=`.
	if (toks[close + 1]?.rawText !== '=') {
		return undefined;
	}
	const argToks = toks.slice(parenIndex + 1, close);
	const slots = splitTopLevelTokenGroups(argToks, 0, ',');
	const target = slots[0];
	// A number is no more a target than a string is: `Mid(5, 1) = "x"` is a
	// "Syntax error" as well (issue #213, measured in Excel 16.0).
	const literalKinds = ['stringLiteral', 'integerLiteral', 'floatLiteral'];
	if (!target || target.length !== 1 || !literalKinds.includes(target[0].kind)) {
		return undefined; // target is not exactly one literal
	}
	return {
		span: { start: span.start + target[0].start, end: span.start + target[0].end },
		message:
			t('vba.diag.assignments.theTargetOfAMidStatement', { arg: target[0].kind === 'stringLiteral' ? t('vba.phrase.assignmentsStatements.stringLiteral') : t('vba.phrase.assignmentsStatements.number') }),
	};
}
