// Rule family: bare builtin reads, missing members, and unknown/non-callable call statements.

import { detectEol, VBA_IDENTIFIER_NAME_RE } from '../../../vbaSourceScan';
import { type HostObjectModel } from '../../host/excelObjectModel';
import { STDOLE_FUNCTION_SIGNATURES } from '../../host/stdoleLibrary';
import { bareCallStatementTarget as callStatementTarget } from '../../call/callContext';
import {
	privateMemberOwnerAt,
	projectClassMemberAt,
	projectTypeAt,
	resolveMemberPresenceSurfaceAt,
	type MemberCompletionContext,
} from '../../completion/memberAccess';
import { MSFORMS_FORM_CONTROL_MEMBERS } from '../../host/msFormsFormControlMembers';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { resolveHostConstant, resolveHostEnum, resolveHostGlobal, resolveHostGlobalMember } from '../../host/hostModel';
import { isReservedIdentifier } from '../../lexer/keywordTable';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ModuleNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import {
	resolveRuntimeConstant,
	resolveRuntimeFunction,
	resolveRuntimeObject,
	type VbaRuntimeFunction,
} from '../../runtime/vbaRuntime';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { FormControlInfo } from '../../symbols/projectIndex';
import { type ModuleSymbolKind, type VbaProjectClassMembers, type VbaSymbol } from '../../symbols/symbolModel';
import {
	applicationMemberNames,
	designerClassMemberNames,
	procedureSymbolFor,
	type PushFn,
	type VbaDiagnosticData,
} from '../analysisContext';
import { t } from '../../i18n';
import { type CallArguments, extractCall, isNamedSlot } from '../callExtraction';
import {
	isKnownScalarType,
	isNonCallableSymbol,
	normalizeType,
	sourceIdentifierBinding,
	sourceIdentifierBound,
} from '../typeInference';
import {
	activeModuleMembers,
	bareAssignmentTarget,
	firstExecutableTokenIndex,
	forEachStatement,
	forEachVariableGroup,
	matchParenFrom,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';

/**
 * Rule: a VBA library procedure named bare where a value goes (issue #318,
 * measured in Excel 16.0, with or without Option Explicit). One that needs an
 * argument, `Main = Left` or `TypeName(Kill)`, is "Argument not optional"; a
 * statement that takes none, `Main = Beep` or `Reset`, is "Expected Function
 * or variable". One whose arguments are all optional, Now or Timer, gives its
 * value. A name the module, the project, the host or the module's own object
 * declares is theirs.
 */
export function checkBuiltinsReadBare(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	moduleKind: ModuleSymbolKind | undefined,
	hostModel: HostObjectModel | undefined,
	designerClass: string | undefined,
	implicitMembers: readonly { name: string; type: string }[] | undefined,
	push: PushFn,
	ownMembers: ReadonlySet<string> = new Set(),
): void {
	if (moduleKind === 'userform' && implicitMembers === undefined) {
		return;
	}
	const appMembers = applicationMemberNames(hostModel);
	const designerMembers = designerClassMemberNames(designerClass, hostModel);
	const implicitNames = new Set((implicitMembers ?? []).map((member) => member.name.toLowerCase()));
	const explicit = hasOptionExplicit(mod, activity);
	const builtin = (name: string, procSym: VbaSymbol | undefined): VbaRuntimeFunction | undefined => {
		const lower = name.toLowerCase();
		if (appMembers.has(lower) || designerMembers.has(lower) || ownMembers.has(lower) || implicitNames.has(lower)
			|| sourceIdentifierBound(symbols, procSym, projectVisibleSymbols, name, 'expression')
			|| resolveHostGlobal(name, hostModel) !== undefined || resolveHostGlobalMember(name, hostModel) !== undefined
			|| resolveHostConstant(name, hostModel) !== undefined || resolveHostEnum(name, hostModel) !== undefined
			|| resolveRuntimeConstant(name) !== undefined || resolveRuntimeObject(name) !== undefined) {
			return undefined;
		}
		return resolveRuntimeFunction(name);
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const procSym = procedureSymbolFor(symbols, member);
		const redim = redimTargetNamesIn(source, member.body, activity);
		forEachStatement(member.body, (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				const toks = statementTokens(source, span);
				const assignment = bareAssignmentTarget(source, span);
				const valueFrom = assignment && assignment.valueTokens.length > 0 ? toks.findIndex((tok) => tok.start === assignment.valueTokens[0].start) : -1;
				let depth = 0;
				toks.forEach((tok, i) => {
					depth += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
					const next = toks[i + 1]?.rawText;
					// A name after AddressOf is addressof-misuse's (issue #299).
					if (tok.kind !== 'identifier' || (depth === 0 && (valueFrom < 0 || i < valueFrom)) || ['.', '!'].includes(toks[i - 1]?.rawText ?? '') || tokenText(toks[i - 1]) === 'addressof'
						|| ['(', '.', '!', ':=', '$'].includes(next ?? '') || redim.has(tok.rawText.toLowerCase())) {
						return;
					}
					const runtime = builtin(tok.rawText, procSym);
					if (!runtime) {
						return;
					}
					const at = { start: span.start + tok.start, end: span.start + tok.end };
					// `Line` and `Name` open statements and name no procedure: read as a
					// value under Option Explicit, each is "Variable not defined".
					if (runtime.name === 'Line' || runtime.name === 'Name') {
						if (explicit) {
							push('undeclaredVariable', t('vba.diag.undeclaredStatementKeyword', { name: tok.rawText, statement: runtime.name }), at);
						}
						return;
					}
					const required = runtimeRequiredCount(runtime);
					if (required > 0) {
						push(
							'argumentCount',
							required === 1
								? t('vba.diag.runtimeNeedsOneArgument', { name: tok.rawText })
								: t('vba.diag.runtimeNeedsMultipleArguments', { name: tok.rawText, count: required }),
							at,
						);
					} else if (runtime.kind === 'statement') {
						push('subUsedAsValue', t('vba.diag.statementUsedAsValue', { name: tok.rawText }), at);
					}
				});
			}
		}, activity);
	}
}

/** How many arguments a library procedure needs: those not in brackets, from its signature. */
function runtimeRequiredCount(runtime: VbaRuntimeFunction): number {
	if (runtime.params) {
		return runtime.params.filter((param) => !param.optional && !param.paramArray).length;
	}
	const open = runtime.signature.indexOf('(');
	const list = open >= 0
		? runtime.signature.slice(open + 1, runtime.signature.indexOf(')', open))
		: runtime.signature.slice(runtime.name.length);
	return list.split(',').map((part) => part.trim()).filter((part) => part !== '' && !part.startsWith('[') && !/^(ParamArray|Optional)\b/i.test(part)).length;
}

/** Per-statement rule: rides the shared procedure-statement walk (audit #0). */
export function checkMemberNotFound(
	source: string,
	memberCtx: MemberCompletionContext,
	push: PushFn,
): ProcedureStatementVisitor {
	return (procedure) => {
		// Names a bare control reference would lose to: the procedure's
		// parameters and locals.
		const ownNames = new Set(procedure.params.map((param) => param.name.toLowerCase()));
		forEachVariableGroup(procedure.body, (group) => {
			for (const decl of group.declarations) {
				ownNames.add(decl.name.toLowerCase());
			}
		});
		return (stmt) => {
		for (const ref of memberAccessReferences(source, stmt.span)) {
			const surface = resolveMemberPresenceSurfaceAt(
				source,
				ref.dotEndOffset,
				memberCtx,
			);
			const hasMember = surface?.hasMember(ref.member) === true;
			// The compiler binds Err's members late: `Err.Nope` compiles, and
			// raises 438 when it runs (measured in Excel 16.0).
			const lateBound = surface?.owner.toLowerCase() === 'err';
			if (!surface?.exhaustive || hasMember || lateBound) {
				const form = projectMemberFormProblem(source, ref, memberCtx);
				if (form) {
					push('argumentCount', form, ref.memberSpan);
					continue;
				}
				const control = formControlWithoutMember(source, ref, memberCtx, ownNames);
				if (control) {
					push(
						'memberNotFound',
						t('vba.diag.formControlMemberNotFound', {
							control: control.name,
							member: ref.member,
							controlType: control.type.replace(/^MSForms\./, ''),
						}),
						ref.memberSpan,
					);
					continue;
				}
				// A known public member cannot be private, even on a partial surface.
				const owner = hasMember ? undefined
					: privateMemberOwnerAt(source, ref.dotEndOffset, ref.member, memberCtx);
				if (owner) {
					push(
						'memberNotFound',
						t('vba.diag.privateMemberNotFound', { owner, member: ref.member }),
						ref.memberSpan,
					);
				}
				continue;
			}
			push(
				'memberNotFound',
				t('vba.diag.memberNotFound', { owner: surface.owner, member: ref.member }),
				ref.memberSpan,
			);
		}
		};
	};
}

interface MemberAccessReference {
	member: string;
	memberSpan: Span;
	dotEndOffset: number;
	/** The statement's tokens, and where the member is among them. */
	toks: readonly VbaToken[];
	index: number;
}

/**
 * A class member used in a form the VBE refuses while compiling (issue #224,
 * measured in Excel 16.0):
 *
 *  - A property whose Get takes a required index, used without one:
 *    `Main = c.Idx`, `c.Idx = 5`. "Argument not optional".
 *  - A Public field of a value type given arguments: `c.Field(1)` is "Wrong
 *    number of arguments or invalid property assignment", and as the target
 *    of a Let, `c.Field(1) = 5`, "Can't assign to read-only property". A
 *    Variant, Collection or Object field takes them, and `c.Field()` compiles.
 */
function projectMemberFormProblem(source: string, ref: MemberAccessReference, memberCtx: MemberCompletionContext): string | undefined {
	const next = ref.toks[ref.index + 1];
	if (next?.rawText === '.' || tokenText(ref.toks[0]) === 'set') {
		return undefined;
	}
	const member = projectClassMemberAt(source, ref.dotEndOffset, ref.member, memberCtx);
	if (!member || member.kind !== 'property') {
		return undefined;
	}
	if (next?.rawText === '=' && member.letAccessor && member.procedureParams?.propertyLet) { return undefined; }

	if (member.signature !== undefined) {
		const open = member.signature.indexOf('(');
		const firstParam = open >= 0 ? member.signature.slice(open + 1).trimStart() : '';
		const indexRequired = firstParam.length > 0 && !firstParam.startsWith(')') && !firstParam.startsWith('[') && !/^ParamArray\b/i.test(firstParam);
		return indexRequired && next?.rawText !== '('
			? t('vba.direct.undeclaredCalls.propertyTakesIndex', { name: member.name, signature: member.signature })
			: undefined;
	}
	if (member.isArray) { return undefined; }

	const field = member.writable === true && !member.letAccessor && !member.setAccessor;
	const type = normalizeType(member.returns);
	if (!field || type === undefined || type === 'variant' || !isKnownScalarType(type) || next?.rawText !== '(') {
		return undefined;
	}
	const close = matchParenFrom(ref.toks, ref.index + 1);
	if (close !== ref.index + 2 && close > 0) {
		const assigned = ref.toks[close + 1]?.rawText === '=' && ref.index === (ref.toks[0]?.rawText === '.' ? 1 : 2);
		return assigned
			? t('vba.direct.undeclaredCalls.scalarFieldIndexedAssign', { name: member.name, returnType: member.returns })
			: t('vba.direct.undeclaredCalls.scalarFieldWithArgs', { name: member.name, returnType: member.returns });
	}
	return undefined;
}

/**
 * A form's control reached through the form, with a member its class lacks:
 * `f.T1.Nope`, `Me.T1.Nope`, a bare `T1.Nope` inside the form. The VBE binds
 * those while compiling for the classes in MSFORMS_FORM_CONTROL_MEMBERS; a
 * variable declared As MSForms.TextBox, and a Frame or an OptionButton on the
 * form, it leaves to run time (issue #226, measured in Excel 16.0).
 */
function formControlWithoutMember(
	source: string,
	ref: MemberAccessReference,
	memberCtx: MemberCompletionContext,
	ownNames: ReadonlySet<string>,
): { name: string; type: string } | undefined {
	const controlToken = ref.toks[ref.index - 2];
	const name = controlToken ? tokenName(controlToken) : undefined;
	if (!name || ref.toks[ref.index - 1]?.rawText !== '.') {
		return undefined;
	}
	const lower = name.toLowerCase();
	let type: string | undefined;
	if (ref.toks[ref.index - 3]?.rawText === '.') {
		// `f.T1.Nope`: T1 must be a control of the form the receiver is.
		const form = projectTypeAt(source, ref.dotEndOffset - (ref.toks[ref.index - 1].end - ref.toks[ref.index - 3].end), memberCtx);
		if (form?.kind !== 'userform' || form.exhaustive !== true) {
			return undefined;
		}
		type = form.members.find((member) => member.name.toLowerCase() === lower && /^MSForms\./i.test(member.returns ?? ''))?.returns;
	} else {
		// A bare `T1.Nope` inside the form, where no local or parameter
		// takes the name.
		if (ownNames.has(lower) || memberCtx.meProjectType === undefined) {
			return undefined;
		}
		const self = (memberCtx.projectClassMembers ?? []).find((candidate) => candidate.kind === 'userform'
			&& candidate.exhaustive === true && candidate.name.toLowerCase() === memberCtx.meProjectType?.toLowerCase());
		type = self?.members.find((member) => member.name.toLowerCase() === lower && /^MSForms\./i.test(member.returns ?? ''))?.returns;
	}
	const members = type ? MSFORMS_FORM_CONTROL_MEMBERS[type] : undefined;
	if (!members || members.some((member) => member.toLowerCase() === ref.member.toLowerCase())) {
		return undefined;
	}
	return { name, type: type! };
}

function memberAccessReferences(
	source: string,
	span: Span,
): MemberAccessReference[] {
	const toks = statementTokens(source, span);
	const out: MemberAccessReference[] = [];
	for (let i = 0; i < toks.length - 1; i++) {
		if (toks[i].rawText !== '.') {
			continue;
		}
		const member = tokenName(toks[i + 1]);
		if (!member) {
			continue;
		}
		out.push({
			member,
			memberSpan: {
				start: span.start + toks[i + 1].start,
				end: span.start + toks[i + 1].end,
			},
			dotEndOffset: span.start + toks[i].end,
			toks,
			index: i + 1,
		});
	}
	return out;
}

/**
 * Rule: a *call statement* whose callee is a bare (non-member) identifier - the
 * lone-identifier form `DoStartup`, the parenless-argument form `MsgBox "hi"` /
 * `Foo 1, 2`, or the explicit `Call DoWork` / `Call Foo(1, 2)` form - is a call
 * to a Sub/Function of that name. When the name resolves to nothing the VBE
 * raises "Sub or Function not defined".
 *
 * A name is considered resolved when it matches any project procedure, a name
 * declared in the current module (procedures, module variables/consts, types,
 * enums and their members, Declares), a parameter/local/const of the enclosing
 * procedure, a VBA runtime function/statement, or a host global / Application
 * member (Excel exposes Application's members in the global scope). The callee
 * detection ({@link callStatementTarget}) deliberately ignores assignments,
 * member calls, line labels, and the bare `Name(...)` indexed/implicit-member
 * form so those never produce a false positive.
 *
 * Per-statement rule: rides the shared procedure-statement walk (audit #0).
 */
export function checkUnknownCallStatement(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	knownProcedures: ReadonlySet<string>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	hostModel: HostObjectModel | undefined,
	designerClass: string | undefined,
	push: PushFn,
	projectTypes?: readonly VbaProjectClassMembers[],
	ownMembers: ReadonlySet<string> = new Set(),
	unreadProject = false,
	controls: readonly FormControlInfo[] = [],
	moduleKind?: ModuleSymbolKind,
	host?: string,
): ProcedureStatementVisitor {
	const calledControl = controlCallMessage(controls, moduleKind, designerClass, host);
	// The host injects Application's members into the global scope, so a bare
	// call may legitimately bind to one of them (Calculate, Volatile, ...).
	const appMembers = applicationMemberNames(hostModel);
	// A module IS its designer's class, so that class's own methods are in
	// scope unqualified: PropertyChanged in a UserControl, Show in a form.
	const designerMembers = designerClassMemberNames(designerClass, hostModel);

	// An Event is no procedure: `Done` or `Call Done(1)` in the class that
	// declares only the Event is "Sub or Function not defined" (issue #266,
	// measured in Excel 16.0). A Sub of the same name, here or public
	// elsewhere, or a local, still binds it.
	const moduleKinds = new Map<string, Set<string>>();
	for (const symbol of symbols.root.children ?? []) {
		const lower = symbol.name.toLowerCase();
		moduleKinds.set(lower, (moduleKinds.get(lower) ?? new Set()).add(symbol.kind));
	}
	const eventOnly = (lower: string): boolean => [...(moduleKinds.get(lower) ?? [])].every((kind) => kind === 'event') && moduleKinds.has(lower);
	const bound = (name: string, procSym: VbaSymbol | undefined): boolean => {
		const lower = name.toLowerCase();
		if (!eventOnly(lower)) {
			return sourceIdentifierBound(symbols, procSym, projectVisibleSymbols, name, 'call');
		}
		return (procSym?.children ?? []).some((child) => child.name.toLowerCase() === lower)
			|| (projectVisibleSymbols ?? []).some((symbol) => symbol.kind !== 'event' && symbol.name.toLowerCase() === lower);
	};

	const isKnown = (name: string, procSym: VbaSymbol | undefined): boolean => {
		const lower = name.toLowerCase();
		return (
			knownProcedures.has(lower) ||
			bound(name, procSym) ||
			appMembers.has(lower) ||
			designerMembers.has(lower) ||
			ownMembers.has(lower) ||
			resolveHostGlobal(name, hostModel) !== undefined ||
			// The host's hidden Global interface is bare-callable too (issue #34).
			resolveHostGlobalMember(name, hostModel) !== undefined ||
			resolveHostEnum(name, hostModel) !== undefined ||
			resolveRuntimeObject(name) !== undefined ||
			resolveRuntimeFunction(name) !== undefined ||
			// stdole's LoadPicture and SavePicture (stdoleLibrary.ts).
			STDOLE_FUNCTION_SIGNATURES.has(lower) ||
			// A referenced project XLIDE did not read may hold it (issue #1621).
			unreadProject
		);
	};

	// What the module and the procedure declare themselves, which a control
	// does not override. A procedure elsewhere in the project does not take
	// the name from a control either: the control is the module's own, so
	// `CommandButton1` stays the control with a Public Sub CommandButton1 in
	// Module1 (measured in Excel 16.0, build 20527).
	const moduleNames = new Set(symbols.all
		.filter((symbol) => !symbol.containerName || symbol.kind === 'enumMember')
		.map((symbol) => symbol.name.toLowerCase()));

	return (member) => {
		const procSym = procedureSymbolFor(symbols, member);
		const procedureNames = calledControl
			? new Set([...member.params.map((param) => param.name), ...(procSym?.children ?? []).map((child) => child.name)].map((name) => name.toLowerCase()))
			: undefined;
		return (stmt) => {
			const hit = callStatementTarget(source, stmt.span);
			const control = hit && procedureNames && !procedureNames.has(hit.name.toLowerCase()) && !moduleNames.has(hit.name.toLowerCase())
				? calledControl?.(hit.name)
				: undefined;
			if (hit && control) {
				push(control.rule, control.message, hit.span);
				return;
			}
			// `Go To Done` is GoTo written as two words, and calls nothing
			// (issue #1732, measured in Excel, Word, PowerPoint and Access 16.0).
			if (hit && hit.name.toLowerCase() === 'go') {
				const toks = statementTokens(source, stmt.span);
				const at = toks.findIndex((tok) => stmt.span.start + tok.start === hit.span.start);
				if (toks[at + 1]?.kind === 'keyword' && tokenText(toks[at + 1]) === 'to') {
					return;
				}
			}
			if (hit && !isKnown(hit.name, procSym)) {
				const call = extractCall(source, stmt.span);
				// A module's name alone is not a call: `Foo` with a module named
				// Foo is "Expected variable or procedure, not module" (issue
				// #125, measured in Excel 16.0).
				const namesModule = (projectTypes ?? []).some(
					(type) => type.kind === 'standardModule' && type.name.toLowerCase() === hit.name.toLowerCase(),
				);
				push(
					'unknownCallStatement',
					namesModule
						? t('vba.diag.moduleCalledAsProcedure', { name: hit.name })
						: t('vba.diag.unknownCallStatement', { name: hit.name }),
					hit.span,
					call && call.nameSpan.start === hit.span.start && call.nameSpan.end === hit.span.end
						? createProcedureStubData(source, call)
						: undefined,
				);
			}
		};
	};
}

const MEASURED_CONTROL_HOSTS: ReadonlySet<string> = new Set(['excel', 'word', 'powerpoint', 'access']);

/**
 * What the VBE says when a statement calls one of the module's controls, as
 * `CommandButton1`, `Call CommandButton1` or `CommandButton1 1`, measured in
 * Excel, Word, PowerPoint and Access 16.0 (build 20527) through the VBE oracle.
 * A control on a sheet, document or slide is a variable of the module, so
 * that is "Expected procedure, not variable". A UserForm's controls, and an
 * Access form's or report's controls and sections, are properties of it, so
 * that is "Invalid use of property". Undefined for a module with no controls,
 * or one of a host not measured, such as VB6. No host means Excel, as it
 * does throughout the analyzer.
 */
function controlCallMessage(
	controls: readonly FormControlInfo[],
	moduleKind: ModuleSymbolKind | undefined,
	designerClass: string | undefined,
	host: string | undefined,
): ((name: string) => { rule: 'nonCallableCallStatement' | 'invalidPropertyUse'; message: string } | undefined) | undefined {
	const office = host === undefined || MEASURED_CONTROL_HOSTS.has(host.toLowerCase());
	const access = designerClass?.startsWith('Access.') === true;
	const asVariable = moduleKind === 'document' && !access;
	const asProperty = access || (moduleKind === 'userform' && designerClass === undefined);
	if (controls.length === 0 || !office || (!asVariable && !asProperty)) {
		return undefined;
	}
	const byName = new Map(controls.map((control) => [control.name.toLowerCase(), control]));
	return (name) => {
		const control = byName.get(name.toLowerCase());
		if (!control) {
			return undefined;
		}
		const what = control.type === 'Access.Section'
			? t('vba.direct.undeclaredCalls.aSection')
			: t('vba.direct.undeclaredCalls.aControl');
		return asVariable
			? { rule: 'nonCallableCallStatement', message: t('vba.diag.cannotCallControlAsVariable', { name, what }) }
			: { rule: 'invalidPropertyUse', message: t('vba.diag.cannotCallControlAsProperty', { name, what }) };
	};
}

function createProcedureStubData(
	source: string,
	call: CallArguments,
): VbaDiagnosticData | undefined {
	if (!isGeneratedStubIdentifier(call.name)) {
		return undefined;
	}
	const params = generatedStubParameters(call);
	if (!params) {
		return undefined;
	}
	const eol = detectEol(source);
	const leading = source.length === 0
		? ''
		: `${source.endsWith('\n') || source.endsWith('\r') ? '' : eol}${endsWithBlankPhysicalLine(source) ? '' : eol}`;
	const text = `${leading}Private Sub ${call.name}(${params.join(', ')})${eol}End Sub${eol}`;
	return {
		createProcedureStub: {
			procedureName: call.name,
			edit: {
				span: { start: source.length, end: source.length },
				newText: text,
			},
		},
	};
}

function generatedStubParameters(call: CallArguments): string[] | undefined {
	if (call.slots.some((slot) => slot.length === 0)) {
		return undefined;
	}
	const named = call.slots.map((slot) => isNamedSlot(slot));
	if (named.some(Boolean) && !named.every(Boolean)) {
		return undefined;
	}
	const used = new Set<string>();
	const params: string[] = [];
	for (let i = 0; i < call.slots.length; i++) {
		const name = named[i]
			? generatedNamedArgumentParameterName(call.slots[i])
			: `arg${i + 1}`;
		if (!name || used.has(name.toLowerCase())) {
			return undefined;
		}
		used.add(name.toLowerCase());
		params.push(`ByVal ${name} As Variant`);
	}
	return params;
}

function generatedNamedArgumentParameterName(slot: VbaToken[]): string | undefined {
	const raw = slot[0]?.rawText;
	if (!raw || raw.startsWith('[')) {
		return undefined;
	}
	return isGeneratedStubIdentifier(raw) ? raw : undefined;
}

function isGeneratedStubIdentifier(name: string): boolean {
	return VBA_IDENTIFIER_NAME_RE.test(name) && !isReservedIdentifier(name);
}

function endsWithBlankPhysicalLine(source: string): boolean {
	return /(?:\r\n|\r|\n)[ \t]*(?:\r\n|\r|\n)$/.test(source);
}

/**
 * Rule: call statements must target a callable declaration. VBE Compile rejects
 * a bare non-callable statement (`testStr`), argument-bearing form
 * (`testStr "hello"`), and explicit `Call testStr` as call-shaped statements.
 */
export function checkNonCallableCallStatement(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	knownProcedures: ReadonlySet<string> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	push: PushFn,
): ProcedureStatementVisitor {
	return (member) => {
		const procSym = procedureSymbolFor(symbols, member);
		return (stmt) => {
			const call = extractCall(source, stmt.span);
			if (!call) {
				return;
			}
			const binding = sourceIdentifierBinding(
				symbols,
				procSym,
				projectVisibleSymbols,
				call.name,
				'call',
			);
			if (binding.scope === 'ambiguous') {
				return;
			}
			if (binding.tier === 'project' && knownProcedures?.has(call.name.toLowerCase())) {
				return;
			}
			const target = binding.definitions.find((symbol) => isNonCallableSymbol(symbol));
			if (!target) {
				return;
			}
			if (callTargetFeedsMemberAccess(source, stmt.span, call)) {
				return;
			}
			push(
				'nonCallableCallStatement',
				t('vba.diag.nonCallableCallStatement', { name: call.name, kind: symbolKindLabel(target) }),
				call.nameSpan,
			);
		};
	};
}

function callTargetFeedsMemberAccess(source: string, span: Span, call: CallArguments): boolean {
	const toks = statementTokens(source, span);
	const relCalleeStart = call.nameSpan.start - span.start;
	const calleeIdx = toks.findIndex((t) => t.start === relCalleeStart);
	if (calleeIdx < 0 || toks[calleeIdx + 1]?.rawText !== '(') {
		return false;
	}
	const close = matchParenFrom(toks, calleeIdx + 1);
	return close >= 0 && toks[close + 1]?.rawText === '.';
}

function symbolKindLabel(sym: VbaSymbol): string {
	switch (sym.kind) {
		case 'parameter':
			return t('vba.direct.undeclaredCalls.kindParameter');
		case 'localVariable':
			return t('vba.direct.undeclaredCalls.kindLocalVariable');
		case 'moduleVariable':
			return t('vba.direct.undeclaredCalls.kindModuleVariable');
		case 'constant':
			return t('vba.direct.undeclaredCalls.kindConstant');
		case 'enum':
			return t('vba.direct.undeclaredCalls.kindEnum');
		case 'enumMember':
			return t('vba.direct.undeclaredCalls.kindEnumMember');
		case 'type':
			return t('vba.direct.undeclaredCalls.kindUserDefinedType');
		default:
			return t('vba.direct.undeclaredCalls.kindNonCallable');
	}
}

/**
 * Lower-cased names a procedure's ReDim statements size: `ReDim name(...)`,
 * `ReDim Preserve name(...)`, and each further `, name(...)`. A ReDim of an
 * undeclared name declares it, so these count as declared for the procedure.
 */
export function redimTargetNamesIn(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
): Map<string, number> {
	const out = new Map<string, number>();
	const visit = (nodes: readonly BodyNode[]): void => {
		for (const node of nodes) {
			if (activity?.isInactive(node.span)) {
				continue;
			}
			if (isLeafStatement(node)) {
				for (const span of statementAndBranchSpans(node)) {
					const toks = statementTokens(source, span);
					let i = firstExecutableTokenIndex(toks);
					if (tokenText(toks[i]) !== 'redim') {
						continue;
					}
					i++;
					if (tokenText(toks[i]) === 'preserve') {
						i++;
					}
					let depth = 0;
					for (let k = i; k < toks.length; k++) {
						const raw = toks[k].rawText;
						if (raw === '(') {
							depth++;
						} else if (raw === ')') {
							depth--;
						} else if (depth === 0 && (k === i || toks[k - 1].rawText === ',')) {
							const name = tokenName(toks[k]);
							const afterName = toks[k + 1] && '$%&!#@^'.includes(toks[k + 1].rawText) && toks[k + 1].start === toks[k].end ? k + 2 : k + 1;
							if (name && toks[afterName]?.rawText === '(') {
								const lower = name.toLowerCase();
								const at = span.start + toks[k].start;
								const prev = out.get(lower);
								if (prev === undefined || at < prev) {
									out.set(lower, at);
								}
							}
						}
					}
				}
				continue;
			}
			if ('body' in node && Array.isArray(node.body)) {
				visit(node.body as BodyNode[]);
			}
		}
	};
	visit(body);
	return out;
}

export function hasOptionExplicit(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
): boolean {
	return activeModuleMembers(mod, activity).some(
		(member) =>
			member.kind === 'Option' && /^explicit\b/i.test(member.optionText.trim()),
	);
}
