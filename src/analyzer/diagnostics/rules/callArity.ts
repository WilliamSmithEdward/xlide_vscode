import {sourceSetterAssignment} from '../setterAssignment';
import { scalarFunctionCallTarget } from './assignments';
import {applicationMemberNames, procedureSymbolFor} from '../analysisContext';
import { drawingForms } from '../drawingForms';
// Rule family: call-argument arity (audit #0).
//
// Extracted verbatim from analyzeModule.ts: wrong-number-of-arguments
// validation for every callable form one statement can contain.

import type { MemberCompletionContext } from '../../completion/memberAccess';
import { resolveRuntimeFunction } from '../../runtime/vbaRuntime';
import { STDOLE_FUNCTION_SIGNATURES, STDOLE_MEASURED_HOSTS } from '../../host/stdoleLibrary';
import { isReservedIdentifier } from '../../lexer/keywordTable';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type {
	VbaProcedureSignature,
	VbaSymbol,
} from '../../symbols/symbolModel';
import type { PushFn } from '../analysisContext';
import {
	argumentListStatementCall,
	type CallableTypeSignature,
	type CallArguments,
	extractCall,
	extractQualifiedCall,
	validateArity,
} from '../callExtraction';

/**
 * The statements the call extractor does not read as calls, whose argument
 * count is still checked here: the file statements the file rules own (issue
 * #1414), and Load and Unload (measured in Excel, Word, PowerPoint and
 * Access 16.0).
 */
const OWN_RULE_STATEMENTS: ReadonlySet<string> = new Set(['chdir', 'chdrive', 'kill', 'mkdir', 'rmdir', 'load', 'unload']);
import {
	bareCallableSourceShadowed,
	callableTypeSignaturesFor,
	expressionCalls,
	memberExpressionCalls,
	memberStatementCalls,
	normalizeType,
	parseRuntimeDisplaySignature,
	resolveExactMemberCompletion,
	runtimeAritySignature,
	runtimeCallableSourceShadowed,
	sameModuleCallableSignatures,
	type SourceNameScope,
	sourceNameScopeFor,
	typeEnvironmentFor,
	uniqueProjectTypeSignatures,
} from '../typeInference';
import { matchParenFrom, statementAndBranchSpans, statementTokens, tokenName, type ProcedureStatementVisitor } from '../walker';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import { getHostMembers, resolveHostGlobalMember } from '../../host/hostModel';
import { HOST_PROPERTY_ARGUMENTS } from '../../host/hostPropertyArguments';
import type { HostObjectModel } from '../../host/excelObjectModel';

/**
 * Rule: a call to a known Sub/Function/Declare must supply an argument count the
 * procedure's parameter list accepts. Same-module procedures come directly from
 * this module's AST. Cross-module checks use the ProjectIndex signature map:
 * bare exported names are checked only when unique, and module-qualified calls
 * resolve through the named standard module only. Parenthesized object member
 * calls are checked only when the shared member-completion binder resolves a
 * known source or host/reference signature. Ambiguous or unresolved targets stay
 * silent to remain false-positive-free.
 *
 * The inspected forms are the parenless call statement (`Foo 1, 2`), the
 * explicit `Call Foo(1, 2)`, and parenthesized current-module calls inside
 * expressions (`x = Foo(1, 2)`) or member access (`Application.Calculate()`).
 *
 * Per-statement rule: rides the shared procedure-statement walk (audit #0).
 */
export function checkArgumentCount(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	memberCtx: MemberCompletionContext,
	push: PushFn,
	objectNames: ReadonlySet<string> = new Set(),
): ProcedureStatementVisitor {
	const sameModuleSignatures = sameModuleCallableSignatures(symbols);
	const ownModuleLower = symbols.moduleKind === 'standard' ? symbols.moduleName.toLowerCase() : undefined;
	const projectSignatures = uniqueProjectTypeSignatures(projectProcedures);
	const moduleSignatures = callableTypeSignaturesFor(symbols, projectProcedures);
	const applicationMembers = applicationMemberNames(memberCtx.model);
	return (member) => {
		const sourceNames = sourceNameScopeFor(symbols, member, projectVisibleSymbols);
		const env = typeEnvironmentFor(symbols, member);
		return (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				checkUnmodelledArity(source, span, env, sourceNames, memberCtx, push);
			}
			const setterNames = new Set(statementAndBranchSpans(stmt).map(span => sourceSetterAssignment(source, span, symbols, procedureSymbolFor(symbols, member), projectVisibleSymbols, memberCtx)?.nameSpan.start).filter(start => start !== undefined));
			// `F() = 2` for a Function returning Long is the assignment's error,
			// not its arguments' (issue #1414).
			for (const span of statementAndBranchSpans(stmt)) {
				const target = scalarFunctionCallTarget(source, span, symbols, member, projectVisibleSymbols);
				if (target) {
					setterNames.add(target.nameSpan.start);
				}
			}
			const projectQualifiedCallSpans = new Set<string>();
			const statementCall = extractCall(source, stmt.span)
				?? argumentListStatementCall(source, stmt.span, OWN_RULE_STATEMENTS);
			const qualifiedStatementCall = statementCall
				? undefined
				: extractQualifiedCall(source, stmt.span, moduleSignatures, sourceNames);
			const effectiveStatementCall = statementCall ?? qualifiedStatementCall;
			if (effectiveStatementCall) {
				validateCallableArity(
					source,
					effectiveStatementCall,
					sameModuleSignatures,
					projectSignatures,
					sourceNames,
					push,
					objectNames,
					applicationMembers,
					memberCtx.model,
					ownModuleLower,
				);
				recordProjectQualifiedCallSpan(effectiveStatementCall, projectQualifiedCallSpans);
			}
			const expressionCallList = expressionCalls(source, stmt.span, moduleSignatures, sourceNames, { vbaLibrary: true });
			for (const call of expressionCallList) {
				if (setterNames.has(call.nameSpan.start) || sameCallTarget(call, effectiveStatementCall)) {
					continue;
				}
				validateCallableArity(source, call, sameModuleSignatures, projectSignatures, sourceNames, push, objectNames, applicationMembers, memberCtx.model, ownModuleLower);
				recordProjectQualifiedCallSpan(call, projectQualifiedCallSpans);
			}
			for (const memberCall of memberExpressionCalls(
				source,
				stmt.span,
				memberCtx,
			)) {
				if (setterNames.has(memberCall.call.nameSpan.start) || projectQualifiedCallSpans.has(callTargetSpanKey(memberCall.call)) || takesOwnForm(source, memberCall)) {
					continue;
				}
				validateArity(source, memberCall.signature, memberCall.call, push);
			}
			for (const memberCall of memberStatementCalls(
				source,
				stmt.span,
				memberCtx,
			)) {
				if (setterNames.has(memberCall.call.nameSpan.start) || projectQualifiedCallSpans.has(callTargetSpanKey(memberCall.call)) || takesOwnForm(source, memberCall)) {
					continue;
				}
				validateArity(source, memberCall.signature, memberCall.call, push);
			}
			// A single-line If is one statement, so a CALL STATEMENT it carries -
			// `If ok Then Helper 1, 2, 3` - was never read as one and its arity went
			// unchecked (issue #46). Only the statement-call path repeats over the
			// branches: the expression scans above already cover the whole line, and
			// running them again would report the same call twice.
			for (const branch of statementAndBranchSpans(stmt).slice(1)) {
				const branchCall = extractCall(source, branch)
					?? argumentListStatementCall(source, branch, OWN_RULE_STATEMENTS)
					?? extractQualifiedCall(source, branch, moduleSignatures, sourceNames);
				if (branchCall && !projectQualifiedCallSpans.has(callTargetSpanKey(branchCall))) {
					validateCallableArity(
						source,
						branchCall,
						sameModuleSignatures,
						projectSignatures,
						sourceNames,
						push,
						objectNames,
						applicationMembers,
						memberCtx.model,
						ownModuleLower,
					);
					recordProjectQualifiedCallSpan(branchCall, projectQualifiedCallSpans);
				}
				for (const memberCall of memberStatementCalls(source, branch, memberCtx)) {
					if (setterNames.has(memberCall.call.nameSpan.start) || projectQualifiedCallSpans.has(callTargetSpanKey(memberCall.call)) || takesOwnForm(source, memberCall)) {
						continue;
					}
					validateArity(source, memberCall.signature, memberCall.call, push);
				}
			}
		};
	};
}

/** VBA's Collection methods, which no host model carries (issue #304). */
const COLLECTION_SIGNATURES: ReadonlyMap<string, string> = new Map([
	['add', 'Add(Item, [Key], [Before], [After])'],
	['item', 'Item(Index)'],
	['count', 'Count()'],
	['remove', 'Remove(Index)'],
]);

/** Excel's Global properties that take an index: Cells reaches Range.Item. */
const INDEXED_GLOBALS: ReadonlyMap<string, string> = new Map([
	['cells', 'Cells([RowIndex], [ColumnIndex])'],
	['range', 'Range(Cell1, [Cell2])'],
]);

/** After a statement's first name, these make it something other than a call: an assignment, a label, a member. */
const NOT_A_CALL_AFTER: ReadonlySet<string> = new Set(['=', ':=', ':', '.', '!']);

const VALUE_OPERATORS: readonly string[] = ['+', '-', '*', '/', '\\', '&', '^', '=', '<', '>', '<=', '>=', '<>', 'and', 'or', 'xor', 'eqv', 'imp', 'mod'];

/** What a value follows, and what follows a value that takes no argument list. */
const VALUE_BEFORE: ReadonlySet<string> = new Set([...VALUE_OPERATORS, '(', ',', 'not']);
const VALUE_AFTER: ReadonlySet<string> = new Set([...VALUE_OPERATORS, ')', ',', ';', 'then', 'to', 'step', 'else', 'is', 'like']);

/** Whether the module's own object answers the name before the app object does: a form's control, a document's member. */
function moduleObjectBinds(lower: string, ctx: MemberCompletionContext): boolean {
	return ctx.implicitMembers?.some((one) => one.name.toLowerCase() === lower) === true
		|| (ctx.meType !== undefined && getHostMembers(ctx.meType, ctx.model).some((one) => one.name.toLowerCase() === lower));
}

const SCALAR_TYPES: ReadonlySet<string> = new Set(['long', 'integer', 'byte', 'double', 'single', 'currency', 'boolean', 'longlong']);

/** The names of the host properties that take arguments, so no other member is resolved for them. */
const ARGUMENT_PROPERTY_NAMES: ReadonlySet<string> = new Set([...HOST_PROPERTY_ARGUMENTS.keys()].map((key) => key.slice(key.lastIndexOf('.') + 1)));

/**
 * What a host property that holds a number takes: the arguments its library
 * gives it, `Selected(lRow As Long) As Long` on a ListBox, and otherwise
 * none. The models list every property with no parameters.
 */
function hostPropertySignature(resolved: ReturnType<typeof resolveExactMemberCompletion>): string | undefined {
	if (resolved?.kind !== 'property' || resolved.signature || resolved.definitions || resolved.letAccessor !== undefined) {
		return undefined;
	}
	const explicit = HOST_PROPERTY_ARGUMENTS.get(`${resolved.owner}.${resolved.name}`.toLowerCase());
	if (explicit) {
		return explicit;
	}
	const type = normalizeType(resolved.declaredType ?? resolved.returns);
	if (!type || !SCALAR_TYPES.has(type)) {
		return undefined;
	}
	return `${resolved.name}()`;
}

/**
 * The calls the signature tables above do not reach (issue #304, each
 * measured in Excel 16.0): a Collection's Add, Item, Count and Remove; a
 * bare Excel Global method such as Evaluate, Intersect or Union, and Cells
 * or Range given more than they take; and a host property that holds a
 * number, `Sheets.Count(1)`, given an argument.
 */
function checkUnmodelledArity(
	source: string,
	span: { start: number; end: number },
	env: ReadonlyMap<string, string>,
	sourceNames: SourceNameScope,
	memberCtx: MemberCompletionContext,
	push: PushFn,
): void {
	const toks = statementTokens(source, span);
	const validate = (signature: string, display: string, nameIndex: number, slots: VbaToken[][]): void => {
		const call: CallArguments = {
			name: display,
			nameSpan: { start: span.start + toks[nameIndex].start, end: span.start + toks[nameIndex].end },
			slots,
			sliceStart: span.start,
		};
		validateArity(source, parseRuntimeDisplaySignature(display, signature), call, push);
	};
	const argumentsAt = (open: number): VbaToken[][] | undefined => {
		const close = matchParenFrom(toks, open);
		if (close < 0) {
			return undefined;
		}
		return close === open + 1 ? [] : splitTopLevelTokenGroups(toks, open + 1, ',', close);
	};
	toks.forEach((tok, i) => {
		const name = tokenName(tok);
		if (!name) {
			return;
		}
		const lower = name.toLowerCase();
		const member = toks[i - 1]?.rawText === '.';
		// `c.Add 1`, `c.Item()`: a local As Collection's own methods.
		const receiver = member ? tokenName(toks[i - 2])?.toLowerCase() : undefined;
		if (member && receiver && toks[i - 3]?.rawText !== '.' && normalizeType(env.get(receiver)) === 'collection' && COLLECTION_SIGNATURES.has(lower)) {
			// A project class named Collection keeps its own members.
			if (resolveExactMemberCompletion(source, name, span.start + tok.end, memberCtx)?.definitions) {
				return;
			}
			const next = toks[i + 1]?.rawText.toLowerCase();
			const statement = i === 2 && next !== '(' && next !== '=';
			const bareRead = !statement && lower === 'item' && !(i === 2 && next === '=') && (next === undefined || VALUE_AFTER.has(next));
			const slots = next === '('
				? argumentsAt(i + 1)
				: statement
					? (i + 1 < toks.length ? splitTopLevelTokenGroups(toks, i + 1, ',', toks.length) : [])
					: bareRead ? [] : undefined;
			if (slots) {
				validate(COLLECTION_SIGNATURES.get(lower)!, name, i, slots);
			}
			return;
		}
		const next = toks[i + 1]?.rawText.toLowerCase();
		if (next !== '(') {
			// `Echo`, `SetOption "a"`, `v = DLookup`: a bare app-object method
			// written without parentheses takes its arguments all the same
			// (issue #1735, measured in Excel, Word and Access 16.0).
			// `l.Selected` leaves out the row its library requires: Argument not
			// optional (measured in Excel, Word, PowerPoint and Access 16.0).
			if (member && next !== '.' && next !== '!' && ARGUMENT_PROPERTY_NAMES.has(lower)) {
				const signature = hostPropertySignature(resolveExactMemberCompletion(source, name, span.start + tok.end, memberCtx));
				if (signature) {
					validate(signature, name, i, []);
				}
			}
			if (member || toks[i - 1]?.rawText === '!' || bareCallableSourceShadowed(name, sourceNames) || runtimeCallableSourceShadowed(name, sourceNames) || env.has(lower)) {
				return;
			}
			const global = resolveHostGlobalMember(name, memberCtx.model);
			if (global?.kind !== 'method' || !global.signature || moduleObjectBinds(lower, memberCtx)) {
				return;
			}
			const prev = toks[i - 1]?.rawText.toLowerCase();
			// `Echo:` is a label, and its colon ends the statement's tokens.
			const label = /^[ \t]*:/.test(source.slice(span.start + tok.end, span.start + tok.end + 40));
			if (i === 0 && !label && !(next !== undefined && NOT_A_CALL_AFTER.has(next))) {
				validate(global.signature, name, i, i + 1 < toks.length ? splitTopLevelTokenGroups(toks, i + 1, ',', toks.length) : []);
			} else if (i === 1 && prev === 'call' ? next === undefined : prev !== undefined && VALUE_BEFORE.has(prev) && (next === undefined || VALUE_AFTER.has(next))) {
				validate(global.signature, name, i, []);
			}
			return;
		}
		// `Evaluate()`, `Union(r)`, `Cells(1, 1, 1)`: a bare Excel Global member.
		if (!member && toks[i - 1]?.rawText !== '!' && !bareCallableSourceShadowed(name, sourceNames) && !runtimeCallableSourceShadowed(name, sourceNames) && !env.has(lower) && !moduleObjectBinds(lower, memberCtx)) {
			const global = resolveHostGlobalMember(name, memberCtx.model);
			const signature = global?.kind === 'method' ? global.signature : global ? INDEXED_GLOBALS.get(lower) : undefined;
			const slots = signature ? argumentsAt(i + 1) : undefined;
			if (signature && slots) {
				validate(signature, name, i, slots);
			}
			return;
		}
		// `Sheets.Count(1)`: a host property that holds a number takes no
		// argument, unless its library gives it some. `l.Selected(0)` compiles,
		// and `l.Selected(0, 1)` is Wrong number of arguments.
		if (member) {
			const signature = hostPropertySignature(resolveExactMemberCompletion(source, name, span.start + tok.end, memberCtx));
			const slots = argumentsAt(i + 1);
			if (signature && slots && slots.length > 0) {
				validate(signature, name, i, slots);
			}
		}
	});
}

function recordProjectQualifiedCallSpan(call: CallArguments, out: Set<string>): void {
	if (call.lookupKey) {
		out.add(callTargetSpanKey(call));
	}
}

function callTargetSpanKey(call: CallArguments): string {
	return `${call.nameSpan.start}:${call.nameSpan.end}`;
}

function validateCallableArity(
	source: string,
	call: CallArguments,
	sameModuleSignatures: ReadonlyMap<string, readonly CallableTypeSignature[]>,
	projectSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames: SourceNameScope | undefined,
	push: PushFn,
	objectNames: ReadonlySet<string> = new Set(),
	applicationMembers: ReadonlySet<string> = new Set(),
	hostModel?: HostObjectModel,
	ownModuleLower?: string,
): void {
	const lower = call.lookupKey ?? call.name.toLowerCase();
const STRING_SUFFIX_RUNTIME_FALLBACK: ReadonlySet<string> = new Set([
	'chr', 'chrw', 'dir', 'environ', 'format',
]);

function resolveRuntimeForArity(name: string): ReturnType<typeof resolveRuntimeFunction> {
	const direct = resolveRuntimeFunction(name);
	if (direct) {
		return direct;
	}
	const lower = name.toLowerCase();
	if (lower === 'string') {
		return resolveRuntimeFunction('String$');
	}
	if (lower.endsWith('$')) {
		const base = lower.slice(0, -1);
		if (STRING_SUFFIX_RUNTIME_FALLBACK.has(base)) {
			return resolveRuntimeFunction(base);
		}
	}
	return undefined;
}

	const check = (signature: CallableTypeSignature, report: PushFn): void => validateArity(source, signature, call, report);
	// `VBA.CLng()`: VBA's function, measured to take the arguments its bare
	// name does in Excel, Word, PowerPoint and Access 16.0 (issue #1414).
	if (call.vbaLibrary) {
		const runtime = resolveRuntimeForArity(call.name);
		const runtimeSignature = runtime ? runtimeAritySignature(runtime) : undefined;
		if (runtimeSignature) {
			check(runtimeSignature, push);
		}
		return;
	}
	if (!call.qualifier && bareCallableSourceShadowed(call.name, sourceNames)) {
		return;
	}
	const candidates = !call.qualifier || (ownModuleLower !== undefined && call.qualifier.toLowerCase() === ownModuleLower)
		? sameModuleSignatures.get(call.name.toLowerCase())
		: undefined;
	if (candidates) {
		if (candidates.length === 1) {
			check(candidates[0], push);
			return;
		}
		// Several same-module signatures share the name. Since XLIDE cannot say
		// which one a build compiles, it can still say that NONE of them accepts
		// this call, which is wrong under every build. Declaring a procedure
		// once per arm of a `#If` chain is the shape that makes this common, and
		// it used to turn arity checking off for every call to that name
		// (github.com/WilliamSmithEdward/xlide_vscode/issues/58).
		const rejections = candidates.map((signature) => {
			const hits: Parameters<PushFn>[] = [];
			check(signature, (...args) => { hits.push(args); });
			return hits;
		});
		if (rejections.every((hits) => hits.length > 0)) {
			push(...rejections[0][0]);
		}
		return;
	}
	const projectSignature = projectSignatures.get(lower);
	if (projectSignature) {
		check(projectSignature, push);
		return;
	}
	if (!call.qualifier) {
		if (runtimeCallableSourceShadowed(call.name, sourceNames)) {
			return;
		}
		// A control or a predeclared object takes a VBA function's name, except
		// where the VBE reads that name as a keyword: with a control named Len,
		// `[Len]()` is the control and `Len()` is still VBA's (issue #1419).
		if (objectNames.has(lower) && (source[call.nameSpan.start] === '[' || !isReservedIdentifier(call.name))) {
			return;
		}
		const runtime = resolveRuntimeForArity(call.name);
		const runtimeSignature = runtime ? runtimeAritySignature(runtime) : undefined;
		if (runtimeSignature) {
			validateArity(source, runtimeSignature, call, push);
			return;
		}
		// stdole's LoadPicture and SavePicture, unless the host has a global of
		// the name, as Access's Application.LoadPicture(FileName), which the
		// VBE takes instead (measured in Access 16.0), or VB6's LoadPicture.
		// Measured in the four Office hosts only, so only there.
		const stdole = STDOLE_FUNCTION_SIGNATURES.get(lower);
		if (stdole && STDOLE_MEASURED_HOSTS.has(hostModel === undefined ? 'Excel' : hostModel.hostName ?? '')
			&& !applicationMembers.has(lower) && resolveHostGlobalMember(call.name, hostModel) === undefined) {
			validateArity(source, parseRuntimeDisplaySignature(call.name, stdole), call, push);
		}
	}
}

function sameCallTarget(a: CallArguments, b: CallArguments | undefined): boolean {
	return !!b && a.nameSpan.start === b.nameSpan.start && a.nameSpan.end === b.nameSpan.end;
}

/**
 * A host method named Print, a VB6 form's or picture box's (issue #358) or an
 * Access report's, takes what the Print statement takes: `Form1.Print "a"; x`.
 * Its listed signature has no parameters, so its arity is not judged.
 */
function takesPrintList(signature: { name: string }): boolean {
	return signature.name.toLowerCase() === 'print';
}

/**
 * A drawing method called in its special form, `Me.Line (0, 0)-(1, 1), , B`,
 * which is no argument list (drawingForms.ts), or a Print list.
 */
function takesOwnForm(source: string, memberCall: { signature: { name: string }; call: CallArguments }): boolean {
	return takesPrintList(memberCall.signature) || drawingForms(source).has(memberCall.call.nameSpan.start);
}
