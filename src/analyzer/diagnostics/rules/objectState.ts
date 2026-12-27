// Rule family: object-variable state (audit #0).
//
// Extracted verbatim from analyzeModule.ts: member access on unset object
// variables (straight-line Set tracking) and member access on known scalars.

import type { MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	BodyNode,
	ModuleNode,
	ProcedureNode,
	Span,
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { declaredTypeIsReferencedEnum } from '../../symbols/referencedProjects';
import type { VbaSymbol } from '../../symbols/symbolModel';
import {
	procedureSymbolFor,
	type PushFn,
} from '../analysisContext';
import { untouchedModuleVariablesIn } from '../moduleState';
import {
	createObjectDefaultQueries,
	declaredTypeForSourceBinding,
	isKnownScalarType,
	normalizeType,
	sourceIdentifierBinding,
	type SourceDeclaredType,
	typeEnvironmentFor,
} from '../typeInference';
import {
	activeModuleMembers,
	forEachStatement,
	isInactiveNode,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import {
	functionsReturningNothing,
	nothingCallMemberAccess,
	nothingResultMemberAccess,
} from './objectStateFacts';
import { checkForEachOverEmptyObjectArray } from './objectStateArrays';
import {
	checkGoToIntoWith,
	objectLetStateAt,
	objectStateWalk,
} from './objectStateWalk';
import { t } from '../../i18n';

export { objectLetStateAt };

/** Per-statement rule: rides the shared procedure-statement walk (audit #0). */
export function checkScalarMemberAccess(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	push: PushFn,
	memberCtx: MemberCompletionContext = {},
): ProcedureStatementVisitor {
	// The project's other standard modules: `Foo.Foo()` names module Foo
	// before its Function Foo, so the Function's Long is no receiver (issue #403).
	const otherModules = new Set((memberCtx.projectClassMembers ?? [])
		.filter((type) => type.kind === 'standardModule' && type.name.toLowerCase() !== symbols.moduleName.toLowerCase())
		.map((type) => type.name.toLowerCase()));
	// The project's own Types, Enums and modules come before a referenced
	// one's. Built only once a referenced project's Enum might be the type.
	let ownTypes: ReadonlySet<string> | undefined;
	const ownTypeOrEnum = (asType: string): boolean => {
		if (asType.includes('.')) { return false; }
		ownTypes ??= new Set([
			...[...(symbols.root.children ?? []), ...(projectVisibleSymbols ?? [])]
				.filter((symbol) => symbol.kind === 'type' || symbol.kind === 'enum')
				.map((symbol) => symbol.name.toLowerCase()),
			...(memberCtx.projectClassMembers ?? []).map((type) => type.name.toLowerCase()),
		]);
		return ownTypes.has(asType.trim().toLowerCase());
	};
	const referencedEnum = memberCtx.referencedProjectSurfaces?.length
		? (asType: string): boolean => declaredTypeIsReferencedEnum(asType, memberCtx.referencedProjectSurfaces, memberCtx.referencedLookupOrder) && !ownTypeOrEnum(asType)
		: undefined;
	return (member) => {
		const env = typeEnvironmentFor(symbols, member);
		const procSym = procedureSymbolFor(symbols, member);
		return (stmt) => {
			for (const hit of scalarMemberAccesses(
				source,
				stmt.span,
				env,
				(name) => otherModules.has(name.toLowerCase()) && sourceIdentifierBinding(symbols, procSym, projectVisibleSymbols, name, 'memberReceiver').scope === 'project'
					? { resolved: true }
					: declaredTypeForSourceBinding(
						symbols,
						procSym,
						projectVisibleSymbols,
						name,
						'memberReceiver',
					),
				// A referenced project's Enum is a Long too (issue #1623), unless
				// the project has a type of the name itself.
				referencedEnum,
			)) {
				push(
					'scalarMemberAccess',
					t('vba.diag.objectState.memberAccessOnIsInvalidBecause', { name: hit.name, asType: hit.asType, vbeError: hit.vbeError }),
					hit.span,
				);
			}
		};
	};
}

function scalarMemberAccesses(
	source: string,
	span: Span,
	env: ReadonlyMap<string, string>,
	resolveDeclaredType?: (name: string) => SourceDeclaredType,
	isReferencedEnum?: (asType: string) => boolean,
): Array<{ name: string; asType: string; span: Span; vbeError: string }> {
	const toks = statementTokens(source, span);
	const out: Array<{ name: string; asType: string; span: Span; vbeError: string }> = [];
	for (let i = 0; i < toks.length - 1; i++) {
		if (toks[i + 1].rawText !== '.') {
			continue;
		}
		if (toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		const name = tokenName(toks[i]);
		if (!name) {
			continue;
		}
		const declaredType = resolveDeclaredType?.(name);
		const asType = declaredType?.resolved
			? declaredType.asType
			: env.get(name.toLowerCase());
		const normalized = normalizeType(asType);
		if (!asType || !normalized || !(isKnownScalarType(normalized) || isReferencedEnum?.(asType))) {
			continue;
		}
		const memberName = toks[i + 2] ? tokenName(toks[i + 2]) : undefined;
		out.push({
			name,
			asType,
			vbeError: memberName ? t('vba.vbeError.invalidQualifier') : t('vba.vbeError.syntaxError'),
			span: { start: span.start + toks[i].start, end: span.start + toks[i + 1].end },
		});
	}
	return out;
}

export function checkObjectVariableNotSet(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	memberCtx: MemberCompletionContext,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	const defaultQueries = createObjectDefaultQueries(memberCtx);
	const resolveObjectType = defaultQueries.resolveType;
	const nothingFunctions = functionsReturningNothing(source, mod, resolveObjectType, activity);
	const objectFunctions = new Map(activeModuleMembers(mod, activity)
		.filter((member): member is ProcedureNode => member.kind === 'Procedure' && member.procKind === 'Function' && member.params.length > 0
			&& !nothingFunctions.has(member.name.toLowerCase()) && !!member.returnType && !/\(\s*\)\s*$/.test(member.returnType)
			&& resolveObjectType(member.returnType) !== undefined)
		.map((member) => [member.name.toLowerCase(), member]));
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		if (nothingFunctions.size > 0 || objectFunctions.size > 0) {
			const procLocalNames = new Set(
				(procedureSymbolFor(symbols, member)?.children ?? []).map((child) => child.name.toLowerCase()),
			);
			const unshadowedNothingFunctions = procLocalNames.size > 0
				? new Map([...nothingFunctions].filter(([k]) => !procLocalNames.has(k)))
				: nothingFunctions;
			forEachStatement(member.body, (stmt) => {
				for (const span of statementAndBranchSpans(stmt)) {
					const toks = statementTokens(source, span);
					for (const hit of nothingResultMemberAccess(source, toks, unshadowedNothingFunctions)) {
						push('objectVariableNotSet', hit.message, { start: span.start + hit.start, end: span.start + hit.end });
					}
					for (const hit of nothingCallMemberAccess(source, toks, objectFunctions, symbols, activity)) {
						push('objectVariableNotSet', hit.message, { start: span.start + hit.start, end: span.start + hit.end });
					}
				}
			}, activity);
		}
		checkGoToIntoWith(source, member, activity, push);
		checkForEachOverEmptyObjectArray(source, member, symbols, resolveObjectType, activity, push);
		// A module variable nothing ever sets is Nothing in every procedure (issue #241).
		const unset = [...untouchedModuleVariablesIn(source, symbols, member)].filter(([, variable]) =>
			variable.asType !== undefined && resolveObjectType(variable.asType) !== undefined);
		if (unset.length > 0) {
			const objects = new Map(unset);
			const notNothingGuardVar = (hdrToks: readonly VbaToken[]): string | undefined => {
				for (let k = 0; k + 3 < hdrToks.length; k++) {
					if (tokenText(hdrToks[k]) === 'not' && tokenText(hdrToks[k + 2]) === 'is' && tokenText(hdrToks[k + 3]) === 'nothing') {
						return tokenName(hdrToks[k + 1])?.toLowerCase();
					}
					if (tokenText(hdrToks[k]) === 'not' && hdrToks[k + 1]?.rawText === '(' && tokenText(hdrToks[k + 3]) === 'is' && tokenText(hdrToks[k + 4]) === 'nothing') {
						return tokenName(hdrToks[k + 2])?.toLowerCase();
					}
				}
				return undefined;
			};
			const scanUntouchedSpan = (span: Span, guarded: ReadonlySet<string>): void => {
				const toks = statementTokens(source, span);
				for (let i = 0; i + 2 < toks.length; i++) {
					const lower = tokenName(toks[i])?.toLowerCase() ?? '';
					if (guarded.has(lower)) { continue; }
					const variable = objects.get(lower);
					if (!variable || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || (toks[i + 1].rawText !== '.' && toks[i + 1].rawText !== '!') || !tokenName(toks[i + 2])) {
						continue;
					}
					const scope = variable.visibility === 'Public' || variable.visibility === 'Global'
						? t('vba.phrase.objectState.scopeProject')
						: t('vba.phrase.objectState.scopeModule');
					push(
						'objectVariableNotSet',
						t('vba.diag.objectState.objectVariableIsNeverSetAnywhere', { token: toks[i].rawText, scope }),
						{ start: span.start + toks[i].start, end: span.start + toks[i].end },
					);
				}
			};
			const walkUntouched = (body: readonly BodyNode[], guarded: ReadonlySet<string>): void => {
				for (const node of body) {
					if (isInactiveNode(activity, node)) { continue; }
					if (isLeafStatement(node)) {
						if (node.kind === 'Statement' && node.singleLineIfBranches) {
							const hdrToks = statementTokens(source, node.span);
							const thenIdx = hdrToks.findIndex((t) => tokenText(t) === 'then');
							const guardVar = thenIdx > 0 ? notNothingGuardVar(hdrToks.slice(0, thenIdx)) : undefined;
							const thenGuarded = guardVar ? new Set([...guarded, guardVar]) : guarded;
							scanUntouchedSpan(node.singleLineIfBranches[0], thenGuarded);
							if (node.singleLineIfBranches[1]) {
								scanUntouchedSpan(node.singleLineIfBranches[1], guarded);
							}
						} else {
							scanUntouchedSpan(node.span, guarded);
						}
						continue;
					}
					if (node.kind === 'IfBlock') {
						for (const branch of node.branches) {
							if (isInactiveNode(activity, { span: branch.headerSpan })) { continue; }
							const guardVar = notNothingGuardVar(statementTokens(source, branch.headerSpan));
							const branchGuarded = guardVar ? new Set([...guarded, guardVar]) : guarded;
							walkUntouched(branch.body, branchGuarded);
						}
					} else if ('body' in node && Array.isArray(node.body)) {
						walkUntouched(node.body as BodyNode[], guarded);
					}
				}
			};
			walkUntouched(member.body, new Set());
		}
		for (const finding of objectStateWalk(source, mod, member, symbols, memberCtx, activity, defaultQueries).findings) {
			push(...finding);
		}
	}
}
