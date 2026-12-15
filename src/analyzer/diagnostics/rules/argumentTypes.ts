import {sourceSetterAssignment, invalidSetterAssignmentArity} from '../setterAssignment';
// Rule family: call-argument types (audit #0).
//
// Extracted verbatim from analyzeModule.ts: declared-signature argument-type
// validation for the same call surface the arity family walks.

import { statementLabelDeclaration } from '../../flow/procedureLabels';
import type { BodyNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { heldObjectsAt } from '../heldObjects';
import { elementKey, knownIndex, straightLineAssignments } from '../straightLineValues';
import { dateLiteralSerial } from '../../constants/dateLiteral';
import type { MemberCompletionContext } from '../../completion/memberAccess';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type {
	VbaProcedureSignature,
	VbaSymbol,
} from '../../symbols/symbolModel';
import {
	procedureSymbolFor,
	type PushFn,
} from '../analysisContext';
import {
	extractCall,
	extractQualifiedCall,
} from '../callExtraction';
import {
	callableTypeSignaturesFor,
	createObjectDefaultQueries,
	createProjectInterfaceSharingLookup,
	createObjectTypeImplementationLookup,
	expressionCalls,
	knownLocalLiteralValuesAt,
	memberExpressionCalls,
	memberStatementCalls,
	normalizeType,
	sourceBindingTypeResolvers,
	sourceNameScopeFor,
	typeEnvironmentFor,
	VALUE_HELD,
	validateArgumentTypes,
	validateArgumentTypesForSignature,
} from '../typeInference';
import { blockHeaderLineSpan, rawExpressionTokens, statementAndBranchSpans, statementTokens, tokenName, tokenText, type ProcedureStatementVisitor } from '../walker';

/**
 * Rule: when both a callable parameter type and an argument type are known, flag
 * high-confidence mismatches. This first slice is deliberately conservative:
 * unknowns and Variant are accepted, and VBA's normal coercions are allowed
 * unless a literal is clearly incompatible (for example `"blah"` for Currency).
 *
 * Per-statement rule: rides the shared procedure-statement walk (audit #0).
 */
export function checkArgumentTypes(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	memberCtx: MemberCompletionContext,
	push: PushFn,
	activity?: ConditionalActivityTracker,
): ProcedureStatementVisitor {
	const moduleSignatures = callableTypeSignaturesFor(symbols, projectProcedures);
	const defaultQueries = createObjectDefaultQueries(memberCtx);
	const objectQueries = {
		resolveType: defaultQueries.resolveType,
		needsIndex: defaultQueries.needsIndex,
		shareInterfaces: createProjectInterfaceSharingLookup(memberCtx),
		implementsType: createObjectTypeImplementationLookup(),
	};
	return (member) => {
		const env = typeEnvironmentFor(symbols, member);
		const sourceNames = sourceNameScopeFor(symbols, member, projectVisibleSymbols);
		const procSym = procedureSymbolFor(symbols, member);
		const { resolveExpressionType, resolveQualifiedExpressionType } =
			sourceBindingTypeResolvers(symbols, procSym, projectVisibleSymbols);
		// What a local holds at the statement (issue #246), and a Variant still
		// holding Empty, a number or a String there (issue #410).
		let heldAt: ReturnType<typeof heldObjectsAt> | undefined;
		const variantLocals = new Set((procSym?.children ?? [])
			.filter((child) => child.kind === 'localVariable' && child.visibility !== 'Static' && !child.isArray && (!child.asType || child.asType.toLowerCase() === 'variant'))
			.map((child) => child.name.toLowerCase()));
		let reaching: ReturnType<typeof straightLineAssignments> | undefined;
		let localValuesAt: ReturnType<typeof knownLocalLiteralValuesAt> | undefined;
		const valuesAt: ReturnType<typeof knownLocalLiteralValuesAt> = (node) =>
			(localValuesAt ??= knownLocalLiteralValuesAt(source, member, symbols, activity))(node);
		// Where each name is first named: a Variant local is Empty there,
		// though the call may pass it ByRef. A parameter holds what the caller
		// gave it, and a Static local what an earlier call left.
		const plainLocals = new Set(member.modifiers.some((word) => word.toLowerCase() === 'static') ? [] : (procSym?.children ?? []).filter((child) => child.kind === 'localVariable' && child.visibility !== 'Static').map((child) => child.name.toLowerCase()));
		let firstNamed: Map<string, number> | undefined;
		const namedFirstAt = (lower: string, at: number): boolean => {
			if (!plainLocals.has(lower)) {
				return false;
			}
			if (!firstNamed) {
				const found = new Map<string, number>();
				firstNamed = found;
				let sawLabel = false;
				const record = (span: Span, unsafe: boolean): void => {
					const counts = new Map<string, number>();
					const toks = statementTokens(source, span);
					for (const tok of toks) {
						const name = tokenName(tok)?.toLowerCase();
						if (name) {
							counts.set(name, (counts.get(name) ?? 0) + 1);
						}
					}
					for (const [name, count] of counts) {
						if (!found.has(name)) {
							found.set(name, unsafe || count > 1 ? -1 : span.start);
						}
					}
				};
				const walk = (body: readonly BodyNode[], inLoop: boolean): void => {
					for (const node of body) {
						if (activity?.isInactive(node.span)) { continue; }
						if (isLeafStatement(node)) {
							if (statementLabelDeclaration(source, node.span)) { sawLabel = true; }
							const isSingleLineIf = node.kind === 'Statement' && !!node.singleLineIfBranches;
							record(node.span, inLoop || sawLabel || isSingleLineIf);
							continue;
						}
						if (node.kind === 'VariableGroup') { continue; }
						const loop = inLoop || node.kind === 'ForBlock' || node.kind === 'DoBlock' || node.kind === 'WhileBlock';
						if (node.kind === 'IfBlock') {
							for (const branch of node.branches) {
								if (activity?.isInactive(branch.headerSpan)) { continue; }
								record(branch.headerSpan, loop || sawLabel);
								walk(branch.body, loop);
							}
						} else if ('body' in node && Array.isArray(node.body)) {
							record(blockHeaderLineSpan(source, node.span), loop || sawLabel);
							walk(node.body as readonly BodyNode[], loop);
						}
					}
				};
				walk(member.body, false);
			}
			return firstNamed.get(lower) === at;
		};
		return (stmt) => {
			const heldClassOf = (lower: string): string | undefined => (heldAt ??= heldObjectsAt(source, member, symbols, activity))(stmt).classes.get(lower)
				?? (normalizeType(env.get(lower)) === 'variant'
					&& (['empty', 'number', 'string'].includes(valuesAt(stmt).get(lower)?.kind ?? '') || namedFirstAt(lower, stmt.span.start)) ? VALUE_HELD : undefined);
			// A Variant local a straight line has just given Null (issue #324).
			// An element of an array, "a(i)", the subscript naming it here (issue #332).
			const heldNull = (lower: string): boolean => {
				const element = /^([^(]+)\((.+)\)$/.exec(lower);
				if (!element && !variantLocals.has(lower)) {
					return false;
				}
				const here = (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt);
				const index = element ? knownIndex(rawExpressionTokens(element[2]), here ?? new Map()) : undefined;
				const key = element ? (index === undefined ? undefined : elementKey(element[1], index)) : lower;
				const held = key === undefined ? undefined : here?.get(key)?.filter((tok) => tok.kind !== 'comment');
				return held?.length === 1 && tokenText(held[0]) === 'null';
			};
			// The number, or for a call to the project's own procedure the
			// String, a local holds here (issues #332 and #558).
			const heldNumber = (lower: string): number | string | undefined => {
				const held = valuesAt(stmt).get(lower);
				if ((held?.kind === 'number' || held?.kind === 'string') && !held.contentMutated) {
					return held.value;
				}
				// A Date local a straight line has just set to a Date literal
				// passes its serial: #1/2/2000# is 36527 (issue #558).
				const value = normalizeType(env.get(lower)) === 'date'
					? (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt)?.get(lower)?.filter((tok) => tok.kind !== 'comment')
					: undefined;
				return value?.length === 1 && value[0].kind === 'dateLiteral' ? dateLiteralSerial(value[0].rawText) : undefined;
			};
			// `Call Two(Nothing, 1)` is found both as an expression call and as
			// the statement's call; report each argument once (issue #223).
			const reported = new Set<string>();
			const pushOnce: PushFn = (code, message, span, data) => {
				const key = `${span.start}:${span.end}:${message}`;
				if (!reported.has(key)) {
					reported.add(key);
					push(code, message, span, data);
				}
			};
			const setters = statementAndBranchSpans(stmt).map(span => sourceSetterAssignment(source,span,symbols,procSym,projectVisibleSymbols,memberCtx)).filter(setter => setter !== undefined);
			const setterNames = new Set(setters.map(setter => setter.nameSpan.start));
			for (const setter of setters) {
				if (invalidSetterAssignmentArity(setter,source,()=>{})) { continue; }
				validateArgumentTypesForSignature({name:setter.name,params:setter.indexParams},setter,env,moduleSignatures,sourceNames,
					source,memberCtx,pushOnce,resolveExpressionType,resolveQualifiedExpressionType,heldClassOf,heldNull,heldNumber,objectQueries);
			}
			for (const call of expressionCalls(source, stmt.span, moduleSignatures, sourceNames)) {
				if (setterNames.has(call.nameSpan.start)) { continue; }
				validateArgumentTypes(
					call,
					env,
					moduleSignatures,
					sourceNames,
					source,
					memberCtx,
					pushOnce,
					resolveExpressionType,
					resolveQualifiedExpressionType,
					heldClassOf,
					heldNull,
					heldNumber,
					objectQueries,
				);
			}
			for (const memberCall of memberExpressionCalls(
				source,
				stmt.span,
				memberCtx,
			)) {
				if (setterNames.has(memberCall.call.nameSpan.start)) { continue; }
				validateArgumentTypesForSignature(
					memberCall.signature,
					memberCall.call,
					env,
					moduleSignatures,
					sourceNames,
					source,
					memberCtx,
					pushOnce,
					resolveExpressionType,
					resolveQualifiedExpressionType,
					heldClassOf,
					heldNull,
					heldNumber,
					objectQueries,
				);
			}
			for (const span of statementAndBranchSpans(stmt)) {
				for (const memberCall of memberStatementCalls(
					source,
					span,
					memberCtx,
				)) {
					if (setterNames.has(memberCall.call.nameSpan.start)) { continue; }
					validateArgumentTypesForSignature(
						memberCall.signature,
						memberCall.call,
						env,
						moduleSignatures,
						sourceNames,
						source,
						memberCtx,
						pushOnce,
						resolveExpressionType,
						resolveQualifiedExpressionType,
						heldClassOf,
						heldNull,
						heldNumber,
						objectQueries,
					);
				}
			}
			// A single-line If's branch is a statement call too: `If x Then Sl Nothing` (issue #254).
			for (const span of statementAndBranchSpans(stmt)) {
				const statementCall = extractCall(source, span) ?? extractQualifiedCall(source, span, moduleSignatures, sourceNames);
				if (statementCall) {
					validateArgumentTypes(
						statementCall,
						env,
						moduleSignatures,
						sourceNames,
						source,
						memberCtx,
						pushOnce,
						resolveExpressionType,
						resolveQualifiedExpressionType,
						heldClassOf,
						heldNull,
						heldNumber,
						objectQueries,
					);
				}
			}
		};
	};
}
