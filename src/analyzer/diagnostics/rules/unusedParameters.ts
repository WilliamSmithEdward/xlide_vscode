// Unused procedure parameters and dead assignments to ByVal parameters (#1934).
//
// Every finding here is a structural fact about the module's own text, and
// stops where VBA, COM, or an Office/VB6 host constrains the procedure's
// signature: interface modules, `Implements` members, `WithEvents` and
// host/form/Access/VB6/ActiveX event handlers, `AddressOf` callbacks,
// `'@EntryPoint` and RibbonX callbacks (`IRibbonControl`/`IRibbonUI`), empty
// or `Err.Raise`-only stubs, and paired `Property` index parameters used by a
// sibling accessor of the same property.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { eventHandlerProcedureForName } from '../../completion/eventHandlers';
import { t } from '../../i18n';
import { firstTokenAtOrAfter } from '../../lexer/tokenHelpers';
import { tokenizeCached } from '../../lexer/tokenize';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	ModuleNode,
	ParameterNode,
	ProcedureNode,
	Span,
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { classifyReferenceKinds } from '../../references/referenceKinds';
import type { FormControlInfo } from '../../symbols/projectIndex';
import type { ModuleSymbolKind } from '../../symbols/symbolModel';
import type { PushFn } from '../analysisContext';
import {
	activeModuleMembers,
	forEachVariableGroup,
	isInactiveNode,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import {
	hasEntryPointAnnotation,
	isMemberName,
	isNamedArgument,
	type DeadCodeReference,
} from './deadCode';

const RIBBON_CALLBACK_TYPE = /^(?:office\.)?iribbon(?:control|ui)$/i;
const ACCESS_OR_VB6_EVENT_PREFIX = /^(?:form|report|detail|pageheadersection|pagefootersection|formheader|formfooter|reportheader|reportfooter)_/i;

function stripIdentifierBrackets(name: string): string {
	return name.startsWith('[') && name.endsWith(']') ? name.slice(1, -1) : name;
}

function activeProcedureParams(
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
): readonly ParameterNode[] {
	if (activity && proc.alternativeHeaders && activity.isInactive(proc.nameSpan ?? proc.span)) {
		const live = proc.alternativeHeaders.find((header) => !activity.isInactive(header.span));
		if (live) {
			return live.params;
		}
	}
	return proc.params;
}

function hasNonStubExecutableBody(
	source: string,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
): boolean {
	for (const node of proc.body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (node.kind === 'ConditionalDirective' || node.kind === 'VariableGroup') {
			continue;
		}
		if (!isLeafStatement(node)) {
			return true;
		}
		const text = source.slice(node.span.start, node.span.end).trim();
		if (
			!text
			|| text.startsWith("'")
			|| /^(?:Rem|Attribute|Dim|Const|Static|ReDim)\b/i.test(text)
			|| /\bErr\s*\.\s*Raise\b/i.test(text)
			|| /^Error\b/i.test(text)
		) {
			continue;
		}
		return true;
	}
	return false;
}

function collectAddressOfTargets(
	source: string,
	tokens: readonly VbaToken[],
): ReadonlySet<string> {
	const targets = new Set<string>();
	if (!/\baddressof\b/i.test(source)) {
		return targets;
	}
	for (let i = 0; i < tokens.length; i++) {
		if (tokenText(tokens[i]) !== 'addressof') {
			continue;
		}
		let next = i + 1;
		while (next < tokens.length && tokens[next].kind === 'comment') {
			next += 1;
		}
		const first = tokens[next];
		const firstName = tokenName(first);
		if (!firstName) {
			continue;
		}
		// `AddressOf ModuleName.Callback` names the procedure after the dot.
		if (tokens[next + 1]?.rawText === '.') {
			const memberName = tokenName(tokens[next + 2]);
			if (memberName) {
				targets.add(stripIdentifierBrackets(memberName).toLowerCase());
				continue;
			}
		}
		targets.add(stripIdentifierBrackets(firstName).toLowerCase());
	}
	return targets;
}

function collectBodyParameterReferences(
	tokens: readonly VbaToken[],
	proc: ProcedureNode,
	paramNames: ReadonlySet<string>,
): Map<string, DeadCodeReference[]> {
	const out = new Map<string, DeadCodeReference[]>();
	if (paramNames.size === 0) {
		return out;
	}
	const bodyStart = proc.bodySpan?.start ?? proc.span.end;
	const bodyEnd = proc.bodySpan?.end ?? proc.span.end;
	if (bodyStart >= bodyEnd) {
		return out;
	}
	const altHeaderSpans = proc.alternativeHeaders?.map((header) => header.span);
	const localDeclSites = new Set<number>();
	forEachVariableGroup(proc.body, (group) => {
		for (const decl of group.declarations) {
			if (decl.nameSpan) {
				localDeclSites.add(decl.nameSpan.start);
			}
		}
	});
	const first = firstTokenAtOrAfter(tokens, bodyStart);
	let prev: VbaToken | undefined = tokens[first - 1];
	let prev2: VbaToken | undefined = tokens[first - 2];
	for (let i = first; i < tokens.length; i++) {
		const token = tokens[i];
		if (token.start >= bodyEnd) {
			break;
		}
		if (altHeaderSpans?.some((span) => token.start >= span.start && token.start < span.end)) {
			if (token.kind !== 'comment') {
				prev2 = prev;
				prev = token;
			}
			continue;
		}
		const isName = token.kind === 'identifier' || token.kind === 'keyword' || token.kind === 'bracketedIdentifier';
		if (isName && !localDeclSites.has(token.start) && !isMemberName(prev) && !isNamedArgument(tokens[i + 1])) {
			const lower = stripIdentifierBrackets(token.rawText).toLowerCase();
			if (paramNames.has(lower)) {
				const next = tokens[i + 1];
				const readByForm = tokenText(prev) === 'for'
					|| (tokenText(prev) === 'each' && tokenText(prev2) === 'for')
					|| (!!next && next.kind === 'punctuation' && next.rawText === '(');
				const list = out.get(lower) ?? [];
				list.push({ offset: token.start, readByForm });
				out.set(lower, list);
			}
		}
		if (token.kind !== 'comment') {
			prev2 = prev;
			prev = token;
		}
	}
	return out;
}

/**
 * Procedure parameters nothing in the procedure body names (#1934), and
 * `ByVal` parameters whose every mention in the body is a plain assignment.
 */
export function checkUnusedParameters(
	source: string,
	mod: ModuleNode,
	moduleName: string | undefined,
	moduleKind: ModuleSymbolKind,
	activity: ConditionalActivityTracker | undefined,
	implementedInterfaces: ReadonlySet<string> | undefined,
	designerClass: string | undefined,
	implicitMembers: readonly FormControlInfo[] | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	if (moduleName !== undefined && implementedInterfaces?.has(moduleName.toLowerCase()) === true) {
		return;
	}
	const members = activeModuleMembers(mod, activity);
	const procedures = members.filter((member): member is ProcedureNode => member.kind === 'Procedure');
	if (procedures.length === 0) {
		return;
	}

	const excludedPrefixes: string[] = [];
	if (implicitMembers) {
		for (const control of implicitMembers) {
			if (control.name) {
				excludedPrefixes.push(`${stripIdentifierBrackets(control.name).toLowerCase()}_`);
			}
		}
	}
	const propertyGroups = new Map<string, ProcedureNode[]>();
	for (const member of members) {
		if (member.kind === 'Statement') {
			const toks = statementTokensAfterLeadingLabel(source, member.span);
			if (tokenText(toks[0]) === 'implements') {
				const ifaceToken = [...toks].reverse().find((tok) => tokenName(tok) !== undefined);
				if (ifaceToken) {
					excludedPrefixes.push(`${stripIdentifierBrackets(tokenName(ifaceToken)!).toLowerCase()}_`);
				}
			}
		} else if (member.kind === 'VariableGroup' && !member.isConst && member.withEvents) {
			for (const decl of member.declarations) {
				if (!activity?.isInactive(decl.span)) {
					excludedPrefixes.push(`${stripIdentifierBrackets(decl.name).toLowerCase()}_`);
				}
			}
		} else if (
			member.kind === 'Procedure'
			&& (member.procKind === 'PropertyGet' || member.procKind === 'PropertyLet' || member.procKind === 'PropertySet')
		) {
			const key = member.name.toLowerCase();
			const group = propertyGroups.get(key) ?? [];
			group.push(member);
			propertyGroups.set(key, group);
		}
	}

	const tokens = tokenizeCached(source);
	const addressOfTargets = moduleKind === 'standard'
		? collectAddressOfTargets(source, tokens)
		: new Set<string>();
	const refsCache = new Map<ProcedureNode, Map<string, DeadCodeReference[]>>();

	const refsFor = (proc: ProcedureNode, params: readonly ParameterNode[]): Map<string, DeadCodeReference[]> => {
		let cached = refsCache.get(proc);
		if (!cached) {
			const names = new Set(params.map((param) => stripIdentifierBrackets(param.name).toLowerCase()));
			cached = collectBodyParameterReferences(tokens, proc, names);
			refsCache.set(proc, cached);
		}
		return cached;
	};

	const propertyIndexLimit = (proc: ProcedureNode, params: readonly ParameterNode[]): number =>
		proc.procKind === 'PropertyGet' ? params.length : Math.max(0, params.length - 1);

	const hasDesignerControls = Boolean(designerClass) || moduleKind === 'userform' || moduleKind === 'document';
	const byValChecks: Array<{ param: ParameterNode; nameSpan: Span; refs: DeadCodeReference[] }> = [];
	const byValOffsets: number[] = [];

	for (const proc of procedures) {
		if (procedureFilter && !procedureFilter(proc)) {
			continue;
		}
		if (!proc.closed) {
			continue;
		}
		const params = activeProcedureParams(proc, activity);
		if (params.length === 0) {
			continue;
		}
		const lowerName = proc.name.toLowerCase();
		if (
			eventHandlerProcedureForName(proc.name)
			|| excludedPrefixes.some((prefix) => lowerName.startsWith(prefix))
			|| (hasDesignerControls && proc.procKind === 'Sub' && proc.name.includes('_'))
			|| (moduleKind !== 'standard' && proc.procKind === 'Sub' && ACCESS_OR_VB6_EVENT_PREFIX.test(proc.name))
			|| addressOfTargets.has(lowerName)
			|| hasEntryPointAnnotation(source, proc.span.start)
			|| params.some((param) => param.asType !== undefined && RIBBON_CALLBACK_TYPE.test(param.asType.trim()))
			|| !hasNonStubExecutableBody(source, proc, activity)
		) {
			continue;
		}

		const refsByName = refsFor(proc, params);
		const siblings = (proc.procKind === 'PropertyGet' || proc.procKind === 'PropertyLet' || proc.procKind === 'PropertySet')
			? propertyGroups.get(lowerName)
			: undefined;
		const indexLimit = siblings && siblings.length > 1 ? propertyIndexLimit(proc, params) : 0;

		const seen = new Set<string>();
		for (let i = 0; i < params.length; i++) {
			const param = params[i];
			if (!param.nameSpan) {
				continue;
			}
			const lower = stripIdentifierBrackets(param.name).toLowerCase();
			if (seen.has(lower)) {
				continue;
			}
			seen.add(lower);
			const refs = refsByName.get(lower);
			if (refs && refs.length > 0) {
				// Assigning to a ByVal parameter modifies only a local copy;
				// if it is never read, the assignment is dead (ByRef writes
				// flow back to the caller and stay quiet).
				if (param.byVal) {
					byValChecks.push({ param, nameSpan: param.nameSpan, refs });
					for (const ref of refs) {
						byValOffsets.push(ref.offset);
					}
				}
				continue;
			}
			// VBA requires matching index parameters across Property Get/Let/Set
			// accessors of the same property name.
			if (siblings && i < indexLimit) {
				const usedInSibling = siblings.some((sibling) => {
					if (sibling === proc) {
						return false;
					}
					const siblingParams = activeProcedureParams(sibling, activity);
					if (i >= propertyIndexLimit(sibling, siblingParams)) {
						return false;
					}
					const siblingParamName = stripIdentifierBrackets(siblingParams[i].name).toLowerCase();
					const siblingRefs = refsFor(sibling, siblingParams).get(siblingParamName);
					return siblingRefs !== undefined && siblingRefs.length > 0;
				});
				if (usedInSibling) {
					continue;
				}
			}
			push(
				'unusedParameter',
				t('vba.diag.unusedParameter', { name: param.name }),
				param.nameSpan,
			);
		}
	}

	if (byValChecks.length > 0) {
		const kinds = classifyReferenceKinds(source, byValOffsets);
		for (const check of byValChecks) {
			const everWritten = check.refs.some((ref) => kinds.get(ref.offset) === 'write' && !ref.readByForm);
			const everRead = check.refs.some((ref) => ref.readByForm || kinds.get(ref.offset) !== 'write');
			if (everWritten && !everRead) {
				push(
					'variableNeverRead',
					t('vba.diag.parameterNeverRead', { name: check.param.name }),
					check.nameSpan,
				);
			}
		}
	}
}
