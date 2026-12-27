// Rule: a class that says `Implements IFoo` must supply every member of IFoo
// as `IFoo_Member`, with the interface's parameter list (issue #125).
// Measured in Excel 16.0 (build 20326, 2026-09-25):
//
//  - implements-member-missing: `Implements IFoo` in a class with no
//    `IFoo_Name` for IFoo's `Name` -> "Object module needs to implement
//    'Name' for interface 'IFoo'".
//  - implements-member-signature: `Private Function IFoo_Name(ByVal extra As
//    Long) As String` against `Public Function Name() As String` ->
//    "Procedure declaration does not match description of event or procedure
//    having the same name".
//
// The interface is read from the project index, or from a read referenced
// project's exposed class (issue #1623, measured in Excel, Word, PowerPoint
// and Access 16.0: `Implements ProbeLibrary.Widget` with none of Widget's
// members is "Object module needs to implement 'Value' for interface
// 'Widget'"). A referenced class's surface keeps its members' names, not
// their signatures, so only that each one is implemented is judged. An
// interface from a type library is not judged.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { ModuleNode } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { isProcedureKind, procedureParamsFromSymbol, type VbaProjectClassMember, type VbaProjectClassMembers, type VbaSymbol } from '../../symbols/symbolModel';
import type { ModuleSymbolKind } from '../../symbols/symbolModel';
import type { VbaToken } from '../../lexer/tokenKinds';
import {
	referencedProjectNames,
	referencedProjectReached,
	type ReferencedLookupOrder,
	type ReferencedObjectMember,
	type ReferencedProjectSurface,
} from '../../symbols/referencedProjects';
import { resolveHostEnum } from '../../host/hostModel';
import { resolveVbaLibraryQualifier } from '../../runtime/vbaRuntime';
import { isObjectModuleKind, type PushFn } from '../analysisContext';
import { isKnownScalarType, normalizeType } from '../typeInference';
import { capitalizeWord as capitalize } from '../vbaRuleTables';
import {
	activeModuleMembers,
	absoluteSpan,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { joinLocalizedOr, t } from '../../i18n';

export function checkImplementsMembers(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	moduleKind: ModuleSymbolKind,
	projectClassMembers: readonly VbaProjectClassMembers[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	referenced: { surfaces?: readonly ReferencedProjectSurface[]; order?: ReferencedLookupOrder } = {},
): void {
	if (!isObjectModuleKind(moduleKind) || ((!projectClassMembers || projectClassMembers.length === 0) && !referenced.surfaces?.length)) {
		return;
	}
	const procedures = new Map<string, VbaSymbol[]>();
	for (const symbol of symbols.root.children ?? []) {
		if (isProcedureKind(symbol.kind)) {
			const lower = symbol.name.toLowerCase();
			procedures.set(lower, [...(procedures.get(lower) ?? []), symbol]);
		}
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Statement') {
			continue;
		}
		const toks = statementTokensAfterLeadingLabel(source, member.span);
		if (tokenText(toks[0]) !== 'implements') {
			continue;
		}
		// `Implements Lib.IFoo` names the interface last.
		const nameToken = [...toks].reverse().find((tok) => tokenName(tok) !== undefined);
		const interfaceName = nameToken ? tokenName(nameToken)! : undefined;
		if (!interfaceName || !nameToken) {
			continue;
		}
		// `Implements ProbeLibrary.Widget` names a referenced project's class;
		// otherwise the project's own class of the name comes first.
		const qualifier = qualifierOf(toks, nameToken);
		const referencedQualifier = qualifier !== undefined
			&& !!referenced.surfaces?.some((surface) => surface.name.toLowerCase() === qualifier.toLowerCase());
		const contract = referencedQualifier ? undefined : (projectClassMembers ?? []).find(
			(type) => type.kind === 'class' && type.exhaustive === true && type.name.toLowerCase() === interfaceName.toLowerCase(),
		);
		if (!contract) {
			const foreign = referencedQualifier || !(projectClassMembers ?? []).some((type) => type.name.toLowerCase() === interfaceName.toLowerCase())
				? referencedInterface(interfaceName, referencedQualifier ? qualifier : undefined, referenced)
				: undefined;
			// The VBE names the first member missing; the rest are listed with it.
			const missing = (foreign?.members ?? []).filter((required) => (procedures.get(`${foreign!.name}_${required.name}`.toLowerCase()) ?? []).length === 0);
			if (foreign && missing.length > 0) {
				const [first, ...rest] = missing;
				const impl = `${foreign.name}_${first.name}`;
				const msg = rest.length > 0
					? (first.kind === 'property'
						? t('vba.phrase.implementsMembers.missingForeignPropertyAndMore', { member: first.name, iface: foreign.name, impl, more: rest.map((required) => `'${foreign.name}_${required.name}'`).join(', ') })
						: t('vba.phrase.implementsMembers.missingForeignSubOrFunctionAndMore', { member: first.name, iface: foreign.name, impl, more: rest.map((required) => `'${foreign.name}_${required.name}'`).join(', ') }))
					: (first.kind === 'property'
						? t('vba.phrase.implementsMembers.missingForeignProperty', { member: first.name, iface: foreign.name, impl })
						: t('vba.phrase.implementsMembers.missingForeignSubOrFunction', { member: first.name, iface: foreign.name, impl }));
				push(
					'implementsMemberMissing',
					msg,
					absoluteSpan(member.span, nameToken),
				);
			}
			continue;
		}
		const projectEnums = new Set(
			(projectClassMembers ?? [])
				.filter((entry) => entry.kind === 'enum')
				.map((entry) => entry.name.toLowerCase()),
		);
		for (const required of contract.members) {
			// A Friend member, Enum, Enum member, or Const is no part of the interface
			// contract to implement (issue #291, measured in Excel 16.0).
			if (
				required.kind === 'event'
				|| required.visibility === 'Friend'
				|| required.symbolKind === 'enum'
				|| required.symbolKind === 'enumMember'
				|| required.symbolKind === 'constant'
			) {
				continue;
			}
			const implementations = procedures.get(`${contract.name}_${required.name}`.toLowerCase()) ?? [];
			const variable = required.kind === 'property' && !required.procedureParams && implementations.length > 0
				? variableImplementationProblem(required, implementations, projectEnums)
				: undefined;
			if (variable) {
				push(variable.missing ? 'implementsMemberMissing' : 'implementsMemberSignature', variable.missing ? t('vba.diag.implementsMembers.objectModuleNeedsToImplementFor', { name: required.name, name2: contract.name, message: variable.message }) : t('vba.diag.implementsMembers.doesNotMatchTheProcedureDeclaration', { name: variable.at.name, name2: contract.name, name3: required.name, message: variable.message }),
				variable.missing ? absoluteSpan(member.span, nameToken) : variable.at.nameSpan);
				continue;
			}
			if (implementations.length === 0) {
				push(
					'implementsMemberMissing',
					t('vba.diag.implementsMembers.objectModuleNeedsToImplementFor2', { name: required.name, name2: contract.name, detail: expectedProcedureLabel(contract.name, required) }),
					absoluteSpan(member.span, nameToken),
				);
				continue;
			}
			// A readable and writable property (a Public variable of the
			// interface, or a Get with a Let or Set) needs every accessor the
			// interface declares (issue #144, measured in Excel 16.0).
			if (required.kind === 'property' && required.procedureParams) {
				const missingAccessors: string[] = [];
				if (required.procedureParams.propertyGet && !implementations.some((impl) => impl.kind === 'propertyGet')) {
					missingAccessors.push('Get');
				}
				if (required.procedureParams.propertyLet && !implementations.some((impl) => impl.kind === 'propertyLet')) {
					missingAccessors.push('Let');
				}
				if (required.procedureParams.propertySet && !implementations.some((impl) => impl.kind === 'propertySet')) {
					missingAccessors.push('Set');
				}
				for (const missingKind of missingAccessors) {
					push(
						'implementsMemberMissing',
						t('vba.diag.implementsMembers.objectModuleNeedsToImplementFor3', { name: required.name, name2: contract.name, missingKind }),
						absoluteSpan(member.span, nameToken),
					);
				}
			} else if (required.kind === 'property' && required.writable && required.returns) {
				const hasGet = implementations.some((impl) => impl.kind === 'propertyGet');
				const hasSetter = implementations.some((impl) => impl.kind === 'propertyLet' || impl.kind === 'propertySet');
				if (!hasGet || !hasSetter) {
					push(
						'implementsMemberMissing',
						t('vba.diag.implementsMembers.objectModuleNeedsToImplementFor4', { name: required.name, name2: contract.name, arg: hasGet ? joinLocalizedOr(['Let', 'Set']) : 'Get', arg2: hasGet ? 'Get' : 'Let' }),
						absoluteSpan(member.span, nameToken),
					);
				}
			}
			for (const implementation of implementations) {
				const problem = signatureMismatch(required, implementation) ?? passingMismatch(required, implementation);
				if (problem) {
					push(
						'implementsMemberSignature',
						t('vba.diag.implementsMembers.doesNotMatchTheProcedureDeclaration2', { name: implementation.name, name2: contract.name, name3: required.name, problem }),
						implementation.nameSpan,
					);
				}
			}
		}
	}
}

/** The name before the interface's in `Implements Lib.IFoo`, or undefined for a bare name. */
function qualifierOf(toks: readonly VbaToken[], nameToken: VbaToken): string | undefined {
	const at = toks.indexOf(nameToken);
	return at >= 2 && toks[at - 1]?.rawText === '.' ? tokenName(toks[at - 2]) : undefined;
}

/**
 * A read referenced project's exposed class an Implements names, with the
 * members an implementing class must define: its Public procedures and
 * variables. Qualified, the named project's; bare, the first the lookup
 * reaches. Undefined for anything else, which is not judged.
 */
function referencedInterface(
	interfaceName: string,
	qualifier: string | undefined,
	referenced: { surfaces?: readonly ReferencedProjectSurface[]; order?: ReferencedLookupOrder },
): { name: string; members: readonly ReferencedObjectMember[] } | undefined {
	const lower = interfaceName.toLowerCase();
	const surfaces = referenced.surfaces;
	if (!surfaces?.length) { return undefined; }
	const project = qualifier !== undefined
		? surfaces.find((surface) => surface.name.toLowerCase() === qualifier.toLowerCase())
		: referenced.order && referencedProjectReached(lower, surfaces, referenced.order, (offered) => offered.types.has(lower));
	const module = project ? referencedProjectNames(project).modules.get(lower) : undefined;
	if (!module || module.kind !== 'class' || !module.visible || !module.objectMembers) { return undefined; }
	return { name: module.name, members: module.objectMembers };
}

/**
 * What else the VBE matches between an interface procedure and its
 * implementation (issue #291, measured in Excel 16.0): a Function is not
 * implemented by a Sub, and each parameter keeps its passing, ByVal or
 * ByRef (a plain one is ByRef), its Optional, and its default.
 */
function passingMismatch(required: VbaProjectClassMember, implementation: VbaSymbol): string | undefined {
	const declared = required.procedureParams;
	if (!declared) {
		return undefined;
	}
	if (declared.function && implementation.kind === 'sub') {
		return t('vba.phrase.implementsMembers.interfaceIsFunctionNotSub');
	}
	if (declared.sub && implementation.kind === 'function') {
		return t('vba.phrase.implementsMembers.interfaceIsSubNotFunction');
	}
	if (declared.propertyGet && (implementation.kind === 'function' || implementation.kind === 'sub')) {
		return t('vba.phrase.implementsMembers.interfaceIsPropertyGet', { kind: implementation.kind === 'function' ? 'Function' : 'Sub' });
	}
	const kind = implementation.kind as keyof typeof declared;
	const expected = declared[kind];
	if (!expected) {
		return undefined;
	}
	const actual = procedureParamsFromSymbol(implementation, { includePassing: true });
	for (let i = 0; i < Math.min(expected.length, actual.length); i++) {
		const want = expected[i];
		const got = actual[i];
		if (want.paramArray || got.paramArray) {
			continue;
		}
		if (Boolean(want.byVal) !== Boolean(got.byVal)) {
			return t('vba.phrase.implementsMembers.paramMismatch', { index: i + 1, actual: got.byVal ? 'ByVal' : 'ByRef', expected: want.byVal ? 'ByVal' : 'ByRef' });
		}
		if (want.optional !== got.optional) {
			return got.optional
				? t('vba.phrase.implementsMembers.paramOptionalHereRequiredOnInterface', { index: i + 1 })
				: t('vba.phrase.implementsMembers.paramRequiredHereOptionalOnInterface', { index: i + 1 });
		}
		if (want.optional && (want.defaultRaw ?? '').trim().toLowerCase() !== (got.defaultRaw ?? '').trim().toLowerCase()) {
			return t('vba.phrase.implementsMembers.paramDefaultMismatch', {
				index: i + 1,
				actual: got.defaultRaw?.trim() || t('vba.phrase.implementsMembers.defaultNothing'),
				expected: want.defaultRaw?.trim() || t('vba.phrase.implementsMembers.defaultNothing'),
			});
		}
	}
	return undefined;
}

/**
 * A Public variable of the interface, implemented by Property procedures
 * (issue #291, measured in Excel 16.0). A value type needs a Get and a Let
 * whose value is ByVal and of the variable's type; an object type a Get
 * and a Set whose value is ByVal; a Variant a Get, a Let and a Set, neither
 * value ByVal.
 */
function variableImplementationProblem(
	required: VbaProjectClassMember,
	implementations: readonly VbaSymbol[],
	projectEnums: ReadonlySet<string>,
): { missing: boolean; message: string; at: VbaSymbol } | undefined {
	const rawType = required.writeType ?? required.returns;
	const type = normalizeType(rawType) ?? 'variant';
	const bareType = type.includes('.') ? type.slice(type.lastIndexOf('.') + 1) : type;
	const isEnum = projectEnums.has(bareType)
		|| resolveVbaLibraryQualifier(bareType)?.constants !== undefined
		|| (rawType !== undefined && resolveHostEnum(rawType) !== undefined);
	const object = type === 'object' || (type !== 'variant' && !isKnownScalarType(type) && !isEnum);
	const byKind = (kind: string): VbaSymbol | undefined => implementations.find((impl) => impl.kind === kind);
	const get = byKind('propertyGet');
	const letter = byKind('propertyLet');
	const setter = byKind('propertySet');
	const name = `${implementations[0].name}`;
	const needs = (what: string): { missing: boolean; message: string; at: VbaSymbol } => ({ missing: true, message: t('vba.diag.implementsMembers.addAProperty', { what, name }), at: implementations[0] });
	if (!get) {
		return needs('Get');
	}
	if (type === 'variant' ? !letter || !setter : object ? !setter : !letter) {
		return needs(type === 'variant' ? (letter ? 'Set' : 'Let') : object ? 'Set' : 'Let');
	}
	const valueOf = (procedure: VbaSymbol | undefined) => {
		const params = procedure ? procedureParamsFromSymbol(procedure, { includePassing: true }) : [];
		return params[params.length - 1];
	};
	for (const procedure of [letter, setter]) {
		const value = valueOf(procedure);
		if (!procedure || !value) {
			continue;
		}
		const byVal = Boolean(value.byVal);
		if (type === 'variant' ? byVal : !byVal) {
			return { missing: false, message: t('vba.diag.implementsMembers.itsValueIsAndAPublic', { arg: byVal ? 'ByVal' : 'ByRef', type: type === 'variant' ? 'Variant' : capitalize(required.writeType ?? type), arg2: byVal ? 'ByRef' : 'ByVal' }), at: procedure };
		}
		if (!object && type !== 'variant' && (normalizeType(value.type) ?? 'variant') !== type) {
			return { missing: false, message: t('vba.diag.implementsMembers.itsValueIsAndTheInterface', { type: value.type ?? 'Variant', writeType: required.writeType }), at: procedure };
		}
	}
	if (!object && type !== 'variant' && (normalizeType(get.asType) ?? 'variant') !== type) {
		return { missing: false, message: t('vba.diag.implementsMembers.itReturnsAndTheInterfaceS', { arg: get.asType ?? 'Variant', writeType: required.writeType }), at: get };
	}
	return undefined;
}


function expectedProcedureLabel(interfaceName: string, member: VbaProjectClassMember): string {
	const name = `${interfaceName}_${member.name}`;
	if (member.kind === 'property') {
		return t('vba.phrase.implementsMembers.expectedProperty', { accessor: member.writable && !member.returns ? 'Let' : 'Get', name });
	}
	return member.returns
		? t('vba.phrase.implementsMembers.expectedFunction', { name })
		: t('vba.phrase.implementsMembers.expectedSubOrFunction', { name });
}

interface ParsedParam {
	type: string;
	isArray: boolean;
}

/** The parameter list and return type an interface member's signature label states. */
function parseSignature(signature: string | undefined): { params: ParsedParam[]; returns: string } | undefined {
	if (!signature) {
		return undefined;
	}
	const open = signature.indexOf('(');
	if (open < 0) {
		return undefined;
	}
	// Parentheses and commas inside a string default are text: `Optional sep
	// As String = ", "` is one parameter and `= ")"` does not end the list
	// (issue #144).
	let depth = 0;
	let close = -1;
	let inString = false;
	const parts: string[] = [];
	let partStart = open + 1;
	for (let i = open; i < signature.length; i++) {
		const ch = signature[i];
		if (ch === '"') {
			inString = !inString;
			continue;
		}
		if (inString) {
			continue;
		}
		if (ch === '(') {
			depth++;
		} else if (ch === ')') {
			depth--;
			if (depth === 0) {
				close = i;
				break;
			}
		} else if (ch === ',' && depth === 1) {
			parts.push(signature.slice(partStart, i));
			partStart = i + 1;
		}
	}
	if (close < 0) {
		return undefined;
	}
	parts.push(signature.slice(partStart, close));
	const inner = signature.slice(open + 1, close).trim();
	const params = inner.length === 0 ? [] : parts.map((part) => {
		// Project signature labels wrap optional parameters in brackets. Those delimiters
		// are presentation, not part of the type (otherwise Date becomes "Date]").
		const label = part.trim();
		const parameter = label.startsWith('[') && label.endsWith(']') ? label.slice(1, -1) : label;
		const text = parameter.replace(/^(?:(?:Optional|ByVal|ByRef|ParamArray)\s+)+/i, '').replace(/\s*=.*$/, '');
		const asMatch = /\sAs\s+(.+)$/i.exec(text);
		return {
			type: normalizeType(asMatch ? asMatch[1].trim() : undefined) ?? 'variant',
			isArray: /\(\s*\)/.test(text.replace(/\sAs\s.*$/i, '')),
		};
	});
	const returnsMatch = /\)\s*As\s+(.+)$/i.exec(signature.slice(close));
	return { params, returns: normalizeType(returnsMatch ? returnsMatch[1].trim() : undefined) ?? 'variant' };
}

function signatureMismatch(required: VbaProjectClassMember, implementation: VbaSymbol): string | undefined {
	const expected = parseSignature(required.signature);
	if (!expected) {
		return undefined;
	}
	const params = (implementation.children ?? []).filter((child) => child.kind === 'parameter');
	// A setter's last parameter is the value the interface property holds.
	const compared = implementation.kind === 'propertyLet' || implementation.kind === 'propertySet' ? params.slice(0, -1) : params;
	if (compared.length !== expected.params.length) {
		return expected.params.length === 1
			? t('vba.phrase.implementsMembers.paramCountMismatchSingular', { expected: expected.params.length, actual: compared.length })
			: t('vba.phrase.implementsMembers.paramCountMismatchPlural', { expected: expected.params.length, actual: compared.length });
	}
	const bareType = (type: string): string => {
		const dot = type.lastIndexOf('.');
		return dot >= 0 ? type.slice(dot + 1) : type;
	};
	for (let i = 0; i < compared.length; i++) {
		const actualType = normalizeType(compared[i].asType) ?? 'variant';
		if (bareType(actualType) !== bareType(expected.params[i].type) || Boolean(compared[i].isArray) !== expected.params[i].isArray) {
			return t('vba.phrase.implementsMembers.paramMismatch', { index: i + 1, actual: compared[i].asType ?? 'Variant', expected: expected.params[i].type });
		}
	}
	if ((implementation.kind === 'propertyLet' || implementation.kind === 'propertySet') && params.length > 0) {
		const expectedSetterParams = required.procedureParams?.[implementation.kind];
		const expectedValueParam = expectedSetterParams?.[expectedSetterParams.length - 1];
		const actualValueParam = params[params.length - 1];
		if (expectedValueParam) {
			const expectedValType = normalizeType(expectedValueParam.type) ?? 'variant';
			const actualValType = normalizeType(actualValueParam.asType) ?? 'variant';
			if (bareType(actualValType) !== bareType(expectedValType) || Boolean(actualValueParam.isArray) !== Boolean(expectedValueParam.isArray)) {
				return t('vba.phrase.implementsMembers.valueParamTypeMismatch', { actual: actualValueParam.asType ?? 'Variant', expected: expectedValueParam.type ?? 'Variant' });
			}
		}
	}
	if (implementation.kind === 'function' || implementation.kind === 'propertyGet') {
		const actualReturn = normalizeType(implementation.asType) ?? 'variant';
		if (required.returns !== undefined && bareType(actualReturn) !== bareType(expected.returns)) {
			return t('vba.phrase.implementsMembers.returnTypeMismatch', { actual: implementation.asType ?? 'Variant', expected: required.returns });
		}
	}
	return undefined;
}
