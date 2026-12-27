// Declaration-site rules: module/reserved names, property accessors, parameter limits, and UDT constraints.

import {
	resolveTypeName
} from '../../completion/typeCompletion';
import { scalarLibraryAliasPrimitive } from '../../runtime/vbaScalarAliases';
import {
	type ConditionalActivityTracker
} from '../../conditional/conditionalCompilation';
import { t } from '../../i18n';
import { isReservedIdentifier } from '../../lexer/keywordTable';
import type {
	ModuleNode,
	ParameterNode,
	ProcedureNode,
	Span,
	VariableGroupNode
} from '../../parser/nodes';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { ModuleSymbolKind } from '../../symbols/symbolModel';
import {
	type AnalyzeModuleOptions,
	type PushFn
} from '../analysisContext';
import {
	declarationNameHit,
	NameTokenHit,
	nameTokenHit
} from '../rules/shared';
import {
	defTypeOf,
	isKnownScalarType,
	normalizeType
} from '../typeInference';
import {
	activeModuleMembers,
	declaredNameSpan,
	forEachVariableGroup,
	statementTokens,
	tokenName,
	tokenText
} from '../walker';
import { consumeDeclarationTypeName,firstLineSpan,keywordSpan,PROC_MODIFIERS } from './declarationsPlacement';

/**
 * The names the VBE refuses for a module (issues #247 and #357, measured in
 * Excel 16.0): adding one fails with 0x800AC3D4, renaming to one with
 * 50132. Line, Width, Name, Err, Mid, Time, Error, Reset, Beep, Load,
 * Unload, Access, Base, Compare, Explicit, Object, Property and Step are
 * accepted.
 */
const REFUSED_MODULE_NAMES: ReadonlySet<string> = new Set([
	'addressof', 'and', 'any', 'array', 'as', 'attribute', 'boolean', 'byref', 'byte', 'byval',
	'call', 'case', 'cdate', 'circle', 'close', 'const', 'currency', 'date', 'debug', 'decimal', 'declare', 'dim',
	'do', 'double', 'each', 'else', 'elseif', 'empty', 'end', 'enum', 'eqv', 'erase',
	'event', 'exit', 'false', 'for', 'friend', 'function', 'get', 'global', 'gosub', 'goto', 'if',
	'imp', 'implements', 'in', 'input', 'integer', 'is', 'lbound', 'len', 'lenb', 'let',
	'like', 'lock', 'long', 'longlong', 'longptr', 'loop', 'lset', 'me', 'mod', 'new', 'next', 'not',
	'nothing', 'null', 'on', 'open', 'option', 'optional', 'or', 'paramarray', 'preserve', 'print',
	'private', 'pset', 'public', 'put', 'raiseevent', 'redim', 'rem', 'resume', 'return', 'rset',
	'scale', 'seek', 'select', 'set', 'shared', 'single', 'spc', 'static', 'stop', 'string',
	'sub', 'tab', 'then', 'to', 'true', 'type', 'typeof', 'unlock', 'until', 'variant',
	'wend', 'while', 'with', 'withevents', 'write', 'xor',
]);

/**
 * The libraries every project of a host references, which a module cannot
 * share a name with: renaming one to Excel, VBA, Office or stdole fails
 * with 32813, "Name conflicts with existing module, project, or object
 * library" (issue #357, measured in Excel 16.0). Word, Access and
 * PowerPoint are accepted there, being libraries an Excel project does
 * not reference.
 */
const REFERENCED_LIBRARIES: ReadonlySet<string> = new Set(['vba', 'office', 'stdole']);
const HOST_LIBRARIES: ReadonlySet<string> = new Set(['excel', 'word', 'powerpoint', 'access']);

/**
 * A module named a word the VBE refuses. A file can still hold one, and its
 * procedures run called bare, but a call through its name does not compile.
 * The `Attribute VB_Name` line is marked, or else the first line.
 */
export function checkModuleName(source: string, moduleName: string | undefined, push: PushFn, hostName?: string): void {
	const lower = moduleName?.toLowerCase() ?? '';
	const library = REFERENCED_LIBRARIES.has(lower) || (HOST_LIBRARIES.has(lower) && lower === (hostName ?? 'Excel').toLowerCase());
	if (!moduleName || (!library && !REFUSED_MODULE_NAMES.has(lower))) {
		return;
	}
	const attribute = /^[ \t]*Attribute[ \t]+VB_Name[ \t]*=[ \t]*"([^"]*)"/im.exec(source);
	const start = attribute ? attribute.index + attribute[0].length - attribute[1].length - 2 : 0;
	const end = attribute ? start + attribute[1].length + 2 : Math.max(0, source.search(/\r?\n|$/));
	push(
		'invalidDeclarationName',
		library ? t('vba.diag.declarations.namesAnObjectLibraryEveryProject', { moduleName }) : t('vba.diag.declarations.reservedVbaKeywordCannotNameA', { moduleName }),
		{ start, end },
	);
}

/** True when the text after `As` names a type: `Long`, `[Long]`, `New Collection`. */
function namesAsType(asType: string | undefined): boolean {
	return /^(?:New\s+|(?!New(?:\s|$)))(?:[\p{L}_]|\[[^\]])/iu.test(asType ?? '');
}

type ReservedDeclarationKind =
	| 'variable'
	| 'userType'
	| 'typeField'
	| 'enum'
	| 'enumMember'
	| 'declareProcedure'
	| 'procedure'
	| 'parameter';

function reservedDeclarationKindLabel(kind: ReservedDeclarationKind): string {
	switch (kind) {
		case 'variable':
			return t('vba.phrase.declarationsMembers.kindVariable');
		case 'userType':
			return t('vba.phrase.declarationsMembers.kindUserDefinedType');
		case 'typeField':
			return t('vba.phrase.declarationsMembers.kindTypeField');
		case 'enum':
			return t('vba.phrase.declarationsMembers.kindEnum');
		case 'enumMember':
			return t('vba.phrase.declarationsMembers.kindEnumMember');
		case 'declareProcedure':
			return t('vba.phrase.declarationsMembers.kindDeclareProcedure');
		case 'procedure':
			return t('vba.phrase.declarationsMembers.kindProcedure');
		case 'parameter':
			return t('vba.phrase.declarationsMembers.kindParameter');
	}
}

export function checkReservedDeclarationNames(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const report = (kind: ReservedDeclarationKind, hit: NameTokenHit | undefined): void => {
		if (!hit || hit.bracketed || !isReservedIdentifier(hit.name)) {
			return;
		}
		if (kind === 'typeField' && hit.name.toLowerCase() === 'type') {
			return;
		}
		push(
			'invalidDeclarationName',
			t('vba.diag.declarations.reservedVbaKeywordCannotBeUsed', { name: hit.name, kind: reservedDeclarationKindLabel(kind) }),
			hit.span,
		);
	};

	const inspectVariableGroup = (group: VariableGroupNode): void => {
		for (const decl of group.declarations) {
			report('variable', declarationNameHit(source, decl.span, decl.name));
		}
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspectVariableGroup(member);
			continue;
		}
		if (member.kind === 'Type') {
			report('userType', typeOrEnumNameHit(source, member.span, 'type'));
			for (const field of member.fields) {
				// A reserved word names a Type member when an As clause with a type
				// follows: `Next As Long`, `Long As Long`, `Loop As New Collection`
				// (VBE oracle reserved_member_name_*). An array clause, a type
				// suffix or an As with no type is still a syntax error, and so is
				// `Me As Long` (Expected: =).
				if (field.name.toLowerCase() !== 'me' && field.hasAsClause && !field.typeSuffix && !field.isArray && namesAsType(field.asType)) {
					continue;
				}
				report('typeField', declarationNameHit(source, field.span, field.name));
			}
			continue;
		}
		if (member.kind === 'Enum') {
			report('enum', typeOrEnumNameHit(source, member.span, 'enum'));
			for (const enumMember of member.members) {
				report('enumMember', declarationNameHit(source, enumMember.span, enumMember.name));
			}
			continue;
		}
		if (member.kind === 'Declare') {
			report('declareProcedure', declareNameHit(source, member.span));
			continue;
		}
		if (member.kind !== 'Procedure') {
			continue;
		}
		report('procedure', procedureNameHit(source, member));
		for (const param of member.params) {
			report('parameter', declarationNameHit(source, param.span, param.name));
		}
		forEachVariableGroup(member.body, inspectVariableGroup, activity);
	}
}

/**
 * Rule: Property Let/Set setters receive the assigned value through the final
 * parameter. A setter with no parameters has no value slot, setters have no
 * return type, and Property Set value parameters must be object references.
 * A Property Let's value parameter may be of any type (issue #107).
 */
export function checkPropertySetterValueParameters(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	opts?: AnalyzeModuleOptions,
): void {
	const localNonObjectTypes = new Map<string, 'Enum' | 'Type'>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Enum') {
			localNonObjectTypes.set(member.name.toLowerCase(), 'Enum');
		} else if (member.kind === 'Type') {
			localNonObjectTypes.set(member.name.toLowerCase(), 'Type');
		}
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (
			member.kind !== 'Procedure' ||
			(member.procKind !== 'PropertyLet' && member.procKind !== 'PropertySet')
		) {
			continue;
		}
		if (member.hasAsClause) {
			const label = member.procKind === 'PropertyLet' ? 'Property Let' : 'Property Set';
			push(
				'propertySetterReturnType',
				t('vba.diag.declarations.cannotDeclareAReturnTypeUse', { label, name: member.name }),
				propertySetterReturnTypeSpan(source, member),
			);
		}
		// A ParamArray cannot be the value: `Property Let P(ParamArray v())` is
		// "Argument not optional" (issue #266, measured in Excel 16.0).
		if (member.params.length > 0 && !member.params[member.params.length - 1].paramArray) {
			const valueParam = member.params[member.params.length - 1];
			if (member.procKind === 'PropertySet') {
				if (valueParam.isArray) {
					push(
						'propertySetScalarValue',
						t('vba.diag.declarations.propertySetFinalValueParameterMust', { name: member.name, name2: valueParam.name }),
						declaredNameSpan(source, valueParam.span, valueParam.name),
					);
				} else if (valueParam.typeSuffix) {
					push(
						'propertySetScalarValue',
						t('vba.diag.declarations.propertySetFinalValueParameterMust2', { name: member.name, name2: valueParam.name, typeSuffix: valueParam.typeSuffix }),
						declaredNameSpan(source, valueParam.span, valueParam.name),
					);
				} else {
					const normalized = normalizeType(valueParam.asType);
					const localKind = valueParam.asType ? localNonObjectTypes.get(valueParam.asType.trim().toLowerCase()) : undefined;
					const resolved = valueParam.asType && !localKind
						? resolveTypeName(valueParam.asType, {
							projectTypes: opts?.projectTypes,
							model: opts?.hostModel,
						})
						: undefined;
					// VBE7 compiles `Property Set P(ByVal v As LONG_PTR)` and `As OLE_COLOR`
					// (measured in Excel 16.0), rejecting only built-in scalars, Enums, and UDTs.
					const isScalarAlias = localKind === undefined && normalized !== undefined && scalarLibraryAliasPrimitive(normalized) !== undefined;
					const nonObjectType = !isScalarAlias && (
						(normalized && isKnownScalarType(normalized))
						|| localKind !== undefined
						|| resolved?.kind === 'enum'
						|| resolved?.kind === 'userType'
					);
					if (nonObjectType) {
						push(
							'propertySetScalarValue',
							t('vba.diag.declarations.propertySetFinalValueParameterMust3', { name: member.name, name2: valueParam.name, asType: valueParam.asType }),
							declaredNameSpan(source, valueParam.span, valueParam.name),
						);
					}
				}
			}
			// A Property Let's value parameter may be any type, object types
			// included: `Property Let Item(ByVal v As Object)`, `As Worksheet` and
			// `As <project class>` all compile, and `h.Item = New Collection`
			// calls the Let (issue #107, measured in Excel 16.0). The old
			// property-let-object-value report was wrong and is retired.
			continue;
		}
		const label = member.procKind === 'PropertyLet' ? 'Property Let' : 'Property Set';
		push(
			'propertySetterMissingValue',
			member.params.length > 0 ? t('vba.diag.declarations.mustTakeItsValueInA', { label, name: member.name }) : t('vba.diag.declarations.mustIncludeAFinalValueParameter', { label, name: member.name }),
			declaredNameSpan(source, member.span, member.name),
		);
	}
}

function propertySetterReturnTypeSpan(source: string, proc: ProcedureNode): Span {
	const header = firstLineSpan(source, proc.span);
	const toks = statementTokens(source, header);
	let i = 0;
	while (i < toks.length && PROC_MODIFIERS.has(tokenText(toks[i]))) {
		i++;
	}
	if (tokenText(toks[i]) === 'property') {
		i += 2; // Property + Let/Set
	}
	i++; // property name
	if (toks[i]?.rawText !== '(') {
		return keywordSpan(source, header, 'as');
	}
	let depth = 0;
	while (i < toks.length) {
		const raw = toks[i].rawText;
		if (raw === '(') {
			depth++;
		} else if (raw === ')') {
			depth--;
			if (depth === 0) {
				i++;
				break;
			}
		}
		i++;
	}
	if (tokenText(toks[i]) !== 'as') {
		return keywordSpan(source, header, 'as');
	}
	const asToken = toks[i];
	const typeStart = i + 1;
	let typeEnd = consumeDeclarationTypeName(toks, typeStart);
	if (typeEnd === typeStart) {
		typeEnd = i + 1;
	}
	const endToken = toks[typeEnd - 1] ?? asToken;
	return {
		start: header.start + asToken.start,
		end: header.start + endToken.end,
	};
}

interface PropertyAccessorGroup {
	name: string;
	gets: ProcedureNode[];
	setters: ProcedureNode[];
}

/**
 * Rule: paired Property Get and Let/Set declarations for the same property use
 * the same index-argument shape. Let/Set add a final assigned-value parameter,
 * which is not part of the index-argument comparison.
 */
export function checkPropertyAccessorSignatures(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	symbols?: ReturnType<typeof buildModuleSymbols>,
): void {
	const groups = new Map<string, PropertyAccessorGroup>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (
			member.kind !== 'Procedure' ||
			(member.procKind !== 'PropertyGet' &&
				member.procKind !== 'PropertyLet' &&
				member.procKind !== 'PropertySet')
		) {
			continue;
		}
		const key = member.name.toLowerCase();
		let group = groups.get(key);
		if (!group) {
			group = { name: member.name, gets: [], setters: [] };
			groups.set(key, group);
		}
		if (member.procKind === 'PropertyGet') {
			group.gets.push(member);
		} else {
			group.setters.push(member);
		}
	}

	for (const group of groups.values()) {
		if (group.gets.length === 0 && group.setters.length === 2) {
			// A Let and a Set with no Get: their index parameters must match
			// (issue #266, measured in Excel 16.0).
			const [first, second] = group.setters;
			const firstIndexes = first.params.slice(0, -1);
			const secondIndexes = second.params.slice(0, -1);
			const reason = propertyIndexParameterMismatch(firstIndexes, secondIndexes, symbols);
			if (reason) {
				push(
					'propertyAccessorSignatureMismatch',
					t('vba.diag.declarations.argumentListMustMatchBeforeThe', { detail: propertyProcedureLabel(second.procKind), name: second.name, detail2: propertyProcedureLabel(first.procKind), name2: first.name, reason }),
					declaredNameSpan(source, second.span, second.name),
				);
			}
			continue;
		}
		if (group.gets.length !== 1) {
			continue;
		}
		const getter = group.gets[0];
		for (const setter of group.setters) {
			if (setter.params.length === 0) {
				continue;
			}
			const reason = propertyIndexParameterMismatch(
				getter.params,
				setter.params.slice(0, -1),
				symbols,
			);
			if (reason) {
				push(
					'propertyAccessorSignatureMismatch',
					t('vba.diag.declarations.argumentListMustMatchPropertyGet', { detail: propertyProcedureLabel(setter.procKind), name: setter.name, name2: getter.name, reason }),
					declaredNameSpan(source, setter.span, setter.name),
				);
				continue;
			}
			// A Let's value parameter must have the Get's type: `Get Size() As
			// Long` with `Let Size(ByVal v As Integer)` is "Definitions of
			// property procedures for the same property are inconsistent"
			// (issue #124, measured in Excel 16.0). Either side without a type
			// is Variant. A Set's value is never compared: Variant, Object,
			// Collection and even Long Gets beside an Object or Collection Set
			// all compile (issue #152, measured).
			if (setter.procKind !== 'PropertyLet') {
				continue;
			}
			const valueParam = setter.params[setter.params.length - 1];
			const getType = normalizeType(getter.returnType) ?? (getter.typeSuffix ? undefined : (symbols ? normalizeType(defTypeOf(symbols, getter.name)) : undefined) ?? 'variant');
			const valueType = normalizeType(valueParam.asType) ?? (valueParam.typeSuffix ? undefined : (symbols ? normalizeType(defTypeOf(symbols, valueParam.name)) : undefined) ?? 'variant');
			// An object Get beside a Variant Let compiles: `Get M() As Collection`
			// with `Let M(ByVal v As Variant)` (issue #414, measured in Excel
			// 16.0). A Collection Get with an Object Let does not.
			const objectGetVariantLet = valueType === 'variant' && getType !== undefined && getType !== 'variant' && !isKnownScalarType(getType);
			const sameQualifiedType = getType !== undefined && valueType !== undefined && (
				getType === valueType
				|| (getType.includes('.') !== valueType.includes('.')
					&& getType.slice(getType.lastIndexOf('.') + 1) === valueType.slice(valueType.lastIndexOf('.') + 1))
			);
			if (getType !== undefined && valueType !== undefined && !sameQualifiedType && !valueParam.isArray && !objectGetVariantLet) {
				push(
					'propertyAccessorSignatureMismatch',
					t('vba.diag.declarations.takesItsValueAsButProperty', { detail: propertyProcedureLabel(setter.procKind), name: setter.name, arg: valueParam.asType ?? 'Variant', name2: getter.name, arg2: getter.returnType ?? 'Variant' }),
					declaredNameSpan(source, valueParam.span, valueParam.name),
				);
			}
		}
	}
}

function propertyIndexParameterMismatch(
	getParams: readonly ParameterNode[],
	setterIndexParams: readonly ParameterNode[],
	symbols?: ReturnType<typeof buildModuleSymbols>,
): string | undefined {
	if (getParams.length !== setterIndexParams.length) {
		return getParams.length === 1
			? t('vba.phrase.declarationsMembers.expectedIndexParameterSingle', { actual: setterIndexParams.length })
			: t('vba.phrase.declarationsMembers.expectedIndexParameterPlural', { expected: getParams.length, actual: setterIndexParams.length });
	}
	for (let i = 0; i < getParams.length; i++) {
		const expected = getParams[i];
		const actual = setterIndexParams[i];
		if (!expected || !actual) {
			continue;
		}
		if (expected.isArray !== actual.isArray) {
			return t('vba.phrase.declarationsMembers.indexParamArrayShapeMismatch', { index: i + 1 });
		}
		if (effectivePassingMode(expected) !== effectivePassingMode(actual)) {
			return t('vba.phrase.declarationsMembers.indexParamPassingModeMismatch', { index: i + 1 });
		}
		const typeReason = propertyParameterTypeMismatch(expected, actual, i + 1, symbols);
		if (typeReason) {
			return typeReason;
		}
		const nameReason = propertyParameterNameMismatch(expected, actual, i + 1);
		if (nameReason) {
			return nameReason;
		}
	}
	return undefined;
}

/**
 * An index parameter keeps its name across the property's procedures: `Get
 * P(ByVal i As Long)` with `Let P(ByVal k As Long, ...)` is "Definitions of
 * property procedures for the same property are inconsistent" (issue #266,
 * measured in Excel 16.0). Case does not count, and the value parameter may
 * have any name.
 */
function propertyParameterNameMismatch(expected: ParameterNode, actual: ParameterNode, index: number): string | undefined {
	const bare = (name: string): string => name.replace(/^\[|\]$/g, '').toLowerCase();
	return bare(expected.name) === bare(actual.name)
		? undefined
		: t('vba.phrase.declarationsMembers.indexParamNameMismatch', { index, expected: expected.name, actual: actual.name });
}

function propertyParameterTypeMismatch(
	expected: ParameterNode,
	actual: ParameterNode,
	index: number,
	symbols?: ReturnType<typeof buildModuleSymbols>,
): string | undefined {
	const expectedType = normalizeType(expected.asType) ?? (expected.typeSuffix ? undefined : (symbols ? normalizeType(defTypeOf(symbols, expected.name)) : undefined) ?? 'variant');
	const actualType = normalizeType(actual.asType) ?? (actual.typeSuffix ? undefined : (symbols ? normalizeType(defTypeOf(symbols, actual.name)) : undefined) ?? 'variant');
	if (!expectedType || !actualType || expectedType === actualType) {
		return undefined;
	}
	if (expectedType.includes('.') !== actualType.includes('.')
		&& expectedType.slice(expectedType.lastIndexOf('.') + 1) === actualType.slice(actualType.lastIndexOf('.') + 1)) {
		return undefined;
	}
	const scalarOrVariant =
		(expectedType === 'variant' || isKnownScalarType(expectedType)) &&
		(actualType === 'variant' || isKnownScalarType(actualType));
	if (!scalarOrVariant) {
		return undefined;
	}
	return t('vba.phrase.declarationsMembers.indexParamTypeMismatch', {
		index,
		expected: expected.asType ?? 'Variant',
		actual: actual.asType ?? 'Variant',
	});
}

function effectivePassingMode(param: ParameterNode): 'byval' | 'byref' {
	return param.byVal ? 'byval' : 'byref';
}

function propertyProcedureLabel(kind: ProcedureNode['procKind']): string {
	switch (kind) {
		case 'PropertyGet':
			return 'Property Get';
		case 'PropertyLet':
			return 'Property Let';
		case 'PropertySet':
			return 'Property Set';
		default:
			return 'Property';
	}
}

function procedureNameHit(source: string, proc: ProcedureNode): NameTokenHit | undefined {
	const header = firstLineSpan(source, proc.span);
	const toks = statementTokens(source, header);
	let i = 0;
	while (i < toks.length && PROC_MODIFIERS.has(tokenText(toks[i]))) {
		i++;
	}
	const head = tokenText(toks[i]);
	if (head === 'property') {
		i += 2;
	} else if (head === 'sub' || head === 'function') {
		i++;
	}
	const tok = toks[i];
	const name = tok ? tokenName(tok) : undefined;
	return tok && name ? nameTokenHit(header, tok, name) : undefined;
}

function typeOrEnumNameHit(
	source: string,
	span: Span,
	keyword: 'type' | 'enum',
): NameTokenHit | undefined {
	const header = firstLineSpan(source, span);
	const toks = statementTokens(source, header);
	let i = 0;
	if (tokenText(toks[i]) === 'public' || tokenText(toks[i]) === 'private') {
		i++;
	}
	if (tokenText(toks[i]) === keyword) {
		i++;
	}
	const tok = toks[i];
	const name = tok ? tokenName(tok) : undefined;
	return tok && name ? nameTokenHit(header, tok, name) : undefined;
}

function declareNameHit(source: string, span: Span): NameTokenHit | undefined {
	const toks = statementTokens(source, span);
	const kindIndex = toks.findIndex(
		(tok) => tokenText(tok) === 'sub' || tokenText(tok) === 'function',
	);
	const tok = kindIndex >= 0 ? toks[kindIndex + 1] : undefined;
	const name = tok ? tokenName(tok) : undefined;
	return tok && name ? nameTokenHit(span, tok, name) : undefined;
}

/** VBA allows at most 60 parameters on a procedure. */
const MAX_PROCEDURE_PARAMETERS = 60;
/** In a class module the most is 59 (issue #210). */
const MAX_CLASS_PROCEDURE_PARAMETERS = 59;

/**
 * Rule: a procedure, Event or Declare may declare at most 60 parameters, and
 * at most 59 in a class module. VBE rejects one more with "Too many
 * arguments" (oracle-verified `corpus_arg_limit_001b_compile`; issue #210,
 * measured in Excel 16.0: a class Sub, Friend Sub, Function, Property Get,
 * Property Let with its value, Event and Private Declare each compile with
 * 59 and are refused with 60, and a ParamArray counts as one). Document
 * modules and UserForms could not be measured the same way, so they keep 60.
 */
export function checkTooManyParameters(
	mod: ModuleNode,
	moduleKind: ModuleSymbolKind | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const limit = moduleKind === 'class' ? MAX_CLASS_PROCEDURE_PARAMETERS : MAX_PROCEDURE_PARAMETERS;
	for (const member of activeModuleMembers(mod, activity)) {
		if (
			(member.kind !== 'Procedure' && member.kind !== 'Event' && member.kind !== 'Declare')
			|| member.params.length <= limit
		) {
			continue;
		}
		const subject = moduleKind === 'class'
			? member.kind === 'Procedure'
				? t('vba.phrase.declarationsMembers.classProcedureSubject')
				: member.kind === 'Event'
					? t('vba.phrase.declarationsMembers.classEventSubject')
					: t('vba.phrase.declarationsMembers.classDeclareSubject')
			: member.kind === 'Procedure'
				? t('vba.phrase.declarationsMembers.procedureSubject')
				: member.kind === 'Event'
					? t('vba.phrase.declarationsMembers.eventSubject')
					: t('vba.phrase.declarationsMembers.declareSubject');
		push(
			'tooManyParameters',
			t('vba.diag.declarations.mayHaveAtMostParametersDeclares', { subject, limit, name: member.name, count: member.params.length }),
			member.nameSpan ?? member.span,
		);
	}
}

/** VBA identifiers may be at most 255 characters. */
const MAX_IDENTIFIER_LENGTH = 255;

/**
 * Rule: a declared identifier may be at most 255 characters. VBE rejects a longer
 * name with "Identifier too long" (oracle-verified `corpus_name_limit_001b_compile`).
 * Pure length check over declared names; binder-independent, no false positives.
 */
export function checkIdentifierTooLong(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const report = (name: string, span: Span): void => {
		if (name.length <= MAX_IDENTIFIER_LENGTH) {
			return;
		}
		push(
			'identifierTooLong',
			t('vba.diag.declarations.identifierIsCharactersVbaAllowsAt', { text: name.slice(0, 24), nameCount: name.length, MAX_IDENTIFIER_LENGTH }),
			span,
		);
	};
	const inspectGroup = (group: VariableGroupNode): void => {
		for (const decl of group.declarations) {
			report(decl.name, decl.nameSpan ?? decl.span);
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspectGroup(member);
		} else if (member.kind === 'Type') {
			report(member.name, member.nameSpan ?? member.span);
			for (const field of member.fields) {
				report(field.name, field.nameSpan ?? field.span);
			}
		} else if (member.kind === 'Enum') {
			report(member.name, member.nameSpan ?? member.span);
			for (const enumMember of member.members) {
				report(enumMember.name, enumMember.nameSpan ?? enumMember.span);
			}
		} else if (member.kind === 'Procedure') {
			report(member.name, member.nameSpan ?? member.span);
			for (const param of member.params) {
				report(param.name, param.nameSpan ?? param.span);
			}
			forEachVariableGroup(member.body, inspectGroup, activity);
		}
	}
}

/**
 * Rule family on user-defined-Type parameters, both oracle-verified:
 *  - `optional-udt-parameter`: an `Optional` parameter cannot be a UDT ("Invalid
 *    optional parameter"; `corpus_sig_007_compile`).
 *  - `byval-udt-parameter`: a non-optional `ByVal` parameter cannot be a UDT - a
 *    UDT must be passed `ByRef` ("User-defined type may not be passed ByVal";
 *    `corpus_api_vis_003_compile`). The oracle confirmed this is about `ByVal`,
 *    not type visibility: `ByRef` UDT parameters are accepted.
 * Both fire only when the parameter's declared type matches a Type declared in
 * this module (unambiguously a UDT), so they are no-false-positive; cross-module
 * type names are not resolved here and stay quiet. An `Optional ByVal` UDT param
 * reports only the Optional diagnostic (matching VBE). A Declare's parameters
 * are held to both (issue #253, measured in Excel 16.0: "User-defined type
 * may not be passed ByVal" and "Invalid optional parameter type").
 */
export function checkUdtParameterConstraints(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const udtNames = new Set<string>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Type') {
			udtNames.add(member.name.trim().toLowerCase());
		}
	}
	if (udtNames.size === 0) {
		return;
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure' && member.kind !== 'Declare') {
			continue;
		}
		for (const param of member.params) {
			if (!param.asType || !udtNames.has(param.asType.trim().toLowerCase())) {
				continue;
			}
			if (param.optional) {
				push(
					'optionalUdtParameter',
					t('vba.diag.declarations.optionalParameterCannotBeAUser', { name: param.name, asType: param.asType }),
					param.nameSpan ?? param.span,
				);
			} else if (param.byVal) {
				push(
					'byvalUdtParameter',
					t('vba.diag.declarations.userDefinedTypeParameterCannotBe', { name: param.name, asType: param.asType }),
					param.nameSpan ?? param.span,
				);
			}
		}
	}
}
