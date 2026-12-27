// Scalar, numeric-overflow, and object assignment compatibility and host default queries.

import { t } from '../i18n';
import type { HostMember } from '../host/excelObjectModel';
import { HOST_DEFAULT_MEMBERS } from '../host/hostDefaultMembers';
import { bankersRound } from '../constants/integerConstantExpression';
import { getHostMembers, getHostType, resolveHostAlias } from '../host/hostModel';
import { resolveScalarPrimitiveType } from '../runtime/vbaScalarAliases';
import { hostTypeResolvesWhenCompiling } from '../host/typeExtensibility';
import type { VbaProjectClassMembers } from '../symbols/symbolModel';
import type { MemberCompletionContext } from '../completion/memberAccess';
import { eventHandlerDocumentTypeForContext } from '../completion/eventHandlers';
import {
	isInvalidBooleanString,
	isInvalidDateString,
	numericStringVerdict,
} from './stringConversion';
import type { InferredArgumentType } from './callExtraction';
import {
	isKnownEnumType,
	isKnownScalarType,
	isNumericType,
	normalizeType,
	simpleTypeNameForAssignment,
} from './typeInferencePrimitives';
import { parseRuntimeDisplaySignature } from './typeInferenceSignatures';

export function incompatibilityReason(
	expectedRaw: string,
	actual: InferredArgumentType,
	memberCtx?: MemberCompletionContext,
): string | undefined {
	const rawExpected = normalizeType(expectedRaw);
	const rawActual = normalizeType(actual.type);
	if (!rawExpected || !rawActual || rawExpected === 'variant' || rawActual === 'variant') {
		return undefined;
	}
	const expected = isKnownEnumType(expectedRaw, memberCtx) ? 'long' : resolveScalarPrimitiveType(rawExpected);
	const actualType = isKnownEnumType(actual.type, memberCtx) ? 'long' : resolveScalarPrimitiveType(rawActual);
	if (actualType === 'error' && isKnownScalarType(expected)) {
		return t('vba.direct.typeInferenceCompatibility.errorVariantToScalar');
	}
	if (actualType === 'null' && isKnownScalarType(expected)) {
		return t('vba.direct.typeInferenceCompatibility.nullToScalar');
	}
	if (expected === 'object') {
		return actualType === 'nothing' || actualType === 'object' || !isKnownScalarType(actualType)
			? undefined
			: t('vba.direct.typeInferenceCompatibility.objectParamRequiresObject');
	}
	if (isNumericType(expected)) {
		const overflow = numericLiteralOverflowReason(expected, actual);
		if (overflow) {
			return overflow;
		}
		if (isNumericType(actualType) || actualType === 'boolean') {
			return undefined;
		}
		if (actualType === 'string' && actual.stringValue !== undefined) {
			// The string's number where every locale reads it alike: "&H10000"
			// is 65536 and overflows an Integer (issue #188).
			const verdict = numericStringVerdict(actual.stringValue);
			if (verdict.kind === 'invalid') {
				return actual.heldBy !== undefined
					? t('vba.direct.typeInferenceCompatibility.heldStringNotNumeric', { heldBy: actual.heldBy, value: JSON.stringify(actual.stringValue) })
					: t('vba.direct.typeInferenceCompatibility.stringLiteralNotNumeric');
			}
			const bounds = verdict.value === undefined ? undefined : numericLiteralBounds(expected);
			if (bounds && (verdict.value! < bounds.min || verdict.value! > bounds.max)) {
				return t('vba.direct.typeInferenceCompatibility.stringNumericOverflow', {
					value: JSON.stringify(actual.stringValue),
					numericValue: verdict.value!,
					typeLabel: bounds.label,
					min: bounds.min,
					max: bounds.max,
				});
			}
		}
		return undefined;
	}
	if (expected === 'boolean') {
		if (actualType === 'boolean' || isNumericType(actualType)) {
			return undefined;
		}
		// A String whose value is not known may be "True" or "5", which
		// convert (measured in Excel 16.0).
		if (actualType === 'string' && actual.stringValue !== undefined && isInvalidBooleanString(actual.stringValue)) {
			return t('vba.direct.typeInferenceCompatibility.stringLiteralNotBoolean');
		}
		return undefined;
	}
	if (expected === 'date' && actualType === 'string' && actual.stringValue !== undefined) {
		return isInvalidDateString(actual.stringValue)
			? t('vba.direct.typeInferenceCompatibility.stringLiteralNotDate')
			: undefined;
	}
	if (expected === 'string') {
		return undefined; // VBA can stringify scalar values; do not warn.
	}
	return undefined;
}

function numericLiteralOverflowReason(
	expected: string,
	actual: InferredArgumentType,
): string | undefined {
	if (actual.numericValue === undefined) {
		return floatLiteralOverflowReason(expected, actual);
	}
	const bounds = numericLiteralBounds(expected);
	if (!bounds) {
		return undefined;
	}
	if (actual.numericValue >= bounds.min && actual.numericValue <= bounds.max) {
		return undefined;
	}
	// A resolved named constant must not be described as a "numeric literal"; name
	// the constant and show its value instead.
	if (actual.numericConstantName !== undefined) {
		return t('vba.direct.typeInferenceCompatibility.constantNumericOverflow', {
			name: actual.numericConstantName,
			value: actual.numericValue,
			typeLabel: bounds.label,
			min: bounds.min,
			max: bounds.max,
		});
	}
	const literal = actual.numericText ?? String(actual.numericValue);
	return t('vba.direct.typeInferenceCompatibility.numericOverflow', {
		subject: heldOrLiteral(actual, literal),
		typeLabel: bounds.label,
		min: bounds.min,
		max: bounds.max,
	});
}

/**
 * A float literal passed to a Byte, Integer or Long: VBA rounds it half to
 * even and raises 6 when the result is out of range. `EchoL(3000000000#)`
 * overflows, `EchoI(32767.4)` runs (issue #203, measured in Excel 16.0).
 * Currency keeps four decimal places and is left out, as for whole numbers.
 */
function floatLiteralOverflowReason(expected: string, actual: InferredArgumentType): string | undefined {
	if (actual.floatValue !== undefined && (expected === 'longlong' || expected === 'longptr')) {
		// Past LongLong's range a LongPtr overflows too, whatever its width
		// (issue #232): `Take(1E+19)` with ByVal v As LongLong raises 6.
		const rounded = bankersRound(actual.floatValue);
		if (rounded < 2 ** 63 && rounded >= -(2 ** 63)) {
			return undefined;
		}
		const subject = heldOrLiteral(actual, String(actual.numericText ?? actual.floatValue));
		return expected === 'longptr'
			? t('vba.direct.typeInferenceCompatibility.longPtrOverflow', { subject })
			: t('vba.direct.typeInferenceCompatibility.longLongOverflow', { subject });
	}
	if (actual.floatValue === undefined || (expected !== 'byte' && expected !== 'integer' && expected !== 'long')) {
		return undefined;
	}
	const bounds = numericLiteralBounds(expected)!;
	const rounded = bankersRound(actual.floatValue);
	if (rounded >= bounds.min && rounded <= bounds.max) {
		return undefined;
	}
	const subject = heldOrLiteral(actual, String(actual.numericText ?? actual.floatValue));
	return rounded === actual.floatValue
		? t('vba.direct.typeInferenceCompatibility.numericOverflow', { subject, typeLabel: bounds.label, min: bounds.min, max: bounds.max })
		: t('vba.direct.typeInferenceCompatibility.floatRoundedOverflow', { subject, rounded, typeLabel: bounds.label, min: bounds.min, max: bounds.max });
}

/** "The numeric literal 5", or "The value 5 that 'a' holds here" for a local's known value. */
function heldOrLiteral(actual: InferredArgumentType, text: string): string {
	return actual.heldBy !== undefined
		? t('vba.direct.typeInferenceCompatibility.heldValueSubject', { value: text, heldBy: actual.heldBy })
		: t('vba.direct.typeInferenceCompatibility.numericLiteralSubject', { value: text });
}

export function numericLiteralBounds(
	expected: string,
): { min: number; max: number; label: string } | undefined {
	switch (expected) {
		case 'byte':
			return { min: 0, max: 255, label: 'Byte' };
		case 'integer':
			return { min: -32768, max: 32767, label: 'Integer' };
		case 'long':
			// VBE oracle: a decimal integer literal outside ±2^31 compiles (typed
			// as Double) then narrows to Long, raising Run-time error '6': Overflow.
			// Only bare decimal literals within JS safe-integer range reach here
			// (hex/octal/suffixed/float literals leave numericValue undefined), so
			// every value tested is exactly representable - no boundary false
			// positives. LongLong/LongPtr are intentionally omitted: any safe-integer
			// literal already fits ±2^63, and LongPtr width is platform-dependent.
			return { min: -2147483648, max: 2147483647, label: 'Long' };
		case 'currency':
			// VBE oracle (currency_*_literal_runtime): a bare whole-number decimal
			// literal outside Currency's range compiles (typed as Double) then
			// narrows to Currency, raising Run-time error '6': Overflow. The
			// fractional limits -922337203685477.5808 / +922337203685477.5807 both
			// round inward to the same whole-number magnitude, so the integer
			// boundary is symmetric; 922337203685477 is accepted and 922337203685478
			// overflows on both signs. Every reachable literal is a safe integer and
			// thus an exact IEEE-754 double, so the range check cannot disagree with
			// VBE - no boundary false positives. (Fractional/@-suffixed Currency
			// literals are floatLiteral tokens with no numericValue, so they never
			// reach this entry; their overflow is intentionally out of scope.)
			return { min: -922337203685477, max: 922337203685477, label: 'Currency' };
		default:
			return undefined;
	}
}

export function isKnownObjectAssignmentType(
	type: string | undefined,
	memberCtx: MemberCompletionContext,
	resolveType?: ReturnType<typeof createObjectAssignmentTypeResolver>,
): boolean {
	return (resolveType ? resolveType(type) : resolveKnownObjectAssignmentType(type, memberCtx)) !== undefined;
}

export type KnownObjectAssignmentType =
	// `generic` short-circuits compatibility in both directions, which is what
	// the untyped `Object` needs and what keeps `Collection` from inventing
	// mismatch errors while still requiring `Set`.
	| { kind: 'generic'; display: string; key: 'object' | 'collection' }
	| { kind: 'host'; display: string; key: string }
	| { kind: 'project'; display: string; key: string; implements: readonly string[] };

/**
 * Resolve object types against metadata stable for one analysis pass. Project
 * indexing stays lazy behind the normal host/library resolution priority.
 * A fresh resolver observes metadata changes on the next pass.
 */
export function createObjectAssignmentTypeResolver(
	memberCtx: MemberCompletionContext,
): (type: string | undefined) => KnownObjectAssignmentType | undefined {
	let queries: Map<string | undefined, KnownObjectAssignmentType | undefined> | undefined;
	let projectTypes: Map<string, VbaProjectClassMembers | undefined> | undefined;
	const projectType = (lower: string): VbaProjectClassMembers | undefined => {
		if (!projectTypes) {
			projectTypes = new Map();
			for (const candidate of memberCtx.projectClassMembers ?? []) {
				if (candidate.kind === 'userType' || candidate.kind === 'enum' || candidate.kind === 'standardModule') {
					continue;
				}
				const name = candidate.name.toLowerCase();
				// Every eligible duplicate makes the name ambiguous, even the same object twice.
				projectTypes.set(name, projectTypes.has(name) ? undefined : candidate);
			}
		}
		return projectTypes.get(lower);
	};
	let valueTypes: ReadonlySet<string> | undefined;
	return (type) => {
		queries ??= new Map();
		// Raw keys preserve the display spelling used for generic and host types.
		if (!queries.has(type)) {
			queries.set(type, resolveKnownObjectAssignmentType(type, memberCtx, projectType, () => valueTypes ??= projectValueTypeNames(memberCtx)));
		}
		return queries.get(type);
	};
}

/**
 * The lowercase names of the project's visible Types and Enums that no
 * project object module shares: a name the project gives a value type hides
 * a library class of that name. One pass over the project's surfaces.
 */
function projectValueTypeNames(memberCtx: MemberCompletionContext): ReadonlySet<string> {
	const cached = PROJECT_VALUE_TYPE_NAMES.get(memberCtx);
	if (cached) {
		return cached;
	}
	const values = new Set<string>();
	const objects = new Set<string>();
	for (const candidate of memberCtx.projectClassMembers ?? []) {
		const kind = candidate.kind;
		if (kind === 'standardModule') {
			continue;
		}
		(kind === 'userType' || kind === 'enum' ? values : objects).add(candidate.name.toLowerCase());
	}
	for (const name of objects) {
		values.delete(name);
	}
	PROJECT_VALUE_TYPE_NAMES.set(memberCtx, values);
	return values;
}

/** One analysis pass's context holds one project, so its names are read once. */
const PROJECT_VALUE_TYPE_NAMES = new WeakMap<MemberCompletionContext, ReadonlySet<string>>();

/**
 * Each document module's host class, lowercased and qualified
 * (`excel.workbook` for ThisWorkbook): its designer's class where the
 * workbook gave one, otherwise the class its document type or, failing
 * that, its code name implies.
 */
function projectDocumentHostTypes(memberCtx: MemberCompletionContext): ReadonlyMap<string, string> {
	const cached = PROJECT_DOCUMENT_HOST_TYPES.get(memberCtx);
	if (cached) {
		return cached;
	}
	const types = new Map<string, string>();
	for (const candidate of memberCtx.projectClassMembers ?? []) {
		if (candidate.kind !== 'document') {
			continue;
		}
		const documentType = eventHandlerDocumentTypeForContext({
			moduleName: candidate.name,
			moduleKind: 'document',
			documentType: candidate.documentType,
		});
		const hostType = candidate.designerClass
			?? (documentType === 'workbook' ? 'Excel.Workbook' : documentType === 'chart' ? 'Excel.Chart'
				: documentType === 'document' ? 'Word.Document' : 'Excel.Worksheet');
		types.set(candidate.name.toLowerCase(), hostType.toLowerCase());
	}
	PROJECT_DOCUMENT_HOST_TYPES.set(memberCtx, types);
	return types;
}

const PROJECT_DOCUMENT_HOST_TYPES = new WeakMap<MemberCompletionContext, ReadonlyMap<string, string>>();

/**
 * Lowercased document module name -> the lowercased host class it is, where
 * that class is the current host's own (issue #1494): its designer class,
 * then its document type, then its name. An Access form or report module is
 * named after its object, `Form_Orders`, `Report_Sales`. A module whose
 * class is another host's, or unknown, is left out, so nothing judges it.
 */
function documentModuleHostClasses(memberCtx: MemberCompletionContext): ReadonlyMap<string, string> {
	const cached = DOCUMENT_MODULE_HOST_CLASSES.get(memberCtx);
	if (cached) {
		return cached;
	}
	const host = (memberCtx.model?.hostName ?? 'Excel').toLowerCase();
	const classes = new Map<string, string>();
	for (const candidate of memberCtx.projectClassMembers ?? []) {
		// The engine lists an Access form or report as a designer module
		// (accessform), which carries its Access class; the oracle's files
		// list it as a document.
		const accessDesign = candidate.kind === 'userform' && candidate.designerClass?.toLowerCase().startsWith('access.');
		if (candidate.kind !== 'document' && !accessDesign) {
			continue;
		}
		const lower = candidate.name.toLowerCase();
		let hostClass = candidate.designerClass;
		if (!hostClass && host === 'access') {
			hostClass = lower.startsWith('form_') ? 'Access.Form' : lower.startsWith('report_') ? 'Access.Report' : undefined;
		} else if (!hostClass) {
			switch (eventHandlerDocumentTypeForContext({ moduleName: candidate.name, moduleKind: 'document', documentType: candidate.documentType })) {
				case 'workbook': hostClass = 'Excel.Workbook'; break;
				case 'worksheet': hostClass = 'Excel.Worksheet'; break;
				case 'chart': hostClass = 'Excel.Chart'; break;
				case 'document': hostClass = 'Word.Document'; break;
			}
		}
		if (hostClass && hostClass.toLowerCase().startsWith(`${host}.`)) {
			classes.set(lower, hostClass.toLowerCase());
		}
	}
	DOCUMENT_MODULE_HOST_CLASSES.set(memberCtx, classes);
	return classes;
}

const DOCUMENT_MODULE_HOST_CLASSES = new WeakMap<MemberCompletionContext, ReadonlyMap<string, string>>();

/** The document module a bare name is, as a value, or undefined. */
export function documentModuleNamed(name: string, memberCtx: MemberCompletionContext | undefined): string | undefined {
	return memberCtx && documentModuleHostClasses(memberCtx).has(name.toLowerCase())
		? memberCtx.projectClassMembers?.find((candidate) => (candidate.kind === 'document' || candidate.kind === 'userform') && candidate.name.toLowerCase() === name.toLowerCase())?.name
		: undefined;
}

export function resolveKnownObjectAssignmentType(
	type: string | undefined,
	memberCtx: MemberCompletionContext,
	projectTypeLookup?: (lower: string) => VbaProjectClassMembers | undefined,
	valueTypeLookup?: () => ReadonlySet<string>,
): KnownObjectAssignmentType | undefined {
	if (!type) {
		return undefined;
	}
	const normalized = normalizeType(type);
	if (!normalized || normalized === 'variant') {
		return undefined;
	}
	if (normalized === 'object') {
		return { kind: 'generic', display: type, key: 'object' };
	}
	if (isKnownScalarType(normalized)) {
		return undefined;
	}
	// VBA's own creatable class. It belongs to no host model and to no project,
	// so neither lookup below reaches it, and `Dim c As Collection : c = ...`
	// was reported clean while refusing to compile.
	if (normalized === 'collection') {
		return { kind: 'generic', display: type, key: 'collection' };
	}
	// A Type or Enum the project declares, where the code can see it, takes
	// the name before any library: `Type Range` makes `Dim v As Range` a
	// value, and `Public Enum Worksheet` in another module does the same
	// (measured in Excel 16.0). Only a qualified name reaches the library.
	if (!type.includes('.') && (valueTypeLookup ? valueTypeLookup() : projectValueTypeNames(memberCtx)).has(normalized)) {
		return undefined;
	}
	const host = resolveHostAlias(type, memberCtx.model);
	if (host) {
		return { kind: 'host', display: type, key: host.toLowerCase() };
	}
	const library = libraryObjectType(type);
	if (library) {
		return { kind: 'host', display: type, key: library.toLowerCase() };
	}
	const simple = simpleTypeNameForAssignment(type);
	if (!simple) {
		return undefined;
	}
	const lower = simple.toLowerCase();
	const matches = projectTypeLookup ? undefined : (memberCtx.projectClassMembers ?? []).filter(
		(projectType) =>
			// userType and enum are VALUE types - `Dim c As Corner` is a Long,
			// not an object - so neither can make an assignment require Set.
			projectType.kind !== 'userType' &&
			projectType.kind !== 'enum' &&
			projectType.kind !== 'standardModule' &&
			projectType.name.toLowerCase() === lower,
	);
	const match = projectTypeLookup ? projectTypeLookup(lower) : matches?.length === 1 ? matches[0] : undefined;
	if (!match) {
		return undefined;
	}
	return {
		kind: 'project',
		display: match.name,
		key: lower,
		implements: match.implements ?? [],
	};
}

interface ObjectDefaultTypeQueries {
	resolveType: ReturnType<typeof createObjectAssignmentTypeResolver>;
	projectTypeNamed: (key: string) => VbaProjectClassMembers | undefined;
}

/** Lazy default-member facts for one public query, preserving first-surface lookup. */
export function createObjectDefaultQueries(memberCtx: MemberCompletionContext) {
	const resolveType = createObjectAssignmentTypeResolver(memberCtx);
	const projectLookup = (kind?: 'class') => {
		const projectTypes = new Map<string, VbaProjectClassMembers>();
		let projectIndex = 0;
		return (key: string): VbaProjectClassMembers | undefined => {
			if (projectTypes.has(key)) { return projectTypes.get(key); }
			const types = memberCtx.projectClassMembers ?? [];
			while (projectIndex < types.length) {
				const type = types[projectIndex++];
				if (kind && type.kind !== kind) { continue; }
				const lower = type.name.toLowerCase();
				if (!projectTypes.has(lower)) { projectTypes.set(lower, type); }
				if (lower === key) { return projectTypes.get(key); }
			}
			return undefined;
		};
	};
	const projectTypeNamed = projectLookup(), projectClassNamed = projectLookup('class');
	const types = { resolveType, projectTypeNamed };
	const verdicts = new Map<string | undefined, ReturnType<typeof objectLetAssignmentVerdict>>();
	const verdictFor = (type: string | undefined): ReturnType<typeof objectLetAssignmentVerdict> => {
		let verdict = verdicts.get(type);
		if (verdict === undefined) { verdict = objectLetAssignmentVerdict(type, memberCtx, types); verdicts.set(type, verdict); }
		return verdict;
	};
	const indexes = new Map<string | undefined, boolean>();
	const needsIndex = (type: string | undefined): boolean => {
		let answer = indexes.get(type);
		if (answer === undefined) { answer = objectValueNeedsIndex(type, memberCtx, verdictFor); indexes.set(type, answer); }
		return answer;
	};
	return { resolveType, projectTypeNamed, projectClassNamed, verdictFor, needsIndex };
}

/** A getter can supply an object whose default property receives a Let. */
export function getterMayReturnObject(type: string | undefined, memberCtx: MemberCompletionContext): boolean {
	if (/\(\s*\)\s*$/.test(type ?? '')) { return false; }
	const normalized = normalizeType(type);
	return !normalized || normalized === 'variant' || normalized === 'object'
		|| isKnownObjectAssignmentType(type, memberCtx);
}

/**
 * What a bare `name = value` does to a variable of a known object type
 * (issue #107, each case measured in Excel 16.0). The VBE compiles it as a
 * Let through the type's default member, so it is never "Set required" at
 * compile time:
 *
 *  - `lets`: the type has a parameterless default member (Range's `_Default`
 *    is Value; a project class marks one with VB_UserMemId = 0), or is the
 *    generic Object, whose default member is looked up when it runs. `r = 5`
 *    writes A1. Nothing to report.
 *  - `argument`: the default member takes an argument, so the VBE refuses the
 *    statement: `c = 5` on a Collection is "Argument not optional".
 *  - `noDefault`: the type is fully known and has no default member, so the
 *    statement compiles and raises error 438 when it runs (`ws = 9`).
 *  - `unknown`: the model cannot say. Nothing is reported.
 */
export function objectLetAssignmentVerdict(
	expectedRaw: string | undefined,
	memberCtx: MemberCompletionContext,
	queries?: ObjectDefaultTypeQueries,
): 'lets' | 'argument' | 'noDefault' | 'unknown' {
	const expected = queries ? queries.resolveType(expectedRaw) : resolveKnownObjectAssignmentType(expectedRaw, memberCtx);
	if (!expected) {
		return 'unknown';
	}
	if (expected.kind === 'generic') {
		return expected.key === 'collection' ? 'argument' : 'lets';
	}
	if (expected.kind === 'project') {
		const projectType = queries ? queries.projectTypeNamed(expected.key) : (memberCtx.projectClassMembers ?? []).find(
			(candidate) => candidate.name.toLowerCase() === expected.key,
		);
		if (!projectType || projectType.exhaustive !== true) {
			return 'unknown';
		}
		const defaultMember = projectType.members.find((member) => member.defaultMember);
		if (!defaultMember) {
			return 'noDefault';
		}
		const setter = defaultMember.procedureParams?.propertyLet;
		const params = setter?.slice(0,-1) ?? defaultMember.procedureParams?.propertyGet ?? defaultMember.procedureParams?.function
			?? (defaultMember.signature ? parseRuntimeDisplaySignature(defaultMember.name,defaultMember.signature).params : []);
		return params.some(param => !param.optional && !param.paramArray) ? 'argument' : 'lets';
	}
	const resolved = resolveHostAlias(expectedRaw ?? '', memberCtx.model) ?? libraryObjectType(expectedRaw) ?? expectedRaw ?? '';
	const libraryDefault = libraryDefaultVerdict(resolved);
	if (libraryDefault) {
		return libraryDefault;
	}
	const defaultMember = hostDefaultMember(resolved, memberCtx);
	if (defaultMember) {
		if (defaultMember.kind === 'method' || /\([^)]/.test(defaultMember.signature ?? '')) {
			return 'argument';
		}
		// The model keeps no parameters for a default property. One typed as
		// an element of the collection is its Item and takes the index:
		// Hyperlinks, Areas, Borders, Windows, Workbooks. One typed as a value
		// (Range, Style, Application) gives it. One typed Object is not
		// judged: Worksheets read as a value raises 13, Sheets 450 (issue #221,
		// measured in Excel 16.0).
		const declared = normalizeType(defaultMember.declaredType);
		if (declared === 'object') {
			return 'unknown';
		}
		return defaultMember.returns ? 'argument' : 'lets';
	}
	return hostTypeHasNoDefault(resolved, memberCtx) ? 'noDefault' : 'unknown';
}

/**
 * The verdict from a Word, PowerPoint or Access type's default member as its
 * type library gives it (DISPID 0, issue #438): a Range's Text takes a Let
 * and gives a value; a collection's Item needs an index; a Paragraph's Range
 * gives what a Range gives. Undefined where the table has no entry.
 */
function libraryDefaultVerdict(qualified: string, depth = 0): 'lets' | 'argument' | undefined {
	const found = HOST_DEFAULT_MEMBERS[qualified];
	if (!found) {
		return undefined;
	}
	if (found.kind === 'method' || found.required > 0) {
		return 'argument';
	}
	return depth < 4 && HOST_DEFAULT_MEMBERS[found.returns] ? libraryDefaultVerdict(found.returns, depth + 1) : 'lets';
}

let libraryTypesByLower: Map<string, string> | undefined;

/**
 * A DAO type named with its library, `DAO.Recordset`, as the default-member
 * table keys it. DAO has no host model, so this is how a variable of a DAO
 * type is known to hold an object whose default member the table gives
 * (issue #464, measured in Access 16.0).
 */
function libraryObjectType(type: string | undefined): string | undefined {
	if (!type || !/^dao\./i.test(type.trim())) {
		return undefined;
	}
	libraryTypesByLower ??= new Map(Object.keys(HOST_DEFAULT_MEMBERS).filter((key) => /^DAO\./.test(key)).map((key) => [key.toLowerCase(), key]));
	return libraryTypesByLower.get(type.trim().toLowerCase());
}

/**
 * The run-time error DAO raises where an object of this type is read whole
 * as a value, `v = rs`: its default member, or the one that holds, needs an
 * index DAO checks for itself. Measured in Access 16.0 with the database
 * held (issue #464); a type not measured is undefined.
 */
const DAO_WHOLE_VALUE_ERROR_KIND: Readonly<Record<string, '3001' | '450'>> = {
	'DAO.Database': '3001',
	'DAO.Fields': '3001',
	'DAO.Properties': '3001',
	'DAO.QueryDefs': '3001',
	'DAO.Recordset': '3001',
	'DAO.Recordset2': '3001',
	'DAO.TableDef': '450',
	'DAO.TableDefs': '3001',
	'DAO.Workspace': '3001',
};

export function daoWholeValueError(type: string | undefined): string | undefined {
	const library = libraryObjectType(type);
	const kind = library ? DAO_WHOLE_VALUE_ERROR_KIND[library] : undefined;
	if (kind === '3001') {
		return t('vba.vbeError.invalidArgument3001');
	}
	if (kind === '450') {
		return t('vba.vbeError.runtimeError450Code');
	}
	return undefined;
}

/**
 * A Word, PowerPoint or Access type whose default member is a property that
 * holds an object, as a Paragraph's Range does: its name and type. Read whole
 * into a Variant it gives that object's value, but the VBE refuses a Let to it
 * ("Invalid use of property"), an operator on it and a Let of it into a typed
 * value ("Type mismatch") while compiling (issue #462, measured in Word 16.0).
 */
export function objectHoldingDefault(type: string | undefined, memberCtx: MemberCompletionContext): { name: string; returns: string } | undefined {
	const resolved = resolveHostAlias(type ?? '', memberCtx.model) ?? libraryObjectType(type) ?? type ?? '';
	const found = HOST_DEFAULT_MEMBERS[resolved];
	return found && found.kind === 'property' && found.required === 0 && HOST_DEFAULT_MEMBERS[found.returns]
		? { name: found.name, returns: found.returns }
		: undefined;
}

/**
 * A Word, PowerPoint or Access type whose default member is a property no
 * Let reaches, as a Document's Name: `x = 5` does not compile, "Invalid use
 * of property" (issue #438, measured in Word 16.0). One holding an object is
 * {@link objectHoldingDefault}'s.
 */
export function readOnlyHostDefault(type: string | undefined, memberCtx: MemberCompletionContext): string | undefined {
	const resolved = resolveHostAlias(type ?? '', memberCtx.model) ?? libraryObjectType(type) ?? type ?? '';
	const found = HOST_DEFAULT_MEMBERS[resolved];
	return found && found.kind === 'property' && found.required === 0 && !found.writable && !HOST_DEFAULT_MEMBERS[found.returns] ? found.name : undefined;
}

/**
 * The default members a Word, PowerPoint or Access type reaches through,
 * `Range.Text` for a Paragraph, when none of them takes an argument: then
 * `x(1)` does not compile, "Wrong number of arguments or invalid property
 * assignment" (issue #438, measured in Word 16.0).
 */
export function argumentlessHostDefault(type: string | undefined, memberCtx: MemberCompletionContext): string | undefined {
	let key = resolveHostAlias(type ?? '', memberCtx.model) ?? libraryObjectType(type) ?? type ?? '';
	const names: string[] = [];
	for (let depth = 0; depth < 4; depth++) {
		const found = HOST_DEFAULT_MEMBERS[key];
		if (!found || found.kind !== 'property' || found.params > 0) {
			return undefined;
		}
		names.push(found.name);
		if (!HOST_DEFAULT_MEMBERS[found.returns]) {
			// A Variant or an object it gives may still take an index.
			const returns = normalizeType(found.returns);
			return returns !== undefined && returns !== 'variant' && isKnownScalarType(returns) ? names.join('.') : undefined;
		}
		key = found.returns;
	}
	return undefined;
}

/** A host type's default member (DISPID 0, `_Default` in the model), if any. */
function hostDefaultMember(qualified: string, memberCtx: MemberCompletionContext): HostMember | undefined {
	return getHostMembers(qualified, memberCtx.model).find((member) => member.name === '_Default');
}

/**
 * Whether a host type provably has no default member: its member list is
 * complete (hidden members included), and either the type library resolves
 * members while compiling or the type is Excel's. Excel's open types raise
 * 438 read as a value just as its closed ones do: Workbook, Font, Interior,
 * Validation, Window, PageSetup, Border, Shape, Hyperlink (issue #221,
 * measured in Excel 16.0). The other hosts keep the closed-type test.
 */
function hostTypeHasNoDefault(resolved: string, memberCtx: MemberCompletionContext): boolean {
	if (getHostType(resolved, memberCtx.model)?.exhaustive !== true) {
		return false;
	}
	return hostTypeResolvesWhenCompiling(resolved) || /^excel\./i.test(resolved);
}

/**
 * The run-time error reading an object of this type as a value raises where
 * its default member needs an index, or undefined where that is not known:
 * 450 for a Collection, a host default property typed as an element
 * (Hyperlinks), or a host default method with a required parameter (Shapes)
 * (issue #221, measured in Excel 16.0). Names, whose default method takes
 * only optional parameters, raises 449 and is not judged.
 */
export function objectValueNeedsIndex(type: string | undefined, memberCtx: MemberCompletionContext, verdictFor?: (type: string | undefined) => ReturnType<typeof objectLetAssignmentVerdict>): boolean {
	if (normalizeType(type) === 'collection') {
		return true;
	}
	if ((verdictFor ? verdictFor(type) : objectLetAssignmentVerdict(type, memberCtx)) !== 'argument') {
		return false;
	}
	const resolved = resolveHostAlias(type ?? '', memberCtx.model) ?? libraryObjectType(type);
	// Word's Paragraphs and Tables, PowerPoint's Slides: Item(Index) raises
	// 450 read as a value (issue #462, measured in Word and PowerPoint 16.0).
	const library = resolved ? HOST_DEFAULT_MEMBERS[resolved] : undefined;
	if (library) {
		return library.required > 0;
	}
	const defaultMember = resolved ? hostDefaultMember(resolved, memberCtx) : undefined;
	if (!defaultMember) {
		return false;
	}
	if (defaultMember.kind === 'method') {
		return /\((?!\s*\[)[^)]/.test(defaultMember.signature ?? '');
	}
	return true;
}

/**
 * Host types the model returns where the type library returns another, so a
 * value of the model's type is also a value of the library's. Excel's library
 * types the Charts and Worksheets properties of Application and Workbook as
 * Sheets, and a Sheets object is what they return at run time. The model
 * returns its own Charts and Worksheets there, whose members completion offers
 * (issue #90).
 */
const HOST_VALUES_ALSO_OF_TYPE: ReadonlyMap<string, string> = new Map([
	['excel.charts', 'excel.sheets'],
	['excel.worksheets', 'excel.sheets'],
]);

/**
 * Every Access control is a Control (issue #1750). Measured on Access 16.0 by
 * QueryInterface, the call VBA's Set makes: a control Access created of each
 * of these types, on a form or a report, answered for Control's interface,
 * and only a ListBox answered for ListBox's. A form, a report and a section
 * did not. An EmptyCell cannot be created through CreateControl, so it was
 * not measured.
 */
const ACCESS_CONTROL_CLASSES: ReadonlySet<string> = new Set([
	'label', 'rectangle', 'line', 'image', 'commandbutton', 'optionbutton', 'checkbox',
	'optiongroup', 'boundobjectframe', 'textbox', 'listbox', 'combobox', 'subform',
	'subreport', 'objectframe', 'pagebreak', 'customcontrol', 'togglebutton', 'tabcontrol',
	'attachment', 'webbrowsercontrol', 'navigationcontrol', 'navigationbutton', 'chart',
	'edge', 'page',
].map((name) => `access.${name}`));

/**
 * Whether a value of one host class can be Set into a variable of another.
 * A control goes into a Control, and a Control back into a control class:
 * that runs when the Control holds a control of that class, which only the
 * run knows.
 */
function hostValueCanBeOfType(actual: string, expected: string): boolean {
	return HOST_VALUES_ALSO_OF_TYPE.get(actual) === expected
		|| (expected === 'access.control' && ACCESS_CONTROL_CLASSES.has(actual))
		|| (actual === 'access.control' && ACCESS_CONTROL_CLASSES.has(expected));
}

/**
 * The reason a scalar value cannot be Set: a compile error, where every other
 * reason is an object of the wrong class, which compiles and raises 13 when
 * the Set runs (issue #202, measured in Excel 16.0).
 */
export const SCALAR_OBJECT_ASSIGNMENT_REASON = 'An object assignment requires an object value.';

export function objectAssignmentIncompatibilityReason(
	expectedRaw: string | undefined,
	actual: InferredArgumentType | undefined,
	memberCtx: MemberCompletionContext,
	resolveType: typeof resolveKnownObjectAssignmentType = resolveKnownObjectAssignmentType,
	shareInterfaces?: (expected: string, actual: string) => boolean,
	implementsType?: typeof implementsObjectType,
): string | undefined {
	const expected = resolveType(expectedRaw, memberCtx);
	if (!expected || !actual) {
		return undefined;
	}
	const actualType = normalizeType(actual.type);
	if (!actualType || actualType === 'variant' || actualType === 'nothing') {
		return undefined;
	}
	if (isKnownScalarType(actualType)) {
		return SCALAR_OBJECT_ASSIGNMENT_REASON;
	}
	// Object takes any object and could be any. VBA's Collection is a class
	// like any other here: `Set c = New Square` into a Collection, or
	// `Set q = New Collection` into a Square, raises 13 (issue #202).
	if (expected.kind === 'generic' && expected.key === 'object') {
		return undefined;
	}
	const actualObject = resolveType(actual.type, memberCtx);
	if (!actualObject) {
		// A Scripting object CreateObject made is no Collection, sheet or class
		// of the project: 13 (issue #685, measured in Excel 16.0).
		const scripting = /^scripting\.(\w+)$/.exec(actualType);
		if (scripting) {
			return expected.key !== actualType && expected.key !== scripting[1] ? t('vba.direct.typeInferenceCompatibility.incompatibleObjectType', { expected: expected.display }) : undefined;
		}
		// ActiveSheet, a Worksheet or a Chart: anything else refuses it (issue #685).
		return actualType === 'worksheet or chart' && !/(^|\.)(worksheet|chart)$/.test(expected.key) ? t('vba.direct.typeInferenceCompatibility.incompatibleObjectType', { expected: expected.display }) : undefined;
	}
	if (actualObject.kind === 'generic' && actualObject.key === 'object') {
		return undefined;
	}
	// DAO's types are known only by their default members, not by what each
	// one implements: a Recordset2 is a Recordset.
	if (expected.key.startsWith('dao.') || actualObject.key.startsWith('dao.')) {
		return undefined;
	}
	if (expected.key === actualObject.key) {
		return undefined;
	}
	if (expected.kind === 'generic' || actualObject.kind === 'generic') {
		// A project class that implements Collection can stand in for one.
		const project = actualObject.kind === 'project' ? actualObject : expected.kind === 'project' ? expected : undefined;
		return project && (implementsType
			? implementsType(project, { kind: 'generic', display: 'Collection', key: 'collection' })
			: project.implements.some((name) => name.toLowerCase() === 'collection'))
			? undefined
			: t('vba.direct.typeInferenceCompatibility.incompatibleObjectType', { expected: expected.display });
	}
	if (actualObject.kind === 'host' && expected.kind === 'host' && hostValueCanBeOfType(actualObject.key, expected.key)) {
		return undefined;
	}
	// A document module is the host's own object: the workbook ThisWorkbook
	// names is a Workbook, so `Set a = ActiveWorkbook` into `a As ThisWorkbook`
	// runs while that workbook is the active one (measured in Excel 16.0).
	// Which workbook the host value holds is not known here, but a value of
	// another host class is never the document.
	if (expected.kind === 'project' && actualObject.kind === 'host'
		&& projectDocumentHostTypes(memberCtx).get(expected.key) === actualObject.key) {
		return undefined;
	}
	if (actualObject.kind === 'project' && (implementsType ?? implementsObjectType)(actualObject, expected)) {
		return undefined;
	}
	// A document module is its host's object and nothing else: Sheet1 into a
	// Workbook, a Range, a Chart, a class or an interface it does not
	// implement raises 13, and into a Worksheet it runs (issue #1494, run in
	// Excel, Word and Access 16.0).
	const documentClass = actualObject.kind === 'project' ? documentModuleHostClasses(memberCtx).get(actualObject.key) : undefined;
	if (documentClass && (expected.kind === 'host' || expected.kind === 'project')) {
		return expected.kind === 'host' && (documentClass === expected.key || HOST_VALUES_ALSO_OF_TYPE.get(documentClass) === expected.key)
			? undefined
			: t('vba.direct.typeInferenceCompatibility.incompatibleObjectType', { expected: expected.display });
	}
	// A Set between two class types is checked when it runs, by QueryInterface,
	// so it compiles whenever the object could support the target (issue #109).
	// The class an interface is implemented by can hold the interface's value
	// (`Set c = o`, casting back), and two interfaces one class implements can
	// hold each other's (`Set b = o`). Only project interfaces are known here.
	if (expected.kind === 'project' && actualObject.kind === 'project'
		&& projectTypesCanShareInstance(expected, actualObject, memberCtx, shareInterfaces, implementsType)) {
		return undefined;
	}
	return t('vba.direct.typeInferenceCompatibility.incompatibleObjectType', { expected: expected.display });
}

/**
 * Find common implementers against metadata stable for one analysis pass.
 * Retain only examined memberships and queried pairs, rather than all pairs
 * that a surface with many implemented interfaces could form.
 */
export function createProjectInterfaceSharingLookup(
	memberCtx: MemberCompletionContext,
): (expected: string, actual: string) => boolean {
	let memberships: Map<string, Set<number>> | undefined;
	let pairs: Map<string, Map<string, boolean>> | undefined;
	let nextIndex = 0;
	return (expected, actual) => {
		// Shared-implementer membership is symmetric; direct casts stay outside.
		const first = expected < actual ? expected : actual;
		const second = expected < actual ? actual : expected;
		pairs ??= new Map();
		let answers = pairs.get(first);
		if (answers?.has(second)) {
			return answers.get(second)!;
		}
		if (!answers) {
			answers = new Map();
			pairs.set(first, answers);
		}
		memberships ??= new Map();
		const left = memberships.get(first), right = memberships.get(second);
		if (left && right) {
			const smaller = left.size <= right.size ? left : right;
			const larger = smaller === left ? right : left;
			for (const index of smaller) {
				if (larger.has(index)) {
					answers.set(second, true);
					return true;
				}
			}
		}
		const surfaces = memberCtx.projectClassMembers ?? [];
		while (nextIndex < surfaces.length) {
			const index = nextIndex++;
			// Keep every kind: the original shared-interface scan did not filter kinds.
			for (const name of surfaces[index].implements ?? []) {
				const lower = name.toLowerCase();
				let owners = memberships.get(lower);
				if (!owners) {
					owners = new Set();
					memberships.set(lower, owners);
				}
				owners.add(index);
			}
			if (memberships.get(first)?.has(index) && memberships.get(second)?.has(index)) {
				answers.set(second, true);
				return true;
			}
		}
		answers.set(second, false);
		return false;
	};
}

/**
 * Whether one project class can carry a value declared as the other: the
 * expected class implements the actual type (a cast from an interface back to
 * the class), or some project class implements both (a cast between two
 * interfaces of one object).
 */
function projectTypesCanShareInstance(
	expected: Extract<KnownObjectAssignmentType, { kind: 'project' }>,
	actual: Extract<KnownObjectAssignmentType, { kind: 'project' }>,
	memberCtx: MemberCompletionContext,
	shareInterfaces?: (expected: string, actual: string) => boolean,
	implementsType?: typeof implementsObjectType,
): boolean {
	if ((implementsType ?? implementsObjectType)(expected, actual)) {
		return true;
	}
	if (shareInterfaces) {
		return shareInterfaces(expected.key, actual.key);
	}
	const wanted = new Set([expected.key, actual.key]);
	for (const projectType of memberCtx.projectClassMembers ?? []) {
		const implemented = new Set((projectType.implements ?? []).map((name) => name.toLowerCase()));
		if ([...wanted].every((name) => implemented.has(name))) {
			return true;
		}
	}
	return false;
}

export function implementsObjectType(
	actual: Extract<KnownObjectAssignmentType, { kind: 'project' }>,
	expected: KnownObjectAssignmentType,
): boolean {
	const expectedNames = objectTypeExpectedNames(expected);
	return actual.implements.some((implemented) => {
		const lower = implemented.toLowerCase();
		return expectedNames.has(lower) || expectedNames.has(`excel.${lower}`);
	});
}

/** Index direct interface memberships only when consulted, against one pass's metadata. */
export function createObjectTypeImplementationLookup(): typeof implementsObjectType {
	const namesByList = new WeakMap<readonly string[], ReadonlySet<string>>();
	return (actual, expected) => {
		let names = namesByList.get(actual.implements);
		if (!names) {
			const indexed = new Set<string>();
			// Like some, forEach skips sparse array holes.
			actual.implements.forEach((name) => indexed.add(name.toLowerCase()));
			namesByList.set(actual.implements, indexed);
			names = indexed;
		}
		for (const name of objectTypeExpectedNames(expected)) {
			if (names.has(name) || (name.startsWith('excel.') && names.has(name.slice(6)))) {
				return true;
			}
		}
		return false;
	};
}

function objectTypeExpectedNames(expected: KnownObjectAssignmentType): ReadonlySet<string> {
	const expectedNames = new Set([expected.key]);
	const simple = simpleTypeNameForAssignment(expected.display);
	if (simple) {
		expectedNames.add(simple.toLowerCase());
	}
	const expectedLastSegment = expected.key.split('.').pop();
	if (expectedLastSegment) {
		expectedNames.add(expectedLastSegment);
	}
	return expectedNames;
}
