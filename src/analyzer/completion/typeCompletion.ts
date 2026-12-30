// Type-position completion (Phase 6: IntelliSense and Completions).
//
// Offers a list of known type names when the cursor is in a declaration type
// position, i.e. immediately after `As` (or `As New`), or after an expression
// `New`. Sources of candidate types, in priority order of how the UI groups
// them:
//   1. Project-defined types passed in by the caller (class/document/UserForm
//      module names, user `Type`s, and `Enum`s).
//   2. VBA built-in data types (MS-VBAL 5.2.3.1.4 type-spec / 7.x data types).
//   3. Host object-model types (Workbook/Worksheet/Range in Excel, Document
//      and friends in Word, ...), drawn from the module's host model.
//
// This module is pure (lexer + host model only); no `vscode` dependency, so it
// is unit-tested directly. The VS Code provider supplies the project type names.

import type { VbaToken } from '../lexer/tokenKinds';
import { completionLineCursorContext } from './cursorContext';
import { isTypeOfOperand } from './specialValues';
import {
	getExcelObjectModel,
	type HostEnum,
	type HostObjectModel,
	type HostType,
} from '../host/excelObjectModel';
import { getHostEnums, hostDisplayName, hostLibraryDisplayName } from '../host/hostModel';
import { VBA_LIBRARY_ENUMS, resolveVbaLibraryEnum } from '../runtime/vbaRuntime';
import { resolveScalarLibraryAlias, resolveStdoleEnum } from '../runtime/vbaScalarAliases';
import type { VbaProjectTypeKind } from '../symbols/symbolModel';
import {
	docLocaleKey,
	hasDocContent,
	renderDocMarkdown,
	type VbaDoc,
} from '../docs/docModel';
import { t } from '../i18n';
import { tokenName } from '../lexer/tokenHelpers';

/** Where a candidate type name comes from (drives the UI icon/grouping). */
export type TypeCompletionKind =
	| 'primitive'
	| 'external'
	| 'host'
	| 'module'
	| 'class'
	| 'document'
	| 'userform'
	| 'enum'
	| 'userType'
	| 'ambiguous';

/** A single suggested type name. */
export interface TypeCompletion {
	name: string;
	kind: TypeCompletionKind;
	/** Short human-readable origin, e.g. "VBA type" or "Excel type". */
	detail: string;
	/** Project module that owns the type, when known. */
	moduleName?: string;
	/** Markdown documentation from inline or external metadata, when available. */
	documentation?: string;
}

/** A project-defined type the caller knows about (class/document/UserForm, Type, or Enum). */
export interface ProjectTypeName {
	name: string;
	kind: VbaProjectTypeKind;
	moduleName?: string;
	doc?: VbaDoc;
}

export interface TypeCompletionContext {
	/** User-defined types/classes/enums visible to the current module. */
	projectTypes?: readonly ProjectTypeName[];
	/** Host object model to draw built-in object types from. */
	model?: HostObjectModel;
}

/**
 * Canonical VBA built-in data types that are valid in an `As` clause.
 *
 * Verified against MS-VBAL.pdf, v20250520, section 5.2.3.1.4 (BUILT-IN-TYPE /
 * reserved-type-name) and the fundamental data types in section 2.1. `Decimal`
 * is intentionally omitted: it is not directly declarable in VBA (only reachable
 * via `Variant`/`CDec`), so suggesting it would mislead.
 */
const VBA_PRIMITIVE_TYPES: readonly string[] = [
	'Boolean',
	'Byte',
	'Currency',
	'Date',
	'Double',
	'Integer',
	'Long',
	'LongLong',
	'LongPtr',
	'Object',
	'Single',
	'String',
	'Variant',
];

/** Built-in VBA library class types available in every VBA project. */
const VBA_CLASS_TYPES: readonly string[] = [
	'Collection',
	'ErrObject',
];

function vbaClassTypes(): TypeCompletion[] {
	const detail = t('vba.completion.type.libraryType', { library: 'VBA' });
	return VBA_CLASS_TYPES.map((name) => ({
		name,
		kind: 'host' as const,
		detail,
		moduleName: 'VBA',
	}));
}

function vbaEnumTypes(): TypeCompletion[] {
	const detail = t('vba.completion.type.libraryEnum', { library: 'VBA' });
	return VBA_LIBRARY_ENUMS.map((name) => ({
		name,
		kind: 'enum' as const,
		detail,
		moduleName: 'VBA',
	}));
}

/** External interface types available through VBA's default OLE Automation reference. */
function oleAutomationTypes(): TypeCompletion[] {
	return [
		{
			name: 'IUnknown',
			kind: 'external',
			detail: t('vba.hover.externalType'),
			moduleName: 'stdole',
		},
	];
}

function isWordToken(tok: VbaToken): boolean {
	return (
		tok.kind === 'identifier' ||
		tok.kind === 'keyword' ||
		tok.kind === 'bracketedIdentifier'
	);
}

/**
 * Returns the partial type text being typed if the cursor (end of `slice`) is in
 * a type position (after `As`, `As New`, or expression `New`), or undefined
 * when it is not.
 */
type TypePositionMode = 'declaration' | 'newDeclaration' | 'newExpression' | 'typeOf' | 'implements';

interface TypePosition {
	prefix: string;
	mode: TypePositionMode;
	qualifier?: string;
	memberPrefix?: string;
}

function readPartialTypeName(tokens: readonly VbaToken[], offset: number): {
	prefix: string;
	qualifier?: string;
	memberPrefix?: string;
	beforeIndex: number;
} | undefined {
	let i = tokens.length - 1;
	let prefix = '';
	let qualifier: string | undefined;
	let memberPrefix: string | undefined;

	if (tokens[i]?.rawText === '.') {
		const qualifierName = tokenName(tokens[i - 1]);
		if (qualifierName) {
			qualifier = qualifierName;
			memberPrefix = '';
			prefix = `${qualifierName}.`;
			i -= 2;
		}
		return { prefix, qualifier, memberPrefix, beforeIndex: i };
	}

	const last = tokens[i];
	if (last && isWordToken(last)) {
		const lower = last.rawText.toLowerCase();
		const isTypeOfIsToken = lower === 'is' && isTypeOfOperand(tokens, i);
		const isImplementsToken = i === 0 && lower === 'implements';
		if (lower !== 'as' && lower !== 'new' && !isTypeOfIsToken && !isImplementsToken) {
			// A name followed by a space or a continuation is finished, and
			// offering it again would write `As Long Long` (#1527).
			if (last.end !== offset) { return undefined; }
			const name = tokenName(last) ?? last.rawText;
			prefix = name;
			memberPrefix = name;
			i--;
			const qualifierName = tokens[i]?.rawText === '.'
				? tokenName(tokens[i - 1])
				: undefined;
			if (qualifierName) {
				qualifier = qualifierName;
				prefix = `${qualifierName}.${name}`;
				i -= 2;
			}
		}
	}

	return { prefix, qualifier, memberPrefix, beforeIndex: i };
}

function detectTypePosition(tokens: readonly VbaToken[], offset: number): TypePosition | undefined {
	if (tokens.length === 0) {
		return undefined;
	}
	const partial = readPartialTypeName(tokens, offset);
	let i = partial?.beforeIndex ?? -1;
	if (!partial || i < 0) {
		return undefined;
	}

	// Optional `New` between `As` and the cursor, or expression-level `New`.
	if (tokens[i].kind === 'keyword' && tokens[i].rawText.toLowerCase() === 'new') {
		i--;
		if (i < 0 || tokens[i].rawText.toLowerCase() !== 'as') {
			return { ...partial, mode: 'newExpression' };
		}
		return { ...partial, mode: 'newDeclaration' };
	}
	if (i < 0) {
		return undefined;
	}

	const keywordLower = tokens[i].rawText.toLowerCase();
	if (keywordLower === 'as') {
		return { ...partial, mode: 'declaration' };
	}
	if (keywordLower === 'is' && isTypeOfOperand(tokens, i)) {
		return { ...partial, mode: 'typeOf' };
	}
	if (keywordLower === 'implements' && i === 0) {
		return { ...partial, mode: 'implements' };
	}
	return undefined;
}

/**
 * Rendered documentation for a host type, memoised because the candidate list
 * is rebuilt per keystroke and every type in the model contributes one.
 */
const HOST_TYPE_DOCS_CACHE = new WeakMap<HostType, { localeKey: string; rendered: string }>();

function hostTypeDocumentation(type: HostType, localeKey: string = docLocaleKey()): string | undefined {
	if (!hasDocContent(type.doc)) {
		return undefined;
	}
	const cached = HOST_TYPE_DOCS_CACHE.get(type);
	if (cached && cached.localeKey === localeKey) {
		return cached.rendered;
	}
	const rendered = renderDocMarkdown(type.doc);
	HOST_TYPE_DOCS_CACHE.set(type, { localeKey, rendered });
	return rendered;
}

function hostTypeLocaleKey(docKey: string = docLocaleKey()): string {
	return `${t('vba.completion.type.libraryType')}\0${docKey}`;
}

function hostCandidatesLocaleKey(docKey: string = docLocaleKey()): string {
	return `${hostTypeLocaleKey(docKey)}\0${t('vba.completion.type.libraryEnum')}`;
}

function exactTypeIndexLocaleKey(): string {
	return [
		hostCandidatesLocaleKey(),
		t('vba.completion.type.class'),
		t('vba.hover.documentModule'),
		t('vba.hover.userForm'),
		t('vba.completion.type.userType'),
		t('vba.completion.type.ambiguousProjectType'),
		t('vba.hover.externalType'),
	].join('\0');
}

function projectKindDetail(kind: VbaProjectTypeKind): string {
	switch (kind) {
		case 'class':
			return t('vba.completion.type.class');
		case 'document':
			return t('vba.hover.documentModule');
		case 'userform':
			return t('vba.hover.userForm');
		case 'enum':
			return 'Enum';
		case 'userType':
			return t('vba.completion.type.userType');
	}
}

function projectTypeCandidates(projectTypes: readonly ProjectTypeName[]): TypeCompletion[] {
	const grouped = new Map<string, {
		name: string;
		kinds: Set<VbaProjectTypeKind>;
		count: number;
		moduleName?: string;
		doc?: VbaDoc;
	}>();
	for (const projectType of projectTypes) {
		const key = projectType.name.toLowerCase();
		const group = grouped.get(key) ?? {
			name: projectType.name,
			kinds: new Set<VbaProjectTypeKind>(),
			count: 0,
			moduleName: projectType.moduleName,
		};
		group.kinds.add(projectType.kind);
		group.count++;
		if (!group.moduleName && projectType.moduleName) {
			group.moduleName = projectType.moduleName;
		}
		if (!group.doc && hasDocContent(projectType.doc)) {
			group.doc = projectType.doc;
		}
		grouped.set(key, group);
	}
	return [...grouped.values()].map((group) => {
		if (group.count !== 1) {
			return {
				name: group.name,
				kind: 'ambiguous',
				detail: t('vba.completion.type.ambiguousProjectType'),
			};
		}
		const kind = [...group.kinds][0];
		return {
			name: group.name,
			kind,
			detail: projectKindDetail(kind),
			moduleName: group.moduleName,
			documentation: group.doc ? renderDocMarkdown(group.doc) : undefined,
		};
	});
}

export function typeCompletionCandidates(
	ctx: TypeCompletionContext = {},
): TypeCompletion[] {
	const model = ctx.model ?? getExcelObjectModel();
	const seen = new Set<string>();
	const out: TypeCompletion[] = [];
	const add = (
		name: string,
		kind: TypeCompletionKind,
		detail: string,
		moduleName?: string,
		documentation?: string,
	): void => {
		const key = name.toLowerCase();
		if (seen.has(key)) {
			return;
		}
		seen.add(key);
		out.push({ name, kind, detail, moduleName, documentation });
	};

	// 1. Project-defined types take precedence (can shadow a built-in name).
	for (const item of projectTypeCandidates(ctx.projectTypes ?? [])) {
		add(item.name, item.kind, item.detail, item.moduleName, item.documentation);
	}
	// 2. VBA built-in data types, runtime classes (Collection, ErrObject), and enums.
	const vbaTypeDetail = t('vba.completion.type.libraryType', { library: 'VBA' });
	for (const name of VBA_PRIMITIVE_TYPES) {
		add(name, 'primitive', vbaTypeDetail);
	}
	for (const item of vbaClassTypes()) {
		add(item.name, item.kind, item.detail, item.moduleName, item.documentation);
	}
	for (const item of vbaEnumTypes()) {
		add(item.name, item.kind, item.detail, item.moduleName, item.documentation);
	}
	// 3. OLE Automation interface types from the default stdole reference.
	for (const item of oleAutomationTypes()) {
		add(item.name, item.kind, item.detail, item.moduleName, item.documentation);
	}
	// 4/5. Immutable host types and enums are projected once per model.
	// Project types above still win name collisions, including host enums.
	for (const candidate of hostTypeCandidates(model)) {
		add(candidate.name, candidate.kind, candidate.detail, candidate.moduleName, candidate.documentation);
	}

	return out;
}

// References are replaced with a new model identity when metadata changes.
// Cache only host data; project visibility remains specific to this request.
const HOST_TYPE_CANDIDATES = new WeakMap<HostObjectModel, { localeKey: string; candidates: readonly TypeCompletion[] }>();
function hostTypeCandidates(model: HostObjectModel): readonly TypeCompletion[] {
	const docKey = docLocaleKey();
	const localeKey = hostCandidatesLocaleKey(docKey);
	const cached = HOST_TYPE_CANDIDATES.get(model);
	if (cached && cached.localeKey === localeKey) { return cached.candidates; }
	const candidates: TypeCompletion[] = [];
	// In a merged model, the host's own Range must precede another library's
	// Range. Each type's label and documentation still belong to its library.
	for (const [qualified, type] of hostTypesOwnHostFirst(model)) {
		const short = qualified.split('.').pop();
		if (short) {
			candidates.push({
				name: short,
				kind: 'host',
				detail: t('vba.completion.type.libraryType', { library: hostLibraryDisplayName(qualified, model) }),
				documentation: hostTypeDocumentation(type, docKey),
			});
		}
	}
	// Object types precede enums, preserving the existing duplicate priority.
	for (const entry of getHostEnums(model)) {
		candidates.push({
			name: entry.displayName,
			kind: 'enum',
			detail: t('vba.completion.type.libraryEnum', { library: entry.library ?? hostDisplayName(model) }),
			documentation: hasDocContent(entry.doc) ? renderDocMarkdown(entry.doc) : undefined,
		});
	}
	HOST_TYPE_CANDIDATES.set(model, { localeKey, candidates });
	return candidates;
}

function qualifiedTypeName(name: string): { qualifier: string; member: string } | undefined {
	const dot = name.indexOf('.');
	if (dot <= 0 || dot >= name.length - 1) {
		return undefined;
	}
	return {
		qualifier: name.slice(0, dot),
		member: name.slice(dot + 1),
	};
}

function projectTypeCandidatesInModule(
	moduleName: string,
	projectTypes: readonly ProjectTypeName[] | undefined,
): TypeCompletion[] {
	const lowerModule = moduleName.toLowerCase();
	return projectTypeCandidates(
		(projectTypes ?? []).filter((type) => type.moduleName?.toLowerCase() === lowerModule),
	).map((candidate) => ({ ...candidate, moduleName }));
}

function projectModuleQualifierCandidates(
	projectTypes: readonly ProjectTypeName[] | undefined,
): TypeCompletion[] {
	const seen = new Set<string>();
	const out: TypeCompletion[] = [];
	for (const type of projectTypes ?? []) {
		if (!type.moduleName) {
			continue;
		}
		const key = type.moduleName.toLowerCase();
		if (seen.has(key)) {
			continue;
		}
		seen.add(key);
		out.push({
			name: type.moduleName,
			kind: 'module',
			detail: t('vba.completion.type.moduleQualifier'),
			moduleName: type.moduleName,
		});
	}
	return out;
}

function externalTypeCandidatesInModule(moduleName: string): readonly TypeCompletion[] {
	if (/^vba$/i.test(moduleName)) {
		const vbaTypeDetail = t('vba.completion.type.libraryType', { library: 'VBA' });
		return [
			...VBA_PRIMITIVE_TYPES.map((name) => ({
				name,
				kind: 'primitive' as const,
				detail: vbaTypeDetail,
				moduleName: 'VBA',
			})),
			...vbaClassTypes(),
			...vbaEnumTypes(),
		];
	}
	if (!/^stdole$/i.test(moduleName)) {
		return [];
	}
	return oleAutomationTypes();
}

/**
 * The libraries a model can answer for, as they spell themselves: the
 * qualifier half of its own type keys, so `Excel.Range` contributes `Excel`.
 * A model merged from a project's references carries one per library, which
 * is what makes `Dim xl As Excel.` completable inside a Word document.
 */
interface HostLibraryTypeEntry {
	name: string;
	type?: HostType;
	enumEntry?: HostEnum;
	candidate?: { localeKey: string; value: TypeCompletion };
}

interface HostLibraryIndex {
	name: string;
	byLower: Map<string, HostLibraryTypeEntry>;
}

// Host metadata is immutable for a model identity, as in the bare-name index.
// Group its keys once; render documentation only for a library/type in use.
const HOST_LIBRARY_INDEXES = new WeakMap<HostObjectModel, Map<string, HostLibraryIndex>>();

function hostLibraryIndex(model: HostObjectModel): Map<string, HostLibraryIndex> {
	const cached = HOST_LIBRARY_INDEXES.get(model);
	if (cached) { return cached; }
	const libraries = new Map<string, HostLibraryIndex>();
	const ensureLibrary = (name: string): HostLibraryIndex => {
		const key = name.toLowerCase();
		let library = libraries.get(key);
		if (!library) {
			library = { name, byLower: new Map() };
			libraries.set(key, library);
		}
		return library;
	};
	for (const [qualified, type] of Object.entries(model.types)) {
		const dot = qualified.indexOf('.');
		if (dot <= 0) { continue; }
		const library = ensureLibrary(qualified.slice(0, dot));
		const short = qualified.slice(dot + 1);
		const lower = short.toLowerCase();
		if (short.length === 0 || short.includes('.') || library.byLower.has(lower)) { continue; }
		library.byLower.set(lower, { name: short, type });
	}
	const defaultHost = hostDisplayName(model);
	for (const enumEntry of getHostEnums(model)) {
		const library = ensureLibrary(enumEntry.library ?? defaultHost);
		const lower = enumEntry.displayName.toLowerCase();
		if (library.byLower.has(lower)) { continue; }
		library.byLower.set(lower, { name: enumEntry.displayName, enumEntry });
	}
	HOST_LIBRARY_INDEXES.set(model, libraries);
	return libraries;
}

export function hostLibraryNames(model: HostObjectModel): string[] {
	return [...hostLibraryIndex(model).values()].map((library) => library.name);
}

function hostLibraryCandidate(library: HostLibraryIndex, entry: HostLibraryTypeEntry): TypeCompletion {
	const docKey = docLocaleKey();
	const localeKey = hostCandidatesLocaleKey(docKey);
	if (!entry.candidate || entry.candidate.localeKey !== localeKey) {
		entry.candidate = {
			localeKey,
			value: entry.enumEntry
				? {
					name: entry.name,
					kind: 'enum',
					detail: t('vba.completion.type.libraryEnum', { library: library.name }),
					documentation: hasDocContent(entry.enumEntry.doc) ? renderDocMarkdown(entry.enumEntry.doc) : undefined,
				}
				: {
					name: entry.name,
					kind: 'host',
					detail: t('vba.completion.type.libraryType', { library: library.name }),
					documentation: entry.type ? hostTypeDocumentation(entry.type, docKey) : undefined,
				},
		};
	}
	// Qualified APIs previously returned fresh records. Keep callers from
	// changing later completions or resolutions through the private index.
	return { ...entry.candidate.value };
}

/** Qualified types and enums keep model order within each library. */
function hostLibraryTypeCandidatesIn(
	model: HostObjectModel,
	qualifier: string,
): TypeCompletion[] {
	const library = hostLibraryIndex(model).get(qualifier.toLowerCase());
	return library ? [...library.byLower.values()].map((entry) => hostLibraryCandidate(library, entry)) : [];
}

/**
 * The model's types with the project's own host's first, so a name two
 * libraries share is offered as the host's. Order within each library is the
 * model's own.
 */
function hostTypesOwnHostFirst(model: HostObjectModel): Array<[string, HostType]> {
	const host = `${hostDisplayName(model)}.`.toLowerCase();
	const entries = Object.entries(model.types);
	return [
		...entries.filter(([qualified]) => qualified.toLowerCase().startsWith(host)),
		...entries.filter(([qualified]) => !qualified.toLowerCase().startsWith(host)),
	];
}

/** Each library as a qualifier, so `Dim x As Exc` can reach `Excel.`. */
function hostLibraryQualifierCandidates(model: HostObjectModel): TypeCompletion[] {
	const detail = t('vba.completion.type.typeLibraryQualifier');
	return hostLibraryNames(model).map((name) => ({
		name,
		kind: 'module' as const,
		detail,
		moduleName: name,
	}));
}

function externalModuleQualifierCandidates(): TypeCompletion[] {
	return [
		{
			name: 'VBA',
			kind: 'module',
			detail: t('vba.completion.type.typeLibraryQualifier'),
			moduleName: 'VBA',
		},
		{
			name: 'stdole',
			kind: 'module',
			detail: t('vba.completion.type.externalTypeLibraryQualifier'),
			moduleName: 'stdole',
		},
	];
}

export function isCreatableTypeCompletion(candidate: TypeCompletion): boolean {
	return candidate.kind === 'class' || candidate.kind === 'userform';
}

function isNewExpressionCompletionCandidate(candidate: TypeCompletion): boolean {
	if (candidate.moduleName === 'VBA' && candidate.name.toLowerCase() === 'errobject') {
		return false;
	}
	return isCreatableTypeCompletion(candidate) ||
		candidate.kind === 'host' ||
		candidate.kind === 'external';
}

function isAllowedForTypePosition(
	candidate: TypeCompletion,
	mode: TypePositionMode,
): boolean {
	if (mode === 'declaration') {
		return true;
	}
	if (mode === 'typeOf') {
		return candidate.kind === 'class' ||
			candidate.kind === 'document' ||
			candidate.kind === 'userform' ||
			candidate.kind === 'host' ||
			candidate.kind === 'external' ||
			(candidate.kind === 'primitive' && candidate.name.toLowerCase() === 'object');
	}
	if (mode === 'implements') {
		if (candidate.moduleName === 'VBA' && candidate.name.toLowerCase() === 'errobject') {
			return false;
		}
		return candidate.kind === 'class' ||
			candidate.kind === 'host' ||
			candidate.kind === 'external';
	}
	if (mode === 'newExpression') {
		return isNewExpressionCompletionCandidate(candidate);
	}
	return isCreatableTypeCompletion(candidate);
}

function resolveLibraryScalarOrEnumType(
	name: string,
	qualifier?: string,
): TypeCompletion | undefined {
	const alias = resolveScalarLibraryAlias(qualifier ? `${qualifier}.${name}` : name);
	if (alias) {
		return {
			name: alias.name,
			kind: 'primitive',
			detail: t('vba.completion.type.libraryType', { library: alias.library }),
			moduleName: alias.library,
		};
	}
	const qualifierLower = qualifier?.toLowerCase();
	if (!qualifierLower || qualifierLower === 'vba') {
		const vbaEnum = resolveVbaLibraryEnum(name);
		if (vbaEnum) {
			return {
				name: vbaEnum,
				kind: 'enum',
				detail: t('vba.completion.type.libraryEnum', { library: 'VBA' }),
				moduleName: 'VBA',
			};
		}
	}
	if (!qualifierLower || qualifierLower === 'stdole') {
		const stdoleEnum = resolveStdoleEnum(name);
		if (stdoleEnum) {
			return {
				name: stdoleEnum,
				kind: 'enum',
				detail: t('vba.completion.type.oleAutomationEnum'),
				moduleName: 'stdole',
			};
		}
	}
	return undefined;
}

export function resolveTypeName(
	name: string,
	ctx: TypeCompletionContext = {},
): TypeCompletion | undefined {
	const qualified = qualifiedTypeName(name);
	if (qualified) {
		const lower = qualified.member.toLowerCase();
		const project = projectTypeCandidatesInModule(qualified.qualifier, ctx.projectTypes)
			.find((candidate) => candidate.name.toLowerCase() === lower);
		if (project) { return project; }
		const external = externalTypeCandidatesInModule(qualified.qualifier)
			.find((candidate) => candidate.name.toLowerCase() === lower);
		if (external) { return external; }
		const library = hostLibraryIndex(ctx.model ?? getExcelObjectModel()).get(qualified.qualifier.toLowerCase());
		const entry = library?.byLower.get(lower);
		if (library && entry) { return hostLibraryCandidate(library, entry); }
		return resolveLibraryScalarOrEnumType(qualified.member, qualified.qualifier);
	}
	const lower = name.toLowerCase();
	return exactTypeNameIndex(ctx).get(lower) ?? resolveLibraryScalarOrEnumType(name);
}

// Per-(model, projectTypes) index of unqualified type-name candidates. Rules
// resolve an As-clause type per declaration; rebuilding the full candidate list
// and scanning it linearly each time is O(declarations x candidates). Both key
// parts are stable object identities for the duration of an analysis pass.
const EXACT_TYPE_NAME_INDEXES = new WeakMap<
	HostObjectModel,
	{ projectTypes: readonly ProjectTypeName[] | undefined; localeKey: string; byLower: Map<string, TypeCompletion> }
>();

function exactTypeNameIndex(ctx: TypeCompletionContext): Map<string, TypeCompletion> {
	const model = ctx.model ?? getExcelObjectModel();
	const localeKey = exactTypeIndexLocaleKey();
	const cached = EXACT_TYPE_NAME_INDEXES.get(model);
	if (cached && cached.projectTypes === ctx.projectTypes && cached.localeKey === localeKey) {
		return cached.byLower;
	}
	const byLower = new Map<string, TypeCompletion>();
	for (const candidate of typeCompletionCandidates(ctx)) {
		const key = candidate.name.toLowerCase();
		// Preserve .find() semantics: the FIRST candidate for a name wins.
		if (!byLower.has(key)) {
			byLower.set(key, candidate);
		}
	}
	EXACT_TYPE_NAME_INDEXES.set(model, { projectTypes: ctx.projectTypes, localeKey, byLower });
	return byLower;
}

// A line break ends a VBA statement; only ` _` carries it on. The VBE reports
// `Dim t As` with an empty row below as a syntax error on that line, in every
// host, so the type position is read from the caret's logical line alone
// (#1527). The longest suffix the detector reads is `As New Library.Type`.
function lineTypeGrammarTokens(source: string, offset: number): { tokens: VbaToken[]; offset: number } {
	const cursor = completionLineCursorContext(source, offset);
	const line = cursor.significantTokens;
	let start = line.length;
	while (start > 0 && line[start - 1].kind !== 'newline') { start--; }
	return { tokens: line.slice(start), offset: cursor.offset };
}

/**
 * Resolves the type-name completions available at `offset` in `source`. Returns
 * an empty array when the cursor is not in a declaration type position.
 *
 * Candidates are de-duplicated case-insensitively (a user type shadows a
 * built-in of the same name) and filtered by the partial text already typed.
 */
export function resolveTypeCompletions(
	source: string,
	offset: number,
	ctx: TypeCompletionContext = {},
): TypeCompletion[] {
	const line = lineTypeGrammarTokens(source, offset);
	const pos = detectTypePosition(line.tokens, line.offset);
	if (!pos) {
		return [];
	}
	const model = ctx.model ?? getExcelObjectModel();
	if (pos.qualifier !== undefined) {
		const memberPrefix = (pos.memberPrefix ?? '').toLowerCase();
		return [
			// A project module shadows a library of the same name, as it does
			// everywhere else a name is resolved.
			...projectTypeCandidatesInModule(pos.qualifier, ctx.projectTypes),
			...externalTypeCandidatesInModule(pos.qualifier),
			...hostLibraryTypeCandidatesIn(model, pos.qualifier),
		]
			.filter((candidate) => isAllowedForTypePosition(candidate, pos.mode))
			.filter((candidate) => !memberPrefix || candidate.name.toLowerCase().startsWith(memberPrefix));
	}
	const prefix = pos.prefix.toLowerCase();
	const candidates = typeCompletionCandidates({ ...ctx, model })
		.filter((candidate) => isAllowedForTypePosition(candidate, pos.mode))
		.filter((candidate) => !prefix || candidate.name.toLowerCase().startsWith(prefix));
	if (pos.mode !== 'declaration' && pos.mode !== 'typeOf' && pos.mode !== 'implements') {
		return candidates;
	}
	return [
		...candidates,
		...projectModuleQualifierCandidates(ctx.projectTypes)
			.filter((candidate) => !prefix || candidate.name.toLowerCase().startsWith(prefix)),
		...externalModuleQualifierCandidates()
			.filter((candidate) => !prefix || candidate.name.toLowerCase().startsWith(prefix)),
		...hostLibraryQualifierCandidates(model)
			.filter((candidate) => !prefix || candidate.name.toLowerCase().startsWith(prefix)),
	];
}
