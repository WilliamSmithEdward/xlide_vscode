// Pure VBA Object Browser data model and library builder.
// Zero `vscode` and zero Node-builtin dependencies so it runs identically on
// Desktop, VS Code Web, and Vitest unit tests.

import './uiI18nWebviewsCatalog';
import type { VbaDoc } from './analyzer/docs/docModel';
import { getActiveUiLanguage, uiT } from './uiI18n';
import { getAccessObjectModel } from './analyzer/host/accessObjectModel';
import {
    getExcelObjectModel,
    type HostConstant,
    type HostMember,
    type HostObjectModel,
    type HostType,
} from './analyzer/host/excelObjectModel';
import { bareTypeName } from './analyzer/host/hostModel';
import { getOutlookObjectModel } from './analyzer/host/outlookObjectModel';
import { getPowerPointObjectModel } from './analyzer/host/powerpointObjectModel';
import { getRegExpObjectModel, getScriptingObjectModel } from './analyzer/host/scriptingObjectModel';
import { getVb6ObjectModel } from './analyzer/host/vb6ObjectModel';
import { getWordObjectModel } from './analyzer/host/wordObjectModel';
import {
    resolveVbaLibraryEnum,
    VBA_RUNTIME_CONSTANTS,
    VBA_RUNTIME_FUNCTIONS,
    VBA_RUNTIME_OBJECTS,
    type VbaRuntimeConstant,
} from './analyzer/runtime/vbaRuntime';
import { vbaRuntimeDescription } from './analyzer/runtime/vbaRuntimeDocs';
import { buildModuleSymbols } from './analyzer/symbols/buildModuleSymbols';
import {
    formatProcedureParamLabel,
    procedureDeclarationSignature,
    procedureParamsFromSymbol,
    procedureSignatureFromSymbol,
    procedureSignatureLabel,
    type ModuleSymbolKind,
    type SymbolVisibility,
    type VbaSymbol,
} from './analyzer/symbols/symbolModel';
import { lineIndexOf, lineStartOffsets } from './vbaSourceScan';

export type ObjectBrowserMemberKind =
    | 'sub'
    | 'function'
    | 'method'
    | 'property'
    | 'event'
    | 'constant'
    | 'variable'
    | 'field'
    | 'declare';

export type ObjectBrowserTypeKind = 'class' | 'module' | 'document' | 'userform' | 'enum' | 'type';

export interface ObjectBrowserMember {
    name: string;
    kind: ObjectBrowserMemberKind;
    /** Clean VBA-spelled declaration or call signature. */
    signature: string;
    /** Declared return or value type (e.g. "String", "Range", "Long"), when known. */
    returnType?: string;
    /** Concise secondary detail shown in the member list (e.g. "As Long", "= 1", "Read-only"). */
    detail?: string;
    /** Plain-text reference or XML-doc summary description. */
    description?: string;
    /** Effective visibility for project declarations. */
    visibility?: 'Public' | 'Private' | 'Friend';
    /** Owning project module name for click-to-jump navigation. */
    moduleName?: string;
    /** 0-based line number in `moduleName` for click-to-jump navigation. */
    line?: number;
    /** Constant value text, when known. */
    value?: string;
    /** Read/write contract for properties, when known. */
    access?: 'read-only' | 'read/write' | 'write-only';
}

export interface ObjectBrowserType {
    /** Stable unique identifier within its library. */
    id: string;
    /** Bare display name shown in the left pane. */
    name: string;
    /** Library- or module-qualified name when distinct from `name`. */
    qualifiedName?: string;
    kind: ObjectBrowserTypeKind;
    /** Plain-text summary description for the type/module/enum. */
    description?: string;
    /** Effective visibility for project Type/Enum declarations. */
    visibility?: 'Public' | 'Private' | 'Friend';
    /** Owning project module name (preserved on project modules, classes, enums, and UDTs). */
    moduleName?: string;
    /** 0-based declaration line in `moduleName` for click-to-jump navigation. */
    line?: number;
    members: ObjectBrowserMember[];
}

export interface ObjectBrowserLibrary {
    /** Stable library ID ("project", "vba", "excel", "word", "powerpoint", "access", "vb6", "scripting", "regexp", "outlook"). */
    id: string;
    /** Display name shown in the library selector. */
    name: string;
    /** Short provenance/source note for the library. */
    description?: string;
    /** True only for the active VBA project library. */
    isProject?: boolean;
    types: ObjectBrowserType[];
}

export interface ObjectBrowserProjectModuleInput {
    /** VBA component / module name (ASCII or Unicode). */
    name: string;
    /** Module role ("standard" | "class" | "document" | "userform"). Defaults to "standard". */
    kind?: ModuleSymbolKind;
    /** Raw VBA module source text. */
    source: string;
}

export interface ObjectBrowserModel {
    /** Active project label, when a project is provided. */
    projectLabel?: string;
    /** Normalized active project host token (e.g. "excel", "word", "powerpoint", "access", "vb6"). */
    projectHost?: string;
    /** Default library ID to select on initial open. */
    defaultLibraryId: string;
    /** Ordered libraries: active project (if present), VBA, and bundled host/reference libraries. */
    libraries: ObjectBrowserLibrary[];
}

export interface BuildObjectBrowserModelInput {
    projectLabel?: string;
    projectHost?: string;
    modules?: readonly ObjectBrowserProjectModuleInput[];
}

interface HostLibraryDescriptor {
    id: string;
    name: string;
    load: () => HostObjectModel;
    ownTypePrefixes: readonly string[];
    allowedEnumLibraries: readonly string[];
}

const HOST_LIBRARY_DESCRIPTORS: readonly HostLibraryDescriptor[] = [
    {
        id: 'excel',
        name: 'Excel',
        load: getExcelObjectModel,
        ownTypePrefixes: ['excel'],
        allowedEnumLibraries: ['excel'],
    },
    {
        id: 'word',
        name: 'Word',
        load: getWordObjectModel,
        ownTypePrefixes: ['word'],
        allowedEnumLibraries: ['word'],
    },
    {
        id: 'powerpoint',
        name: 'PowerPoint',
        load: getPowerPointObjectModel,
        ownTypePrefixes: ['powerpoint'],
        allowedEnumLibraries: ['powerpoint'],
    },
    {
        id: 'access',
        name: 'Access',
        load: getAccessObjectModel,
        ownTypePrefixes: ['access'],
        allowedEnumLibraries: ['access', 'dao'],
    },
    {
        id: 'vb6',
        name: 'VB6',
        load: getVb6ObjectModel,
        ownTypePrefixes: ['vb', 'vbrun'],
        allowedEnumLibraries: ['vb', 'vb6', 'vbrun'],
    },
    {
        id: 'scripting',
        name: 'Scripting',
        load: getScriptingObjectModel,
        ownTypePrefixes: ['scripting'],
        allowedEnumLibraries: ['scripting'],
    },
    {
        id: 'regexp',
        name: 'VBScript_RegExp',
        load: getRegExpObjectModel,
        ownTypePrefixes: ['vbscript_regexp_55', 'vbscript_regexp'],
        allowedEnumLibraries: ['vbscript_regexp_55', 'vbscript_regexp'],
    },
    {
        id: 'outlook',
        name: 'Outlook',
        load: getOutlookObjectModel,
        ownTypePrefixes: ['outlook'],
        allowedEnumLibraries: ['outlook'],
    },
];

const STATIC_LIBRARY_CACHE = new Map<string, ObjectBrowserLibrary>();
const MAX_DESCRIPTION_LENGTH = 280;
const UNION_TYPE_PREFIX = 'union:';

function compareNames(left: string, right: string): number {
    return (
        left.localeCompare(right, 'en', { sensitivity: 'base' }) ||
        left.localeCompare(right, 'en')
    );
}

function compareTypes(left: ObjectBrowserType, right: ObjectBrowserType): number {
    return compareNames(left.name, right.name) || compareNames(left.id, right.id);
}

function compareMembers(left: ObjectBrowserMember, right: ObjectBrowserMember): number {
    return (
        compareNames(left.name, right.name) ||
        compareNames(left.kind, right.kind) ||
        compareNames(left.signature, right.signature) ||
        (left.line ?? -1) - (right.line ?? -1)
    );
}

const HTML_ENTITY_REPLACEMENTS: Readonly<Record<string, string>> = {
    '&mdash;': ' - ',
    '&ndash;': '-',
    '&nbsp;': ' ',
    '&amp;': '&',
    '&lt;': '<',
    '&gt;': '>',
    '&quot;': '"',
    '&#39;': "'",
    '&apos;': "'",
};

function decodeHtmlEntities(text: string): string {
    return text.replace(
        /&(?:mdash|ndash|nbsp|amp|lt|gt|quot|#39|apos);/gi,
        (entity) => HTML_ENTITY_REPLACEMENTS[entity.toLowerCase()] ?? entity,
    );
}

function cleanDescription(raw: string | undefined): string | undefined {
    if (!raw) {
        return undefined;
    }
    const cleaned = decodeHtmlEntities(raw).replace(/\s+/g, ' ').trim();
    if (!cleaned) {
        return undefined;
    }
    if (cleaned.length <= MAX_DESCRIPTION_LENGTH) {
        return cleaned;
    }
    return `${cleaned.slice(0, MAX_DESCRIPTION_LENGTH - 3).trimEnd()}...`;
}

function extractPlainDocSummary(doc: VbaDoc | undefined): string | undefined {
    if (!doc) {
        return undefined;
    }
    return cleanDescription(doc.summary ?? doc.returns ?? doc.remarks);
}

function formatReadableType(rawType: string | undefined): string | undefined {
    if (!rawType) {
        return undefined;
    }
    const trimmed = rawType.trim();
    if (!trimmed) {
        return undefined;
    }
    if (trimmed.startsWith(UNION_TYPE_PREFIX)) {
        const members = trimmed
            .slice(UNION_TYPE_PREFIX.length)
            .split('|')
            .map((part) => bareTypeName(part.trim()))
            .filter(Boolean);
        return members.length > 0 ? members.join(' | ') : undefined;
    }
    return bareTypeName(trimmed);
}

function extractSignatureReturnType(signature: string): string | undefined {
    const match = /\)\s+As\s+(.+)$/i.exec(signature.trim());
    return match ? match[1].trim() : undefined;
}

function formatHostMemberSignature(
    member: HostMember,
    verifiedSignature: string | undefined,
    returnType: string | undefined,
): string {
    if (verifiedSignature) {
        const trimmed = verifiedSignature.trim();
        if (/^(?:Sub|Function|Property|Event|Const)\b/i.test(trimmed)) {
            return trimmed;
        }
        if (member.kind === 'property') {
            return `Property ${trimmed}`;
        }
        if (member.kind === 'event') {
            return `Event ${trimmed}`;
        }
        const hasReturn = /\)\s+As\s+\S/i.test(trimmed) || Boolean(returnType);
        const keyword = hasReturn ? 'Function' : 'Sub';
        if (returnType && !/\)\s+As\s+\S/i.test(trimmed)) {
            return `${keyword} ${trimmed} As ${returnType}`;
        }
        return `${keyword} ${trimmed}`;
    }

    if (member.kind === 'property') {
        return returnType ? `Property ${member.name} As ${returnType}` : `Property ${member.name}`;
    }
    if (member.kind === 'event') {
        const params = (member.doc?.params ?? [])
            .map((param) => (param.type ? `${param.name} As ${param.type}` : param.name))
            .join(', ');
        return `Event ${member.name}(${params})`;
    }
    return returnType ? `Function ${member.name}() As ${returnType}` : `Sub ${member.name}()`;
}

function formatHostMemberDetail(
    member: Pick<HostMember, 'kind' | 'access'>,
    returnType: string | undefined,
): string | undefined {
    const parts: string[] = [];
    if (returnType) {
        parts.push(`As ${returnType}`);
    }
    if (member.kind === 'property') {
        if (member.access === 'read-only') {
            parts.push(uiT('ui.webviews.objectBrowser.detail.readOnly'));
        } else if (member.access === 'write-only') {
            parts.push(uiT('ui.webviews.objectBrowser.detail.writeOnly'));
        }
    }
    return parts.length > 0 ? parts.join(' | ') : undefined;
}

function hostMemberToBrowserMember(
    member: HostMember,
    qualifiedType: string,
    model: HostObjectModel,
): ObjectBrowserMember {
    const verifiedSig =
        member.signature ?? model.memberSignatures?.[qualifiedType]?.[member.name.toLowerCase()];
    const rawReturn =
        member.declaredType ??
        member.returns ??
        (member.returnsAnyOf && member.returnsAnyOf.length > 0
            ? `${UNION_TYPE_PREFIX}${member.returnsAnyOf.join('|')}`
            : undefined) ??
        (verifiedSig ? extractSignatureReturnType(verifiedSig) : undefined);
    const returnType = formatReadableType(rawReturn);
    const signature = formatHostMemberSignature(member, verifiedSig, returnType);
    const detail = formatHostMemberDetail(member, returnType);
    const description = extractPlainDocSummary(member.doc);

    return {
        name: member.name,
        kind: member.kind,
        signature,
        ...(returnType ? { returnType } : {}),
        ...(detail ? { detail } : {}),
        ...(description ? { description } : {}),
        ...(member.access ? { access: member.access } : {}),
    };
}

function constantToBrowserMember(
    constant: Pick<HostConstant | VbaRuntimeConstant, 'name' | 'type' | 'value'> & {
        doc?: VbaDoc;
    },
    fallbackType?: string,
): ObjectBrowserMember {
    const typeName = constant.type ?? fallbackType;
    const valueText = constant.value !== undefined ? String(constant.value) : undefined;
    const typeClause = typeName ? ` As ${typeName}` : '';
    const valueClause = valueText !== undefined ? ` = ${valueText}` : '';
    const detail =
        valueText !== undefined ? `= ${valueText}` : typeName ? `As ${typeName}` : undefined;
    const description = extractPlainDocSummary(constant.doc);

    return {
        name: constant.name,
        kind: 'constant',
        signature: `Const ${constant.name}${typeClause}${valueClause}`,
        ...(typeName ? { returnType: typeName } : {}),
        ...(detail ? { detail } : {}),
        ...(description ? { description } : {}),
        ...(valueText !== undefined ? { value: valueText } : {}),
    };
}

function buildVbaRuntimeLibrary(): ObjectBrowserLibrary {
    const cacheKey = `${getActiveUiLanguage()}:vba`;
    const cached = STATIC_LIBRARY_CACHE.get(cacheKey);
    if (cached) {
        return cached;
    }

    const types: ObjectBrowserType[] = [];

    // Globals module: built-in VBA runtime functions, statements, and global runtime objects.
    const globalMembers: ObjectBrowserMember[] = [];
    for (const fn of VBA_RUNTIME_FUNCTIONS) {
        const kind: ObjectBrowserMemberKind = fn.kind === 'statement' ? 'sub' : 'function';
        const signature =
            fn.kind === 'function' ? `Function ${fn.signature}` : fn.signature;
        const description = cleanDescription(vbaRuntimeDescription(fn.name));
        const detail = fn.returns
            ? `As ${fn.returns}`
            : fn.kind === 'statement'
              ? uiT('ui.webviews.objectBrowser.detail.statement')
              : undefined;
        globalMembers.push({
            name: fn.name,
            kind,
            signature,
            ...(fn.returns ? { returnType: fn.returns } : {}),
            ...(detail ? { detail } : {}),
            ...(description ? { description } : {}),
        });
    }
    for (const obj of VBA_RUNTIME_OBJECTS) {
        const returnType = bareTypeName(obj.type);
        globalMembers.push({
            name: obj.name,
            kind: 'property',
            signature: `Property ${obj.name} As ${returnType}`,
            returnType,
            detail: `As ${returnType} | ${uiT('ui.webviews.objectBrowser.detail.readOnly')}`,
            access: 'read-only',
        });
    }
    globalMembers.sort(compareMembers);
    types.push({
        id: 'vba:Globals',
        name: 'Globals',
        qualifiedName: 'VBA.Globals',
        kind: 'module',
        description: uiT('ui.webviews.objectBrowser.vbaGlobalsDesc'),
        members: globalMembers,
    });

    // Built-in runtime object classes (Debug, Err, UserForms).
    for (const obj of VBA_RUNTIME_OBJECTS) {
        const members: ObjectBrowserMember[] = obj.members
            .map((member): ObjectBrowserMember => {
                const access: ObjectBrowserMember['access'] =
                    member.kind === 'property'
                        ? member.writable === false
                            ? 'read-only'
                            : 'read/write'
                        : undefined;
                const returnType = member.returns;
                const sigBase = member.signature ?? `${member.name}()`;
                const signature =
                    member.kind === 'property'
                        ? `Property ${sigBase}`
                        : /\)\s+As\s+\S/i.test(sigBase)
                          ? `Function ${sigBase}`
                          : `Sub ${sigBase}`;
                const detail = formatHostMemberDetail({ kind: member.kind, access }, returnType);
                return {
                    name: member.name,
                    kind: member.kind,
                    signature,
                    ...(returnType ? { returnType } : {}),
                    ...(detail ? { detail } : {}),
                    ...(access ? { access } : {}),
                };
            })
            .sort(compareMembers);

        types.push({
            id: `vba:class:${obj.name}`,
            name: obj.name,
            qualifiedName: obj.type,
            kind: 'class',
            description: uiT('ui.webviews.objectBrowser.vbaRuntimeObjectDesc', { type: obj.type }),
            members,
        });
    }

    // Group VBA constants into constant modules (Constants, ColorConstants, ...) and Vb* enums.
    const moduleBuckets = new Map<string, VbaRuntimeConstant[]>();
    const enumBuckets = new Map<string, VbaRuntimeConstant[]>();
    for (const constant of VBA_RUNTIME_CONSTANTS) {
        if (constant.module) {
            const bucket = moduleBuckets.get(constant.module) ?? [];
            bucket.push(constant);
            moduleBuckets.set(constant.module, bucket);
            continue;
        }
        if (constant.type) {
            const canonicalEnum = resolveVbaLibraryEnum(constant.type);
            if (canonicalEnum) {
                const bucket = enumBuckets.get(canonicalEnum) ?? [];
                bucket.push(constant);
                enumBuckets.set(canonicalEnum, bucket);
            }
        }
    }

    for (const [moduleName, constants] of moduleBuckets) {
        const members = constants
            .map((constant) => constantToBrowserMember(constant))
            .sort(compareMembers);
        types.push({
            id: `vba:module:${moduleName}`,
            name: moduleName,
            qualifiedName: `VBA.${moduleName}`,
            kind: 'module',
            description: uiT('ui.webviews.objectBrowser.vbaConstantsDesc', { moduleName }),
            members,
        });
    }

    for (const [enumName, constants] of enumBuckets) {
        const members = constants
            .map((constant) => constantToBrowserMember(constant, enumName))
            .sort(compareMembers);
        types.push({
            id: `vba:enum:${enumName}`,
            name: enumName,
            qualifiedName: `VBA.${enumName}`,
            kind: 'enum',
            description: uiT('ui.webviews.objectBrowser.vbaEnumDesc', { enumName }),
            members,
        });
    }

    types.sort(compareTypes);
    const library: ObjectBrowserLibrary = {
        id: 'vba',
        name: 'VBA',
        description: uiT('ui.webviews.objectBrowser.vbaLibraryDesc'),
        types,
    };
    STATIC_LIBRARY_CACHE.set(cacheKey, library);
    return library;
}

function hasAllowedPrefix(qualified: string, allowedPrefixes: readonly string[]): boolean {
    const dot = qualified.indexOf('.');
    if (dot < 0) {
        return true;
    }
    const prefix = qualified.slice(0, dot).toLowerCase();
    return allowedPrefixes.includes(prefix);
}

function buildHostGlobalsType(
    descriptor: HostLibraryDescriptor,
    model: HostObjectModel,
): ObjectBrowserType | undefined {
    const byLower = new Map<string, ObjectBrowserMember>();

    for (const [globalName, qualifiedType] of Object.entries(model.globals)) {
        const lower = globalName.toLowerCase();
        if (byLower.has(lower)) {
            continue;
        }
        const returnType = formatReadableType(qualifiedType) ?? 'Object';
        byLower.set(lower, {
            name: globalName,
            kind: 'property',
            signature: `Property ${globalName} As ${returnType}`,
            returnType,
            detail: `As ${returnType} | ${uiT('ui.webviews.objectBrowser.detail.readOnly')}`,
            access: 'read-only',
        });
    }

    if (model.globalType && model.types[model.globalType]) {
        const globalHostType = model.types[model.globalType];
        for (const member of globalHostType.members) {
            if (member.hidden || member.name.startsWith('_') || member.kind === 'event') {
                continue;
            }
            const lower = member.name.toLowerCase();
            if (byLower.has(lower)) {
                continue;
            }
            byLower.set(lower, hostMemberToBrowserMember(member, model.globalType, model));
        }
    }

    if (byLower.size === 0) {
        return undefined;
    }

    return {
        id: `${descriptor.id}:Globals`,
        name: 'Globals',
        qualifiedName: `${descriptor.name}.Globals`,
        kind: 'module',
        description: uiT('ui.webviews.objectBrowser.hostGlobalsDesc', { host: descriptor.name }),
        members: [...byLower.values()].sort(compareMembers),
    };
}

function buildHostLibrary(descriptor: HostLibraryDescriptor): ObjectBrowserLibrary {
    const cacheKey = `${getActiveUiLanguage()}:${descriptor.id}`;
    const cached = STATIC_LIBRARY_CACHE.get(cacheKey);
    if (cached) {
        return cached;
    }

    const model = descriptor.load();
    const types: ObjectBrowserType[] = [];

    const globalsType = buildHostGlobalsType(descriptor, model);
    if (globalsType) {
        types.push(globalsType);
    }

    // Host object/class types belonging to this library (shared Office.* types are excluded
    // from host copies to avoid 4x duplication across Excel, Word, PowerPoint, and Access).
    for (const [qualified, hostType] of Object.entries(model.types) as Array<[string, HostType]>) {
        if (!hasAllowedPrefix(qualified, descriptor.ownTypePrefixes)) {
            continue;
        }
        // Skip the hidden Global interface when already projected into Globals.
        if (
            globalsType &&
            qualified === model.globalType &&
            hostType.displayName.toLowerCase() === 'global'
        ) {
            continue;
        }
        const members = hostType.members
            .filter((member) => !member.hidden)
            .map((member) => hostMemberToBrowserMember(member, qualified, model))
            .sort(compareMembers);
        const description = extractPlainDocSummary(hostType.doc);
        types.push({
            id: `${descriptor.id}:type:${qualified}`,
            name: hostType.displayName,
            qualifiedName: qualified,
            kind: 'class',
            ...(description ? { description } : {}),
            members,
        });
    }

    // Group non-hidden constants by lowercased enum name.
    const constantsByEnum = new Map<string, HostConstant[]>();
    for (const constant of Object.values(model.constants ?? {})) {
        if (constant.hidden || !constant.type) {
            continue;
        }
        const lowerEnum = constant.type.toLowerCase();
        const bucket = constantsByEnum.get(lowerEnum) ?? [];
        bucket.push(constant);
        constantsByEnum.set(lowerEnum, bucket);
    }

    for (const enumEntry of Object.values(model.enums ?? {})) {
        if (
            enumEntry.library &&
            !descriptor.allowedEnumLibraries.includes(enumEntry.library.toLowerCase())
        ) {
            continue;
        }
        const enumConstants = constantsByEnum.get(enumEntry.displayName.toLowerCase()) ?? [];
        const members = enumConstants
            .map((constant) => constantToBrowserMember(constant, enumEntry.displayName))
            .sort(compareMembers);
        const description = extractPlainDocSummary(enumEntry.doc);
        const enumLibrary = enumEntry.library ?? descriptor.name;
        types.push({
            id: `${descriptor.id}:enum:${enumEntry.displayName}`,
            name: enumEntry.displayName,
            qualifiedName: `${enumLibrary}.${enumEntry.displayName}`,
            kind: 'enum',
            ...(description ? { description } : {}),
            members,
        });
    }

    types.sort(compareTypes);
    const library: ObjectBrowserLibrary = {
        id: descriptor.id,
        name: descriptor.name,
        description: cleanDescription(model.source),
        types,
    };
    STATIC_LIBRARY_CACHE.set(cacheKey, library);
    return library;
}

function normalizeProjectVisibility(
    kind: VbaSymbol['kind'],
    visibility: SymbolVisibility | undefined,
): 'Public' | 'Private' | 'Friend' {
    if (visibility === 'Private' || visibility === 'Dim') {
        return 'Private';
    }
    if (visibility === 'Friend') {
        return 'Friend';
    }
    if (visibility === 'Public' || visibility === 'Global') {
        return 'Public';
    }
    return kind === 'constant' || kind === 'moduleVariable' ? 'Private' : 'Public';
}

function formatProjectTypeClause(
    asType: string | undefined,
    isArray: boolean | undefined,
    arrayBounds?: string,
    fixedLength?: string,
    isAutoInstantiated?: boolean,
): string | undefined {
    if (asType) {
        const newPrefix = isAutoInstantiated ? 'New ' : '';
        const fixedSuffix = fixedLength ? ` * ${fixedLength}` : '';
        const hasParens = /\(\s*\)\s*$/.test(asType);
        const arraySuffix = isArray && !hasParens ? (arrayBounds ? `(${arrayBounds})` : '()') : '';
        return `As ${newPrefix}${asType}${arraySuffix}${fixedSuffix}`;
    }
    if (isArray) {
        return arrayBounds ? `(${arrayBounds})` : '()';
    }
    return undefined;
}

function formatProjectReturnType(
    asType: string | undefined,
    isArray: boolean | undefined,
    arrayBounds?: string,
): string | undefined {
    if (!asType) {
        return undefined;
    }
    if (isArray && !/\(\s*\)\s*$/.test(asType)) {
        return arrayBounds ? `${asType}(${arrayBounds})` : `${asType}()`;
    }
    return asType;
}

function projectModuleTypeKind(moduleKind: ModuleSymbolKind): ObjectBrowserTypeKind {
    switch (moduleKind) {
        case 'class':
            return 'class';
        case 'document':
            return 'document';
        case 'userform':
            return 'userform';
        default:
            return 'module';
    }
}

function formatProjectMember(
    symbol: VbaSymbol,
    moduleName: string,
    lineStarts: readonly number[],
): ObjectBrowserMember | undefined {
    const line = lineIndexOf(lineStarts, symbol.nameSpan.start);
    const visibility = normalizeProjectVisibility(symbol.kind, symbol.visibility);
    const description = extractPlainDocSummary(symbol.doc);

    switch (symbol.kind) {
        case 'sub':
        case 'function': {
            const procSig = procedureSignatureFromSymbol(symbol);
            const sigBody = procSig
                ? procedureSignatureLabel(procSig, { includePassing: true })
                : `${symbol.name}()`;
            const keyword = symbol.kind === 'function' ? 'Function' : 'Sub';
            const returnType =
                symbol.kind === 'function'
                    ? formatProjectReturnType(symbol.asType, symbol.isArray)
                    : undefined;
            const detail = returnType ? `As ${returnType}` : visibility;
            return {
                name: symbol.name,
                kind: symbol.kind,
                signature: `${visibility} ${keyword} ${sigBody}`,
                ...(returnType ? { returnType } : {}),
                detail,
                ...(description ? { description } : {}),
                visibility,
                moduleName,
                line,
            };
        }

        case 'propertyGet':
        case 'propertyLet':
        case 'propertySet': {
            const params = procedureParamsFromSymbol(symbol, { includePassing: true })
                .map((param) => formatProcedureParamLabel(param, { includePassing: true }))
                .join(', ');
            const propKeyword =
                symbol.kind === 'propertyGet'
                    ? 'Property Get'
                    : symbol.kind === 'propertyLet'
                      ? 'Property Let'
                      : 'Property Set';
            const returnType =
                symbol.kind === 'propertyGet'
                    ? formatProjectReturnType(symbol.asType, symbol.isArray)
                    : undefined;
            const returnsClause = returnType ? ` As ${returnType}` : '';
            const detail = returnType ? `${propKeyword} | As ${returnType}` : propKeyword;
            const access: ObjectBrowserMember['access'] =
                symbol.kind === 'propertyGet' ? 'read-only' : 'write-only';
            return {
                name: symbol.name,
                kind: 'property',
                signature: `${visibility} ${propKeyword} ${symbol.name}(${params})${returnsClause}`,
                ...(returnType ? { returnType } : {}),
                detail,
                ...(description ? { description } : {}),
                visibility,
                moduleName,
                line,
                access,
            };
        }

        case 'event': {
            const params = procedureParamsFromSymbol(symbol, { includePassing: true })
                .map((param) => formatProcedureParamLabel(param, { includePassing: true }))
                .join(', ');
            return {
                name: symbol.name,
                kind: 'event',
                signature: `${visibility} Event ${symbol.name}(${params})`,
                detail: `${visibility} Event`,
                ...(description ? { description } : {}),
                visibility,
                moduleName,
                line,
            };
        }

        case 'declare': {
            const procSig = procedureSignatureFromSymbol(symbol);
            const declBody = procSig
                ? procedureDeclarationSignature(procSig, { includePassing: true })
                : `Declare ${symbol.declareKind ?? 'Sub'} ${symbol.name}()`;
            const returnType =
                symbol.declareKind === 'Function'
                    ? formatProjectReturnType(symbol.asType, symbol.isArray)
                    : undefined;
            const detail = returnType
                ? `Declare | As ${returnType}`
                : symbol.libName
                  ? `Lib "${symbol.libName}"`
                  : 'Declare';
            return {
                name: symbol.name,
                kind: 'declare',
                signature: `${visibility} ${declBody}`,
                ...(returnType ? { returnType } : {}),
                detail,
                ...(description ? { description } : {}),
                visibility,
                moduleName,
                line,
            };
        }

        case 'constant': {
            const valueText = symbol.defaultRaw?.trim();
            const typeClause = symbol.asType ? ` As ${symbol.asType}` : '';
            const valueClause = valueText ? ` = ${valueText}` : '';
            const detail = valueText
                ? `= ${valueText}`
                : symbol.asType
                  ? `As ${symbol.asType}`
                  : `${visibility} Const`;
            return {
                name: symbol.name,
                kind: 'constant',
                signature: `${visibility} Const ${symbol.name}${typeClause}${valueClause}`,
                ...(symbol.asType ? { returnType: symbol.asType } : {}),
                detail,
                ...(description ? { description } : {}),
                visibility,
                moduleName,
                line,
                ...(valueText ? { value: valueText } : {}),
            };
        }

        case 'moduleVariable': {
            const namePart = symbol.isArray
                ? `${symbol.name}(${symbol.arrayBounds ?? ''})`
                : symbol.name;
            const typeClause = formatProjectTypeClause(
                symbol.asType,
                false,
                undefined,
                symbol.fixedLength,
                symbol.isAutoInstantiated,
            );
            const returnType = formatProjectReturnType(
                symbol.asType,
                symbol.isArray,
                symbol.arrayBounds,
            );
            const detail = returnType ? `As ${returnType}` : visibility;
            return {
                name: symbol.name,
                kind: 'variable',
                signature: typeClause
                    ? `${visibility} ${namePart} ${typeClause}`
                    : `${visibility} ${namePart}`,
                ...(returnType ? { returnType } : {}),
                detail,
                ...(description ? { description } : {}),
                visibility,
                moduleName,
                line,
            };
        }

        default:
            return undefined;
    }
}

function buildProjectLibrary(
    projectLabel: string | undefined,
    modules: readonly ObjectBrowserProjectModuleInput[],
): ObjectBrowserLibrary {
    const types: ObjectBrowserType[] = [];

    for (const mod of modules) {
        const moduleName = mod.name;
        const moduleKind: ModuleSymbolKind = mod.kind ?? 'standard';
        const symbols = buildModuleSymbols(moduleName, moduleKind, mod.source);
        const lineStarts = lineStartOffsets(mod.source);

        const moduleMembers: ObjectBrowserMember[] = [];
        for (const child of symbols.root.children ?? []) {
            if (child.kind === 'enum') {
                const enumLine = lineIndexOf(lineStarts, child.nameSpan.start);
                const enumVisibility = normalizeProjectVisibility('enum', child.visibility);
                const enumDescription = extractPlainDocSummary(child.doc);
                const enumMembers: ObjectBrowserMember[] = (child.children ?? [])
                    .filter((item) => item.kind === 'enumMember')
                    .map((item): ObjectBrowserMember => {
                        const valueText = item.defaultRaw?.trim();
                        const itemLine = lineIndexOf(lineStarts, item.nameSpan.start);
                        const itemDesc = extractPlainDocSummary(item.doc);
                        return {
                            name: item.name,
                            kind: 'constant',
                            signature: valueText
                                ? `Const ${item.name} As ${child.name} = ${valueText}`
                                : `Const ${item.name} As ${child.name}`,
                            returnType: child.name,
                            detail: valueText ? `= ${valueText}` : `As ${child.name}`,
                            ...(itemDesc ? { description: itemDesc } : {}),
                            visibility: enumVisibility,
                            moduleName,
                            line: itemLine,
                            ...(valueText ? { value: valueText } : {}),
                        };
                    })
                    .sort(compareMembers);

                types.push({
                    id: `project:enum:${moduleName}.${child.name}`,
                    name: child.name,
                    qualifiedName: `${moduleName}.${child.name}`,
                    kind: 'enum',
                    ...(enumDescription ? { description: enumDescription } : {}),
                    visibility: enumVisibility,
                    moduleName,
                    line: enumLine,
                    members: enumMembers,
                });
                continue;
            }

            if (child.kind === 'type') {
                const typeLine = lineIndexOf(lineStarts, child.nameSpan.start);
                const typeVisibility = normalizeProjectVisibility('type', child.visibility);
                const typeDescription = extractPlainDocSummary(child.doc);
                const fields: ObjectBrowserMember[] = (child.children ?? [])
                    .filter((item) => item.kind === 'typeField')
                    .map((item): ObjectBrowserMember => {
                        const fieldLine = lineIndexOf(lineStarts, item.nameSpan.start);
                        const fieldNamePart = item.isArray
                            ? `${item.name}(${item.arrayBounds ?? ''})`
                            : item.name;
                        const fieldTypeClause = formatProjectTypeClause(
                            item.asType,
                            false,
                            undefined,
                            item.fixedLength,
                        );
                        const returnType = formatProjectReturnType(
                            item.asType,
                            item.isArray,
                            item.arrayBounds,
                        );
                        const fieldDesc = extractPlainDocSummary(item.doc);
                        return {
                            name: item.name,
                            kind: 'field',
                            signature: fieldTypeClause
                                ? `${fieldNamePart} ${fieldTypeClause}`
                                : fieldNamePart,
                            ...(returnType ? { returnType } : {}),
                            ...(returnType ? { detail: `As ${returnType}` } : {}),
                            ...(fieldDesc ? { description: fieldDesc } : {}),
                            visibility: typeVisibility,
                            moduleName,
                            line: fieldLine,
                        };
                    })
                    .sort(compareMembers);

                types.push({
                    id: `project:type:${moduleName}.${child.name}`,
                    name: child.name,
                    qualifiedName: `${moduleName}.${child.name}`,
                    kind: 'type',
                    ...(typeDescription ? { description: typeDescription } : {}),
                    visibility: typeVisibility,
                    moduleName,
                    line: typeLine,
                    members: fields,
                });
                continue;
            }

            const member = formatProjectMember(child, moduleName, lineStarts);
            if (member) {
                moduleMembers.push(member);
            }
        }

        moduleMembers.sort(compareMembers);
        const modDesc = extractPlainDocSummary(symbols.root.doc);
        types.push({
            id: `project:module:${moduleName}`,
            name: moduleName,
            kind: projectModuleTypeKind(moduleKind),
            ...(modDesc ? { description: modDesc } : {}),
            moduleName,
            line: 0,
            members: moduleMembers,
        });
    }

    types.sort(compareTypes);
    const name = projectLabel?.trim() || uiT('ui.webviews.objectBrowser.activeProjectName');
    return {
        id: 'project',
        name,
        description: modules.length === 1
            ? uiT('ui.webviews.objectBrowser.activeProjectDescOne')
            : uiT('ui.webviews.objectBrowser.activeProjectDescMany', { count: modules.length }),
        isProject: true,
        types,
    };
}

function normalizeHostLibraryId(projectHost: string | undefined): string | undefined {
    if (!projectHost) {
        return undefined;
    }
    const token = projectHost.trim().toLowerCase();
    if (!token) {
        return undefined;
    }
    if (token === 'vbscript_regexp' || token === 'vbscript_regexp_55') {
        return 'regexp';
    }
    if (token === 'vb') {
        return 'vb6';
    }
    return token;
}

/**
 * Chooses the default library ID for the Object Browser: the active project
 * when present, else the host library matching `projectHost`, else `'excel'`.
 */
export function defaultObjectBrowserLibraryId(
    model: Pick<ObjectBrowserModel, 'libraries' | 'projectHost'>,
    projectHost?: string,
): string {
    const projectLibrary = model.libraries.find((lib) => lib.isProject || lib.id === 'project');
    if (projectLibrary) {
        return projectLibrary.id;
    }
    const hostId = normalizeHostLibraryId(projectHost ?? model.projectHost);
    if (hostId && model.libraries.some((lib) => lib.id === hostId)) {
        return hostId;
    }
    if (model.libraries.some((lib) => lib.id === 'excel')) {
        return 'excel';
    }
    return model.libraries[0]?.id ?? 'excel';
}

/**
 * Builds the deterministic Object Browser model spanning the active VBA project
 * (when modules are supplied), the VBA runtime library, and all bundled Office
 * and reference object libraries. Static libraries are built lazily on first
 * request and cached for subsequent refreshes.
 */
export function buildObjectBrowserModel(
    input: BuildObjectBrowserModelInput = {},
): ObjectBrowserModel {
    const libraries: ObjectBrowserLibrary[] = [];
    const normalizedHost = normalizeHostLibraryId(input.projectHost);

    if (input.modules && input.modules.length > 0) {
        libraries.push(buildProjectLibrary(input.projectLabel, input.modules));
    }

    libraries.push(buildVbaRuntimeLibrary());
    for (const descriptor of HOST_LIBRARY_DESCRIPTORS) {
        libraries.push(buildHostLibrary(descriptor));
    }

    const partial: Pick<ObjectBrowserModel, 'libraries' | 'projectHost'> = {
        libraries,
        projectHost: normalizedHost,
    };

    return {
        ...(input.projectLabel?.trim() ? { projectLabel: input.projectLabel.trim() } : {}),
        ...(normalizedHost ? { projectHost: normalizedHost } : {}),
        defaultLibraryId: defaultObjectBrowserLibraryId(partial, normalizedHost),
        libraries,
    };
}
