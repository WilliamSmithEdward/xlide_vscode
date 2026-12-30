// Cached member surfaces for VBA library qualifiers (`VBA.`, `Strings.`,
// `DateTime.`, `Interaction.`, ...) and host/referenced type libraries
// (`Excel.`, `Word.`, `PowerPoint.`, `Access.`, `Office.`, `MSForms.`).
//
// Surfaces built here intentionally keep `exhaustive: false` so diagnostic
// validation of library member names remains owned by `vbaLibraryMembers.ts`
// without duplicate `member-not-found` diagnostics.

import { getExcelObjectModel, type HostObjectModel } from '../host/excelObjectModel';
import { derivedConstantDoc } from '../host/hostMemberDocs';
import {
	bareTypeName,
	getHostConstants,
	getHostEnums,
	getHostGlobalMembers,
	getHostGlobals,
	hostDisplayName,
	resolveHostEnum,
} from '../host/hostModel';
import { VBA_LIBRARY_CONTAINERS } from '../runtime/vbaLibraryNames';
import {
	VBA_LIBRARY_CONSTANT_MODULES,
	VBA_LIBRARY_ENUMS,
	VBA_LIBRARY_FUNCTION_MODULES,
	VBA_RUNTIME_CONSTANTS,
	VBA_RUNTIME_FUNCTIONS,
	VBA_RUNTIME_OBJECTS,
} from '../runtime/vbaRuntime';
import { vbaRuntimeDescription } from '../runtime/vbaRuntimeDocs';
import {
	HOST_ENUM_PREFIX,
	VBA_LIBRARY_PREFIX,
	type CompletionMemberSource,
	type MemberSurface,
} from './memberAccessTypes';
import { hostLibraryNames } from './typeCompletion';

let cachedVbaRootSurface: MemberSurface | undefined;
const cachedVbaModuleSurfaces = new Map<string, MemberSurface>();
const cachedHostLibrarySurfaces = new WeakMap<HostObjectModel, Map<string, MemberSurface>>();

function runtimeFunctionMember(fn: (typeof VBA_RUNTIME_FUNCTIONS)[number]): CompletionMemberSource {
	const summary = vbaRuntimeDescription(fn.name);
	return {
		name: fn.name,
		kind: 'method',
		signature: fn.signature,
		declaredType: fn.returns,
		...(summary ? { doc: { summary, params: [], source: 'external' as const } } : {}),
	};
}

function runtimeObjectMember(obj: (typeof VBA_RUNTIME_OBJECTS)[number]): CompletionMemberSource {
	return {
		name: obj.name,
		kind: 'property',
		returns: obj.type,
		declaredType: bareTypeName(obj.type),
		access: 'read-only',
	};
}

function runtimeConstantMember(constant: (typeof VBA_RUNTIME_CONSTANTS)[number]): CompletionMemberSource {
	return {
		name: constant.name,
		kind: 'property',
		symbolKind: 'constant',
		declaredType: constant.type ?? 'Variant',
		access: 'read-only',
	};
}

/** Member surface for the root `VBA.` library qualifier. */
export function vbaRootMemberSurface(): MemberSurface {
	if (cachedVbaRootSurface) {
		return cachedVbaRootSurface;
	}
	const members: CompletionMemberSource[] = [];
	const seen = new Set<string>();
	const add = (member: CompletionMemberSource): void => {
		const key = member.name.toLowerCase();
		if (seen.has(key)) {
			return;
		}
		seen.add(key);
		members.push(member);
	};

	for (const obj of VBA_RUNTIME_OBJECTS) {
		add(runtimeObjectMember(obj));
	}
	for (const modName of [...VBA_LIBRARY_FUNCTION_MODULES, ...VBA_LIBRARY_CONSTANT_MODULES]) {
		add({
			name: modName,
			kind: 'property',
			symbolKind: 'module',
			returns: `${VBA_LIBRARY_PREFIX}${modName}`,
			declaredType: modName,
			access: 'read-only',
		});
	}
	for (const enumName of VBA_LIBRARY_ENUMS) {
		add({
			name: enumName,
			kind: 'property',
			symbolKind: 'enum',
			returns: `${VBA_LIBRARY_PREFIX}${enumName}`,
			declaredType: enumName,
			access: 'read-only',
		});
	}
	for (const fn of VBA_RUNTIME_FUNCTIONS) {
		add(runtimeFunctionMember(fn));
	}
	for (const constant of VBA_RUNTIME_CONSTANTS) {
		add(runtimeConstantMember(constant));
	}

	cachedVbaRootSurface = {
		owner: 'VBA',
		members,
		exhaustive: false,
	};
	return cachedVbaRootSurface;
}

/** Member surface for a VBA function module qualifier such as `Strings.` or `DateTime.`. */
export function vbaFunctionModuleSurface(moduleName: string): MemberSurface | undefined {
	const key = moduleName.toLowerCase();
	const cached = cachedVbaModuleSurfaces.get(key);
	if (cached) {
		return cached;
	}
	const allowed = VBA_LIBRARY_CONTAINERS.get(key);
	if (!allowed) {
		return undefined;
	}
	const members: CompletionMemberSource[] = [];
	const seen = new Set<string>();
	const add = (member: CompletionMemberSource): void => {
		const lower = member.name.toLowerCase();
		if (!allowed.has(lower) || seen.has(lower)) {
			return;
		}
		seen.add(lower);
		members.push(member);
	};

	for (const obj of VBA_RUNTIME_OBJECTS) {
		add(runtimeObjectMember(obj));
	}
	for (const fn of VBA_RUNTIME_FUNCTIONS) {
		add(runtimeFunctionMember(fn));
	}
	for (const constant of VBA_RUNTIME_CONSTANTS) {
		add(runtimeConstantMember(constant));
	}
	if (members.length === 0) {
		return undefined;
	}
	const surface: MemberSurface = {
		owner: moduleName,
		members,
		exhaustive: false,
	};
	cachedVbaModuleSurfaces.set(key, surface);
	return surface;
}

/** Resolves a host or referenced library name (`Excel`, `Word`, `Office`, `MSForms`, ...) canonically. */
export function resolveHostLibraryName(
	name: string,
	model?: HostObjectModel,
): string | undefined {
	const lower = name.toLowerCase();
	const effective = model ?? getExcelObjectModel();
	return hostLibraryNames(effective).find((lib) => lib.toLowerCase() === lower);
}

/** Member surface for a host or referenced library qualifier (`Excel.`, `Office.`, `Word.`, ...). */
export function hostLibraryMemberSurface(
	libraryName: string,
	model?: HostObjectModel,
): MemberSurface | undefined {
	const effective = model ?? getExcelObjectModel();
	const lower = libraryName.toLowerCase();
	let byLibrary = cachedHostLibrarySurfaces.get(effective);
	if (!byLibrary) {
		byLibrary = new Map();
		cachedHostLibrarySurfaces.set(effective, byLibrary);
	}
	const cached = byLibrary.get(lower);
	if (cached) {
		return cached;
	}
	const canonical = resolveHostLibraryName(libraryName, effective);
	if (!canonical) {
		return undefined;
	}
	const hostName = hostDisplayName(effective);
	const isOwnHost = canonical.toLowerCase() === hostName.toLowerCase();
	const members: CompletionMemberSource[] = [];
	const seen = new Set<string>();
	const add = (member: CompletionMemberSource): void => {
		const key = member.name.toLowerCase();
		if (seen.has(key)) {
			return;
		}
		seen.add(key);
		members.push(member);
	};

	if (isOwnHost) {
		for (const global of getHostGlobals(effective)) {
			add({
				name: global.name,
				kind: 'property',
				returns: global.type,
				declaredType: bareTypeName(global.type),
				access: 'read-only',
			});
		}
		for (const member of getHostGlobalMembers(effective)) {
			if (member.hidden) {
				continue;
			}
			add(member);
		}
	}

	const libraryEnums = new Set<string>();
	for (const entry of getHostEnums(effective)) {
		const enumLib = (entry.library ?? hostName).toLowerCase();
		if (enumLib !== lower) {
			continue;
		}
		libraryEnums.add(entry.displayName.toLowerCase());
		add({
			name: entry.displayName,
			kind: 'property',
			symbolKind: 'enum',
			returns: `${HOST_ENUM_PREFIX}${entry.displayName}`,
			declaredType: entry.displayName,
			access: 'read-only',
			doc: entry.doc,
		});
	}

	for (const constant of getHostConstants(effective)) {
		if (constant.hidden || !constant.type) {
			continue;
		}
		if (!libraryEnums.has(constant.type.toLowerCase())) {
			continue;
		}
		const enumEntry = resolveHostEnum(constant.type, effective);
		add({
			name: constant.name,
			kind: 'property',
			symbolKind: 'constant',
			declaredType: constant.type,
			access: 'read-only',
			doc: constant.doc ?? derivedConstantDoc(constant, enumEntry),
		});
	}

	if (members.length === 0) {
		return undefined;
	}
	const surface: MemberSurface = {
		owner: canonical,
		members,
		exhaustive: false,
	};
	byLibrary.set(lower, surface);
	return surface;
}
