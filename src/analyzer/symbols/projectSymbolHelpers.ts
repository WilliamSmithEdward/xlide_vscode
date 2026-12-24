import {
	enumMemberRawExpression,
} from '../constants/integerConstantExpression';
import {
	isBareCallableKind,
	isProcedureKind,
	qualifiedProcedureKey,
	type ModuleSymbolKind,
	type ModuleSymbols,
	type VbaProcedureSignature,
	type VbaProjectTypeKind,
	type VbaProjectTypeName,
	type VbaSymbol,
	procedureSignatureFromSymbol,
	procedureSignatureWithDefTypes,
} from './symbolModel';
import type { BareIdentifierResolution } from './nameResolution';
import type { ReferenceScope, ShadowedSpan } from './projectIndex';
import { tokenizeCached } from '../lexer/tokenize';
import { identifierWords } from '../lexer/tokenHelpers';

interface ModuleLevelBinding {
	symbol: VbaSymbol;
	exported: boolean;
}

/**
 * A top-level symbol is "exported" for cross-module lookup when it is explicitly
 * Public/Global, or when it is an unmodified procedure in a standard module
 * (procedures default to Public there - MS-VBAL 5.3.1.1). Dim/Private/Friend/
 * Static and unmodified module variables/consts stay module-private.
 */
export function isExported(symbol: VbaSymbol, moduleKind?: ModuleSymbolKind): boolean {
	if (symbol.visibility === 'Public' || symbol.visibility === 'Global') {
		return true;
	}
	if (symbol.visibility) {
		return false;
	}
	// A Declare with no scope keyword is Public in a standard module, as a Sub
	// is (issue #423, measured in Excel 16.0).
	return moduleKind === 'standard' && (isProcedureKind(symbol.kind) || symbol.kind === 'declare');
}

export function addProcedureSignature(
	signatures: Map<string, VbaProcedureSignature[]>,
	key: string,
	sig: VbaProcedureSignature,
): void {
	const existing = signatures.get(key);
	if (existing) {
		existing.push(sig);
	} else {
		signatures.set(key, [sig]);
	}
}

/**
 * Reads `Attribute VB_PredeclaredId` out of a module's own text, which only a
 * standalone export carries. Present and True is a default instance; present
 * and anything else is none. ABSENT returns undefined - a module whose header
 * was stripped has an unknown answer, not a negative one.
 */
export function predeclaredIdFromSource(source: string): boolean | undefined {
	const match = /^\s*Attribute\s+VB_PredeclaredId\s*=\s*([^\r\n]*)/im.exec(source);
	if (!match) {
		return undefined;
	}
	return /^True$/i.test(match[1].trim());
}

export function moduleKindAsTypeName(kind: ModuleSymbolKind): VbaProjectTypeKind | undefined {
	switch (kind) {
		case 'class':
			return 'class';
		case 'document':
			return 'document';
		case 'userform':
			return 'userform';
		default:
			return undefined;
	}
}

export function projectTypeKind(symbol: VbaSymbol): VbaProjectTypeKind | undefined {
	switch (symbol.kind) {
		case 'enum':
			return 'enum';
		case 'type':
			return 'userType';
		default:
			return undefined;
	}
}

export function isTypeExported(symbol: VbaSymbol): boolean {
	return symbol.visibility !== 'Private';
}

/**
 * VBA's shadowing rule between modules: a type name the asking module declares
 * itself hides every declaration of that name elsewhere in the project,
 * whatever either one's visibility is.
 *
 * Measured in the VBE (oracle case `private_type_shadows_public_type_compile`):
 * a class with `Private Type JsonTextBuilder` compiles beside a standard
 * module exporting `Public Type JsonTextBuilder`, and inside the class the
 * name means the private one. Two libraries that each define a type of the
 * same name - one privately - are an ordinary way to end up here, and XLIDE
 * called it ambiguous in the module that had settled it.
 *
 * Only names the asking module declares are narrowed. A name that two OTHER
 * modules both export stays duplicated, because that one IS the compile error:
 * oracle case `two_public_types_same_name_third_module_compile` measures the
 * VBE refusing it with "Ambiguous name detected".
 */
export function shadowedByOwnModule(
	visible: readonly VbaProjectTypeName[],
	currentModuleLower: string,
): VbaProjectTypeName[] {
	const own = new Set<string>();
	for (const typeName of visible) {
		if (typeName.moduleName?.toLowerCase() === currentModuleLower) {
			own.add(typeName.name.toLowerCase());
		}
	}
	if (own.size === 0) {
		return visible.slice();
	}
	return visible.filter(
		(typeName) =>
			!own.has(typeName.name.toLowerCase())
			|| typeName.moduleName?.toLowerCase() === currentModuleLower,
	);
}

export function isEnumMemberExported(
	enumSymbol: VbaSymbol,
	_moduleKind?: ModuleSymbolKind,
): boolean {
	// An unmodified Enum defaults to Public in every module kind (MS-VBAL 5.2.3.4).
	return isTypeExported(enumSymbol);
}

export function moduleRawIntegerConstantExpressions(mod: ModuleSymbols): Map<string, string | undefined> {
	const out = new Map<string, string | undefined>();
	const seen = new Set<string>();
	const add = (name: string, raw: string | undefined): void => {
		const key = name.toLowerCase();
		if (seen.has(key)) {
			out.set(key, undefined);
			out.set(`${mod.moduleName.toLowerCase()}.${key}`, undefined);
			return;
		}
		seen.add(key);
		out.set(key, raw);
		out.set(`${mod.moduleName.toLowerCase()}.${key}`, raw);
	};
	for (const symbol of mod.root.children ?? []) {
		if (symbol.kind === 'constant') {
			add(symbol.name, symbol.defaultRaw);
			continue;
		}
		if (symbol.kind === 'enum') {
			let previousName: string | undefined;
			for (const member of symbol.children ?? []) {
				add(member.name, enumMemberRawExpression(member.defaultRaw, previousName));
				previousName = member.name;
			}
		}
	}
	return out;
}

export function moduleImplements(source: string): string[] {
	const out: string[] = [];
	const seen = new Set<string>();
	for (const line of source.split(/\r?\n/)) {
		// \p{L}: a Cyrillic or Thai interface name was invisible here, so the
		// class hierarchy came back empty and Interface_Member never resolved.
		// `Implements As Long` is a Type member named Implements, not a
		// statement. Any letter after As continues the name, an accented one too,
		// so an interface named, say, As with an accented e is still read.
		const match = /^\s*Implements\s+(?!As(?![\p{L}\p{M}\p{N}_]))([\p{L}_][\p{L}\p{M}\p{N}_]*(?:\.[\p{L}_][\p{L}\p{M}\p{N}_]*)?)/iu.exec(
			line,
		);
		if (!match) {
			continue;
		}
		const name = match[1];
		const lower = name.toLowerCase();
		if (!seen.has(lower)) {
			seen.add(lower);
			out.push(name);
		}
	}
	return out;
}

/** The identifier-shaped words inside one module's string literals. */
export function stringLiteralWordsIn(source: string): ReadonlySet<string> {
	const words = new Set<string>();
	for (const token of tokenizeCached(source)) {
		if (token.kind !== 'stringLiteral') {
			continue;
		}
		for (const word of identifierWords(token.rawText)) {
			words.add(word);
		}
	}
	return words;
}

/** Finds the procedure symbol whose full span contains `offset`. */
export function enclosingProcedure(
	mod: ModuleSymbols,
	offset: number,
): VbaSymbol | undefined {
	return (mod.root.children ?? []).find(
		(c) =>
			isProcedureKind(c.kind) &&
			offset >= c.fullSpan.start &&
			offset <= c.fullSpan.end,
	);
}

/** Procedure spans in `mod` whose params/locals/consts shadow `lower`. */
function localShadowSpans(mod: ModuleSymbols, lower: string): ShadowedSpan[] {
	const spans: ShadowedSpan[] = [];
	for (const symbol of mod.root.children ?? []) {
		if (!isProcedureKind(symbol.kind)) {
			continue;
		}
		const shadows = (symbol.children ?? []).some(
			(c) =>
				(c.kind === 'parameter' ||
					c.kind === 'localVariable' ||
					c.kind === 'constant') &&
				c.name.toLowerCase() === lower,
		);
		if (shadows) {
			spans.push({ moduleName: mod.moduleName, span: symbol.fullSpan });
		}
	}
	return spans;
}

function isBareIdentifierVisible(
	symbol: VbaSymbol,
	mod: ModuleSymbols,
	sameModule: boolean,
): boolean {
	if (sameModule) {
		return true;
	}
	// A Public Enum in a class module is visible across the project by its
	// bare member names, as it is from a standard module (issue #110,
	// measured in Excel 16.0). A class's other declarations stay behind the
	// instance.
	if (mod.moduleKind !== 'standard') {
		return symbol.kind === 'enum' && isTypeExported(symbol);
	}
	if (symbol.kind === 'enum' || symbol.kind === 'type') {
		return isTypeExported(symbol);
	}
	return isExported(symbol, mod.moduleKind);
}

export function computeVisibleModuleLevelIdentifierSymbols(
	mod: ModuleSymbols,
	sameModule: boolean,
): VbaSymbol[] {
	const out: VbaSymbol[] = [];
	for (const symbol of mod.root.children ?? []) {
		if (!isBareIdentifierVisible(symbol, mod, sameModule)) {
			continue;
		}
		out.push(symbol);
		if (symbol.kind === 'enum') {
			appendAll(out, symbol.children ?? []);
		}
	}
	return out;
}

/** Exported module-level declarations (incl. exported enum members). */
export function exportedModuleLevelMatches(mod: ModuleSymbols, lower: string): VbaSymbol[] {
	return moduleLevelBindings(mod, lower)
		.filter((binding) => binding.exported)
		.map((binding) => binding.symbol);
}

/**
 * Module-level declaration bindings with their project visibility. Enum
 * members inherit project visibility from the containing Enum declaration.
 */
function moduleLevelBindings(mod: ModuleSymbols, lower: string): ModuleLevelBinding[] {
	const hits: ModuleLevelBinding[] = [];
	for (const symbol of mod.root.children ?? []) {
		if (symbol.name.toLowerCase() === lower) {
			hits.push({ symbol, exported: isExported(symbol, mod.moduleKind) });
		}
		// Enum members are referenceable at module scope by their bare name.
		if (symbol.kind === 'enum') {
			const exported = isEnumMemberExported(symbol, mod.moduleKind);
			for (const member of symbol.children ?? []) {
				if (member.name.toLowerCase() === lower) {
					hits.push({ symbol: member, exported });
				}
			}
		}
	}
	return hits;
}

export function appendAll<T>(target: T[], items: readonly T[]): void {
	for (const item of items) {
		target.push(item);
	}
}

export function moduleVisibleProcedureNames(mod: ModuleSymbols, sameModule: boolean): string[] {
	const out: string[] = [];
	for (const symbol of mod.root.children ?? []) {
		if (!isBareCallableKind(symbol.kind)) {
			continue;
		}
		if (
			sameModule ||
			(mod.moduleKind === 'standard' && isExported(symbol, mod.moduleKind))
		) {
			out.push(symbol.name.toLowerCase());
		}
	}
	return out;
}

export function moduleVisibleProcedureSignatures(
	mod: ModuleSymbols,
	sameModule: boolean,
): VbaProcedureSignature[] {
	const part: VbaProcedureSignature[] = [];
	for (const symbol of mod.root.children ?? []) {
		if (!isBareCallableKind(symbol.kind)) {
			continue;
		}
		if (
			!sameModule &&
			(mod.moduleKind !== 'standard' || !isExported(symbol, mod.moduleKind))
		) {
			continue;
		}
		const signature = procedureSignatureFromSymbol(symbol);
		if (signature) {
			part.push(signature);
		}
	}
	return part;
}

export function moduleExportedSignatures(mod: ModuleSymbols): [string, VbaProcedureSignature][] {
	const entries: [string, VbaProcedureSignature][] = [];
	for (const symbol of mod.root.children ?? []) {
		if (!isBareCallableKind(symbol.kind) || !isExported(symbol, mod.moduleKind)) {
			continue;
		}
		const declared = procedureSignatureFromSymbol(symbol);
		const sig = declared && procedureSignatureWithDefTypes(declared, mod.defTypes);
		if (sig) {
			entries.push([symbol.name.toLowerCase(), sig], [qualifiedProcedureKey(symbol.moduleName, symbol.name), sig]);
		}
	}
	return entries;
}

export function moduleExportedIntegerConstants(
	mod: ModuleSymbols,
	moduleResolved: ReadonlyMap<string, number | undefined>,
): { name: string; raw: string | undefined }[] {
	const resolvedRaw = (
		key: string,
		fallback: string | undefined,
	): string | undefined => {
		const value = moduleResolved.get(key.toLowerCase());
		return value === undefined ? fallback : String(value);
	};
	const exported: { name: string; raw: string | undefined }[] = [];
	for (const symbol of mod.root.children ?? []) {
		if (mod.moduleKind === 'standard' && symbol.kind === 'constant' && isExported(symbol, mod.moduleKind)) {
			const raw = resolvedRaw(symbol.name, symbol.defaultRaw);
			exported.push({ name: symbol.name, raw });
			continue;
		}
		if (symbol.kind === 'enum' && isEnumMemberExported(symbol, mod.moduleKind)) {
			let previousName: string | undefined;
			for (const member of symbol.children ?? []) {
				const fallback = enumMemberRawExpression(member.defaultRaw, previousName);
				const raw = resolvedRaw(member.name, fallback);
				exported.push({ name: member.name, raw });
				previousName = member.name;
			}
		}
	}
	return exported;
}

export function computeRunnableProcedureNames(modules: Iterable<ModuleSymbols>): Set<string> {
	const names = new Set<string>();
	for (const symbols of modules) {
		if (symbols.moduleKind !== 'standard' && symbols.moduleKind !== 'document') {
			continue;
		}
		const moduleName = symbols.moduleName.toLowerCase();
		for (const child of symbols.root.children ?? []) {
			if (child.kind === 'sub' || child.kind === 'function') {
				const name = child.name.toLowerCase();
				names.add(name);
				names.add(`${moduleName}.${name}`);
			}
		}
	}
	return names;
}

export function computeHiddenTypeNames(
	modules: Iterable<ModuleSymbols>,
	currentLower: string,
	visibleTypeNames: readonly VbaProjectTypeName[],
): Set<string> {
	const visible = new Set(visibleTypeNames.map((type) => type.name.toLowerCase()));
	const out = new Set<string>();
	for (const mod of modules) {
		if (mod.moduleName.toLowerCase() === currentLower) {
			continue;
		}
		for (const symbol of mod.root.children ?? []) {
			if (!projectTypeKind(symbol) || isTypeExported(symbol)) {
				continue;
			}
			const lower = symbol.name.toLowerCase();
			out.add(`${mod.moduleName.toLowerCase()}.${lower}`);
			if (!visible.has(lower)) {
				out.add(lower);
			}
		}
	}
	return out;
}

export function computeWorkspaceSymbols(
	modules: Iterable<ModuleSymbols>,
	query?: string,
): VbaSymbol[] {
	const needle = query?.trim().toLowerCase();
	const out: VbaSymbol[] = [];
	for (const mod of modules) {
		for (const symbol of mod.all) {
			if (!needle || symbol.name.toLowerCase().includes(needle)) {
				out.push(symbol);
			}
		}
	}
	return out;
}

export function computeDuplicateProcedures(mod: ModuleSymbols): VbaSymbol[] {
	const seen = new Map<string, VbaSymbol[]>();
	for (const symbol of mod.root.children ?? []) {
		if (isProcedureKind(symbol.kind)) {
			const key = symbol.name.toLowerCase();
			const list = seen.get(key) ?? [];
			list.push(symbol);
			seen.set(key, list);
		}
	}
	const dupes: VbaSymbol[] = [];
	for (const list of seen.values()) {
		if (list.length > 1) {
			appendAll(dupes, list);
		}
	}
	return dupes;
}

function projectScopeFor(
	modules: Iterable<ModuleSymbols>,
	lower: string,
	definitions: VbaSymbol[],
): ReferenceScope {
	const searchModules: string[] = [];
	const shadowedSpans: ShadowedSpan[] = [];
	for (const mod of modules) {
		const moduleHits = moduleLevelBindings(mod, lower);
		const privatelyShadowed =
			moduleHits.length > 0 &&
			!moduleHits.some((binding) => binding.exported);
		if (privatelyShadowed) {
			continue;
		}
		searchModules.push(mod.moduleName);
		appendAll(shadowedSpans, localShadowSpans(mod, lower));
	}
	return { kind: 'project', definitions, searchModules, shadowedSpans };
}

export function computeReferenceScope(
	modules: Iterable<ModuleSymbols>,
	home: ModuleSymbols | undefined,
	moduleName: string,
	lower: string,
	resolved: BareIdentifierResolution | undefined,
): ReferenceScope {
	if (home && resolved) {
		if (resolved.scope === 'local') {
			// Reuse the enclosing procedure resolveBareIdentifier already
			// computed instead of re-running the O(n) scan on this hot path.
			const enclosing = resolved.enclosingProcedure;
			return {
				kind: 'local',
				definitions: resolved.definitions.slice(),
				searchModules: [home.moduleName],
				procedureSpan: enclosing?.fullSpan,
				shadowedSpans: [],
			};
		}
		if (
			resolved.scope === 'module' ||
			(resolved.scope === 'ambiguous' && resolved.tier === 'module')
		) {
			const exportedHomeHits = exportedModuleLevelMatches(home, lower);
			if (exportedHomeHits.length > 0) {
				return projectScopeFor(modules, lower, exportedHomeHits);
			}
			return {
				kind: 'module',
				definitions: resolved.definitions.slice(),
				searchModules: [home.moduleName],
				shadowedSpans: localShadowSpans(home, lower),
			};
		}
		if (resolved.scope === 'project') {
			return projectScopeFor(modules, lower, resolved.definitions.slice());
		}
		if (resolved.scope === 'ambiguous' && resolved.tier === 'project') {
			return projectScopeFor(modules, lower, resolved.definitions.slice());
		}
	}

	// Unresolved (host member, undeclared, etc.): stay inside the home module.
	return {
		kind: 'module',
		definitions: [],
		searchModules: home ? [home.moduleName] : [moduleName],
		shadowedSpans: home ? localShadowSpans(home, lower) : [],
	};
}
