// Project-wide symbol graph (Phase 4: Project-Wide Symbol Graph).
//
// Aggregates per-module symbol views into a project-project index and provides
// document symbols, workspace symbols, and conservative go-to-definition name
// resolution. No `vscode` dependency: the VS Code providers consume this index
// and translate spans to ranges.
//
// Name resolution order verified against MS-VBAL.pdf, v20250520, section 5.3
// (procedure scope) and 4.2 / 5.2.3.1 (module vs project visibility); see
// docs/spec/MS-VBAL.verification-map.md.

import { buildModuleSymbols, type BuildModuleSymbolsOptions } from './buildModuleSymbols';
import { resolveRawIntegerConstants } from '../constants/integerConstantExpression';
import {
	type ModuleSymbolKind,
	type ModuleSymbols,
	type VbaProjectTypeName,
	type VbaProjectClassMembers,
	type VbaSymbol,
	type VbaProcedureSignature,
} from './symbolModel';
import {
	resolveBareIdentifierBinding,
	type BareIdentifierContext,
	type BareIdentifierResolution,
} from './nameResolution';
import type { Span } from '../parser/nodes';
import { mergeSheetChanges, sheetChangesIn, type SheetChanges } from './sheetChanges';
import { writtenNamesIn } from '../diagnostics/moduleState';
import { mergeOpenedFileNumbers, openedFileNumbersIn, type OpenedFileNumbers } from '../diagnostics/openedFileNumbers';
import { classMemberValues } from './classMemberFacts';
import type { EventHandlerDocumentType } from '../completion/eventHandlers';
import { hasAuthoritativeDesignerHeader, parseUserFormControls } from '../../vbaUserFormControls';
import {
	addProcedureSignature,
	appendAll,
	computeDuplicateProcedures,
	computeHiddenTypeNames,
	computeReferenceScope,
	computeRunnableProcedureNames,
	computeVisibleModuleLevelIdentifierSymbols,
	computeWorkspaceSymbols,
	enclosingProcedure,
	exportedModuleLevelMatches,
	moduleExportedIntegerConstants,
	moduleExportedSignatures,
	moduleImplements,
	moduleKindAsTypeName,
	moduleRawIntegerConstantExpressions,
	moduleVisibleProcedureNames,
	moduleVisibleProcedureSignatures,
	predeclaredIdFromSource,
	projectTypeKind,
	shadowedByOwnModule,
	stringLiteralWordsIn,
} from './projectSymbolHelpers';
import {
	buildObjectModuleSurface,
	isDefaultProjectObjectMember,
	moduleEnumMembers,
	moduleTypeNames,
	moduleUserTypeMembers,
	visibleStandardModuleMembers,
	type FormControlInfo,
} from './projectMemberSurfaces';

export {
	isDefaultProjectObjectMember,
	type FormControlInfo,
};

/** Source text + project role for one module fed into the index. */
export interface ModuleInput {
	moduleName: string;
	moduleKind: ModuleSymbolKind;
	source: string;
	/** Optional per-module conditional-compilation environment. */
	conditionalCompilation?: BuildModuleSymbolsOptions['conditionalCompilation'];
	/**
	 * Members the module has that its own text never declares - a UserForm's
	 * designer-declared controls, supplied by a host that can read the
	 * designer. When absent, a form's controls come from parsing its own
	 * `.frm` header, which only standalone VB6-style exports carry.
	 */
	implicitMembers?: readonly FormControlInfo[];
	/**
	 * Whether the module has a default instance (`Attribute VB_PredeclaredId =
	 * True`), from a host that can read the attribute header. Absent leaves the
	 * index's own parse of {@link source} in charge, which answers only for a
	 * standalone export that carries its header. See
	 * {@link ProjectIndex.modulePredeclaredId}.
	 */
	predeclaredId?: boolean;
	/**
	 * The host class the module's designer makes it, from a host that can
	 * read the designer: an Access form's `Access.Form`. Absent for a
	 * UserForm, which is always an MSForms.UserForm.
	 */
	designerClass?: string;
	/**
	 * Which host object a document module is, from a host that knows it: a
	 * workbook module whose code name is not ThisWorkbook is still a
	 * Workbook. Absent leaves the code name to say.
	 */
	documentType?: EventHandlerDocumentType;
}

/** Project-wide symbol graph options shared by every indexed module. */
export interface ProjectIndexOptions {
	conditionalCompilation?: BuildModuleSymbolsOptions['conditionalCompilation'];
}

/** How widely an identifier reference binds across the project. */
type ReferenceScopeKind = 'local' | 'module' | 'project';

/** A procedure span (within a named module) that shadows a name with a local. */
export interface ShadowedSpan {
	moduleName: string;
	span: Span;
}

/**
 * The binding scope of an identifier, used to restrict reference/rename search
 * to exactly the modules and spans where the name binds to the same
 * declaration. Computed from the symbol graph without a full expression binder:
 *   - `local`   - a parameter/local/const of the enclosing procedure; search is
 *                 limited to {@link procedureSpan} in the single search module.
 *   - `module`  - a module-private declaration (or an unresolved name); search
 *                 is limited to the owning module.
 *   - `project` - an exported (Public/Global, default-Public procedure, or
 *                 exported enum member) declaration; search spans every module
 *                 except those that re-declare the name privately at module
 *                 level, and excludes procedures whose locals shadow the name
 *                 ({@link shadowedSpans}).
 */
export interface ReferenceScope {
	kind: ReferenceScopeKind;
	/** Resolved declaration(s); empty when the name does not resolve. */
	definitions: VbaSymbol[];
	/** Modules to scan for textual occurrences (original casing). */
	searchModules: string[];
	/** Enclosing procedure span when `kind === 'local'`. */
	procedureSpan?: Span;
	/** Procedure spans (per module) whose locals shadow the name. */
	shadowedSpans: ShadowedSpan[];
}

/** A project-wide symbol index built from a set of module sources. */
export class ProjectIndex {
	private readonly modules = new Map<string, ModuleSymbols>();
	private readonly moduleSources = new Map<string, string>();
	/** Host-supplied designer members (a form's controls), per module name. */
	private readonly moduleImplicitMembersByName = new Map<string, readonly FormControlInfo[]>();
	/** Host-supplied default-instance answers, keyed by lowercased module name. */
	private readonly modulePredeclaredIdByName = new Map<string, boolean>();
	/** Host-supplied designer classes, keyed by lowercased module name. */
	private readonly moduleDesignerClassByName = new Map<string, string>();
	/** Host-supplied document types, keyed by lowercased module name. */
	private readonly moduleDocumentTypeByName = new Map<string, EventHandlerDocumentType>();
	/** Lazily resolved per-module integer constants, dropped on module change. */
	private readonly moduleResolvedConstants = new Map<string, Map<string, number | undefined>>();
	/** Lazily scanned per-module Implements lists, dropped on module change. */
	private readonly moduleImplementsLists = new Map<string, string[]>();
	/** Literal-word facts are queried lazily and retained for unchanged source. */
	private readonly moduleStringLiteralWords = new Map<string, ReadonlySet<string>>();
	/** The names each module's code may write (issue #241), computed when first asked. */
	private readonly moduleWrittenNames = new Map<string, ReadonlySet<string>>();
	/** Open-file facts of unchanged modules survive edits elsewhere in the project. */
	private readonly moduleOpenedFileNumbers = new Map<string, OpenedFileNumbers>();
	/** Worksheet-change facts are retained only for the current source of each module. */
	private readonly moduleSheetChanges = new Map<string, SheetChanges>();
	/** Local visibility contributions survive edits to other modules. */
	private readonly moduleContributions = new Map<string, Map<string, unknown>>();
	/** Whole-project query memo for the current index revision. */
	private readonly queryCache = new Map<string, unknown>();

	constructor(private readonly options: ProjectIndexOptions = {}) {}

	/** Adds or replaces a module in the index. */
	setModule(input: ModuleInput): void {
		const symbols = buildModuleSymbols(
			input.moduleName,
			input.moduleKind,
			input.source,
			{
				conditionalCompilation:
					input.conditionalCompilation ?? this.options.conditionalCompilation,
			},
		);
		const key = input.moduleName.toLowerCase();
		this.modules.set(key, symbols);
		const previousSource = this.moduleSources.get(key);
		this.moduleSources.set(key, input.source);
		if (previousSource !== input.source) { this.moduleStringLiteralWords.delete(key); }
		this.moduleWrittenNames.delete(key);
		this.moduleOpenedFileNumbers.delete(key);
		this.moduleSheetChanges.delete(key);
		if (input.implicitMembers !== undefined) {
			this.moduleImplicitMembersByName.set(key, input.implicitMembers);
		} else {
			this.moduleImplicitMembersByName.delete(key);
		}
		if (input.predeclaredId !== undefined) {
			this.modulePredeclaredIdByName.set(key, input.predeclaredId);
		} else {
			this.modulePredeclaredIdByName.delete(key);
		}
		if (input.designerClass !== undefined) {
			this.moduleDesignerClassByName.set(key, input.designerClass);
		} else {
			this.moduleDesignerClassByName.delete(key);
		}
		if (input.documentType !== undefined) {
			this.moduleDocumentTypeByName.set(key, input.documentType);
		} else {
			this.moduleDocumentTypeByName.delete(key);
		}
		this.invalidate(key);
	}

	/** Removes a module from the index. */
	removeModule(moduleName: string): void {
		const key = moduleName.toLowerCase();
		this.modules.delete(key);
		this.moduleSources.delete(key);
		this.moduleStringLiteralWords.delete(key);
		this.moduleWrittenNames.delete(key);
		this.moduleOpenedFileNumbers.delete(key);
		this.moduleSheetChanges.delete(key);
		this.moduleImplicitMembersByName.delete(key);
		this.modulePredeclaredIdByName.delete(key);
		this.moduleDesignerClassByName.delete(key);
		this.moduleDocumentTypeByName.delete(key);
		this.invalidate(key);
	}

	/** Drops module-derived artifacts and every whole-project query memo. */
	private invalidate(key: string): void {
		this.moduleContributions.delete(key);
		this.moduleResolvedConstants.delete(key);
		this.moduleImplementsLists.delete(key);
		this.queryCache.clear();
	}

	/** Memoizes a whole-project query until the indexed modules change. */
	private cached<T>(key: string, compute: () => T): T {
		if (this.queryCache.has(key)) {
			return this.queryCache.get(key) as T;
		}
		const value = compute();
		this.queryCache.set(key, value);
		return value;
	}

	/**
	 * Memoizes one module's part of a per-module visibility query until the
	 * contributing module changes. A module contributes one of two answers - to
	 * its own queries, or to every other module's - so asking a query for
	 * each of N modules no longer walks every module's symbols N times.
	 * Callers keep their loop over modules, so answers and their order are
	 * unchanged.
	 *
	 * The answer itself is built fresh on each call rather than memoized per
	 * asking module. Merging the parts costs what copying a memoized answer
	 * out did, and one memoized answer per module kept the whole project's
	 * names once for every module: 425 MB for 200 modules of 100 procedures.
	 */
	private contribution<T>(
		query: string,
		mod: ModuleSymbols,
		sameModule: boolean,
		compute: () => T,
	): T {
		const moduleKey = mod.moduleName.toLowerCase();
		let parts = this.moduleContributions.get(moduleKey);
		if (!parts) {
			parts = new Map<string, unknown>();
			this.moduleContributions.set(moduleKey, parts);
		}
		const key = `${query}:${sameModule ? 'own' : 'other'}`;
		if (!parts.has(key)) {
			parts.set(key, compute());
		}
		return parts.get(key) as T;
	}

	/** Resolved integer constant values of one module, computed at most once. */
	private moduleIntegerConstants(mod: ModuleSymbols): ReadonlyMap<string, number | undefined> {
		const key = mod.moduleName.toLowerCase();
		let resolved = this.moduleResolvedConstants.get(key);
		if (!resolved) {
			resolved = resolveRawIntegerConstants(moduleRawIntegerConstantExpressions(mod));
			this.moduleResolvedConstants.set(key, resolved);
		}
		return resolved;
	}

	/**
	 * A module's source as the index holds it, by module name. A UserForm's
	 * controls are declared in its `.frm` header rather than its code, so
	 * reading them needs the text the index already has.
	 */
	moduleSource(moduleName: string): string | undefined {
		return this.moduleSources.get(moduleName.toLowerCase());
	}

	/**
	 * A form's designer-declared controls: what the host supplied with the
	 * module, or what the module's own `.frm` header carries. Excel stores a
	 * project form's control tree in a binary designer blob, so for a
	 * project-backed form with no host this answers nothing.
	 */
	moduleImplicitMembers(moduleName: string): readonly FormControlInfo[] {
		const key = moduleName.toLowerCase();
		const supplied = this.moduleImplicitMembersByName.get(key);
		if (supplied !== undefined) {
			return supplied;
		}
		// No kind gate: the header itself is the evidence. Only a form's source
		// opens with VERSION 5.00 and designer Begin blocks, so every other
		// module parses to nothing - and a form whose kind arrived mislabeled
		// still answers its controls.
		return this.moduleLocal('implicitMembers', key, () =>
			parseUserFormControls(this.moduleSources.get(key) ?? ''));
	}

	/**
	 * Whether the module has a default instance, or `undefined` when nobody
	 * can say. A host that reads the attribute header answers directly; a
	 * standalone `.bas`/`.cls` export carries the header in its own text, so
	 * the source is the fallback. Neither applies to a module whose text the
	 * VBE stripped, and that case must stay unknown rather than default to
	 * either answer (issue #47).
	 */
	modulePredeclaredId(moduleName: string): boolean | undefined {
		const key = moduleName.toLowerCase();
		const supplied = this.modulePredeclaredIdByName.get(key);
		if (supplied !== undefined) {
			return supplied;
		}
		return this.moduleLocal('predeclaredId', key, () =>
			predeclaredIdFromSource(this.moduleSources.get(key) ?? ''));
	}

	/**
	 * A fact of one module's own text, kept until that module changes rather
	 * than until any module does (issue #1418). Unindexed names compute fresh.
	 */
	private moduleLocal<T>(query: string, key: string, compute: () => T): T {
		const mod = this.modules.get(key);
		return mod ? this.contribution(query, mod, false, compute) : compute();
	}

	/**
	 * True when the module's control list is AUTHORITATIVE: a designer-reading
	 * host supplied it with the module (an empty array included), or the
	 * source itself carries a `.frm` designer header. Absence claims about a
	 * form's members are only sound behind this - a project form whose
	 * binary designer nobody has read has an unknown control list, not an
	 * empty one (issue #26).
	 */
	moduleImplicitMembersKnown(moduleName: string): boolean {
		const key = moduleName.toLowerCase();
		if (this.moduleImplicitMembersByName.get(key) !== undefined) {
			return true;
		}
		return hasAuthoritativeDesignerHeader(this.moduleSources.get(key) ?? '');
	}

	/**
	 * Interfaces a module declares with `Implements`, by module name. Renaming
	 * an interface needs this to know which classes carry its member prefix.
	 */
	moduleImplementsList(moduleName: string): string[] {
		const mod = this.modules.get(moduleName.toLowerCase());
		return mod ? this.moduleImplementsFor(mod) : [];
	}

	/**
	 * Every interface some module in the project declares with `Implements`,
	 * lowercased. A module in this set is a contract: its members are declared
	 * for an implementer to fill in, so an empty body is the point of it rather
	 * than an unfinished procedure.
	 */
	/** The conditional compilation environment every module was indexed under. */
	conditionalCompilation(): ProjectIndexOptions['conditionalCompilation'] {
		return this.options.conditionalCompilation;
	}

	implementedInterfaceNames(): ReadonlySet<string> {
		const names = new Set<string>();
		for (const mod of this.modules.values()) {
			for (const name of this.moduleImplementsFor(mod)) {
				names.add(name.toLowerCase());
			}
		}
		return names;
	}

	/** Implements declarations of one module, scanned at most once. */
	private moduleImplementsFor(mod: ModuleSymbols): string[] {
		const key = mod.moduleName.toLowerCase();
		let list = this.moduleImplementsLists.get(key);
		if (!list) {
			list = moduleImplements(this.moduleSources.get(key) ?? '');
			this.moduleImplementsLists.set(key, list);
		}
		return list;
	}

	/** All module names currently indexed (original casing). */
	moduleNames(): string[] {
		return [...this.modules.values()].map((m) => m.moduleName);
	}

	/**
	 * Lowercased identifier-shaped words inside every string literal of every
	 * indexed module. A procedure named in a string may be reached by name -
	 * `Application.Run "Refresh"`, `Application.OnTime Now, "Poll"`, a
	 * shape's `OnAction` - which no token-level reference scan can see.
	 */
	stringLiteralWords(): ReadonlySet<string> {
		return this.cached('stringLiteralWords', () => {
			const words = new Set<string>();
			for (const [key, source] of this.moduleSources) {
				let moduleWords = this.moduleStringLiteralWords.get(key);
				if (!moduleWords) {
					moduleWords = stringLiteralWordsIn(source);
					this.moduleStringLiteralWords.set(key, moduleWords);
				}
				for (const word of moduleWords) {
					words.add(word);
				}
			}
			return words;
		});
	}

	/**
	 * Lowercased names any module's code may write: an assignment target, a
	 * name in Set, ReDim, Erase and the like, or a whole name passed to a
	 * call (issue #241). A Public variable outside it keeps its initial value.
	 */
	writtenNames(): ReadonlySet<string> {
		return this.cached('writtenNames', () => {
			const names = new Set<string>();
			for (const [key, source] of this.moduleSources) {
				let moduleNames = this.moduleWrittenNames.get(key);
				if (!moduleNames) {
					moduleNames = writtenNamesIn(source);
					this.moduleWrittenNames.set(key, moduleNames);
				}
				for (const name of moduleNames) {
					names.add(name);
				}
			}
			return names;
		});
	}

	/**
	 * Lowercased names `Application.Run` can reach: each Sub and Function
	 * of a standard or document module, Private ones included, bare and as
	 * `module.name`. A class module's members are not reached (issue #243,
	 * measured in Excel 16.0).
	 */
	runnableProcedureNames(): ReadonlySet<string> {
		return this.cached('runnableProcedureNames', () => computeRunnableProcedureNames(this.modules.values()));
	}

	/**
	 * What the project's code may do to its workbook's sheets at run time:
	 * add or copy one, or name one (issue #229). A sheet the saved workbook
	 * lacks may be one of these.
	 */
	sheetChanges(): SheetChanges {
		return this.cached('sheetChanges', () => {
			const parts: SheetChanges[] = [];
			for (const [key, source] of this.moduleSources) {
				let part = this.moduleSheetChanges.get(key);
				if (!part) {
					part = sheetChangesIn(source);
					this.moduleSheetChanges.set(key, part);
				}
				parts.push(part);
			}
			return mergeSheetChanges(parts);
		});
	}

	/**
	 * The file numbers the project's Open statements name, and whether one
	 * names a number that is no literal (issue #419).
	 */
	openedFileNumbers(): OpenedFileNumbers {
		return this.cached('openedFileNumbers', () => {
			const parts: OpenedFileNumbers[] = [];
			for (const [key, source] of this.moduleSources) {
				let part = this.moduleOpenedFileNumbers.get(key);
				if (!part) {
					part = openedFileNumbersIn(source);
					this.moduleOpenedFileNumbers.set(key, part);
				}
				parts.push(part);
			}
			return mergeOpenedFileNumbers(parts);
		});
	}

	/**
	 * Lowercased procedure names callable as bare identifiers from `moduleName`.
	 * Same-module procedures are always visible to their own module. Cross-module
	 * bare calls are limited to exported procedures in standard modules; class,
	 * document, and UserForm members require object/module-qualified binding that
	 * the unknown-call rule deliberately does not guess.
	 */
	visibleProcedureNames(moduleName: string): Set<string> {
		const currentLower = moduleName.toLowerCase();
		const names = new Set<string>();
		for (const mod of this.modules.values()) {
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			const part = this.contribution('procedureNames', mod, sameModule, () =>
				moduleVisibleProcedureNames(mod, sameModule));
			for (const name of part) {
				names.add(name);
			}
		}
		return names;
	}

	/**
	 * Visible bare-call Sub/Function/Declare signatures from `moduleName`.
	 * Same-module callables are visible to their own module. Other modules
	 * contribute only exported standard-module callables, matching the
	 * `visibleProcedureNames` rule used by diagnostics. Editor callers can exclude
	 * the current module before signatures are materialized.
	 */
	visibleProcedureSignatures(moduleName: string, options: { excludeCurrentModule?: boolean } = {}): VbaProcedureSignature[] {
		const currentLower = moduleName.toLowerCase();
		const out: VbaProcedureSignature[] = [];
		for (const mod of this.modules.values()) {
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			if (sameModule && options.excludeCurrentModule) { continue; }
			appendAll(out, this.contribution('procedureSignatures', mod, sameModule, () =>
				moduleVisibleProcedureSignatures(mod, sameModule)));
		}
		return out;
	}

	/**
	 * Lowercased bare identifiers visible from `moduleName`. Used by diagnostics
	 * that must know whether an identifier is declared under `Option Explicit`.
	 * Same-module declarations are visible regardless of visibility; other
	 * standard modules contribute exported declarations and exported enum members.
	 * Document/UserForm code names are also available as global object variables.
	 */
	visibleIdentifierNames(moduleName: string): Set<string> {
		const currentLower = moduleName.toLowerCase();
		const names = new Set<string>();
		for (const mod of this.modules.values()) {
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			const part = this.contribution('identifierNames', mod, sameModule, () => {
				const out: string[] = [];
				if (mod.moduleKind === 'document' || mod.moduleKind === 'userform') {
					out.push(mod.moduleName.toLowerCase());
				}
				// A class with `VB_PredeclaredId = True` has a default instance,
				// so its bare name is a value exactly as a document module's is.
				// A plain class name is a TYPE, and stays out (issue #47).
				if (mod.moduleKind === 'class' && this.modulePredeclaredId(mod.moduleName) === true) {
					out.push(mod.moduleName.toLowerCase());
				}
				for (const symbol of this.visibleModuleLevelIdentifierSymbols(mod, sameModule)) {
					out.push(symbol.name.toLowerCase());
				}
				return out;
			});
			for (const name of part) {
				names.add(name);
			}
		}
		return names;
	}

	/**
	 * Source-backed module-level symbols visible as bare identifiers from
	 * `moduleName`. Document/UserForm code names are intentionally not included
	 * here because they are object-module globals rather than source
	 * declarations; callers that need them should use the project module list.
	 * Editor callers can exclude current-module symbols before projecting them.
	 */
	visibleIdentifierSymbols(moduleName: string, options: { excludeCurrentModule?: boolean } = {}): VbaSymbol[] {
		const currentLower = moduleName.toLowerCase();
		const out: VbaSymbol[] = [];
		for (const mod of this.modules.values()) {
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			if (sameModule && options.excludeCurrentModule) { continue; }
			appendAll(out, this.visibleModuleLevelIdentifierSymbols(mod, sameModule));
		}
		return out;
	}

	/**
	 * Raw integer constant expressions exported from other standard modules and
	 * visible as bare identifiers from `moduleName`. Duplicate visible names are
	 * kept with an unknown value so diagnostics never guess a binding.
	 */
	visibleExternalIntegerConstantExpressions(moduleName: string): Map<string, string | undefined> {
		const currentLower = moduleName.toLowerCase();
		const out = new Map<string, string | undefined>();
		const seen = new Set<string>();
		const add = (name: string, raw: string | undefined): void => {
			const key = name.toLowerCase();
			if (seen.has(key)) {
				out.set(key, undefined);
				return;
			}
			seen.add(key);
			out.set(key, raw);
		};
		const addQualified = (mod: ModuleSymbols, name: string, raw: string | undefined): void => {
			out.set(`${mod.moduleName.toLowerCase()}.${name.toLowerCase()}`, raw);
		};
		for (const mod of this.modules.values()) {
			if (mod.moduleName.toLowerCase() === currentLower) {
				continue;
			}
			const part = this.contribution('integerConstants', mod, false, () =>
				moduleExportedIntegerConstants(mod, this.moduleIntegerConstants(mod)));
			for (const { name, raw } of part) {
				add(name, raw);
				if (mod.moduleKind === 'standard') {
					addQualified(mod, name, raw);
				}
			}
		}
		return out;
	}

	/**
	 * Lowercased visible declaration names that are known not to be type names.
	 * Used by type-position diagnostics after the type resolver has failed, so
	 * project/primitive/host type names still take precedence over value names.
	 */
	visibleNonTypeNames(moduleName: string): Set<string> {
		const currentLower = moduleName.toLowerCase();
		const names = new Set<string>();
		for (const mod of this.modules.values()) {
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			const part = this.contribution('nonTypeNames', mod, sameModule, () =>
				this.visibleModuleLevelIdentifierSymbols(mod, sameModule)
					.filter((symbol) => !projectTypeKind(symbol))
					.map((symbol) => symbol.name.toLowerCase()));
			for (const name of part) {
				names.add(name);
			}
		}
		return names;
	}

	/**
	 * Exported standard-module Sub/Function/Declare signatures grouped by
	 * lowercased procedure name, with additional `module.procedure` qualified
	 * keys. Bare duplicate exported names intentionally remain grouped together so analyzer
	 * callers can skip ambiguous unqualified calls; module-qualified calls can
	 * still resolve deterministically through their qualified key.
	 *
	 * Properties are deliberately excluded from this first callable-signature
	 * surface because their invocation syntax and Let/Set/Get pairing needs the
	 * object/member binder.
	 */
	procedureSignatures(): Map<string, VbaProcedureSignature[]> {
		return new Map(this.cached('procedureSignaturesByKey', () => {
			const signatures = new Map<string, VbaProcedureSignature[]>();
			for (const mod of this.modules.values()) {
				if (mod.moduleKind !== 'standard') {
					continue;
				}
				// A module's signatures are kept until it changes (issue #1418).
				const part = this.contribution('exportedSignatures', mod, false, () =>
					moduleExportedSignatures(mod));
				for (const [key, sig] of part) {
					addProcedureSignature(signatures, key, sig);
				}
			}
			return signatures;
		}));
	}

	/**
	 * Project-defined type names visible from `moduleName`, excluding intrinsic
	 * VBA types and host object-model types. Current-module `Type`/`Enum`
	 * declarations are visible regardless of `Private`; other modules expose only
	 * non-Private `Type`/`Enum` declarations. Class, document, and UserForm module
	 * names are represented as type names because they are object modules.
	 *
	 * Duplicates are preserved deliberately so the shared type resolver and
	 * diagnostics can report ambiguity instead of silently picking whichever
	 * module happened to be read first - except where the asking module
	 * declares the name itself, which shadows the rest. See
	 * {@link shadowedByOwnModule}.
	 */
	visibleTypeNames(moduleName: string): VbaProjectTypeName[] {
		const currentLower = moduleName.toLowerCase();
		const out: VbaProjectTypeName[] = [];
		for (const mod of this.modules.values()) {
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			appendAll(out, this.contribution('typeNames', mod, sameModule, () =>
				moduleTypeNames(mod, sameModule)));
		}
		return shadowedByOwnModule(out, currentLower);
	}

	/**
	 * The Private Type and Enum names of the other modules, lowercased, bare
	 * and as `module.name`: names `moduleName` cannot use as a type, which the
	 * VBE refuses as "User-defined type not defined" (issue #490). A name some
	 * module exports, or the asking module declares, is left out.
	 */
	hiddenTypeNames(moduleName: string): Set<string> {
		return computeHiddenTypeNames(
			this.modules.values(),
			moduleName.toLowerCase(),
			this.visibleTypeNames(moduleName),
		);
	}

	/**
	 * Source-backed type-name definitions visible from `moduleName`. Object-module
	 * class/document/UserForm names resolve to the top of their module; Type/Enum
	 * declarations resolve to the declaration identifier.
	 */
	resolveTypeDefinitions(moduleName: string, name: string): VbaProjectTypeName[] {
		const lower = name.toLowerCase();
		return this.visibleTypeNames(moduleName).filter(
			(typeName) => typeName.name.toLowerCase() === lower,
		);
	}

	/**
	 * Public/default-public members of project-defined object modules. This is
	 * the source-backed surface used by member completion for variables declared
	 * `As Person` where `Person` is a class/UserForm/document module. Private
	 * members are deliberately hidden. Public fields are represented as properties;
	 * Property Get/Let/Set declarations collapse to one property item. Public
	 * constants are intentionally excluded because VBE rejects them in object
	 * modules. Editors can omit diagnostic-only class value facts; existing
	 * callers include them by default. The two snapshots never share member rows.
	 */
	projectClassMembers(options: { includeClassValueFacts?: boolean } = {}): VbaProjectClassMembers[] {
		const includeValueFacts = options.includeClassValueFacts !== false;
		return this.cached(includeValueFacts ? 'projectClassMembers' : 'projectClassMembers:noValueFacts', () => {
			const out: VbaProjectClassMembers[] = [];
			for (const mod of this.modules.values()) {
				const kind = moduleKindAsTypeName(mod.moduleKind);
				if (kind !== 'class' && kind !== 'document' && kind !== 'userform') {
					continue;
				}
				// Everything below reads this module alone, so an edit to
				// another module keeps it (issue #1418).
				out.push(this.contribution(includeValueFacts ? 'objectSurface' : 'objectSurface:noValueFacts', mod, false, () => this.objectModuleSurface(mod, kind, includeValueFacts)));
			}
			return out;
		}).slice();
	}

	/** One class, document or form module's member surface, from its own symbols and text. */
	private objectModuleSurface(
		mod: ModuleSymbols,
		kind: 'class' | 'document' | 'userform',
		includeValueFacts: boolean,
	): VbaProjectClassMembers {
		const key = mod.moduleName.toLowerCase();
		const classValues = kind === 'class' && includeValueFacts
			? this.contribution('classMemberValues', mod, false, () =>
				classMemberValues(this.moduleSources.get(key) ?? '', mod.root.children ?? []))
			: undefined;
		// A worksheet's ActiveX controls are members of it the same way
		// (issue #225), when the workbook supplied them.
		const sheetControls = kind === 'document'
			&& this.moduleDesignerClassByName.has(key)
			&& this.moduleImplicitMembersByName.has(key);
		return buildObjectModuleSurface({
			mod,
			kind,
			classValues,
			sheetControls,
			implicitMembers: kind === 'userform' || sheetControls ? this.moduleImplicitMembers(mod.moduleName) : [],
			implicitMembersKnown: kind === 'userform' && this.moduleImplicitMembersKnown(mod.moduleName),
			implementsList: this.moduleImplementsFor(mod),
			designerClass: this.moduleDesignerClassByName.get(key),
			documentType: kind === 'document' ? this.moduleDocumentTypeByName.get(key) : undefined,
			predeclaredId: kind === 'class' ? this.modulePredeclaredId(mod.moduleName) : undefined,
		});
	}

	/**
	 * Source-backed member surfaces for standard modules. These are not type
	 * names, but they are valid module-qualified receivers such as
	 * `XlideAssert.AreEqual`.
	 */
	projectStandardModuleMembers(moduleName: string, options: { includeClassValueFacts?: boolean } = {}): VbaProjectClassMembers[] {
		const includeValueFacts = options.includeClassValueFacts !== false;
		const currentLower = moduleName.toLowerCase();
		const out: VbaProjectClassMembers[] = [];
		for (const mod of this.modules.values()) {
			if (mod.moduleKind !== 'standard') {
				continue;
			}
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			const base = this.contribution('standardModuleMembers', mod, sameModule, () => ({
				name: mod.moduleName, kind: 'standardModule' as const, moduleName: mod.moduleName,
				doc: mod.root.doc, exhaustive: true, members: visibleStandardModuleMembers(mod, sameModule),
			}));
			out.push(!includeValueFacts ? base : this.contribution('standardModuleMembers:values', mod, sameModule, () => {
				let values: ReturnType<typeof classMemberValues> | undefined;
				const members = base.members.map(member => {
					if (!member.procedureParams?.propertyGet || (member.returns ?? 'Variant').toLowerCase() !== 'variant') { return member; }
					values ??= this.contribution('classMemberValues', mod, false, () => classMemberValues(this.moduleSources.get(mod.moduleName.toLowerCase()) ?? '', mod.root.children ?? []));
					return {...member, knownValue: values.get(member.name.toLowerCase())};
				});
				return {...base, members};
			}));
		}
		return out;
	}

	/**
	 * Source-backed member surfaces visible from `moduleName`: project object
	 * modules, standard module-qualified members, plus visible `Type ... End Type`
	 * declarations. UDT fields are exhaustive, writable property-like members.
	 */
	projectMemberSurfaces(moduleName: string, options: { includeClassValueFacts?: boolean } = {}): VbaProjectClassMembers[] {
		const currentLower = moduleName.toLowerCase();
		const valueFactsKey = options.includeClassValueFacts === false ? ':noValueFacts' : '';
		return this.cached(`memberSurfaces:${currentLower}${valueFactsKey}`, () => [
			...this.projectClassMembers(options),
			...this.projectStandardModuleMembers(moduleName, options),
			...this.projectUserTypeMembers(moduleName),
			...this.projectEnumMembers(moduleName),
		]).slice();
	}

	/** The {@link ModuleSymbols} for a module, or undefined. */
	getModule(moduleName: string): ModuleSymbols | undefined {
		return this.modules.get(moduleName.toLowerCase());
	}

	/**
	 * Hierarchical document symbols for a module: the module root whose children
	 * are its members (procedures with param/local children, types with fields,
	 * enums with members).
	 */
	documentSymbols(moduleName: string): VbaSymbol | undefined {
		return this.modules.get(moduleName.toLowerCase())?.root;
	}

	/**
	 * Flat workspace symbols across every module, optionally filtered by a
	 * case-insensitive substring query. Module roots are excluded.
	 */
	workspaceSymbols(query?: string): VbaSymbol[] {
		return computeWorkspaceSymbols(this.modules.values(), query);
	}

	/**
	 * Conservative go-to-definition resolution for an identifier `name` used at
	 * `offset` inside `moduleName`. Resolution order (MS-VBAL 5.3 scope rules):
	 *   1. Parameters and locals of the enclosing procedure.
	 *   2. Module-level declarations in the same module.
	 *   3. Exported (Public/Global, or default-Public procedure) declarations in
	 *      other modules.
	 * Returns every matching declaration (e.g. a Property Get and Let share a
	 * name), or an empty array when nothing resolves.
	 */
	resolveDefinition(
		moduleName: string,
		name: string,
		offset: number,
	): VbaSymbol[] {
		return this.resolveBareIdentifier(moduleName, name, offset, 'expression').definitions.slice();
	}

	/**
	 * Context-aware bare identifier resolution with the shared source precedence
	 * ladder: procedure locals/parameters, same-module declarations, then visible
	 * exported project declarations. Ambiguous project/module tiers are reported
	 * explicitly so diagnostic callers can stay silent instead of guessing.
	 */
	resolveBareIdentifier(
		moduleName: string,
		name: string,
		offset: number,
		context: BareIdentifierContext,
	): BareIdentifierResolution {
		const home = this.modules.get(moduleName.toLowerCase());
		if (!home) {
			return {
				name,
				lowerName: name.toLowerCase(),
				context,
				scope: 'unresolved',
				definitions: [],
				reason: `Module '${moduleName}' is not indexed.`,
			};
		}
		const resolution = resolveBareIdentifierBinding({
			currentModule: home,
			name,
			context,
			enclosingProcedure: enclosingProcedure(home, offset),
			offset,
			projectVisibleSymbols: this.bareResolutionSymbols(moduleName),
		});
		// Document/UserForm code names (Sheet1, UserForm1) are object-module
		// globals that visibleIdentifierNames reports as declared but
		// visibleIdentifierSymbols omits, so a bare reference would otherwise
		// resolve to nothing. Additively fall back to the module root symbol when
		// the source ladder found no match, keeping go-to-definition consistent
		// with the diagnostics that treat the name as bound.
		if (resolution.scope === 'unresolved') {
			const objectModule = this.documentOrUserFormModuleNamed(name);
			if (objectModule) {
				return {
					...resolution,
					scope: 'project',
					tier: 'project',
					definitions: [objectModule.root],
					reason: `object-module global ${context} binding for '${name}' in ${objectModule.moduleName}.`,
				};
			}
		}
		return resolution;
	}

	/**
	 * Finds the Document/UserForm module whose code name matches `name`
	 * (case-insensitive). These code names act as global object variables.
	 */
	private documentOrUserFormModuleNamed(name: string): ModuleSymbols | undefined {
		const lower = name.toLowerCase();
		const mod = this.modules.get(lower);
		if (mod && (mod.moduleKind === 'document' || mod.moduleKind === 'userform')) {
			return mod;
		}
		return undefined;
	}

	/**
	 * Go-to-definition for a qualified reference `Qualifier.name` (e.g.
	 * `Module1.DoWork`). Resolves to exported module-level declarations of `name`
	 * in the named module only.
	 */
	resolveQualifiedDefinition(
		qualifier: string,
		name: string,
	): VbaSymbol[] {
		const mod = this.modules.get(qualifier.toLowerCase());
		if (!mod) {
			return [];
		}
		return exportedModuleLevelMatches(mod, name.toLowerCase());
	}

	/**
	 * Determines the binding scope of the identifier `name` referenced at
	 * `offset` inside `moduleName`, so reference/rename callers can restrict
	 * their textual search to where the name binds to the same declaration.
	 * Resolution order mirrors {@link resolveDefinition} (MS-VBAL 5.3 scope).
	 */
	referenceScope(
		moduleName: string,
		name: string,
		offset: number,
	): ReferenceScope {
		const lower = name.toLowerCase();
		const home = this.modules.get(moduleName.toLowerCase());
		const resolved = home
			? this.resolveBareIdentifier(moduleName, name, offset, 'expression')
			: undefined;
		return computeReferenceScope(this.modules.values(), home, moduleName, lower, resolved);
	}

	/** Procedure names declared more than once in a module (duplicate diagnostic). */
	duplicateProcedures(moduleName: string): VbaSymbol[] {
		const mod = this.modules.get(moduleName.toLowerCase());
		return mod ? computeDuplicateProcedures(mod) : [];
	}

	/**
	 * The visible identifier symbols {@link resolveBareIdentifier} searches,
	 * kept for the last module asked until the indexed modules change.
	 *
	 * The resolver indexes this array by name, keyed on the array itself, so a
	 * fresh array per call rebuilt that index for every reference: Find
	 * References made the whole project's list once per occurrence. Hover and
	 * Find References ask from one module at a time, so one kept list serves
	 * them, and memory stays at one module's list rather than one per module.
	 * The list never leaves the index: resolution filters it into new arrays.
	 */
	private bareResolutionSymbols(moduleName: string): readonly VbaSymbol[] {
		const currentLower = moduleName.toLowerCase();
		const kept = this.queryCache.get('bareResolutionSymbols') as
			| { moduleLower: string; symbols: readonly VbaSymbol[] }
			| undefined;
		if (kept?.moduleLower === currentLower) {
			return kept.symbols;
		}
		const symbols = this.visibleIdentifierSymbols(moduleName);
		this.queryCache.set('bareResolutionSymbols', { moduleLower: currentLower, symbols });
		return symbols;
	}

	private visibleModuleLevelIdentifierSymbols(
		mod: ModuleSymbols,
		sameModule: boolean,
	): readonly VbaSymbol[] {
		return this.contribution('identifierSymbols', mod, sameModule, () =>
			computeVisibleModuleLevelIdentifierSymbols(mod, sameModule));
	}

	private projectUserTypeMembers(moduleName: string): VbaProjectClassMembers[] {
		const currentLower = moduleName.toLowerCase();
		const out: VbaProjectClassMembers[] = [];
		for (const mod of this.modules.values()) {
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			appendAll(out, this.contribution('userTypeMembers', mod, sameModule, () =>
				moduleUserTypeMembers(mod, sameModule)));
		}
		return out;
	}

	/**
	 * Enum names are member surfaces too: `Corner.TopLeft` is ordinary VBA and is
	 * how a reader tells one enum's TopLeft from another's. Enums were never
	 * emitted, so qualifying by the enum name offered nothing at all.
	 */
	private projectEnumMembers(moduleName: string): VbaProjectClassMembers[] {
		const currentLower = moduleName.toLowerCase();
		const out: VbaProjectClassMembers[] = [];
		for (const mod of this.modules.values()) {
			const sameModule = mod.moduleName.toLowerCase() === currentLower;
			appendAll(out, this.contribution('enumMembers', mod, sameModule, () =>
				moduleEnumMembers(mod, sameModule)));
		}
		return out;
	}
}
