// Editor project-context service for the VBA completion stack.
//
// Builds and caches the per-document EditorProjectContext (module identity,
// code names, Me types, project types/members/procedures/symbols) on top of
// the shared VbaProjectIndexService, with in-flight build dedup, a TTL'd
// per-document cache, and budgeted builds for latency-sensitive callers.
// Extracted verbatim from vbaMemberCompletion.ts (audit #27).

import * as vscode from 'vscode';
import {
	projectIdentityKey,
} from './xlideFileSystem';
import {
	EventHandlerCompletionContext,
	EventHandlerDocumentType,
	eventHandlerDocumentTypeForContext,
	IdentifierCompletionContext,
	MemberCompletionContext,
	ModuleSymbolKind,
	VbaProcedureSignature,
	TypeCompletionContext,
} from './analyzer';
import {
	buildLiveVbaProjectIndex,
	buildLiveVbaProjectIndexAsync,
	moduleKindFromType,
	projectEditorSymbolContextForModule,
} from './vbaProjectAnalysis';
import {
	hostObjectModelForToken,
	hostObjectModelForTokens,
	hostTokenForFileName,
	type VbaHostToken,
} from './analyzer/host/hostRegistry';
import { hostTokensForProject } from './analyzer/host/hostLibraries';
import type { HostObjectModel } from './analyzer/host/excelObjectModel';
import { VbaProjectIndexService, type VbaProjectContext } from './vbaProjectIndexService';
import { moduleLocationOfDocument, moduleLocationOfUri } from './vbaDocumentLocation';
import { blankDesignerHeader } from './vba/moduleSource';
import { editorModuleSymbols } from './analyzer/symbols/editorModuleSymbols';

const WORKBOOK = 'Excel.Workbook';
const WORKSHEET = 'Excel.Worksheet';
const CHART = 'Excel.Chart';
const USERFORM = 'MSForms.UserForm';
const WORD_DOCUMENT = 'Word.Document';
const VB6_FORM = 'VB.Form';
const EDITOR_PROJECT_CONTEXT_CACHE_TTL_MS = 10_000;
const EDITOR_PROJECT_CONTEXT_CACHE_MAX_DOCUMENTS = 32;

export interface ModuleEntry {
	name: string;
	type: string;
	documentType?: EventHandlerDocumentType;
	/**
	 * The class a designer makes the module, which decides what `Me` is: a VB6
	 * designer's (`VB.Form`, `VB.MDIForm`) or an Access design's
	 * (`Access.Form`, `Access.Report`). A UserForm carries none.
	 */
	designerClass?: string;
}

export interface EditorProjectContext {
	moduleName?: string;
	moduleKind?: ModuleSymbolKind;
	/** Office host of the module's container; absent means Excel. */
	host?: VbaHostToken;
	/** The host's object model, when the host is not Excel (issue #24:
	 * absent lets every resolver keep its Excel default). */
	hostModel?: HostObjectModel;
	documentType?: EventHandlerDocumentType;
	codeNameMap?: Record<string, string>;
	codeNameList?: string[];
	meType?: string;
	meProjectType?: string;
	projectTypes?: TypeCompletionContext['projectTypes'];
	projectClassMembers?: MemberCompletionContext['projectClassMembers'];
	/** A form's designer-declared controls, when the module text carries them. */
	implicitMembers?: MemberCompletionContext['implicitMembers'];
	projectProcedures?: readonly VbaProcedureSignature[];
	/** Procedure-name strings also need callables declared in the current standard module. */
	macroProcedures?: readonly VbaProcedureSignature[];
	projectSymbols?: IdentifierCompletionContext['projectSymbols'];
	/**
	 * What each referenced VBA project XLIDE read offers, and the order names
	 * are looked up in, so `w.` on a referenced class lists its members as the
	 * diagnostics judge them (issue #1622). Absent until the project is read.
	 */
	referencedProjectSurfaces?: MemberCompletionContext['referencedProjectSurfaces'];
	referencedLookupOrder?: MemberCompletionContext['referencedLookupOrder'];
}

interface CachedEditorProjectContext {
	document: vscode.TextDocument;
	documentVersion: number;
	loadedAt: number;
	context: EditorProjectContext;
}

interface CachedLocalEditorProjectContext extends CachedEditorProjectContext {
	source: string;
}

interface EditorProjectContextBuild {
	document: vscode.TextDocument;
	buildId: number;
	documentVersion: number;
	promise: Promise<EditorProjectContext>;
}

/** Maps a document module to the host type that `Me` denotes inside it. */
function meTypeFor(entry: ModuleEntry | undefined, host?: VbaHostToken): string | undefined {
	if (host === 'vb6') {
		// A VB6 form is a VB.Form (or an MDIForm, as its designer says), not
		// an MSForms.UserForm: its `Me` reaches Caption, Show, Hide and the
		// rest of that surface from the vb6 model. A VB6 project has no
		// document modules, so nothing else carries a `Me` type here.
		// The designer's own class is what the module is, whichever kind the
		// manifest lists: a UserControl's `Me` reaches PropertyChanged and
		// Refresh, a PropertyPage's reaches Changed, exactly as a form's
		// reaches Show. The manifest kind decides only the fallback.
		if (entry?.designerClass) {
			return entry.designerClass;
		}
		if (entry?.type !== 'userform') {
			return undefined;
		}
		return VB6_FORM;
	}
	if (entry?.designerClass) {
		// An Access form or report is its own library's class, so `Me.`
		// reaches RecordSource, Requery and the rest of Access.Form rather
		// than nothing at all. The engine names the class; this only trusts it.
		return entry.designerClass;
	}
	if (entry?.type === 'userform') {
		// A form IS an MSForms.UserForm, so `Me.` reaches Caption, Controls and
		// the rest of that surface as well as the form's own code. Forms are
		// host-independent.
		return USERFORM;
	}
	if (!entry || entry.type !== 'document') {
		return undefined;
	}
	if (host === 'word') {
		return WORD_DOCUMENT;
	}
	if (host !== undefined && host !== 'excel') {
		// PowerPoint has no document modules and other hosts' document
		// surfaces are unmodelled; silence beats a wrong Excel type.
		return undefined;
	}
	switch (documentTypeFor(entry)) {
		case 'workbook':
			return WORKBOOK;
		case 'chart':
			return CHART;
		default:
			return WORKSHEET;
	}
}

/** Maps `Me` to the source-backed current object module when applicable. */
function meProjectTypeFor(entry: ModuleEntry | undefined): string | undefined {
	if (!entry || !['class', 'document', 'userform', 'accessform', 'accessreport'].includes(entry.type)) {
		return undefined;
	}
	return entry.name;
}

/**
 * Builds the lowercased code-name -> host type map for a project. Exported so
 * the semantic-token provider can type code-name receivers (issue #29) from
 * the same host mapping completion and hover use.
 */
export function codeNameHostTypesForModules(
	entries: readonly ModuleEntry[],
	host?: VbaHostToken,
): Record<string, string> {
	const out: Record<string, string> = {};
	for (const entry of entries) {
		if (entry.type !== 'document') {
			continue;
		}
		const meType = meTypeFor(entry, host)
			?? (host === undefined || host === 'excel' ? WORKSHEET : undefined);
		if (meType) {
			out[entry.name.toLowerCase()] = meType;
		}
	}
	return out;
}

function codeNameListFor(entries: ModuleEntry[]): string[] {
	return entries
		.filter((entry) => entry.type === 'document')
		.map((entry) => entry.name);
}

function documentTypeFor(entry: ModuleEntry | undefined): EventHandlerDocumentType | undefined {
	if (!entry || entry.type !== 'document') {
		return undefined;
	}
	return eventHandlerDocumentTypeForContext({
		moduleName: entry.name,
		moduleKind: 'document',
		documentType: entry.documentType,
	});
}

function localDocumentTypeFromModuleName(
	moduleName: string,
	host?: VbaHostToken,
): EventHandlerDocumentType | undefined {
	if (host === 'word') {
		return /^thisdocument$/i.test(moduleName) ? 'document' : undefined;
	}
	if (host !== undefined && host !== 'excel') {
		return undefined;
	}
	if (/^thisworkbook$/i.test(moduleName)) {
		return 'workbook';
	}
	if (/^chart\d*$/i.test(moduleName)) {
		return 'chart';
	}
	if (/^sheet\d+$/i.test(moduleName)) {
		return 'worksheet';
	}
	return undefined;
}

/**
 * The referenced projects the project index already read, with the order the
 * diagnostics look names up in: the references' names, and the host's
 * library name. Nothing is read here; a project not read yet adds nothing.
 */
function referencedProjectContext(
	projectContext: VbaProjectContext,
	host: VbaHostToken | undefined,
): Pick<EditorProjectContext, 'referencedProjectSurfaces' | 'referencedLookupOrder'> {
	const surfaces = projectContext.referencedProjects;
	if (!surfaces?.length) { return {}; }
	const libraries = projectContext.references.length > 0 ? projectContext.references.map((reference) => reference.name) : undefined;
	// Excel's model is the default, which the registry answers as none.
	const hostModel = hostObjectModelForTokens(hostTokensForProject(host, projectContext.references));
	return { referencedProjectSurfaces: surfaces, referencedLookupOrder: { libraries, hostName: hostModel?.hostName ?? 'Excel' } };
}

export function toMemberCompletionContext(ctx: EditorProjectContext): MemberCompletionContext {
	return {
		codeNames: ctx.codeNameMap,
		meType: ctx.meType,
		meProjectType: ctx.meProjectType,
		projectClassMembers: ctx.projectClassMembers,
		projectSymbols: ctx.projectSymbols,
		implicitMembers: ctx.implicitMembers,
		model: ctx.hostModel,
		...(ctx.referencedProjectSurfaces?.length ? {
			referencedProjectSurfaces: ctx.referencedProjectSurfaces,
			referencedLookupOrder: ctx.referencedLookupOrder,
		} : {}),
	};
}

export function toTypeCompletionContext(ctx: EditorProjectContext): TypeCompletionContext {
	return {
		projectTypes: ctx.projectTypes,
		model: ctx.hostModel,
	};
}

export function toIdentifierCompletionContext(ctx: EditorProjectContext): IdentifierCompletionContext {
	return {
		codeNames: ctx.codeNameList,
		codeNameTypes: ctx.codeNameMap,
		moduleName: ctx.moduleName,
		moduleKind: ctx.moduleKind,
		meType: ctx.meType,
		projectMemberSurfaces: ctx.projectClassMembers,
		projectProcedures: ctx.projectProcedures,
		projectSymbols: ctx.projectSymbols,
		model: ctx.hostModel,
	};
}

export function toEventHandlerCompletionContext(ctx: EditorProjectContext): EventHandlerCompletionContext {
	return {
		moduleName: ctx.moduleName,
		moduleKind: ctx.moduleKind,
		documentType: ctx.documentType,
		// A VB6 form's handlers come from its model, not from a table: the
		// form's own class and its controls decide which stubs exist.
		host: ctx.host,
		model: ctx.hostModel,
		meType: ctx.meType,
		implicitMembers: ctx.implicitMembers,
	};
}

export class VbaEditorProjectContextService implements vscode.Disposable {
	private readonly _projectContextCache = new Map<string, CachedEditorProjectContext>();
	private readonly _localContextCache = new Map<string, CachedLocalEditorProjectContext>();
	private readonly _projectContextBuilds = new Map<string, EditorProjectContextBuild>();
	private readonly _projectIndexWarms = new Map<string, Promise<void>>();
	private readonly _projectStaticCache = new WeakMap<VbaProjectContext, {
		host: VbaHostToken | undefined;
		hostModel: HostObjectModel | undefined;
		entriesByLower: Map<string, ModuleEntry>;
		codeNameMap: Record<string, string>;
		codeNameList: string[];
		referenced: Pick<EditorProjectContext, 'referencedProjectSurfaces' | 'referencedLookupOrder'>;
	}>();
	private readonly _derivedModuleCache = new WeakMap<VbaProjectContext, Map<string, { generation: number; context: EditorProjectContext }>>();
	private _nextBuildId = 0;
	private readonly _projectContextWarmTimers = new Map<string, { timer: ReturnType<typeof setTimeout>; document: vscode.TextDocument; documentVersion: number }>();

	private readonly _documentCloseSubscription: vscode.Disposable;
	private _disposed = false;

	constructor(private readonly _projectIndexService: VbaProjectIndexService) {
		this._documentCloseSubscription = vscode.workspace.onDidCloseTextDocument(document => {
			const key = document.uri.toString();
			this._projectContextCache.delete(key);
			this._localContextCache.delete(key);
			this._projectContextBuilds.delete(key);
			const warm = this._projectContextWarmTimers.get(key);
			if (warm) { clearTimeout(warm.timer); }
			this._projectContextWarmTimers.delete(key);
		});
	}

	dispose(): void {
		this._disposed = true;
		this._documentCloseSubscription.dispose();
		this._projectIndexWarms.clear();
		this.invalidate();
	}

	/** Drop derived editor contexts for a project (e.g. after a project change). */
	invalidate(projectPath?: string): void {
		if (projectPath === undefined) {
			this._projectContextCache.clear();
			this._localContextCache.clear();
			this._projectContextBuilds.clear();
			for (const pending of this._projectContextWarmTimers.values()) { clearTimeout(pending.timer); }
			this._projectContextWarmTimers.clear();
		} else {
			this._clearProjectContextCacheForPath(projectPath);
		}
	}

	cachedEditorProjectContext(document: vscode.TextDocument): EditorProjectContext | undefined {
		const cached = this._projectContextCache.get(document.uri.toString());
		if (
			!cached || this._disposed || document.isClosed || cached.document !== document ||
			cached.documentVersion !== document.version ||
			Date.now() - cached.loadedAt > EDITOR_PROJECT_CONTEXT_CACHE_TTL_MS
		) {
			return undefined;
		}
		return cached.context;
	}

	private _storeEditorProjectContext(
		document: vscode.TextDocument,
		context: EditorProjectContext,
		documentVersion = document.version,
	): EditorProjectContext {
		const key = document.uri.toString();
		const existing = this._projectContextCache.get(key);
		if (existing?.document === document && existing.documentVersion > documentVersion) {
			return existing.context;
		}
		this._projectContextCache.set(key, {
			document,
			documentVersion,
			loadedAt: Date.now(),
			context,
		});
		this._pruneEditorProjectContextCache();
		return context;
	}

	private _isCurrentProjectContextBuild(document: vscode.TextDocument, documentVersion: number, buildId: number): boolean {
		const build = this._projectContextBuilds.get(document.uri.toString());
		return !document.isClosed && document.version === documentVersion &&
			build?.document === document && build.buildId === buildId;
	}

	private _pruneEditorProjectContextCache(cache = this._projectContextCache): void {
		const openKeys = new Set(vscode.workspace.textDocuments.map((document) => document.uri.toString()));
		for (const key of cache.keys()) {
			if (!openKeys.has(key)) {
				cache.delete(key);
			}
		}
		const overflow = cache.size - EDITOR_PROJECT_CONTEXT_CACHE_MAX_DOCUMENTS;
		if (overflow <= 0) {
			return;
		}
		for (const key of [...cache.keys()].slice(0, overflow)) {
			cache.delete(key);
		}
	}

	private _clearProjectContextCacheForPath(projectPath: string): void {
		const projectKey = projectIdentityKey(projectPath);
		for (const cache of [this._projectContextCache, this._localContextCache]) {
			for (const key of [...cache.keys()]) {
				const location = moduleLocationOfUri(vscode.Uri.parse(key));
				if (!location || projectIdentityKey(location.projectPath) === projectKey) {
					cache.delete(key);
				}
			}
		}
		for (const [key, pending] of this._projectContextWarmTimers) {
			const location = moduleLocationOfUri(vscode.Uri.parse(key));
			if (!location || projectIdentityKey(location.projectPath) === projectKey) {
				clearTimeout(pending.timer);
				this._projectContextWarmTimers.delete(key);
			}
		}
		for (const key of [...this._projectContextBuilds.keys()]) {
			const location = moduleLocationOfUri(vscode.Uri.parse(key));
			if (!location || projectIdentityKey(location.projectPath) === projectKey) {
				this._projectContextBuilds.delete(key);
			}
		}
	}

	private async _buildEditorProjectContext(
		document: vscode.TextDocument,
		source: string,
	): Promise<EditorProjectContext> {
		if (this._disposed || document.isClosed) { return {}; }
		const cached = this.cachedEditorProjectContext(document);
		if (cached) {
			return cached;
		}
		const buildKey = document.uri.toString();
		const existingBuild = this._projectContextBuilds.get(buildKey);
		if (existingBuild?.document === document && existingBuild.documentVersion === document.version) {
			return existingBuild.promise;
		}
		const documentVersion = document.version;
		const buildId = ++this._nextBuildId;
		const build = this._computeEditorProjectContext(document, source, documentVersion, buildId)
			.finally(() => {
				if (this._projectContextBuilds.get(buildKey)?.promise === build) {
					this._projectContextBuilds.delete(buildKey);
				}
			});
		this._projectContextBuilds.set(buildKey, { document, buildId, documentVersion, promise: build });
		return build;
	}

	private async _computeEditorProjectContext(
		document: vscode.TextDocument,
		source: string,
		documentVersion: number,
		buildId: number,
	): Promise<EditorProjectContext> {
		const location = moduleLocationOfDocument(document);
		if (!location) {
			try {
				const project = await buildLiveVbaProjectIndexAsync(
					[{ moduleName: 'Module', moduleKind: 'standard', source: blankDesignerHeader(source) }],
				);
				if (!this._isCurrentProjectContextBuild(document, documentVersion, buildId)) {
					return this.cachedEditorProjectContext(document) ?? {};
				}
				const context = projectEditorSymbolContextForModule(project, 'Module');
				return this._storeEditorProjectContext(document, {
					moduleName: 'Module',
					moduleKind: 'standard',
					projectTypes: context.analysisOptions.projectTypes,
					projectClassMembers: context.analysisOptions.projectClassMembers,
					implicitMembers: context.analysisOptions.implicitMembers,
					projectProcedures: context.externalProjectProcedures,
					macroProcedures: project.visibleProcedureSignatures('Module'),
					projectSymbols: context.externalProjectSymbols,
				}, documentVersion);
			} catch {
				return {};
			}
		}

		try {
			const decoded = location;
			// The shared project context already folds in the open editors'
			// text (including this document) one changed module at a time.
			const projectContext = await this._projectIndexService.contextForProject(
				decoded.projectPath,
				'live',
			);
			if (!this._isCurrentProjectContextBuild(document, documentVersion, buildId)) {
				return this.cachedEditorProjectContext(document) ?? {};
			}
			return this._contextFromProject(document, decoded.projectPath, decoded.moduleName, projectContext, documentVersion);
		} catch {
			return {};
		}
	}

	/** Serve current loaded project facts immediately after a document version changes. */
	readyEditorProjectContext(document: vscode.TextDocument): EditorProjectContext | undefined {
		if (this._disposed || document.isClosed) { return undefined; }
		const location = moduleLocationOfDocument(document);
		if (!location) { return undefined; }
		const project = this._projectIndexService.cachedContextForProject?.(location.projectPath);
		if (!project) { return undefined; }
		return this._contextFromProject(document, location.projectPath, location.moduleName, project, document.version);
	}

	private _contextFromProject(document: vscode.TextDocument, projectPath: string, moduleName: string,
		projectContext: VbaProjectContext, documentVersion: number): EditorProjectContext {
		const moduleKey = moduleName.toLowerCase();
		const generation = projectContext.generation;
		if (generation !== undefined) {
			const derived = this._derivedModuleCache.get(projectContext)?.get(moduleKey);
			if (derived && derived.generation === generation) {
				return this._storeEditorProjectContext(document, derived.context, documentVersion);
			}
		}
		let staticCtx = this._projectStaticCache.get(projectContext);
		if (!staticCtx) {
			const host = hostTokenForFileName(projectPath);
			const allEntries: ModuleEntry[] = [...projectContext.moduleMetadata.values()].map(
				(metadata) => ({
					name: metadata.moduleName,
					type: metadata.moduleType ?? 'standard',
					documentType: metadata.documentType,
					designerClass: metadata.designerClass,
				}),
			);
			const entriesByLower = new Map<string, ModuleEntry>();
			for (const entry of allEntries) {
				entriesByLower.set(entry.name.toLowerCase(), entry);
			}
			staticCtx = {
				host,
				hostModel: hostObjectModelForTokens(
					hostTokensForProject(host, projectContext.references),
				),
				entriesByLower,
				codeNameMap: codeNameHostTypesForModules(allEntries, host),
				codeNameList: codeNameListFor(allEntries),
				referenced: referencedProjectContext(projectContext, host),
			};
			this._projectStaticCache.set(projectContext, staticCtx);
		}
		const current = staticCtx.entriesByLower.get(moduleKey);
		const moduleKind = moduleKindFromType(current?.type);
		const context = projectEditorSymbolContextForModule(
			projectContext.project,
			moduleName,
		);
		const built: EditorProjectContext = {
			moduleName: moduleName,
			moduleKind,
			host: staticCtx.host,
			// The project's references decide which object models answer
			// here: a document that references Excel can name its types.
			hostModel: staticCtx.hostModel,
			documentType: documentTypeFor(current),
			codeNameMap: staticCtx.codeNameMap,
			codeNameList: staticCtx.codeNameList,
			meType: meTypeFor(current, staticCtx.host),
			meProjectType: meProjectTypeFor(current),
			projectTypes: context.analysisOptions.projectTypes,
			projectClassMembers: context.analysisOptions.projectClassMembers,
			implicitMembers: context.analysisOptions.implicitMembers,
			projectProcedures: context.externalProjectProcedures,
			macroProcedures: moduleKind === 'standard' ? projectContext.project.visibleProcedureSignatures(moduleName) : context.externalProjectProcedures,
			projectSymbols: context.externalProjectSymbols,
			...staticCtx.referenced,
		};
		if (generation !== undefined) {
			let perModule = this._derivedModuleCache.get(projectContext);
			if (!perModule) {
				perModule = new Map();
				this._derivedModuleCache.set(projectContext, perModule);
			}
			perModule.set(moduleKey, { generation, context: built });
		}
		return this._storeEditorProjectContext(document, built, documentVersion);
	}

	/**
	 * Warms the shared project index for `document`'s project in the background
	 * without tying it to `document.version`. Subsequent keystrokes in the
	 * active module never cancel this load, so once the project index finishes
	 * loading, `readyEditorProjectContext(document)` immediately serves full
	 * cross-module symbols (including sibling module names) synchronously.
	 */
	warmProjectIndex(document: vscode.TextDocument): void {
		if (this._disposed || document.isClosed) { return; }
		const location = moduleLocationOfDocument(document);
		if (!location) { return; }
		if (this._projectIndexService.cachedContextForProject?.(location.projectPath)) {
			return;
		}
		const projectKey = projectIdentityKey(location.projectPath);
		if (this._projectIndexWarms.has(projectKey)) {
			return;
		}
		// Defer to the next turn so project loading never runs synchronously
		// ahead of an available completion or hover response.
		const warm = new Promise<void>((resolve) => {
			setTimeout(() => {
				if (this._disposed) {
					resolve();
					return;
				}
				void this._projectIndexService.contextForProject(location.projectPath, 'live')
					.then(() => resolve(), () => resolve());
			}, 0);
		}).finally(() => {
			if (this._projectIndexWarms.get(projectKey) === warm) {
				this._projectIndexWarms.delete(projectKey);
			}
		});
		this._projectIndexWarms.set(projectKey, warm);
	}

	warmEditorProjectContext(document: vscode.TextDocument, source: string): void {
		if (this._disposed || document.isClosed) { return; }
		if (moduleLocationOfDocument(document)) {
			// Project-backed modules share one project-level warm that survives
			// per-keystroke version bumps; once loaded, readyEditorProjectContext
			// serves the full cross-module context synchronously.
			this.warmProjectIndex(document);
			return;
		}
		const key = document.uri.toString();
		const documentVersion = document.version;
		const build = this._projectContextBuilds.get(key);
		const warm = this._projectContextWarmTimers.get(key);
		if ((build?.document === document && build.documentVersion === documentVersion) ||
			(warm?.document === document && warm.documentVersion === documentVersion)) {
			return;
		}
		const pending = this._projectContextWarmTimers.get(key);
		if (pending) { clearTimeout(pending.timer); }
		// Start after the provider response, so project-index work cannot run
		// synchronously in front of results already available from the module.
		const timer = setTimeout(() => {
			this._projectContextWarmTimers.delete(key);
			if (document.isClosed || document.version !== documentVersion) { return; }
			void this._buildEditorProjectContext(document, source).catch(() => {
				/* best-effort cache warm */
			});
		}, 0);
		this._projectContextWarmTimers.set(key, { timer, document, documentVersion });
	}

	/** Await the shared load without a timeout; callers must discard superseded results. */
	buildEditorProjectContext(document: vscode.TextDocument, source: string): Promise<EditorProjectContext> {
		return this._buildEditorProjectContext(document, source);
	}

	async buildEditorProjectContextWithin(
		document: vscode.TextDocument,
		source: string,
		timeoutMs: number,
	): Promise<EditorProjectContext | undefined> {
		const build = this._buildEditorProjectContext(document, source);
		let timeout: ReturnType<typeof setTimeout> | undefined;
		try {
			return await new Promise<EditorProjectContext | undefined>((resolve) => {
				let settled = false;
				const finish = (value: EditorProjectContext | undefined): void => {
					if (settled) {
						return;
					}
					settled = true;
					if (timeout) {
						clearTimeout(timeout);
					}
					resolve(value);
				};
				timeout = setTimeout(() => finish(undefined), timeoutMs);
				build.then(finish, () => finish(undefined));
			});
		} finally {
			if (timeout) {
				clearTimeout(timeout);
			}
		}
	}

	cheapEditorProjectContext(document: vscode.TextDocument): EditorProjectContext {
		return this._localModuleIdentity(document);
	}

	/** Reuse the local symbol snapshot across completion/hover requests for unchanged text. */
	localEditorProjectContext(document: vscode.TextDocument, source: string, bareIdentifierStatement = false): EditorProjectContext {
		if (bareIdentifierStatement) {
			const identity = this._localModuleIdentity(document);
			if (identity.moduleKind === 'standard') {
				// Bare identifiers get current-module declarations from the shared
				// editor symbol snapshot. A one-module project has no external
				// declarations; only its module name/documentation adds a row.
				const symbols = editorModuleSymbols(identity.moduleName, identity.moduleKind, source);
				return { ...identity, projectClassMembers: [{ name: identity.moduleName,
					moduleName: identity.moduleName, kind: 'standardModule', members: [], doc: symbols.root.doc }] };
			}
		}
		const key = document.uri.toString();
		const cached = this._localContextCache.get(key);
		if (!document.isClosed && cached?.document === document && cached.documentVersion === document.version && cached.source === source &&
			Date.now() - cached.loadedAt <= EDITOR_PROJECT_CONTEXT_CACHE_TTL_MS) {
			return cached.context;
		}
		const context = this._buildLocalEditorProjectContext(document, source);
		if (!document.isClosed) {
			this._localContextCache.set(key, { document, documentVersion: document.version, source, loadedAt: Date.now(), context });
			this._pruneEditorProjectContextCache(this._localContextCache);
		}
		return context;
	}

	private _buildLocalEditorProjectContext(
		document: vscode.TextDocument,
		source: string,
	): EditorProjectContext {
		const identity = this._localModuleIdentity(document);
		try {
			const project = buildLiveVbaProjectIndex([{
				moduleName: identity.moduleName,
				moduleKind: identity.moduleKind,
				source,
			}]);
			const context = projectEditorSymbolContextForModule(project, identity.moduleName);
			return {
				moduleName: identity.moduleName,
				moduleKind: identity.moduleKind,
				host: identity.host,
				hostModel: identity.hostModel,
				documentType: identity.documentType,
				meType: identity.meType,
				meProjectType: identity.meProjectType,
				projectTypes: context.analysisOptions.projectTypes,
				projectClassMembers: context.analysisOptions.projectClassMembers,
				implicitMembers: context.analysisOptions.implicitMembers,
				projectProcedures: context.externalProjectProcedures,
				macroProcedures: identity.moduleKind === 'standard' ? project.visibleProcedureSignatures(identity.moduleName) : context.externalProjectProcedures,
				projectSymbols: context.externalProjectSymbols,
			};
		} catch {
			return {
				moduleName: identity.moduleName,
				moduleKind: identity.moduleKind,
				host: identity.host,
				hostModel: identity.hostModel,
				documentType: identity.documentType,
				meType: identity.meType,
				meProjectType: identity.meProjectType,
			};
		}
	}

	private _localModuleIdentity(document: vscode.TextDocument): {
		moduleName: string;
		moduleKind: ModuleSymbolKind;
		host?: VbaHostToken;
		hostModel?: HostObjectModel;
		documentType?: EventHandlerDocumentType;
		meType?: string;
		meProjectType?: string;
	} {
		let moduleName = 'Module';
		let host: VbaHostToken | undefined;
		const location = moduleLocationOfDocument(document);
		if (location) {
			moduleName = location.moduleName;
			host = hostTokenForFileName(location.projectPath);
		}
		const documentType = localDocumentTypeFromModuleName(moduleName, host);
		const moduleKind: ModuleSymbolKind = documentType ? 'document' : 'standard';
		return {
			moduleName,
			moduleKind,
			host,
			hostModel: hostObjectModelForToken(host),
			documentType,
			meType: documentType === 'workbook'
				? WORKBOOK
				: documentType === 'chart'
					? CHART
					: documentType === 'worksheet'
						? WORKSHEET
						: documentType === 'document'
							? WORD_DOCUMENT
							: undefined,
			meProjectType: moduleKind === 'document' ? moduleName : undefined,
		};
	}
}
