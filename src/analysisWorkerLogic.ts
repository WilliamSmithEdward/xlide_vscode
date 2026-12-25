// Pure request handler for the analysis worker: all state and behavior live
// here (unit-testable in-process); the worker entry is a thin parentPort shim.
// Must stay free of any `vscode` import - it runs on a worker thread.

import { analyzeVbaModuleSource } from './vbaModuleAnalysis';
import { errorMessage } from './util/errors';
import type { ModuleRulesIncrementalState } from './analyzer';
import {
	buildVbaProjectIndex,
	projectAnalysisOptionsForModule,
	projectProcedureSignatures,
	projectAnalysisOptionsLentBy,
	setVbaProjectModule,
	type VbaProjectAnalysisOptions,
	type VbaProjectModuleInput,
	type VbaProjectIndexBuildOptions,
} from './vbaProjectAnalysis';
import type {
	AnalysisWorkerRequest,
	AnalysisWorkerResponse,
	WorkerImplicitMember,
	WorkerSeedModule,
} from './analysisWorkerProtocol';
import type { ModuleSymbolKind } from './analyzer/symbols/symbolModel';
import { parseProjectConditionalConstants, setAnalyzerMessages, type EventHandlerDocumentType } from './analyzer';
import type { DiagnosticSeverityOverrides } from './analyzer/diagnostics/analysisContext';
import { AnalysisCancelled, checkAnalysisCancellation } from './analyzer/diagnostics/analysisCancellation';
import { evictOldest } from './util/boundedMap';

const MAX_WORKBOOKS = 24;
const MAX_CACHED_DOCS = 64;

interface ProjectState {
	generation: number;
	modules: WorkerSeedModule[];
	project: ReturnType<typeof buildVbaProjectIndex>;
	procedures: ReturnType<typeof projectProcedureSignatures>;
	/**
	 * The options of the modules analyzed most recently, by module name
	 * (lowercased), least recent first; at most {@link OPTIONS_KEPT}. Each
	 * holds sets of every name visible to its module, so keeping one for
	 * every module grew with the square of the module count (issue #1744).
	 * An evicted module's options are rebuilt from the index on its next
	 * request, a few milliseconds at 300 modules.
	 */
	optionsByModule: Map<string, VbaProjectAnalysisOptions>;
	/**
	 * Digest of the cross-module surface each module actually consumes,
	 * memoized beside its options (issue #42). Incremental reuse keys on this
	 * rather than on the seed's generation counter: a generation changes on
	 * every re-seed, including re-seeds caused by an edit in another module
	 * that cannot affect this one, and discarding the state costs a full
	 * re-analysis of every module in the project.
	 */
	surfaceDigestByModule: Map<string, string>;
	/** What the surface digests of this seed have hashed so far. */
	itemHashes: ItemHashes;
	/** Host-supplied designer members, per seeded module name (lowercased). */
	implicitMembersByModule: Map<string, WorkerImplicitMember[]>;
	/**
	 * The exported-signature half of the surface digest. Identical for every
	 * module in the project, so it is folded once per seed rather than once
	 * per module - folding it per module cost more than building the options
	 * it summarises (measured 8.6 ms/module on a 40-module project).
	 */
	proceduresDigest: string;
	/**
	 * The constants the index was built under, as the fingerprint keys them:
	 * a re-seed that changes only these changes no surface the digest folds.
	 */
	constantsKey: string;
	/**
	 * What each module lends the others, by module name (lowercased), for
	 * the modules a re-seed has compared so far. See {@link lendingDigest}.
	 */
	lendingByModule: Map<string, string>;
}

/**
 * How many modules' options a seed keeps: the editors a user has open and
 * switches between, with room to spare. Exported for the tests.
 */
export const OPTIONS_KEPT = 16;

/** A seeded module as the project index takes it. */
function projectModuleInput(module: WorkerSeedModule): VbaProjectModuleInput {
	return {
		moduleName: module.moduleName,
		source: module.source,
		type: module.type,
		documentType: module.documentType as EventHandlerDocumentType | undefined,
		// Folded into the form's member surface, so a CALLER module's
		// qualified `EntryForm.NameBox` resolves - not only the form's
		// own code-behind (#22).
		implicitMembers: module.implicitMembers,
		predeclaredId: module.predeclaredId,
		designerClass: module.designerClass,
	};
}

/** The same modules in the same order, which is the order the index keeps. */
function sameModuleNames(before: readonly WorkerSeedModule[], after: readonly WorkerSeedModule[]): boolean {
	return before.length === after.length && before.every((module, i) => module.moduleName === after[i].moduleName);
}

/** Whether the index would set this module just as it did before. */
function sameSeedModule(before: WorkerSeedModule, after: WorkerSeedModule): boolean {
	return before.source === after.source
		&& before.type === after.type
		&& before.documentType === after.documentType
		&& before.predeclaredId === after.predeclaredId
		&& before.designerClass === after.designerClass
		&& JSON.stringify(before.implicitMembers) === JSON.stringify(after.implicitMembers);
}

export class AnalysisWorkerState {
	private readonly _workbooks = new Map<string, ProjectState>();
	private readonly _incrementalByDoc = new Map<string, ModuleRulesIncrementalState>();
	// The local and full live passes often request the identical snapshot.
	// Incremental rules still repeat all eager module checks, so keep one exact
	// completed result per document, separately from procedure-level reuse.
	private readonly _completedByDoc = new Map<string, {
		projectKey: string | undefined;
		source: string;
		fingerprint: readonly unknown[];
		activeIncompleteExpressionOffset: number | undefined;
		result: Extract<AnalysisWorkerResponse, { kind: 'result' }>;
	}>();

	handle(request: AnalysisWorkerRequest): AnalysisWorkerResponse | undefined {
		switch (request.kind) {
			case 'seed': {
				const conditionalCompilation = {
					compilerConstants: request.compilerConstants,
					projectConstants: parseProjectConditionalConstants(request.conditionalConstants),
				};
				const constantsKey = JSON.stringify(conditionalCompilation);
				const previous = this._workbooks.get(request.projectKey);
				let project: ProjectState['project'];
				let lendingByModule: Map<string, string> | undefined;
				let lendsAsBefore = false;
				const changed = new Set<string>();
				if (previous && previous.constantsKey === constantsKey && sameModuleNames(previous.modules, request.modules)) {
					// A host re-seeds after every edit. With the same modules
					// under the same constants, only the modules whose input
					// changed are parsed again (issue #1763).
					project = previous.project;
					lendingByModule = new Map(previous.lendingByModule);
					lendsAsBefore = true;
					try {
						request.modules.forEach((module, i) => {
							if (sameSeedModule(previous.modules[i], module)) { return; }
							const key = module.moduleName.toLowerCase();
							changed.add(key);
							// An edit that changes nothing another module sees, a
							// line in a procedure body most often, leaves every other
							// module's options as they were (issue #1766).
							const before = lendingByModule!.get(key) ?? lendingDigest(previous.modules[i], conditionalCompilation);
							setVbaProjectModule(project, projectModuleInput(module));
							const after = lendingDigest(module, conditionalCompilation);
							lendsAsBefore &&= before !== undefined && before === after;
							if (after === undefined) { lendingByModule!.delete(key); } else { lendingByModule!.set(key, after); }
						});
					} catch {
						// Part updated is no index: drop the broken entry so the
						// next analyze request returns needSeed instead of crashing
						// the worker thread for the rest of the session.
						this._workbooks.delete(request.projectKey);
						return undefined;
					}
				} else {
					// A project built anew answers nothing the last one did. An
					// update in place keeps the completed answers: each one is
					// reused only while its module's text and its fingerprint,
					// the surface digest included, are as they were.
					for (const [key, completed] of this._completedByDoc) {
						if (completed.projectKey === request.projectKey) { this._completedByDoc.delete(key); }
					}
					try {
						project = buildVbaProjectIndex(request.modules.map(projectModuleInput), undefined, {
							// Both halves must be built under the same constants: giving
							// them to the rules alone would leave a branch dropped from
							// the symbols still being analyzed (issues/63). The host's
							// compiler constants go with them, so a 32-bit host's
							// `Win64 = 0` reaches the rules too (#1712).
							conditionalCompilation,
						});
					} catch {
						this._workbooks.delete(request.projectKey);
						return undefined;
					}
				}
				// The changed modules' own options move with their text, so
				// those are built again; every other module keeps its own.
				const kept = <T>(map: Map<string, T>): Map<string, T> =>
					new Map([...map].filter(([key]) => !changed.has(key)));
				const carried = lendsAsBefore ? previous : undefined;
				this._workbooks.delete(request.projectKey);
				this._workbooks.set(request.projectKey, {
					generation: request.generation,
					modules: request.modules,
					project,
					procedures: projectProcedureSignatures(project),
					optionsByModule: carried ? kept(carried.optionsByModule) : new Map(),
					surfaceDigestByModule: carried ? kept(carried.surfaceDigestByModule) : new Map(),
					itemHashes: carried?.itemHashes ?? new WeakMap(),
					proceduresDigest: carried?.proceduresDigest ?? '',
					lendingByModule: lendingByModule ?? new Map(),
					constantsKey,
					implicitMembersByModule: new Map(
						request.modules
							.filter((m) => m.implicitMembers !== undefined)
							.map((m) => [m.moduleName.toLowerCase(), m.implicitMembers as WorkerImplicitMember[]]),
					),
				});
				if (this._workbooks.size > MAX_WORKBOOKS) {
					const oldest = this._workbooks.keys().next().value;
					if (oldest !== undefined) {
						this._workbooks.delete(oldest);
						const oldestPrefix = `${oldest}:`;
						for (const [docKey, completed] of this._completedByDoc) {
							if (completed.projectKey === oldest || docKey.startsWith(oldestPrefix)) {
								this._completedByDoc.delete(docKey);
								this._incrementalByDoc.delete(docKey);
							}
						}
						for (const docKey of this._incrementalByDoc.keys()) {
							if (docKey.startsWith(oldestPrefix)) {
								this._incrementalByDoc.delete(docKey);
							}
						}
					}
				}
				return undefined;
			}
			case 'forget': {
				this._incrementalByDoc.delete(request.docKey);
				this._completedByDoc.delete(request.docKey);
				return undefined;
			}
			case 'setMessages': {
				setAnalyzerMessages(request.messages);
				this._incrementalByDoc.clear();
				this._completedByDoc.clear();
				return undefined;
			}
			case 'analyze': {
				try {
					return this._analyze(request);
				} catch (err) {
					if (err instanceof AnalysisCancelled) { return { kind: 'cancelled', requestId: request.requestId, docKey: request.docKey }; }
					return {
						kind: 'error',
						requestId: request.requestId,
						docKey: request.docKey,
						message: errorMessage(err),
					};
				}
			}
		}
	}

	private _analyze(
		request: Extract<AnalysisWorkerRequest, { kind: 'analyze' }>,
	): AnalysisWorkerResponse {
		const cancellation = { isCancelled: request.cancellationSignal ? () => Atomics.load(request.cancellationSignal!, 0) !== 0 : undefined };
		checkAnalysisCancellation(cancellation);
		let projectOptions: VbaProjectAnalysisOptions = {};
		let seededImplicitMembers: WorkerImplicitMember[] | undefined;
		let surfaceDigest = '';
		let constantsKey = '';
		if (request.projectKey === undefined) {
			// A project-backed analyze takes its constants from the seed, which
			// built the index under them; only a standalone one reads its own.
			if (request.compilerConstants !== undefined) {
				projectOptions = { conditionalCompilation: { compilerConstants: request.compilerConstants } };
				constantsKey = JSON.stringify(projectOptions.conditionalCompilation);
			}
		} else {
			const state = this._workbooks.get(request.projectKey);
			if (!state || (request.generation !== undefined && state.generation !== request.generation)) {
				return {
					kind: 'needSeed',
					requestId: request.requestId,
					docKey: request.docKey,
					projectKey: request.projectKey,
				};
			}
			const moduleKey = request.moduleName.toLowerCase();
			let options = state.optionsByModule.get(moduleKey);
			if (options) {
				// Most recent last.
				state.optionsByModule.delete(moduleKey);
			} else {
				options = projectAnalysisOptionsForModule(
					state.project,
					request.moduleName,
					state.procedures,
				);
				if (state.proceduresDigest === '') {
					state.proceduresDigest = exportedProcedureDigest(options.projectProcedures, state.itemHashes);
				}
				// The per-module half covers only what visibility filtering makes
				// specific to this module; the shared half rides along (issue #42).
				// A rebuild after eviction gives the same options, so the digest
				// is folded once per seed.
				if (!state.surfaceDigestByModule.has(moduleKey)) {
					state.surfaceDigestByModule.set(
						moduleKey,
						`${state.proceduresDigest}/${moduleSurfaceDigest(options, state.itemHashes)}`,
					);
				}
			}
			state.optionsByModule.set(moduleKey, options);
			for (const oldest of state.optionsByModule.keys()) {
				if (state.optionsByModule.size <= OPTIONS_KEPT) { break; }
				state.optionsByModule.delete(oldest);
			}
			projectOptions = options;
			surfaceDigest = state.surfaceDigestByModule.get(moduleKey) ?? '';
			constantsKey = state.constantsKey;
			seededImplicitMembers = state.implicitMembersByModule.get(moduleKey);
		}

		// A form's controls reach the analysis from whoever actually knows them:
		// the request (a host reading the live designer), else the seed, else
		// the worker's own parse of a `.frm` header. The first two are the only
		// route for a host that seeds CodeModule text, which carries no header.
		const implicitMembers = request.implicitMembers
			?? seededImplicitMembers
			?? projectOptions.implicitMembers;
		if (implicitMembers !== projectOptions.implicitMembers) {
			projectOptions = { ...projectOptions, implicitMembers };
		}

		const fingerprint = [
			request.errorsOnly === true,
			request.moduleName,
			request.projectKey ?? '',
			// The project surface this module consumes, NOT the seed's
			// generation: a re-seed with unchanged cross-module content keeps
			// every module's incremental state, while a changed signature,
			// type or member surface still invalidates it (issue #42).
			surfaceDigest,
			// The `#If` constants decide which code is analyzed at all, and the
			// host's decide what Win64 means to the rules (#1712).
			constantsKey,
			JSON.stringify(request.severityOverrides ?? null),
			request.moduleType ?? '',
			request.moduleKind ?? '',
			request.documentType ?? '',
			// A host change re-types every host lookup in the module, and so
			// does a reference, which brings another application's types in.
			request.host ?? '',
			(request.referencedHosts ?? []).join('+'),
			request.referencedLibraries === undefined ? '' : `refs:${request.referencedLibraries.join('+')}`,
			(request.referencedProjects ?? []).join('+'),
			request.projectName ?? '',
			JSON.stringify(request.referencedProjectSurfaces ?? null),
			// Editing the designer changes diagnostics without changing a line
			// of code, so incremental reuse has to see the control list.
			JSON.stringify(implicitMembers ?? null),
			// The class the designer makes the module is part of its scope.
			request.designerClass ?? '',
			// Saving the workbook with a sheet added or renamed changes what
			// `ThisWorkbook.Sheets("x")` reaches without changing a line of code.
			JSON.stringify(request.workbookSheets ?? null),
		] as const;
		const completed = this._completedByDoc.get(request.docKey);
		if (completed && completed.source === request.source
			&& completed.activeIncompleteExpressionOffset === request.activeIncompleteExpressionOffset
			&& completed.fingerprint.length === fingerprint.length
			&& completed.fingerprint.every((value, i) => Object.is(value, fingerprint[i]))) {
			return { ...completed.result, requestId: request.requestId };
		}

		const result = analyzeVbaModuleSource({
			...cancellation,
			errorsOnly: request.errorsOnly,
			source: request.source,
			moduleName: request.moduleName,
			moduleType: request.moduleType,
			host: request.host,
			referencedHosts: request.referencedHosts,
			referencedLibraries: request.referencedLibraries,
			referencedProjects: request.referencedProjects,
			projectName: request.projectName,
			referencedProjectSurfaces: request.referencedProjectSurfaces,
			designerClass: request.designerClass,
			workbookSheets: request.workbookSheets,
			moduleKind: request.moduleKind as ModuleSymbolKind | undefined,
			documentType: request.documentType as EventHandlerDocumentType | undefined,
			severityOverrides: request.severityOverrides as DiagnosticSeverityOverrides | undefined,
			...projectOptions,
			activeIncompleteExpressionOffset: request.activeIncompleteExpressionOffset,
			rulesIncremental: {
				state: this._incrementalByDoc.get(request.docKey),
				fingerprint,
			},
		});
		checkAnalysisCancellation(cancellation);
		if (result.rulesIncrementalState) {
			this._incrementalByDoc.delete(request.docKey);
			this._incrementalByDoc.set(request.docKey, result.rulesIncrementalState);
			evictOldest(this._incrementalByDoc, MAX_CACHED_DOCS);
		}
		const response: Extract<AnalysisWorkerResponse, { kind: 'result' }> = {
			kind: 'result',
			requestId: request.requestId,
			docKey: request.docKey,
			diagnostics: result.diagnostics,
			suppressedDiagnostics: result.suppressedDiagnostics,
			incrementalMode: result.rulesIncrementalMode,
			...(result.analysisFailures ? { analysisFailures: result.analysisFailures } : {}),
		};
		if (!result.analysisFailures?.length) {
			this._completedByDoc.delete(request.docKey);
			this._completedByDoc.set(request.docKey, {
				projectKey: request.projectKey,
				source: request.source, fingerprint,
				activeIncompleteExpressionOffset: request.activeIncompleteExpressionOffset,
				result: response,
			});
			evictOldest(this._completedByDoc, MAX_CACHED_DOCS);
		} else {
			this._completedByDoc.delete(request.docKey);
		}
		return response;
	}
}

/**
 * Order-independent content fold, used by both halves of the surface digest.
 *
 * Two accumulators rather than one: a 32-bit sum collides far too readily for
 * a key that decides whether a stale diagnostic is allowed to survive, so a
 * second, differently-weighted accumulator widens the state to 64 bits at the
 * cost of one multiply per item.
 */
class SurfaceFold {
    private _items = 0;
    private _sum = 0;
    private _mixed = 0;

    add(text: string): void {
        this.addHashed(textHash(text), text.length);
    }

    addHashed(value: number, length: number): void {
        this._items += 1;
        this._sum = (this._sum + value) >>> 0;
        this._mixed = (this._mixed ^ Math.imul(value ^ length, 0x9e3779b1)) >>> 0;
    }

    toString(): string {
        return `${this._items}:${this._sum.toString(36)}:${this._mixed.toString(36)}`;
    }
}

/** FNV-1a over a text's UTF-16 code units. */
function textHash(text: string): number {
    let hash = 0x811c9dc5;
    for (let i = 0; i < text.length; i += 1) {
        hash ^= text.charCodeAt(i);
        hash = Math.imul(hash, 0x01000193);
    }
    return hash >>> 0;
}

/**
 * Each folded object's hash and text length, for one seed, and a
 * collection's whole fold. The options of every module share the index's
 * symbols and member surfaces, so each is written out once per seed rather
 * than once per module that sees it.
 */
type ItemHashes = WeakMap<object, ItemHash>;
type ItemHash = readonly [hash: number, length: number, collectionFold?: string];

/**
 * The project's exported procedure signatures - what a call site in ANY module
 * is checked against. Identical for every module, so the worker folds it once
 * per seed (issue #42).
 */
function exportedProcedureDigest(
    projectProcedures: VbaProjectAnalysisOptions['projectProcedures'],
    hashes: ItemHashes,
): string {
    const fold = new SurfaceFold();
    for (const [key, signatures] of projectProcedures ?? []) {
        for (const signature of signatures) {
            const [hash, length] = optionHash(signature, hashes);
            fold.addHashed(mixHashes(textHash(key), hash), length);
        }
    }
    return fold.toString();
}

/**
 * Options the digest leaves to another part of the fingerprint: the shared
 * procedure half, the designer's controls and the `#If` constants.
 */
const DIGESTED_ELSEWHERE: ReadonlySet<string> = new Set(['projectProcedures', 'implicitMembers', 'conditionalCompilation']);

/**
 * What a module lends every other module's options, as a digest, or
 * undefined where the index could not answer for it. Equal before and after
 * an edit, every other module's options are as they were (issue #1766).
 * Where a declaration sits is left out, as {@link moduleSurfaceDigest} leaves
 * it out: no finding elsewhere depends on it.
 */
function lendingDigest(
    module: WorkerSeedModule,
    conditionalCompilation: VbaProjectIndexBuildOptions['conditionalCompilation'],
): string | undefined {
    const lent = projectAnalysisOptionsLentBy(projectModuleInput(module), { conditionalCompilation });
    if (lent.projectContextFailure !== undefined) { return undefined; }
    return moduleSurfaceDigest(lent, new WeakMap(), NOTHING_LEFT_OUT);
}

const NOTHING_LEFT_OUT: ReadonlySet<string> = new Set();

/**
 * The half of the cross-module surface that visibility filtering makes specific
 * to one module: everything else the project index hands its analysis.
 *
 * Every option and every field is folded, because a fact left out lets a
 * re-seed that changed it reuse the analysis made before. A hand-picked list
 * left out a member's setters, so a removed Property Let went unnoticed
 * (issue #1761). Only where a declaration sits is left out: no finding in
 * this module depends on it, and folding it would discard every module's
 * state on an edit that moves lines elsewhere (issue #42).
 *
 * Order-independent by construction, because the project index builds these by
 * walking modules and a re-seed must not invalidate on iteration order alone.
 */
function moduleSurfaceDigest(
    options: VbaProjectAnalysisOptions,
    hashes: ItemHashes,
    leftOut: ReadonlySet<string> = DIGESTED_ELSEWHERE,
): string {
    const fold = new SurfaceFold();
    for (const [option, value] of Object.entries(options)) {
        if (value === undefined || leftOut.has(option)) { continue; }
        // A collection goes in as its whole fold, which keeps the 64 bits
        // that tell one set of names from another.
        const [hash, length, collectionFold] = optionHash(value, hashes);
        if (collectionFold === undefined) {
            fold.addHashed(mixHashes(textHash(option), hash), length);
        } else {
            fold.add(`${option}=${collectionFold}`);
        }
    }
    return fold.toString();
}

function mixHashes(first: number, second: number): number {
    return Math.imul(first ^ Math.imul(second, 0x9e3779b1), 0x01000193) >>> 0;
}

/**
 * The hash of one option's value. A collection is folded without regard to
 * order, and one the index shares between modules, like the project's
 * runnable procedures, is folded once per seed.
 */
function optionHash(value: unknown, hashes: ItemHashes): ItemHash {
    if (value === null || typeof value !== 'object') {
        return new ValueHasher(hashes).value(value).result();
    }
    const known = hashes.get(value);
    if (known) { return known; }
    let result: ItemHash;
    if (value instanceof Map || value instanceof Set || Array.isArray(value)) {
        const fold = new SurfaceFold();
        if (value instanceof Map) {
            for (const [key, item] of value) {
                const [keyHash] = optionHash(key, hashes);
                const [hash, length] = optionHash(item, hashes);
                fold.addHashed(mixHashes(keyHash, hash), length);
            }
        } else {
            for (const item of value) {
                const [hash, length] = optionHash(item, hashes);
                fold.addHashed(hash, length);
            }
        }
        const folded = `${value instanceof Map ? 'M' : 'S'}${fold.toString()}`;
        result = [...new ValueHasher(hashes).text(folded).result(), folded];
    } else {
        result = new ValueHasher(hashes).value(value).result();
    }
    hashes.set(value, result);
    return result;
}

/** Where a declaration sits, which {@link ValueHasher} leaves out. */
function isLocationKey(key: string): boolean {
    return key.endsWith('Span') || key === 'definitions' || key === 'doc';
}

/**
 * FNV-1a over a value as if written out, without building the text, and
 * without its {@link isLocationKey} keys. A string goes in with its length,
 * so no two values run together. A set or map nested in an object is folded
 * without regard to order. An object's keys keep their order: the index
 * builds the same content with the same keys in the same order.
 */
class ValueHasher {
    private _hash = 0x811c9dc5;
    private _length = 0;

    constructor(private readonly _hashes: ItemHashes) {}

    text(text: string): this {
        let hash = this._hash;
        for (let i = 0; i < text.length; i += 1) {
            hash ^= text.charCodeAt(i);
            hash = Math.imul(hash, 0x01000193);
        }
        this._hash = hash;
        this._length += text.length;
        return this;
    }

    value(value: unknown): this {
        if (typeof value === 'string') {
            return this.text(`s${value.length}:`).text(value);
        }
        if (value === null || typeof value !== 'object') {
            return this.text(`${typeof value}:${String(value)};`);
        }
        if (Array.isArray(value)) {
            this.text('[');
            for (const item of value) {
                this.value(item);
            }
            return this.text(']');
        }
        if (value instanceof Set || value instanceof Map) {
            const [hash, length] = optionHash(value, this._hashes);
            return this.text(`c${hash}:${length};`);
        }
        if (value instanceof Error) {
            return this.text('E').value(value.message);
        }
        this.text('{');
        for (const key in value) {
            const item = (value as Record<string, unknown>)[key];
            if (item !== undefined && !isLocationKey(key)) {
                this.text(key).text('=').value(item);
            }
        }
        return this.text('}');
    }

    result(): readonly [hash: number, length: number] {
        return [this._hash >>> 0, this._length];
    }
}

