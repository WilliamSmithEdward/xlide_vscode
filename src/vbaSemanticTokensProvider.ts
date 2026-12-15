// Semantic tokens for VBA type references (class/enum/struct/type names),
// with a TTL'd per-document project-types cache and debounced background
// refresh against the shared ProjectIndex.
//
// Extracted verbatim from vbaLanguageProviders.ts (audit #21).

import * as vscode from 'vscode';
import { XLIDE_SCHEME, isVbaDocument } from './xlideFileSystem';
import {
    analysisSourceForDocument,
    liveProjectIndexForDocument,
    moduleKindFromDocument,
    moduleNameFromDocument,
} from './vbaDocumentIdentity';
import { moduleLocationOfDocument } from './vbaDocumentLocation';
import {
    collectHostGlobalTokens,
    collectHostMemberMethodTokens,
    collectImplicitMemberMethodTokens,
    isAccessDesignerClass,
    resolveTypeSemanticTokens,
    TypeSemanticTokenType,
} from './analyzer';
import { codeNameHostTypesForModules } from './vbaEditorProjectContext';
import {
    type VbaProjectAnalysisOptions,
} from './vbaProjectAnalysis';
import { VbaProjectIndexService } from './vbaProjectIndexService';
import {
    hostObjectModelForToken,
    hostTokenForFileName,
} from './analyzer/host/hostRegistry';
import type { HostObjectModel } from './analyzer/host/excelObjectModel';
import { moduleIdentityKey } from './projectIdentity';
import { startPerformanceTrace } from './performanceTrace';
import { yieldToExtensionHost } from './util/async';

const TYPE_TOKEN_TYPES: TypeSemanticTokenType[] = [
    'class',
    'enum',
    'enumMember',
    'struct',
    'type',
    'variable',
    'function',
    'property',
];
// `defaultLibrary` marks host-injected globals (Application, ThisWorkbook, ...);
// most themes give it a subtle tint and themes that don't fall back cleanly to
// the identifier color.
const TYPE_TOKEN_MODIFIERS = ['defaultLibrary'];
export const TYPE_TOKEN_LEGEND = new vscode.SemanticTokensLegend(TYPE_TOKEN_TYPES, TYPE_TOKEN_MODIFIERS);
const TYPE_SEMANTIC_PROJECT_TYPES_CACHE_TTL_MS = 5000;
const TYPE_SEMANTIC_PROJECT_TYPES_REFRESH_DELAY_MS = 350;
const TYPE_SEMANTIC_CACHE_MAX_DOCUMENTS = 64;

interface CachedTypeSemanticProjectTypes {
    at: number;
    projectTypes: VbaProjectAnalysisOptions['projectTypes'];
    /** A form's designer-declared controls, when anything knows them. */
    implicitMembers?: VbaProjectAnalysisOptions['implicitMembers'];
    /** `MSForms.UserForm` when the module is a form, so `Me.Hide` paints. */
    meType?: string;
    /** The container's host model; absent keeps the Excel default. */
    hostModel?: HostObjectModel;
    /** Lowercased document code name -> host type, for member paint (issue #29). */
    codeNames?: Record<string, string>;
    /** Host type `Me` denotes in a document module, so `Me.Calculate` paints (issue #31). */
    meHostType?: string;
    /** The module's name when it is an Access design, whose controls are host-typed members of `Me`. */
    meProjectType?: string;
}

interface CachedTypeSemanticTokens {
    documentVersion: number;
    projectTypesLoadedAt: number;
    tokens: vscode.SemanticTokens;
}

export class VbaTypeSemanticTokensProvider implements vscode.DocumentSemanticTokensProvider, vscode.Disposable {
    private _disposed = false;
    private readonly _onDidChangeSemanticTokens = new vscode.EventEmitter<void>();
    private readonly _projectTypesCache = new Map<string, CachedTypeSemanticProjectTypes>();
    private readonly _semanticTokensCache = new Map<string, CachedTypeSemanticTokens>();
    private readonly _projectTypeRefreshes = new Map<string, vscode.TextDocument>();
    private readonly _documentCloseSubscription: vscode.Disposable;
    private readonly _projectTypeRefreshTimers = new Map<string, ReturnType<typeof setTimeout>>();

    readonly onDidChangeSemanticTokens = this._onDidChangeSemanticTokens.event;

    constructor(private readonly _projectIndexService: VbaProjectIndexService) {
        this._documentCloseSubscription = vscode.workspace.onDidCloseTextDocument(document => {
            const key = document.uri.toString();
            this._projectTypesCache.delete(key);
            this._semanticTokensCache.delete(key);
            if (this._projectTypeRefreshes.get(key) === document) { this._projectTypeRefreshes.delete(key); }
            const timer = this._projectTypeRefreshTimers.get(key);
            if (timer) { clearTimeout(timer); }
            this._projectTypeRefreshTimers.delete(key);
        });
    }

    dispose(): void {
        this._disposed = true;
        this._documentCloseSubscription.dispose();
        this._onDidChangeSemanticTokens.dispose();
        for (const timer of this._projectTypeRefreshTimers.values()) {
            clearTimeout(timer);
        }
        this._projectTypeRefreshTimers.clear();
        this._projectTypeRefreshes.clear();
        this._projectTypesCache.clear();
        this._semanticTokensCache.clear();
    }

    async provideDocumentSemanticTokens(
        document: vscode.TextDocument,
        token: vscode.CancellationToken,
    ): Promise<vscode.SemanticTokens> {
        const trace = startPerformanceTrace('semanticTokens', document.uri.scheme);
        const builder = new vscode.SemanticTokensBuilder(TYPE_TOKEN_LEGEND);
        try {
            if (this._disposed || document.isClosed || !isVbaDocument(document)) { return builder.build(); }

            if (token.isCancellationRequested) { return builder.build(); }
            const documentVersion = document.version;
            const key = document.uri.toString();
            const virtual = document.uri.scheme === XLIDE_SCHEME;
            let projectContext = this._cachedProjectTypesForDocument(document, { requireFresh: !virtual });
            if (virtual && !this._cachedProjectTypesForDocument(document, { requireFresh: true })) {
                this._scheduleProjectTypesRefresh(document);
            }
            let projectTypesLoadedAt = this._projectTypesCache.get(key)?.at ?? 0;
            const cachedTokens = this._semanticTokensCache.get(key);
            if (
                cachedTokens &&
                cachedTokens.documentVersion === documentVersion &&
                cachedTokens.projectTypesLoadedAt === projectTypesLoadedAt &&
                (virtual || projectContext)
            ) {
                return cachedTokens.tokens;
            }

            const source = analysisSourceForDocument(document);
            const moduleName = moduleNameFromDocument(document);
            if (!virtual && !projectContext) {
                projectContext = await this._projectTypesForDocument(document, source, moduleName, token);
                projectTypesLoadedAt = this._projectTypesCache.get(key)?.at ?? 0;
            }
            if (token.isCancellationRequested || !this._isCurrentDocument(document, documentVersion)) {
                return builder.build();
            }
            // A failed refresh retains the previous context. Reuse its tokens
            // instead of repainting the same source after the attempted load.
            if (cachedTokens?.documentVersion === documentVersion &&
                cachedTokens.projectTypesLoadedAt === projectTypesLoadedAt) {
                return cachedTokens.tokens;
            }
            const projectTypes = projectContext?.projectTypes ?? [];

            const passes = [
                () => resolveTypeSemanticTokens(source, { projectTypes }),
                () => collectHostGlobalTokens(
                    source,
                    projectContext?.hostModel,
                    projectContext?.implicitMembers,
                ),
                () => collectImplicitMemberMethodTokens(source, {
                    implicitMembers: projectContext?.implicitMembers,
                    meType: projectContext?.meType,
                }),
                () => collectHostMemberMethodTokens(source, {
                    model: projectContext?.hostModel,
                    codeNames: projectContext?.codeNames,
                    implicitMembers: projectContext?.implicitMembers,
                    meType: projectContext?.meHostType,
                    meProjectType: projectContext?.meProjectType,
                    projectTypes,
                }),
            ];
            const items: ReturnType<typeof resolveTypeSemanticTokens> = [];
            for (const pass of passes) {
                if (token.isCancellationRequested || !this._isCurrentDocument(document, documentVersion)) {
                    return builder.build();
                }
                // Do not chain all whole-module collectors into one uninterrupted
                // host task. Let input and cancellation run between large passes.
                if (document.lineCount >= 8000) {
                    await yieldToExtensionHost();
                    if (token.isCancellationRequested || !this._isCurrentDocument(document, documentVersion)) {
                        return builder.build();
                    }
                }
                for (const item of pass()) {
                    items.push(item);
                }
            }
            for (const item of items) {
                if (token.isCancellationRequested) { break; }
                builder.push(
                    new vscode.Range(
                        document.positionAt(item.span.start),
                        document.positionAt(item.span.end),
                    ),
                    item.tokenType,
                    item.modifiers ?? [],
                );
            }
            const tokens = builder.build();
            if (!token.isCancellationRequested) {
                this._semanticTokensCache.set(document.uri.toString(), {
                    documentVersion,
                    projectTypesLoadedAt,
                    tokens,
                });
                this._pruneSemanticTokenCaches();
            }
            return tokens;
        } finally {
            trace.end(token.isCancellationRequested ? 'canceled' : 'ok', document.uri.scheme);
        }
    }

    private _cachedProjectTypesForDocument(
        document: vscode.TextDocument,
        options: { requireFresh?: boolean } = {},
    ): CachedTypeSemanticProjectTypes | undefined {
        const cached = this._projectTypesCache.get(document.uri.toString());
        if (!cached) {
            return undefined;
        }
        if (
            options.requireFresh &&
            Date.now() - cached.at >= TYPE_SEMANTIC_PROJECT_TYPES_CACHE_TTL_MS
        ) {
            return undefined;
        }
        return cached;
    }

    private _scheduleProjectTypesRefresh(document: vscode.TextDocument): void {
        const key = document.uri.toString();
        if (this._projectTypeRefreshes.get(key) === document) {
            return;
        }
        const existingTimer = this._projectTypeRefreshTimers.get(key);
        if (existingTimer) {
            clearTimeout(existingTimer);
        }
        const timer = setTimeout(() => {
            this._projectTypeRefreshTimers.delete(key);
            if (this._disposed || document.isClosed || !vscode.workspace.textDocuments.includes(document)) {
                return;
            }
            this._refreshProjectTypesInBackground(
                document,
                analysisSourceForDocument(document),
                moduleNameFromDocument(document),
            );
        }, TYPE_SEMANTIC_PROJECT_TYPES_REFRESH_DELAY_MS);
        this._projectTypeRefreshTimers.set(key, timer);
    }

    private _refreshProjectTypesInBackground(
        document: vscode.TextDocument,
        source: string,
        moduleName: string,
    ): void {
        const key = document.uri.toString();
        if (this._projectTypeRefreshes.get(key) === document) {
            return;
        }
        this._projectTypeRefreshes.set(key, document);
        const documentVersion = document.version;
        const previous = this._projectTypesCache.get(key);
        void this._projectTypesForDocument(document, source, moduleName)
            .then((updated) => {
                if (!this._isCurrentDocument(document, documentVersion) || !updated || updated === previous) { return; }
                if (previous && sameSemanticProjectTypes(previous, updated)) {
                    const cached = this._semanticTokensCache.get(key);
                    if (cached) {
                        cached.projectTypesLoadedAt = updated.at;
                    }
                    return;
                }
                this._semanticTokensCache.delete(key);
                this._onDidChangeSemanticTokens.fire();
            })
            .finally(() => {
                if (this._projectTypeRefreshes.get(key) === document) { this._projectTypeRefreshes.delete(key); }
            });
    }

    private _pruneSemanticTokenCaches(): void {
        const openKeys = new Set(vscode.workspace.textDocuments.map((document) => document.uri.toString()));
        for (const key of this._semanticTokensCache.keys()) {
            if (!openKeys.has(key)) {
                this._semanticTokensCache.delete(key);
                this._projectTypesCache.delete(key);
            }
        }
        const overflow = this._semanticTokensCache.size - TYPE_SEMANTIC_CACHE_MAX_DOCUMENTS;
        if (overflow <= 0) {
            return;
        }
        for (const key of [...this._semanticTokensCache.keys()].slice(0, overflow)) {
            this._semanticTokensCache.delete(key);
            this._projectTypesCache.delete(key);
        }
    }

    private _isCurrentDocument(document: vscode.TextDocument, version: number): boolean {
        return !this._disposed && !document.isClosed && document.version === version
            && vscode.workspace.textDocuments.includes(document);
    }

    private async _projectTypesForDocument(
        document: vscode.TextDocument,
        source: string,
        moduleName: string,
        token?: vscode.CancellationToken,
    ): Promise<CachedTypeSemanticProjectTypes | undefined> {
        const key = document.uri.toString();
        const cached = this._cachedProjectTypesForDocument(document, { requireFresh: true });
        if (cached) {
            return cached;
        }

        const previous = this._projectTypesCache.get(key);
        const documentVersion = document.version;

        try {
            const location = moduleLocationOfDocument(document);
            const context = location
                ? await this._projectIndexService.contextForProject(location.projectPath, 'live')
                : undefined;
            const project = context?.project ?? await liveProjectIndexForDocument(
                this._projectIndexService, document, source, moduleName, token,
            );
            if (token?.isCancellationRequested || !this._isCurrentDocument(document, documentVersion)) { return previous; }
            // Painting needs types and designer controls only.
            const projectTypes = project.visibleTypeNames(moduleName);
            const implicitMembers = project.moduleImplicitMembers?.(moduleName);
            const metadata = context?.moduleMetadata.get(moduleIdentityKey(moduleName));
            const host = location ? hostTokenForFileName(location.projectPath) : undefined;
            const codeNames = context
                ? codeNameHostTypesForModules(
                    [...context.moduleMetadata.values()].map((meta) => ({
                        name: meta.moduleName,
                        type: meta.moduleType ?? '',
                        documentType: meta.documentType,
                    })),
                    host,
                )
                : undefined;
            const accessDesignClass = isAccessDesignerClass(metadata?.designerClass)
                ? metadata?.designerClass
                : undefined;
            const userForm = host !== 'vb6' && (context
                ? metadata?.moduleKind === 'userform'
                : moduleKindFromDocument(document) === 'userform');
            const entry: CachedTypeSemanticProjectTypes = {
                at: Date.now(),
                projectTypes,
                implicitMembers,
                meType: accessDesignClass ?? (userForm ? 'MSForms.UserForm' : undefined),
                hostModel: hostModelForDocument(document),
                codeNames,
                meHostType: codeNames?.[moduleName.toLowerCase()] ?? accessDesignClass,
                meProjectType: accessDesignClass ? moduleName : undefined,
            };
            if (token?.isCancellationRequested || !this._isCurrentDocument(document, documentVersion)) { return previous; }
            this._projectTypesCache.set(key, entry);
            return entry;
        } catch {
            return previous;
        }
    }

}

/** Compares the semantic payload of two cached project-type snapshots (ignoring timestamps). */
function sameSemanticProjectTypes(
    a: CachedTypeSemanticProjectTypes,
    b: CachedTypeSemanticProjectTypes,
): boolean {
    const aTypes = a.projectTypes ?? [];
    const bTypes = b.projectTypes ?? [];
    if (
        a.meType !== b.meType ||
        a.meHostType !== b.meHostType ||
        a.meProjectType !== b.meProjectType ||
        a.hostModel !== b.hostModel ||
        aTypes.length !== bTypes.length
    ) {
        return false;
    }
    for (let i = 0; i < aTypes.length; i++) {
        if (aTypes[i] !== bTypes[i]) { return false; }
    }
    if (JSON.stringify(a.codeNames) !== JSON.stringify(b.codeNames)) {
        return false;
    }
    if (JSON.stringify(a.implicitMembers) !== JSON.stringify(b.implicitMembers)) {
        return false;
    }
    return true;
}

/** The host model for the document's container; undefined keeps Excel defaults. */
function hostModelForDocument(document: vscode.TextDocument): HostObjectModel | undefined {
    const location = moduleLocationOfDocument(document);
    return location ? hostObjectModelForToken(hostTokenForFileName(location.projectPath)) : undefined;
}
