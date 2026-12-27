// VS Code Call Hierarchy provider for VBA projects and standalone VBA files.
//
// Builds a live ProjectCallGraph over the current project's modules (with
// unsaved open-editor buffers overlaid) or a standalone document, and exposes
// prepare / incoming calls / outgoing calls for Sub, Function, and Property
// procedures across Excel, Word, PowerPoint, Access, and VB6 projects.

import * as vscode from 'vscode';
import {
    buildProjectCallGraph,
    findProcedureAtLine,
    isXlideHelperModule,
    stripVbaLineStringsAndComments,
    type CallGraphModuleInput,
    type CallSite,
    type ProcedureDef,
    type ProjectCallGraph,
} from './vbaCallGraph';
import {
    analysisSourceForDocument,
    moduleNameFromDocument,
} from './vbaDocumentIdentity';
import {
    moduleDocumentUri,
    moduleLocationOfDocument,
    moduleLocationOfUri,
} from './vbaDocumentLocation';
import { applyOpenDocumentSources } from './vbaOpenDocuments';
import { VbaProjectIndexService } from './vbaProjectIndexService';
import { VBA_IDENTIFIER_RE } from './vbaSourceScan';
import {
    isVbaDocument,
    moduleIdentityKey,
    sameProjectPath,
} from './xlideFileSystem';

interface CallHierarchyItemMetadata {
    projectPath?: string;
    moduleName: string;
    procedureName: string;
    standaloneUri?: vscode.Uri;
    standaloneSource?: string;
}

interface LoadedCallGraphModule {
    moduleName: string;
    source: string;
    lines: string[];
    uri: vscode.Uri;
}

interface LoadedCallGraph {
    projectPath?: string;
    graph: ProjectCallGraph;
    byModule: Map<string, LoadedCallGraphModule>;
    byProcedure: Map<string, ProcedureDef>;
    standaloneUri?: vscode.Uri;
    standaloneSource?: string;
}

function procedureKey(moduleName: string, procedureName: string): string {
    return `${moduleName.toLowerCase()}\u0000${procedureName.toLowerCase()}`;
}

function procedureKindToSymbolKind(kind: ProcedureDef['kind']): vscode.SymbolKind {
    switch (kind) {
        case 'Sub':
            return vscode.SymbolKind.Method;
        case 'Function':
            return vscode.SymbolKind.Function;
        case 'Property Get':
        case 'Property Let':
        case 'Property Set':
            return vscode.SymbolKind.Property;
    }
}

function fallbackModuleNameFromUri(uri: vscode.Uri): string {
    const base = uri.path.split('/').pop() ?? 'Module';
    return base.replace(/\.[^.]+$/, '') || 'Module';
}

export class VbaCallHierarchyProvider implements vscode.CallHierarchyProvider {
    private readonly _itemMeta = new WeakMap<vscode.CallHierarchyItem, CallHierarchyItemMetadata>();

    constructor(private readonly _projectIndexService: VbaProjectIndexService) {}

    async prepareCallHierarchy(
        document: vscode.TextDocument,
        position: vscode.Position,
        token: vscode.CancellationToken,
    ): Promise<vscode.CallHierarchyItem | undefined> {
        if (!isVbaDocument(document) || document.isClosed || token.isCancellationRequested) {
            return undefined;
        }

        const loaded = await this._loadGraphForDocument(document, token);
        if (!loaded || token.isCancellationRequested || document.isClosed) {
            return undefined;
        }

        const location = moduleLocationOfDocument(document);
        const currentModuleName = location?.moduleName ?? moduleNameFromDocument(document);
        const line1Based = position.line + 1;

        let target: ProcedureDef | undefined;

        // First check whether the caret sits on a resolved call site on this line
        // so invoking Call Hierarchy on `Helper()` targets `Helper` directly.
        const wordRange = document.getWordRangeAtPosition(position, VBA_IDENTIFIER_RE);
        if (wordRange) {
            const lineText = document.lineAt(position.line).text;
            const strippedLine = stripVbaLineStringsAndComments(lineText);
            const strippedWord = strippedLine
                .slice(wordRange.start.character, wordRange.end.character)
                .trim();
            if (strippedWord.length > 0) {
                const wordLower = document.getText(wordRange).toLowerCase();
                const currentModLower = currentModuleName.toLowerCase();
                const lineSites = loaded.graph.callSites.filter(
                    (cs) =>
                        cs.fromModule.toLowerCase() === currentModLower &&
                        cs.fromLine === line1Based,
                );
                const matchedSite =
                    lineSites.find(
                        (cs) =>
                            cs.toProcedure.toLowerCase() === wordLower &&
                            position.character >= cs.fromColumn &&
                            position.character <= cs.fromEndColumn,
                    ) ??
                    lineSites.find((cs) => cs.toProcedure.toLowerCase() === wordLower);
                if (matchedSite) {
                    target = loaded.byProcedure.get(
                        procedureKey(matchedSite.toModule, matchedSite.toProcedure),
                    );
                }
            }
        }

        // Otherwise fall back to the procedure enclosing the caret line.
        if (!target) {
            target = findProcedureAtLine(loaded.graph, currentModuleName, line1Based) ?? undefined;
        }
        if (!target) {
            return undefined;
        }

        return this._toCallHierarchyItem(target, loaded);
    }

    async provideCallHierarchyIncomingCalls(
        item: vscode.CallHierarchyItem,
        token: vscode.CancellationToken,
    ): Promise<vscode.CallHierarchyIncomingCall[]> {
        if (token.isCancellationRequested) {
            return [];
        }

        const meta = this._metadataForItem(item);
        const loaded = await this._loadGraphForMetadata(meta, token);
        if (!loaded || token.isCancellationRequested) {
            return [];
        }

        const targetModLower = meta.moduleName.toLowerCase();
        const targetProcLower = meta.procedureName.toLowerCase();

        const grouped = new Map<string, { caller: ProcedureDef; ranges: vscode.Range[] }>();
        for (const site of loaded.graph.callSites) {
            if (
                site.toModule.toLowerCase() !== targetModLower ||
                site.toProcedure.toLowerCase() !== targetProcLower
            ) {
                continue;
            }
            const callerKey = procedureKey(site.fromModule, site.fromProcedure);
            const caller = loaded.byProcedure.get(callerKey);
            if (!caller) {
                continue;
            }
            let entry = grouped.get(callerKey);
            if (!entry) {
                entry = { caller, ranges: [] };
                grouped.set(callerKey, entry);
            }
            entry.ranges.push(callSiteRange(site));
        }

        const out: vscode.CallHierarchyIncomingCall[] = [];
        for (const { caller, ranges } of grouped.values()) {
            const callerItem = this._toCallHierarchyItem(caller, loaded);
            out.push(new vscode.CallHierarchyIncomingCall(callerItem, ranges));
        }
        return out;
    }

    async provideCallHierarchyOutgoingCalls(
        item: vscode.CallHierarchyItem,
        token: vscode.CancellationToken,
    ): Promise<vscode.CallHierarchyOutgoingCall[]> {
        if (token.isCancellationRequested) {
            return [];
        }

        const meta = this._metadataForItem(item);
        const loaded = await this._loadGraphForMetadata(meta, token);
        if (!loaded || token.isCancellationRequested) {
            return [];
        }

        const callerModLower = meta.moduleName.toLowerCase();
        const callerProcLower = meta.procedureName.toLowerCase();

        const grouped = new Map<string, { callee: ProcedureDef; ranges: vscode.Range[] }>();
        for (const site of loaded.graph.callSites) {
            if (
                site.fromModule.toLowerCase() !== callerModLower ||
                site.fromProcedure.toLowerCase() !== callerProcLower
            ) {
                continue;
            }
            const calleeKey = procedureKey(site.toModule, site.toProcedure);
            const callee = loaded.byProcedure.get(calleeKey);
            if (!callee) {
                continue;
            }
            let entry = grouped.get(calleeKey);
            if (!entry) {
                entry = { callee, ranges: [] };
                grouped.set(calleeKey, entry);
            }
            entry.ranges.push(callSiteRange(site));
        }

        const out: vscode.CallHierarchyOutgoingCall[] = [];
        for (const { callee, ranges } of grouped.values()) {
            const calleeItem = this._toCallHierarchyItem(callee, loaded);
            out.push(new vscode.CallHierarchyOutgoingCall(calleeItem, ranges));
        }
        return out;
    }

    private _metadataForItem(item: vscode.CallHierarchyItem): CallHierarchyItemMetadata {
        const stored = this._itemMeta.get(item);
        if (stored) {
            return stored;
        }
        const location = moduleLocationOfUri(item.uri);
        if (location) {
            return {
                projectPath: location.projectPath,
                moduleName: item.detail || location.moduleName,
                procedureName: item.name,
            };
        }
        return {
            moduleName: item.detail || fallbackModuleNameFromUri(item.uri),
            procedureName: item.name,
            standaloneUri: item.uri,
        };
    }

    private async _loadGraphForDocument(
        document: vscode.TextDocument,
        token: vscode.CancellationToken,
    ): Promise<LoadedCallGraph | undefined> {
        const location = moduleLocationOfDocument(document);
        if (location) {
            return this._loadProjectGraph(
                location.projectPath,
                isXlideHelperModule(location.moduleName),
                token,
            );
        }
        const moduleName = moduleNameFromDocument(document);
        const source = analysisSourceForDocument(document);
        return this._buildStandaloneGraph(
            moduleName,
            source,
            document.uri,
            isXlideHelperModule(moduleName),
        );
    }

    private async _loadGraphForMetadata(
        meta: CallHierarchyItemMetadata,
        token: vscode.CancellationToken,
    ): Promise<LoadedCallGraph | undefined> {
        if (meta.projectPath) {
            return this._loadProjectGraph(
                meta.projectPath,
                isXlideHelperModule(meta.moduleName),
                token,
            );
        }
        const standaloneUri = meta.standaloneUri;
        let source = meta.standaloneSource;
        if (standaloneUri) {
            const openDoc = (vscode.workspace.textDocuments ?? []).find(
                (doc) => !doc.isClosed && doc.uri.toString() === standaloneUri.toString(),
            );
            if (openDoc) {
                source = analysisSourceForDocument(openDoc);
            }
        }
        if (source === undefined || !standaloneUri) {
            return undefined;
        }
        return this._buildStandaloneGraph(
            meta.moduleName,
            source,
            standaloneUri,
            isXlideHelperModule(meta.moduleName),
        );
    }

    private async _loadProjectGraph(
        projectPath: string,
        includeHelperModules: boolean,
        token: vscode.CancellationToken,
    ): Promise<LoadedCallGraph | undefined> {
        let context;
        try {
            context = await this._projectIndexService.contextForProject(projectPath, 'live');
        } catch {
            return undefined;
        }
        if (token.isCancellationRequested) {
            return undefined;
        }

        // Overlay any unsaved open virtual project documents first.
        const openDocs = vscode.workspace.textDocuments ?? [];
        const liveModules = applyOpenDocumentSources(context.modules, projectPath, openDocs);

        const byModule = new Map<string, LoadedCallGraphModule>();
        for (const mod of liveModules) {
            const key = moduleIdentityKey(mod.moduleName);
            byModule.set(key, {
                moduleName: mod.moduleName,
                source: mod.source,
                lines: mod.source.split(/\r\n|\r|\n/),
                uri: moduleDocumentUri(projectPath, mod),
            });
        }

        // Also overlay open native project documents (VB6 .bas/.cls/.frm and linked exports).
        for (const doc of openDocs) {
            if (doc.isClosed) {
                continue;
            }
            const loc = moduleLocationOfDocument(doc);
            if (!loc || !loc.native || !sameProjectPath(loc.projectPath, projectPath)) {
                continue;
            }
            const key = moduleIdentityKey(loc.moduleName);
            const existing = byModule.get(key);
            if (!existing && !loc.linkedExport) {
                continue;
            }
            const source = analysisSourceForDocument(doc);
            byModule.set(key, {
                moduleName: existing?.moduleName ?? loc.moduleName,
                source,
                lines: source.split(/\r\n|\r|\n/),
                uri: doc.uri,
            });
        }

        const inputs: CallGraphModuleInput[] = [];
        for (const mod of byModule.values()) {
            inputs.push({
                project: projectPath,
                module: mod.moduleName,
                source: mod.source,
            });
        }

        const graph = buildProjectCallGraph(inputs, { includeHelperModules });
        return {
            projectPath,
            graph,
            byModule,
            byProcedure: indexProcedures(graph),
        };
    }

    private _buildStandaloneGraph(
        moduleName: string,
        source: string,
        uri: vscode.Uri,
        includeHelperModules: boolean,
    ): LoadedCallGraph {
        const lines = source.split(/\r\n|\r|\n/);
        const byModule = new Map<string, LoadedCallGraphModule>([
            [moduleIdentityKey(moduleName), { moduleName, source, lines, uri }],
        ]);
        const graph = buildProjectCallGraph(
            [{ project: null, module: moduleName, source }],
            { includeHelperModules },
        );
        return {
            graph,
            byModule,
            byProcedure: indexProcedures(graph),
            standaloneUri: uri,
            standaloneSource: source,
        };
    }

    private _toCallHierarchyItem(
        proc: ProcedureDef,
        loaded: LoadedCallGraph,
    ): vscode.CallHierarchyItem {
        const mod = loaded.byModule.get(moduleIdentityKey(proc.module));
        const uri =
            mod?.uri ??
            (loaded.projectPath
                ? moduleDocumentUri(loaded.projectPath, { moduleName: proc.module })
                : loaded.standaloneUri!);
        const startLine0 = Math.max(0, proc.startLine - 1);
        const endLine0 = Math.max(startLine0, proc.endLine - 1);
        const endLineText = mod?.lines[endLine0] ?? '';
        const endChar = Math.max(
            endLineText.length,
            endLine0 === startLine0 ? proc.nameEndColumn : 0,
        );

        const range = new vscode.Range(
            new vscode.Position(startLine0, 0),
            new vscode.Position(endLine0, endChar),
        );
        const selectionRange = new vscode.Range(
            new vscode.Position(startLine0, proc.nameColumn),
            new vscode.Position(startLine0, proc.nameEndColumn),
        );
        const item = new vscode.CallHierarchyItem(
            procedureKindToSymbolKind(proc.kind),
            proc.name,
            proc.module,
            uri,
            range,
            selectionRange,
        );
        this._itemMeta.set(item, {
            projectPath: loaded.projectPath,
            moduleName: proc.module,
            procedureName: proc.name,
            standaloneUri: loaded.standaloneUri,
            standaloneSource: loaded.standaloneSource,
        });
        return item;
    }
}

function indexProcedures(graph: ProjectCallGraph): Map<string, ProcedureDef> {
    const map = new Map<string, ProcedureDef>();
    for (const proc of graph.procedures) {
        map.set(procedureKey(proc.module, proc.name), proc);
    }
    return map;
}

function callSiteRange(site: CallSite): vscode.Range {
    const line0 = Math.max(0, site.fromLine - 1);
    return new vscode.Range(
        new vscode.Position(line0, site.fromColumn),
        new vscode.Position(line0, site.fromEndColumn),
    );
}
