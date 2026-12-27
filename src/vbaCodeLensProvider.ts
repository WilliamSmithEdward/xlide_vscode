// VS Code CodeLens provider for VBA procedures:
// - Instant local `provideCodeLenses` (fast local AST parse + test tag scan,
//   never waiting on full-project loading).
// - Lazy `resolveCodeLens` computes cross-module reference counts only for
//   visible lenses and opens the native VS Code References peek on click.
// - Emits an immediate `Run test` lens above `@xlide-test` / `@TestMethod`
//   procedures on desktop Office hosts.

import './uiI18nViewsCatalog';
import * as vscode from 'vscode';
import { xlideCodeLensEnabledFromConfig } from './globalSettings';
import { isVb6ProjectPath } from './macroContainerUi';
import { onDidChangeUiLanguage, uiT } from './uiI18n';
import { yieldToExtensionHost } from './util/async';
import { disposeAll } from './util/disposables';
import { planVbaCodeLenses, type PlannedVbaCodeLens } from './vbaCodeLensCore';
import {
    analysisSourceForDocument,
    moduleKindFromDocument,
    moduleNameFromDocument,
} from './vbaDocumentIdentity';
import { moduleDocumentUri, moduleLocationOfDocument } from './vbaDocumentLocation';
import { buildLiveVbaProjectIndexAsync } from './vbaProjectAnalysis';
import type { VbaProjectIndexService } from './vbaProjectIndexService';
import { collectSymbolReferences, type ReferenceSpan } from './vbaReferenceResolution';
import type { VbaModuleSymbols } from './vbaSymbolIndex';
import { isVbaDocument, moduleIdentityKey } from './xlideFileSystem';

class VbaPlannedCodeLens extends vscode.CodeLens {
    constructor(
        range: vscode.Range,
        readonly document: vscode.TextDocument,
        readonly documentVersion: number,
        readonly planned: PlannedVbaCodeLens,
        command?: vscode.Command,
    ) {
        super(range, command);
    }
}

export interface VbaCodeLensProviderOptions {
    /** Whether desktop Office COM test execution is available in this host. */
    readonly enableTestLenses?: boolean;
}

/**
 * Excludes VBA return-value slot assignments (`FuncName = ...`) inside the
 * function/property's own body so CodeLens counts real callers (including
 * recursive reads) rather than counting every function as self-referenced.
 */
function excludeSelfReturnSlotWrites(
    spans: readonly ReferenceSpan[],
    moduleName: string,
    planned: PlannedVbaCodeLens,
): ReferenceSpan[] {
    if (planned.procedureKind !== 'Function' && planned.procedureKind !== 'PropertyGet') {
        return [...spans];
    }
    const modLower = moduleName.toLowerCase();
    return spans.filter((span) => !(
        span.kind === 'write'
        && span.moduleName.toLowerCase() === modLower
        && span.line >= planned.line
        && span.line <= planned.endLine
    ));
}

function referenceSpansToLocations(
    projectPath: string,
    byModule: Map<string, VbaModuleSymbols>,
    spans: readonly ReferenceSpan[],
): vscode.Location[] {
    const out: vscode.Location[] = [];
    for (const span of spans) {
        const mod = byModule.get(span.moduleName.toLowerCase());
        if (!mod) {
            continue;
        }
        out.push(new vscode.Location(
            moduleDocumentUri(projectPath, mod),
            new vscode.Range(span.line, span.column, span.line, span.column + span.length),
        ));
    }
    return out;
}

export class VbaCodeLensProvider implements vscode.CodeLensProvider, vscode.Disposable {
    private readonly _onDidChangeCodeLenses = new vscode.EventEmitter<void>();
    readonly onDidChangeCodeLenses = this._onDidChangeCodeLenses.event;

    private readonly _enableTestLenses: boolean;
    private readonly _disposables: vscode.Disposable[] = [];

    constructor(
        private readonly _projectIndexService: VbaProjectIndexService,
        options: VbaCodeLensProviderOptions = {},
    ) {
        this._enableTestLenses = options.enableTestLenses !== false;
        this._disposables.push(
            vscode.workspace.onDidChangeConfiguration((event) => {
                if (event.affectsConfiguration('xlide.codeLens.enabled')) {
                    this._onDidChangeCodeLenses.fire();
                }
            }),
            vscode.workspace.onDidSaveTextDocument((document) => {
                if (isVbaDocument(document)) {
                    this._onDidChangeCodeLenses.fire();
                }
            }),
            onDidChangeUiLanguage(() => {
                this._onDidChangeCodeLenses.fire();
            }),
        );
    }

    provideCodeLenses(
        document: vscode.TextDocument,
        token: vscode.CancellationToken,
    ): vscode.CodeLens[] {
        if (token.isCancellationRequested || document.isClosed || !isVbaDocument(document)) {
            return [];
        }
        if (!xlideCodeLensEnabledFromConfig(vscode.workspace.getConfiguration('xlide')).value) {
            return [];
        }

        const source = analysisSourceForDocument(document);
        const location = moduleLocationOfDocument(document);
        const moduleName = location?.moduleName ?? moduleNameFromDocument(document);
        const moduleType = location?.moduleType ?? moduleKindFromDocument(document);
        const includeTestLenses = this._enableTestLenses
            && Boolean(location && !isVb6ProjectPath(location.projectPath));

        const planned = planVbaCodeLenses(moduleName, moduleType, source, { includeTestLenses });
        const version = document.version;

        return planned.map((item) => {
            const range = new vscode.Range(
                item.line,
                item.character,
                item.line,
                item.endCharacter,
            );
            if (item.kind === 'runTest' && location) {
                return new VbaPlannedCodeLens(range, document, version, item, {
                    title: `$(play) ${uiT('ui.views.codeLens.runTest')}`,
                    tooltip: uiT('ui.views.codeLens.runTestTooltip', { procedure: item.procedureName }),
                    command: 'xlide.runSingleVbaTest',
                    arguments: [location.projectPath, moduleName, item.procedureName],
                });
            }
            return new VbaPlannedCodeLens(range, document, version, item);
        });
    }

    async resolveCodeLens(
        codeLens: vscode.CodeLens,
        token: vscode.CancellationToken,
    ): Promise<vscode.CodeLens> {
        if (!(codeLens instanceof VbaPlannedCodeLens) || codeLens.command) {
            return codeLens;
        }
        const { document, documentVersion, planned } = codeLens;
        if (
            token.isCancellationRequested ||
            document.isClosed ||
            document.version !== documentVersion ||
            planned.kind !== 'references'
        ) {
            return codeLens;
        }

        // Yield once so interactive typing, completion, and hover stay ahead
        // of background CodeLens reference resolution.
        await yieldToExtensionHost();
        if (
            token.isCancellationRequested ||
            document.isClosed ||
            document.version !== documentVersion
        ) {
            return codeLens;
        }

        const locations = await this._resolveReferenceLocations(
            document,
            documentVersion,
            planned,
            token,
        );
        if (
            !locations ||
            token.isCancellationRequested ||
            document.isClosed ||
            document.version !== documentVersion
        ) {
            return codeLens;
        }

        const count = locations.length;
        const title = count === 0
            ? uiT('ui.views.codeLens.referencesZero')
            : count === 1
                ? uiT('ui.views.codeLens.referencesOne')
                : uiT('ui.views.codeLens.referencesMany', { count });

        codeLens.command = {
            title,
            tooltip: uiT('ui.views.codeLens.referencesTooltip', { procedure: planned.procedureName }),
            command: count > 0 ? 'editor.action.showReferences' : '',
            arguments: count > 0
                ? [document.uri, new vscode.Position(planned.line, planned.character), locations]
                : undefined,
        };
        return codeLens;
    }

    dispose(): void {
        this._onDidChangeCodeLenses.dispose();
        disposeAll(this._disposables);
        this._disposables.length = 0;
    }

    private async _resolveReferenceLocations(
        document: vscode.TextDocument,
        documentVersion: number,
        planned: PlannedVbaCodeLens,
        token: vscode.CancellationToken,
    ): Promise<vscode.Location[] | undefined> {
        const source = analysisSourceForDocument(document);
        const location = moduleLocationOfDocument(document);

        if (location) {
            const { projectPath, moduleName } = location;
            let navigation;
            try {
                navigation = this._projectIndexService.cachedContextForProject?.(projectPath)
                    ?? await this._projectIndexService.contextForProject(projectPath, 'live');
            } catch {
                return undefined;
            }
            if (token.isCancellationRequested || document.isClosed || document.version !== documentVersion) {
                return undefined;
            }
            const { modules, project, byModule } = navigation;
            const current = byModule.get(moduleIdentityKey(moduleName));
            const { references } = collectSymbolReferences(
                byModule,
                project,
                modules,
                source,
                moduleName,
                current,
                planned.procedureName,
                planned.nameEndOffset,
                planned.nameStartOffset,
                false,
            );
            return referenceSpansToLocations(
                projectPath,
                byModule,
                excludeSelfReturnSlotWrites(references, moduleName, planned),
            );
        }

        // Standalone VBA document outside a tracked project: count in-file references.
        const moduleName = moduleNameFromDocument(document);
        const moduleKind = moduleKindFromDocument(document);
        const project = await buildLiveVbaProjectIndexAsync([], {
            moduleName,
            moduleKind,
            source,
        });
        if (token.isCancellationRequested || document.isClosed || document.version !== documentVersion) {
            return undefined;
        }
        const singleModule: VbaModuleSymbols = {
            moduleName,
            type: moduleKind,
            source,
        };
        const byModule = new Map<string, VbaModuleSymbols>([
            [moduleIdentityKey(moduleName), singleModule],
        ]);
        const { references } = collectSymbolReferences(
            byModule,
            project,
            [singleModule],
            source,
            moduleName,
            singleModule,
            planned.procedureName,
            planned.nameEndOffset,
            planned.nameStartOffset,
            false,
        );
        return excludeSelfReturnSlotWrites(references, moduleName, planned).map(
            (span) => new vscode.Location(
                document.uri,
                new vscode.Range(span.line, span.column, span.line, span.column + span.length),
            ),
        );
    }
}
