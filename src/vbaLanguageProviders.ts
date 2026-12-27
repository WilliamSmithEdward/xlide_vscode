// Composition root for the VBA language tooling: constructs the shared
// symbol index and project-index service, then wires up the subsystem
// modules (live diagnostics, typing automation, completion/hover/signature,
// navigation, code actions, and semantic tokens).

import * as vscode from 'vscode';
import { ProjectEngine } from './projectEngine';
import { XLIDE_SCHEME } from './xlideFileSystem';
import { VBA_LANGUAGE_ID, XLIDE_VBA_LANGUAGE_ID } from './languageIds';
import {
    VbaDefinitionProvider,
    VbaDocumentHighlightProvider,
    VbaDocumentSymbolProvider,
    VbaFoldingRangeProvider,
    VbaReferenceProvider,
    VbaRenameProvider,
    VbaWorkspaceSymbolProvider,
} from './vbaNavigationProviders';
import {
    TYPE_TOKEN_LEGEND,
    VbaTypeSemanticTokensProvider,
} from './vbaSemanticTokensProvider';
import { registerVbaDiagnostics } from './vbaLiveDiagnostics';
import type { AnalysisWorker } from './vbaProjectWideAnalysis';
import {
    VbaCodeActionProvider,
    XLIDE_ANALYZE_CURRENT_MODULE_ACTION_KIND,
    XLIDE_EXPORT_CURRENT_MODULE_ACTION_KIND,
} from './vbaCodeActions';
import {
    registerVbaAutoBlock,
    registerVbaLoopIteratorSync,
} from './vbaTypingAutomation';
import { registerWithAutoDotCleanup } from './vbaWithAutoDot';
import { VbaSymbolIndex } from './vbaSymbolIndex';
import { registerVbaMemberCompletion } from './vbaMemberCompletion';
import { DocMetadataLoader } from './vbaDocMetadata';
import { VbaProjectIndexService } from './vbaProjectIndexService';
import { registerLinkedExportFolderLocator } from './linkedExportFolderLocator';
import { registerVb6ProjectLocator } from './vb6ProjectLocator';
import { analysisSourceForDocument, moduleLocationOfDocument } from './vbaDocumentLocation';
import { VbaFormattingProvider } from './vbaFormattingProvider';
import { VbaCallHierarchyProvider } from './vbaCallHierarchy';
import { VbaCodeLensProvider } from './vbaCodeLensProvider';
import { platformFeatures } from './platformFeatures';

const VBA_SELECTOR: vscode.DocumentSelector = [
    { scheme: XLIDE_SCHEME, language: VBA_LANGUAGE_ID },
    { scheme: XLIDE_SCHEME, language: XLIDE_VBA_LANGUAGE_ID },
    // The scheme carries TWO faces: `.bas` code and `.form` markup. The VBA
    // providers serve only the code face - a bare scheme match handed VBA
    // completion and hovers to the markup document.
    { scheme: XLIDE_SCHEME, pattern: '**/*.bas' },
    { language: VBA_LANGUAGE_ID },
    { language: XLIDE_VBA_LANGUAGE_ID },
];

export function registerVbaLanguageProviders(
    context: vscode.ExtensionContext,
    bridge: ProjectEngine,
    workerClient?: AnalysisWorker,
    log: (line: string) => void = () => undefined,
    errorWorker?: AnalysisWorker,
): { index: VbaSymbolIndex; projectIndexService: VbaProjectIndexService; refreshDiagnostics: () => void } {
    const index = new VbaSymbolIndex(bridge);
    const projectIndexService = new VbaProjectIndexService(index);
    // Which .vbp or Office exportFolder a file on disk belongs to: the answer
    // every provider below needs before it can treat a disk module like a
    // project module.
    registerVb6ProjectLocator(context, bridge);
    registerLinkedExportFolderLocator(context, log);

    const { refreshAll: refreshDiagnostics } = registerVbaDiagnostics(context, projectIndexService, workerClient, errorWorker);
    registerVbaAutoBlock(context);
    registerWithAutoDotCleanup(context);
    registerVbaLoopIteratorSync(context);
    const docMetadata = new DocMetadataLoader();
    void docMetadata.start(context);
    registerVbaMemberCompletion(context, projectIndexService, VBA_SELECTOR, docMetadata.registry);

    const typeSemanticTokensProvider = new VbaTypeSemanticTokensProvider(projectIndexService);
    const formattingProvider = new VbaFormattingProvider(projectIndexService, log);
    const codeLensProvider = new VbaCodeLensProvider(projectIndexService, {
        enableTestLenses: platformFeatures.name === 'desktop',
    });
    context.subscriptions.push(
        index,
        projectIndexService,
        typeSemanticTokensProvider,
        codeLensProvider,
        vscode.languages.registerCodeLensProvider(VBA_SELECTOR, codeLensProvider),
        vscode.languages.registerDocumentFormattingEditProvider(VBA_SELECTOR, formattingProvider),
        vscode.languages.registerDocumentRangeFormattingEditProvider(VBA_SELECTOR, formattingProvider),
        vscode.languages.registerDocumentSymbolProvider(
            VBA_SELECTOR,
            new VbaDocumentSymbolProvider(),
            { label: 'XLIDE VBA' },
        ),
        vscode.languages.registerFoldingRangeProvider(VBA_SELECTOR, new VbaFoldingRangeProvider()),
        vscode.languages.registerWorkspaceSymbolProvider(
            new VbaWorkspaceSymbolProvider(projectIndexService),
        ),
        vscode.languages.registerDefinitionProvider(
            VBA_SELECTOR,
            new VbaDefinitionProvider(projectIndexService),
        ),
        vscode.languages.registerReferenceProvider(
            VBA_SELECTOR,
            new VbaReferenceProvider(projectIndexService),
        ),
        vscode.languages.registerDocumentHighlightProvider(
            VBA_SELECTOR,
            new VbaDocumentHighlightProvider(projectIndexService),
        ),
        vscode.languages.registerRenameProvider(
            VBA_SELECTOR,
            new VbaRenameProvider(projectIndexService),
        ),
        vscode.languages.registerCallHierarchyProvider(
            VBA_SELECTOR,
            new VbaCallHierarchyProvider(projectIndexService),
        ),
        vscode.languages.registerCodeActionsProvider(
            VBA_SELECTOR,
            new VbaCodeActionProvider(projectIndexService),
            {
                providedCodeActionKinds: [
                    vscode.CodeActionKind.QuickFix,
                    vscode.CodeActionKind.Refactor,
                    vscode.CodeActionKind.RefactorExtract,
                    vscode.CodeActionKind.RefactorInline,
                    vscode.CodeActionKind.RefactorMove,
                    vscode.CodeActionKind.RefactorRewrite,
                    XLIDE_ANALYZE_CURRENT_MODULE_ACTION_KIND,
                    XLIDE_EXPORT_CURRENT_MODULE_ACTION_KIND,
                ],
            },
        ),
        vscode.languages.registerDocumentSemanticTokensProvider(
            VBA_SELECTOR,
            typeSemanticTokensProvider,
            TYPE_TOKEN_LEGEND,
        ),
        // Keep the index consistent with saves: a project's virtual document,
        // or a VB6 project's own file (whose designer header is blanked the way
        // every analysis sees it).
        vscode.workspace.onDidSaveTextDocument((doc) => {
            const location = moduleLocationOfDocument(doc);
            if (!location) { return; }
            index.updateModuleSource(
                location.projectPath,
                location.moduleName,
                analysisSourceForDocument(doc),
                location.moduleType ? { type: location.moduleType } : {},
            );
        }),
    );

    return { index, projectIndexService, refreshDiagnostics };
}
