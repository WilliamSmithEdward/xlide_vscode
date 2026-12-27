// Entry point of the integration suite: esbuild bundles this file (and what
// it imports) into out/test/integration.test.js, which .vscode-test.mjs hands
// to mocha inside a real VS Code. The suites call the same provider commands
// the editor calls, so a passing run means the feature works in the product,
// not only that its internals were exercised.

import './typeLookbackSurfaces.test';
import './completionLogicalLine.test';
import './completionContinuedRowDirectives.test';
import './formatting.test';
import './indentationRules.test';
import './hoverSnapshotSurfaces.test';
import './prefixWindowSurfaces.test';
import './deadCode.test';
import './quickFixResults.test';
import './incompleteExpressions.test';
import './gitCompare.test';
import './immediateCompletionSurfaces.test';
import './largeClassLatency.test';
import './officeIntegration.test';
import './crossModuleDiagnostics.test';
import './canonicalCasing.test';
import './agentReview.test';
import './outsideChanges.test';
import './mcpEditMirror.test';
import './agentEdits.test';
import './saveConflicts.test';
import './renameModule.test';
import './vbeRename.test';
import './treeFollow.test';
import './treeLifecycle.test';
import './deleteModule.test';
import './docComments.test';
import './identifierSurfaces.test';
import './projectReferences.test';
import './scriptingReferences.test';
import './identifierSnapshotSurfaces.test';
import './shapes.test';
import './shapeEditorLifetime.test';
import './shapeEditorIdentity.test';
import './smartEnterSurfaces.test';
import './propertyFolding.test';
import './grammar.test';
import './wordPattern.test';

import './completion.test';
import './editorSurfaces.test';
import './referencedClassCompletion.test';

import './nativeBackspaceRouting.test';

import './nativeSnippetRouting.test';

import './nativeEnterCaretOwnership.test';

import './projectProtection.test';
import './projectAnalysisPerformance.test';
import './liveDiagnosticsPerformance.test';

import './runtimeAssignment.test';
import './moduleSearch.test';
import './localizationResponsiveness.test';
import './fullSurfaceIntegration.test';
