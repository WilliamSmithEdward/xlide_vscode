// VBA code actions: quick fixes resolved from analyzer diagnostics (via the
// shared diagnostic-data symbol) plus the XLIDE source actions for analyzing
// and exporting the current module.
//
// Extracted verbatim from vbaLanguageProviders.ts (audit #21).

import * as vscode from 'vscode';
import { XLIDE_SCHEME, isVbaDocument } from './xlideFileSystem';
import { analyzeVbaStructure } from './vbaStructuralDiagnostics';
import {
    encapsulateField,
    extractMethod,
    extractVariable,
    inlineVariable,
    isXlideDiagnosticSource,
    normalizeDiagnosticCode,
    resolveDiagnosticCodeActions,
    type ExpressionTypeContext,
    type VbaRefactorResult,
} from './analyzer';
import type { VbaProjectIndexService } from './vbaProjectIndexService';
import { extractVariableTypeContext } from './vbaRefactorTypeContext';
import {
    XLIDE_DIAGNOSTIC_DATA,
    type XlideDiagnosticWithData,
} from './xlideDiagnosticData';
import { workspaceEditFor } from './vbaWorkspaceEdit';
import { analysisSourceForDocument, moduleLocationOfDocument } from './vbaDocumentLocation';
import { HOST_LIBRARY_NAMES } from './analyzer/host/hostLibraries';
import type { VbaHostToken } from './analyzer/host/hostRegistry';
import { officeHostForPath } from './officeHostApps';
import { xlideEditorDeclareVariablePositionFromConfig } from './globalSettings';
import { stripVbaLineStringsAndComments, VBA_PROC_START_RE } from './vbaCallGraph';
import { generateProcedureDocCommentEdit } from './vbaDocCommentGenerator';
import { alignAsClauses, generateClassProperties, wrapProcedureInErrorHandler } from './vbaCodeGenerators';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';

/** The library's own name, for the fix's title. */
function libraryDisplayName(library: string): string {
    return HOST_LIBRARY_NAMES[library as VbaHostToken] || library;
}

const XLIDE_SOURCE_ACTION_KIND = vscode.CodeActionKind.Source.append('xlide');
export const XLIDE_ANALYZE_CURRENT_MODULE_ACTION_KIND = XLIDE_SOURCE_ACTION_KIND.append('analyzeCurrentModule');
export const XLIDE_EXPORT_CURRENT_MODULE_ACTION_KIND = XLIDE_SOURCE_ACTION_KIND.append('exportCurrentModule');

export class VbaCodeActionProvider implements vscode.CodeActionProvider {
    /** The project index, for Extract Variable's types; absent in tests that need none. */
    constructor(private readonly _projects?: VbaProjectIndexService) {}

    public provideCodeActions(
        document: vscode.TextDocument,
        _range: vscode.Range,
        context: vscode.CodeActionContext,
        _token: vscode.CancellationToken,
    ): vscode.ProviderResult<vscode.CodeAction[]> {
        if (!isVbaDocument(document) || _token.isCancellationRequested) { return []; }
        const wantsQuickFix = codeActionKindRequested(context.only, vscode.CodeActionKind.QuickFix);
        const wantsRefactor = codeActionKindRequested(context.only, vscode.CodeActionKind.Refactor);
        const wantsAnalyzeCurrentModule = codeActionKindRequested(context.only, XLIDE_ANALYZE_CURRENT_MODULE_ACTION_KIND);
        const wantsExportCurrentModule = codeActionKindRequested(context.only, XLIDE_EXPORT_CURRENT_MODULE_ACTION_KIND);
        if (!wantsQuickFix && !wantsRefactor && !wantsAnalyzeCurrentModule && !wantsExportCurrentModule) {
            return [];
        }

        let cachedSource: string | undefined;
        const getSource = (): string => (cachedSource ??= analysisSourceForDocument(document));
        const isAutomatic = context.triggerKind === (vscode.CodeActionTriggerKind?.Automatic ?? 2);
        const suppressBroadActions = isAutomatic && !context.only;
        const actions: vscode.CodeAction[] = [];
        if (!suppressBroadActions && wantsAnalyzeCurrentModule && document.uri.scheme === XLIDE_SCHEME) {
            const action = new vscode.CodeAction(
                uiT('ui.commands.codeAction.analyzeCurrentModule'),
                XLIDE_ANALYZE_CURRENT_MODULE_ACTION_KIND,
            );
            action.command = {
                command: 'xlide.analyzeCurrentModule',
                title: uiT('ui.commands.codeAction.analyzeCurrentModuleCommandTitle'),
            };
            actions.push(action);
        }
        if (!suppressBroadActions && wantsExportCurrentModule && document.uri.scheme === XLIDE_SCHEME && !document.uri.authority) {
            const action = new vscode.CodeAction(
                uiT('ui.commands.codeAction.exportCurrentModule'),
                XLIDE_EXPORT_CURRENT_MODULE_ACTION_KIND,
            );
            action.command = {
                command: 'xlide.exportCurrentModuleToFolder',
                title: uiT('ui.commands.codeAction.exportCurrentModuleCommandTitle'),
            };
            actions.push(action);
        }
        if (wantsRefactor) {
            // Extract Variable needs a selection; a bare caret, which every
            // cursor move asks about, reads no project facts.
            const typeContext = _range.isEmpty ? undefined : extractVariableTypeContext(document, this._projects);
            actions.push(...refactorActions(document, _range, getSource, typeContext, context.only, suppressBroadActions));
        }
        if (!wantsQuickFix || context.diagnostics.length === 0) {
            return actions;
        }
        const source = getSource();
        const declareVariablePosition = xlideEditorDeclareVariablePositionFromConfig(
            vscode.workspace.getConfiguration('xlide'),
        ).value;
        let structuralDiagnostics: ReturnType<typeof analyzeVbaStructure> | undefined;
        for (const diagnostic of context.diagnostics) {
            if (!isXlideDiagnosticSource(diagnostic.source)) { continue; }
            const code = normalizeDiagnosticCode(diagnostic.code);
            if (!code) { continue; }
            // A wrong procedure closer carries its replacement the same way (issue #1726).
            const structuralDiagnostic = code === 'missing-block-closer' || code === 'mismatched-end-keyword'
                ? matchingStructuralDiagnostic(
                    diagnostic,
                    structuralDiagnostics ??= analyzeVbaStructure(source),
                )
                : undefined;
            const fixes = resolveDiagnosticCodeActions(source, {
                code,
                message: diagnostic.message,
                expectedClose: structuralDiagnostic?.expectedClose,
                insertLine: structuralDiagnostic?.insertLine,
                expectedCloseReplacementSpan: structuralDiagnostic?.expectedCloseReplacement
                    ? {
                        start: document.offsetAt(new vscode.Position(
                            structuralDiagnostic.expectedCloseReplacement.line,
                            structuralDiagnostic.expectedCloseReplacement.startCol,
                        )),
                        end: document.offsetAt(new vscode.Position(
                            structuralDiagnostic.expectedCloseReplacement.line,
                            structuralDiagnostic.expectedCloseReplacement.endCol,
                        )),
                    }
                    : undefined,
                expectedCloseReplacementText: structuralDiagnostic?.expectedCloseReplacement?.text,
                span: {
                    start: document.offsetAt(diagnostic.range.start),
                    end: document.offsetAt(diagnostic.range.end),
                },
                includeSuppressionAction: true,
                declareVariablePosition,
                data: (diagnostic as XlideDiagnosticWithData)[XLIDE_DIAGNOSTIC_DATA],
            });
            for (const fix of fixes) {
                const action = new vscode.CodeAction(fix.title, vscode.CodeActionKind.QuickFix);
                action.diagnostics = [diagnostic];
                action.isPreferred = fix.isPreferred;
                action.edit = workspaceEditFor(document, fix.edits);
                actions.push(action);
            }
            // Adding a type-library reference is not a text edit: it writes a
            // record into the project. So it is a command rather than an edit,
            // and it is offered here where the engine is reachable.
            const missing = (diagnostic as XlideDiagnosticWithData)[XLIDE_DIAGNOSTIC_DATA]
                ?.addLibraryReference;
            const location = missing ? moduleLocationOfDocument(document) : undefined;
            if (missing && location) {
                const action = new vscode.CodeAction(
                    missing.library === 'scripting'
                        ? uiT('ui.commands.codeAction.addScriptingReference')
                        : uiT('ui.commands.codeAction.addLibraryReference', {
                            library: libraryDisplayName(missing.library),
                        }),
                    vscode.CodeActionKind.QuickFix,
                );
                action.diagnostics = [diagnostic];
                action.isPreferred = true;
                action.command = {
                    command: 'xlide.addProjectReference',
                    title: uiT('ui.commands.codeAction.addProjectReferenceCommandTitle'),
                    arguments: [location.projectPath, missing.library],
                };
                actions.push(action);
            }
        }
        return actions;
    }
}

function codeActionKindRequested(
    only: vscode.CodeActionKind | undefined,
    kind: vscode.CodeActionKind,
): boolean {
    return !only || only.contains(kind) || kind.contains(only);
}

/**
 * The refactorings, offered where they apply (issue #69).
 *
 * The four that need only the open module are computed here and carry their
 * edits, so the lightbulb shows exactly what is available at the caret. The
 * three that read or write other modules are offered as commands instead: they
 * need every module's source, and fetching that on a provider call - which
 * runs as the caret moves - would put a project read on the cursor path.
 */
function caretTouchesIdentifierOnLine(document: vscode.TextDocument, position: vscode.Position): boolean {
    if (typeof document.lineAt !== 'function' || position.line < 0 || position.line >= document.lineCount) {
        return true;
    }
    const lineText = document.lineAt(position.line).text;
    const trimmed = lineText.trimStart();
    if (!trimmed || trimmed.startsWith("'") || /^Rem(?:\s|$)/i.test(trimmed)) {
        return false;
    }
    const ch = position.character;
    const at = ch < lineText.length ? lineText[ch] : '';
    const before = ch > 0 ? lineText[ch - 1] : '';
    return /[\p{L}\p{M}\p{N}_]/u.test(at) || /[\p{L}\p{M}\p{N}_]/u.test(before);
}

function documentLineText(document: vscode.TextDocument, line: number, getSource: () => string): string {
    if (typeof document.lineAt === 'function' && line >= 0 && line < document.lineCount) {
        return document.lineAt(line).text;
    }
    const lines = getSource().split(/\r?\n/);
    return lines[line] ?? '';
}

const CLASS_FIELD_DECL_LINE_RE = /^[ \t]*(?:Private|Dim)[ \t]+/i;

function refactorActions(
    document: vscode.TextDocument,
    range: vscode.Range,
    getSource: () => string,
    typeContext: ExpressionTypeContext | undefined,
    only?: vscode.CodeActionKind,
    suppressBroadActions = false,
): vscode.CodeAction[] {
    const out: vscode.CodeAction[] = [];
    const wantsExtract = !range.isEmpty && codeActionKindRequested(only, vscode.CodeActionKind.RefactorExtract);
    const wantsInline = codeActionKindRequested(only, vscode.CodeActionKind.RefactorInline);
    const wantsRewrite = codeActionKindRequested(only, vscode.CodeActionKind.RefactorRewrite);
    const mayCheckCaretRefactor = !range.isEmpty || caretTouchesIdentifierOnLine(document, range.start);

    const local: Array<[VbaRefactorResult, vscode.CodeActionKind]> = [];
    if (wantsExtract || ((wantsInline || wantsRewrite) && mayCheckCaretRefactor)) {
        const source = getSource();
        const offset = document.offsetAt(range.start);
        const span = { start: offset, end: document.offsetAt(range.end) };
        if (wantsExtract) {
            local.push(
                [extractMethod({ source, span }), vscode.CodeActionKind.RefactorExtract],
                [extractVariable({ source, span, typeContext }), vscode.CodeActionKind.RefactorExtract],
            );
        }
        if (wantsInline && mayCheckCaretRefactor) {
            local.push([inlineVariable({ source, offset }), vscode.CodeActionKind.RefactorInline]);
        }
        if (wantsRewrite && mayCheckCaretRefactor) {
            local.push([encapsulateField({ source, offset }), vscode.CodeActionKind.RefactorRewrite]);
        }
    }
    for (const [result, kind] of local) {
        if (!result.ok) { continue; }
        const action = new vscode.CodeAction(result.title, kind);
        action.edit = workspaceEditFor(document, result.edits);
        out.push(action);
    }

    if (!suppressBroadActions) {
        for (const [command, titleKey, kind] of [
            ['xlide.refactor.implementInterface', 'ui.commands.codeAction.implementInterface', vscode.CodeActionKind.RefactorRewrite],
            ['xlide.refactor.introduceParameter', 'ui.commands.codeAction.introduceParameter', vscode.CodeActionKind.RefactorRewrite],
            ['xlide.refactor.moveToModule', 'ui.commands.codeAction.moveToModule', vscode.CodeActionKind.RefactorMove],
        ] as const) {
            if (!codeActionKindRequested(only, kind)) { continue; }
            const title = uiT(titleKey);
            const action = new vscode.CodeAction(title, kind);
            action.command = { command, title };
            out.push(action);
        }
    }

    if (wantsRewrite) {
        const startLine1 = range.start.line + 1;
        const endLine1 = range.end.line + 1;
        const cleanedStartLine = suppressBroadActions
            ? stripVbaLineStringsAndComments(documentLineText(document, range.start.line, getSource))
            : '';
        const allowProcGenerators = !suppressBroadActions
            || (range.isEmpty && VBA_PROC_START_RE.test(cleanedStartLine));
        const allowClassProperties = !suppressBroadActions
            || !range.isEmpty
            || CLASS_FIELD_DECL_LINE_RE.test(cleanedStartLine);
        const allowAlignAs = !suppressBroadActions || !range.isEmpty;

        if (allowProcGenerators || allowClassProperties || allowAlignAs) {
            const source = getSource();

            if (allowProcGenerators && generateProcedureDocCommentEdit(source, startLine1).ok) {
                const title = uiT('ui.commands.codeAction.generateDocComment');
                const action = new vscode.CodeAction(title, vscode.CodeActionKind.RefactorRewrite);
                action.command = { command: 'xlide.generateDocComment', title };
                out.push(action);
            }

            if (allowProcGenerators && wrapProcedureInErrorHandler(source, startLine1).changed) {
                const title = uiT('ui.commands.codeAction.wrapInErrorHandler');
                const action = new vscode.CodeAction(title, vscode.CodeActionKind.RefactorRewrite);
                action.command = { command: 'xlide.wrapInErrorHandler', title };
                out.push(action);

                const projectPath = moduleLocationOfDocument(document)?.projectPath;
                const host = projectPath ? officeHostForPath(projectPath) : undefined;
                if (host === undefined || host === 'excel' || host === 'word' || host === 'powerpoint' || host === 'access') {
                    const guardTitle = uiT('ui.commands.codeAction.wrapInExcelStateGuard');
                    const guardAction = new vscode.CodeAction(guardTitle, vscode.CodeActionKind.RefactorRewrite);
                    guardAction.command = { command: 'xlide.wrapInExcelStateGuard', title: guardTitle };
                    out.push(guardAction);
                }
            }

            if (allowClassProperties && generateClassProperties(source, startLine1, endLine1).changed) {
                const title = uiT('ui.commands.codeAction.generateClassProperties');
                const action = new vscode.CodeAction(title, vscode.CodeActionKind.RefactorRewrite);
                action.command = { command: 'xlide.generateClassProperties', title };
                out.push(action);
            }

            if (allowAlignAs) {
                const alignOpts = range.isEmpty ? {} : { startLine: startLine1, endLine: endLine1 };
                if (alignAsClauses(source, alignOpts) !== source) {
                    const title = uiT('ui.commands.codeAction.alignAsClauses');
                    const action = new vscode.CodeAction(title, vscode.CodeActionKind.RefactorRewrite);
                    action.command = { command: 'xlide.alignAsClauses', title };
                    out.push(action);
                }
            }
        }

        if (!range.isEmpty) {
            const title = uiT('ui.commands.codeAction.surroundWithRegion');
            const action = new vscode.CodeAction(title, vscode.CodeActionKind.RefactorRewrite);
            action.command = { command: 'xlide.surroundWithRegion', title };
            out.push(action);
        }
    }
    return out;
}

function matchingStructuralDiagnostic(
    diagnostic: vscode.Diagnostic,
    problems: ReturnType<typeof analyzeVbaStructure>,
): ReturnType<typeof analyzeVbaStructure>[number] | undefined {
    return problems.find((problem) =>
        problem.code === normalizeDiagnosticCode(diagnostic.code) &&
        problem.message === diagnostic.message &&
        diagnostic.range.start.isEqual(new vscode.Position(problem.line, problem.startCol)) &&
        diagnostic.range.end.isEqual(new vscode.Position(problem.line, problem.endCol)),
    );
}
