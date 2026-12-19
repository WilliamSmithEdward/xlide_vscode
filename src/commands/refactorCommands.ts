import * as vscode from 'vscode';
import {
    applyVbaTextEdits,
    encapsulateField,
    extractMethod,
    extractVariable,
    implementInterface,
    inlineVariable,
    introduceParameter,
    moveToModule,
    type VbaRefactorResult,
} from '../analyzer';
import { registerXlideCommand } from '../xlideCommandRegistration';
import { moduleLocationOfDocument } from '../vbaDocumentLocation';
import { applyOpenDocumentSources } from '../vbaOpenDocuments';
import { moduleKindFromType } from '../vbaProjectAnalysis';
import type { ModuleSymbolKind } from '../analyzer/symbols/symbolModel';
import { isVbaDocument } from '../xlideFileSystem';
import { moduleIdentityKey, sameProjectPath } from '../projectIdentity';
import { workspaceEditFor } from '../vbaWorkspaceEdit';
import { extractVariableTypeContext } from '../vbaRefactorTypeContext';
import { statusMessage, type CommandDeps } from './shared';
import { implementsNames } from '../analyzer/refactor/implementInterface';
import { refreshProjectState, writeProjectModule } from '../projectModuleOperations';
import { uiT } from '../uiI18n';
import '../uiI18nCommandsCatalog';

/**
 * The seven refactorings beyond rename (issue #69), as commands.
 *
 * The engine is pure and lives in `src/analyzer/refactor`; this is the layer
 * that finds the caret, fetches whatever project text a refactoring needs, and
 * turns its answer into a workspace edit. A refusal is surfaced as its own
 * sentence, because the refusals are the design: each one names a rule that
 * would otherwise be broken silently.
 */

export function registerRefactorCommands(deps: CommandDeps): vscode.Disposable[] {
    return [
        registerXlideCommand('xlide.refactor.extractMethod', () => runLocal(
            (source, editor) => extractMethod({ source, span: selectionSpan(editor) }),
        )),
        registerXlideCommand('xlide.refactor.extractVariable', () => runLocal(
            (source, editor) => extractVariable({
                source,
                span: selectionSpan(editor),
                typeContext: extractVariableTypeContext(editor.document, deps.projectIndexService),
            }),
        )),
        registerXlideCommand('xlide.refactor.inlineVariable', () => runLocal(
            (source, editor) => inlineVariable({ source, offset: caretOffset(editor) }),
        )),
        registerXlideCommand('xlide.refactor.encapsulateField', () => runLocal(
            (source, editor) => encapsulateField({ source, offset: caretOffset(editor) }),
        )),
        registerXlideCommand('xlide.refactor.implementInterface', () => runProjectWide(
            deps,
            async (source, _editor, project) => {
                const pick = await pickInterface(source);
                if (!pick) {
                    return undefined;
                }
                return implementInterface({
                    source,
                    moduleSources: project.sources,
                    ...pick,
                });
            },
        )),
        registerXlideCommand('xlide.refactor.introduceParameter', () => runProjectWide(
            deps,
            async (source, editor, project) => introduceParameter({
                source,
                offset: caretOffset(editor),
                moduleName: project.moduleName,
                otherModuleSources: project.sources,
                moduleKinds: project.moduleKinds,
            }),
        )),
        registerXlideCommand('xlide.refactor.moveToModule', () => runProjectWide(
            deps,
            async (source, editor, project) => {
                const targets = Object.keys(project.sources).filter(name => project.moduleKinds[name] === 'standard');
                const target = await pickModule(targets, project.moduleName);
                if (!target) {
                    return undefined;
                }
                return moveToModule({
                    source,
                    offset: caretOffset(editor),
                    moduleName: project.moduleName,
                    targetModuleName: target,
                    otherModuleSources: project.sources,
                    moduleKinds: project.moduleKinds,
                });
            },
        )),
    ];
}

/** A refactoring that needs nothing but the open module. */
async function runLocal(
    compute: (source: string, editor: vscode.TextEditor) => VbaRefactorResult,
): Promise<void> {
    const editor = vbaEditor();
    if (!editor) { return; }
    await applyResult(editor, compute(editor.document.getText(), editor));
}

interface ProjectText {
    moduleName: string;
    /** Every OTHER module in the project, keyed by name. */
    sources: Record<string, string>;
    moduleKinds: Record<string, ModuleSymbolKind>;
}

/** A refactoring that reads or writes other modules of the same project. */
async function runProjectWide(
    deps: CommandDeps,
    compute: (
        source: string,
        editor: vscode.TextEditor,
        project: ProjectText,
    ) => Promise<VbaRefactorResult | undefined>,
): Promise<void> {
    const editor = vbaEditor();
    if (!editor) { return; }
    const location = moduleLocationOfDocument(editor.document);
    if (!location) {
        vscode.window.showWarningMessage(uiT('ui.commands.refactor.notProjectModule'));
        return;
    }

    const sources: Record<string, string> = {};
    const moduleKinds: Record<string, ModuleSymbolKind> = {};
    try {
        if (typeof deps.vbaIndex?.getAllModules === 'function') {
            const allModules = applyOpenDocumentSources(
                await deps.vbaIndex.getAllModules(location.projectPath),
                location.projectPath,
            );
            for (const module of allModules) {
                moduleKinds[module.moduleName] = moduleKindFromType(module.type);
                if (moduleIdentityKey(module.moduleName) === moduleIdentityKey(location.moduleName)) { continue; }
                sources[module.moduleName] = module.source;
            }
        } else {
            const modules = await deps.bridge.call<Array<{ name: string; type?: string }>>(
                'listModules', { path: location.projectPath },
            );
            const loaded: Array<{ moduleName: string; source: string; type?: string }> = [];
            for (const module of modules) {
                moduleKinds[module.name] = moduleKindFromType(module.type);
                if (moduleIdentityKey(module.name) === moduleIdentityKey(location.moduleName)) { continue; }
                const read = await deps.bridge.call<{ source: string }>(
                    'readModule', { path: location.projectPath, module: module.name },
                );
                loaded.push({ moduleName: module.name, source: read.source, type: module.type });
            }
            for (const module of applyOpenDocumentSources(loaded, location.projectPath)) {
                sources[module.moduleName] = module.source;
            }
        }
    } catch (err) {
        vscode.window.showErrorMessage(
            uiT('ui.commands.refactor.couldNotReadProjectModules', {
                error: err instanceof Error ? err.message : String(err),
            }),
        );
        return;
    }

    const result = await compute(
        editor.document.getText(),
        editor,
        { moduleName: location.moduleName, sources, moduleKinds },
    );
    if (!result) { return; }
    await applyResult(editor, result, deps, location.projectPath);
}

/**
 * Applies a result, or reports the refusal. Edits to other modules go through
 * the project engine rather than a workspace edit, since a project module has
 * no file of its own until it is opened.
 */
async function applyResult(
    editor: vscode.TextEditor,
    result: VbaRefactorResult,
    deps?: CommandDeps,
    projectPath?: string,
): Promise<void> {
    if (!result.ok) {
        vscode.window.showInformationMessage(uiT('ui.commands.refactor.refusalPrefix', { reason: result.reason }));
        return;
    }

    if (!await vscode.workspace.applyEdit(workspaceEditFor(editor.document, result.edits))) {
        vscode.window.showErrorMessage(uiT('ui.commands.refactor.couldNotApply'));
        return;
    }

    if (result.otherModules?.length && deps && projectPath) {
        // All or nothing: a signature changed in one module and not repointed
        // in another leaves the project not compiling, so a failure here is
        // reported rather than swallowed. Each write takes the shared path, so
        // Office coordination applies and an open copy of the module reloads.
        try {
            let wroteDiskModule = false;
            for (const module of result.otherModules) {
                try {
                    const openDoc = vscode.workspace.textDocuments.find((doc) => {
                        if (doc.isClosed) { return false; }
                        const loc = moduleLocationOfDocument(doc);
                        return loc !== undefined
                            && sameProjectPath(loc.projectPath, projectPath)
                            && moduleIdentityKey(loc.moduleName) === moduleIdentityKey(module.moduleName);
                    });
                    if (openDoc?.isDirty) {
                        const applied = await vscode.workspace.applyEdit(workspaceEditFor(openDoc, module.edits));
                        if (!applied) {
                            throw new Error(uiT('ui.commands.refactor.workspaceEditDeclined'));
                        }
                        continue;
                    }
                    const read = await deps.bridge.call<{ source: string }>(
                        'readModule', { path: projectPath, module: module.moduleName },
                    );
                    const updated = applyVbaTextEdits(read.source, module.edits);
                    await writeProjectModule(
                        deps,
                        { filePath: projectPath, moduleName: module.moduleName, source: updated },
                        { refreshProjectState: false },
                    );
                    wroteDiskModule = true;
                } catch (err) {
                    vscode.window.showErrorMessage(
                        uiT('ui.commands.refactor.otherModuleUpdateFailed', {
                            moduleName: module.moduleName,
                            error: err instanceof Error ? err.message : String(err),
                        }),
                    );
                    return;
                }
            }
            if (wroteDiskModule) {
                refreshProjectState(deps, projectPath);
            }
        } catch {
            refreshProjectState(deps, projectPath);
        }
    }

    if (result.renameSpan) {
        const at = editor.document.positionAt(result.renameSpan.start);
        editor.selection = new vscode.Selection(
            at,
            editor.document.positionAt(result.renameSpan.end),
        );
        editor.revealRange(new vscode.Range(at, at));
    }
    statusMessage(uiT('ui.commands.refactor.appliedStatus', { title: result.title }));
}

function vbaEditor(): vscode.TextEditor | undefined {
    const editor = vscode.window.activeTextEditor;
    if (!editor || !isVbaDocument(editor.document)) {
        vscode.window.showWarningMessage(uiT('ui.commands.refactor.openModuleFirst'));
        return undefined;
    }
    return editor;
}

function caretOffset(editor: vscode.TextEditor): number {
    return editor.document.offsetAt(editor.selection.active);
}

function selectionSpan(editor: vscode.TextEditor): { start: number; end: number } {
    return {
        start: editor.document.offsetAt(editor.selection.start),
        end: editor.document.offsetAt(editor.selection.end),
    };
}

/** Which interface, when the class implements more than one. Returns undefined if the user cancelled. */
async function pickInterface(source: string): Promise<{ interfaceName?: string } | undefined> {
    const names = implementsNames(source);
    if (names.length <= 1) {
        return {};
    }
    const picked = await vscode.window.showQuickPick(names, {
        title: uiT('ui.commands.refactor.pickInterfaceTitle'),
    });
    return picked ? { interfaceName: picked } : undefined;
}

async function pickModule(names: string[], exclude: string): Promise<string | undefined> {
    const choices = names.filter((name) => name.toLowerCase() !== exclude.toLowerCase()).sort();
    if (choices.length === 0) {
        vscode.window.showInformationMessage(uiT('ui.commands.refactor.noOtherStandardModule'));
        return undefined;
    }
    return vscode.window.showQuickPick(choices, { title: uiT('ui.commands.refactor.pickTargetModuleTitle') });
}
