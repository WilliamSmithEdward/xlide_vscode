// Editor Productivity Commands for VBA authoring (#526, #530):
//   - xlide.generateDocComment
//   - xlide.wrapInErrorHandler
//   - xlide.wrapInExcelStateGuard
//   - xlide.generateClassProperties
//   - xlide.alignAsClauses
//   - xlide.newModuleFromTemplate

import * as vscode from 'vscode';
import { officeHostForPath, type OfficeHostApp } from '../officeHostApps';
import { writeProjectModule } from '../projectModuleOperations';
import type { ProjectEngine } from '../projectEngine';
import type { XlideNode } from '../projectExplorer';
import { uiT } from '../uiI18n';
import '../uiI18nCommandsCatalog';
import { errorMessage } from '../util/errors';
import {
    alignAsClauses,
    generateClassProperties,
    wrapProcedureInErrorHandler,
} from '../vbaCodeGenerators';
import {
    generateProcedureDocCommentEdit,
    type ParsedVbaParam,
} from '../vbaDocCommentGenerator';
import { moduleLocationOfDocument } from '../vbaDocumentLocation';
import {
    getModuleTemplates,
    parseCustomModuleTemplates,
    renderCustomModuleTemplate,
    renderModuleTemplate,
    type CustomModuleTemplate,
    type ModuleTemplateDef,
} from '../vbaModuleTemplates';
import { vbaIndentUnit } from '../vbaSmartEnter';
import { validateVbaModuleName } from '../vbaSourceScan';
import { registerXlideCommand } from '../xlideCommandRegistration';
import {
    isProjectLockedError,
    isVbaDocument,
    reportProjectLocked,
} from '../xlideFileSystem';
import { recordXlideWriteAuditEvent as recordWriteAudit } from '../xlideWriteAudit';
import { targetProjectPathForCreate } from './projectCrudCommands';
import {
    logChangeSummary,
    openModuleDocument,
    outputLogger,
    resolveProjectPath,
    statusMessage,
    type CommandDeps,
} from './shared';

interface TemplateQuickPickItem extends vscode.QuickPickItem {
    defaultName: string;
    builtIn?: ModuleTemplateDef;
    custom?: CustomModuleTemplate;
}

export function registerProductivityCommands(deps: CommandDeps): vscode.Disposable[] {
    const { bridge, out } = deps;
    const log = outputLogger(out);

    return [
        registerXlideCommand('xlide.generateDocComment', () => runGenerateDocComment()),
        registerXlideCommand('xlide.wrapInErrorHandler', () => runWrapErrorHandler(false)),
        registerXlideCommand('xlide.wrapInExcelStateGuard', () => runWrapErrorHandler(true)),
        registerXlideCommand('xlide.generateClassProperties', () => runGenerateClassProperties()),
        registerXlideCommand('xlide.alignAsClauses', () => runAlignAsClauses()),
        registerXlideCommand('xlide.newModuleFromTemplate', (node?: XlideNode) =>
            runNewModuleFromTemplate(deps, bridge, log, node),
        ),
    ];
}

function vbaEditor(): vscode.TextEditor | undefined {
    const editor = vscode.window.activeTextEditor;
    if (!editor || !isVbaDocument(editor.document)) {
        void vscode.window.showWarningMessage(uiT('ui.commands.productivity.openModuleFirst'));
        return undefined;
    }
    return editor;
}

function isHighSurrogate(codeUnit: number): boolean {
    return codeUnit >= 0xd800 && codeUnit <= 0xdbff;
}

function isLowSurrogate(codeUnit: number): boolean {
    return codeUnit >= 0xdc00 && codeUnit <= 0xdfff;
}

/**
 * Builds a minimal single-range WorkspaceEdit transforming `before` into `after`,
 * keeping surrounding cursor/scroll state and gutter diff marks intact without
 * splitting CRLF or UTF-16 surrogate pairs.
 */
function minimalReplaceEdit(
    document: vscode.TextDocument,
    before: string,
    after: string,
): vscode.WorkspaceEdit {
    let prefix = 0;
    const minLen = Math.min(before.length, after.length);
    while (prefix < minLen && before.charCodeAt(prefix) === after.charCodeAt(prefix)) {
        prefix++;
    }
    if (prefix > 0 && before.charCodeAt(prefix - 1) === 0x0d && before.charCodeAt(prefix) === 0x0a) {
        prefix--;
    } else if (prefix > 0 && isHighSurrogate(before.charCodeAt(prefix - 1))) {
        prefix--;
    }

    let beforeEnd = before.length;
    let afterEnd = after.length;
    while (
        beforeEnd > prefix &&
        afterEnd > prefix &&
        before.charCodeAt(beforeEnd - 1) === after.charCodeAt(afterEnd - 1)
    ) {
        beforeEnd--;
        afterEnd--;
    }
    if (
        beforeEnd > prefix &&
        beforeEnd < before.length &&
        afterEnd < after.length &&
        before.charCodeAt(beforeEnd - 1) === 0x0d &&
        before.charCodeAt(beforeEnd) === 0x0a
    ) {
        beforeEnd++;
        afterEnd++;
    } else if (
        beforeEnd > prefix &&
        beforeEnd < before.length &&
        afterEnd < after.length &&
        isLowSurrogate(before.charCodeAt(beforeEnd))
    ) {
        beforeEnd++;
        afterEnd++;
    }

    const edit = new vscode.WorkspaceEdit();
    edit.replace(
        document.uri,
        new vscode.Range(document.positionAt(prefix), document.positionAt(beforeEnd)),
        after.slice(prefix, afterEnd),
    );
    return edit;
}

function formatParamDescription(param: ParsedVbaParam): string {
    const qualifiers: string[] = [param.typeName];
    if (param.optional) {
        qualifiers.push('Optional');
    }
    if (param.paramArray) {
        qualifiers.push('ParamArray');
    }
    return uiT('ui.commands.productivity.docComment.paramPlaceholder', {
        name: param.name,
        type: qualifiers.join(', '),
    });
}

async function runGenerateDocComment(): Promise<void> {
    const editor = vbaEditor();
    if (!editor) {
        return;
    }

    const source = editor.document.getText();
    const line1Based = editor.selection.active.line + 1;
    const result = generateProcedureDocCommentEdit(source, line1Based, {
        summary: (name) =>
            uiT('ui.commands.productivity.docComment.summaryPlaceholder', { name }),
        param: formatParamDescription,
        returns: (returnType) =>
            uiT('ui.commands.productivity.docComment.returnsPlaceholder', { returnType }),
    });

    if (!result.ok) {
        const message =
            result.reason === 'already-documented'
                ? uiT('ui.commands.productivity.docComment.alreadyDocumented')
                : uiT('ui.commands.productivity.docComment.noProcedure');
        void vscode.window.showInformationMessage(message);
        return;
    }

    const insertPos = editor.document.positionAt(result.insertOffset);
    const edit = new vscode.WorkspaceEdit();
    edit.replace(editor.document.uri, new vscode.Range(insertPos, insertPos), result.text);
    if (!(await vscode.workspace.applyEdit(edit))) {
        void vscode.window.showErrorMessage(uiT('ui.commands.productivity.couldNotApplyEdit'));
        return;
    }

    // Place selection across the summary placeholder text on the summary line.
    const firstLine = result.text.split(/\r\n|\r|\n/, 1)[0] ?? '';
    const openTag = '<summary>';
    const closeTag = '</summary>';
    const openIdx = firstLine.indexOf(openTag);
    const closeIdx = openIdx >= 0 ? firstLine.indexOf(closeTag, openIdx + openTag.length) : -1;
    if (openIdx >= 0 && closeIdx >= openIdx + openTag.length) {
        const startPos = new vscode.Position(
            insertPos.line,
            insertPos.character + openIdx + openTag.length,
        );
        const endPos = new vscode.Position(insertPos.line, insertPos.character + closeIdx);
        editor.selection = new vscode.Selection(startPos, endPos);
        editor.revealRange?.(new vscode.Range(startPos, endPos));
    } else {
        editor.selection = new vscode.Selection(insertPos, insertPos);
        editor.revealRange?.(new vscode.Range(insertPos, insertPos));
    }

    statusMessage(
        uiT('ui.commands.productivity.docComment.insertedStatus', { name: result.procedureName }),
    );
}

async function runWrapErrorHandler(guardApplicationState: boolean): Promise<void> {
    const editor = vbaEditor();
    if (!editor) {
        return;
    }

    const source = editor.document.getText();
    const line1Based = editor.selection.active.line + 1;
    const indent = vbaIndentUnit(editor.options ?? {});
    const projectPath = moduleLocationOfDocument(editor.document)?.projectPath;
    const detectedHost = projectPath ? officeHostForPath(projectPath) : undefined;
    const result = wrapProcedureInErrorHandler(source, line1Based, {
        ...(guardApplicationState ? { stateGuardHost: detectedHost ?? 'excel' } : {}),
        indent,
    });

    if (!result.changed) {
        const message =
            result.reason === 'already-handled'
                ? uiT('ui.commands.productivity.errorHandler.alreadyHandled')
                : uiT('ui.commands.productivity.errorHandler.noProcedure');
        void vscode.window.showInformationMessage(message);
        return;
    }

    if (!(await vscode.workspace.applyEdit(minimalReplaceEdit(editor.document, source, result.source)))) {
        void vscode.window.showErrorMessage(uiT('ui.commands.productivity.couldNotApplyEdit'));
        return;
    }

    statusMessage(
        guardApplicationState
            ? uiT('ui.commands.productivity.errorHandler.wrappedExcelStateStatus')
            : uiT('ui.commands.productivity.errorHandler.wrappedStatus'),
    );
}

async function runGenerateClassProperties(): Promise<void> {
    const editor = vbaEditor();
    if (!editor) {
        return;
    }

    const source = editor.document.getText();
    const startLine = editor.selection.start.line + 1;
    const endLine = editor.selection.end.line + 1;
    const indent = vbaIndentUnit(editor.options ?? {});
    const result = generateClassProperties(source, startLine, endLine, indent);

    if (!result.changed) {
        void vscode.window.showInformationMessage(
            uiT('ui.commands.productivity.classProperties.noFields'),
        );
        return;
    }

    if (!(await vscode.workspace.applyEdit(minimalReplaceEdit(editor.document, source, result.source)))) {
        void vscode.window.showErrorMessage(uiT('ui.commands.productivity.couldNotApplyEdit'));
        return;
    }

    statusMessage(uiT('ui.commands.productivity.classProperties.generatedStatus'));
}

async function runAlignAsClauses(): Promise<void> {
    const editor = vbaEditor();
    if (!editor) {
        return;
    }

    const source = editor.document.getText();
    const selection = editor.selection;
    const isEmpty =
        typeof selection.isEmpty === 'boolean'
            ? selection.isEmpty
            : selection.start.line === selection.end.line &&
              selection.start.character === selection.end.character;
    const rawTab = Number(editor.options?.tabSize);
    const tabSize = Number.isInteger(rawTab) && rawTab > 0 ? rawTab : undefined;

    const aligned = alignAsClauses(source, {
        ...(tabSize !== undefined ? { tabSize } : {}),
        ...(isEmpty
            ? {}
            : {
                  startLine: selection.start.line + 1,
                  endLine: selection.end.line + 1,
              }),
    });

    if (aligned === source) {
        statusMessage(uiT('ui.commands.productivity.alignAs.alreadyAlignedStatus'));
        return;
    }

    if (!(await vscode.workspace.applyEdit(minimalReplaceEdit(editor.document, source, aligned)))) {
        void vscode.window.showErrorMessage(uiT('ui.commands.productivity.couldNotApplyEdit'));
        return;
    }

    statusMessage(uiT('ui.commands.productivity.alignAs.alignedStatus'));
}

function readCustomTemplates(): CustomModuleTemplate[] {
    const raw = vscode.workspace.getConfiguration('xlide').get<unknown>('templates.custom');
    if (typeof raw === 'string') {
        return parseCustomModuleTemplates(raw);
    }
    if (Array.isArray(raw) || (raw && typeof raw === 'object')) {
        try {
            return parseCustomModuleTemplates(JSON.stringify(raw));
        } catch {
            return [];
        }
    }
    return [];
}

function localizedBuiltInTemplateText(
    tpl: ModuleTemplateDef,
    host?: OfficeHostApp,
): { title: string; description: string } {
    switch (tpl.id) {
        case 'utility':
            return {
                title: uiT('ui.commands.productivity.template.utility.title'),
                description: uiT('ui.commands.productivity.template.utility.desc'),
            };
        case 'class':
            return {
                title: uiT('ui.commands.productivity.template.class.title'),
                description: uiT('ui.commands.productivity.template.class.desc'),
            };
        case 'interface':
            return {
                title: uiT('ui.commands.productivity.template.interface.title'),
                description: uiT('ui.commands.productivity.template.interface.desc'),
            };
        case 'tests':
            return {
                title: uiT('ui.commands.productivity.template.tests.title'),
                description: uiT('ui.commands.productivity.template.tests.desc'),
            };
        case 'events':
            switch (host) {
                case 'excel':
                    return {
                        title: uiT('ui.commands.productivity.template.events.excel.title'),
                        description: uiT('ui.commands.productivity.template.events.excel.desc'),
                    };
                case 'word':
                    return {
                        title: uiT('ui.commands.productivity.template.events.word.title'),
                        description: uiT('ui.commands.productivity.template.events.word.desc'),
                    };
                case 'powerpoint':
                    return {
                        title: uiT('ui.commands.productivity.template.events.powerpoint.title'),
                        description: uiT('ui.commands.productivity.template.events.powerpoint.desc'),
                    };
                case 'access':
                    return {
                        title: uiT('ui.commands.productivity.template.events.access.title'),
                        description: uiT('ui.commands.productivity.template.events.access.desc'),
                    };
                default:
                    return {
                        title: uiT('ui.commands.productivity.template.events.title'),
                        description: uiT('ui.commands.productivity.template.events.desc'),
                    };
            }
        default:
            return {
                title: tpl.title,
                description: tpl.description,
            };
    }
}

async function existingModuleNamesLower(
    bridge: ProjectEngine,
    filePath: string,
): Promise<Set<string>> {
    try {
        const modules = await bridge.call<Array<{ name: string }>>('listModules', {
            path: filePath,
        });
        return new Set(modules.map((m) => m.name.toLowerCase()));
    } catch {
        // Skip duplicate check if the project is currently locked; the write
        // path itself will report the lock clearly.
        return new Set();
    }
}

async function runNewModuleFromTemplate(
    deps: CommandDeps,
    bridge: ProjectEngine,
    log: (msg: string) => void,
    node?: XlideNode,
): Promise<void> {
    const projectPath =
        targetProjectPathForCreate(node) ??
        resolveProjectPath(node) ??
        (vscode.window.activeTextEditor
            ? moduleLocationOfDocument(vscode.window.activeTextEditor.document)?.projectPath
            : undefined);

    if (!projectPath) {
        void vscode.window.showInformationMessage(
            uiT('ui.commands.productivity.newModuleFromTemplate.noProject'),
        );
        return;
    }

    const host = officeHostForPath(projectPath);
    const builtIns = getModuleTemplates(host);
    const customs = readCustomTemplates();

    const items: TemplateQuickPickItem[] = [
        ...builtIns.map((tpl) => {
            const text = localizedBuiltInTemplateText(tpl, host);
            return {
                label: text.title,
                description: text.description,
                detail:
                    tpl.componentKind === 2
                        ? uiT('ui.commands.productivity.template.kindClass', {
                              defaultName: tpl.defaultName,
                          })
                        : uiT('ui.commands.productivity.template.kindStandard', {
                              defaultName: tpl.defaultName,
                          }),
                defaultName: tpl.defaultName,
                builtIn: tpl,
            };
        }),
        ...customs.map((tpl) => ({
            label: tpl.title,
            description:
                tpl.description ?? uiT('ui.commands.productivity.template.customDefaultDesc'),
            detail:
                tpl.componentKind === 2
                    ? uiT('ui.commands.productivity.template.kindClassCustom', {
                          defaultName: tpl.defaultName,
                      })
                    : uiT('ui.commands.productivity.template.kindStandardCustom', {
                          defaultName: tpl.defaultName,
                      }),
            defaultName: tpl.defaultName,
            custom: tpl,
        })),
    ];

    const picked = await vscode.window.showQuickPick(items, {
        title: uiT('ui.commands.productivity.newModuleFromTemplate.pickTitle'),
        placeHolder: uiT('ui.commands.productivity.newModuleFromTemplate.pickPlaceholder'),
        matchOnDescription: true,
    });
    if (!picked) {
        return;
    }

    const existing = await existingModuleNamesLower(bridge, projectPath);
    const rawName = await vscode.window.showInputBox({
        prompt: uiT('ui.commands.productivity.newModuleFromTemplate.namePrompt'),
        value: picked.defaultName,
        placeHolder: picked.defaultName,
        validateInput: (value) => {
            const trimmed = value.trim();
            const syntax = validateVbaModuleName(trimmed);
            if (syntax) {
                return syntax;
            }
            if (existing.has(trimmed.toLowerCase())) {
                return uiT('ui.commands.productivity.newModuleFromTemplate.moduleAlreadyExists', {
                    name: trimmed,
                });
            }
            return undefined;
        },
    });
    if (!rawName) {
        return;
    }

    const rendered = picked.builtIn
        ? renderModuleTemplate(picked.builtIn.id, rawName, host)
        : picked.custom
          ? renderCustomModuleTemplate(picked.custom, rawName)
          : null;
    if (!rendered) {
        return;
    }

    const operation = rendered.componentKind === 2 ? 'create-class-module' : 'create-module';
    try {
        await writeProjectModule(deps, {
            filePath: projectPath,
            moduleName: rendered.name,
            source: rendered.source,
            kind: rendered.componentKind === 2 ? 'class' : 'standard',
        });
        const summaryText = logChangeSummary(log, 'newModuleFromTemplate', {
            operation: 'Create module from template',
            changed: [rendered.name],
        });
        recordWriteAudit({
            command: 'xlide.newModuleFromTemplate',
            operation,
            outcome: 'succeeded',
            projectPath,
            moduleName: rendered.name,
            summary: summaryText,
        });
        const doc = await openModuleDocument(projectPath, rendered.name);
        await vscode.window.showTextDocument(doc, { preview: false });
        statusMessage(
            uiT('ui.commands.productivity.newModuleFromTemplate.createdStatus', {
                name: rendered.name,
            }),
        );
    } catch (err) {
        recordWriteAudit({
            command: 'xlide.newModuleFromTemplate',
            operation,
            outcome: 'failed',
            projectPath,
            moduleName: rendered.name,
            summary: 'Create module from template: 0 changed, 1 failed',
            error: err,
        });
        if (isProjectLockedError(errorMessage(err))) {
            reportProjectLocked(projectPath, 'write', err);
        } else {
            void vscode.window.showErrorMessage(
                uiT('ui.commands.productivity.newModuleFromTemplate.failedError', {
                    error: errorMessage(err),
                }),
            );
        }
    }
}
