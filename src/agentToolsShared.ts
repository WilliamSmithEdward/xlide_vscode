import * as vscode from 'vscode';
import * as path from 'path';
import { isInWorkspaceFolder } from './util/workspaceUris';
import { ProjectEngine } from './projectEngine';
import { ProjectExplorer } from './projectExplorer';
import { isPathXlideIgnored } from './macroContainerDiscovery';
import { normalizeIgnorePath } from './xlideIgnore';
import { canAddVbaProjectTo, containerAppNameForPath } from './macroContainerUi';
import {
    presentAgentModuleWrite,
    type AgentWriteReviewDeps,
} from './xlideAgentDiff';
import {
    deleteProjectModule,
    writeProjectModule,
    type ProjectModuleOperationDeps,
} from './projectModuleOperations';
import { formatChangeSummary, withWriteAudit } from './xlideWriteAudit';
import { runWriteWithHostCoordination } from './officeWriteCoordinator';
import type { GitModuleCompareDeps } from './gitModuleCompare';
import type { PowerQueryDetail } from './vba/powerQuery/workbookPowerQuery';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';

export interface WriteModuleForAgentRequest {
    command: 'xlide_writeModule' | 'xlide_editModule';
    operationLabel: string;
    filePath: string;
    moduleName: string;
    source: string;
    kind?: string;
    wantsReview: boolean;
    before: { source: string; existed: boolean };
}

export interface AgentToolsContext {
    readonly bridge: ProjectEngine;
    readonly explorer: ProjectExplorer;
    readonly ops: ProjectModuleOperationDeps;
    readonly agentDiffDeps: AgentWriteReviewDeps;
    readonly gitDeps: GitModuleCompareDeps;
    readonly pqFsProvider?: { notifyQueryChanged(projectPath: string, queryName: string): void };
    readonly registerTool: <T>(name: string, tool: vscode.LanguageModelTool<T>) => vscode.Disposable;
    readonly writeModuleForAgent: (request: WriteModuleForAgentRequest) => Promise<string>;
}

export function textResult(value: string): vscode.LanguageModelToolResult {
    return new vscode.LanguageModelToolResult([
        new vscode.LanguageModelTextPart(value),
    ]);
}

/** `text` as an inline code span, fenced past any backticks it holds. */
export function codeSpan(text: string): string {
    const longest = Math.max(0, ...(text.match(/`+/g) ?? []).map((run) => run.length));
    const fence = '`'.repeat(longest + 1);
    return `${fence} ${text} ${fence}`;
}

/**
 * The prepareInvocation of a tool that only reads. A file in the workspace
 * is read without asking. Anything else asks first. An agent following
 * instructions planted in a module or a cell could otherwise pull code and
 * data from any Office file the user can open into the chat.
 */
export function confirmReadOutsideWorkspace(filePath: unknown): vscode.PreparedToolInvocation | undefined {
    if (typeof filePath === 'string' && isInWorkspaceFolder(filePath)) {
        return undefined;
    }
    const shown = typeof filePath === 'string' ? codeSpan(filePath) : uiT('ui.commands.agent.aFile');
    return {
        confirmationMessages: {
            title: uiT('ui.commands.agent.readOutsideWorkspaceTitle'),
            message: new vscode.MarkdownString(
                uiT('ui.commands.agent.readOutsideWorkspaceMessage', { shown }),
            ),
        },
    };
}

/**
 * The line a listing tool adds when it found no code, said plainly enough
 * that an agent does not read it as a failure.
 *
 * A bare `[]` is ambiguous in a way that matters: a project with nothing in
 * it will take a new module, and a file with no project at all will not.
 * Neither is an error - a workbook saved as .xlsm before the first macro is
 * written has no VBA project in it, and XLIDE reads it perfectly well - so
 * the answer says which state it is rather than leaving an agent to find out
 * by having a write refused.
 */
export async function noCodeNote(bridge: ProjectEngine, filePath: string): Promise<string> {
    const name = path.basename(filePath);
    const app = containerAppNameForPath(filePath);
    let hasVbaProject: boolean;
    try {
        ({ hasVbaProject } = await bridge.call<{ hasVbaProject: boolean }>(
            'hasVbaProject', { path: filePath },
        ));
    } catch {
        return '';
    }
    return hasVbaProject
        ? `\n\n${name} has a VBA project with no modules in it yet. This is not an error; `
            + 'xlide_writeModule adds the first one.'
        : `\n\n${name} has no VBA project in it at all, which is how ${app} saves a macro-enabled `
            + 'file that has never held a macro. This is not an error and there is nothing to '
            + 'retry: XLIDE read the file fine. xlide_writeModule cannot put the first module in. '
            + (canAddVbaProjectTo(filePath)
                ? "Ask the user to add a project: the file's \"No VBA in this file yet\" row in the XLIDE tree "
                    + 'offers Add VBA Project. '
                : `This is a legacy file, so the first macro has to be written in ${app} and saved. `)
            + 'Everything else about the file (sheets, cells, shapes) is readable and writable now.';
}

function isAbsoluteCrossPlatform(value: string): boolean {
    return value.startsWith('/') || value.startsWith('\\') || /^[a-zA-Z]:[/\\]/.test(value);
}

function resolveFolderAgainstFile(folder: string, filePath: string | undefined): string {
    if (isAbsoluteCrossPlatform(folder) || !filePath) {
        return folder;
    }
    const normFile = normalizeIgnorePath(filePath);
    const lastSlash = normFile.lastIndexOf('/');
    const baseDir = lastSlash > 0 ? normFile.slice(0, lastSlash) : lastSlash === 0 ? '/' : '';
    return baseDir ? normalizeIgnorePath(`${baseDir}/${folder}`) : folder;
}

export async function findIgnoredToolPath(input: Record<string, unknown>): Promise<string | undefined> {
    const filePath = typeof input.filePath === 'string' && input.filePath.length > 0
        ? input.filePath
        : undefined;
    if (filePath && await isPathXlideIgnored(filePath)) {
        return filePath;
    }
    for (const folderKey of ['exportFolder', 'importFolder'] as const) {
        const folder = input[folderKey];
        if (typeof folder === 'string' && folder.length > 0) {
            const resolved = resolveFolderAgainstFile(folder, filePath);
            if (await isPathXlideIgnored(resolved, { isDirectory: true })) {
                return folder;
            }
        }
    }
    return undefined;
}

export function createAgentDiffDeps(
    bridge: ProjectEngine,
    explorer: ProjectExplorer,
    ops: ProjectModuleOperationDeps,
    pqFsProvider?: { notifyQueryChanged(projectPath: string, queryName: string): void },
): AgentWriteReviewDeps {
    // Revert runs through the same audited write path as the tools, so the
    // audit log shows the user's revert next to the agent write it undoes.
    return {
        readModuleSource: async (filePath: string, moduleName: string): Promise<string> => {
            const current = await bridge.call<{ source: string }>(
                'readModule', { path: filePath, module: moduleName },
            );
            return current.source;
        },
        writeModuleSource: async (filePath: string, moduleName: string, source: string): Promise<void> => {
            await withWriteAudit({
                command: 'xlide.revertAgentChange',
                operation: 'write-module',
                projectPath: filePath,
                moduleName,
                failedSummary: 'Revert agent change: 0 changed, 1 failed',
            }, async () => ({
                // agentReviewHandled: the revert resolves its own review.
                result: await writeProjectModule(
                    ops,
                    { filePath, moduleName, source },
                    { agentReviewHandled: true },
                ),
                summary: 'Revert agent change: 1 changed',
            }));
        },
        deleteModule: async (filePath: string, moduleName: string): Promise<void> => {
            await withWriteAudit({
                command: 'xlide.revertAgentChange',
                operation: 'delete-module',
                projectPath: filePath,
                moduleName,
                failedSummary: 'Revert agent change: 0 changed, 1 failed',
            }, async () => ({
                result: await deleteProjectModule(ops, { filePath, moduleName }),
                summary: 'Revert agent change: 1 removed',
            }));
        },
        readPowerQueryFormula: async (filePath: string, queryName: string): Promise<string> => {
            const current = await bridge.call<PowerQueryDetail>(
                'readPowerQuery', { path: filePath, query: queryName },
            );
            return current.formula;
        },
        writePowerQueryFormula: async (filePath: string, queryName: string, formula: string): Promise<void> => {
            await withWriteAudit({
                command: 'xlide.revertAgentChange',
                operation: 'writePowerQuery',
                projectPath: filePath,
                moduleName: queryName,
                failedSummary: `Revert agent Power Query "${queryName}": 0 changed, 1 failed`,
            }, async () => {
                await runWriteWithHostCoordination(filePath, () => bridge.call('writePowerQuery', {
                    path: filePath,
                    query: queryName,
                    formula,
                }));
                return { result: true, summary: `Revert agent Power Query "${queryName}": 1 changed` };
            });
            pqFsProvider?.notifyQueryChanged(filePath, queryName);
            explorer.refreshPowerQueries(filePath);
        },
        deletePowerQuery: async (filePath: string, queryName: string): Promise<void> => {
            await withWriteAudit({
                command: 'xlide.revertAgentChange',
                operation: 'deletePowerQuery',
                projectPath: filePath,
                moduleName: queryName,
                failedSummary: `Revert agent Power Query "${queryName}": 0 removed, 1 failed`,
            }, async () => {
                await runWriteWithHostCoordination(filePath, () => bridge.call('deletePowerQuery', {
                    path: filePath,
                    query: queryName,
                }));
                return { result: true, summary: `Revert agent Power Query "${queryName}": 1 removed` };
            });
            pqFsProvider?.notifyQueryChanged(filePath, queryName);
            explorer.refreshPowerQueries(filePath);
        },
    };
}

/**
 * Writes a module the way the write tools do, and presents the write for
 * review when the call is chat-driven: the before-image the caller read,
 * against what the module holds now. Returns the summary line for the result.
 */
export function createWriteModuleForAgent(
    ops: ProjectModuleOperationDeps,
    agentDiffDeps: AgentWriteReviewDeps,
): (request: WriteModuleForAgentRequest) => Promise<string> {
    return async (request: WriteModuleForAgentRequest): Promise<string> => {
        const { filePath, moduleName, kind } = request;
        const { summary } = await withWriteAudit({
            command: request.command,
            operation: 'write-module',
            projectPath: filePath,
            moduleName,
            failedSummary: `${request.operationLabel}: 0 changed, 1 failed`,
        }, async () => {
            // agentReviewHandled only when a review will actually be
            // presented below; a token-less programmatic write is tracked
            // like any other out-of-band write.
            const result = await writeProjectModule(
                ops,
                { filePath, moduleName, source: request.source, ...(kind !== undefined ? { kind } : {}) },
                { agentReviewHandled: request.wantsReview },
            );
            return {
                result,
                summary: formatChangeSummary({ operation: request.operationLabel, changed: [moduleName] }),
            };
        });
        if (request.wantsReview) {
            let afterSource = request.source;
            try {
                afterSource = await agentDiffDeps.readModuleSource(filePath, moduleName);
            } catch {
                // The write succeeded; the review still opens with the
                // requested source as the after-image.
            }
            void presentAgentModuleWrite(filePath, moduleName, {
                before: request.before.source,
                beforeExisted: request.before.existed,
                after: afterSource,
            });
        }
        return summary;
    };
}
