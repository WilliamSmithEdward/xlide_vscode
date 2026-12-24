import * as vscode from 'vscode';
import { checkModuleContentToken, moduleContentToken } from './moduleContentToken';
import { errorMessage } from './util/errors';
import {
    agentWriteDiffsEnabled,
    discardPendingAgentReview,
    pqAgentReviewKey,
    presentAgentModuleWrite,
    renamePendingAgentReview,
} from './xlideAgentDiff';
import { withWriteAudit } from './xlideWriteAudit';
import { runWriteWithHostCoordination } from './officeWriteCoordinator';
import type { PowerQueryDetail, PowerQueryProjectListing } from './vba/powerQuery/workbookPowerQuery';
import { previewPowerQuery } from './powerQuery/pqLivePreview';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';
import {
    confirmReadOutsideWorkspace,
    textResult,
    type AgentToolsContext,
} from './agentToolsShared';

interface ListQueriesInput { filePath: string; }
interface ReadQueryInput { filePath: string; queryName: string; }
interface WriteQueryInput { filePath: string; queryName: string; formula: string; description?: string; groupId?: string; isPrivate?: boolean; expectedContentToken?: string; }
interface RenameQueryInput { filePath: string; queryName: string; newName: string; updateReferences?: boolean; }
interface DeleteQueryInput { filePath: string; queryName: string; }
interface PreviewQueryInput { filePath: string; queryName: string; maxRows?: number; stepName?: string; formula?: string; }

export function registerPowerQueryAgentTools(ctx: AgentToolsContext): vscode.Disposable[] {
    const { bridge, explorer, pqFsProvider, registerTool } = ctx;
    return [
        // ----------------------------------------------------------------
        // Power Query tools (list, read, write, rename, delete, preview)
        // ----------------------------------------------------------------
        registerTool<ListQueriesInput>('xlide_listQueries', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, _token) {
                const { filePath } = options.input;
                const listing = await bridge.call<PowerQueryProjectListing>('listPowerQueries', { path: filePath });
                return textResult(JSON.stringify(listing, null, 2));
            },
        }),

        registerTool<ReadQueryInput>('xlide_readQuery', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, _token) {
                const { filePath, queryName } = options.input;
                const detail = await bridge.call<PowerQueryDetail>('readPowerQuery', { path: filePath, query: queryName });
                const contentToken = moduleContentToken(detail.formula);
                return textResult(JSON.stringify({ ...detail, contentToken }, null, 2));
            },
        }),

        registerTool<WriteQueryInput>('xlide_writeQuery', {
            async invoke(options, _token) {
                const { filePath, queryName, formula, description, groupId, isPrivate, expectedContentToken } = options.input;
                if (typeof formula !== 'string') {
                    throw new Error('formula must be a string containing Power Query M code.');
                }
                let beforeFormula = '';
                let beforeExisted = false;
                const wantsReview = options.toolInvocationToken !== undefined && agentWriteDiffsEnabled();
                if (expectedContentToken || wantsReview) {
                    try {
                        const current = await bridge.call<PowerQueryDetail>('readPowerQuery', { path: filePath, query: queryName });
                        beforeFormula = current.formula;
                        beforeExisted = true;
                    } catch (err) {
                        const msg = errorMessage(err);
                        if (!/not found|no Power Query DataMashup/i.test(msg)) {
                            throw err;
                        }
                        // Creating a new query
                    }
                }
                if (expectedContentToken) {
                    const stale = checkModuleContentToken(beforeFormula, expectedContentToken, queryName);
                    if (stale) {
                        return textResult(stale.message);
                    }
                }
                const { summary } = await withWriteAudit(
                    {
                        command: 'xlide_writeQuery',
                        operation: 'writePowerQuery',
                        projectPath: filePath,
                        moduleName: queryName,
                        failedSummary: `Failed to write Power Query "${queryName}".`,
                    },
                    async () => {
                        await runWriteWithHostCoordination(filePath, () => bridge.call('writePowerQuery', {
                            path: filePath,
                            query: queryName,
                            formula,
                            ...(description !== undefined ? { description } : {}),
                            ...(groupId !== undefined ? { groupId } : {}),
                            ...(isPrivate !== undefined ? { isPrivate } : {}),
                        }));
                        return { result: true, summary: `Wrote Power Query "${queryName}" in "${filePath}".` };
                    },
                );
                pqFsProvider?.notifyQueryChanged(filePath, queryName);
                explorer.refreshPowerQueries(filePath);
                const storedFormula = formula.trim();
                if (wantsReview) {
                    await presentAgentModuleWrite(filePath, pqAgentReviewKey(queryName), {
                        before: beforeExisted ? beforeFormula : '',
                        beforeExisted,
                        after: storedFormula,
                    });
                }
                return textResult(`${summary}\nPower Query "${queryName}" written successfully. contentToken: ${moduleContentToken(storedFormula)}`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, queryName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.writeQueryInvocation', { queryName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.writeQueryTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.writeQueryMessage', { queryName, filePath }),
                        ),
                    },
                };
            },
        }),

        registerTool<RenameQueryInput>('xlide_renameQuery', {
            async invoke(options, _token) {
                const { filePath, queryName, newName, updateReferences } = options.input;
                await withWriteAudit(
                    {
                        command: 'xlide_renameQuery',
                        operation: 'renamePowerQuery',
                        projectPath: filePath,
                        moduleName: `${queryName} -> ${newName}`,
                        failedSummary: `Failed to rename Power Query "${queryName}".`,
                    },
                    async () => {
                        await runWriteWithHostCoordination(filePath, () => bridge.call('renamePowerQuery', {
                            path: filePath,
                            query: queryName,
                            newName,
                            updateReferences: updateReferences !== false,
                        }));
                        return { result: true, summary: `Renamed Power Query "${queryName}" to "${newName}".` };
                    },
                );
                pqFsProvider?.notifyQueryChanged(filePath, queryName);
                pqFsProvider?.notifyQueryChanged(filePath, newName);
                renamePendingAgentReview(filePath, pqAgentReviewKey(queryName), pqAgentReviewKey(newName));
                explorer.refresh();
                return textResult(`Renamed Power Query "${queryName}" to "${newName}" in "${filePath}".`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, queryName, newName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.renameQueryInvocation', { queryName, newName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.renameQueryTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.renameQueryMessage', { queryName, newName, filePath }),
                        ),
                    },
                };
            },
        }),

        registerTool<DeleteQueryInput>('xlide_deleteQuery', {
            async invoke(options, _token) {
                const { filePath, queryName } = options.input;
                await withWriteAudit(
                    {
                        command: 'xlide_deleteQuery',
                        operation: 'deletePowerQuery',
                        projectPath: filePath,
                        moduleName: queryName,
                        failedSummary: `Failed to delete Power Query "${queryName}".`,
                    },
                    async () => {
                        await runWriteWithHostCoordination(filePath, () => bridge.call('deletePowerQuery', {
                            path: filePath,
                            query: queryName,
                        }));
                        return { result: true, summary: `Deleted Power Query "${queryName}".` };
                    },
                );
                pqFsProvider?.notifyQueryChanged(filePath, queryName);
                discardPendingAgentReview(filePath, pqAgentReviewKey(queryName));
                explorer.refresh();
                return textResult(`Deleted Power Query "${queryName}" from "${filePath}".`);
            },
            async prepareInvocation(options, _token) {
                const { filePath, queryName } = options.input;
                return {
                    invocationMessage: uiT('ui.commands.agent.deleteQueryInvocation', { queryName }),
                    confirmationMessages: {
                        title: uiT('ui.commands.agent.deleteQueryTitle'),
                        message: new vscode.MarkdownString(
                            uiT('ui.commands.agent.deleteQueryMessage', { queryName, filePath }),
                        ),
                    },
                };
            },
        }),

        registerTool<PreviewQueryInput>('xlide_previewQuery', {
            prepareInvocation: (options) => confirmReadOutsideWorkspace(options.input.filePath),
            async invoke(options, _token) {
                const { filePath, queryName, maxRows, stepName, formula } = options.input;
                const evalFormula = typeof formula === 'string' && formula.trim().length > 0
                    ? formula
                    : (await bridge.call<PowerQueryDetail>('readPowerQuery', { path: filePath, query: queryName })).formula;
                const preview = await previewPowerQuery(filePath, queryName, evalFormula, {
                    maxRows: maxRows ?? 50,
                    ...(stepName ? { stepName } : {}),
                    useDraftFormula: typeof formula === 'string' && formula.trim().length > 0,
                    keepSessionWarm: false,
                });
                return textResult(JSON.stringify(preview, null, 2));
            },
        }),
    ];
}
