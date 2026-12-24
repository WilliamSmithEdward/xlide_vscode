import * as vscode from 'vscode';
import { ProjectEngine } from './projectEngine';
import { ProjectExplorer } from './projectExplorer';
import { XlideFileSystemProvider } from './xlideFileSystem';
import { VbaSymbolIndex } from './vbaSymbolIndex';
import {
    keepAgentChange,
    onDidChangePendingAgentReviews,
    openAgentReviewDiff,
    pendingAgentReviews,
    pqAgentReviewKey,
    registerAgentDiffProvider,
    revertAgentChange,
} from './xlideAgentDiff';
import type { ProjectModuleOperationDeps } from './projectModuleOperations';
import { registerXlideCommand } from './xlideCommandRegistration';
import { gitModuleCompareDeps, type GitModuleCompareDeps } from './gitModuleCompare';
import { registerAgentMcpProvider } from './agentMcpProvider';
import type { AgentMcpToolManifestEntry } from './agentMcpServer';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';
import {
    createAgentDiffDeps,
    createWriteModuleForAgent,
    findIgnoredToolPath,
    type AgentToolsContext,
} from './agentToolsShared';
import { registerReadAgentTools } from './agentToolsRead';
import { registerWriteAgentTools } from './agentToolsWrite';
import { registerPowerQueryAgentTools } from './agentToolsPowerQuery';

export function registerAgentTools(
    context: vscode.ExtensionContext,
    bridge: ProjectEngine,
    explorer: ProjectExplorer,
    fsProvider: XlideFileSystemProvider,
    vbaIndex: VbaSymbolIndex,
    gitDeps: GitModuleCompareDeps = gitModuleCompareDeps(bridge),
    log?: (line: string) => void,
    pqFsProvider?: { notifyQueryChanged(projectPath: string, queryName: string): void },
): vscode.Disposable[] {
    const registeredTools = new Map<string, vscode.LanguageModelTool<Record<string, unknown>>>();
    const registerTool = <T>(
        name: string,
        tool: vscode.LanguageModelTool<T>,
    ): vscode.Disposable => {
        const guarded: vscode.LanguageModelTool<T> = {
            ...tool,
            async invoke(options, token) {
                const input = (options?.input ?? {}) as Record<string, unknown>;
                const blocked = await findIgnoredToolPath(input);
                if (blocked !== undefined) {
                    throw new Error(`Refused: "${blocked}" is ignored by .xlideignore.`);
                }
                return tool.invoke(options, token);
            },
        };
        registeredTools.set(name, guarded as unknown as vscode.LanguageModelTool<Record<string, unknown>>);
        return vscode.lm.registerTool(name, guarded);
    };

    const ops: ProjectModuleOperationDeps = { bridge, explorer, fsProvider, vbaIndex };
    const agentDiffDeps = createAgentDiffDeps(bridge, explorer, ops, pqFsProvider);
    const writeModuleForAgent = createWriteModuleForAgent(ops, agentDiffDeps);
    const toolCtx: AgentToolsContext = {
        bridge,
        explorer,
        ops,
        agentDiffDeps,
        gitDeps,
        pqFsProvider,
        registerTool,
        writeModuleForAgent,
    };

    const disposables: vscode.Disposable[] = [
        registerAgentDiffProvider(),
        // The tree marks follow pending reviews: redraw the module that gained
        // or lost one, and the folders it sits under.
        onDidChangePendingAgentReviews((change) => {
            explorer.refreshAgentReviewMarks(change.filePath, change.moduleName);
        }),
        registerXlideCommand('xlide.reviewAgentChange', async (node?: { filePath?: string; moduleName?: string; pqQueryName?: string }) => {
            const targetKey = node?.moduleName ?? (node?.pqQueryName ? pqAgentReviewKey(node.pqQueryName) : undefined);
            if (!node?.filePath || !targetKey) {
                return;
            }
            await openAgentReviewDiff(node.filePath, targetKey);
        }),
        registerXlideCommand('xlide.keepAgentChange', (node?: { filePath?: string; moduleName?: string; pqQueryName?: string }) => {
            const targetKey = node?.moduleName ?? (node?.pqQueryName ? pqAgentReviewKey(node.pqQueryName) : undefined);
            if (!node?.filePath || !targetKey) {
                return;
            }
            keepAgentChange(node.filePath, targetKey);
        }),
        registerXlideCommand('xlide.revertAgentChange', async (node?: { filePath?: string; moduleName?: string; pqQueryName?: string }) => {
            const targetKey = node?.moduleName ?? (node?.pqQueryName ? pqAgentReviewKey(node.pqQueryName) : undefined);
            if (!node?.filePath || !targetKey) {
                return;
            }
            await revertAgentChange(agentDiffDeps, node.filePath, targetKey);
        }),
        // The buttons above the tree (issue #94): every pending review at
        // once. Revert asks first, since it writes every module back.
        registerXlideCommand('xlide.keepAllAgentChanges', () => {
            for (const { filePath, moduleName } of pendingAgentReviews()) {
                keepAgentChange(filePath, moduleName);
            }
        }),
        registerXlideCommand('xlide.revertAllAgentChanges', async () => {
            const pending = pendingAgentReviews();
            if (pending.length === 0) {
                return;
            }
            const revertAllBtn = uiT('ui.commands.agent.revertAllButton');
            const choice = await vscode.window.showWarningMessage(
                pending.length === 1
                    ? uiT('ui.commands.agent.revertAllTitleOne')
                    : uiT('ui.commands.agent.revertAllTitleMany', { count: pending.length }),
                {
                    modal: true,
                    detail: uiT('ui.commands.agent.revertAllDetail'),
                },
                revertAllBtn,
            );
            if (choice !== revertAllBtn) {
                return;
            }
            for (const { filePath, moduleName } of pending) {
                await revertAgentChange(agentDiffDeps, filePath, moduleName);
            }
        }),
        ...registerReadAgentTools(toolCtx),
        ...registerWriteAgentTools(toolCtx),
        ...registerPowerQueryAgentTools(toolCtx),
    ];

    const pkg = context?.extension?.packageJSON as {
        version?: unknown;
        contributes?: { languageModelTools?: AgentMcpToolManifestEntry[] };
    } | undefined;
    const manifestTools = Array.isArray(pkg?.contributes?.languageModelTools)
        ? pkg.contributes.languageModelTools
        : [];
    const version = typeof pkg?.version === 'string' ? pkg.version : '0.0.0';
    disposables.push(registerAgentMcpProvider({
        tools: registeredTools,
        manifestTools,
        version,
        log,
    }));
    return disposables;
}
