// Registers XLIDE's bundled agent tools as a VS Code MCP server definition
// provider so agents running through the Copilot SDK / Agent Host (outside
// the extension host) can invoke them without external installs.
//
// `vscode.lm.registerMcpServerDefinitionProvider` and
// `vscode.McpHttpServerDefinition` landed in VS Code 1.101.0; XLIDE targets
// ^1.95.0, so this module feature-detects them at runtime and becomes a
// no-op on older VS Code versions where `languageModelTools` suffices.

import * as vscode from 'vscode';
import {
    AgentMcpServer,
    buildAgentMcpToolAnnotations,
    extractToolResultText,
    READ_ONLY_AGENT_TOOLS,
    type AgentMcpToolDefinition,
    type AgentMcpToolManifestEntry,
} from './agentMcpServer';
import { isInWorkspaceFolder } from './util/workspaceUris';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';

export const XLIDE_MCP_PROVIDER_ID = 'xlide.agentTools';
export const XLIDE_MCP_SERVER_LABEL = 'XLIDE VBA Tools';

/**
 * Sentinel invocation token passed when tools run through the bundled MCP
 * server so write tools open Keep / Revert review diffs just like direct
 * `languageModelTools` chat invocations.
 */
const MCP_TOOL_INVOCATION_TOKEN = {} as vscode.ChatParticipantToolToken;

interface McpHttpServerDefinitionCtor {
    new (
        label: string,
        uri: vscode.Uri,
        headers?: Record<string, string>,
        version?: string,
    ): unknown;
}

interface McpServerDefinitionProviderLike {
    onDidChangeMcpServerDefinitions?: vscode.Event<void>;
    provideMcpServerDefinitions(token: vscode.CancellationToken): Promise<unknown[]> | unknown[];
    resolveMcpServerDefinition?(server: unknown, token: vscode.CancellationToken): Promise<unknown> | unknown;
}

interface VscodeMcpRuntime {
    McpHttpServerDefinition?: McpHttpServerDefinitionCtor;
    lm?: {
        registerMcpServerDefinitionProvider?: (
            id: string,
            provider: McpServerDefinitionProviderLike,
        ) => vscode.Disposable;
    };
}

export interface AgentMcpProviderOptions {
    tools: ReadonlyMap<string, vscode.LanguageModelTool<Record<string, unknown>>>;
    manifestTools: readonly AgentMcpToolManifestEntry[];
    version: string;
    log?: (line: string) => void;
}

function cancellationTokenFromAbortSignal(signal: AbortSignal): {
    token: vscode.CancellationToken;
    dispose(): void;
} {
    const source = new vscode.CancellationTokenSource();
    if (signal.aborted) {
        source.cancel();
    }
    const onAbort = () => source.cancel();
    signal.addEventListener('abort', onAbort, { once: true });
    return {
        token: source.token,
        dispose: () => {
            signal.removeEventListener('abort', onAbort);
            source.dispose();
        },
    };
}

/**
 * Even if the user has auto-approved read-only MCP tools, reading a file
 * outside the workspace must still ask explicitly, matching the security
 * boundary enforced by `confirmReadOutsideWorkspace` on languageModelTools.
 */
async function confirmOutsideWorkspaceReadIfNeeded(
    toolName: string,
    args: Record<string, unknown>,
): Promise<boolean> {
    if (!READ_ONLY_AGENT_TOOLS.has(toolName) || toolName === 'xlide_listProjects') {
        return true;
    }
    const filePath = args.filePath;
    if (typeof filePath === 'string' && isInWorkspaceFolder(filePath)) {
        return true;
    }
    const shown = typeof filePath === 'string' ? filePath : uiT('ui.commands.agent.aFile');
    const allowBtn = uiT('ui.commands.mcp.allowButton');
    const choice = await vscode.window.showWarningMessage(
        uiT('ui.commands.mcp.readOutsideWorkspacePrompt', { shown }),
        { modal: true },
        allowBtn,
    );
    return choice === allowBtn;
}

export function buildMcpToolDefinitions(
    tools: ReadonlyMap<string, vscode.LanguageModelTool<Record<string, unknown>>>,
    manifestTools: readonly AgentMcpToolManifestEntry[],
): AgentMcpToolDefinition[] {
    const manifestByName = new Map(manifestTools.map((entry) => [entry.name, entry]));
    const definitions: AgentMcpToolDefinition[] = [];
    for (const [name, handler] of tools) {
        const meta = manifestByName.get(name);
        definitions.push({
            name,
            description: meta?.modelDescription ?? meta?.displayName ?? name,
            inputSchema: meta?.inputSchema ?? { type: 'object', properties: {} },
            annotations: buildAgentMcpToolAnnotations(name, meta?.displayName),
            async invoke(args, signal) {
                const allowed = await confirmOutsideWorkspaceReadIfNeeded(name, args);
                if (!allowed) {
                    return {
                        text: 'User declined reading a file outside the workspace.',
                        isError: true,
                    };
                }
                const { token, dispose } = cancellationTokenFromAbortSignal(signal);
                try {
                    const result = await handler.invoke(
                        { input: args, toolInvocationToken: MCP_TOOL_INVOCATION_TOKEN },
                        token,
                    );
                    return { text: extractToolResultText(result) };
                } finally {
                    dispose();
                }
            },
        });
    }
    return definitions;
}

/**
 * Registers the `xlide.agentTools` MCP server definition provider when the
 * host VS Code version supports it. The loopback HTTP server starts lazily on
 * first discovery and shuts down when the returned disposable is disposed.
 */
export function registerAgentMcpProvider(options: AgentMcpProviderOptions): vscode.Disposable {
    const runtime = vscode as unknown as VscodeMcpRuntime;
    const register = runtime.lm?.registerMcpServerDefinitionProvider;
    let McpHttpServerDefinition: McpHttpServerDefinitionCtor | undefined;
    try {
        McpHttpServerDefinition = runtime.McpHttpServerDefinition;
    } catch {
        // Strict module-namespace mocks throw when reading an absent export.
        McpHttpServerDefinition = undefined;
    }
    if (typeof register !== 'function' || typeof McpHttpServerDefinition !== 'function') {
        return new vscode.Disposable(() => undefined);
    }

    const toolDefs = buildMcpToolDefinitions(options.tools, options.manifestTools);
    let serverPromise: Promise<AgentMcpServer> | undefined;
    let liveServer: AgentMcpServer | undefined;
    let disposed = false;

    const ensureServer = async (): Promise<AgentMcpServer> => {
        if (liveServer) {
            return liveServer;
        }
        if (!serverPromise) {
            serverPromise = AgentMcpServer.start({
                tools: toolDefs,
                version: options.version,
                log: options.log,
            }).then((started) => {
                if (disposed) {
                    started.dispose();
                    throw new Error('XLIDE MCP server disposed during startup');
                }
                liveServer = started;
                options.log?.(`XLIDE bundled MCP server listening on 127.0.0.1:${started.port}.`);
                return started;
            }).catch((err) => {
                serverPromise = undefined;
                throw err;
            });
        }
        return serverPromise;
    };

    const providerDisposable = register.call(runtime.lm, XLIDE_MCP_PROVIDER_ID, {
        async provideMcpServerDefinitions(): Promise<unknown[]> {
            if (disposed) {
                return [];
            }
            const server = await ensureServer();
            return [
                new McpHttpServerDefinition(
                    uiT('ui.commands.mcp.serverLabel'),
                    vscode.Uri.parse(server.url),
                    { Authorization: `Bearer ${server.token}` },
                    options.version,
                ),
            ];
        },
        resolveMcpServerDefinition(server: unknown): unknown {
            return server;
        },
    });

    return new vscode.Disposable(() => {
        disposed = true;
        providerDisposable.dispose();
        liveServer?.dispose();
        liveServer = undefined;
    });
}
