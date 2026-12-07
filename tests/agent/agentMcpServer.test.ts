import { readFileSync } from 'fs';
import * as http from 'http';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

interface RegisteredMcpProvider {
    provideMcpServerDefinitions(token?: unknown): Promise<unknown[]> | unknown[];
    resolveMcpServerDefinition?(server: unknown, token?: unknown): Promise<unknown> | unknown;
}

class FakeMcpHttpServerDefinition {
    constructor(
        public readonly label: string,
        public readonly uri: { toString(): string },
        public readonly headers?: Record<string, string>,
        public readonly version?: string,
    ) {}
}

const mockState = vi.hoisted(() => ({
    providers: new Map<string, RegisteredMcpProvider>(),
    showWarningMessage: undefined as unknown as ReturnType<typeof vi.fn>,
    registerMcpServerDefinitionProvider: undefined as unknown as ReturnType<typeof vi.fn>,
    enableMcpApi: true,
}));

vi.mock('vscode', async () => {
    const base = await (await import('../helpers/vscodeMock')).vscodeMock();
    mockState.showWarningMessage = vi.fn(async (): Promise<unknown> => undefined);
    mockState.registerMcpServerDefinitionProvider = vi.fn((id: string, provider: RegisteredMcpProvider) => {
        mockState.providers.set(id, provider);
        return new (base.Disposable as new (fn?: () => void) => { dispose(): void })(() => {
            mockState.providers.delete(id);
        });
    });
    return {
        ...base,
        get McpHttpServerDefinition() {
            return mockState.enableMcpApi ? FakeMcpHttpServerDefinition : undefined;
        },
        window: {
            ...(base.window as Record<string, unknown>),
            showWarningMessage: mockState.showWarningMessage,
        },
        lm: {
            ...(base.lm as Record<string, unknown>),
            get registerMcpServerDefinitionProvider() {
                return mockState.enableMcpApi ? mockState.registerMcpServerDefinitionProvider : undefined;
            },
        },
    };
});

import * as vscode from 'vscode';
import {
    AgentMcpServer,
    buildAgentMcpToolAnnotations,
    MCP_ENDPOINT_PATH,
    READ_ONLY_AGENT_TOOLS,
    type AgentMcpToolManifestEntry,
} from '../../src/agentMcpServer';
import {
    registerAgentMcpProvider,
    XLIDE_MCP_PROVIDER_ID,
    XLIDE_MCP_SERVER_LABEL,
} from '../../src/agentMcpProvider';

interface HttpReply {
    status: number;
    headers: http.IncomingHttpHeaders;
    body: string;
}

function sendHttp(
    port: number,
    options: {
        method?: string;
        path?: string;
        headers?: Record<string, string>;
        body?: string;
    },
): Promise<HttpReply> {
    return new Promise((resolve, reject) => {
        const req = http.request({
            host: '127.0.0.1',
            port,
            method: options.method ?? 'POST',
            path: options.path ?? MCP_ENDPOINT_PATH,
            headers: options.headers,
        }, (res) => {
            const chunks: Buffer[] = [];
            res.on('data', (chunk: Buffer | string) => {
                chunks.push(typeof chunk === 'string' ? Buffer.from(chunk, 'utf8') : chunk);
            });
            res.on('end', () => {
                resolve({
                    status: res.statusCode ?? 0,
                    headers: res.headers,
                    body: Buffer.concat(chunks).toString('utf8'),
                });
            });
        });
        req.on('error', reject);
        if (options.body !== undefined) {
            req.write(options.body);
        }
        req.end();
    });
}

describe('AgentMcpServer', () => {
    let server: AgentMcpServer | undefined;

    afterEach(() => {
        server?.dispose();
        server = undefined;
    });

    it('handles Streamable HTTP initialize, tools/list, tools/call, ping, and session teardown', async () => {
        const invokeSpy = vi.fn(async (args: Record<string, unknown>) => ({
            text: `read:${String(args.moduleName)}`,
        }));
        server = await AgentMcpServer.start({
            version: '11.2.10',
            tools: [
                {
                    name: 'xlide_readModule',
                    description: 'Read VBA module source',
                    inputSchema: {
                        type: 'object',
                        properties: { moduleName: { type: 'string' } },
                        required: ['moduleName'],
                    },
                    annotations: buildAgentMcpToolAnnotations('xlide_readModule', 'Read VBA Module'),
                    invoke: invokeSpy,
                },
            ],
        });

        const authHeaders = {
            Authorization: `Bearer ${server.token}`,
            'Content-Type': 'application/json',
        };

        // Initialize negotiates protocol version and issues an Mcp-Session-Id.
        const initRes = await sendHttp(server.port, {
            headers: authHeaders,
            body: JSON.stringify({
                jsonrpc: '2.0',
                id: 1,
                method: 'initialize',
                params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'test', version: '1.0' } },
            }),
        });
        expect(initRes.status).toBe(200);
        const sessionId = initRes.headers['mcp-session-id'];
        expect(typeof sessionId).toBe('string');
        expect(JSON.parse(initRes.body)).toEqual({
            jsonrpc: '2.0',
            id: 1,
            result: {
                protocolVersion: '2025-06-18',
                capabilities: { tools: { listChanged: false } },
                serverInfo: { name: 'xlide', version: '11.2.10' },
            },
        });

        // Notifications return 202 Accepted with no body.
        const notifRes = await sendHttp(server.port, {
            headers: { ...authHeaders, 'Mcp-Session-Id': String(sessionId) },
            body: JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }),
        });
        expect(notifRes.status).toBe(202);
        expect(notifRes.body).toBe('');

        // Ping works.
        const pingRes = await sendHttp(server.port, {
            headers: { ...authHeaders, 'Mcp-Session-Id': String(sessionId) },
            body: JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'ping' }),
        });
        expect(pingRes.status).toBe(200);
        expect(JSON.parse(pingRes.body)).toEqual({ jsonrpc: '2.0', id: 2, result: {} });

        // tools/list returns schemas and annotations.
        const listRes = await sendHttp(server.port, {
            headers: { ...authHeaders, 'Mcp-Session-Id': String(sessionId) },
            body: JSON.stringify({ jsonrpc: '2.0', id: 3, method: 'tools/list' }),
        });
        expect(listRes.status).toBe(200);
        const listBody = JSON.parse(listRes.body);
        expect(listBody.result.tools).toEqual([
            {
                name: 'xlide_readModule',
                description: 'Read VBA module source',
                inputSchema: {
                    type: 'object',
                    properties: { moduleName: { type: 'string' } },
                    required: ['moduleName'],
                },
                annotations: {
                    title: 'Read VBA Module',
                    readOnlyHint: true,
                    destructiveHint: false,
                    idempotentHint: true,
                    openWorldHint: false,
                },
            },
        ]);

        // tools/call invokes the handler and returns MCP text content.
        const callRes = await sendHttp(server.port, {
            headers: { ...authHeaders, 'Mcp-Session-Id': String(sessionId) },
            body: JSON.stringify({
                jsonrpc: '2.0',
                id: 4,
                method: 'tools/call',
                params: { name: 'xlide_readModule', arguments: { moduleName: 'Module1' } },
            }),
        });
        expect(callRes.status).toBe(200);
        expect(invokeSpy).toHaveBeenCalledWith({ moduleName: 'Module1' }, expect.any(AbortSignal));
        expect(JSON.parse(callRes.body)).toEqual({
            jsonrpc: '2.0',
            id: 4,
            result: {
                content: [{ type: 'text', text: 'read:Module1' }],
            },
        });

        // GET returns 405 Method Not Allowed (no idle SSE push stream).
        const getRes = await sendHttp(server.port, {
            method: 'GET',
            headers: { Authorization: `Bearer ${server.token}` },
        });
        expect(getRes.status).toBe(405);

        // DELETE tears down the session; subsequent calls with that session ID get 404.
        const delRes = await sendHttp(server.port, {
            method: 'DELETE',
            headers: { Authorization: `Bearer ${server.token}`, 'Mcp-Session-Id': String(sessionId) },
        });
        expect(delRes.status).toBe(204);

        const afterDelRes = await sendHttp(server.port, {
            headers: { ...authHeaders, 'Mcp-Session-Id': String(sessionId) },
            body: JSON.stringify({ jsonrpc: '2.0', id: 5, method: 'ping' }),
        });
        expect(afterDelRes.status).toBe(404);
    });

    it('rejects unauthenticated, DNS-rebound, unknown-path, and malformed requests', async () => {
        server = await AgentMcpServer.start({
            version: '11.2.10',
            tools: [
                {
                    name: 'xlide_failTool',
                    description: 'Always fails',
                    inputSchema: { type: 'object', properties: {} },
                    annotations: buildAgentMcpToolAnnotations('xlide_failTool'),
                    invoke: async () => {
                        throw new Error('boom');
                    },
                },
            ],
        });

        const noAuth = await sendHttp(server.port, {
            body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'ping' }),
        });
        expect(noAuth.status).toBe(401);

        const badAuth = await sendHttp(server.port, {
            headers: { Authorization: 'Bearer wrong-token' },
            body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'ping' }),
        });
        expect(badAuth.status).toBe(401);

        const badHost = await sendHttp(server.port, {
            headers: {
                Host: 'evil.example.com',
                Authorization: `Bearer ${server.token}`,
            },
            body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'ping' }),
        });
        expect(badHost.status).toBe(403);

        const wrongPath = await sendHttp(server.port, {
            path: '/other',
            headers: { Authorization: `Bearer ${server.token}` },
            body: '{}',
        });
        expect(wrongPath.status).toBe(404);

        const badJson = await sendHttp(server.port, {
            headers: { Authorization: `Bearer ${server.token}` },
            body: '{not-json',
        });
        expect(badJson.status).toBe(400);

        const unknownTool = await sendHttp(server.port, {
            headers: { Authorization: `Bearer ${server.token}` },
            body: JSON.stringify({
                jsonrpc: '2.0',
                id: 2,
                method: 'tools/call',
                params: { name: 'xlide_nope', arguments: {} },
            }),
        });
        expect(unknownTool.status).toBe(200);
        expect(JSON.parse(unknownTool.body).error.code).toBe(-32602);

        // Tool exceptions become MCP tool errors (isError: true) so the LLM can recover.
        const failedTool = await sendHttp(server.port, {
            headers: { Authorization: `Bearer ${server.token}` },
            body: JSON.stringify({
                jsonrpc: '2.0',
                id: 3,
                method: 'tools/call',
                params: { name: 'xlide_failTool', arguments: {} },
            }),
        });
        expect(failedTool.status).toBe(200);
        expect(JSON.parse(failedTool.body)).toEqual({
            jsonrpc: '2.0',
            id: 3,
            result: {
                content: [{ type: 'text', text: 'boom' }],
                isError: true,
            },
        });
    });
});

describe('registerAgentMcpProvider', () => {
    const workspace = vscode.workspace as { workspaceFolders?: unknown };
    let disposable: vscode.Disposable | undefined;

    beforeEach(() => {
        mockState.enableMcpApi = true;
        mockState.providers.clear();
        mockState.showWarningMessage.mockReset();
        mockState.registerMcpServerDefinitionProvider.mockClear();
        workspace.workspaceFolders = [{ uri: { fsPath: 'c:\\work', path: '/c:/work' } }];
    });

    afterEach(() => {
        disposable?.dispose();
        disposable = undefined;
        workspace.workspaceFolders = undefined;
    });

    it('degrades to a no-op when VS Code lacks the MCP provider API', () => {
        mockState.enableMcpApi = false;
        disposable = registerAgentMcpProvider({
            tools: new Map(),
            manifestTools: [],
            version: '11.2.10',
        });
        expect(mockState.providers.size).toBe(0);
    });

    it('registers the provider, serves tools lazily over loopback HTTP, and guards reads outside the workspace', async () => {
        const readInvoke = vi.fn(async (options: { input: Record<string, unknown> }) => (
            new vscode.LanguageModelToolResult([
                new vscode.LanguageModelTextPart(`source:${String(options.input.filePath)}`),
            ])
        ));
        const tools = new Map<string, vscode.LanguageModelTool<Record<string, unknown>>>([
            ['xlide_readModule', { invoke: readInvoke }],
        ]);
        const manifestTools: AgentMcpToolManifestEntry[] = [
            {
                name: 'xlide_readModule',
                displayName: 'Read VBA Module',
                modelDescription: 'Reads a VBA module',
                inputSchema: {
                    type: 'object',
                    properties: { filePath: { type: 'string' } },
                    required: ['filePath'],
                },
            },
        ];

        disposable = registerAgentMcpProvider({
            tools,
            manifestTools,
            version: '11.2.10',
        });

        const provider = mockState.providers.get(XLIDE_MCP_PROVIDER_ID);
        expect(provider).toBeDefined();

        const defs1 = await provider!.provideMcpServerDefinitions();
        const defs2 = await provider!.provideMcpServerDefinitions();
        expect(defs1).toHaveLength(1);
        const def = defs1[0] as FakeMcpHttpServerDefinition;
        const def2 = defs2[0] as FakeMcpHttpServerDefinition;
        expect(def.label).toBe(XLIDE_MCP_SERVER_LABEL);
        expect(def.version).toBe('11.2.10');
        // Calling provideMcpServerDefinitions again reuses the same server.
        expect(def2.uri.toString()).toBe(def.uri.toString());

        const url = new URL(def.uri.toString());
        const port = Number(url.port);
        const auth = def.headers?.Authorization ?? '';
        expect(auth.startsWith('Bearer ')).toBe(true);

        // In-workspace read succeeds without showing a warning dialog.
        const inWsRes = await sendHttp(port, {
            headers: { Authorization: auth, 'Content-Type': 'application/json' },
            body: JSON.stringify({
                jsonrpc: '2.0',
                id: 1,
                method: 'tools/call',
                params: { name: 'xlide_readModule', arguments: { filePath: 'C:\\work\\Book.xlsm' } },
            }),
        });
        expect(inWsRes.status).toBe(200);
        expect(mockState.showWarningMessage).not.toHaveBeenCalled();
        expect(JSON.parse(inWsRes.body)).toEqual({
            jsonrpc: '2.0',
            id: 1,
            result: { content: [{ type: 'text', text: 'source:C:\\work\\Book.xlsm' }] },
        });

        // Outside-workspace read prompts and returns isError when declined.
        mockState.showWarningMessage.mockResolvedValueOnce(undefined);
        const deniedRes = await sendHttp(port, {
            headers: { Authorization: auth, 'Content-Type': 'application/json' },
            body: JSON.stringify({
                jsonrpc: '2.0',
                id: 2,
                method: 'tools/call',
                params: { name: 'xlide_readModule', arguments: { filePath: 'C:\\other\\Secret.xlsm' } },
            }),
        });
        expect(mockState.showWarningMessage).toHaveBeenCalledTimes(1);
        expect(JSON.parse(deniedRes.body).result.isError).toBe(true);
        expect(readInvoke).toHaveBeenCalledTimes(1);

        // Outside-workspace read proceeds when user clicks Allow.
        mockState.showWarningMessage.mockResolvedValueOnce('Allow');
        const allowedRes = await sendHttp(port, {
            headers: { Authorization: auth, 'Content-Type': 'application/json' },
            body: JSON.stringify({
                jsonrpc: '2.0',
                id: 3,
                method: 'tools/call',
                params: { name: 'xlide_readModule', arguments: { filePath: 'C:\\other\\Secret.xlsm' } },
            }),
        });
        expect(JSON.parse(allowedRes.body)).toEqual({
            jsonrpc: '2.0',
            id: 3,
            result: { content: [{ type: 'text', text: 'source:C:\\other\\Secret.xlsm' }] },
        });
        expect(readInvoke).toHaveBeenCalledTimes(2);
    });
});

describe('MCP tool annotation coverage', () => {
    it('classifies every tool declared in package.json accurately', () => {
        const manifest = JSON.parse(readFileSync('package.json', 'utf8')) as {
            contributes: { languageModelTools: Array<{ name: string; displayName?: string }> };
        };
        const declared = new Set(manifest.contributes.languageModelTools.map((t) => t.name));

        // Every tool listed as read-only must actually exist in package.json.
        for (const name of READ_ONLY_AGENT_TOOLS) {
            expect(declared.has(name), name).toBe(true);
        }

        // Write tools are never marked readOnlyHint: true.
        for (const writeTool of [
            'xlide_writeModule',
            'xlide_editModule',
            'xlide_renameModule',
            'xlide_deleteModule',
            'xlide_createProject',
            'xlide_writeCells',
            'xlide_editShape',
            'xlide_addReference',
            'xlide_removeReference',
            'xlide_runVbaTests',
            'xlide_exportModules',
            'xlide_importModules',
            'xlide_configureExportMode',
        ]) {
            expect(declared.has(writeTool), writeTool).toBe(true);
            const ann = buildAgentMcpToolAnnotations(writeTool);
            expect(ann.readOnlyHint, writeTool).toBe(false);
        }
    });
});
