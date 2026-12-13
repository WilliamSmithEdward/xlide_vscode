// Loopback Streamable HTTP MCP server exposing XLIDE's bundled agent tools.
//
// VS Code's Copilot SDK / Agent Host runs outside the extension host and
// cannot call extension-contributed `languageModelTools` directly; it
// consumes MCP servers instead. Serving XLIDE's existing tool handlers over
// a loopback Streamable HTTP endpoint registered through
// `vscode.lm.registerMcpServerDefinitionProvider` lets the Copilot SDK host
// (and any other MCP-capable VS Code agent host) invoke the exact same
// in-window tools — with write diffs, Keep / Revert, Office host
// coordination and zero external dependencies.
//
// Node only: the web build never imports this (see platformFeaturesNode.ts).

import { randomBytes, timingSafeEqual } from 'crypto';
import * as http from 'http';
import type { AddressInfo } from 'net';
import { errorMessage } from './util/errors';

export const MCP_ENDPOINT_PATH = '/mcp';

const SUPPORTED_PROTOCOL_VERSIONS = ['2025-06-18', '2025-03-26', '2024-11-05'] as const;
const DEFAULT_PROTOCOL_VERSION = '2025-03-26';

/** Bound request payloads so a runaway caller cannot exhaust extension memory. */
const MAX_BODY_BYTES = 32 * 1024 * 1024;
const HEADERS_TIMEOUT_MS = 10_000;

export interface AgentMcpToolAnnotations {
    title?: string;
    readOnlyHint: boolean;
    destructiveHint: boolean;
    idempotentHint: boolean;
    openWorldHint: boolean;
}

export interface AgentMcpToolManifestEntry {
    name: string;
    displayName?: string;
    modelDescription?: string;
    inputSchema?: Record<string, unknown>;
}

export interface AgentMcpToolCallResult {
    text: string;
    isError?: boolean;
}

export interface AgentMcpToolDefinition {
    name: string;
    description: string;
    inputSchema: Record<string, unknown>;
    annotations: AgentMcpToolAnnotations;
    invoke(args: Record<string, unknown>, signal: AbortSignal): Promise<AgentMcpToolCallResult>;
}

export interface AgentMcpServerOptions {
    tools: readonly AgentMcpToolDefinition[];
    version: string;
    log?: (line: string) => void;
}

/**
 * Tools that only read workspace/file state. Everything not in this set is
 * treated as mutating (and annotated `readOnlyHint: false`).
 */
export const READ_ONLY_AGENT_TOOLS: ReadonlySet<string> = new Set([
    'xlide_listProjects',
    'xlide_listModules',
    'xlide_listSubs',
    'xlide_searchModules',
    'xlide_readModule',
    'xlide_listSheets',
    'xlide_getProjectInfo',
    'xlide_validateProject',
    'xlide_analyzeProject',
    'xlide_readCells',
    'xlide_readFormulas',
    'xlide_listReferences',
    'xlide_listShapes',
    'xlide_gitChanges',
    'xlide_listQueries',
    'xlide_readQuery',
    'xlide_previewQuery',
]);

/**
 * Mutating tools that do not overwrite or delete existing user code/data.
 */
const NON_DESTRUCTIVE_MUTATING_TOOLS: ReadonlySet<string> = new Set([
    'xlide_createProject',
    'xlide_addReference',
]);

export function buildAgentMcpToolAnnotations(
    name: string,
    displayName?: string,
): AgentMcpToolAnnotations {
    const readOnly = READ_ONLY_AGENT_TOOLS.has(name);
    return {
        ...(displayName ? { title: displayName } : {}),
        readOnlyHint: readOnly,
        destructiveHint: !readOnly && !NON_DESTRUCTIVE_MUTATING_TOOLS.has(name),
        idempotentHint: readOnly,
        openWorldHint: name === 'xlide_runVbaTests',
    };
}

/**
 * Extracts plain text from a `vscode.LanguageModelToolResult` (both real VS
 * Code's `.content` and the vitest mock's `.parts`).
 */
export function extractToolResultText(result: unknown): string {
    if (typeof result === 'string') {
        return result;
    }
    if (!result || typeof result !== 'object') {
        return '';
    }
    const obj = result as { content?: unknown; parts?: unknown };
    const items = Array.isArray(obj.content)
        ? obj.content
        : Array.isArray(obj.parts)
            ? obj.parts
            : [];
    const chunks: string[] = [];
    for (const part of items) {
        if (typeof part === 'string') {
            chunks.push(part);
        } else if (part && typeof part === 'object' && 'value' in part && typeof (part as { value: unknown }).value === 'string') {
            chunks.push((part as { value: string }).value);
        } else if (part && typeof part === 'object' && 'text' in part && typeof (part as { text: unknown }).text === 'string') {
            chunks.push((part as { text: string }).text);
        }
    }
    return chunks.join('');
}

interface JsonRpcRequest {
    jsonrpc?: unknown;
    id?: string | number | null;
    method?: unknown;
    params?: unknown;
}

interface JsonRpcResponse {
    jsonrpc: '2.0';
    id: string | number | null;
    result?: unknown;
    error?: { code: number; message: string };
}

function rpcError(id: string | number | null, code: number, message: string): JsonRpcResponse {
    return { jsonrpc: '2.0', id, error: { code, message } };
}

function tokensMatch(expected: string, actual: string): boolean {
    const a = Buffer.from(expected, 'utf8');
    const b = Buffer.from(actual, 'utf8');
    if (a.length !== b.length) {
        return false;
    }
    return timingSafeEqual(a, b);
}

function readJsonBody(req: http.IncomingMessage): Promise<string> {
    return new Promise((resolve, reject) => {
        const chunks: Buffer[] = [];
        let total = 0;
        let settled = false;
        const fail = (err: Error) => {
            if (settled) {
                return;
            }
            settled = true;
            chunks.length = 0;
            reject(err);
        };
        req.on('data', (chunk: Buffer | string) => {
            if (settled) {
                return;
            }
            const buf = typeof chunk === 'string' ? Buffer.from(chunk, 'utf8') : chunk;
            total += buf.length;
            if (total > MAX_BODY_BYTES) {
                const err = new Error('Request body too large') as Error & { statusCode?: number };
                err.statusCode = 413;
                fail(err);
                req.destroy();
                return;
            }
            chunks.push(buf);
        });
        req.on('end', () => {
            if (settled) {
                return;
            }
            settled = true;
            const body = Buffer.concat(chunks).toString('utf8');
            chunks.length = 0;
            resolve(body);
        });
        req.on('close', () => {
            if (!settled && !req.complete) {
                const err = new Error('Request body closed before completion') as Error & { statusCode?: number };
                err.statusCode = 400;
                fail(err);
            }
        });
        req.on('error', fail);
    });
}

export class AgentMcpServer {
    readonly port: number;
    readonly token: string;
    readonly url: string;
    private readonly server: http.Server;
    private readonly toolsByName: Map<string, AgentMcpToolDefinition>;
    private readonly toolListPayload: Array<{
        name: string;
        description: string;
        inputSchema: Record<string, unknown>;
        annotations: AgentMcpToolAnnotations;
    }>;
    private readonly version: string;
    private readonly log?: (line: string) => void;
    private readonly sessions = new Set<string>();
    private disposed = false;

    private constructor(
        server: http.Server,
        port: number,
        token: string,
        options: AgentMcpServerOptions,
    ) {
        this.server = server;
        this.port = port;
        this.token = token;
        this.url = `http://127.0.0.1:${port}${MCP_ENDPOINT_PATH}`;
        this.version = options.version;
        this.log = options.log;
        this.toolsByName = new Map(options.tools.map((t) => [t.name, t]));
        this.toolListPayload = options.tools.map((t) => ({
            name: t.name,
            description: t.description,
            inputSchema: t.inputSchema,
            annotations: t.annotations,
        }));
    }

    static async start(options: AgentMcpServerOptions): Promise<AgentMcpServer> {
        const token = randomBytes(32).toString('hex');
        let instance: AgentMcpServer | undefined;
        const server = http.createServer((req, res) => {
            if (!instance) {
                res.statusCode = 503;
                res.end();
                return;
            }
            void instance.handleHttp(req, res).catch((err) => {
                options.log?.(`[mcp] Unhandled HTTP error: ${errorMessage(err)}`);
                if (!res.writableEnded) {
                    res.statusCode = 500;
                    res.setHeader('Content-Type', 'application/json');
                    res.end(JSON.stringify(rpcError(null, -32603, 'Internal error')));
                }
            });
        });
        server.headersTimeout = HEADERS_TIMEOUT_MS;
        await new Promise<void>((resolve, reject) => {
            server.once('error', reject);
            server.listen(0, '127.0.0.1', () => {
                server.removeListener('error', reject);
                resolve();
            });
        });
        server.on('error', (err) => {
            options.log?.(`[mcp] Server error: ${errorMessage(err)}`);
        });
        const address = server.address() as AddressInfo;
        instance = new AgentMcpServer(server, address.port, token, options);
        return instance;
    }

    dispose(): void {
        if (this.disposed) {
            return;
        }
        this.disposed = true;
        this.sessions.clear();
        try {
            this.server.close();
            this.server.closeAllConnections?.();
        } catch {
            // Best-effort teardown on window close.
        }
    }

    private isAllowedHost(hostHeader: string | undefined): boolean {
        if (!hostHeader) {
            return false;
        }
        const normalized = hostHeader.trim().toLowerCase();
        return normalized === `127.0.0.1:${this.port}` || normalized === `localhost:${this.port}`;
    }

    private isAuthorized(authHeader: string | undefined): boolean {
        if (!authHeader || !authHeader.startsWith('Bearer ')) {
            return false;
        }
        return tokensMatch(this.token, authHeader.slice('Bearer '.length));
    }

    private async handleHttp(req: http.IncomingMessage, res: http.ServerResponse): Promise<void> {
        res.setHeader('Cache-Control', 'no-store');

        if (!this.isAllowedHost(req.headers.host)) {
            res.statusCode = 403;
            res.end('Forbidden host');
            return;
        }
        if (!this.isAuthorized(req.headers.authorization)) {
            res.statusCode = 401;
            res.setHeader('WWW-Authenticate', 'Bearer');
            res.end('Unauthorized');
            return;
        }

        const requestPath = (req.url ?? '/').split('?', 1)[0];
        if (requestPath !== MCP_ENDPOINT_PATH) {
            res.statusCode = 404;
            res.end('Not found');
            return;
        }

        const method = (req.method ?? '').toUpperCase();
        if (method === 'DELETE') {
            const sessionId = typeof req.headers['mcp-session-id'] === 'string'
                ? req.headers['mcp-session-id']
                : undefined;
            if (sessionId) {
                this.sessions.delete(sessionId);
            }
            res.statusCode = 204;
            res.end();
            return;
        }
        if (method === 'GET') {
            // Streamable HTTP servers that do not push server-initiated
            // notifications may return 405 on GET so clients skip holding
            // an idle SSE stream open.
            res.statusCode = 405;
            res.setHeader('Allow', 'POST, DELETE');
            res.end('Method Not Allowed');
            return;
        }
        if (method !== 'POST') {
            res.statusCode = 405;
            res.setHeader('Allow', 'POST, DELETE');
            res.end('Method Not Allowed');
            return;
        }

        let rawBody: string;
        try {
            rawBody = await readJsonBody(req);
        } catch (err) {
            const status = (err as { statusCode?: number }).statusCode === 413 ? 413 : 400;
            const message = status === 413 ? 'Request body too large' : 'Failed to read request body';
            res.statusCode = status;
            res.setHeader('Content-Type', 'application/json');
            res.end(JSON.stringify(rpcError(null, -32700, message)));
            return;
        }

        let parsed: unknown;
        try {
            parsed = JSON.parse(rawBody);
        } catch {
            res.statusCode = 400;
            res.setHeader('Content-Type', 'application/json');
            res.end(JSON.stringify(rpcError(null, -32700, 'Parse error')));
            return;
        }

        const messages: JsonRpcRequest[] = Array.isArray(parsed)
            ? parsed
            : parsed && typeof parsed === 'object'
                ? [parsed as JsonRpcRequest]
                : [];
        if (messages.length === 0) {
            res.statusCode = 400;
            res.setHeader('Content-Type', 'application/json');
            res.end(JSON.stringify(rpcError(null, -32600, 'Invalid Request')));
            return;
        }

        const incomingSessionId = typeof req.headers['mcp-session-id'] === 'string'
            ? req.headers['mcp-session-id']
            : undefined;
        const isInitialize = messages.some((m) => m && typeof m === 'object' && m.method === 'initialize');
        if (incomingSessionId && !isInitialize && !this.sessions.has(incomingSessionId)) {
            res.statusCode = 404;
            res.setHeader('Content-Type', 'application/json');
            res.end(JSON.stringify(rpcError(null, -32000, 'Unknown MCP session')));
            return;
        }

        const abortController = new AbortController();
        const onClose = () => {
            if (!res.writableEnded) {
                abortController.abort();
            }
        };
        res.once('close', onClose);

        let createdSessionId: string | undefined;
        const responses: JsonRpcResponse[] = [];
        try {
            for (const msg of messages) {
                const outcome = await this.handleRpcMessage(msg, abortController.signal);
                if (outcome.sessionId) {
                    createdSessionId = outcome.sessionId;
                }
                if (outcome.response) {
                    responses.push(outcome.response);
                }
            }
        } finally {
            res.removeListener('close', onClose);
        }

        if (createdSessionId) {
            res.setHeader('Mcp-Session-Id', createdSessionId);
        } else if (incomingSessionId) {
            res.setHeader('Mcp-Session-Id', incomingSessionId);
        }

        if (responses.length === 0) {
            res.statusCode = 202;
            res.end();
            return;
        }

        res.statusCode = 200;
        res.setHeader('Content-Type', 'application/json');
        res.end(JSON.stringify(Array.isArray(parsed) ? responses : responses[0]));
    }

    private async handleRpcMessage(
        msg: JsonRpcRequest,
        signal: AbortSignal,
    ): Promise<{ response?: JsonRpcResponse; sessionId?: string }> {
        if (!msg || typeof msg !== 'object' || Array.isArray(msg)) {
            return { response: rpcError(null, -32600, 'Invalid Request') };
        }
        const hasId = msg.id !== undefined;
        const id = hasId ? (msg.id ?? null) : null;

        if (msg.jsonrpc !== '2.0' || typeof msg.method !== 'string') {
            return hasId
                ? { response: rpcError(id, -32600, 'Invalid Request') }
                : {};
        }

        // Notifications have no `id` and expect no JSON-RPC response.
        if (!hasId) {
            return {};
        }

        switch (msg.method) {
            case 'initialize': {
                const params = (msg.params && typeof msg.params === 'object')
                    ? (msg.params as { protocolVersion?: unknown })
                    : {};
                const requested = typeof params.protocolVersion === 'string'
                    ? params.protocolVersion
                    : '';
                const protocolVersion = (SUPPORTED_PROTOCOL_VERSIONS as readonly string[]).includes(requested)
                    ? requested
                    : DEFAULT_PROTOCOL_VERSION;
                const sessionId = randomBytes(16).toString('hex');
                if (this.sessions.size >= 128) {
                    const oldest = this.sessions.values().next().value;
                    if (oldest !== undefined) {
                        this.sessions.delete(oldest);
                    }
                }
                this.sessions.add(sessionId);
                return {
                    sessionId,
                    response: {
                        jsonrpc: '2.0',
                        id,
                        result: {
                            protocolVersion,
                            capabilities: {
                                tools: { listChanged: false },
                            },
                            serverInfo: {
                                name: 'xlide',
                                version: this.version,
                            },
                        },
                    },
                };
            }

            case 'ping':
                return {
                    response: {
                        jsonrpc: '2.0',
                        id,
                        result: {},
                    },
                };

            case 'tools/list':
                return {
                    response: {
                        jsonrpc: '2.0',
                        id,
                        result: {
                            tools: this.toolListPayload,
                        },
                    },
                };

            case 'tools/call':
                return {
                    response: await this.handleToolCall(id, msg.params, signal),
                };

            default:
                return {
                    response: rpcError(id, -32601, `Method not found: ${msg.method}`),
                };
        }
    }

    private async handleToolCall(
        id: string | number | null,
        params: unknown,
        signal: AbortSignal,
    ): Promise<JsonRpcResponse> {
        if (!params || typeof params !== 'object') {
            return rpcError(id, -32602, 'Invalid params: expected object');
        }
        const { name, arguments: rawArgs } = params as { name?: unknown; arguments?: unknown };
        if (typeof name !== 'string' || !name) {
            return rpcError(id, -32602, 'Invalid params: missing tool name');
        }
        const tool = this.toolsByName.get(name);
        if (!tool) {
            return rpcError(id, -32602, `Unknown tool: ${name}`);
        }
        if (rawArgs !== undefined && (typeof rawArgs !== 'object' || rawArgs === null || Array.isArray(rawArgs))) {
            return rpcError(id, -32602, 'Invalid params: arguments must be an object');
        }
        const args = (rawArgs as Record<string, unknown> | undefined) ?? {};
        try {
            const result = await tool.invoke(args, signal);
            return {
                jsonrpc: '2.0',
                id,
                result: {
                    content: [{ type: 'text', text: result.text }],
                    ...(result.isError ? { isError: true } : {}),
                },
            };
        } catch (err) {
            const message = errorMessage(err);
            this.log?.(`XLIDE MCP tool ${name} failed: ${message}`);
            return {
                jsonrpc: '2.0',
                id,
                result: {
                    content: [{ type: 'text', text: message }],
                    isError: true,
                },
            };
        }
    }
}
