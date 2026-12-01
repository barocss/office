import fs from "node:fs";
import http from "node:http";
import type {IncomingMessage, ServerResponse} from "node:http";
import path from "node:path";
import type {StructuralSheetOp} from "@barocss/doc-sync";
import type {Ack, Change, Presence, ServerEvent} from "@barocss/doc-sync/sync";
import {OfficeMcpBridge} from "./mcp.ts";
import type {JsonRpcRequest} from "./mcp.ts";
import {ServerAuthGuard} from "./auth.ts";
import type {ScopedAgentToken} from "./auth.ts";
import {DurableCollabStore} from "./collab-store.ts";
import {DurableSheetStore} from "./sheet-store.ts";
import {DurableHubStore} from "./store.ts";

export interface OfficeServerOptions {
    dataDir?: string | null;
    staticDir?: string | null;
    host?: string;
    port?: number;
    /** Optional Bearer/x-api-key admin secret (also reads `OFFICE_API_KEY` env var). */
    apiKey?: string | null;
    /** Optional per-agent scoped tokens (also reads `OFFICE_AGENT_TOKENS` env var). */
    agentTokens?: ScopedAgentToken[];
}

const MIME_BY_EXT: Record<string, string> = {
    ".html": "text/html; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".svg": "image/svg+xml",
    ".png": "image/png",
    ".json": "application/json; charset=utf-8",
    ".ico": "image/x-icon",
    ".woff2": "font/woff2",
};

export interface OfficeServerHandle {
    readonly server: http.Server;
    readonly store: DurableHubStore;
    readonly sheets: DurableSheetStore;
    readonly mcp: OfficeMcpBridge;
    readonly url: string;
    close(): Promise<void>;
}

const MAX_BODY_BYTES = 1_048_576;

function setCors(res: ServerResponse): void {
    res.setHeader("access-control-allow-origin", "*");
    res.setHeader("access-control-allow-methods", "GET, POST, OPTIONS");
    res.setHeader(
        "access-control-allow-headers",
        "content-type, authorization, x-api-key, x-mcp-toolset, x-doc-sync-protocol, x-doc-sync-epoch, x-doc-sync-schema",
    );
}

function sendJson(res: ServerResponse, status: number, payload: unknown): void {
    setCors(res);
    res.writeHead(status, {"content-type": "application/json; charset=utf-8"});
    res.end(JSON.stringify(payload));
}

async function readJsonBody<T>(req: IncomingMessage): Promise<T> {
    const chunks: Buffer[] = [];
    let total = 0;
    for await (const chunk of req) {
        const buf = typeof chunk === "string" ? Buffer.from(chunk) : chunk;
        total += buf.length;
        if (total > MAX_BODY_BYTES) throw new Error("Request body too large");
        chunks.push(buf);
    }
    const text = Buffer.concat(chunks).toString("utf8");
    return JSON.parse(text) as T;
}

/**
 * Persistent HTTP/SSE sync server supporting:
 * - /api/docs/:id/*   (DocHub Protocol v3 — wire-compatible with @barocss/doc-sync HttpTransport)
 * - /api/sheets/:id/* (StructuralSheet CRDT real-time SSE sync + JSONL durability)
 * - /api/mcp          (MCP JSON-RPC 2.0 endpoint for external AI agents)
 */
export async function startOfficeServer(
    options: OfficeServerOptions = {},
): Promise<OfficeServerHandle> {
    const store = new DurableHubStore(options.dataDir ?? null);
    const sheets = new DurableSheetStore(options.dataDir ?? null);
    const collab = new DurableCollabStore(options.dataDir ?? null);
    const auth = new ServerAuthGuard({apiKey: options.apiKey, agentTokens: options.agentTokens});
    const mcp = new OfficeMcpBridge(store, sheets, collab);
    const activeStreams = new Set<ServerResponse>();
    const collabStreams = new Set<ServerResponse>();
    collab.subscribe(snapshot => {
        const frame = `data: ${JSON.stringify({type: "collab", snapshot})}\n\n`;
        for (const stream of collabStreams) {
            if (!stream.writableEnded) stream.write(frame);
        }
    });
    type ServerPeerPresence = {
        peerId: string;
        name: string;
        color: string;
        unitId: string;
        cursor?: {x: number; y: number};
        cell?: {row: number; col: number; ref: string};
        lastSeen: number;
    };
    const presenceRooms = new Map<string, Map<string, ServerPeerPresence>>();
    const presenceListeners = new Map<string, Set<ServerResponse>>();

    const listFreshPeers = (unitId: string): ServerPeerPresence[] => {
        const room = presenceRooms.get(unitId);
        if (!room) return [];
        const cutoff = Date.now() - 12_000;
        const fresh: ServerPeerPresence[] = [];
        for (const [id, p] of room.entries()) {
            if (p.lastSeen >= cutoff) fresh.push(p);
            else room.delete(id);
        }
        return fresh;
    };

    const broadcastPresenceRoom = (unitId: string) => {
        const subs = presenceListeners.get(unitId);
        if (!subs || subs.size === 0) return;
        const payload = `data: ${JSON.stringify({type: "peers", unitId, peers: listFreshPeers(unitId)})}\n\n`;
        for (const stream of subs) {
            if (!stream.writableEnded) stream.write(payload);
        }
    };

    const server = http.createServer(async (req, res) => {
        setCors(res);
        if (req.method === "OPTIONS") {
            res.writeHead(204);
            res.end();
            return;
        }

        const url = new URL(req.url ?? "/", "http://127.0.0.1");
        if (req.method === "GET" && url.pathname === "/api/health") {
            sendJson(res, 200, {
                ok: true,
                authEnabled: auth.enabled,
                docs: store.listDocIds(),
                sheets: sheets.listSheetIds(),
                mcp: "/api/mcp",
            });
            return;
        }

        // Enforce Bearer / x-api-key / ?token auth on all /api/* endpoints when configured
        const principal = url.pathname.startsWith("/api/") ? auth.authenticate(req, url) : {actor: "public", role: "viewer" as const};
        if (url.pathname.startsWith("/api/") && !principal) {
            sendJson(res, 401, {error: "Unauthorized: valid Bearer token or x-api-key required"});
            return;
        }
        if (
            url.pathname.startsWith("/api/") &&
            url.pathname !== "/api/mcp" &&
            req.method !== "GET" &&
            principal?.role === "viewer"
        ) {
            sendJson(res, 403, {error: "Forbidden: viewer token has read-only access"});
            return;
        }

        // ── Visual Preview SVG Endpoint (Docs, Sheets, Slides + Worktree) ──
        const previewMatch = /^\/api\/preview\/([^/]+?)(?:\.svg)?$/.exec(url.pathname);
        if (previewMatch && req.method === "GET") {
            const unitId = decodeURIComponent(previewMatch[1]);
            const worktreeId = url.searchParams.get("worktreeId") || undefined;
            const slideIndexRaw = url.searchParams.get("slideIndex");
            const slideIndex = slideIndexRaw !== null ? Math.max(0, Number.parseInt(slideIndexRaw, 10) || 0) : 0;
            const showLintOverlay = url.searchParams.get("lintOverlay") === "1" || url.searchParams.get("lintOverlay") === "true";
            try {
                const preview = mcp.renderPreview(unitId, {worktreeId, slideIndex, showLintOverlay});
                setCors(res);
                res.writeHead(200, {
                    "content-type": "image/svg+xml; charset=utf-8",
                    "cache-control": "no-store",
                });
                res.end(preview.svg);
            } catch (error) {
                sendJson(res, 404, {error: error instanceof Error ? error.message : String(error)});
            }
            return;
        }

        // ── AI Worktree PR Review Endpoints ──────────────────────
        if (req.method === "GET" && url.pathname === "/api/worktrees") {
            sendJson(res, 200, {worktrees: mcp.listWorktrees()});
            return;
        }
        const wtActionMatch = /^\/api\/worktrees\/([^/]+)\/(merge|discard)$/.exec(url.pathname);
        if (wtActionMatch && req.method === "POST") {
            const wtId = decodeURIComponent(wtActionMatch[1]);
            const action = wtActionMatch[2];
            const force = url.searchParams.get("force") === "1" || url.searchParams.get("force") === "true";
            try {
                const result = action === "merge" ? mcp.mergeWorktree(wtId, {force}) : mcp.discardWorktree(wtId);
                sendJson(res, 200, result);
            } catch (error) {
                const msg = error instanceof Error ? error.message : String(error);
                sendJson(res, msg.includes("conflict") ? 409 : 404, {error: msg});
            }
            return;
        }

        // ── Multi-Agent Coordination Endpoints (/api/collab/*) ───
        if (url.pathname === "/api/collab/stream" && req.method === "GET") {
            setCors(res);
            res.writeHead(200, {
                "content-type": "text/event-stream; charset=utf-8",
                "cache-control": "no-cache, no-transform",
                connection: "keep-alive",
            });
            activeStreams.add(res);
            collabStreams.add(res);
            res.write(`data: ${JSON.stringify({type: "collab", snapshot: collab.snapshot()})}\n\n`);
            const ka = setInterval(() => {
                if (!res.writableEnded) res.write(": keepalive\n\n");
            }, 20_000);
            req.on("close", () => {
                clearInterval(ka);
                collabStreams.delete(res);
                activeStreams.delete(res);
            });
            return;
        }
        if (url.pathname === "/api/collab/state" && req.method === "GET") {
            sendJson(res, 200, collab.snapshot());
            return;
        }
        if (url.pathname === "/api/collab/leases/claim" && req.method === "POST") {
            try {
                const body = await readJsonBody<{
                    unitId?: string;
                    scope?: string;
                    actor?: string;
                    intent?: string;
                    ttlMs?: number;
                    color?: string;
                }>(req);
                if (!body.unitId || !body.actor) {
                    sendJson(res, 400, {error: "unitId and actor are required"});
                    return;
                }
                const result = collab.claimLease({
                    unitId: body.unitId,
                    scope: body.scope ?? "all",
                    actor: body.actor,
                    intent: body.intent ?? "Editing",
                    ttlMs: body.ttlMs,
                    color: body.color,
                });
                sendJson(res, result.ok ? 200 : 409, result);
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        if (url.pathname === "/api/collab/leases/release" && req.method === "POST") {
            try {
                const body = await readJsonBody<{leaseId?: string; unitId?: string; actor?: string; scope?: string}>(req);
                const released = body.leaseId
                    ? collab.releaseLease(body.leaseId)
                    : collab.releaseLease({unitId: body.unitId ?? "", actor: body.actor ?? "", scope: body.scope});
                sendJson(res, 200, {ok: true, released});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        if (url.pathname === "/api/collab/comments" && req.method === "POST") {
            try {
                const body = await readJsonBody<{unitId?: string; target?: string; author?: string; body?: string}>(req);
                if (!body.unitId || !body.body) {
                    sendJson(res, 400, {error: "unitId and body are required"});
                    return;
                }
                const comment = collab.addComment({
                    unitId: body.unitId,
                    target: body.target ?? "document",
                    author: body.author ?? "ai-agent",
                    body: body.body,
                });
                sendJson(res, 200, {ok: true, comment});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        const collabCmtAction = /^\/api\/collab\/comments\/([^/]+)\/(reply|resolve)$/.exec(url.pathname);
        if (collabCmtAction && req.method === "POST") {
            const commentId = decodeURIComponent(collabCmtAction[1]);
            const action = collabCmtAction[2];
            try {
                const body = await readJsonBody<{author?: string; body?: string; resolvedBy?: string}>(req);
                const comment =
                    action === "reply"
                        ? collab.replyComment(commentId, {author: body.author ?? "ai-agent", body: body.body ?? ""})
                        : collab.resolveComment(commentId, body.resolvedBy ?? body.author ?? "ai-agent");
                sendJson(res, 200, {ok: true, comment});
            } catch (error) {
                sendJson(res, 404, {error: error instanceof Error ? error.message : "Not found"});
            }
            return;
        }

        // ── Real-Time Cross-Device Presence Endpoints ─────────────
        const presenceStreamMatch = /^\/api\/presence\/([^/]+)\/stream$/.exec(url.pathname);
        if (presenceStreamMatch && req.method === "GET") {
            const unitId = decodeURIComponent(presenceStreamMatch[1]);
            setCors(res);
            res.writeHead(200, {
                "content-type": "text/event-stream; charset=utf-8",
                "cache-control": "no-cache, no-transform",
                connection: "keep-alive",
            });
            activeStreams.add(res);
            let subs = presenceListeners.get(unitId);
            if (!subs) {
                subs = new Set();
                presenceListeners.set(unitId, subs);
            }
            subs.add(res);
            res.write(`data: ${JSON.stringify({type: "peers", unitId, peers: listFreshPeers(unitId)})}\n\n`);
            const ka = setInterval(() => {
                if (!res.writableEnded) res.write(": keepalive\n\n");
            }, 20_000);
            req.on("close", () => {
                clearInterval(ka);
                subs?.delete(res);
                activeStreams.delete(res);
            });
            return;
        }

        const presenceMatch = /^\/api\/presence\/([^/]+)$/.exec(url.pathname);
        if (presenceMatch) {
            const unitId = decodeURIComponent(presenceMatch[1]);
            if (req.method === "GET") {
                sendJson(res, 200, {unitId, peers: listFreshPeers(unitId)});
                return;
            }
            if (req.method === "POST") {
                try {
                    const body = await readJsonBody<{
                        peerId?: string;
                        name?: string;
                        color?: string;
                        cursor?: {x: number; y: number};
                        cell?: {row: number; col: number; ref: string};
                        leave?: boolean;
                    }>(req);
                    const peerId = String(body.peerId ?? "").trim();
                    if (!peerId) {
                        sendJson(res, 400, {error: "peerId is required"});
                        return;
                    }
                    let room = presenceRooms.get(unitId);
                    if (!room) {
                        room = new Map();
                        presenceRooms.set(unitId, room);
                    }
                    if (body.leave) {
                        room.delete(peerId);
                    } else {
                        room.set(peerId, {
                            peerId,
                            name: String(body.name ?? "익명").slice(0, 24),
                            color: String(body.color ?? "#2563eb").slice(0, 16),
                            unitId,
                            cursor: body.cursor,
                            cell: body.cell,
                            lastSeen: Date.now(),
                        });
                    }
                    broadcastPresenceRoom(unitId);
                    sendJson(res, 200, {ok: true, peers: listFreshPeers(unitId)});
                } catch (error) {
                    sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
                }
                return;
            }
        }

        // ── Atomic Form Submission Endpoint ───────────────────────
        const formSubmitMatch = /^\/api\/forms\/([^/]+)\/submit$/.exec(url.pathname);
        if (formSubmitMatch && req.method === "POST") {
            const formId = decodeURIComponent(formSubmitMatch[1]);
            try {
                const body = await readJsonBody<{
                    answers?: Record<string, string | number | boolean | null | undefined>;
                    timestamp?: string;
                }>(req);
                if (!body || typeof body !== "object" || !body.answers || typeof body.answers !== "object" || Array.isArray(body.answers)) {
                    sendJson(res, 400, {error: "answers object is required"});
                    return;
                }
                const result = mcp.submitFormResponse(formId, body.answers, {
                    timestamp: typeof body.timestamp === "string" ? body.timestamp : undefined,
                });
                sendJson(res, 200, {ok: true, ...result});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : String(error)});
            }
            return;
        }

        // ── MCP JSON-RPC 2.0 Endpoint ─────────────────────────────
        if (req.method === "POST" && url.pathname === "/api/mcp") {
            try {
                const rpc = await readJsonBody<JsonRpcRequest>(req);
                if (principal?.role === "viewer" && !auth.isReadOnlyMcpCall(rpc.method, rpc.params)) {
                    sendJson(res, 403, {
                        jsonrpc: "2.0",
                        id: rpc.id ?? null,
                        error: {code: -32003, message: "Forbidden: viewer token cannot execute mutating MCP tools"},
                    });
                    return;
                }
                const toolset =
                    principal?.toolset ??
                    url.searchParams.get("toolset") ??
                    (typeof req.headers["x-mcp-toolset"] === "string" ? req.headers["x-mcp-toolset"] : undefined) ??
                    process.env.OFFICE_MCP_TOOLSET ??
                    undefined;
                sendJson(res, 200, mcp.handle(rpc, {toolset}));
            } catch (error) {
                sendJson(res, 400, {
                    jsonrpc: "2.0",
                    id: null,
                    error: {code: -32700, message: error instanceof Error ? error.message : "Invalid JSON"},
                });
            }
            return;
        }

        // ── StructuralSheet Sync Endpoints ────────────────────────
        const sheetMatch = /^\/api\/sheets\/([^/]+)\/(stream|ops)$/.exec(url.pathname);
        if (sheetMatch) {
            const sheetId = decodeURIComponent(sheetMatch[1]);
            const action = sheetMatch[2];
            const room = sheets.getOrCreate(sheetId);

            if (req.method === "GET" && action === "stream") {
                res.writeHead(200, {
                    "content-type": "text/event-stream; charset=utf-8",
                    "cache-control": "no-cache, no-transform",
                    connection: "keep-alive",
                });
                activeStreams.add(res);
                res.write(`data: ${JSON.stringify({type: "snapshot", ops: room.opsLog})}\n\n`);

                const listener = (ops: StructuralSheetOp[]) => {
                    if (!res.writableEnded) {
                        res.write(`data: ${JSON.stringify({type: "ops", ops})}\n\n`);
                    }
                };
                room.listeners.add(listener);
                const heartbeat = setInterval(() => {
                    if (!res.writableEnded) res.write(": keepalive\n\n");
                }, 25_000);
                req.on("close", () => {
                    clearInterval(heartbeat);
                    room.listeners.delete(listener);
                    activeStreams.delete(res);
                });
                return;
            }

            if (req.method === "POST" && action === "ops") {
                try {
                    const body = await readJsonBody<{ops: StructuralSheetOp[]}>(req);
                    const result = sheets.submitOps(sheetId, body.ops);
                    sendJson(res, 200, {ok: true, ...result});
                } catch (error) {
                    sendJson(res, 409, {error: error instanceof Error ? error.message : String(error)});
                }
                return;
            }

            sendJson(res, 405, {error: "Method not allowed"});
            return;
        }

        // ── DocHub Sync Endpoints ─────────────────────────────────
        const match = /^\/api\/docs\/([^/]+)\/(stream|changes|ack|presence|leave)$/.exec(url.pathname);
        if (!match) {
            if (options.staticDir && req.method === "GET" && !url.pathname.startsWith("/api/")) {
                const resolvedStatic = path.resolve(options.staticDir);
                const rel = decodeURIComponent(url.pathname).replace(/^\/+/, "");
                const candidate = path.resolve(resolvedStatic, rel || "index.html");
                const safeCandidate =
                    (candidate === resolvedStatic || candidate.startsWith(resolvedStatic + path.sep)) &&
                    fs.existsSync(candidate) &&
                    fs.statSync(candidate).isFile()
                        ? candidate
                        : path.join(resolvedStatic, "index.html");
                if (fs.existsSync(safeCandidate)) {
                    const ext = path.extname(safeCandidate).toLowerCase();
                    res.writeHead(200, {"content-type": MIME_BY_EXT[ext] ?? "application/octet-stream"});
                    fs.createReadStream(safeCandidate).pipe(res);
                    return;
                }
            }
            sendJson(res, 404, {error: "Not found"});
            return;
        }

        const docId = decodeURIComponent(match[1]);
        const action = match[2];
        const schemaHeader = (req.headers["x-doc-sync-schema"] as string | undefined)
            ?? url.searchParams.get("schemaVersion")
            ?? undefined;
        const hub = store.getOrCreate(docId, schemaHeader);

        if (req.method === "GET" && action === "stream") {
            const since = Number(url.searchParams.get("since") ?? "0") || 0;
            const actor = url.searchParams.get("actor") ?? "";
            const epoch = url.searchParams.get("epoch") ?? undefined;

            res.writeHead(200, {
                "content-type": "text/event-stream; charset=utf-8",
                "cache-control": "no-cache, no-transform",
                connection: "keep-alive",
            });
            activeStreams.add(res);

            const writeEvent = (event: ServerEvent) => {
                if (!res.writableEnded) {
                    res.write(`data: ${JSON.stringify(event)}\n\n`);
                }
            };

            if (actor) hub.connect(actor, since);
            const hello = hub.hello(since, epoch);
            writeEvent(hello);
            if (hello.type === "hello" && hello.snapshot === null) {
                for (const envelope of hub.since(since)) {
                    writeEvent({type: "change", envelope});
                }
            }

            const unlisten = hub.listen(writeEvent);
            const heartbeat = setInterval(() => {
                if (!res.writableEnded) res.write(": keepalive\n\n");
            }, 25_000);

            req.on("close", () => {
                clearInterval(heartbeat);
                unlisten();
                activeStreams.delete(res);
                if (actor) {
                    hub.disconnect(actor);
                    hub.dropPresence(actor);
                }
            });
            return;
        }

        if (req.method !== "POST") {
            sendJson(res, 405, {error: "Method not allowed"});
            return;
        }

        const reqEpoch = (req.headers["x-doc-sync-epoch"] as string | undefined)
            ?? url.searchParams.get("epoch")
            ?? undefined;
        if (reqEpoch && reqEpoch !== hub.epoch) {
            sendJson(res, 409, {error: "epoch_mismatch", epoch: hub.epoch});
            return;
        }

        try {
            if (action === "changes") {
                const change = await readJsonBody<Change>(req);
                const envelope = hub.submit(change);
                sendJson(res, 200, {ok: true, serverSeq: envelope?.serverSeq ?? null});
                return;
            }
            if (action === "ack") {
                const ack = await readJsonBody<Ack>(req);
                hub.ack(ack);
                sendJson(res, 200, {ok: true});
                return;
            }
            if (action === "presence") {
                const presence = await readJsonBody<Presence>(req);
                hub.setPresence(presence);
                sendJson(res, 200, {ok: true});
                return;
            }
            if (action === "leave") {
                const body = await readJsonBody<{actor?: string}>(req);
                if (body.actor) hub.leave(body.actor);
                sendJson(res, 200, {ok: true});
                return;
            }
        } catch (error) {
            const message = error instanceof Error ? error.message : String(error);
            sendJson(res, 409, {error: message});
            return;
        }
    });

    const host = options.host ?? "127.0.0.1";
    const port = options.port ?? 5420;
    await new Promise<void>(resolve => server.listen(port, host, resolve));
    const addr = server.address();
    const actualPort = typeof addr === "object" && addr ? addr.port : port;
    const url = `http://${host}:${actualPort}`;

    return {
        server,
        store,
        sheets,
        mcp,
        url,
        close: () =>
            new Promise<void>((resolve, reject) => {
                for (const stream of activeStreams) {
                    if (!stream.writableEnded) stream.end();
                }
                activeStreams.clear();
                server.close(err => (err ? reject(err) : resolve()));
            }),
    };
}
