import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import type {IncomingMessage, ServerResponse} from "node:http";
import path from "node:path";
import {Client} from "@barocss/doc-sync";
import type {StructuralSheetOp} from "@barocss/doc-sync";
import type {SharedMap} from "@barocss/doc-sync/data";
import type {Ack, Change, Presence, ServerEvent, Transport} from "@barocss/doc-sync/sync";
import {WORKSPACE_META_SCHEMA} from "@barocss/office-schemas";
import type {
    OfficeUnitMeta,
    TeamspaceRecord,
    UnitClassification,
    WorkspaceAuditEntry,
    WorkspaceMember,
    WorkspacePolicy,
    WorkspaceProfile,
    WorkspaceTier,
} from "@barocss/office-schemas";
import {OfficeMcpBridge} from "./mcp.ts";
import type {JsonRpcRequest} from "./mcp.ts";
import {ServerAuthGuard} from "./auth.ts";
import type {ScopedAgentToken} from "./auth.ts";
import {DurableCollabStore} from "./collab-store.ts";
import {DurableSheetStore} from "./sheet-store.ts";
import {
    applyWorkspaceProfilePatch,
    buildWorkspaceProfile,
    isWorkspaceTier,
    SqliteWorkspaceStore,
} from "./sqlite-store.ts";
import type {
    StorageMode,
    WorkspaceCreateOptions,
    WorkspaceProfilePatch,
    WorkspaceRecord,
} from "./sqlite-store.ts";
import {DurableHubStore} from "./store.ts";

export interface OfficeServerOptions {
    dataDir?: string | null;
    staticDir?: string | null;
    host?: string;
    port?: number;
    /** Persistence engine: `"json"` (default) or `"sqlite"` (Node built-in `node:sqlite`). */
    storage?: StorageMode;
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
    readonly storage: StorageMode;
    readonly sqlite: SqliteWorkspaceStore | null;
    readonly url: string;
    close(): Promise<void>;
}

interface ServerPeerPresence {
    peerId: string;
    name: string;
    color: string;
    unitId: string;
    cursor?: {x: number; y: number};
    cell?: {row: number; col: number; ref: string};
    lastSeen: number;
}

interface WorkspaceRuntime {
    readonly id: string;
    readonly store: DurableHubStore;
    readonly sheets: DurableSheetStore;
    readonly collab: DurableCollabStore;
    readonly mcp: OfficeMcpBridge;
    readonly collabStreams: Set<ServerResponse>;
    readonly presenceRooms: Map<string, Map<string, ServerPeerPresence>>;
    readonly presenceListeners: Map<string, Set<ServerResponse>>;
    readonly unsubscribeCollab: () => void;
}

const MAX_BODY_BYTES = 1_048_576;
const VALID_WORKSPACE_ID = /^[a-zA-Z0-9][a-zA-Z0-9_-]{0,63}$/;

function setCors(res: ServerResponse): void {
    res.setHeader("access-control-allow-origin", "*");
    res.setHeader("access-control-allow-methods", "GET, POST, PATCH, DELETE, OPTIONS");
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

function inferUnitKindFromId(unitId: string): string {
    if (unitId.startsWith("slide-")) return "slide";
    if (unitId.startsWith("board-")) return "board";
    if (unitId.startsWith("form-")) return "form";
    if (unitId.startsWith("db-")) return "database";
    if (unitId.startsWith("nb-") || unitId.startsWith("notebook-")) return "notebook";
    if (unitId.startsWith("spec-")) return "spec";
    return "doc";
}

function readUnitClassification(store: DurableHubStore, unitId: string): UnitClassification | null {
    if (!store.listDocIds().includes("__workspace_meta__")) return null;
    const metaHub = store.getOrCreate("__workspace_meta__");
    const transport: Transport = {
        subscribe(_since, onEvent) {
            const hello = structuredClone(metaHub.hello(0));
            onEvent(hello);
            if (hello.type === "hello" && hello.snapshot === null) {
                for (const envelope of metaHub.since(0)) {
                    onEvent({type: "change", envelope: structuredClone(envelope)});
                }
            }
            return () => {};
        },
        send() {
            return new Promise<void>(() => {});
        },
        sendPresence() {},
    };
    const client = new Client({
        schema: WORKSPACE_META_SCHEMA,
        actor: "governance-meta-reader",
        transport,
    });
    client.connect();
    try {
        const rawUnits = client.data.root.get("units");
        if (!rawUnits || typeof rawUnits !== "object" || !("get" in rawUnits)) {
            return null;
        }
        const rawMeta = (rawUnits as SharedMap).get(unitId);
        if (typeof rawMeta !== "string") return null;
        const meta = JSON.parse(rawMeta) as Partial<OfficeUnitMeta>;
        const classification = meta.classification;
        if (
            classification === "public" ||
            classification === "internal" ||
            classification === "confidential" ||
            classification === "restricted"
        ) {
            return classification;
        }
        return null;
    } catch {
        return null;
    } finally {
        client.clearHistory();
        client.disconnect();
        client.dispose();
    }
}

function deriveWorkspaceId(rawId: unknown, rawName: unknown): string {
    if (typeof rawId === "string" && rawId.trim().length > 0) {
        return rawId.trim();
    }
    if (typeof rawName === "string" && rawName.trim().length > 0) {
        const slug = rawName
            .trim()
            .toLowerCase()
            .replace(/[^a-z0-9_-]+/g, "-")
            .replace(/^-+|-+$/g, "")
            .slice(0, 48);
        if (slug && VALID_WORKSPACE_ID.test(slug)) return slug;
    }
    return `ws-${crypto.randomUUID().slice(0, 8)}`;
}

/**
 * Persistent HTTP/SSE sync server supporting:
 * - /api/docs/:id/*          (DocHub Protocol v3 — wire-compatible with @barocss/doc-sync HttpTransport)
 * - /api/sheets/:id/*        (StructuralSheet CRDT real-time SSE sync + JSONL/SQLite durability)
 * - /api/mcp                 (MCP JSON-RPC 2.0 endpoint for external AI agents)
 * - /api/workspaces          (Multi-workspace registry: list, create, delete)
 * - /api/w/:workspaceId/*    (Multi-tenant workspace-scoped APIs)
 */
export async function startOfficeServer(
    options: OfficeServerOptions = {},
): Promise<OfficeServerHandle> {
    const dataDir = options.dataDir ?? null;
    const storage: StorageMode =
        options.storage ?? (process.env.BAROCSS_STORAGE === "sqlite" ? "sqlite" : "json");
    const sqliteStore = storage === "sqlite" ? new SqliteWorkspaceStore(dataDir) : null;
    const auth = new ServerAuthGuard({apiKey: options.apiKey, agentTokens: options.agentTokens});
    const activeStreams = new Set<ServerResponse>();

    // Workspace registry & audit logs for JSON mode (SQLite mode uses SqliteWorkspaceStore directly)
    const jsonRegistryFile = !sqliteStore && dataDir ? path.join(dataDir, "workspaces.json") : null;
    const defaultCreatedAt = new Date().toISOString();
    const defaultProfile = buildWorkspaceProfile({
        id: "default",
        name: "Default Workspace",
        tier: "team",
        createdAt: defaultCreatedAt,
        updatedAt: defaultCreatedAt,
    });
    const jsonWorkspaces = new Map<string, WorkspaceRecord>([
        [
            "default",
            {
                id: "default",
                name: "Default Workspace",
                tier: defaultProfile.tier,
                profile: defaultProfile,
                createdAt: defaultCreatedAt,
            },
        ],
    ]);
    const jsonAuditLogs = new Map<string, WorkspaceAuditEntry[]>();
    if (jsonRegistryFile && fs.existsSync(jsonRegistryFile)) {
        try {
            const loaded = JSON.parse(fs.readFileSync(jsonRegistryFile, "utf8")) as Array<Partial<WorkspaceRecord>>;
            if (Array.isArray(loaded)) {
                for (const item of loaded) {
                    if (item && typeof item.id === "string" && typeof item.name === "string") {
                        const createdAt =
                            typeof item.createdAt === "string" ? item.createdAt : new Date().toISOString();
                        const profile = buildWorkspaceProfile({
                            id: item.id,
                            name: item.name,
                            tier: isWorkspaceTier(item.tier) ? item.tier : undefined,
                            profile: item.profile,
                            createdAt,
                        });
                        jsonWorkspaces.set(item.id, {
                            id: item.id,
                            name: item.name,
                            tier: profile.tier,
                            profile,
                            createdAt,
                        });
                    }
                }
            }
        } catch {
            // Ignore malformed workspaces.json on startup
        }
    }

    const persistJsonWorkspaces = () => {
        if (!jsonRegistryFile || !dataDir) return;
        fs.mkdirSync(dataDir, {recursive: true});
        fs.writeFileSync(jsonRegistryFile, JSON.stringify([...jsonWorkspaces.values()], null, 2), "utf8");
    };

    const listWorkspaceRecords = (): WorkspaceRecord[] => {
        if (sqliteStore) return sqliteStore.listWorkspaces();
        return [...jsonWorkspaces.values()].sort((a, b) => {
            if (a.id === "default") return -1;
            if (b.id === "default") return 1;
            return a.createdAt.localeCompare(b.createdAt) || a.id.localeCompare(b.id);
        });
    };

    const getWorkspaceRecord = (id: string): WorkspaceRecord | null => {
        if (sqliteStore) return sqliteStore.getWorkspace(id);
        return jsonWorkspaces.get(id) ?? null;
    };

    const registerWorkspaceRecord = (
        id: string,
        name: string,
        wsOptions: WorkspaceCreateOptions = {},
    ): WorkspaceRecord => {
        if (sqliteStore) return sqliteStore.createWorkspace(id, name, wsOptions);
        const existing = jsonWorkspaces.get(id);
        if (existing) return existing;
        const createdAt = new Date().toISOString();
        const profile = buildWorkspaceProfile({
            id,
            name,
            tier: wsOptions.tier,
            description: wsOptions.description,
            icon: wsOptions.icon,
            teamspaces: wsOptions.teamspaces,
            members: wsOptions.members,
            policy: wsOptions.policy,
            profile: wsOptions.profile,
            createdAt,
            updatedAt: createdAt,
        });
        const rec: WorkspaceRecord = {
            id,
            name,
            tier: profile.tier,
            profile,
            createdAt,
        };
        jsonWorkspaces.set(id, rec);
        persistJsonWorkspaces();
        return rec;
    };

    const updateWorkspaceRecord = (id: string, patch: WorkspaceProfilePatch): WorkspaceRecord | null => {
        if (sqliteStore) return sqliteStore.updateWorkspaceProfile(id, patch);
        const existing = jsonWorkspaces.get(id);
        if (!existing) return null;
        const nextProfile = applyWorkspaceProfilePatch(existing.profile, patch);
        const updated: WorkspaceRecord = {
            id: existing.id,
            name: nextProfile.name,
            tier: nextProfile.tier,
            profile: nextProfile,
            createdAt: existing.createdAt,
        };
        jsonWorkspaces.set(id, updated);
        persistJsonWorkspaces();
        return updated;
    };

    const recordWorkspaceAudit = (
        entry: Omit<WorkspaceAuditEntry, "id" | "timestamp"> & {id?: string; timestamp?: string},
    ): WorkspaceAuditEntry => {
        if (sqliteStore) return sqliteStore.recordAudit(entry);
        const record: WorkspaceAuditEntry = {
            id:
                entry.id && entry.id.trim()
                    ? entry.id.trim()
                    : `aud-${Date.now().toString(36)}-${crypto.randomUUID().slice(0, 6)}`,
            timestamp:
                entry.timestamp && entry.timestamp.trim()
                    ? entry.timestamp.trim()
                    : new Date().toISOString(),
            workspaceId: entry.workspaceId,
            actor: entry.actor,
            actorKind: entry.actorKind,
            action: entry.action,
            ...(entry.targetId !== undefined ? {targetId: entry.targetId} : {}),
            detail: entry.detail,
            outcome: entry.outcome,
        };
        const list = jsonAuditLogs.get(entry.workspaceId) ?? [];
        list.unshift(record);
        if (list.length > 1000) list.length = 1000;
        jsonAuditLogs.set(entry.workspaceId, list);
        return record;
    };

    const listWorkspaceAudit = (workspaceId: string, limit = 100): WorkspaceAuditEntry[] => {
        if (sqliteStore) return sqliteStore.listAuditLogs(workspaceId, limit);
        const safeLimit = Number.isFinite(limit) ? Math.max(1, Math.min(1000, Math.floor(limit))) : 100;
        const list = jsonAuditLogs.get(workspaceId) ?? [];
        return list.slice(0, safeLimit);
    };

    const deleteWorkspaceRecord = (id: string): boolean => {
        if (sqliteStore) return sqliteStore.deleteWorkspace(id);
        const deleted = jsonWorkspaces.delete(id);
        if (deleted) {
            jsonAuditLogs.delete(id);
            persistJsonWorkspaces();
            if (dataDir) {
                const wsDir = path.join(dataDir, "workspaces", id);
                if (fs.existsSync(wsDir)) {
                    fs.rmSync(wsDir, {recursive: true, force: true});
                }
            }
        }
        return deleted;
    };

    const runtimes = new Map<string, WorkspaceRuntime>();

    const getOrCreateRuntime = (workspaceId: string): WorkspaceRuntime => {
        const existing = runtimes.get(workspaceId);
        if (existing) return existing;

        let store: DurableHubStore;
        let sheets: DurableSheetStore;
        let collab: DurableCollabStore;

        if (sqliteStore) {
            const backend = {sqliteStore, workspaceId};
            store = new DurableHubStore(null, backend);
            sheets = new DurableSheetStore(null, backend);
            collab = new DurableCollabStore(null, backend);
        } else {
            const wsDir = dataDir
                ? (workspaceId === "default" ? dataDir : path.join(dataDir, "workspaces", workspaceId))
                : null;
            store = new DurableHubStore(wsDir);
            sheets = new DurableSheetStore(wsDir);
            collab = new DurableCollabStore(wsDir);
        }

        const mcp = new OfficeMcpBridge(store, sheets, collab, {
            governance: {
                workspaceId,
                getPolicy: () => getWorkspaceRecord(workspaceId)?.profile.policy ?? null,
                getUnitClassification: (unitId: string) => readUnitClassification(store, unitId),
                recordAudit: entry => {
                    recordWorkspaceAudit({...entry, workspaceId});
                },
            },
        });
        const collabStreams = new Set<ServerResponse>();
        const unsubscribeCollab = collab.subscribe(snapshot => {
            const frame = `data: ${JSON.stringify({type: "collab", snapshot})}\n\n`;
            for (const stream of collabStreams) {
                if (!stream.writableEnded) stream.write(frame);
            }
        });

        const runtime: WorkspaceRuntime = {
            id: workspaceId,
            store,
            sheets,
            collab,
            mcp,
            collabStreams,
            presenceRooms: new Map(),
            presenceListeners: new Map(),
            unsubscribeCollab,
        };
        runtimes.set(workspaceId, runtime);
        return runtime;
    };

    const countWorkspaceUnits = (workspaceId: string): number => {
        const cached = runtimes.get(workspaceId);
        if (cached) {
            const docCount = cached.store.listDocIds().filter(id => id !== "__workspace_meta__").length;
            const sheetCount = cached.sheets.listSheetIds().length;
            return docCount + sheetCount;
        }
        if (sqliteStore) {
            const docCount = sqliteStore
                .listBlobKeys(workspaceId, "docs")
                .filter(id => id !== "__workspace_meta__").length;
            const sheetCount = sqliteStore.listBlobKeys(workspaceId, "sheets").length;
            return docCount + sheetCount;
        }
        if (dataDir) {
            const wsDir = workspaceId === "default" ? dataDir : path.join(dataDir, "workspaces", workspaceId);
            if (fs.existsSync(wsDir)) {
                let count = 0;
                for (const entry of fs.readdirSync(wsDir)) {
                    if (entry.endsWith(".jsonl") && entry !== "__workspace_meta__.jsonl") {
                        count += 1;
                    }
                }
                return count;
            }
        }
        return 0;
    };

    const listFreshPeers = (runtime: WorkspaceRuntime, unitId: string): ServerPeerPresence[] => {
        const room = runtime.presenceRooms.get(unitId);
        if (!room) return [];
        const cutoff = Date.now() - 12_000;
        const fresh: ServerPeerPresence[] = [];
        for (const [id, p] of room.entries()) {
            if (p.lastSeen >= cutoff) fresh.push(p);
            else room.delete(id);
        }
        return fresh;
    };

    const broadcastPresenceRoom = (runtime: WorkspaceRuntime, unitId: string) => {
        const subs = runtime.presenceListeners.get(unitId);
        if (!subs || subs.size === 0) return;
        const payload = `data: ${JSON.stringify({type: "peers", unitId, peers: listFreshPeers(runtime, unitId)})}\n\n`;
        for (const stream of subs) {
            if (!stream.writableEnded) stream.write(payload);
        }
    };

    const defaultRuntime = getOrCreateRuntime("default");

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
                storage,
                authEnabled: auth.enabled,
                docs: defaultRuntime.store.listDocIds(),
                sheets: defaultRuntime.sheets.listSheetIds(),
                mcp: "/api/mcp",
            });
            return;
        }

        const tenantMatch = /^\/api\/w\/([^/]+)(\/.*)$/.exec(url.pathname);
        const effectivePath = tenantMatch ? `/api${tenantMatch[2]}` : url.pathname;

        // Enforce Bearer / x-api-key / ?token auth on all /api/* endpoints when configured
        const principal = url.pathname.startsWith("/api/") ? auth.authenticate(req, url) : {actor: "public", role: "viewer" as const};
        if (url.pathname.startsWith("/api/") && !principal) {
            sendJson(res, 401, {error: "Unauthorized: valid Bearer token or x-api-key required"});
            return;
        }
        if (
            url.pathname.startsWith("/api/") &&
            effectivePath !== "/api/mcp" &&
            req.method !== "GET" &&
            principal?.role === "viewer"
        ) {
            sendJson(res, 403, {error: "Forbidden: viewer token has read-only access"});
            return;
        }

        // ── Multi-Workspace Management Endpoints (/api/workspaces) ─
        if (req.method === "GET" && url.pathname === "/api/workspaces") {
            const workspaces = listWorkspaceRecords().map(ws => ({
                ...ws,
                unitCount: countWorkspaceUnits(ws.id),
            }));
            sendJson(res, 200, {storage, workspaces});
            return;
        }
        if (req.method === "POST" && url.pathname === "/api/workspaces") {
            try {
                const body = await readJsonBody<{
                    id?: string;
                    name?: string;
                    tier?: WorkspaceTier;
                    description?: string;
                    icon?: WorkspaceProfile["icon"];
                    teamspaces?: TeamspaceRecord[];
                    members?: WorkspaceMember[];
                    policy?: Partial<WorkspacePolicy>;
                    profile?: Partial<WorkspaceProfile>;
                }>(req);
                const id = deriveWorkspaceId(body?.id, body?.name);
                if (!VALID_WORKSPACE_ID.test(id)) {
                    sendJson(res, 400, {
                        error: "Invalid workspace id (must match /^[a-zA-Z0-9][a-zA-Z0-9_-]{0,63}$/)",
                    });
                    return;
                }
                if (body?.tier !== undefined && !isWorkspaceTier(body.tier)) {
                    sendJson(res, 400, {
                        error: `Invalid workspace tier: ${String(body.tier)} (expected personal | team | company)`,
                    });
                    return;
                }
                if (getWorkspaceRecord(id)) {
                    sendJson(res, 409, {error: `Workspace already exists: ${id}`});
                    return;
                }
                const name = typeof body?.name === "string" && body.name.trim() ? body.name.trim() : id;
                const record = registerWorkspaceRecord(id, name, {
                    tier: body?.tier,
                    description: body?.description,
                    icon: body?.icon,
                    teamspaces: body?.teamspaces,
                    members: body?.members,
                    policy: body?.policy,
                    profile: body?.profile,
                });
                recordWorkspaceAudit({
                    workspaceId: record.id,
                    actor: principal?.actor ?? "anonymous",
                    actorKind: "human",
                    action: "workspace.created",
                    targetId: record.id,
                    detail: `Created ${record.tier} workspace "${record.name}"`,
                    outcome: "allowed",
                });
                const item = {...record, unitCount: countWorkspaceUnits(record.id)};
                sendJson(res, 201, {ok: true, ...item, workspace: item});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        const wsItemMatch = /^\/api\/workspaces\/([^/]+)$/.exec(url.pathname);
        if (wsItemMatch && req.method === "PATCH") {
            const workspaceId = decodeURIComponent(wsItemMatch[1]);
            if (!getWorkspaceRecord(workspaceId)) {
                sendJson(res, 404, {error: `Workspace not found: ${workspaceId}`});
                return;
            }
            try {
                const body = await readJsonBody<{
                    name?: string;
                    tier?: WorkspaceTier;
                    description?: string;
                    icon?: WorkspaceProfile["icon"];
                    teamspaces?: TeamspaceRecord[];
                    members?: WorkspaceMember[];
                    policy?: Partial<WorkspacePolicy>;
                }>(req);
                if (body?.tier !== undefined && !isWorkspaceTier(body.tier)) {
                    sendJson(res, 400, {
                        error: `Invalid workspace tier: ${String(body.tier)} (expected personal | team | company)`,
                    });
                    return;
                }
                const updated = updateWorkspaceRecord(workspaceId, {
                    ...(typeof body?.name === "string" ? {name: body.name} : {}),
                    ...(body?.tier !== undefined ? {tier: body.tier} : {}),
                    ...(typeof body?.description === "string" ? {description: body.description} : {}),
                    ...(body?.icon !== undefined ? {icon: body.icon} : {}),
                    ...(Array.isArray(body?.teamspaces) ? {teamspaces: body.teamspaces} : {}),
                    ...(Array.isArray(body?.members) ? {members: body.members} : {}),
                    ...(body?.policy && typeof body.policy === "object" ? {policy: body.policy} : {}),
                });
                if (!updated) {
                    sendJson(res, 404, {error: `Workspace not found: ${workspaceId}`});
                    return;
                }
                const actor = principal?.actor ?? "anonymous";
                let logged = false;
                if (body?.policy !== undefined || body?.tier !== undefined) {
                    recordWorkspaceAudit({
                        workspaceId,
                        actor,
                        actorKind: "human",
                        action: "policy.updated",
                        targetId: workspaceId,
                        detail: `Updated workspace policy/tier (${updated.tier})`,
                        outcome: "allowed",
                    });
                    logged = true;
                }
                if (Array.isArray(body?.teamspaces)) {
                    recordWorkspaceAudit({
                        workspaceId,
                        actor,
                        actorKind: "human",
                        action: "teamspace.updated",
                        targetId: workspaceId,
                        detail: `Updated teamspaces (${updated.profile.teamspaces.length})`,
                        outcome: "allowed",
                    });
                    logged = true;
                }
                if (Array.isArray(body?.members)) {
                    recordWorkspaceAudit({
                        workspaceId,
                        actor,
                        actorKind: "human",
                        action: "member.updated",
                        targetId: workspaceId,
                        detail: `Updated workspace members (${updated.profile.members.length})`,
                        outcome: "allowed",
                    });
                    logged = true;
                }
                if (!logged) {
                    recordWorkspaceAudit({
                        workspaceId,
                        actor,
                        actorKind: "human",
                        action: "policy.updated",
                        targetId: workspaceId,
                        detail: `Updated workspace profile "${updated.name}"`,
                        outcome: "allowed",
                    });
                }
                const item = {...updated, unitCount: countWorkspaceUnits(updated.id)};
                sendJson(res, 200, {ok: true, ...item, workspace: item});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        if (wsItemMatch && req.method === "DELETE") {
            const workspaceId = decodeURIComponent(wsItemMatch[1]);
            if (workspaceId === "default") {
                sendJson(res, 400, {error: "Cannot delete the default workspace"});
                return;
            }
            if (!getWorkspaceRecord(workspaceId)) {
                sendJson(res, 404, {error: `Workspace not found: ${workspaceId}`});
                return;
            }
            const rt = runtimes.get(workspaceId);
            if (rt) {
                rt.unsubscribeCollab();
                for (const stream of rt.collabStreams) {
                    if (!stream.writableEnded) stream.end();
                    activeStreams.delete(stream);
                }
                rt.collabStreams.clear();
                for (const subs of rt.presenceListeners.values()) {
                    for (const stream of subs) {
                        if (!stream.writableEnded) stream.end();
                        activeStreams.delete(stream);
                    }
                }
                rt.presenceListeners.clear();
                runtimes.delete(workspaceId);
            }
            deleteWorkspaceRecord(workspaceId);
            sendJson(res, 200, {ok: true, deleted: workspaceId});
            return;
        }

        // Resolve isolated WorkspaceRuntime (default or /api/w/:workspaceId/*)
        let runtime = defaultRuntime;
        if (tenantMatch) {
            const workspaceId = decodeURIComponent(tenantMatch[1]);
            if (!getWorkspaceRecord(workspaceId)) {
                sendJson(res, 404, {error: `Workspace not found: ${workspaceId}`});
                return;
            }
            runtime = getOrCreateRuntime(workspaceId);
        }

        const {store, sheets, collab, mcp, collabStreams, presenceRooms, presenceListeners} = runtime;

        // ── Workspace Audit Log Endpoint (/api/audit & /api/w/:workspaceId/audit) ──
        if (req.method === "GET" && effectivePath === "/api/audit") {
            const limitRaw = url.searchParams.get("limit");
            const limit = limitRaw !== null ? Number.parseInt(limitRaw, 10) || 100 : 100;
            sendJson(res, 200, {
                workspaceId: runtime.id,
                entries: listWorkspaceAudit(runtime.id, limit),
            });
            return;
        }

        // ── Workspace Units Listing Endpoint ─────────────────────
        if (req.method === "GET" && effectivePath === "/api/units") {
            const docs = store.listDocIds().filter(id => id !== "__workspace_meta__");
            const sheetIds = sheets.listSheetIds();
            const units = [
                ...docs.map(id => ({id, kind: inferUnitKindFromId(id)})),
                ...sheetIds.map(id => ({id, kind: "sheet"})),
            ];
            sendJson(res, 200, {
                workspaceId: runtime.id,
                docs,
                sheets: sheetIds,
                units,
            });
            return;
        }

        // ── Visual Preview SVG Endpoint (Docs, Sheets, Slides + Worktree) ──
        const previewMatch = /^\/api\/preview\/([^/]+?)(?:\.svg)?$/.exec(effectivePath);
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
        if (req.method === "GET" && effectivePath === "/api/worktrees") {
            sendJson(res, 200, {worktrees: mcp.listWorktrees()});
            return;
        }
        const wtActionMatch = /^\/api\/worktrees\/([^/]+)\/(merge|discard)$/.exec(effectivePath);
        if (wtActionMatch && req.method === "POST") {
            const wtId = decodeURIComponent(wtActionMatch[1]);
            const action = wtActionMatch[2];
            const force = url.searchParams.get("force") === "1" || url.searchParams.get("force") === "true";
            try {
                const result = action === "merge" ? mcp.mergeWorktree(wtId, {force}) : mcp.discardWorktree(wtId);
                if (action === "merge") {
                    recordWorkspaceAudit({
                        workspaceId: runtime.id,
                        actor: principal?.actor ?? "anonymous",
                        actorKind: "human",
                        action: "worktree.merged",
                        targetId: wtId,
                        detail: `Merged worktree ${wtId}`,
                        outcome: "allowed",
                    });
                }
                sendJson(res, 200, result);
            } catch (error) {
                const msg = error instanceof Error ? error.message : String(error);
                sendJson(res, msg.includes("conflict") ? 409 : 404, {error: msg});
            }
            return;
        }

        // ── Multi-Agent Coordination Endpoints (/api/collab/*) ───
        if (effectivePath === "/api/collab/stream" && req.method === "GET") {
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
        if (effectivePath === "/api/collab/state" && req.method === "GET") {
            sendJson(res, 200, collab.snapshot());
            return;
        }
        if (effectivePath === "/api/collab/leases/claim" && req.method === "POST") {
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
        if (effectivePath === "/api/collab/leases/release" && req.method === "POST") {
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
        if (effectivePath === "/api/collab/comments" && req.method === "POST") {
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
        const collabCmtAction = /^\/api\/collab\/comments\/([^/]+)\/(reply|resolve)$/.exec(effectivePath);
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
        const presenceStreamMatch = /^\/api\/presence\/([^/]+)\/stream$/.exec(effectivePath);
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
            res.write(`data: ${JSON.stringify({type: "peers", unitId, peers: listFreshPeers(runtime, unitId)})}\n\n`);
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

        const presenceMatch = /^\/api\/presence\/([^/]+)$/.exec(effectivePath);
        if (presenceMatch) {
            const unitId = decodeURIComponent(presenceMatch[1]);
            if (req.method === "GET") {
                sendJson(res, 200, {unitId, peers: listFreshPeers(runtime, unitId)});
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
                    broadcastPresenceRoom(runtime, unitId);
                    sendJson(res, 200, {ok: true, peers: listFreshPeers(runtime, unitId)});
                } catch (error) {
                    sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
                }
                return;
            }
        }

        // ── Atomic Form Submission Endpoint ───────────────────────
        const formSubmitMatch = /^\/api\/forms\/([^/]+)\/submit$/.exec(effectivePath);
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
        if (req.method === "POST" && effectivePath === "/api/mcp") {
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
                sendJson(res, 200, mcp.handle(rpc, {toolset, actor: principal?.actor}));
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
        const sheetMatch = /^\/api\/sheets\/([^/]+)\/(stream|ops)$/.exec(effectivePath);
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
        const match = /^\/api\/docs\/([^/]+)\/(stream|changes|ack|presence|leave)$/.exec(effectivePath);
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
        store: defaultRuntime.store,
        sheets: defaultRuntime.sheets,
        mcp: defaultRuntime.mcp,
        storage,
        sqlite: sqliteStore,
        url,
        close: () =>
            new Promise<void>((resolve, reject) => {
                for (const stream of activeStreams) {
                    if (!stream.writableEnded) stream.end();
                }
                activeStreams.clear();
                for (const rt of runtimes.values()) {
                    rt.unsubscribeCollab();
                }
                server.close(err => {
                    try {
                        sqliteStore?.close();
                    } catch (closeErr) {
                        if (!err) {
                            reject(closeErr);
                            return;
                        }
                    }
                    if (err) reject(err);
                    else resolve();
                });
            }),
    };
}
