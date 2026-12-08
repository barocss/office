import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import type {IncomingMessage, ServerResponse} from "node:http";
import path from "node:path";
import {Client, Doc} from "@barocss/doc-sync";
import type {EditOp, SparseCellPatch, StructuralSheetOp} from "@barocss/doc-sync";
import type {SharedMap} from "@barocss/doc-sync/data";
import type {Ack, Change, Presence, ServerEvent, Transport} from "@barocss/doc-sync/sync";
import {WORKSPACE_META_SCHEMA, migrateWorkspaceSnapshot} from "@barocss/office-schemas";
import type {
    OfficeUnitMeta,
    SerializedWorkspaceSnapshot,
    TeamspaceRecord,
    UnitClassification,
    WorkspaceAuditEntry,
    WorkspaceMember,
    WorkspaceMemberRole,
    WorkspacePolicy,
    WorkspaceProfile,
    WorkspaceTier,
} from "@barocss/office-schemas";
import {DEFAULT_MAX_BLOB_BYTES, LocalBlobStorageAdapter} from "./adapters/local-blob-store.ts";
import {
    buildPasswordResetMessage,
    buildVerifyEmailMessage,
    buildWorkspaceInviteMessage,
    createEmailAdapterFromEnv,
} from "./adapters/resend-mailer.ts";
import type {EmailAdapter} from "./adapters/resend-mailer.ts";
import {createBlobStorageFromEnv, S3BlobStorageAdapter} from "./adapters/s3-blob-store.ts";
import type {BlobStorageMode} from "./adapters/s3-blob-store.ts";
import type {
    AgentTokenRecord,
    AgentTokenRole,
    BlobStorageAdapter,
    MembershipRecord,
    ShareLinkRecord,
    UserRecord,
} from "./adapters/types.ts";
import {
    buildClearSessionCookie,
    buildSessionCookie,
    generateOpaqueToken,
    hashPassword,
    parseCookies,
    SESSION_COOKIE_NAME,
    sha256Hex,
    validateEmail,
    validatePassword,
    verifyPassword,
} from "./auth-service.ts";
import {OfficeMcpBridge} from "./mcp.ts";
import type {JsonRpcRequest} from "./mcp.ts";
import {ServerAuthGuard} from "./auth.ts";
import type {AuthPrincipal, AuthRole, ScopedAgentToken} from "./auth.ts";
import {DurableCollabStore} from "./collab-store.ts";
import {
    buildWorkspaceCheckoutUrl,
    currentBillingPeriodYm,
    normalizeBillingWebhookEvent,
    parseBillingConfigFromEnv,
    PLAN_QUOTAS,
    planForWorkspaceTier,
    resolvePlanQuotas,
    verifyLemonSqueezyWebhookSignature,
    verifyPolarWebhookSignature,
} from "./billing.ts";
import type {BillingConfig, BillingPlanId} from "./billing.ts";
import {
    isOAuthProviderName,
    OAuthService,
    parseOAuthConfigFromEnv,
} from "./oauth-service.ts";
import type {OAuthConfig} from "./oauth-service.ts";
import {
    applySecurityHeaders,
    checkRequestOriginAllowed,
    isStateMutatingMethod,
    parseAllowedOrigins,
    resolveClientIp,
    resolveRequestProtocol,
    setRateLimitHeaders,
    SlidingWindowRateLimiter,
} from "./security.ts";
import {
    buildShareOgCardSvg,
    buildStandaloneShareHtml,
    injectOpenGraphMeta,
} from "./share-og.ts";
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

export type AuthMode = "auto" | "accounts" | "none";

export interface OfficeServerOptions {
    dataDir?: string | null;
    staticDir?: string | null;
    host?: string;
    port?: number;
    /** Persistence engine: `"json"` (default) or `"sqlite"` (Node built-in `node:sqlite`). */
    storage?: StorageMode;
    /** Account/session auth mode: `"auto"` (default), `"accounts"`, or `"none"`. */
    authMode?: AuthMode;
    /** Allow public self-registration when users already exist (default `true`, reads `OFFICE_ALLOW_SIGNUP !== "0"`). */
    allowSignup?: boolean;
    /** Set `Secure` attribute on session cookies (default `false`, reads `COOKIE_SECURE === "1"`). */
    cookieSecure?: boolean;
    /** Optional Bearer/x-api-key admin secret (also reads `OFFICE_API_KEY` env var). */
    apiKey?: string | null;
    /** Optional per-agent scoped tokens (also reads `OFFICE_AGENT_TOKENS` env var). */
    agentTokens?: ScopedAgentToken[];
    /** Optional custom binary blob storage adapter (defaults to `BLOB_STORAGE=local|s3|r2` env or `LocalBlobStorageAdapter`). */
    blobStore?: BlobStorageAdapter;
    /** Optional explicit blob storage mode override when reading env config. */
    blobStorageMode?: BlobStorageMode;
    /** Optional transactional email adapter (defaults to Resend when `RESEND_API_KEY` is set, else console fallback). */
    mailer?: EmailAdapter;
    /** Optional Google / GitHub OAuth 2.0 configuration (defaults to `OAUTH_GOOGLE_*` / `OAUTH_GITHUB_*` env vars). */
    oauth?: OAuthConfig;
    /** Optional Polar.sh / Lemon Squeezy MoR billing & quota configuration. */
    billing?: BillingConfig;
    /** Trust reverse-proxy headers (`fly-client-ip`, `cf-connecting-ip`, `x-forwarded-for`, `x-forwarded-proto`). Default reads `TRUST_PROXY === "1"`. */
    trustProxy?: boolean;
    /** Explicit allowed CORS origins (comma-separated string or array; reads `CORS_ALLOWED_ORIGINS`). Empty means permissive dev mode. */
    corsAllowedOrigins?: string | string[];
    /** Per-IP and per-token sliding-window rate limiter configuration for `/api/auth/*` and `/api/mcp`. */
    rateLimits?: {
        enabled?: boolean;
        windowMs?: number;
        authMaxPerMinute?: number;
        mcpMaxPerMinute?: number;
    };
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
    readonly blobStorage: BlobStorageMode;
    readonly sqlite: SqliteWorkspaceStore | null;
    readonly blobs: BlobStorageAdapter;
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
    readonly importIdempotency: Map<string, unknown>;
    readonly unsubscribeCollab: () => void;
}

type ResolvedActor =
    | {
          kind: "user";
          user: UserRecord;
          membership: MembershipRecord | null;
          actor: string;
          role: WorkspaceMemberRole | null;
      }
    | {
          kind: "agent_token";
          agentToken: AgentTokenRecord;
          actor: string;
          role: AgentTokenRole;
          toolset?: string;
      }
    | {
          kind: "legacy";
          principal: AuthPrincipal;
          actor: string;
          role: AuthRole;
          toolset?: string;
      };

const MAX_BODY_BYTES = 1_048_576;
const SESSION_MAX_AGE_SECONDS = 30 * 24 * 60 * 60;
const INVITATION_TTL_MS = 7 * 24 * 60 * 60 * 1000;
const VALID_WORKSPACE_ID = /^[a-zA-Z0-9][a-zA-Z0-9_-]{0,63}$/;

function isValidMemberRole(value: unknown): value is WorkspaceMemberRole {
    return value === "owner" || value === "admin" || value === "editor" || value === "viewer";
}

function isValidAgentTokenRole(value: unknown): value is AgentTokenRole {
    return value === "admin" || value === "editor" || value === "viewer";
}

function setCors(
    res: ServerResponse,
    req?: IncomingMessage,
    options?: {allowedOrigins?: readonly string[]; trustProxy?: boolean; cookieSecure?: boolean},
): void {
    const allowedOrigins = options?.allowedOrigins ?? [];
    const trustProxy = options?.trustProxy ?? false;
    const isHttps =
        Boolean(options?.cookieSecure) || (req ? resolveRequestProtocol(req, trustProxy) === "https" : false);
    applySecurityHeaders(res, {isHttps});

    const origin =
        typeof req?.headers.origin === "string" && req.headers.origin.trim()
            ? req.headers.origin.trim()
            : null;
    if (origin) {
        const originCheck = req
            ? checkRequestOriginAllowed(req, allowedOrigins, trustProxy)
            : {ok: true as const};
        if (originCheck.ok) {
            res.setHeader("access-control-allow-origin", origin);
            res.setHeader("access-control-allow-credentials", "true");
        }
        res.setHeader("vary", "Origin");
    } else if (allowedOrigins.length === 0) {
        res.setHeader("access-control-allow-origin", "*");
    }
    res.setHeader("access-control-allow-methods", "GET, POST, PUT, PATCH, DELETE, OPTIONS");
    res.setHeader(
        "access-control-allow-headers",
        "content-type, authorization, x-api-key, x-mcp-toolset, x-doc-sync-protocol, x-doc-sync-epoch, x-doc-sync-schema, x-filename",
    );
    res.setHeader(
        "access-control-expose-headers",
        "x-ratelimit-limit, x-ratelimit-remaining, x-ratelimit-reset, retry-after",
    );
}

function sendJson(
    res: ServerResponse,
    status: number,
    payload: unknown,
    extraHeaders?: Record<string, string | string[]>,
): void {
    if (!res.hasHeader("x-content-type-options")) {
        setCors(res);
    }
    res.writeHead(status, {"content-type": "application/json; charset=utf-8", ...(extraHeaders ?? {})});
    res.end(JSON.stringify(payload));
}

class PayloadTooLargeError extends Error {
    constructor(maxBytes: number) {
        super(`Request body exceeds maximum size (${maxBytes} bytes)`);
        this.name = "PayloadTooLargeError";
    }
}

async function readRawBody(req: IncomingMessage, maxBytes = MAX_BODY_BYTES): Promise<Buffer> {
    const chunks: Buffer[] = [];
    let total = 0;
    for await (const chunk of req) {
        const buf = typeof chunk === "string" ? Buffer.from(chunk) : chunk;
        total += buf.length;
        if (total > maxBytes) throw new PayloadTooLargeError(maxBytes);
        chunks.push(buf);
    }
    return Buffer.concat(chunks);
}

async function readJsonBody<T>(req: IncomingMessage): Promise<T> {
    const raw = await readRawBody(req, MAX_BODY_BYTES);
    return JSON.parse(raw.toString("utf8")) as T;
}

function extractMcpTargetUnitIds(rpc: JsonRpcRequest): string[] {
    const method = rpc.method;
    const params = rpc.params;
    if (!method || !params || typeof params !== "object") return [];
    if (method === "resources/read") {
        const uri = String(params.uri ?? "");
        if (uri.startsWith("office://unit/")) {
            return [decodeURIComponent(uri.slice("office://unit/".length))];
        }
        if (uri.startsWith("office://bases/")) {
            return [decodeURIComponent(uri.slice("office://bases/".length))];
        }
        if (uri.startsWith("office://spec/")) {
            const tail = uri.slice("office://spec/".length);
            return [
                tail.endsWith("/markdown")
                    ? decodeURIComponent(tail.slice(0, -"/markdown".length))
                    : decodeURIComponent(tail),
            ];
        }
        return [];
    }
    if (method === "tools/call") {
        const name = String(params.name ?? "");
        let args = (params.arguments ?? {}) as Record<string, unknown>;
        if (name === "office_invoke" && args.arguments && typeof args.arguments === "object") {
            args = args.arguments as Record<string, unknown>;
        }
        const candidates = [
            args.unitId,
            args.specUnitId,
            args.sheetUnitId,
            args.dbUnitId,
            args.targetUnitId,
            args.docUnitId,
            args.slideUnitId,
            args.boardUnitId,
        ];
        const out: string[] = [];
        for (const raw of candidates) {
            if (typeof raw === "string" && raw.trim()) {
                out.push(raw.trim());
            }
        }
        return out;
    }
    return [];
}

function inferUnitKindFromId(unitId: string): string {
    if (unitId.startsWith("slide-")) return "slide";
    if (unitId.startsWith("board-")) return "board";
    if (unitId.startsWith("form-")) return "form";
    if (unitId.startsWith("db-") || unitId.startsWith("database-")) return "database";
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
    const rawAuthMode = (options.authMode ?? process.env.OFFICE_AUTH_MODE ?? "auto").trim().toLowerCase();
    const authMode: AuthMode =
        rawAuthMode === "accounts" || rawAuthMode === "none" ? rawAuthMode : "auto";
    const allowSignup =
        options.allowSignup !== undefined ? options.allowSignup : process.env.OFFICE_ALLOW_SIGNUP !== "0";
    const cookieSecure =
        options.cookieSecure !== undefined ? options.cookieSecure : process.env.COOKIE_SECURE === "1";
    const trustProxy =
        options.trustProxy !== undefined ? options.trustProxy : process.env.TRUST_PROXY === "1";
    const allowedOrigins = parseAllowedOrigins(
        options.corsAllowedOrigins !== undefined
            ? options.corsAllowedOrigins
            : process.env.CORS_ALLOWED_ORIGINS,
    );
    const rateLimitsEnabled =
        options.rateLimits?.enabled !== undefined
            ? options.rateLimits.enabled
            : process.env.RATE_LIMIT_DISABLED !== "1";
    const rateLimitWindowMs = options.rateLimits?.windowMs ?? 60_000;
    const authMaxPerMinute =
        options.rateLimits?.authMaxPerMinute ??
        (Number(process.env.RATE_LIMIT_AUTH_PER_MIN) || 30);
    const mcpMaxPerMinute =
        options.rateLimits?.mcpMaxPerMinute ??
        (Number(process.env.RATE_LIMIT_MCP_PER_MIN) || 120);
    const authRateLimiter = new SlidingWindowRateLimiter({
        maxRequests: authMaxPerMinute,
        windowMs: rateLimitWindowMs,
    });
    const mcpRateLimiter = new SlidingWindowRateLimiter({
        maxRequests: mcpMaxPerMinute,
        windowMs: rateLimitWindowMs,
    });
    const sqliteStore = storage === "sqlite" ? new SqliteWorkspaceStore(dataDir) : null;
    const resolvedBlob = options.blobStore
        ? {
              adapter: options.blobStore,
              mode:
                  options.blobStorageMode ??
                  (options.blobStore instanceof S3BlobStorageAdapter
                      ? options.blobStore.provider
                      : ("local" as BlobStorageMode)),
          }
        : createBlobStorageFromEnv(
              dataDir,
              options.blobStorageMode
                  ? {...process.env, BLOB_STORAGE: options.blobStorageMode}
                  : process.env,
          );
    const blobStore: BlobStorageAdapter = resolvedBlob.adapter;
    const blobStorage: BlobStorageMode = resolvedBlob.mode;
    const mailer: EmailAdapter = options.mailer ?? createEmailAdapterFromEnv(process.env);
    const oauthService = new OAuthService(options.oauth ?? parseOAuthConfigFromEnv(process.env));
    const billingConfig: BillingConfig = options.billing ?? parseBillingConfigFromEnv(process.env);
    const jsonSubscriptions = new Map<
        string,
        {
            workspaceId: string;
            provider: "polar" | "lemonsqueezy" | "none";
            plan: BillingPlanId;
            status: "active" | "trialing" | "past_due" | "canceled";
            customerId?: string | null;
            subscriptionId?: string | null;
            seats?: number | null;
            currentPeriodEnd?: string | null;
            updatedAt: string;
        }
    >();
    const jsonMonthlyUsage = new Map<string, {mcpCalls: number; blobBytes: number}>();
    const auth = new ServerAuthGuard({apiKey: options.apiKey, agentTokens: options.agentTokens});
    const activeStreams = new Set<ServerResponse>();

    const isAccountsActive = (): boolean =>
        Boolean(sqliteStore && (authMode === "accounts" || (authMode === "auto" && sqliteStore.countUsers() > 0)));
    const isSetupRequired = (): boolean =>
        Boolean(sqliteStore && sqliteStore.countUsers() === 0 && authMode === "accounts");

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
    const jsonShareLinks = new Map<string, ShareLinkRecord>();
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
            importIdempotency: new Map(),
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

    const createShareLinkRecord = (input: {
        workspaceId: string;
        unitId: string;
        title: string;
        kind: string;
        createdBy: string;
        expiresAt?: string | null;
    }): ShareLinkRecord => {
        const token = `sh_${crypto.randomBytes(14).toString("base64url")}`;
        if (sqliteStore) {
            return sqliteStore.createShareLink({...input, token});
        }
        const record: ShareLinkRecord = {
            id: `shr-${crypto.randomUUID().slice(0, 12)}`,
            token,
            workspaceId: input.workspaceId,
            unitId: input.unitId,
            title: input.title.trim() || input.unitId,
            kind: input.kind.trim() || "doc",
            createdBy: input.createdBy,
            expiresAt: input.expiresAt ?? null,
            revokedAt: null,
            viewCount: 0,
            createdAt: new Date().toISOString(),
        };
        jsonShareLinks.set(record.token, record);
        return record;
    };

    const listShareLinkRecords = (workspaceId: string, unitId?: string): ShareLinkRecord[] => {
        if (sqliteStore) {
            return sqliteStore.listShareLinks(workspaceId, unitId);
        }
        return Array.from(jsonShareLinks.values())
            .filter(item => item.workspaceId === workspaceId && (!unitId || item.unitId === unitId))
            .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
    };

    const findShareLinkByToken = (token: string): ShareLinkRecord | null => {
        if (sqliteStore) {
            return sqliteStore.findShareLinkByToken(token);
        }
        return jsonShareLinks.get(token) ?? null;
    };

    const revokeShareLinkRecord = (workspaceId: string, shareId: string): boolean => {
        if (sqliteStore) {
            return sqliteStore.revokeShareLink(workspaceId, shareId);
        }
        for (const item of jsonShareLinks.values()) {
            if (item.workspaceId === workspaceId && item.id === shareId && !item.revokedAt) {
                item.revokedAt = new Date().toISOString();
                return true;
            }
        }
        return false;
    };

    const incrementShareViews = (share: ShareLinkRecord): number => {
        if (sqliteStore) {
            sqliteStore.incrementShareViewCount(share.id);
            return share.viewCount + 1;
        }
        share.viewCount += 1;
        return share.viewCount;
    };

    const resolvePublicShare = (
        token: string,
    ):
        | {status: 200; share: ShareLinkRecord; workspace: WorkspaceRecord; runtime: WorkspaceRuntime}
        | {status: 403 | 404 | 410; error: string} => {
        const share = findShareLinkByToken(token);
        if (!share || share.revokedAt) {
            return {status: 404, error: "Share link not found or has been revoked"};
        }
        if (share.expiresAt) {
            const expMs = Date.parse(share.expiresAt);
            if (Number.isFinite(expMs) && expMs <= Date.now()) {
                return {status: 410, error: "Share link has expired"};
            }
        }
        const workspace = getWorkspaceRecord(share.workspaceId);
        if (!workspace) {
            return {status: 404, error: "Workspace not found"};
        }
        if (!workspace.profile.policy.allowExternalShare) {
            return {status: 403, error: "External sharing is disabled by workspace policy"};
        }
        return {
            status: 200,
            share,
            workspace,
            runtime: getOrCreateRuntime(workspace.id),
        };
    };

    const resolvePublicOrigin = (req: IncomingMessage): string => {
        const proto = resolveRequestProtocol(req, trustProxy);
        const host =
            (typeof req.headers["x-forwarded-host"] === "string" && trustProxy
                ? req.headers["x-forwarded-host"].split(",")[0]?.trim()
                : undefined) ??
            (typeof req.headers.host === "string" ? req.headers.host.trim() : "127.0.0.1");
        return `${proto}://${host}`;
    };

    const getWorkspaceBillingSnapshot = (workspaceId: string) => {
        const ws = getWorkspaceRecord(workspaceId);
        const periodYm = currentBillingPeriodYm();
        const storedSub = sqliteStore
            ? sqliteStore.getWorkspaceSubscription(workspaceId)
            : (jsonSubscriptions.get(workspaceId) ?? null);
        const derivedPlan: BillingPlanId = storedSub
            ? storedSub.status === "canceled"
                ? "free"
                : storedSub.plan
            : planForWorkspaceTier(ws?.tier ?? "personal");
        const subscription = storedSub ?? {
            workspaceId,
            provider: billingConfig.provider,
            plan: derivedPlan,
            status: "active" as const,
            customerId: null,
            subscriptionId: null,
            seats: null,
            currentPeriodEnd: null,
            updatedAt: ws?.createdAt ?? new Date().toISOString(),
        };
        const limits = resolvePlanQuotas(derivedPlan, billingConfig.quotaOverrides);
        if (subscription.seats && subscription.seats > limits.maxSeats) {
            limits.maxSeats = subscription.seats;
        }
        const usageRec = sqliteStore
            ? sqliteStore.getWorkspaceMonthlyUsage(workspaceId, periodYm)
            : {
                  workspaceId,
                  periodYm,
                  mcpCalls: jsonMonthlyUsage.get(`${workspaceId}:${periodYm}`)?.mcpCalls ?? 0,
                  blobBytes: jsonMonthlyUsage.get(`${workspaceId}:${periodYm}`)?.blobBytes ?? 0,
                  updatedAt: new Date().toISOString(),
              };
        const unitCount = countWorkspaceUnits(workspaceId);
        const memberCount = sqliteStore
            ? Math.max(1, sqliteStore.listMemberships(workspaceId).length)
            : Math.max(1, ws?.profile.members.length ?? 1);
        return {
            provider: billingConfig.provider,
            enforceQuotas: billingConfig.enforceQuotas,
            subscription,
            limits,
            plans: [PLAN_QUOTAS.free, PLAN_QUOTAS.pro, PLAN_QUOTAS.business],
            usage: {
                periodYm,
                unitCount,
                memberCount,
                blobBytes: usageRec.blobBytes,
                mcpCalls: usageRec.mcpCalls,
            },
            checkoutUrls: {
                pro: buildWorkspaceCheckoutUrl(billingConfig.checkoutProUrl, billingConfig.provider, workspaceId),
                business: buildWorkspaceCheckoutUrl(
                    billingConfig.checkoutBusinessUrl,
                    billingConfig.provider,
                    workspaceId,
                ),
            },
            portalUrl: billingConfig.portalUrl ?? null,
        };
    };

    const recordWorkspaceUsageDelta = (
        workspaceId: string,
        deltas: {mcpCallsDelta?: number; blobBytesDelta?: number},
    ) => {
        const periodYm = currentBillingPeriodYm();
        if (sqliteStore) {
            return sqliteStore.incrementWorkspaceUsage(workspaceId, periodYm, deltas);
        }
        const key = `${workspaceId}:${periodYm}`;
        const prev = jsonMonthlyUsage.get(key) ?? {mcpCalls: 0, blobBytes: 0};
        const next = {
            mcpCalls: Math.max(0, prev.mcpCalls + Math.trunc(deltas.mcpCallsDelta ?? 0)),
            blobBytes: Math.max(0, prev.blobBytes + Math.trunc(deltas.blobBytesDelta ?? 0)),
        };
        jsonMonthlyUsage.set(key, next);
        return {workspaceId, periodYm, ...next, updatedAt: new Date().toISOString()};
    };

    const listUserWorkspacesWithCounts = (userId: string) => {
        if (!sqliteStore) return [];
        return sqliteStore.listWorkspacesForUser(userId).map(ws => ({
            ...ws,
            unitCount: countWorkspaceUnits(ws.id),
        }));
    };

    const disposeWorkspaceRuntime = (workspaceId: string) => {
        const rt = runtimes.get(workspaceId);
        if (!rt) return;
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
    };

    const issueSessionCookie = (req: IncomingMessage, userId: string): string => {
        if (!sqliteStore) {
            throw new Error("SQLite storage is required for sessions");
        }
        const {raw: sessionToken, hash: sessionHash} = generateOpaqueToken("bo_sess_", 32);
        const expiresAt = new Date(Date.now() + SESSION_MAX_AGE_SECONDS * 1000).toISOString();
        const clientIp = resolveClientIp(req, trustProxy);
        const isSecure = cookieSecure || resolveRequestProtocol(req, trustProxy) === "https";
        sqliteStore.createSession({
            tokenHash: sessionHash,
            userId,
            expiresAt,
            ip: clientIp,
            userAgent: typeof req.headers["user-agent"] === "string" ? req.headers["user-agent"] : undefined,
        });
        return buildSessionCookie(sessionToken, {
            maxAgeSeconds: SESSION_MAX_AGE_SECONDS,
            secure: isSecure,
        });
    };

    const resolveRequestActor = (
        req: IncomingMessage,
        url: URL,
        targetWorkspaceId?: string,
    ): ResolvedActor | null => {
        // 1) Session cookie (barocss_session)
        if (sqliteStore) {
            const cookies = parseCookies(req.headers.cookie);
            const rawSession = cookies[SESSION_COOKIE_NAME];
            if (rawSession) {
                const sessionData = sqliteStore.getSessionWithUser(sha256Hex(rawSession));
                if (sessionData) {
                    const membership = targetWorkspaceId
                        ? sqliteStore.getMembership(targetWorkspaceId, sessionData.user.id)
                        : null;
                    return {
                        kind: "user",
                        user: sessionData.user,
                        membership,
                        actor: sessionData.user.email,
                        role: membership?.role ?? null,
                    };
                }
            }
        }

        // 2) DB-backed scoped AI agent token (Authorization: Bearer bo_live_... / x-api-key / ?token)
        const rawToken = auth.extractToken(req, url);
        if (rawToken && sqliteStore) {
            const agentToken = sqliteStore.verifyAgentToken(sha256Hex(rawToken));
            if (agentToken) {
                return {
                    kind: "agent_token",
                    agentToken,
                    actor: agentToken.actor,
                    role: agentToken.role,
                    toolset: agentToken.toolset,
                };
            }
        }

        // 3) Legacy ServerAuthGuard (OFFICE_API_KEY / OFFICE_AGENT_TOKENS)
        if (auth.enabled) {
            const principal = auth.authenticate(req, url);
            if (principal) {
                return {
                    kind: "legacy",
                    principal,
                    actor: principal.actor,
                    role: principal.role,
                    toolset: principal.toolset,
                };
            }
            return null;
        }

        // Unauthenticated fallback only allowed when account enforcement is inactive
        if (!isAccountsActive()) {
            return {
                kind: "legacy",
                principal: {actor: "anonymous", role: "admin"},
                actor: "anonymous",
                role: "admin",
            };
        }
        return null;
    };

    const isWorkspaceAdmin = (actor: ResolvedActor): boolean => {
        if (actor.kind === "user") {
            return actor.membership?.role === "owner" || actor.membership?.role === "admin";
        }
        if (actor.kind === "agent_token") {
            return actor.agentToken.role === "admin";
        }
        return actor.role === "admin";
    };

    const canMutateWorkspace = (actor: ResolvedActor): boolean => {
        if (actor.kind === "user") {
            const role = actor.membership?.role;
            return role === "owner" || role === "admin" || role === "editor";
        }
        if (actor.kind === "agent_token") {
            return actor.agentToken.role === "admin" || actor.agentToken.role === "editor";
        }
        return actor.role === "admin" || actor.role === "editor";
    };

    const checkRestrictedUnitAccess = (
        runtime: WorkspaceRuntime,
        actor: ResolvedActor,
        unitId: string,
        requiresWrite: boolean,
    ): boolean => {
        if (!isAccountsActive() || !sqliteStore) return true;
        if (actor.kind !== "user") return true;
        if (!unitId || unitId === "__workspace_meta__") return true;
        const role = actor.membership?.role;
        if (role === "owner" || role === "admin") return true;
        const classification = readUnitClassification(runtime.store, unitId);
        if (classification !== "restricted") return true;
        const acl = sqliteStore.getUnitAcl(runtime.id, unitId, actor.user.id);
        if (!acl) return false;
        if (requiresWrite && acl.permission !== "write") return false;
        return true;
    };

    const enforceAuthRateLimit = (req: IncomingMessage, res: ServerResponse): boolean => {
        if (!rateLimitsEnabled) return true;
        const ip = resolveClientIp(req, trustProxy);
        const decision = authRateLimiter.consume(`auth:${ip}`);
        setRateLimitHeaders(res, decision);
        if (!decision.allowed) {
            sendJson(res, 429, {
                error: "Too many authentication requests. Please retry later.",
                retryAfterSeconds: decision.retryAfterSeconds,
            });
            return false;
        }
        return true;
    };

    const startedAtMs = Date.now();
    const server = http.createServer(async (req, res) => {
        setCors(res, req, {allowedOrigins, trustProxy, cookieSecure});
        if (req.method === "OPTIONS") {
            const originCheck = checkRequestOriginAllowed(req, allowedOrigins, trustProxy);
            if (!originCheck.ok) {
                sendJson(res, 403, {error: "Forbidden: Origin not allowed by CORS policy"});
                return;
            }
            res.writeHead(204);
            res.end();
            return;
        }

        const url = new URL(req.url ?? "/", "http://127.0.0.1");
        if (url.pathname.startsWith("/api/") && isStateMutatingMethod(req.method)) {
            const originCheck = checkRequestOriginAllowed(req, allowedOrigins, trustProxy);
            if (!originCheck.ok) {
                sendJson(res, 403, {error: "Forbidden: Origin not allowed by CORS policy"});
                return;
            }
        }
        const accountsActive = isAccountsActive();

        if (req.method === "GET" && url.pathname === "/api/health") {
            sendJson(res, 200, {
                ok: true,
                storage,
                blobStorage,
                emailProvider: mailer.provider,
                oauthProviders: oauthService.listEnabledProviders(),
                authMode,
                accountsActive,
                authEnabled: auth.enabled || accountsActive,
                trustProxy,
                corsRestricted: allowedOrigins.length > 0,
                uptimeSeconds: Math.max(0, Math.floor((Date.now() - startedAtMs) / 1000)),
                docs: defaultRuntime.store.listDocIds(),
                sheets: defaultRuntime.sheets.listSheetIds(),
                mcp: "/api/mcp",
            });
            return;
        }

        // ── Authentication Endpoints (/api/auth/*) ────────────────
        if (req.method === "GET" && url.pathname === "/api/auth/me") {
            if (!sqliteStore) {
                sendJson(res, 200, {
                    authMode,
                    accountsActive: false,
                    setupRequired: false,
                    allowSignup,
                    oauthProviders: oauthService.listEnabledProviders(),
                    emailProvider: mailer.provider,
                    authenticated: false,
                    user: null,
                    workspaces: [],
                });
                return;
            }
            const cookies = parseCookies(req.headers.cookie);
            const rawSession = cookies[SESSION_COOKIE_NAME];
            const sessionData = rawSession ? sqliteStore.getSessionWithUser(sha256Hex(rawSession)) : null;
            const sessionUser = sessionData?.user ?? null;
            sendJson(res, 200, {
                authMode,
                accountsActive,
                setupRequired: isSetupRequired(),
                allowSignup,
                oauthProviders: oauthService.listEnabledProviders(),
                emailProvider: mailer.provider,
                authenticated: Boolean(sessionUser),
                user: sessionUser,
                workspaces: sessionUser ? listUserWorkspacesWithCounts(sessionUser.id) : [],
            });
            return;
        }

        // ── OAuth 2.0 Sign-In (/api/auth/oauth/:provider & callback) ──
        const oauthStartMatch = /^\/api\/auth\/oauth\/([^/]+)$/.exec(url.pathname);
        if (oauthStartMatch && req.method === "GET") {
            const rawProvider = decodeURIComponent(oauthStartMatch[1]).toLowerCase();
            if (!isOAuthProviderName(rawProvider)) {
                sendJson(res, 404, {error: `Unsupported OAuth provider: ${rawProvider}`});
                return;
            }
            if (!sqliteStore) {
                sendJson(res, 501, {error: "OAuth authentication requires SQLite storage (--storage sqlite)"});
                return;
            }
            if (!oauthService.getProviderConfig(rawProvider)) {
                sendJson(res, 501, {error: `OAuth provider "${rawProvider}" is not configured on this server`});
                return;
            }
            const origin = resolvePublicOrigin(req);
            const inviteToken = url.searchParams.get("invite") ?? undefined;
            const redirectTo = url.searchParams.get("redirect") ?? "/workspace";
            const {authorizeUrl} = oauthService.createAuthorizationRedirect({
                provider: rawProvider,
                requestOrigin: origin,
                inviteToken,
                redirectTo,
            });
            res.writeHead(302, {location: authorizeUrl, "cache-control": "no-store"});
            res.end();
            return;
        }

        const oauthCallbackMatch = /^\/api\/auth\/oauth\/([^/]+)\/callback$/.exec(url.pathname);
        if (oauthCallbackMatch && req.method === "GET") {
            if (!enforceAuthRateLimit(req, res)) return;
            const rawProvider = decodeURIComponent(oauthCallbackMatch[1]).toLowerCase();
            if (!isOAuthProviderName(rawProvider)) {
                sendJson(res, 404, {error: `Unsupported OAuth provider: ${rawProvider}`});
                return;
            }
            if (!sqliteStore) {
                sendJson(res, 501, {error: "OAuth authentication requires SQLite storage (--storage sqlite)"});
                return;
            }
            const code = url.searchParams.get("code") ?? "";
            const state = url.searchParams.get("state") ?? "";
            if (!code || !state) {
                sendJson(res, 400, {error: "Missing OAuth code or state parameter"});
                return;
            }
            const pendingState = oauthService.consumeState(state, rawProvider);
            if (!pendingState) {
                sendJson(res, 400, {error: "Invalid or expired OAuth state"});
                return;
            }
            try {
                const origin = resolvePublicOrigin(req);
                const profile = await oauthService.exchangeCodeForProfile({
                    provider: rawProvider,
                    code,
                    requestOrigin: origin,
                });

                let user: UserRecord | null = null;
                const existingIdentity = sqliteStore.findAuthIdentity(profile.provider, profile.providerSub);
                if (existingIdentity) {
                    user = sqliteStore.findUserById(existingIdentity.userId);
                }
                if (!user) {
                    const existingByEmail = sqliteStore.findUserByEmail(profile.email);
                    if (existingByEmail) {
                        const {passwordHash: _ph, ...u} = existingByEmail;
                        user = u;
                        sqliteStore.linkAuthIdentity(user.id, profile.provider, profile.providerSub);
                    }
                }
                if (!user) {
                    const isFirstUser = sqliteStore.countUsers() === 0;
                    if (!isFirstUser && !allowSignup && !pendingState.inviteToken) {
                        sendJson(res, 403, {error: "Signups are disabled; an invitation token is required."});
                        return;
                    }
                    const randomSecret = crypto.randomBytes(32).toString("hex");
                    user = sqliteStore.createUser({
                        email: profile.email,
                        name: profile.name,
                        passwordHash: hashPassword(randomSecret),
                    });
                    sqliteStore.linkAuthIdentity(user.id, profile.provider, profile.providerSub);
                    const personalWsId = `ws-personal-${user.id.slice(-6)}`;
                    sqliteStore.ensureWorkspace(personalWsId, `${user.name}의 개인 공간`, {tier: "personal"});
                    sqliteStore.upsertMembership({
                        workspaceId: personalWsId,
                        userId: user.id,
                        role: "owner",
                    });
                    if (isFirstUser && sqliteStore.getWorkspace("default")) {
                        sqliteStore.upsertMembership({
                            workspaceId: "default",
                            userId: user.id,
                            role: "owner",
                        });
                    }
                }
                if (profile.emailVerified && !user.emailVerifiedAt) {
                    sqliteStore.markUserEmailVerified(user.id);
                }
                if (pendingState.inviteToken) {
                    sqliteStore.acceptInvitation(sha256Hex(pendingState.inviteToken), user.id);
                }

                const cookie = issueSessionCookie(req, user.id);
                const safeRedirect =
                    pendingState.redirectTo && pendingState.redirectTo.startsWith("/") && !pendingState.redirectTo.startsWith("//")
                        ? pendingState.redirectTo
                        : "/workspace";
                res.writeHead(302, {
                    location: safeRedirect,
                    "set-cookie": cookie,
                    "cache-control": "no-store",
                });
                res.end();
            } catch (error) {
                sendJson(res, 401, {
                    error: error instanceof Error ? error.message : "OAuth sign-in failed",
                });
            }
            return;
        }

        // ── Email Verification & Password Reset Endpoints ─────────
        if (req.method === "POST" && url.pathname === "/api/auth/verify-email/request") {
            if (!enforceAuthRateLimit(req, res)) return;
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Email verification requires SQLite storage (--storage sqlite)"});
                return;
            }
            const actor = resolveRequestActor(req, url);
            if (!actor || actor.kind !== "user") {
                sendJson(res, 401, {error: "Unauthorized: sign in to request email verification"});
                return;
            }
            const {raw, hash} = generateOpaqueToken("bo_ver_", 24);
            const expiresAt = new Date(Date.now() + 24 * 3_600_000).toISOString();
            sqliteStore.createAuthToken({
                tokenHash: hash,
                userId: actor.user.id,
                kind: "email_verify",
                expiresAt,
            });
            const origin = resolvePublicOrigin(req);
            const verifyUrl = `${origin}/app?verify_token=${encodeURIComponent(raw)}`;
            const mailRes = await mailer.send(
                buildVerifyEmailMessage({
                    to: actor.user.email,
                    userName: actor.user.name,
                    verifyUrl,
                }),
            );
            sendJson(res, 200, {ok: true, provider: mailRes.provider, messageId: mailRes.id});
            return;
        }

        if (req.method === "POST" && url.pathname === "/api/auth/verify-email/confirm") {
            if (!enforceAuthRateLimit(req, res)) return;
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Email verification requires SQLite storage (--storage sqlite)"});
                return;
            }
            try {
                const body = await readJsonBody<{token?: string}>(req);
                const rawToken = typeof body?.token === "string" ? body.token.trim() : "";
                if (!rawToken) {
                    sendJson(res, 400, {error: "Verification token is required"});
                    return;
                }
                const consumed = sqliteStore.consumeAuthToken(sha256Hex(rawToken), "email_verify");
                if (!consumed) {
                    sendJson(res, 400, {error: "Verification token is invalid or expired"});
                    return;
                }
                sqliteStore.markUserEmailVerified(consumed.userId);
                const user = sqliteStore.findUserById(consumed.userId);
                sendJson(res, 200, {ok: true, user});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }

        if (req.method === "POST" && url.pathname === "/api/auth/password-reset/request") {
            if (!enforceAuthRateLimit(req, res)) return;
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Password reset requires SQLite storage (--storage sqlite)"});
                return;
            }
            try {
                const body = await readJsonBody<{email?: string}>(req);
                const email = validateEmail(body?.email ?? "");
                if (!email) {
                    sendJson(res, 400, {error: "Valid email address is required"});
                    return;
                }
                const found = sqliteStore.findUserByEmail(email);
                if (found) {
                    const {raw, hash} = generateOpaqueToken("bo_rst_", 24);
                    const expiresAt = new Date(Date.now() + 3_600_000).toISOString();
                    sqliteStore.createAuthToken({
                        tokenHash: hash,
                        userId: found.id,
                        kind: "password_reset",
                        expiresAt,
                    });
                    const origin = resolvePublicOrigin(req);
                    const resetUrl = `${origin}/app?reset_token=${encodeURIComponent(raw)}`;
                    await mailer.send(
                        buildPasswordResetMessage({
                            to: found.email,
                            userName: found.name,
                            resetUrl,
                        }),
                    );
                }
                // Always return 200 to prevent account email enumeration
                sendJson(res, 200, {
                    ok: true,
                    provider: mailer.provider,
                    message: "If an account exists for that email, a password reset link has been sent.",
                });
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }

        if (req.method === "POST" && url.pathname === "/api/auth/password-reset/confirm") {
            if (!enforceAuthRateLimit(req, res)) return;
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Password reset requires SQLite storage (--storage sqlite)"});
                return;
            }
            try {
                const body = await readJsonBody<{token?: string; newPassword?: string}>(req);
                const rawToken = typeof body?.token === "string" ? body.token.trim() : "";
                const newPassword = typeof body?.newPassword === "string" ? body.newPassword : "";
                if (!rawToken) {
                    sendJson(res, 400, {error: "Reset token is required"});
                    return;
                }
                const passwordErr = validatePassword(newPassword);
                if (passwordErr) {
                    sendJson(res, 400, {error: passwordErr});
                    return;
                }
                const consumed = sqliteStore.consumeAuthToken(sha256Hex(rawToken), "password_reset");
                if (!consumed) {
                    sendJson(res, 400, {error: "Reset token is invalid or expired"});
                    return;
                }
                sqliteStore.updateUserPasswordHash(consumed.userId, hashPassword(newPassword));
                const revokedSessions = sqliteStore.deleteAllSessionsForUser(consumed.userId);
                sendJson(res, 200, {ok: true, revokedSessions});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }

        if (req.method === "POST" && url.pathname === "/api/auth/register") {
            if (!enforceAuthRateLimit(req, res)) return;
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Account authentication requires SQLite storage (--storage sqlite)"});
                return;
            }
            try {
                const body = await readJsonBody<{
                    email?: string;
                    password?: string;
                    name?: string;
                    inviteToken?: string;
                    createTeamWorkspace?: boolean;
                    teamWorkspaceName?: string;
                }>(req);
                const email = validateEmail(body?.email ?? "");
                if (!email) {
                    sendJson(res, 400, {error: "Invalid email address"});
                    return;
                }
                const passwordErr = validatePassword(body?.password ?? "");
                if (passwordErr) {
                    sendJson(res, 400, {error: passwordErr});
                    return;
                }
                if (sqliteStore.findUserByEmail(email)) {
                    sendJson(res, 409, {error: "Email is already registered"});
                    return;
                }
                const isFirstUser = sqliteStore.countUsers() === 0;
                const inviteToken =
                    typeof body?.inviteToken === "string" && body.inviteToken.trim()
                        ? body.inviteToken.trim()
                        : undefined;
                if (!isFirstUser && !allowSignup && !inviteToken) {
                    sendJson(res, 403, {error: "Signups are disabled; an invitation token is required."});
                    return;
                }

                const user = sqliteStore.createUser({
                    email,
                    name: typeof body?.name === "string" ? body.name : "",
                    passwordHash: hashPassword(body.password!),
                });

                if (inviteToken) {
                    const accepted = sqliteStore.acceptInvitation(sha256Hex(inviteToken), user.id);
                    if (accepted) {
                        recordWorkspaceAudit({
                            workspaceId: accepted.invitation.workspaceId,
                            actor: user.email,
                            actorKind: "human",
                            action: "member.updated",
                            targetId: user.id,
                            detail: `Registered via invitation as ${accepted.membership.role}`,
                            outcome: "allowed",
                        });
                    }
                }

                // Always ensure personal workspace with owner membership
                const personalWsId = `ws-personal-${user.id.slice(-6)}`;
                sqliteStore.ensureWorkspace(personalWsId, `${user.name}의 개인 공간`, {tier: "personal"});
                sqliteStore.upsertMembership({
                    workspaceId: personalWsId,
                    userId: user.id,
                    role: "owner",
                });

                if (isFirstUser) {
                    if (sqliteStore.getWorkspace("default")) {
                        sqliteStore.upsertMembership({
                            workspaceId: "default",
                            userId: user.id,
                            role: "owner",
                        });
                    }
                    if (body?.createTeamWorkspace) {
                        const teamWsId = `ws-team-${user.id.slice(-6)}`;
                        const teamName =
                            typeof body.teamWorkspaceName === "string" && body.teamWorkspaceName.trim()
                                ? body.teamWorkspaceName.trim()
                                : `${user.name}의 팀 공간`;
                        sqliteStore.ensureWorkspace(teamWsId, teamName, {tier: "team"});
                        sqliteStore.upsertMembership({
                            workspaceId: teamWsId,
                            userId: user.id,
                            role: "owner",
                        });
                    }
                }

                const cookie = issueSessionCookie(req, user.id);
                sendJson(
                    res,
                    201,
                    {user, workspaces: listUserWorkspacesWithCounts(user.id)},
                    {"set-cookie": cookie},
                );
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }

        if (req.method === "POST" && url.pathname === "/api/auth/login") {
            if (!enforceAuthRateLimit(req, res)) return;
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Account authentication requires SQLite storage (--storage sqlite)"});
                return;
            }
            try {
                const body = await readJsonBody<{email?: string; password?: string}>(req);
                const email = validateEmail(body?.email ?? "");
                const password = typeof body?.password === "string" ? body.password : "";
                if (!email || !password) {
                    sendJson(res, 401, {error: "Invalid email or password"});
                    return;
                }
                const found = sqliteStore.findUserByEmail(email);
                if (!found || !verifyPassword(password, found.passwordHash)) {
                    sendJson(res, 401, {error: "Invalid email or password"});
                    return;
                }
                const {passwordHash: _passwordHash, ...user} = found;
                const cookie = issueSessionCookie(req, user.id);
                sendJson(
                    res,
                    200,
                    {user, workspaces: listUserWorkspacesWithCounts(user.id)},
                    {"set-cookie": cookie},
                );
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }

        if (req.method === "POST" && url.pathname === "/api/auth/logout") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Account authentication requires SQLite storage (--storage sqlite)"});
                return;
            }
            const cookies = parseCookies(req.headers.cookie);
            const rawSession = cookies[SESSION_COOKIE_NAME];
            if (rawSession) {
                sqliteStore.deleteSession(sha256Hex(rawSession));
            }
            const isSecure = cookieSecure || resolveRequestProtocol(req, trustProxy) === "https";
            sendJson(res, 200, {ok: true}, {"set-cookie": buildClearSessionCookie(isSecure)});
            return;
        }

        // ── GDPR Account Export & Permanent Account Deletion ──────
        if (req.method === "GET" && url.pathname === "/api/auth/account/export") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Account export requires SQLite storage (--storage sqlite)"});
                return;
            }
            const actor = resolveRequestActor(req, url);
            if (!actor || actor.kind !== "user") {
                sendJson(res, 401, {error: "Unauthorized: sign in to export your account data"});
                return;
            }
            const payload = sqliteStore.exportUserAccountData(actor.user.id);
            if (!payload) {
                sendJson(res, 404, {error: "Account not found"});
                return;
            }
            sendJson(res, 200, payload, {
                "cache-control": "no-store",
                "content-disposition": `attachment; filename="barocss-account-${actor.user.id}.json"`,
            });
            return;
        }

        if (req.method === "DELETE" && url.pathname === "/api/auth/account") {
            if (!enforceAuthRateLimit(req, res)) return;
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Account deletion requires SQLite storage (--storage sqlite)"});
                return;
            }
            const actor = resolveRequestActor(req, url);
            if (!actor || actor.kind !== "user") {
                sendJson(res, 401, {error: "Unauthorized: sign in to delete your account"});
                return;
            }
            try {
                const body = await readJsonBody<{password?: string; confirmEmail?: string}>(req);
                const password = typeof body?.password === "string" ? body.password : "";
                const found = sqliteStore.findUserByEmail(actor.user.email);
                if (!found || !password || !verifyPassword(password, found.passwordHash)) {
                    sendJson(res, 401, {error: "Invalid password confirmation"});
                    return;
                }
                if (
                    typeof body?.confirmEmail === "string" &&
                    body.confirmEmail.trim().toLowerCase() !== actor.user.email.toLowerCase()
                ) {
                    sendJson(res, 400, {error: "Confirmation email does not match your account"});
                    return;
                }
                const deletion = sqliteStore.deleteUserAccount(actor.user.id);
                for (const wsId of deletion.deletedWorkspaceIds) {
                    disposeWorkspaceRuntime(wsId);
                }
                const isSecure = cookieSecure || resolveRequestProtocol(req, trustProxy) === "https";
                sendJson(
                    res,
                    200,
                    {ok: true, ...deletion},
                    {"set-cookie": buildClearSessionCookie(isSecure)},
                );
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }

        // ── Invitation Acceptance Endpoint (/api/invitations/:token/accept) ─
        const inviteAcceptMatch = /^\/api\/invitations\/([^/]+)\/accept$/.exec(url.pathname);
        if (inviteAcceptMatch && req.method === "POST") {
            if (!enforceAuthRateLimit(req, res)) return;
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Invitations require SQLite storage (--storage sqlite)"});
                return;
            }
            const actor = resolveRequestActor(req, url);
            if (!actor || actor.kind !== "user") {
                sendJson(res, 401, {error: "Unauthorized: please sign in to accept an invitation"});
                return;
            }
            const rawToken = decodeURIComponent(inviteAcceptMatch[1]);
            const accepted = sqliteStore.acceptInvitation(sha256Hex(rawToken), actor.user.id);
            if (!accepted) {
                sendJson(res, 404, {error: "Invitation is invalid, already accepted, or expired"});
                return;
            }
            const workspace = getWorkspaceRecord(accepted.invitation.workspaceId);
            recordWorkspaceAudit({
                workspaceId: accepted.invitation.workspaceId,
                actor: actor.user.email,
                actorKind: "human",
                action: "member.updated",
                targetId: actor.user.id,
                detail: `Accepted invitation as ${accepted.membership.role}`,
                outcome: "allowed",
            });
            sendJson(res, 200, {
                ok: true,
                invitation: accepted.invitation,
                membership: accepted.membership,
                workspace,
            });
            return;
        }

        // ── Billing Webhooks (/api/billing/webhook/polar & lemonsqueezy) ──
        const billingWebhookMatch = /^\/api\/billing\/webhook\/(polar|lemonsqueezy)$/.exec(url.pathname);
        if (billingWebhookMatch && req.method === "POST") {
            const webhookProvider = billingWebhookMatch[1] as "polar" | "lemonsqueezy";
            if (!billingConfig.webhookSecret) {
                sendJson(res, 501, {error: "Billing webhook secret (BILLING_WEBHOOK_SECRET) is not configured"});
                return;
            }
            try {
                const rawBody = await readRawBody(req, MAX_BODY_BYTES);
                const sigValid =
                    webhookProvider === "polar"
                        ? verifyPolarWebhookSignature(rawBody, req.headers, billingConfig.webhookSecret)
                        : verifyLemonSqueezyWebhookSignature(
                              rawBody,
                              typeof req.headers["x-signature"] === "string" ? req.headers["x-signature"] : undefined,
                              billingConfig.webhookSecret,
                          );
                if (!sigValid) {
                    sendJson(res, 401, {error: "Invalid webhook signature"});
                    return;
                }
                const payload = JSON.parse(rawBody.toString("utf8")) as Record<string, unknown>;
                const normalized = normalizeBillingWebhookEvent(webhookProvider, payload, billingConfig);
                if (!normalized) {
                    sendJson(res, 200, {ok: true, ignored: true, reason: "No workspace_id metadata"});
                    return;
                }
                const ws = getWorkspaceRecord(normalized.workspaceId);
                if (!ws) {
                    sendJson(res, 404, {error: `Workspace not found: ${normalized.workspaceId}`});
                    return;
                }
                const savedSub = sqliteStore
                    ? sqliteStore.upsertWorkspaceSubscription({
                          workspaceId: normalized.workspaceId,
                          provider: normalized.provider,
                          plan: normalized.plan,
                          status: normalized.status,
                          customerId: normalized.customerId ?? null,
                          subscriptionId: normalized.subscriptionId ?? null,
                          seats: normalized.seats ?? null,
                          currentPeriodEnd: normalized.currentPeriodEnd ?? null,
                      })
                    : (() => {
                          const rec = {
                              workspaceId: normalized.workspaceId,
                              provider: normalized.provider,
                              plan: normalized.plan,
                              status: normalized.status,
                              customerId: normalized.customerId ?? null,
                              subscriptionId: normalized.subscriptionId ?? null,
                              seats: normalized.seats ?? null,
                              currentPeriodEnd: normalized.currentPeriodEnd ?? null,
                              updatedAt: new Date().toISOString(),
                          };
                          jsonSubscriptions.set(normalized.workspaceId, rec);
                          return rec;
                      })();

                const targetTier = PLAN_QUOTAS[normalized.plan].workspaceTier;
                if (ws.tier !== targetTier) {
                    updateWorkspaceRecord(normalized.workspaceId, {tier: targetTier});
                }
                recordWorkspaceAudit({
                    workspaceId: normalized.workspaceId,
                    actor: `billing:${normalized.provider}`,
                    actorKind: "human",
                    action: "policy.updated",
                    targetId: normalized.subscriptionId ?? normalized.workspaceId,
                    detail: `Subscription synced (${normalized.eventType}): plan=${normalized.plan}, status=${normalized.status}, tier=${targetTier}`,
                    outcome: "allowed",
                });
                sendJson(res, 200, {ok: true, subscription: savedSub, tier: targetTier});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid webhook payload"});
            }
            return;
        }

        // ── Public Read-Only Share Endpoints (/api/share/:token & /share/:token) ──
        const publicShareOgMatch = /^\/api\/share\/([^/]+)\/og\.svg$/.exec(url.pathname);
        if (publicShareOgMatch && req.method === "GET") {
            const token = decodeURIComponent(publicShareOgMatch[1]);
            const resolved = resolvePublicShare(token);
            if (resolved.status !== 200) {
                sendJson(res, resolved.status, {error: resolved.error});
                return;
            }
            try {
                const preview = resolved.runtime.mcp.renderPreview(resolved.share.unitId);
                const ogSvg = buildShareOgCardSvg({
                    title: resolved.share.title,
                    kind: preview.kind || resolved.share.kind,
                    workspaceName: resolved.workspace.name,
                    previewSvg: preview.svg,
                    viewCount: resolved.share.viewCount,
                });
                res.writeHead(200, {
                    "content-type": "image/svg+xml; charset=utf-8",
                    "cache-control": "public, max-age=60",
                });
                res.end(ogSvg);
            } catch (error) {
                sendJson(res, 404, {error: error instanceof Error ? error.message : "Preview unavailable"});
            }
            return;
        }

        const publicShareJsonMatch = /^\/api\/share\/([^/]+)$/.exec(url.pathname);
        if (publicShareJsonMatch && req.method === "GET") {
            const token = decodeURIComponent(publicShareJsonMatch[1]);
            const resolved = resolvePublicShare(token);
            if (resolved.status !== 200) {
                sendJson(res, resolved.status, {error: resolved.error});
                return;
            }
            try {
                const preview = resolved.runtime.mcp.renderPreview(resolved.share.unitId);
                const nextViewCount = incrementShareViews(resolved.share);
                sendJson(res, 200, {
                    share: {
                        ...resolved.share,
                        viewCount: nextViewCount,
                        workspaceName: resolved.workspace.name,
                    },
                    ogImageUrl: `/api/share/${encodeURIComponent(resolved.share.token)}/og.svg`,
                    preview: {
                        unitId: preview.unitId,
                        kind: preview.kind,
                        width: preview.width,
                        height: preview.height,
                        svg: preview.svg,
                    },
                });
            } catch (error) {
                sendJson(res, 404, {error: error instanceof Error ? error.message : "Unit not found"});
            }
            return;
        }

        const publicShareHtmlMatch = /^\/share\/([^/]+)\/?$/.exec(url.pathname);
        if (publicShareHtmlMatch && req.method === "GET") {
            const token = decodeURIComponent(publicShareHtmlMatch[1]);
            const resolved = resolvePublicShare(token);
            const origin = resolvePublicOrigin(req);
            const shareUrl = `${origin}/share/${encodeURIComponent(token)}`;
            const ogImageUrl = `${origin}/api/share/${encodeURIComponent(token)}/og.svg`;

            const meta =
                resolved.status === 200
                    ? {
                          title: resolved.share.title,
                          description: `Live read-only ${resolved.share.kind.toUpperCase()} preview shared from ${resolved.workspace.name} on BaroCSS Office.`,
                          shareUrl,
                          ogImageUrl,
                      }
                    : {
                          title: "Shared Link Unavailable",
                          description: resolved.error,
                          shareUrl,
                          ogImageUrl,
                      };

            if (options.staticDir) {
                const indexPath = path.join(path.resolve(options.staticDir), "index.html");
                if (fs.existsSync(indexPath)) {
                    const baseHtml = fs.readFileSync(indexPath, "utf8");
                    const injected = injectOpenGraphMeta(baseHtml, meta);
                    res.writeHead(resolved.status === 200 ? 200 : resolved.status, {
                        "content-type": "text/html; charset=utf-8",
                        "cache-control": "no-cache",
                    });
                    res.end(injected);
                    return;
                }
            }

            if (resolved.status !== 200) {
                res.writeHead(resolved.status, {"content-type": "text/html; charset=utf-8"});
                res.end(
                    buildStandaloneShareHtml({
                        meta,
                        workspaceName: "BaroCSS Office",
                        kind: "share",
                        previewSvg: `<svg xmlns="http://www.w3.org/2000/svg" width="800" height="240" viewBox="0 0 800 240"><rect width="800" height="240" fill="#fafafa"/><text x="400" y="128" text-anchor="middle" font-family="system-ui, sans-serif" font-size="18" fill="#52525b">${resolved.error}</text></svg>`,
                    }),
                );
                return;
            }

            let previewSvg = "";
            try {
                previewSvg = resolved.runtime.mcp.renderPreview(resolved.share.unitId).svg;
            } catch {
                previewSvg = `<svg xmlns="http://www.w3.org/2000/svg" width="800" height="240" viewBox="0 0 800 240"><rect width="800" height="240" fill="#ffffff"/></svg>`;
            }
            res.writeHead(200, {"content-type": "text/html; charset=utf-8", "cache-control": "no-cache"});
            res.end(
                buildStandaloneShareHtml({
                    meta,
                    workspaceName: resolved.workspace.name,
                    kind: resolved.share.kind,
                    previewSvg,
                }),
            );
            return;
        }

        // ── Non-API Static SPA Hosting ────────────────────────────
        if (!url.pathname.startsWith("/api/")) {
            if (options.staticDir && req.method === "GET") {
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

        // ── Multi-Workspace Management Endpoints (/api/workspaces) ─
        if (req.method === "GET" && url.pathname === "/api/workspaces") {
            const actor = resolveRequestActor(req, url);
            if (!actor) {
                sendJson(res, 401, {error: "Unauthorized: authentication required"});
                return;
            }
            if (accountsActive) {
                if (actor.kind === "user") {
                    sendJson(res, 200, {storage, workspaces: listUserWorkspacesWithCounts(actor.user.id)});
                    return;
                }
                if (actor.kind === "agent_token") {
                    const ws = getWorkspaceRecord(actor.agentToken.workspaceId);
                    sendJson(res, 200, {
                        storage,
                        workspaces: ws
                            ? [{...ws, role: actor.agentToken.role, unitCount: countWorkspaceUnits(ws.id)}]
                            : [],
                    });
                    return;
                }
            }
            const workspaces = listWorkspaceRecords().map(ws => ({
                ...ws,
                unitCount: countWorkspaceUnits(ws.id),
            }));
            sendJson(res, 200, {storage, workspaces});
            return;
        }
        if (req.method === "POST" && url.pathname === "/api/workspaces") {
            const actor = resolveRequestActor(req, url);
            if (!actor) {
                sendJson(res, 401, {error: "Unauthorized: authentication required"});
                return;
            }
            if (actor.kind === "agent_token") {
                sendJson(res, 403, {error: "Forbidden: agent tokens cannot create workspaces"});
                return;
            }
            if (actor.kind === "legacy" && actor.role === "viewer") {
                sendJson(res, 403, {error: "Forbidden: viewer token has read-only access"});
                return;
            }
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
                if (sqliteStore && actor.kind === "user") {
                    sqliteStore.upsertMembership({
                        workspaceId: record.id,
                        userId: actor.user.id,
                        role: "owner",
                    });
                }
                recordWorkspaceAudit({
                    workspaceId: record.id,
                    actor: actor.actor,
                    actorKind: "human",
                    action: "workspace.created",
                    targetId: record.id,
                    detail: `Created ${record.tier} workspace "${record.name}"`,
                    outcome: "allowed",
                });
                const item = {
                    ...record,
                    ...(actor.kind === "user" ? {role: "owner" as const} : {}),
                    unitCount: countWorkspaceUnits(record.id),
                };
                sendJson(res, 201, {ok: true, ...item, workspace: item});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        const wsItemMatch = /^\/api\/workspaces\/([^/]+)$/.exec(url.pathname);
        if (wsItemMatch && req.method === "PATCH") {
            const workspaceId = decodeURIComponent(wsItemMatch[1]);
            const actor = resolveRequestActor(req, url, workspaceId);
            if (!actor) {
                sendJson(res, 401, {error: "Unauthorized: authentication required"});
                return;
            }
            if (accountsActive) {
                if (actor.kind === "agent_token" && actor.agentToken.workspaceId !== workspaceId) {
                    sendJson(res, 403, {error: "Forbidden: agent token is not authorized for this workspace"});
                    return;
                }
                if (!isWorkspaceAdmin(actor)) {
                    sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                    return;
                }
            } else if (actor.role === "viewer") {
                sendJson(res, 403, {error: "Forbidden: viewer token has read-only access"});
                return;
            }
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
                const actorName = actor.actor;
                let logged = false;
                if (body?.policy !== undefined || body?.tier !== undefined) {
                    recordWorkspaceAudit({
                        workspaceId,
                        actor: actorName,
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
                        actor: actorName,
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
                        actor: actorName,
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
                        actor: actorName,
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
            const actor = resolveRequestActor(req, url, workspaceId);
            if (!actor) {
                sendJson(res, 401, {error: "Unauthorized: authentication required"});
                return;
            }
            if (accountsActive) {
                if (actor.kind === "agent_token" && actor.agentToken.workspaceId !== workspaceId) {
                    sendJson(res, 403, {error: "Forbidden: agent token is not authorized for this workspace"});
                    return;
                }
                if (!isWorkspaceAdmin(actor)) {
                    sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                    return;
                }
            } else if (actor.role === "viewer") {
                sendJson(res, 403, {error: "Forbidden: viewer token has read-only access"});
                return;
            }
            if (workspaceId === "default") {
                sendJson(res, 400, {error: "Cannot delete the default workspace"});
                return;
            }
            if (!getWorkspaceRecord(workspaceId)) {
                sendJson(res, 404, {error: `Workspace not found: ${workspaceId}`});
                return;
            }
            disposeWorkspaceRuntime(workspaceId);
            deleteWorkspaceRecord(workspaceId);
            sendJson(res, 200, {ok: true, deleted: workspaceId});
            return;
        }

        // ── Tenant / Default Workspace Auth & RBAC Enforcement ───
        const tenantMatch = /^\/api\/w\/([^/]+)(\/.*)$/.exec(url.pathname);
        const tenantSuffix = tenantMatch ? tenantMatch[2] : "";
        const effectivePath = tenantMatch
            ? tenantSuffix.startsWith("/api/")
                ? tenantSuffix
                : `/api${tenantSuffix}`
            : url.pathname;
        const targetWorkspaceId = tenantMatch ? decodeURIComponent(tenantMatch[1]) : "default";

        const actor = resolveRequestActor(req, url, targetWorkspaceId);
        if (!actor) {
            sendJson(res, 401, {error: "Unauthorized: valid session, Bearer token, or x-api-key required"});
            return;
        }
        if (actor.kind === "agent_token" && actor.agentToken.workspaceId !== targetWorkspaceId) {
            sendJson(res, 403, {error: "Forbidden: agent token is not authorized for this workspace"});
            return;
        }
        if (accountsActive && actor.kind === "user" && !actor.membership) {
            sendJson(res, 403, {error: "Forbidden: not a member of this workspace"});
            return;
        }
        if (effectivePath !== "/api/mcp" && req.method !== "GET" && !canMutateWorkspace(actor)) {
            sendJson(res, 403, {error: "Forbidden: viewer role has read-only access"});
            return;
        }

        // Resolve isolated WorkspaceRuntime (default or /api/w/:workspaceId/*)
        let runtime = defaultRuntime;
        if (tenantMatch) {
            if (!getWorkspaceRecord(targetWorkspaceId)) {
                sendJson(res, 404, {error: `Workspace not found: ${targetWorkspaceId}`});
                return;
            }
            runtime = getOrCreateRuntime(targetWorkspaceId);
        }

        const {store, sheets, collab, mcp, collabStreams, presenceRooms, presenceListeners} = runtime;

        // ── Workspace Members Endpoints (/api/w/:wsId/members) ───
        if (req.method === "GET" && effectivePath === "/api/members") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Workspace members require SQLite storage (--storage sqlite)"});
                return;
            }
            sendJson(res, 200, {
                workspaceId: runtime.id,
                members: sqliteStore.listMemberships(runtime.id),
            });
            return;
        }
        const memberItemMatch = /^\/api\/members\/([^/]+)$/.exec(effectivePath);
        if (memberItemMatch && req.method === "PATCH") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Workspace members require SQLite storage (--storage sqlite)"});
                return;
            }
            if (!isWorkspaceAdmin(actor)) {
                sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                return;
            }
            const targetUserId = decodeURIComponent(memberItemMatch[1]);
            const existing = sqliteStore.getMembership(runtime.id, targetUserId);
            if (!existing) {
                sendJson(res, 404, {error: `Member not found: ${targetUserId}`});
                return;
            }
            try {
                const body = await readJsonBody<{role?: WorkspaceMemberRole; teamspaceIds?: string[]}>(req);
                if (body?.role !== undefined && !isValidMemberRole(body.role)) {
                    sendJson(res, 400, {error: `Invalid role: ${String(body.role)}`});
                    return;
                }
                const updated = sqliteStore.upsertMembership({
                    workspaceId: runtime.id,
                    userId: targetUserId,
                    role: body?.role ?? existing.role,
                    teamspaceIds: Array.isArray(body?.teamspaceIds) ? body.teamspaceIds : existing.teamspaceIds,
                });
                recordWorkspaceAudit({
                    workspaceId: runtime.id,
                    actor: actor.actor,
                    actorKind: actor.kind === "agent_token" ? "agent" : "human",
                    action: "member.updated",
                    targetId: targetUserId,
                    detail: `Updated member ${targetUserId} role to ${updated.role}`,
                    outcome: "allowed",
                });
                sendJson(res, 200, {ok: true, member: updated});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        if (memberItemMatch && req.method === "DELETE") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Workspace members require SQLite storage (--storage sqlite)"});
                return;
            }
            if (!isWorkspaceAdmin(actor)) {
                sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                return;
            }
            const targetUserId = decodeURIComponent(memberItemMatch[1]);
            const deleted = sqliteStore.deleteMembership(runtime.id, targetUserId);
            if (!deleted) {
                sendJson(res, 404, {error: `Member not found: ${targetUserId}`});
                return;
            }
            recordWorkspaceAudit({
                workspaceId: runtime.id,
                actor: actor.actor,
                actorKind: actor.kind === "agent_token" ? "agent" : "human",
                action: "member.updated",
                targetId: targetUserId,
                detail: `Removed member ${targetUserId}`,
                outcome: "allowed",
            });
            sendJson(res, 200, {ok: true, deleted: targetUserId});
            return;
        }

        // ── Workspace Invitations Endpoints (/api/w/:wsId/invitations) ──
        if (effectivePath === "/api/invitations" && req.method === "GET") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Invitations require SQLite storage (--storage sqlite)"});
                return;
            }
            if (!isWorkspaceAdmin(actor)) {
                sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                return;
            }
            sendJson(res, 200, {
                workspaceId: runtime.id,
                invitations: sqliteStore.listInvitations(runtime.id),
            });
            return;
        }
        if (effectivePath === "/api/invitations" && req.method === "POST") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "Invitations require SQLite storage (--storage sqlite)"});
                return;
            }
            if (!isWorkspaceAdmin(actor)) {
                sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                return;
            }
            try {
                const body = await readJsonBody<{email?: string; role?: WorkspaceMemberRole}>(req);
                const email = validateEmail(body?.email ?? "");
                if (!email) {
                    sendJson(res, 400, {error: "Valid email is required"});
                    return;
                }
                const role: WorkspaceMemberRole = body?.role !== undefined ? body.role : "editor";
                if (!isValidMemberRole(role)) {
                    sendJson(res, 400, {error: `Invalid role: ${String(body?.role)}`});
                    return;
                }
                if (billingConfig.enforceQuotas) {
                    const billingSnap = getWorkspaceBillingSnapshot(runtime.id);
                    if (billingSnap.usage.memberCount >= billingSnap.limits.maxSeats) {
                        sendJson(res, 402, {
                            error: `Workspace seat limit reached (${billingSnap.usage.memberCount}/${billingSnap.limits.maxSeats}). Upgrade plan to add more members.`,
                            code: "QUOTA_EXCEEDED",
                            quota: "seats",
                            limit: billingSnap.limits.maxSeats,
                            current: billingSnap.usage.memberCount,
                        });
                        return;
                    }
                }
                const {raw: rawToken, hash: tokenHash} = generateOpaqueToken("bo_inv_", 24);
                const expiresAt = new Date(Date.now() + INVITATION_TTL_MS).toISOString();
                const invitedBy = actor.kind === "user" ? actor.user.id : actor.actor;
                const invitation = sqliteStore.createInvitation({
                    tokenHash,
                    workspaceId: runtime.id,
                    email,
                    role,
                    invitedBy,
                    expiresAt,
                });
                recordWorkspaceAudit({
                    workspaceId: runtime.id,
                    actor: actor.actor,
                    actorKind: actor.kind === "agent_token" ? "agent" : "human",
                    action: "member.updated",
                    targetId: invitation.id,
                    detail: `Invited ${email} as ${role}`,
                    outcome: "allowed",
                });
                let emailDispatched = false;
                try {
                    const wsRecord = getWorkspaceRecord(runtime.id);
                    const origin = resolvePublicOrigin(req);
                    await mailer.send(
                        buildWorkspaceInviteMessage({
                            to: email,
                            workspaceName: wsRecord?.name ?? runtime.id,
                            inviterName: actor.kind === "user" ? actor.user.name : actor.actor,
                            role,
                            inviteUrl: `${origin}/?invite=${encodeURIComponent(rawToken)}`,
                        }),
                    );
                    emailDispatched = true;
                } catch {
                    // Best-effort email dispatch; invite link is still returned directly
                }
                sendJson(res, 201, {
                    invitation,
                    token: rawToken,
                    invitePath: `/?invite=${rawToken}`,
                    emailDispatched,
                });
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }

        // ── Scoped AI Agent Tokens Endpoints (/api/w/:wsId/agent-tokens) ──
        if (effectivePath === "/api/agent-tokens" && req.method === "GET") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "DB-backed agent tokens require SQLite storage (--storage sqlite)"});
                return;
            }
            if (!isWorkspaceAdmin(actor)) {
                sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                return;
            }
            sendJson(res, 200, {
                workspaceId: runtime.id,
                tokens: sqliteStore.listAgentTokens(runtime.id),
            });
            return;
        }
        if (effectivePath === "/api/agent-tokens" && req.method === "POST") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "DB-backed agent tokens require SQLite storage (--storage sqlite)"});
                return;
            }
            if (!isWorkspaceAdmin(actor)) {
                sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                return;
            }
            try {
                const body = await readJsonBody<{
                    name?: string;
                    actor?: string;
                    role?: AgentTokenRole;
                    toolset?: string;
                }>(req);
                const name = typeof body?.name === "string" ? body.name.trim() : "";
                if (!name) {
                    sendJson(res, 400, {error: "Token name is required"});
                    return;
                }
                const role: AgentTokenRole = body?.role !== undefined ? body.role : "editor";
                if (!isValidAgentTokenRole(role)) {
                    sendJson(res, 400, {error: `Invalid agent token role: ${String(body?.role)}`});
                    return;
                }
                const agentActor =
                    typeof body?.actor === "string" && body.actor.trim()
                        ? body.actor.trim()
                        : name
                              .toLowerCase()
                              .replace(/[^a-z0-9_-]+/g, "-")
                              .replace(/^-+|-+$/g, "") || "agent";
                const toolset =
                    typeof body?.toolset === "string" && body.toolset.trim() ? body.toolset.trim() : undefined;
                const {raw: rawToken, hash: tokenHash} = generateOpaqueToken("bo_live_", 24);
                const createdBy = actor.kind === "user" ? actor.user.id : actor.actor;
                const record = sqliteStore.createAgentToken({
                    workspaceId: runtime.id,
                    name,
                    actor: agentActor,
                    role,
                    toolset,
                    tokenHash,
                    createdBy,
                });
                recordWorkspaceAudit({
                    workspaceId: runtime.id,
                    actor: actor.actor,
                    actorKind: actor.kind === "agent_token" ? "agent" : "human",
                    action: "member.updated",
                    targetId: record.id,
                    detail: `Issued scoped agent token "${record.name}" (${record.actor}, ${record.role})`,
                    outcome: "allowed",
                });
                sendJson(res, 201, {token: rawToken, record});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        const agentTokenItemMatch = /^\/api\/agent-tokens\/([^/]+)$/.exec(effectivePath);
        if (agentTokenItemMatch && req.method === "DELETE") {
            if (!sqliteStore) {
                sendJson(res, 501, {error: "DB-backed agent tokens require SQLite storage (--storage sqlite)"});
                return;
            }
            if (!isWorkspaceAdmin(actor)) {
                sendJson(res, 403, {error: "Forbidden: workspace owner or admin role required"});
                return;
            }
            const tokenId = decodeURIComponent(agentTokenItemMatch[1]);
            const revoked = sqliteStore.revokeAgentToken(runtime.id, tokenId);
            if (!revoked) {
                sendJson(res, 404, {error: `Agent token not found: ${tokenId}`});
                return;
            }
            recordWorkspaceAudit({
                workspaceId: runtime.id,
                actor: actor.actor,
                actorKind: actor.kind === "agent_token" ? "agent" : "human",
                action: "member.updated",
                targetId: tokenId,
                detail: `Revoked scoped agent token ${tokenId}`,
                outcome: "allowed",
            });
            sendJson(res, 200, {ok: true, revoked: tokenId});
            return;
        }

        // ── Workspace Billing & Quota Usage Endpoint (/api/w/:wsId/billing) ──
        if (effectivePath === "/api/billing" && req.method === "GET") {
            sendJson(res, 200, getWorkspaceBillingSnapshot(runtime.id));
            return;
        }

        // ── Workspace Public Share Links Management (/api/shares) ──
        if (effectivePath === "/api/shares" && req.method === "GET") {
            const unitId = url.searchParams.get("unitId") ?? undefined;
            const shares = listShareLinkRecords(runtime.id, unitId).map(s => ({
                ...s,
                shareUrl: `/share/${encodeURIComponent(s.token)}`,
                ogImageUrl: `/api/share/${encodeURIComponent(s.token)}/og.svg`,
            }));
            sendJson(res, 200, {workspaceId: runtime.id, shares});
            return;
        }
        if (effectivePath === "/api/shares" && req.method === "POST") {
            if (!canMutateWorkspace(actor)) {
                sendJson(res, 403, {error: "Forbidden: editor, admin, or owner role required to create share links"});
                return;
            }
            const wsRec = getWorkspaceRecord(runtime.id);
            if (wsRec && !wsRec.profile.policy.allowExternalShare) {
                recordWorkspaceAudit({
                    workspaceId: runtime.id,
                    actor: actor.actor,
                    actorKind: actor.kind === "agent_token" ? "agent" : "human",
                    action: "policy.updated",
                    detail: "Blocked public share link creation (allowExternalShare=false)",
                    outcome: "blocked",
                });
                sendJson(res, 403, {error: "Forbidden: external share links are disabled by workspace policy"});
                return;
            }
            try {
                const body = await readJsonBody<{
                    unitId?: string;
                    title?: string;
                    kind?: string;
                    expiresInHours?: number | null;
                    expiresAt?: string | null;
                }>(req);
                const unitId = typeof body?.unitId === "string" ? body.unitId.trim() : "";
                if (!unitId) {
                    sendJson(res, 400, {error: "unitId is required"});
                    return;
                }
                let expiresAt: string | null = null;
                if (typeof body?.expiresAt === "string" && body.expiresAt.trim()) {
                    const parsed = Date.parse(body.expiresAt);
                    if (!Number.isFinite(parsed)) {
                        sendJson(res, 400, {error: "Invalid expiresAt timestamp"});
                        return;
                    }
                    expiresAt = new Date(parsed).toISOString();
                } else if (
                    typeof body?.expiresInHours === "number" &&
                    Number.isFinite(body.expiresInHours) &&
                    body.expiresInHours > 0
                ) {
                    expiresAt = new Date(Date.now() + body.expiresInHours * 3_600_000).toISOString();
                }

                const kind =
                    typeof body?.kind === "string" && body.kind.trim()
                        ? body.kind.trim()
                        : inferUnitKindFromId(unitId);
                const title =
                    typeof body?.title === "string" && body.title.trim() ? body.title.trim() : unitId;

                const share = createShareLinkRecord({
                    workspaceId: runtime.id,
                    unitId,
                    title,
                    kind,
                    createdBy: actor.actor,
                    expiresAt,
                });
                recordWorkspaceAudit({
                    workspaceId: runtime.id,
                    actor: actor.actor,
                    actorKind: actor.kind === "agent_token" ? "agent" : "human",
                    action: "policy.updated",
                    targetId: unitId,
                    detail: `Created public share link ${share.id}${expiresAt ? ` (expires ${expiresAt})` : ""}`,
                    outcome: "allowed",
                });
                sendJson(res, 201, {
                    share,
                    shareUrl: `/share/${encodeURIComponent(share.token)}`,
                    ogImageUrl: `/api/share/${encodeURIComponent(share.token)}/og.svg`,
                });
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid JSON"});
            }
            return;
        }
        const shareDeleteMatch = /^\/api\/shares\/([^/]+)$/.exec(effectivePath);
        if (shareDeleteMatch && req.method === "DELETE") {
            if (!canMutateWorkspace(actor)) {
                sendJson(res, 403, {error: "Forbidden: editor, admin, or owner role required to revoke share links"});
                return;
            }
            const shareId = decodeURIComponent(shareDeleteMatch[1]);
            const revoked = revokeShareLinkRecord(runtime.id, shareId);
            if (!revoked) {
                sendJson(res, 404, {error: `Share link not found or already revoked: ${shareId}`});
                return;
            }
            recordWorkspaceAudit({
                workspaceId: runtime.id,
                actor: actor.actor,
                actorKind: actor.kind === "agent_token" ? "agent" : "human",
                action: "policy.updated",
                targetId: shareId,
                detail: `Revoked public share link ${shareId}`,
                outcome: "allowed",
            });
            sendJson(res, 200, {ok: true, revoked: shareId});
            return;
        }

        // ── Authenticated Binary Asset Storage (/api/w/:wsId/assets) ──
        if (effectivePath === "/api/assets" && req.method === "POST") {
            if (!canMutateWorkspace(actor)) {
                sendJson(res, 403, {error: "Forbidden: editor, admin, or owner role required to upload assets"});
                return;
            }
            try {
                const rawContentTypeHeader =
                    typeof req.headers["content-type"] === "string" ? req.headers["content-type"] : "";
                const baseContentType = rawContentTypeHeader.split(";")[0]?.trim().toLowerCase() ?? "";
                let bytes: Uint8Array;
                let contentType = baseContentType || "application/octet-stream";
                let filename: string | undefined =
                    url.searchParams.get("filename") ??
                    (typeof req.headers["x-filename"] === "string" ? req.headers["x-filename"] : undefined);

                if (baseContentType === "application/json") {
                    const maxJsonBytes = Math.ceil(DEFAULT_MAX_BLOB_BYTES * 1.4) + 8192;
                    const rawBuf = await readRawBody(req, maxJsonBytes);
                    const parsed = JSON.parse(rawBuf.toString("utf8")) as unknown;
                    if (
                        parsed &&
                        typeof parsed === "object" &&
                        !Array.isArray(parsed) &&
                        typeof (parsed as {dataBase64?: unknown}).dataBase64 === "string"
                    ) {
                        const jsonBody = parsed as {
                            dataBase64: string;
                            contentType?: string;
                            filename?: string;
                        };
                        bytes = Buffer.from(jsonBody.dataBase64, "base64");
                        contentType =
                            typeof jsonBody.contentType === "string" && jsonBody.contentType.trim()
                                ? jsonBody.contentType.trim()
                                : "application/octet-stream";
                        if (typeof jsonBody.filename === "string" && jsonBody.filename.trim()) {
                            filename = jsonBody.filename.trim();
                        }
                    } else {
                        bytes = rawBuf;
                        contentType = "application/json";
                    }
                } else {
                    bytes = await readRawBody(req, DEFAULT_MAX_BLOB_BYTES);
                }

                if (billingConfig.enforceQuotas) {
                    const billingSnap = getWorkspaceBillingSnapshot(runtime.id);
                    if (billingSnap.usage.blobBytes + bytes.byteLength > billingSnap.limits.maxBlobBytes) {
                        sendJson(res, 402, {
                            error: `Workspace blob storage quota exceeded (${billingSnap.usage.blobBytes + bytes.byteLength}/${billingSnap.limits.maxBlobBytes} bytes). Upgrade plan to upload more assets.`,
                            code: "QUOTA_EXCEEDED",
                            quota: "blobBytes",
                            limit: billingSnap.limits.maxBlobBytes,
                            current: billingSnap.usage.blobBytes,
                        });
                        return;
                    }
                }
                const saved = await blobStore.put(runtime.id, bytes, contentType, filename);
                recordWorkspaceUsageDelta(runtime.id, {blobBytesDelta: saved.size});
                const assetUrl = `/api/w/${encodeURIComponent(runtime.id)}/assets/${encodeURIComponent(saved.key)}`;
                sendJson(res, 201, {
                    key: saved.key,
                    size: saved.size,
                    contentType: saved.contentType,
                    url: assetUrl,
                });
            } catch (error) {
                if (error instanceof PayloadTooLargeError) {
                    sendJson(res, 413, {error: error.message});
                    return;
                }
                const message = error instanceof Error ? error.message : String(error);
                sendJson(res, message.includes("exceeds maximum") ? 413 : 400, {error: message});
            }
            return;
        }
        const assetItemMatch = /^\/api\/assets\/([^/]+)$/.exec(effectivePath);
        if (assetItemMatch && req.method === "GET") {
            const assetKey = decodeURIComponent(assetItemMatch[1]);
            try {
                const found = await blobStore.get(runtime.id, assetKey);
                if (!found) {
                    sendJson(res, 404, {error: `Asset not found: ${assetKey}`});
                    return;
                }
                res.writeHead(200, {
                    "content-type": found.contentType,
                    "content-length": String(found.bytes.byteLength),
                    "cache-control": "private, max-age=31536000, immutable",
                });
                res.end(Buffer.from(found.bytes));
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid asset key"});
            }
            return;
        }
        if (assetItemMatch && req.method === "DELETE") {
            if (!canMutateWorkspace(actor)) {
                sendJson(res, 403, {error: "Forbidden: editor, admin, or owner role required to delete assets"});
                return;
            }
            const assetKey = decodeURIComponent(assetItemMatch[1]);
            try {
                const deleted = await blobStore.delete(runtime.id, assetKey);
                if (!deleted) {
                    sendJson(res, 404, {error: `Asset not found: ${assetKey}`});
                    return;
                }
                sendJson(res, 200, {ok: true, deleted: assetKey});
            } catch (error) {
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid asset key"});
            }
            return;
        }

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

        // ── Guest Snapshot Claim & Migrate Endpoint (/api/import-snapshot & /api/w/:wsId/import-snapshot) ──
        if (req.method === "POST" && effectivePath === "/api/import-snapshot") {
            try {
                const body = await readJsonBody<{
                    idempotencyKey?: string;
                    conflictStrategy?: "rename" | "overwrite" | "skip";
                    snapshot?: SerializedWorkspaceSnapshot;
                }>(req);
                if (!body?.snapshot || !Array.isArray(body.snapshot.units)) {
                    sendJson(res, 400, {error: "snapshot with units array is required"});
                    return;
                }
                const idempotencyKey =
                    typeof body.idempotencyKey === "string" && body.idempotencyKey.trim()
                        ? body.idempotencyKey.trim().slice(0, 128)
                        : undefined;
                if (idempotencyKey) {
                    const cached = sqliteStore
                        ? sqliteStore.getBlob<Record<string, unknown>>(runtime.id, "import_idempotency", idempotencyKey)
                        : (runtime.importIdempotency.get(idempotencyKey) as Record<string, unknown> | undefined);
                    if (cached) {
                        sendJson(res, 200, {...cached, deduplicated: true});
                        return;
                    }
                }

                const strategy =
                    body.conflictStrategy === "overwrite" || body.conflictStrategy === "skip"
                        ? body.conflictStrategy
                        : "rename";
                const migration = migrateWorkspaceSnapshot(body.snapshot);
                const existingIds = new Set<string>([
                    ...store.listDocIds().filter(id => id !== "__workspace_meta__"),
                    ...sheets.listSheetIds(),
                ]);
                const importedUnits: Array<{
                    oldId: string;
                    newId: string;
                    kind: string;
                    title: string;
                    status: "imported" | "renamed" | "overwritten" | "skipped";
                }> = [];

                const safeActor = `import_${actor.actor.replace(/[^a-zA-Z0-9_-]/g, "_").slice(0, 40)}_${Date.now().toString(36)}`;

                for (const unit of migration.snapshot.units) {
                    if (!unit || typeof unit.id !== "string" || !unit.id.trim()) continue;
                    const oldId = unit.id.trim();
                    let newId = oldId;
                    let status: "imported" | "renamed" | "overwritten" | "skipped" = "imported";

                    if (existingIds.has(oldId)) {
                        if (strategy === "skip") {
                            importedUnits.push({
                                oldId,
                                newId: oldId,
                                kind: unit.kind,
                                title: unit.title,
                                status: "skipped",
                            });
                            continue;
                        }
                        if (strategy === "overwrite") {
                            status = "overwritten";
                        } else {
                            let suffix = 2;
                            while (existingIds.has(`${oldId}-${suffix}`)) suffix += 1;
                            newId = `${oldId}-${suffix}`;
                            status = "renamed";
                        }
                    }
                    existingIds.add(newId);

                    if (unit.kind === "sheet") {
                        const room = sheets.getOrCreate(newId);
                        const ops: StructuralSheetOp[] = [];
                        for (const cellEntry of unit.cells ?? []) {
                            ops.push(
                                ...room.sheet.setCell(cellEntry.row, cellEntry.col, {
                                    ...(cellEntry.cell as SparseCellPatch),
                                }),
                            );
                        }
                        if (ops.length > 0) sheets.submitOps(newId, ops);
                    } else {
                        const hub = store.getOrCreate(newId, unit.schemaVersion);
                        const children = Array.isArray(unit.children) ? unit.children : [];
                        if (children.length > 0 || status === "overwritten") {
                            const detached = Doc.fromSnapshot(safeActor, hub.doc.snapshot(), hub.doc.schema);
                            const liveCount = detached.toJSON().children?.length ?? 0;
                            const edits: EditOp[] = [
                                ...(children.length > 0
                                    ? [{op: "insert" as const, at: [0], content: structuredClone(children) as never}]
                                    : []),
                                ...(liveCount > 0
                                    ? [{op: "delete" as const, at: [children.length], count: liveCount}]
                                    : []),
                            ];
                            if (edits.length > 0) {
                                const {ops} = detached.edit(edits);
                                hub.submit({actor: safeActor, seq: 1, ops});
                            }
                        }
                    }

                    importedUnits.push({
                        oldId,
                        newId,
                        kind: unit.kind,
                        title: unit.title,
                        status,
                    });
                }

                const responsePayload = {
                    ok: true,
                    workspaceId: runtime.id,
                    migrated: migration.migrated,
                    deduplicated: false,
                    importedCount: importedUnits.filter(u => u.status !== "skipped").length,
                    importedUnits,
                };
                if (idempotencyKey) {
                    if (sqliteStore) {
                        sqliteStore.setBlob(runtime.id, "import_idempotency", idempotencyKey, responsePayload);
                    } else {
                        runtime.importIdempotency.set(idempotencyKey, responsePayload);
                    }
                }
                recordWorkspaceAudit({
                    workspaceId: runtime.id,
                    actor: actor.actor,
                    actorKind: actor.kind === "agent_token" ? "agent" : "human",
                    action: "unit.created",
                    targetId: runtime.id,
                    detail: `Imported ${responsePayload.importedCount} unit(s) via snapshot (${strategy})`,
                    outcome: "allowed",
                });
                sendJson(res, 200, responsePayload);
            } catch (error) {
                if (error instanceof PayloadTooLargeError) {
                    sendJson(res, 413, {error: error.message});
                    return;
                }
                sendJson(res, 400, {error: error instanceof Error ? error.message : "Invalid snapshot payload"});
            }
            return;
        }

        // ── Visual Preview SVG Endpoint (Docs, Sheets, Slides + Worktree) ──
        const previewMatch = /^\/api\/preview\/([^/]+?)(?:\.svg)?$/.exec(effectivePath);
        if (previewMatch && req.method === "GET") {
            const unitId = decodeURIComponent(previewMatch[1]);
            if (!checkRestrictedUnitAccess(runtime, actor, unitId, false)) {
                sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
                return;
            }
            const worktreeId = url.searchParams.get("worktreeId") || undefined;
            const slideIndexRaw = url.searchParams.get("slideIndex");
            const slideIndex = slideIndexRaw !== null ? Math.max(0, Number.parseInt(slideIndexRaw, 10) || 0) : 0;
            const showLintOverlay = url.searchParams.get("lintOverlay") === "1" || url.searchParams.get("lintOverlay") === "true";
            try {
                const preview = mcp.renderPreview(unitId, {worktreeId, slideIndex, showLintOverlay});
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
                        actor: actor.actor,
                        actorKind: actor.kind === "agent_token" ? "agent" : "human",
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
                if (!checkRestrictedUnitAccess(runtime, actor, body.unitId, true)) {
                    sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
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
                if (!checkRestrictedUnitAccess(runtime, actor, body.unitId, true)) {
                    sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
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
            if (!checkRestrictedUnitAccess(runtime, actor, unitId, false)) {
                sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
                return;
            }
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
            if (!checkRestrictedUnitAccess(runtime, actor, unitId, req.method !== "GET")) {
                sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
                return;
            }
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
            if (!checkRestrictedUnitAccess(runtime, actor, formId, true)) {
                sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
                return;
            }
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
            if (rateLimitsEnabled) {
                const mcpKey =
                    actor.kind === "agent_token"
                        ? `mcp:tok:${actor.agentToken.id}`
                        : actor.kind === "user"
                          ? `mcp:usr:${actor.user.id}`
                          : actor.actor !== "anonymous"
                            ? `mcp:leg:${actor.actor}`
                            : `mcp:ip:${resolveClientIp(req, trustProxy)}`;
                const decision = mcpRateLimiter.consume(mcpKey);
                setRateLimitHeaders(res, decision);
                if (!decision.allowed) {
                    sendJson(res, 429, {
                        jsonrpc: "2.0",
                        id: null,
                        error: {
                            code: -32029,
                            message: "Rate limit exceeded. Retry later.",
                            data: {retryAfterSeconds: decision.retryAfterSeconds},
                        },
                    });
                    return;
                }
            }
            if (billingConfig.enforceQuotas) {
                const billingSnap = getWorkspaceBillingSnapshot(runtime.id);
                if (billingSnap.usage.mcpCalls >= billingSnap.limits.maxMcpCallsPerMonth) {
                    sendJson(res, 402, {
                        jsonrpc: "2.0",
                        id: null,
                        error: {
                            code: -32002,
                            message: `Monthly MCP tool call quota exceeded (${billingSnap.usage.mcpCalls}/${billingSnap.limits.maxMcpCallsPerMonth}). Upgrade workspace plan.`,
                            data: {
                                code: "QUOTA_EXCEEDED",
                                quota: "mcpCalls",
                                limit: billingSnap.limits.maxMcpCallsPerMonth,
                                current: billingSnap.usage.mcpCalls,
                            },
                        },
                    });
                    return;
                }
            }
            recordWorkspaceUsageDelta(runtime.id, {mcpCallsDelta: 1});
            try {
                const rpc = await readJsonBody<JsonRpcRequest>(req);
                const isReadOnlyMcp = auth.isReadOnlyMcpCall(rpc.method, rpc.params);
                if (!canMutateWorkspace(actor) && !isReadOnlyMcp) {
                    sendJson(res, 403, {
                        jsonrpc: "2.0",
                        id: rpc.id ?? null,
                        error: {code: -32003, message: "Forbidden: viewer role cannot execute mutating MCP tools"},
                    });
                    return;
                }
                if (actor.kind === "user") {
                    for (const targetUnitId of extractMcpTargetUnitIds(rpc)) {
                        if (!checkRestrictedUnitAccess(runtime, actor, targetUnitId, !isReadOnlyMcp)) {
                            sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
                            return;
                        }
                    }
                }
                const actorToolset = actor.kind === "user" ? undefined : actor.toolset;
                const toolset =
                    actorToolset ??
                    url.searchParams.get("toolset") ??
                    (typeof req.headers["x-mcp-toolset"] === "string" ? req.headers["x-mcp-toolset"] : undefined) ??
                    process.env.OFFICE_MCP_TOOLSET ??
                    undefined;
                sendJson(res, 200, mcp.handle(rpc, {toolset, actor: actor.actor}));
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
            if (!checkRestrictedUnitAccess(runtime, actor, sheetId, action === "ops" && req.method === "POST")) {
                sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
                return;
            }
            const room = sheets.getOrCreate(sheetId);

            if (req.method === "GET" && action === "ops") {
                const since = Math.max(0, Number(url.searchParams.get("since") ?? "0") || 0);
                const ops = since > 0 ? room.opsLog.slice(since) : room.opsLog;
                sendJson(res, 200, {total: room.opsLog.length, ops});
                return;
            }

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
        const match = /^\/api\/docs\/([^/]+)\/(stream|events|changes|ack|presence|leave)$/.exec(effectivePath);
        if (!match) {
            sendJson(res, 404, {error: "Not found"});
            return;
        }

        const docId = decodeURIComponent(match[1]);
        const action = match[2];
        if (!checkRestrictedUnitAccess(runtime, actor, docId, action === "changes")) {
            sendJson(res, 403, {error: "Forbidden: restricted unit access denied"});
            return;
        }
        const schemaHeader = (req.headers["x-doc-sync-schema"] as string | undefined)
            ?? url.searchParams.get("schemaVersion")
            ?? undefined;
        const hub = store.getOrCreate(docId, schemaHeader);

        if (req.method === "GET" && action === "events") {
            const since = Number(url.searchParams.get("since") ?? "0") || 0;
            const epoch = url.searchParams.get("epoch") ?? undefined;
            const includeHello = url.searchParams.get("hello") === "1";
            const events: ServerEvent[] = [];
            if (includeHello) {
                const hello = hub.hello(since, epoch);
                events.push(hello);
                if (hello.type === "hello" && hello.snapshot === null) {
                    for (const envelope of hub.since(since)) {
                        events.push({type: "change", envelope});
                    }
                }
            } else if (epoch && epoch !== hub.epoch) {
                events.push(hub.hello(since, epoch));
            } else {
                for (const envelope of hub.since(since)) {
                    events.push({type: "change", envelope});
                }
            }
            sendJson(res, 200, {epoch: hub.epoch, events});
            return;
        }

        if (req.method === "GET" && action === "stream") {
            const since = Number(url.searchParams.get("since") ?? "0") || 0;
            const streamActor = url.searchParams.get("actor") ?? "";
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

            if (streamActor) hub.connect(streamActor, since);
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
                if (streamActor) {
                    hub.disconnect(streamActor);
                    hub.dropPresence(streamActor);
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
        blobStorage,
        sqlite: sqliteStore,
        blobs: blobStore,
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
                server.closeIdleConnections?.();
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
