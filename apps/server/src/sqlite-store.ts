import crypto from "node:crypto";
import fs from "node:fs";
import {createRequire} from "node:module";
import path from "node:path";
import {defaultPolicyForTier} from "@barocss/office-schemas";
import type {
    TeamspaceRecord,
    WorkspaceAuditEntry,
    WorkspaceMember,
    WorkspacePolicy,
    WorkspaceProfile,
    WorkspaceTier,
} from "@barocss/office-schemas";

export type StorageMode = "json" | "sqlite";

export interface WorkspaceRecord {
    id: string;
    name: string;
    tier: WorkspaceTier;
    profile: WorkspaceProfile;
    createdAt: string;
}

export interface WorkspaceCreateOptions {
    tier?: WorkspaceTier;
    description?: string;
    icon?: WorkspaceProfile["icon"];
    teamspaces?: TeamspaceRecord[];
    members?: WorkspaceMember[];
    policy?: Partial<WorkspacePolicy>;
    profile?: Partial<WorkspaceProfile>;
}

export type WorkspaceProfilePatch = Partial<
    Pick<WorkspaceProfile, "name" | "tier" | "description" | "icon" | "teamspaces" | "members">
> & {
    policy?: Partial<WorkspacePolicy>;
};

export interface StoreBackendOptions {
    sqliteStore?: SqliteWorkspaceStore;
    workspaceId?: string;
}

export function isWorkspaceTier(value: unknown): value is WorkspaceTier {
    return value === "personal" || value === "team" || value === "company";
}

export function defaultIconForTier(tier: WorkspaceTier): WorkspaceProfile["icon"] {
    if (tier === "personal") return "user";
    if (tier === "company") return "building";
    return "users";
}

function isProfileIcon(value: unknown): value is WorkspaceProfile["icon"] {
    return value === "user" || value === "users" || value === "building";
}

export function normalizePolicyForTier(
    tier: WorkspaceTier,
    rawPolicy?: Partial<WorkspacePolicy> | null,
): WorkspacePolicy {
    const base = defaultPolicyForTier(tier);
    if (!rawPolicy || typeof rawPolicy !== "object") return base;
    return {
        requireWorktreeForAgents:
            typeof rawPolicy.requireWorktreeForAgents === "boolean"
                ? rawPolicy.requireWorktreeForAgents
                : base.requireWorktreeForAgents,
        allowExternalShare:
            typeof rawPolicy.allowExternalShare === "boolean"
                ? rawPolicy.allowExternalShare
                : base.allowExternalShare,
        allowAgentAccessRestricted:
            typeof rawPolicy.allowAgentAccessRestricted === "boolean"
                ? rawPolicy.allowAgentAccessRestricted
                : base.allowAgentAccessRestricted,
        enforceSpecSignoff:
            typeof rawPolicy.enforceSpecSignoff === "boolean"
                ? rawPolicy.enforceSpecSignoff
                : base.enforceSpecSignoff,
        defaultClassification:
            rawPolicy.defaultClassification === "public" ||
            rawPolicy.defaultClassification === "internal" ||
            rawPolicy.defaultClassification === "confidential" ||
            rawPolicy.defaultClassification === "restricted"
                ? rawPolicy.defaultClassification
                : base.defaultClassification,
        orgConstitution: Array.isArray(rawPolicy.orgConstitution)
            ? rawPolicy.orgConstitution.map(String)
            : [...base.orgConstitution],
    };
}

export function buildWorkspaceProfile(input: {
    id: string;
    name: string;
    tier?: WorkspaceTier;
    description?: string;
    icon?: WorkspaceProfile["icon"];
    teamspaces?: TeamspaceRecord[];
    members?: WorkspaceMember[];
    policy?: Partial<WorkspacePolicy>;
    profile?: Partial<WorkspaceProfile>;
    createdAt?: string;
    updatedAt?: string;
}): WorkspaceProfile {
    const p = input.profile ?? {};
    const tier: WorkspaceTier = isWorkspaceTier(input.tier)
        ? input.tier
        : isWorkspaceTier(p.tier)
          ? p.tier
          : "team";
    const createdAt =
        typeof input.createdAt === "string" && input.createdAt
            ? input.createdAt
            : typeof p.createdAt === "string" && p.createdAt
              ? p.createdAt
              : new Date().toISOString();
    const updatedAt =
        typeof input.updatedAt === "string" && input.updatedAt
            ? input.updatedAt
            : typeof p.updatedAt === "string" && p.updatedAt
              ? p.updatedAt
              : createdAt;
    const mergedPolicyPatch: Partial<WorkspacePolicy> | undefined =
        p.policy || input.policy ? {...(p.policy ?? {}), ...(input.policy ?? {})} : undefined;
    const iconCandidate = input.icon ?? p.icon;
    return {
        id: input.id,
        name: input.name,
        tier,
        description:
            typeof input.description === "string"
                ? input.description
                : typeof p.description === "string"
                  ? p.description
                  : "",
        icon: isProfileIcon(iconCandidate) ? iconCandidate : defaultIconForTier(tier),
        teamspaces: Array.isArray(input.teamspaces)
            ? structuredClone(input.teamspaces)
            : Array.isArray(p.teamspaces)
              ? structuredClone(p.teamspaces)
              : [],
        members: Array.isArray(input.members)
            ? structuredClone(input.members)
            : Array.isArray(p.members)
              ? structuredClone(p.members)
              : [],
        policy: normalizePolicyForTier(tier, mergedPolicyPatch),
        createdAt,
        updatedAt,
    };
}

export function applyWorkspaceProfilePatch(
    existing: WorkspaceProfile,
    patch: WorkspaceProfilePatch,
): WorkspaceProfile {
    const nextTier: WorkspaceTier = isWorkspaceTier(patch.tier) ? patch.tier : existing.tier;
    const tierChanged = nextTier !== existing.tier;
    const nextName =
        typeof patch.name === "string" && patch.name.trim() ? patch.name.trim() : existing.name;
    const nextDescription =
        typeof patch.description === "string" ? patch.description : existing.description;
    const nextIcon = isProfileIcon(patch.icon)
        ? patch.icon
        : tierChanged && existing.icon === defaultIconForTier(existing.tier)
          ? defaultIconForTier(nextTier)
          : existing.icon;
    const nextTeamspaces = Array.isArray(patch.teamspaces)
        ? structuredClone(patch.teamspaces)
        : existing.teamspaces;
    const nextMembers = Array.isArray(patch.members)
        ? structuredClone(patch.members)
        : existing.members;
    const nextPolicy = tierChanged
        ? normalizePolicyForTier(nextTier, patch.policy)
        : normalizePolicyForTier(
              nextTier,
              patch.policy ? {...existing.policy, ...patch.policy} : existing.policy,
          );
    return {
        ...existing,
        name: nextName,
        tier: nextTier,
        description: nextDescription,
        icon: nextIcon,
        teamspaces: nextTeamspaces,
        members: nextMembers,
        policy: nextPolicy,
        updatedAt: new Date().toISOString(),
    };
}

interface SqliteRunResult {
    changes: number | bigint;
    lastInsertRowid: number | bigint;
}

interface SqliteStatementLike {
    run(...params: unknown[]): SqliteRunResult;
    get(...params: unknown[]): Record<string, unknown> | undefined;
    all(...params: unknown[]): Array<Record<string, unknown>>;
}

interface SqliteDatabaseLike {
    exec(sql: string): void;
    prepare(sql: string): SqliteStatementLike;
    close(): void;
}

interface SqliteModuleLike {
    DatabaseSync: new (location: string) => SqliteDatabaseLike;
}

const nodeRequire = createRequire(import.meta.url);

function loadNodeSqlite(): SqliteModuleLike {
    return nodeRequire("node:sqlite") as SqliteModuleLike;
}

/**
 * Zero-dependency SQLite persistence adapter built on Node's built-in `node:sqlite` (`DatabaseSync`).
 * Stores tenant workspaces, 3-tier governance profiles, audit logs, and namespaced JSON blobs atomically inside `office.sqlite`.
 */
export class SqliteWorkspaceStore {
    readonly dbPath: string;
    private readonly db: SqliteDatabaseLike;
    private closed = false;

    private readonly stmtListWorkspaces: SqliteStatementLike;
    private readonly stmtGetWorkspace: SqliteStatementLike;
    private readonly stmtInsertWorkspace: SqliteStatementLike;
    private readonly stmtUpdateWorkspace: SqliteStatementLike;
    private readonly stmtDeleteWorkspace: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceBlobs: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceAudit: SqliteStatementLike;
    private readonly stmtInsertAudit: SqliteStatementLike;
    private readonly stmtListAudit: SqliteStatementLike;
    private readonly stmtGetBlob: SqliteStatementLike;
    private readonly stmtSetBlob: SqliteStatementLike;
    private readonly stmtListBlobs: SqliteStatementLike;
    private readonly stmtListBlobKeys: SqliteStatementLike;
    private readonly stmtDeleteBlob: SqliteStatementLike;

    constructor(dataDir: string | null = null, options: {filename?: string} = {}) {
        if (dataDir) {
            fs.mkdirSync(dataDir, {recursive: true});
            this.dbPath = path.join(dataDir, options.filename ?? "office.sqlite");
        } else {
            this.dbPath = ":memory:";
        }

        const {DatabaseSync} = loadNodeSqlite();
        this.db = new DatabaseSync(this.dbPath);

        if (this.dbPath !== ":memory:") {
            this.db.exec("PRAGMA journal_mode = WAL;");
        }
        this.db.exec("PRAGMA synchronous = NORMAL;");
        this.db.exec(`
            CREATE TABLE IF NOT EXISTS workspaces (
                id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS kv_blobs (
                workspace_id TEXT NOT NULL,
                namespace TEXT NOT NULL,
                key TEXT NOT NULL,
                value_json TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (workspace_id, namespace, key)
            );
            CREATE TABLE IF NOT EXISTS audit_logs (
                id TEXT PRIMARY KEY,
                workspace_id TEXT NOT NULL,
                timestamp TEXT NOT NULL,
                actor TEXT NOT NULL,
                actor_kind TEXT NOT NULL,
                action TEXT NOT NULL,
                target_id TEXT,
                detail TEXT NOT NULL,
                outcome TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_audit_ws_ts ON audit_logs (workspace_id, timestamp DESC);
        `);

        // Migration-safe upgrade for existing SQLite databases created before v2.0 tiers
        try {
            this.db.exec("ALTER TABLE workspaces ADD COLUMN tier TEXT NOT NULL DEFAULT 'team';");
        } catch {
            // Column already exists
        }
        try {
            this.db.exec("ALTER TABLE workspaces ADD COLUMN profile_json TEXT NOT NULL DEFAULT '{}';");
        } catch {
            // Column already exists
        }

        this.stmtListWorkspaces = this.db.prepare(
            "SELECT id, name, created_at, tier, profile_json FROM workspaces ORDER BY CASE WHEN id = 'default' THEN 0 ELSE 1 END, created_at ASC, id ASC",
        );
        this.stmtGetWorkspace = this.db.prepare(
            "SELECT id, name, created_at, tier, profile_json FROM workspaces WHERE id = ?",
        );
        this.stmtInsertWorkspace = this.db.prepare(
            "INSERT OR IGNORE INTO workspaces (id, name, created_at, tier, profile_json) VALUES (?, ?, ?, ?, ?)",
        );
        this.stmtUpdateWorkspace = this.db.prepare(
            "UPDATE workspaces SET name = ?, tier = ?, profile_json = ? WHERE id = ?",
        );
        this.stmtDeleteWorkspace = this.db.prepare(
            "DELETE FROM workspaces WHERE id = ?",
        );
        this.stmtDeleteWorkspaceBlobs = this.db.prepare(
            "DELETE FROM kv_blobs WHERE workspace_id = ?",
        );
        this.stmtDeleteWorkspaceAudit = this.db.prepare(
            "DELETE FROM audit_logs WHERE workspace_id = ?",
        );
        this.stmtInsertAudit = this.db.prepare(`
            INSERT INTO audit_logs (id, workspace_id, timestamp, actor, actor_kind, action, target_id, detail, outcome)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        `);
        this.stmtListAudit = this.db.prepare(`
            SELECT id, workspace_id, timestamp, actor, actor_kind, action, target_id, detail, outcome
            FROM audit_logs
            WHERE workspace_id = ?
            ORDER BY timestamp DESC, rowid DESC
            LIMIT ?
        `);
        this.stmtGetBlob = this.db.prepare(
            "SELECT value_json FROM kv_blobs WHERE workspace_id = ? AND namespace = ? AND key = ?",
        );
        this.stmtSetBlob = this.db.prepare(`
            INSERT INTO kv_blobs (workspace_id, namespace, key, value_json, updated_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(workspace_id, namespace, key)
            DO UPDATE SET value_json = excluded.value_json, updated_at = excluded.updated_at
        `);
        this.stmtListBlobs = this.db.prepare(
            "SELECT key, value_json FROM kv_blobs WHERE workspace_id = ? AND namespace = ? ORDER BY key ASC",
        );
        this.stmtListBlobKeys = this.db.prepare(
            "SELECT key FROM kv_blobs WHERE workspace_id = ? AND namespace = ? ORDER BY key ASC",
        );
        this.stmtDeleteBlob = this.db.prepare(
            "DELETE FROM kv_blobs WHERE workspace_id = ? AND namespace = ? AND key = ?",
        );

        this.ensureWorkspace("default", "Default Workspace");
    }

    private rowToWorkspaceRecord(row: Record<string, unknown>): WorkspaceRecord {
        const id = String(row.id);
        const name = String(row.name);
        const createdAt = String(row.created_at);
        const tier: WorkspaceTier = isWorkspaceTier(row.tier) ? row.tier : "team";
        let parsedProfile: Partial<WorkspaceProfile> = {};
        if (typeof row.profile_json === "string" && row.profile_json.trim()) {
            try {
                const candidate = JSON.parse(row.profile_json) as unknown;
                if (candidate && typeof candidate === "object" && !Array.isArray(candidate)) {
                    parsedProfile = candidate as Partial<WorkspaceProfile>;
                }
            } catch {
                // Fall back to reconstructed profile
            }
        }
        const profile = buildWorkspaceProfile({
            id,
            name,
            tier,
            profile: parsedProfile,
            createdAt,
        });
        return {
            id,
            name,
            tier: profile.tier,
            profile,
            createdAt,
        };
    }

    listWorkspaces(): WorkspaceRecord[] {
        const rows = this.stmtListWorkspaces.all();
        return rows.map(row => this.rowToWorkspaceRecord(row));
    }

    getWorkspace(id: string): WorkspaceRecord | null {
        const row = this.stmtGetWorkspace.get(id);
        if (!row) return null;
        return this.rowToWorkspaceRecord(row);
    }

    ensureWorkspace(
        id: string,
        name?: string,
        options: WorkspaceCreateOptions = {},
    ): WorkspaceRecord {
        const existing = this.getWorkspace(id);
        if (existing) return existing;
        const wsName =
            name && name.trim()
                ? name.trim()
                : typeof options.profile?.name === "string" && options.profile.name.trim()
                  ? options.profile.name.trim()
                  : id === "default"
                    ? "Default Workspace"
                    : id;
        const createdAt = new Date().toISOString();
        const profile = buildWorkspaceProfile({
            id,
            name: wsName,
            tier: options.tier,
            description: options.description,
            icon: options.icon,
            teamspaces: options.teamspaces,
            members: options.members,
            policy: options.policy,
            profile: options.profile,
            createdAt,
            updatedAt: createdAt,
        });
        this.stmtInsertWorkspace.run(id, wsName, createdAt, profile.tier, JSON.stringify(profile));
        return (
            this.getWorkspace(id) ?? {
                id,
                name: wsName,
                tier: profile.tier,
                profile,
                createdAt,
            }
        );
    }

    createWorkspace(
        id: string,
        name?: string,
        options: WorkspaceCreateOptions = {},
    ): WorkspaceRecord {
        return this.ensureWorkspace(id, name, options);
    }

    updateWorkspaceProfile(id: string, patch: WorkspaceProfilePatch): WorkspaceRecord | null {
        const existing = this.getWorkspace(id);
        if (!existing) return null;
        const nextProfile = applyWorkspaceProfilePatch(existing.profile, patch);
        this.stmtUpdateWorkspace.run(
            nextProfile.name,
            nextProfile.tier,
            JSON.stringify(nextProfile),
            id,
        );
        return this.getWorkspace(id);
    }

    recordAudit(
        entry: Omit<WorkspaceAuditEntry, "id" | "timestamp"> & {id?: string; timestamp?: string},
    ): WorkspaceAuditEntry {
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
        this.stmtInsertAudit.run(
            record.id,
            record.workspaceId,
            record.timestamp,
            record.actor,
            record.actorKind,
            record.action,
            record.targetId ?? null,
            record.detail,
            record.outcome,
        );
        return record;
    }

    listAuditLogs(workspaceId: string, limit = 100): WorkspaceAuditEntry[] {
        const safeLimit = Number.isFinite(limit) ? Math.max(1, Math.min(1000, Math.floor(limit))) : 100;
        const rows = this.stmtListAudit.all(workspaceId, safeLimit);
        return rows.map(row => ({
            id: String(row.id),
            workspaceId: String(row.workspace_id),
            timestamp: String(row.timestamp),
            actor: String(row.actor),
            actorKind: row.actor_kind === "agent" ? "agent" : "human",
            action: String(row.action) as WorkspaceAuditEntry["action"],
            ...(row.target_id !== null && row.target_id !== undefined ? {targetId: String(row.target_id)} : {}),
            detail: String(row.detail),
            outcome: row.outcome === "blocked" ? "blocked" : "allowed",
        }));
    }

    deleteWorkspace(id: string): boolean {
        this.db.exec("BEGIN");
        try {
            this.stmtDeleteWorkspaceBlobs.run(id);
            this.stmtDeleteWorkspaceAudit.run(id);
            const result = this.stmtDeleteWorkspace.run(id);
            this.db.exec("COMMIT");
            return Number(result.changes) > 0;
        } catch (error) {
            this.db.exec("ROLLBACK");
            throw error;
        }
    }

    getBlob<T>(workspaceId: string, namespace: string, key: string): T | null {
        const row = this.stmtGetBlob.get(workspaceId, namespace, key);
        if (!row) return null;
        return JSON.parse(String(row.value_json)) as T;
    }

    setBlob(workspaceId: string, namespace: string, key: string, value: unknown): void {
        const updatedAt = new Date().toISOString();
        this.stmtSetBlob.run(workspaceId, namespace, key, JSON.stringify(value), updatedAt);
    }

    listBlobs<T>(workspaceId: string, namespace: string): Array<{key: string; value: T}> {
        const rows = this.stmtListBlobs.all(workspaceId, namespace);
        return rows.map(row => ({
            key: String(row.key),
            value: JSON.parse(String(row.value_json)) as T,
        }));
    }

    listBlobKeys(workspaceId: string, namespace: string): string[] {
        const rows = this.stmtListBlobKeys.all(workspaceId, namespace);
        return rows.map(row => String(row.key));
    }

    deleteBlob(workspaceId: string, namespace: string, key: string): void {
        this.stmtDeleteBlob.run(workspaceId, namespace, key);
    }

    close(): void {
        if (this.closed) return;
        this.closed = true;
        this.db.close();
    }
}
