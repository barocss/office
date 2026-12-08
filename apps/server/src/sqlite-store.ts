import crypto from "node:crypto";
import fs from "node:fs";
import {createRequire} from "node:module";
import path from "node:path";
import {defaultPolicyForTier} from "@barocss/office-schemas";
import type {
    TeamspaceRecord,
    WorkspaceAuditEntry,
    WorkspaceMember,
    WorkspaceMemberRole,
    WorkspacePolicy,
    WorkspaceProfile,
    WorkspaceTier,
} from "@barocss/office-schemas";
import type {
    AgentTokenRecord,
    AgentTokenRole,
    AuthTokenKind,
    CreateAgentTokenInput,
    CreateInvitationInput,
    CreateSessionInput,
    CreateShareLinkInput,
    CreateUserInput,
    DatabaseAdapter,
    DeleteUserAccountResult,
    InvitationRecord,
    MembershipRecord,
    SessionRecord,
    SetUnitAclInput,
    ShareLinkRecord,
    UnitAclPermission,
    UnitAclRecord,
    UpsertMembershipInput,
    UpsertWorkspaceSubscriptionInput,
    UserAccountExport,
    UserRecord,
    UserWithPasswordHash,
    WorkspaceMonthlyUsageRecord,
    WorkspaceSubscriptionRecord,
} from "./adapters/types.ts";

export type {
    AgentTokenRecord,
    AgentTokenRole,
    AuthTokenKind,
    CreateAgentTokenInput,
    CreateInvitationInput,
    CreateSessionInput,
    CreateShareLinkInput,
    CreateUserInput,
    DatabaseAdapter,
    DeleteUserAccountResult,
    InvitationRecord,
    MembershipRecord,
    SessionRecord,
    SetUnitAclInput,
    ShareLinkRecord,
    UnitAclPermission,
    UnitAclRecord,
    UpsertMembershipInput,
    UpsertWorkspaceSubscriptionInput,
    UserAccountExport,
    UserRecord,
    UserWithPasswordHash,
    WorkspaceMonthlyUsageRecord,
    WorkspaceSubscriptionRecord,
} from "./adapters/types.ts";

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

const AVATAR_COLOR_PALETTE = [
    "#2563eb",
    "#7c3aed",
    "#059669",
    "#d97706",
    "#dc2626",
    "#0891b2",
    "#4f46e5",
    "#db2777",
] as const;

function pickAvatarColor(seed: string): string {
    let hash = 0;
    for (let i = 0; i < seed.length; i++) {
        hash = (hash * 31 + seed.charCodeAt(i)) >>> 0;
    }
    return AVATAR_COLOR_PALETTE[hash % AVATAR_COLOR_PALETTE.length] ?? "#2563eb";
}

function normalizeMemberRole(value: unknown): WorkspaceMemberRole {
    if (value === "owner" || value === "admin" || value === "editor" || value === "viewer") {
        return value;
    }
    return "viewer";
}

function normalizeAgentTokenRole(value: unknown): AgentTokenRole {
    if (value === "admin" || value === "editor" || value === "viewer") {
        return value;
    }
    return "viewer";
}

function normalizeUnitAclPermission(value: unknown): UnitAclPermission {
    return value === "write" ? "write" : "read";
}

function parseTeamspaceIdsJson(raw: unknown): string[] {
    if (typeof raw !== "string" || !raw.trim()) return [];
    try {
        const parsed = JSON.parse(raw) as unknown;
        if (Array.isArray(parsed)) {
            return Array.from(new Set(parsed.map(String)));
        }
    } catch {
        // Fall back to empty list
    }
    return [];
}

/**
 * Zero-dependency SQLite persistence adapter built on Node's built-in `node:sqlite` (`DatabaseSync`).
 * Stores tenant workspaces, 3-tier governance profiles, auth/RBAC tables, audit logs, and namespaced JSON blobs atomically inside `office.sqlite`.
 */
export class SqliteWorkspaceStore implements DatabaseAdapter {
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
    private readonly stmtDeleteWorkspaceMembers: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceInvitations: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceAgentTokens: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceUnitAcl: SqliteStatementLike;
    private readonly stmtInsertAudit: SqliteStatementLike;
    private readonly stmtListAudit: SqliteStatementLike;
    private readonly stmtGetBlob: SqliteStatementLike;
    private readonly stmtSetBlob: SqliteStatementLike;
    private readonly stmtListBlobs: SqliteStatementLike;
    private readonly stmtListBlobKeys: SqliteStatementLike;
    private readonly stmtDeleteBlob: SqliteStatementLike;

    private readonly stmtCountUsers: SqliteStatementLike;
    private readonly stmtInsertUser: SqliteStatementLike;
    private readonly stmtFindUserByEmail: SqliteStatementLike;
    private readonly stmtFindUserById: SqliteStatementLike;
    private readonly stmtUpdateUserPasswordHash: SqliteStatementLike;
    private readonly stmtMarkUserEmailVerified: SqliteStatementLike;
    private readonly stmtFindAuthIdentity: SqliteStatementLike;
    private readonly stmtLinkAuthIdentity: SqliteStatementLike;
    private readonly stmtInsertAuthToken: SqliteStatementLike;
    private readonly stmtGetAuthToken: SqliteStatementLike;
    private readonly stmtMarkAuthTokenUsed: SqliteStatementLike;
    private readonly stmtDeleteUserAuthTokens: SqliteStatementLike;
    private readonly stmtDeleteUser: SqliteStatementLike;

    private readonly stmtInsertSession: SqliteStatementLike;
    private readonly stmtGetSessionWithUser: SqliteStatementLike;
    private readonly stmtDeleteSession: SqliteStatementLike;
    private readonly stmtListUserSessions: SqliteStatementLike;
    private readonly stmtDeleteUserSessions: SqliteStatementLike;
    private readonly stmtDeleteUserAuthIdentities: SqliteStatementLike;
    private readonly stmtDeleteUserMemberships: SqliteStatementLike;
    private readonly stmtDeleteUserUnitAcl: SqliteStatementLike;
    private readonly stmtCountOtherWorkspaceMembers: SqliteStatementLike;
    private readonly stmtListAgentTokensByCreator: SqliteStatementLike;
    private readonly stmtDeleteAgentTokensByCreator: SqliteStatementLike;
    private readonly stmtListInvitationsByInviter: SqliteStatementLike;
    private readonly stmtDeleteInvitationsForUser: SqliteStatementLike;
    private readonly stmtListUserAuditLogs: SqliteStatementLike;

    private readonly stmtUpsertMembership: SqliteStatementLike;
    private readonly stmtGetMembership: SqliteStatementLike;
    private readonly stmtListMemberships: SqliteStatementLike;
    private readonly stmtDeleteMembership: SqliteStatementLike;
    private readonly stmtListWorkspacesForUser: SqliteStatementLike;

    private readonly stmtInsertInvitation: SqliteStatementLike;
    private readonly stmtGetInvitationByTokenHash: SqliteStatementLike;
    private readonly stmtListInvitations: SqliteStatementLike;
    private readonly stmtMarkInvitationAccepted: SqliteStatementLike;

    private readonly stmtInsertAgentToken: SqliteStatementLike;
    private readonly stmtListAgentTokens: SqliteStatementLike;
    private readonly stmtVerifyAgentToken: SqliteStatementLike;
    private readonly stmtRevokeAgentToken: SqliteStatementLike;

    private readonly stmtSetUnitAcl: SqliteStatementLike;
    private readonly stmtGetUnitAcl: SqliteStatementLike;

    private readonly stmtInsertShareLink: SqliteStatementLike;
    private readonly stmtListShareLinks: SqliteStatementLike;
    private readonly stmtListShareLinksForUnit: SqliteStatementLike;
    private readonly stmtFindShareLinkByToken: SqliteStatementLike;
    private readonly stmtRevokeShareLink: SqliteStatementLike;
    private readonly stmtIncrementShareViewCount: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceShareLinks: SqliteStatementLike;

    private readonly stmtGetSubscription: SqliteStatementLike;
    private readonly stmtUpsertSubscription: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceSubscription: SqliteStatementLike;
    private readonly stmtGetMonthlyUsage: SqliteStatementLike;
    private readonly stmtUpsertMonthlyUsage: SqliteStatementLike;
    private readonly stmtDeleteWorkspaceUsage: SqliteStatementLike;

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
            CREATE TABLE IF NOT EXISTS schema_migrations (
                version INTEGER PRIMARY KEY,
                name TEXT NOT NULL,
                applied_at TEXT NOT NULL
            );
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

            CREATE TABLE IF NOT EXISTS users (
                id TEXT PRIMARY KEY,
                email TEXT UNIQUE NOT NULL,
                name TEXT NOT NULL,
                avatar_color TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS auth_identities (
                id TEXT PRIMARY KEY,
                user_id TEXT NOT NULL,
                provider TEXT NOT NULL,
                provider_sub TEXT NOT NULL,
                created_at TEXT NOT NULL,
                UNIQUE(provider, provider_sub)
            );
            CREATE INDEX IF NOT EXISTS idx_auth_identities_user ON auth_identities (user_id);

            CREATE TABLE IF NOT EXISTS sessions (
                token_hash TEXT PRIMARY KEY,
                user_id TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                ip TEXT,
                user_agent TEXT,
                created_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_sessions_user ON sessions (user_id);
            CREATE INDEX IF NOT EXISTS idx_sessions_expires ON sessions (expires_at);

            CREATE TABLE IF NOT EXISTS workspace_members (
                workspace_id TEXT NOT NULL,
                user_id TEXT NOT NULL,
                role TEXT NOT NULL,
                teamspace_ids_json TEXT NOT NULL DEFAULT '[]',
                added_at TEXT NOT NULL,
                PRIMARY KEY (workspace_id, user_id)
            );
            CREATE INDEX IF NOT EXISTS idx_workspace_members_user ON workspace_members (user_id);

            CREATE TABLE IF NOT EXISTS invitations (
                token_hash TEXT PRIMARY KEY,
                id TEXT UNIQUE NOT NULL,
                workspace_id TEXT NOT NULL,
                email TEXT NOT NULL,
                role TEXT NOT NULL,
                invited_by TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                accepted_at TEXT,
                created_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_invitations_ws ON invitations (workspace_id, created_at DESC);

            CREATE TABLE IF NOT EXISTS agent_tokens (
                id TEXT PRIMARY KEY,
                workspace_id TEXT NOT NULL,
                name TEXT NOT NULL,
                actor TEXT NOT NULL,
                role TEXT NOT NULL,
                toolset TEXT,
                token_hash TEXT UNIQUE NOT NULL,
                created_by TEXT NOT NULL,
                created_at TEXT NOT NULL,
                revoked_at TEXT
            );
            CREATE INDEX IF NOT EXISTS idx_agent_tokens_ws ON agent_tokens (workspace_id, created_at DESC);

            CREATE TABLE IF NOT EXISTS unit_acl (
                workspace_id TEXT NOT NULL,
                unit_id TEXT NOT NULL,
                user_id TEXT NOT NULL,
                permission TEXT NOT NULL,
                PRIMARY KEY (workspace_id, unit_id, user_id)
            );
            CREATE INDEX IF NOT EXISTS idx_unit_acl_ws_unit ON unit_acl (workspace_id, unit_id);

            CREATE TABLE IF NOT EXISTS share_links (
                id TEXT PRIMARY KEY,
                token TEXT UNIQUE NOT NULL,
                workspace_id TEXT NOT NULL,
                unit_id TEXT NOT NULL,
                title TEXT NOT NULL,
                kind TEXT NOT NULL,
                created_by TEXT NOT NULL,
                expires_at TEXT,
                revoked_at TEXT,
                view_count INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_share_links_ws ON share_links (workspace_id, created_at DESC);
            CREATE INDEX IF NOT EXISTS idx_share_links_token ON share_links (token);

            CREATE TABLE IF NOT EXISTS auth_tokens (
                token_hash TEXT PRIMARY KEY,
                user_id TEXT NOT NULL,
                kind TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                used_at TEXT,
                created_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_auth_tokens_user ON auth_tokens (user_id, kind);

            CREATE TABLE IF NOT EXISTS workspace_subscriptions (
                workspace_id TEXT PRIMARY KEY,
                provider TEXT NOT NULL,
                plan TEXT NOT NULL,
                status TEXT NOT NULL,
                customer_id TEXT,
                subscription_id TEXT,
                seats INTEGER,
                current_period_end TEXT,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS workspace_usage_monthly (
                workspace_id TEXT NOT NULL,
                period_ym TEXT NOT NULL,
                mcp_calls INTEGER NOT NULL DEFAULT 0,
                blob_bytes INTEGER NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (workspace_id, period_ym)
            );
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
        try {
            this.db.exec("ALTER TABLE users ADD COLUMN email_verified_at TEXT;");
        } catch {
            // Column already exists
        }

        const appliedAt = new Date().toISOString();
        const stmtRecordMigration = this.db.prepare(
            "INSERT OR IGNORE INTO schema_migrations (version, name, applied_at) VALUES (?, ?, ?)",
        );
        stmtRecordMigration.run(1, "v1_core_workspace_and_kv", appliedAt);
        stmtRecordMigration.run(2, "v2_workspace_tiers_and_audit", appliedAt);
        stmtRecordMigration.run(3, "v3_self_hosting_auth_memberships_acl", appliedAt);
        stmtRecordMigration.run(4, "v4_public_share_links", appliedAt);
        stmtRecordMigration.run(5, "v5_oauth_identities_and_auth_tokens", appliedAt);
        stmtRecordMigration.run(6, "v6_billing_subscriptions_and_usage", appliedAt);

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
        this.stmtDeleteWorkspaceMembers = this.db.prepare(
            "DELETE FROM workspace_members WHERE workspace_id = ?",
        );
        this.stmtDeleteWorkspaceInvitations = this.db.prepare(
            "DELETE FROM invitations WHERE workspace_id = ?",
        );
        this.stmtDeleteWorkspaceAgentTokens = this.db.prepare(
            "DELETE FROM agent_tokens WHERE workspace_id = ?",
        );
        this.stmtDeleteWorkspaceUnitAcl = this.db.prepare(
            "DELETE FROM unit_acl WHERE workspace_id = ?",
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

        this.stmtCountUsers = this.db.prepare("SELECT COUNT(*) AS count FROM users");
        this.stmtInsertUser = this.db.prepare(`
            INSERT INTO users (id, email, name, avatar_color, password_hash, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
        `);
        this.stmtFindUserByEmail = this.db.prepare(`
            SELECT id, email, name, avatar_color, password_hash, email_verified_at, created_at
            FROM users
            WHERE email = ?
        `);
        this.stmtFindUserById = this.db.prepare(`
            SELECT id, email, name, avatar_color, email_verified_at, created_at
            FROM users
            WHERE id = ?
        `);
        this.stmtUpdateUserPasswordHash = this.db.prepare(
            "UPDATE users SET password_hash = ? WHERE id = ?",
        );
        this.stmtMarkUserEmailVerified = this.db.prepare(
            "UPDATE users SET email_verified_at = ? WHERE id = ?",
        );
        this.stmtFindAuthIdentity = this.db.prepare(
            "SELECT user_id FROM auth_identities WHERE provider = ? AND provider_sub = ?",
        );
        this.stmtLinkAuthIdentity = this.db.prepare(`
            INSERT OR IGNORE INTO auth_identities (id, user_id, provider, provider_sub, created_at)
            VALUES (?, ?, ?, ?, ?)
        `);
        this.stmtInsertAuthToken = this.db.prepare(`
            INSERT INTO auth_tokens (token_hash, user_id, kind, expires_at, used_at, created_at)
            VALUES (?, ?, ?, ?, NULL, ?)
        `);
        this.stmtGetAuthToken = this.db.prepare(`
            SELECT token_hash, user_id, kind, expires_at, used_at
            FROM auth_tokens
            WHERE token_hash = ? AND kind = ?
        `);
        this.stmtMarkAuthTokenUsed = this.db.prepare(
            "UPDATE auth_tokens SET used_at = ? WHERE token_hash = ? AND used_at IS NULL",
        );
        this.stmtDeleteUserAuthTokens = this.db.prepare("DELETE FROM auth_tokens WHERE user_id = ?");
        this.stmtDeleteUser = this.db.prepare("DELETE FROM users WHERE id = ?");

        this.stmtInsertSession = this.db.prepare(`
            INSERT INTO sessions (token_hash, user_id, expires_at, ip, user_agent, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
        `);
        this.stmtGetSessionWithUser = this.db.prepare(`
            SELECT
                s.token_hash,
                s.user_id,
                s.expires_at,
                s.ip,
                s.user_agent,
                s.created_at AS s_created_at,
                u.id AS u_id,
                u.email AS u_email,
                u.name AS u_name,
                u.avatar_color AS u_avatar_color,
                u.email_verified_at AS u_email_verified_at,
                u.created_at AS u_created_at
            FROM sessions s
            INNER JOIN users u ON u.id = s.user_id
            WHERE s.token_hash = ?
        `);
        this.stmtDeleteSession = this.db.prepare("DELETE FROM sessions WHERE token_hash = ?");
        this.stmtListUserSessions = this.db.prepare(`
            SELECT expires_at, ip, user_agent, created_at
            FROM sessions
            WHERE user_id = ?
            ORDER BY created_at DESC
        `);
        this.stmtDeleteUserSessions = this.db.prepare("DELETE FROM sessions WHERE user_id = ?");
        this.stmtDeleteUserAuthIdentities = this.db.prepare("DELETE FROM auth_identities WHERE user_id = ?");
        this.stmtDeleteUserMemberships = this.db.prepare("DELETE FROM workspace_members WHERE user_id = ?");
        this.stmtDeleteUserUnitAcl = this.db.prepare("DELETE FROM unit_acl WHERE user_id = ?");
        this.stmtCountOtherWorkspaceMembers = this.db.prepare(
            "SELECT COUNT(*) AS count FROM workspace_members WHERE workspace_id = ? AND user_id != ?",
        );
        this.stmtListAgentTokensByCreator = this.db.prepare(`
            SELECT id, workspace_id, name, actor, role, toolset, created_by, created_at, revoked_at
            FROM agent_tokens
            WHERE created_by = ? OR created_by = ?
            ORDER BY created_at DESC, id ASC
        `);
        this.stmtDeleteAgentTokensByCreator = this.db.prepare(
            "DELETE FROM agent_tokens WHERE created_by = ? OR created_by = ?",
        );
        this.stmtListInvitationsByInviter = this.db.prepare(`
            SELECT id, workspace_id, email, role, invited_by, expires_at, accepted_at, created_at
            FROM invitations
            WHERE invited_by = ? OR invited_by = ?
            ORDER BY created_at DESC, id ASC
        `);
        this.stmtDeleteInvitationsForUser = this.db.prepare(
            "DELETE FROM invitations WHERE invited_by = ? OR invited_by = ? OR email = ?",
        );
        this.stmtListUserAuditLogs = this.db.prepare(`
            SELECT id, workspace_id, timestamp, actor, actor_kind, action, target_id, detail, outcome
            FROM audit_logs
            WHERE actor = ? OR target_id = ?
            ORDER BY timestamp DESC, rowid DESC
            LIMIT 500
        `);

        this.stmtUpsertMembership = this.db.prepare(`
            INSERT INTO workspace_members (workspace_id, user_id, role, teamspace_ids_json, added_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(workspace_id, user_id)
            DO UPDATE SET role = excluded.role, teamspace_ids_json = excluded.teamspace_ids_json
        `);
        this.stmtGetMembership = this.db.prepare(`
            SELECT
                wm.workspace_id,
                wm.user_id,
                wm.role,
                wm.teamspace_ids_json,
                wm.added_at,
                u.id AS u_id,
                u.email AS u_email,
                u.name AS u_name,
                u.avatar_color AS u_avatar_color,
                u.created_at AS u_created_at
            FROM workspace_members wm
            LEFT JOIN users u ON u.id = wm.user_id
            WHERE wm.workspace_id = ? AND wm.user_id = ?
        `);
        this.stmtListMemberships = this.db.prepare(`
            SELECT
                wm.workspace_id,
                wm.user_id,
                wm.role,
                wm.teamspace_ids_json,
                wm.added_at,
                u.id AS u_id,
                u.email AS u_email,
                u.name AS u_name,
                u.avatar_color AS u_avatar_color,
                u.created_at AS u_created_at
            FROM workspace_members wm
            LEFT JOIN users u ON u.id = wm.user_id
            WHERE wm.workspace_id = ?
            ORDER BY CASE wm.role WHEN 'owner' THEN 0 WHEN 'admin' THEN 1 WHEN 'editor' THEN 2 ELSE 3 END, wm.added_at ASC, wm.user_id ASC
        `);
        this.stmtDeleteMembership = this.db.prepare(
            "DELETE FROM workspace_members WHERE workspace_id = ? AND user_id = ?",
        );
        this.stmtListWorkspacesForUser = this.db.prepare(`
            SELECT
                w.id,
                w.name,
                w.created_at,
                w.tier,
                w.profile_json,
                wm.role AS member_role
            FROM workspaces w
            INNER JOIN workspace_members wm ON wm.workspace_id = w.id
            WHERE wm.user_id = ?
            ORDER BY CASE WHEN w.id = 'default' THEN 0 ELSE 1 END, w.created_at ASC, w.id ASC
        `);

        this.stmtInsertInvitation = this.db.prepare(`
            INSERT INTO invitations (token_hash, id, workspace_id, email, role, invited_by, expires_at, accepted_at, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, NULL, ?)
        `);
        this.stmtGetInvitationByTokenHash = this.db.prepare(`
            SELECT id, workspace_id, email, role, invited_by, expires_at, accepted_at, created_at
            FROM invitations
            WHERE token_hash = ?
        `);
        this.stmtListInvitations = this.db.prepare(`
            SELECT id, workspace_id, email, role, invited_by, expires_at, accepted_at, created_at
            FROM invitations
            WHERE workspace_id = ?
            ORDER BY created_at DESC, id ASC
        `);
        this.stmtMarkInvitationAccepted = this.db.prepare(`
            UPDATE invitations
            SET accepted_at = ?
            WHERE token_hash = ? AND accepted_at IS NULL
        `);

        this.stmtInsertAgentToken = this.db.prepare(`
            INSERT INTO agent_tokens (id, workspace_id, name, actor, role, toolset, token_hash, created_by, created_at, revoked_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, NULL)
        `);
        this.stmtListAgentTokens = this.db.prepare(`
            SELECT id, workspace_id, name, actor, role, toolset, created_by, created_at, revoked_at
            FROM agent_tokens
            WHERE workspace_id = ?
            ORDER BY created_at DESC, id ASC
        `);
        this.stmtVerifyAgentToken = this.db.prepare(`
            SELECT id, workspace_id, name, actor, role, toolset, created_by, created_at, revoked_at
            FROM agent_tokens
            WHERE token_hash = ? AND revoked_at IS NULL
        `);
        this.stmtRevokeAgentToken = this.db.prepare(`
            UPDATE agent_tokens
            SET revoked_at = ?
            WHERE workspace_id = ? AND id = ? AND revoked_at IS NULL
        `);

        this.stmtSetUnitAcl = this.db.prepare(`
            INSERT INTO unit_acl (workspace_id, unit_id, user_id, permission)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(workspace_id, unit_id, user_id)
            DO UPDATE SET permission = excluded.permission
        `);
        this.stmtGetUnitAcl = this.db.prepare(`
            SELECT workspace_id, unit_id, user_id, permission
            FROM unit_acl
            WHERE workspace_id = ? AND unit_id = ? AND user_id = ?
        `);

        this.stmtInsertShareLink = this.db.prepare(`
            INSERT INTO share_links (id, token, workspace_id, unit_id, title, kind, created_by, expires_at, revoked_at, view_count, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, NULL, 0, ?)
        `);
        this.stmtListShareLinks = this.db.prepare(`
            SELECT id, token, workspace_id, unit_id, title, kind, created_by, expires_at, revoked_at, view_count, created_at
            FROM share_links
            WHERE workspace_id = ?
            ORDER BY created_at DESC, id ASC
        `);
        this.stmtListShareLinksForUnit = this.db.prepare(`
            SELECT id, token, workspace_id, unit_id, title, kind, created_by, expires_at, revoked_at, view_count, created_at
            FROM share_links
            WHERE workspace_id = ? AND unit_id = ?
            ORDER BY created_at DESC, id ASC
        `);
        this.stmtFindShareLinkByToken = this.db.prepare(`
            SELECT id, token, workspace_id, unit_id, title, kind, created_by, expires_at, revoked_at, view_count, created_at
            FROM share_links
            WHERE token = ?
        `);
        this.stmtRevokeShareLink = this.db.prepare(`
            UPDATE share_links
            SET revoked_at = ?
            WHERE workspace_id = ? AND id = ? AND revoked_at IS NULL
        `);
        this.stmtIncrementShareViewCount = this.db.prepare(`
            UPDATE share_links
            SET view_count = view_count + 1
            WHERE id = ?
        `);
        this.stmtDeleteWorkspaceShareLinks = this.db.prepare(
            "DELETE FROM share_links WHERE workspace_id = ?",
        );

        this.stmtGetSubscription = this.db.prepare(`
            SELECT workspace_id, provider, plan, status, customer_id, subscription_id, seats, current_period_end, updated_at
            FROM workspace_subscriptions
            WHERE workspace_id = ?
        `);
        this.stmtUpsertSubscription = this.db.prepare(`
            INSERT INTO workspace_subscriptions (workspace_id, provider, plan, status, customer_id, subscription_id, seats, current_period_end, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(workspace_id)
            DO UPDATE SET
                provider = excluded.provider,
                plan = excluded.plan,
                status = excluded.status,
                customer_id = excluded.customer_id,
                subscription_id = excluded.subscription_id,
                seats = excluded.seats,
                current_period_end = excluded.current_period_end,
                updated_at = excluded.updated_at
        `);
        this.stmtDeleteWorkspaceSubscription = this.db.prepare(
            "DELETE FROM workspace_subscriptions WHERE workspace_id = ?",
        );
        this.stmtGetMonthlyUsage = this.db.prepare(`
            SELECT workspace_id, period_ym, mcp_calls, blob_bytes, updated_at
            FROM workspace_usage_monthly
            WHERE workspace_id = ? AND period_ym = ?
        `);
        this.stmtUpsertMonthlyUsage = this.db.prepare(`
            INSERT INTO workspace_usage_monthly (workspace_id, period_ym, mcp_calls, blob_bytes, updated_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(workspace_id, period_ym)
            DO UPDATE SET
                mcp_calls = MAX(0, workspace_usage_monthly.mcp_calls + excluded.mcp_calls),
                blob_bytes = MAX(0, workspace_usage_monthly.blob_bytes + excluded.blob_bytes),
                updated_at = excluded.updated_at
        `);
        this.stmtDeleteWorkspaceUsage = this.db.prepare(
            "DELETE FROM workspace_usage_monthly WHERE workspace_id = ?",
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
            this.stmtDeleteWorkspaceMembers.run(id);
            this.stmtDeleteWorkspaceInvitations.run(id);
            this.stmtDeleteWorkspaceAgentTokens.run(id);
            this.stmtDeleteWorkspaceUnitAcl.run(id);
            this.stmtDeleteWorkspaceShareLinks.run(id);
            this.stmtDeleteWorkspaceSubscription.run(id);
            this.stmtDeleteWorkspaceUsage.run(id);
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

    private rowToUserRecord(row: Record<string, unknown>, prefix = ""): UserRecord {
        const verifiedVal = row[`${prefix}email_verified_at`];
        return {
            id: String(row[`${prefix}id`]),
            email: String(row[`${prefix}email`]),
            name: String(row[`${prefix}name`]),
            avatarColor: String(row[`${prefix}avatar_color`]),
            ...(verifiedVal !== null && verifiedVal !== undefined
                ? {emailVerifiedAt: String(verifiedVal)}
                : {emailVerifiedAt: null}),
            createdAt: String(row[`${prefix}created_at`]),
        };
    }

    private rowToMembershipRecord(row: Record<string, unknown>): MembershipRecord {
        const record: MembershipRecord = {
            workspaceId: String(row.workspace_id),
            userId: String(row.user_id),
            role: normalizeMemberRole(row.role),
            teamspaceIds: parseTeamspaceIdsJson(row.teamspace_ids_json),
            addedAt: String(row.added_at),
        };
        if (row.u_id !== null && row.u_id !== undefined) {
            record.user = this.rowToUserRecord(row, "u_");
        }
        return record;
    }

    private rowToInvitationRecord(row: Record<string, unknown>): InvitationRecord {
        return {
            id: String(row.id),
            workspaceId: String(row.workspace_id),
            email: String(row.email),
            role: normalizeMemberRole(row.role),
            invitedBy: String(row.invited_by),
            expiresAt: String(row.expires_at),
            acceptedAt:
                row.accepted_at !== null && row.accepted_at !== undefined
                    ? String(row.accepted_at)
                    : null,
            createdAt: String(row.created_at),
        };
    }

    private rowToAgentTokenRecord(row: Record<string, unknown>): AgentTokenRecord {
        return {
            id: String(row.id),
            workspaceId: String(row.workspace_id),
            name: String(row.name),
            actor: String(row.actor),
            role: normalizeAgentTokenRole(row.role),
            ...(row.toolset !== null && row.toolset !== undefined ? {toolset: String(row.toolset)} : {}),
            createdBy: String(row.created_by),
            createdAt: String(row.created_at),
            revokedAt:
                row.revoked_at !== null && row.revoked_at !== undefined
                    ? String(row.revoked_at)
                    : null,
        };
    }

    countUsers(): number {
        const row = this.stmtCountUsers.get();
        return Number(row?.count ?? 0);
    }

    createUser(input: CreateUserInput): UserRecord {
        const email = input.email.trim().toLowerCase();
        const id =
            input.id && input.id.trim()
                ? input.id.trim()
                : `usr-${crypto.randomUUID().slice(0, 12)}`;
        const name = input.name.trim() || email.split("@")[0] || "User";
        const avatarColor =
            input.avatarColor && input.avatarColor.trim()
                ? input.avatarColor.trim()
                : pickAvatarColor(id);
        const createdAt = new Date().toISOString();
        this.stmtInsertUser.run(id, email, name, avatarColor, input.passwordHash, createdAt);
        return {
            id,
            email,
            name,
            avatarColor,
            createdAt,
        };
    }

    findUserByEmail(email: string): UserWithPasswordHash | null {
        const normalized = email.trim().toLowerCase();
        if (!normalized) return null;
        const row = this.stmtFindUserByEmail.get(normalized);
        if (!row) return null;
        return {
            ...this.rowToUserRecord(row),
            passwordHash: String(row.password_hash),
        };
    }

    findUserById(userId: string): UserRecord | null {
        const row = this.stmtFindUserById.get(userId);
        if (!row) return null;
        return this.rowToUserRecord(row);
    }

    updateUserPasswordHash(userId: string, passwordHash: string): boolean {
        const res = this.stmtUpdateUserPasswordHash.run(passwordHash, userId);
        return Number(res.changes) > 0;
    }

    markUserEmailVerified(userId: string): boolean {
        const res = this.stmtMarkUserEmailVerified.run(new Date().toISOString(), userId);
        return Number(res.changes) > 0;
    }

    findAuthIdentity(provider: string, providerSub: string): {userId: string} | null {
        const row = this.stmtFindAuthIdentity.get(provider, providerSub);
        if (!row) return null;
        return {userId: String(row.user_id)};
    }

    linkAuthIdentity(userId: string, provider: string, providerSub: string): void {
        const id = `oid-${crypto.randomUUID().slice(0, 12)}`;
        this.stmtLinkAuthIdentity.run(id, userId, provider, providerSub, new Date().toISOString());
    }

    createAuthToken(input: {
        tokenHash: string;
        userId: string;
        kind: AuthTokenKind;
        expiresAt: string;
    }): void {
        this.stmtInsertAuthToken.run(
            input.tokenHash,
            input.userId,
            input.kind,
            input.expiresAt,
            new Date().toISOString(),
        );
    }

    consumeAuthToken(tokenHash: string, kind: AuthTokenKind): {userId: string} | null {
        this.db.exec("BEGIN");
        try {
            const row = this.stmtGetAuthToken.get(tokenHash, kind);
            if (!row) {
                this.db.exec("ROLLBACK");
                return null;
            }
            if (row.used_at !== null && row.used_at !== undefined) {
                this.db.exec("ROLLBACK");
                return null;
            }
            const expMs = Date.parse(String(row.expires_at));
            if (!Number.isFinite(expMs) || expMs <= Date.now()) {
                this.db.exec("ROLLBACK");
                return null;
            }
            const res = this.stmtMarkAuthTokenUsed.run(new Date().toISOString(), tokenHash);
            if (Number(res.changes) === 0) {
                this.db.exec("ROLLBACK");
                return null;
            }
            this.db.exec("COMMIT");
            return {userId: String(row.user_id)};
        } catch (error) {
            this.db.exec("ROLLBACK");
            throw error;
        }
    }

    deleteAllSessionsForUser(userId: string): number {
        const res = this.stmtDeleteUserSessions.run(userId);
        return Number(res.changes);
    }

    createSession(input: CreateSessionInput): SessionRecord {
        const createdAt = new Date().toISOString();
        const ip = input.ip !== undefined ? input.ip : null;
        const userAgent = input.userAgent !== undefined ? input.userAgent : null;
        this.stmtInsertSession.run(
            input.tokenHash,
            input.userId,
            input.expiresAt,
            ip,
            userAgent,
            createdAt,
        );
        return {
            tokenHash: input.tokenHash,
            userId: input.userId,
            expiresAt: input.expiresAt,
            ...(input.ip !== undefined ? {ip: input.ip} : {}),
            ...(input.userAgent !== undefined ? {userAgent: input.userAgent} : {}),
            createdAt,
        };
    }

    getSessionWithUser(tokenHash: string): {session: SessionRecord; user: UserRecord} | null {
        const row = this.stmtGetSessionWithUser.get(tokenHash);
        if (!row) return null;
        const expiresAt = String(row.expires_at);
        const expiresMs = Date.parse(expiresAt);
        if (!Number.isFinite(expiresMs) || expiresMs <= Date.now()) {
            this.deleteSession(tokenHash);
            return null;
        }
        const session: SessionRecord = {
            tokenHash: String(row.token_hash),
            userId: String(row.user_id),
            expiresAt,
            ...(row.ip !== null && row.ip !== undefined ? {ip: String(row.ip)} : {}),
            ...(row.user_agent !== null && row.user_agent !== undefined
                ? {userAgent: String(row.user_agent)}
                : {}),
            createdAt: String(row.s_created_at),
        };
        const user = this.rowToUserRecord(row, "u_");
        return {session, user};
    }

    deleteSession(tokenHash: string): void {
        this.stmtDeleteSession.run(tokenHash);
    }

    upsertMembership(input: UpsertMembershipInput): MembershipRecord {
        const role = normalizeMemberRole(input.role);
        const existing = this.getMembership(input.workspaceId, input.userId);
        const teamspaceIds =
            input.teamspaceIds !== undefined
                ? Array.from(new Set(input.teamspaceIds.map(String)))
                : existing?.teamspaceIds ?? [];
        const addedAt = existing?.addedAt ?? new Date().toISOString();
        this.stmtUpsertMembership.run(
            input.workspaceId,
            input.userId,
            role,
            JSON.stringify(teamspaceIds),
            addedAt,
        );
        return (
            this.getMembership(input.workspaceId, input.userId) ?? {
                workspaceId: input.workspaceId,
                userId: input.userId,
                role,
                teamspaceIds,
                addedAt,
            }
        );
    }

    getMembership(workspaceId: string, userId: string): MembershipRecord | null {
        const row = this.stmtGetMembership.get(workspaceId, userId);
        if (!row) return null;
        return this.rowToMembershipRecord(row);
    }

    listMemberships(workspaceId: string): MembershipRecord[] {
        const rows = this.stmtListMemberships.all(workspaceId);
        return rows.map(row => this.rowToMembershipRecord(row));
    }

    deleteMembership(workspaceId: string, userId: string): boolean {
        const result = this.stmtDeleteMembership.run(workspaceId, userId);
        return Number(result.changes) > 0;
    }

    listWorkspacesForUser(userId: string): Array<WorkspaceRecord & {role: WorkspaceMemberRole}> {
        const rows = this.stmtListWorkspacesForUser.all(userId);
        return rows.map(row => ({
            ...this.rowToWorkspaceRecord(row),
            role: normalizeMemberRole(row.member_role),
        }));
    }

    createInvitation(input: CreateInvitationInput): InvitationRecord {
        const id =
            input.id && input.id.trim()
                ? input.id.trim()
                : `inv-${crypto.randomUUID().slice(0, 12)}`;
        const email = input.email.trim().toLowerCase();
        const role = normalizeMemberRole(input.role);
        const createdAt = new Date().toISOString();
        this.stmtInsertInvitation.run(
            input.tokenHash,
            id,
            input.workspaceId,
            email,
            role,
            input.invitedBy,
            input.expiresAt,
            createdAt,
        );
        return {
            id,
            workspaceId: input.workspaceId,
            email,
            role,
            invitedBy: input.invitedBy,
            expiresAt: input.expiresAt,
            acceptedAt: null,
            createdAt,
        };
    }

    listInvitations(workspaceId: string): InvitationRecord[] {
        const rows = this.stmtListInvitations.all(workspaceId);
        return rows.map(row => this.rowToInvitationRecord(row));
    }

    acceptInvitation(
        tokenHash: string,
        userId: string,
    ): {invitation: InvitationRecord; membership: MembershipRecord} | null {
        this.db.exec("BEGIN");
        try {
            const row = this.stmtGetInvitationByTokenHash.get(tokenHash);
            if (!row) {
                this.db.exec("ROLLBACK");
                return null;
            }
            if (row.accepted_at !== null && row.accepted_at !== undefined) {
                this.db.exec("ROLLBACK");
                return null;
            }
            const expiresMs = Date.parse(String(row.expires_at));
            if (!Number.isFinite(expiresMs) || expiresMs <= Date.now()) {
                this.db.exec("ROLLBACK");
                return null;
            }

            const acceptedAt = new Date().toISOString();
            const updateResult = this.stmtMarkInvitationAccepted.run(acceptedAt, tokenHash);
            if (Number(updateResult.changes) === 0) {
                this.db.exec("ROLLBACK");
                return null;
            }

            const invitation = this.rowToInvitationRecord({...row, accepted_at: acceptedAt});
            const membership = this.upsertMembership({
                workspaceId: invitation.workspaceId,
                userId,
                role: invitation.role,
            });
            this.db.exec("COMMIT");
            return {invitation, membership};
        } catch (error) {
            this.db.exec("ROLLBACK");
            throw error;
        }
    }

    createAgentToken(input: CreateAgentTokenInput): AgentTokenRecord {
        const id =
            input.id && input.id.trim()
                ? input.id.trim()
                : `tok-${crypto.randomUUID().slice(0, 12)}`;
        const role = normalizeAgentTokenRole(input.role);
        const toolset = input.toolset !== undefined ? input.toolset : null;
        const createdAt = new Date().toISOString();
        this.stmtInsertAgentToken.run(
            id,
            input.workspaceId,
            input.name,
            input.actor,
            role,
            toolset,
            input.tokenHash,
            input.createdBy,
            createdAt,
        );
        return {
            id,
            workspaceId: input.workspaceId,
            name: input.name,
            actor: input.actor,
            role,
            ...(input.toolset !== undefined ? {toolset: input.toolset} : {}),
            createdBy: input.createdBy,
            createdAt,
            revokedAt: null,
        };
    }

    listAgentTokens(workspaceId: string): AgentTokenRecord[] {
        const rows = this.stmtListAgentTokens.all(workspaceId);
        return rows.map(row => this.rowToAgentTokenRecord(row));
    }

    verifyAgentToken(tokenHash: string): AgentTokenRecord | null {
        const row = this.stmtVerifyAgentToken.get(tokenHash);
        if (!row) return null;
        return this.rowToAgentTokenRecord(row);
    }

    revokeAgentToken(workspaceId: string, tokenId: string): boolean {
        const revokedAt = new Date().toISOString();
        const result = this.stmtRevokeAgentToken.run(revokedAt, workspaceId, tokenId);
        return Number(result.changes) > 0;
    }

    setUnitAcl(input: SetUnitAclInput): UnitAclRecord {
        const permission = normalizeUnitAclPermission(input.permission);
        this.stmtSetUnitAcl.run(input.workspaceId, input.unitId, input.userId, permission);
        return {
            workspaceId: input.workspaceId,
            unitId: input.unitId,
            userId: input.userId,
            permission,
        };
    }

    getUnitAcl(workspaceId: string, unitId: string, userId: string): UnitAclRecord | null {
        const row = this.stmtGetUnitAcl.get(workspaceId, unitId, userId);
        if (!row) return null;
        return {
            workspaceId: String(row.workspace_id),
            unitId: String(row.unit_id),
            userId: String(row.user_id),
            permission: normalizeUnitAclPermission(row.permission),
        };
    }

    private rowToShareLinkRecord(row: Record<string, unknown>): ShareLinkRecord {
        return {
            id: String(row.id),
            token: String(row.token),
            workspaceId: String(row.workspace_id),
            unitId: String(row.unit_id),
            title: String(row.title),
            kind: String(row.kind),
            createdBy: String(row.created_by),
            expiresAt:
                row.expires_at !== null && row.expires_at !== undefined ? String(row.expires_at) : null,
            revokedAt:
                row.revoked_at !== null && row.revoked_at !== undefined ? String(row.revoked_at) : null,
            viewCount: Number(row.view_count ?? 0),
            createdAt: String(row.created_at),
        };
    }

    createShareLink(input: CreateShareLinkInput): ShareLinkRecord {
        const id =
            input.id && input.id.trim()
                ? input.id.trim()
                : `shr-${crypto.randomUUID().slice(0, 12)}`;
        const createdAt = new Date().toISOString();
        const expiresAt = input.expiresAt ?? null;
        this.stmtInsertShareLink.run(
            id,
            input.token,
            input.workspaceId,
            input.unitId,
            input.title.trim() || input.unitId,
            input.kind.trim() || "doc",
            input.createdBy,
            expiresAt,
            createdAt,
        );
        return {
            id,
            token: input.token,
            workspaceId: input.workspaceId,
            unitId: input.unitId,
            title: input.title.trim() || input.unitId,
            kind: input.kind.trim() || "doc",
            createdBy: input.createdBy,
            expiresAt,
            revokedAt: null,
            viewCount: 0,
            createdAt,
        };
    }

    listShareLinks(workspaceId: string, unitId?: string): ShareLinkRecord[] {
        const rows = unitId
            ? this.stmtListShareLinksForUnit.all(workspaceId, unitId)
            : this.stmtListShareLinks.all(workspaceId);
        return rows.map(row => this.rowToShareLinkRecord(row));
    }

    findShareLinkByToken(token: string): ShareLinkRecord | null {
        const row = this.stmtFindShareLinkByToken.get(token);
        if (!row) return null;
        return this.rowToShareLinkRecord(row);
    }

    revokeShareLink(workspaceId: string, shareId: string): boolean {
        const revokedAt = new Date().toISOString();
        const result = this.stmtRevokeShareLink.run(revokedAt, workspaceId, shareId);
        return Number(result.changes) > 0;
    }

    incrementShareViewCount(shareId: string): void {
        this.stmtIncrementShareViewCount.run(shareId);
    }

    getWorkspaceSubscription(workspaceId: string): WorkspaceSubscriptionRecord | null {
        const row = this.stmtGetSubscription.get(workspaceId);
        if (!row) return null;
        const provider =
            row.provider === "polar" || row.provider === "lemonsqueezy" ? row.provider : "none";
        const plan =
            row.plan === "pro" || row.plan === "business" ? row.plan : "free";
        const status =
            row.status === "trialing" || row.status === "past_due" || row.status === "canceled"
                ? row.status
                : "active";
        return {
            workspaceId: String(row.workspace_id),
            provider,
            plan,
            status,
            customerId: row.customer_id !== null && row.customer_id !== undefined ? String(row.customer_id) : null,
            subscriptionId:
                row.subscription_id !== null && row.subscription_id !== undefined
                    ? String(row.subscription_id)
                    : null,
            seats: row.seats !== null && row.seats !== undefined ? Number(row.seats) : null,
            currentPeriodEnd:
                row.current_period_end !== null && row.current_period_end !== undefined
                    ? String(row.current_period_end)
                    : null,
            updatedAt: String(row.updated_at),
        };
    }

    upsertWorkspaceSubscription(input: UpsertWorkspaceSubscriptionInput): WorkspaceSubscriptionRecord {
        const updatedAt = new Date().toISOString();
        this.stmtUpsertSubscription.run(
            input.workspaceId,
            input.provider,
            input.plan,
            input.status,
            input.customerId ?? null,
            input.subscriptionId ?? null,
            input.seats ?? null,
            input.currentPeriodEnd ?? null,
            updatedAt,
        );
        return (
            this.getWorkspaceSubscription(input.workspaceId) ?? {
                workspaceId: input.workspaceId,
                provider: input.provider,
                plan: input.plan,
                status: input.status,
                customerId: input.customerId ?? null,
                subscriptionId: input.subscriptionId ?? null,
                seats: input.seats ?? null,
                currentPeriodEnd: input.currentPeriodEnd ?? null,
                updatedAt,
            }
        );
    }

    getWorkspaceMonthlyUsage(workspaceId: string, periodYm: string): WorkspaceMonthlyUsageRecord {
        const row = this.stmtGetMonthlyUsage.get(workspaceId, periodYm);
        if (!row) {
            return {
                workspaceId,
                periodYm,
                mcpCalls: 0,
                blobBytes: 0,
                updatedAt: new Date().toISOString(),
            };
        }
        return {
            workspaceId: String(row.workspace_id),
            periodYm: String(row.period_ym),
            mcpCalls: Number(row.mcp_calls ?? 0),
            blobBytes: Number(row.blob_bytes ?? 0),
            updatedAt: String(row.updated_at),
        };
    }

    incrementWorkspaceUsage(
        workspaceId: string,
        periodYm: string,
        deltas: {mcpCallsDelta?: number; blobBytesDelta?: number},
    ): WorkspaceMonthlyUsageRecord {
        const mcpDelta = Math.trunc(deltas.mcpCallsDelta ?? 0);
        const blobDelta = Math.trunc(deltas.blobBytesDelta ?? 0);
        this.stmtUpsertMonthlyUsage.run(
            workspaceId,
            periodYm,
            mcpDelta,
            blobDelta,
            new Date().toISOString(),
        );
        return this.getWorkspaceMonthlyUsage(workspaceId, periodYm);
    }

    exportUserAccountData(userId: string): UserAccountExport | null {
        const user = this.findUserById(userId);
        if (!user) return null;

        const workspaces = this.listWorkspacesForUser(userId).map(ws => ({
            id: ws.id,
            name: ws.name,
            tier: ws.tier,
            role: ws.role,
            createdAt: ws.createdAt,
            docIds: this.listBlobKeys(ws.id, "docs").filter(id => id !== "__workspace_meta__"),
            sheetIds: this.listBlobKeys(ws.id, "sheets"),
        }));

        const sessionRows = this.stmtListUserSessions.all(userId);
        const sessions = sessionRows.map(row => ({
            createdAt: String(row.created_at),
            expiresAt: String(row.expires_at),
            ...(row.ip !== null && row.ip !== undefined ? {ip: String(row.ip)} : {}),
            ...(row.user_agent !== null && row.user_agent !== undefined
                ? {userAgent: String(row.user_agent)}
                : {}),
        }));

        const tokenRows = this.stmtListAgentTokensByCreator.all(user.id, user.email);
        const agentTokens = tokenRows.map(row => this.rowToAgentTokenRecord(row));

        const inviteRows = this.stmtListInvitationsByInviter.all(user.id, user.email);
        const invitationsSent = inviteRows.map(row => this.rowToInvitationRecord(row));

        const auditRows = this.stmtListUserAuditLogs.all(user.email, user.id);
        const auditLogs: WorkspaceAuditEntry[] = auditRows.map(row => ({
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

        return {
            exportedAt: new Date().toISOString(),
            schemaVersion: "barocss-office-gdpr-export-v1",
            user,
            workspaces,
            sessions,
            agentTokens,
            invitationsSent,
            auditLogs,
        };
    }

    deleteUserAccount(userId: string): DeleteUserAccountResult {
        const user = this.findUserById(userId);
        if (!user) {
            return {
                deleted: false,
                deletedWorkspaceIds: [],
                revokedSessionCount: 0,
                deletedMembershipCount: 0,
            };
        }

        this.db.exec("BEGIN");
        try {
            const memberships = this.listWorkspacesForUser(userId);
            const deletedWorkspaceIds: string[] = [];

            for (const ws of memberships) {
                if (ws.id === "default") continue;
                const otherRow = this.stmtCountOtherWorkspaceMembers.get(ws.id, userId);
                const otherCount = Number(otherRow?.count ?? 0);
                if (otherCount === 0) {
                    this.stmtDeleteWorkspaceBlobs.run(ws.id);
                    this.stmtDeleteWorkspaceAudit.run(ws.id);
                    this.stmtDeleteWorkspaceMembers.run(ws.id);
                    this.stmtDeleteWorkspaceInvitations.run(ws.id);
                    this.stmtDeleteWorkspaceAgentTokens.run(ws.id);
                    this.stmtDeleteWorkspaceUnitAcl.run(ws.id);
                    this.stmtDeleteWorkspaceShareLinks.run(ws.id);
                    this.stmtDeleteWorkspaceSubscription.run(ws.id);
                    this.stmtDeleteWorkspaceUsage.run(ws.id);
                    this.stmtDeleteWorkspace.run(ws.id);
                    deletedWorkspaceIds.push(ws.id);
                }
            }

            const sessionRes = this.stmtDeleteUserSessions.run(userId);
            this.stmtDeleteUserAuthIdentities.run(userId);
            this.stmtDeleteUserAuthTokens.run(userId);
            this.stmtDeleteUserUnitAcl.run(userId);
            const membershipRes = this.stmtDeleteUserMemberships.run(userId);
            this.stmtDeleteAgentTokensByCreator.run(user.id, user.email);
            this.stmtDeleteInvitationsForUser.run(user.id, user.email, user.email);
            const userRes = this.stmtDeleteUser.run(userId);

            this.db.exec("COMMIT");
            return {
                deleted: Number(userRes.changes) > 0,
                deletedWorkspaceIds,
                revokedSessionCount: Number(sessionRes.changes),
                deletedMembershipCount: Number(membershipRes.changes) + deletedWorkspaceIds.length,
            };
        } catch (error) {
            this.db.exec("ROLLBACK");
            throw error;
        }
    }

    close(): void {
        if (this.closed) return;
        this.closed = true;
        try {
            this.db.exec("PRAGMA wal_checkpoint(TRUNCATE);");
        } catch {
            // Best-effort WAL flush before closing database handle
        }
        this.db.close();
    }
}
