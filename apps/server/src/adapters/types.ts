import type {WorkspaceAuditEntry, WorkspaceMemberRole, WorkspaceTier} from "@barocss/office-schemas";
import type {
    WorkspaceCreateOptions,
    WorkspaceProfilePatch,
    WorkspaceRecord,
} from "../sqlite-store.ts";

export interface UserRecord {
    id: string;
    email: string;
    name: string;
    avatarColor: string;
    emailVerifiedAt?: string | null;
    createdAt: string;
}

export type AuthTokenKind = "email_verify" | "password_reset";

export type UserWithPasswordHash = UserRecord & {
    passwordHash: string;
};

export interface SessionRecord {
    tokenHash: string;
    userId: string;
    expiresAt: string;
    ip?: string;
    userAgent?: string;
    createdAt: string;
}

export interface MembershipRecord {
    workspaceId: string;
    userId: string;
    role: WorkspaceMemberRole;
    teamspaceIds: string[];
    addedAt: string;
    user?: UserRecord;
}

export interface InvitationRecord {
    id: string;
    workspaceId: string;
    email: string;
    role: WorkspaceMemberRole;
    invitedBy: string;
    expiresAt: string;
    acceptedAt?: string | null;
    createdAt: string;
}

export type AgentTokenRole = "admin" | "editor" | "viewer";

export interface AgentTokenRecord {
    id: string;
    workspaceId: string;
    name: string;
    actor: string;
    role: AgentTokenRole;
    toolset?: string;
    createdBy: string;
    createdAt: string;
    revokedAt?: string | null;
}

export type UnitAclPermission = "read" | "write";

export interface UnitAclRecord {
    workspaceId: string;
    unitId: string;
    userId: string;
    permission: UnitAclPermission;
}

export interface CreateUserInput {
    id?: string;
    email: string;
    name: string;
    avatarColor?: string;
    passwordHash: string;
}

export interface CreateSessionInput {
    tokenHash: string;
    userId: string;
    expiresAt: string;
    ip?: string;
    userAgent?: string;
}

export interface UpsertMembershipInput {
    workspaceId: string;
    userId: string;
    role: WorkspaceMemberRole;
    teamspaceIds?: string[];
}

export interface CreateInvitationInput {
    id?: string;
    tokenHash: string;
    workspaceId: string;
    email: string;
    role: WorkspaceMemberRole;
    invitedBy: string;
    expiresAt: string;
}

export interface CreateAgentTokenInput {
    id?: string;
    workspaceId: string;
    name: string;
    actor: string;
    role: AgentTokenRole;
    toolset?: string;
    tokenHash: string;
    createdBy: string;
}

export interface SetUnitAclInput {
    workspaceId: string;
    unitId: string;
    userId: string;
    permission: UnitAclPermission;
}

export interface ShareLinkRecord {
    id: string;
    token: string;
    workspaceId: string;
    unitId: string;
    title: string;
    kind: string;
    createdBy: string;
    expiresAt: string | null;
    revokedAt: string | null;
    viewCount: number;
    createdAt: string;
}

export interface CreateShareLinkInput {
    id?: string;
    token: string;
    workspaceId: string;
    unitId: string;
    title: string;
    kind: string;
    createdBy: string;
    expiresAt?: string | null;
}

export interface WorkspaceSubscriptionRecord {
    workspaceId: string;
    provider: "polar" | "lemonsqueezy" | "none";
    plan: "free" | "pro" | "business";
    status: "active" | "trialing" | "past_due" | "canceled";
    customerId?: string | null;
    subscriptionId?: string | null;
    seats?: number | null;
    currentPeriodEnd?: string | null;
    updatedAt: string;
}

export interface UpsertWorkspaceSubscriptionInput {
    workspaceId: string;
    provider: "polar" | "lemonsqueezy" | "none";
    plan: "free" | "pro" | "business";
    status: "active" | "trialing" | "past_due" | "canceled";
    customerId?: string | null;
    subscriptionId?: string | null;
    seats?: number | null;
    currentPeriodEnd?: string | null;
}

export interface WorkspaceMonthlyUsageRecord {
    workspaceId: string;
    periodYm: string;
    mcpCalls: number;
    blobBytes: number;
    updatedAt: string;
}

export interface UserAccountExport {
    exportedAt: string;
    schemaVersion: "barocss-office-gdpr-export-v1";
    user: UserRecord;
    workspaces: Array<{
        id: string;
        name: string;
        tier: WorkspaceTier;
        role: WorkspaceMemberRole;
        createdAt: string;
        docIds: string[];
        sheetIds: string[];
    }>;
    sessions: Array<{
        createdAt: string;
        expiresAt: string;
        ip?: string;
        userAgent?: string;
    }>;
    agentTokens: AgentTokenRecord[];
    invitationsSent: InvitationRecord[];
    auditLogs: WorkspaceAuditEntry[];
}

export interface DeleteUserAccountResult {
    deleted: boolean;
    deletedWorkspaceIds: string[];
    revokedSessionCount: number;
    deletedMembershipCount: number;
}

/**
 * Vendor-neutral relational database adapter contract.
 * Implemented by `SqliteWorkspaceStore` for zero-config self-hosting and designed to be backed
 * by PostgreSQL for multi-node cloud deployments without changing application business logic.
 */
export interface DatabaseAdapter {
    listWorkspaces(): WorkspaceRecord[];
    getWorkspace(id: string): WorkspaceRecord | null;
    ensureWorkspace(id: string, name?: string, options?: WorkspaceCreateOptions): WorkspaceRecord;
    createWorkspace(id: string, name?: string, options?: WorkspaceCreateOptions): WorkspaceRecord;
    updateWorkspaceProfile(id: string, patch: WorkspaceProfilePatch): WorkspaceRecord | null;
    deleteWorkspace(id: string): boolean;

    recordAudit(
        entry: Omit<WorkspaceAuditEntry, "id" | "timestamp"> & {id?: string; timestamp?: string},
    ): WorkspaceAuditEntry;
    listAuditLogs(workspaceId: string, limit?: number): WorkspaceAuditEntry[];

    getBlob<T>(workspaceId: string, namespace: string, key: string): T | null;
    setBlob(workspaceId: string, namespace: string, key: string, value: unknown): void;
    listBlobs<T>(workspaceId: string, namespace: string): Array<{key: string; value: T}>;
    listBlobKeys(workspaceId: string, namespace: string): string[];
    deleteBlob(workspaceId: string, namespace: string, key: string): void;

    countUsers(): number;
    createUser(input: CreateUserInput): UserRecord;
    findUserByEmail(email: string): UserWithPasswordHash | null;
    findUserById(userId: string): UserRecord | null;
    updateUserPasswordHash(userId: string, passwordHash: string): boolean;
    markUserEmailVerified(userId: string): boolean;
    findAuthIdentity(provider: string, providerSub: string): {userId: string} | null;
    linkAuthIdentity(userId: string, provider: string, providerSub: string): void;
    createAuthToken(input: {tokenHash: string; userId: string; kind: AuthTokenKind; expiresAt: string}): void;
    consumeAuthToken(tokenHash: string, kind: AuthTokenKind): {userId: string} | null;
    deleteAllSessionsForUser(userId: string): number;

    createSession(input: CreateSessionInput): SessionRecord;
    getSessionWithUser(tokenHash: string): {session: SessionRecord; user: UserRecord} | null;
    deleteSession(tokenHash: string): void;

    upsertMembership(input: UpsertMembershipInput): MembershipRecord;
    getMembership(workspaceId: string, userId: string): MembershipRecord | null;
    listMemberships(workspaceId: string): MembershipRecord[];
    deleteMembership(workspaceId: string, userId: string): boolean;
    listWorkspacesForUser(userId: string): Array<WorkspaceRecord & {role: WorkspaceMemberRole}>;

    createInvitation(input: CreateInvitationInput): InvitationRecord;
    listInvitations(workspaceId: string): InvitationRecord[];
    acceptInvitation(
        tokenHash: string,
        userId: string,
    ): {invitation: InvitationRecord; membership: MembershipRecord} | null;

    createAgentToken(input: CreateAgentTokenInput): AgentTokenRecord;
    listAgentTokens(workspaceId: string): AgentTokenRecord[];
    verifyAgentToken(tokenHash: string): AgentTokenRecord | null;
    revokeAgentToken(workspaceId: string, tokenId: string): boolean;

    setUnitAcl(input: SetUnitAclInput): UnitAclRecord;
    getUnitAcl(workspaceId: string, unitId: string, userId: string): UnitAclRecord | null;

    createShareLink(input: CreateShareLinkInput): ShareLinkRecord;
    listShareLinks(workspaceId: string, unitId?: string): ShareLinkRecord[];
    findShareLinkByToken(token: string): ShareLinkRecord | null;
    revokeShareLink(workspaceId: string, shareId: string): boolean;
    incrementShareViewCount(shareId: string): void;

    getWorkspaceSubscription(workspaceId: string): WorkspaceSubscriptionRecord | null;
    upsertWorkspaceSubscription(input: UpsertWorkspaceSubscriptionInput): WorkspaceSubscriptionRecord;
    getWorkspaceMonthlyUsage(workspaceId: string, periodYm: string): WorkspaceMonthlyUsageRecord;
    incrementWorkspaceUsage(
        workspaceId: string,
        periodYm: string,
        deltas: {mcpCallsDelta?: number; blobBytesDelta?: number},
    ): WorkspaceMonthlyUsageRecord;

    exportUserAccountData(userId: string): UserAccountExport | null;
    deleteUserAccount(userId: string): DeleteUserAccountResult;

    close(): void;
}

/**
 * Vendor-neutral binary object storage contract.
 * Implemented by `LocalBlobStorageAdapter` for self-hosting and swappable with S3/R2/GCS in cloud mode.
 */
export interface BlobStorageAdapter {
    put(
        workspaceId: string,
        bytes: Uint8Array,
        contentType: string,
        filename?: string,
    ): Promise<{key: string; size: number; contentType: string}>;
    get(workspaceId: string, key: string): Promise<{bytes: Uint8Array; contentType: string} | null>;
    delete(workspaceId: string, key: string): Promise<boolean>;
}
