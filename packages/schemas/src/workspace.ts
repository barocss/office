import {createDataSchema} from "@barocss/doc-sync/data";
import {schemaVersion} from "@barocss/doc-sync";
import type {Schema} from "@barocss/doc-sync";

export type OfficeUnitKind =
    | "doc"
    | "sheet"
    | "slide"
    | "board"
    | "form"
    | "database"
    | "notebook"
    | "spec"
    | "workflow"
    | "flags"
    | "api"
    | "timeline"
    | "diagram"
    | "dashboard"
    | "design"
    | "issue"
    | "schedule";

export type WorkspaceTier = "personal" | "team" | "company";

export type WorkspaceMemberRole = "owner" | "admin" | "editor" | "viewer";

export type UnitClassification = "public" | "internal" | "confidential" | "restricted";

export interface WorkspacePolicy {
    /** Block direct AI agent edits and require Worktree PR proposals (company default: true). */
    requireWorktreeForAgents: boolean;
    /** Allow external view/review/fill share links (company default: false). */
    allowExternalShare: boolean;
    /** Allow AI agents / MCP to access restricted units (company default: false). */
    allowAgentAccessRestricted: boolean;
    /** Enforce required Spec Studio sign-offs before shipping (company default: true). */
    enforceSpecSignoff: boolean;
    /** Default confidentiality classification for newly created units. */
    defaultClassification: UnitClassification;
    /** Organization-wide non-negotiable guardrails inherited by all project Specs. */
    orgConstitution: string[];
}

export interface TeamspaceRecord {
    id: string;
    key: string;
    name: string;
    description: string;
    defaultRole: WorkspaceMemberRole;
    memberIds: string[];
    createdAt: string;
}

export interface WorkspaceMember {
    id: string;
    name: string;
    email?: string;
    role: WorkspaceMemberRole;
    kind: "human" | "agent";
    teamspaceIds: string[];
    agentToolset?: string;
    addedAt: string;
}

export interface WorkspaceProfile {
    id: string;
    name: string;
    tier: WorkspaceTier;
    description: string;
    icon: "user" | "users" | "building";
    teamspaces: TeamspaceRecord[];
    members: WorkspaceMember[];
    policy: WorkspacePolicy;
    createdAt: string;
    updatedAt: string;
}

export type WorkspaceAuditAction =
    | "workspace.created"
    | "policy.updated"
    | "member.updated"
    | "teamspace.updated"
    | "unit.created"
    | "unit.classification_changed"
    | "mcp.tool_called"
    | "mcp.blocked_by_policy"
    | "spec.signoff_blocked"
    | "worktree.merged";

export interface WorkspaceAuditEntry {
    id: string;
    timestamp: string;
    workspaceId: string;
    actor: string;
    actorKind: "human" | "agent";
    action: WorkspaceAuditAction;
    targetId?: string;
    detail: string;
    outcome: "allowed" | "blocked";
}

export function defaultPolicyForTier(tier: WorkspaceTier): WorkspacePolicy {
    if (tier === "company") {
        return {
            requireWorktreeForAgents: true,
            allowExternalShare: false,
            allowAgentAccessRestricted: false,
            enforceSpecSignoff: true,
            defaultClassification: "internal",
            orgConstitution: [
                "모든 AI 에이전트 변경 사항은 Worktree PR 검토 및 승인 후에만 반영한다.",
                "Restricted 기밀 등급 문서는 인가된 내부 구성원만 열람하며 외부 공유를 금지한다.",
                "프로덕션 배포 전 필수 역할(PM · Eng · Security)의 Spec Sign-off를 완료한다.",
            ],
        };
    }
    if (tier === "team") {
        return {
            requireWorktreeForAgents: false,
            allowExternalShare: true,
            allowAgentAccessRestricted: true,
            enforceSpecSignoff: false,
            defaultClassification: "internal",
            orgConstitution: [],
        };
    }
    return {
        requireWorktreeForAgents: false,
        allowExternalShare: true,
        allowAgentAccessRestricted: true,
        enforceSpecSignoff: false,
        defaultClassification: "public",
        orgConstitution: [],
    };
}

export type ProjectStatus = "discovery" | "planning" | "in_progress" | "launched" | "archived";

export interface ProjectRecord {
    id: string;
    key: string;
    name: string;
    description: string;
    status: ProjectStatus;
    owner: string;
    targetRelease: string;
    color: string;
    primarySpecId?: string;
    defaultDbUnitId?: string;
    defaultSheetUnitId?: string;
    defaultSlideUnitId?: string;
    defaultBoardUnitId?: string;
    constitution?: string[];
    nonGoals?: string[];
    linkedUnitIds: string[];
    createdAt: string;
    updatedAt: string;
}

export interface OfficeUnitMeta {
    id: string;
    kind: OfficeUnitKind;
    title: string;
    folderId: string | null;
    teamspaceId?: string | null;
    classification?: UnitClassification;
    createdAt: string;
    updatedAt: string;
    schemaVersion: string;
}

/**
 * Workspace directory/metadata schema powered by @barocss/doc-sync/data (Client.data).
 * Keeps unit registry, folders, cross-unit links, and AI mission records in CRDT SharedMap/SharedList.
 */
export const WORKSPACE_META_SCHEMA: Schema = createDataSchema();
export const WORKSPACE_META_SCHEMA_VERSION = schemaVersion(WORKSPACE_META_SCHEMA);
