import {defaultPolicyForTier} from "@barocss/office-schemas";
import type {WorkspaceProfile, WorkspaceTier} from "@barocss/office-schemas";

export const WS_PROFILES_STORAGE_KEY = "barocss-office-ws-profiles";
export const WS_ACTIVE_STORAGE_KEY = "barocss-office-active-ws";

export const KNOWN_WORKSPACE_UNITS: Record<string, string> = {
    // ws-personal
    "doc-personal-notes": "ws-personal",
    "db-personal-tasks": "ws-personal",
    "sheet-personal-budget": "ws-personal",
    "spec-personal-idea": "ws-personal",
    // ws-team
    "doc-q4-plan": "ws-team",
    "doc-wiki-home": "ws-team",
    "doc-wiki-ops": "ws-team",
    "sheet-q4-rev": "ws-team",
    "slide-exec": "ws-team",
    "board-strategy": "ws-team",
    "form-q4-feedback": "ws-team",
    "db-roadmap": "ws-team",
    "nb-q4-analysis": "ws-team",
    "spec-q4-search-prd": "ws-team",
    // ws-company
    "doc-company-handbook": "ws-company",
    "db-company-okr": "ws-company",
    "sheet-company-fin": "ws-company",
    "doc-company-security": "ws-company",
    "spec-company-rfc": "ws-company",
};

export function createDefaultWorkspaceProfiles(): WorkspaceProfile[] {
    const baseTs = "2026-12-01T00:00:00.000Z";
    return [
        {
            id: "ws-personal",
            name: "내 개인 공간",
            tier: "personal",
            description: "개인 메모, 할 일, 목표와 아이디어를 마찰 없이 기록하는 로컬 퍼스트 개인 공간",
            icon: "user",
            teamspaces: [],
            members: [
                {
                    id: "usr-me",
                    name: "나",
                    role: "owner",
                    kind: "human",
                    teamspaceIds: [],
                    addedAt: baseTs,
                },
            ],
            policy: defaultPolicyForTier("personal"),
            createdAt: baseTs,
            updatedAt: baseTs,
        },
        {
            id: "ws-team",
            name: "제품팀 스페이스",
            tier: "team",
            description: "Q4 제품 로드맵, 기획서(PRD) 리뷰, 실시간 시트·슬라이드·위키 협업 공간",
            icon: "users",
            teamspaces: [],
            members: [
                {
                    id: "usr-jihoon",
                    name: "김지훈 (PM)",
                    email: "jihoon@barocss.dev",
                    role: "owner",
                    kind: "human",
                    teamspaceIds: [],
                    addedAt: baseTs,
                },
                {
                    id: "usr-seoyeon",
                    name: "이서연 (Design)",
                    email: "seoyeon@barocss.dev",
                    role: "editor",
                    kind: "human",
                    teamspaceIds: [],
                    addedAt: baseTs,
                },
                {
                    id: "usr-doyun",
                    name: "박도윤 (Eng)",
                    email: "doyun@barocss.dev",
                    role: "editor",
                    kind: "human",
                    teamspaceIds: [],
                    addedAt: baseTs,
                },
                {
                    id: "usr-minji",
                    name: "최민지 (QA)",
                    email: "minji@barocss.dev",
                    role: "editor",
                    kind: "human",
                    teamspaceIds: [],
                    addedAt: baseTs,
                },
                {
                    id: "agent-claude-spec",
                    name: "claude-spec-agent",
                    role: "editor",
                    kind: "agent",
                    teamspaceIds: [],
                    agentToolset: "compact",
                    addedAt: baseTs,
                },
                {
                    id: "agent-analyst",
                    name: "analyst-agent",
                    role: "viewer",
                    kind: "agent",
                    teamspaceIds: [],
                    agentToolset: "sheets,notebook",
                    addedAt: baseTs,
                },
            ],
            policy: defaultPolicyForTier("team"),
            createdAt: baseTs,
            updatedAt: baseTs,
        },
        {
            id: "ws-company",
            name: "BaroCSS 전사",
            tier: "company",
            description: "부서별 격리, 기밀 등급 통제, Worktree PR 강제 및 감사 로그가 적용된 전사 거버넌스 공간",
            icon: "building",
            teamspaces: [
                {
                    id: "ts-exec",
                    key: "EXEC",
                    name: "경영·전략",
                    description: "전사 OKR, 핸드북, 분기 재무 실적 및 이사회 보고",
                    defaultRole: "viewer",
                    memberIds: ["usr-corp-ceo", "usr-corp-vpp", "usr-corp-ciso"],
                    createdAt: baseTs,
                },
                {
                    id: "ts-product",
                    key: "PROD",
                    name: "제품·디자인",
                    description: "전사 제품 로드맵, 디자인 시스템 및 스펙 거버넌스",
                    defaultRole: "editor",
                    memberIds: ["usr-corp-vpp", "usr-corp-design", "agent-corp-doc"],
                    createdAt: baseTs,
                },
                {
                    id: "ts-eng",
                    key: "ENG",
                    name: "엔지니어링",
                    description: "멀티테넌트 아키텍처, 인프라 보안 및 RFC 리뷰",
                    defaultRole: "editor",
                    memberIds: ["usr-corp-ciso", "usr-corp-eng", "agent-corp-doc", "agent-sec-auditor"],
                    createdAt: baseTs,
                },
            ],
            members: [
                {
                    id: "usr-corp-ceo",
                    name: "한승우 (CEO)",
                    email: "ceo@barocss.com",
                    role: "owner",
                    kind: "human",
                    teamspaceIds: ["ts-exec", "ts-product", "ts-eng"],
                    addedAt: baseTs,
                },
                {
                    id: "usr-corp-vpp",
                    name: "김지훈 (VP Product)",
                    email: "jihoon@barocss.com",
                    role: "admin",
                    kind: "human",
                    teamspaceIds: ["ts-exec", "ts-product"],
                    addedAt: baseTs,
                },
                {
                    id: "usr-corp-ciso",
                    name: "정하윤 (CISO)",
                    email: "security@barocss.com",
                    role: "admin",
                    kind: "human",
                    teamspaceIds: ["ts-exec", "ts-eng"],
                    addedAt: baseTs,
                },
                {
                    id: "usr-corp-eng",
                    name: "박도윤 (Staff Eng)",
                    email: "doyun@barocss.com",
                    role: "editor",
                    kind: "human",
                    teamspaceIds: ["ts-eng"],
                    addedAt: baseTs,
                },
                {
                    id: "usr-corp-design",
                    name: "이서연 (Design Lead)",
                    email: "seoyeon@barocss.com",
                    role: "editor",
                    kind: "human",
                    teamspaceIds: ["ts-product"],
                    addedAt: baseTs,
                },
                {
                    id: "agent-corp-doc",
                    name: "corp-doc-bot",
                    role: "editor",
                    kind: "agent",
                    teamspaceIds: ["ts-product", "ts-eng"],
                    agentToolset: "compact",
                    addedAt: baseTs,
                },
                {
                    id: "agent-sec-auditor",
                    name: "sec-auditor-bot",
                    role: "viewer",
                    kind: "agent",
                    teamspaceIds: ["ts-eng"],
                    agentToolset: "compact",
                    addedAt: baseTs,
                },
            ],
            policy: defaultPolicyForTier("company"),
            createdAt: baseTs,
            updatedAt: baseTs,
        },
    ];
}

export function loadWorkspaceProfiles(): WorkspaceProfile[] {
    try {
        const raw = window.localStorage.getItem(WS_PROFILES_STORAGE_KEY);
        if (!raw) return createDefaultWorkspaceProfiles();
        const parsed = JSON.parse(raw);
        if (!Array.isArray(parsed) || parsed.length === 0) return createDefaultWorkspaceProfiles();
        const valid = parsed.filter(
            (item): item is WorkspaceProfile =>
                Boolean(item) &&
                typeof item === "object" &&
                typeof (item as WorkspaceProfile).id === "string" &&
                typeof (item as WorkspaceProfile).name === "string" &&
                typeof (item as WorkspaceProfile).tier === "string" &&
                Boolean((item as WorkspaceProfile).policy),
        );
        return valid.length > 0 ? valid : createDefaultWorkspaceProfiles();
    } catch {
        return createDefaultWorkspaceProfiles();
    }
}

export function saveWorkspaceProfiles(profiles: WorkspaceProfile[]): void {
    try {
        window.localStorage.setItem(WS_PROFILES_STORAGE_KEY, JSON.stringify(profiles));
    } catch {
        // Ignore storage quota errors
    }
}

export function normalizeServerWorkspaceProfile(ws: {
    id: string;
    name: string;
    tier: WorkspaceTier;
    profile?: Partial<WorkspaceProfile>;
    createdAt?: string;
}): WorkspaceProfile {
    const p = ws.profile ?? {};
    const tier: WorkspaceTier =
        ws.tier === "personal" || ws.tier === "team" || ws.tier === "company"
            ? ws.tier
            : p.tier === "personal" || p.tier === "team" || p.tier === "company"
              ? p.tier
              : "team";
    const now = ws.createdAt || p.createdAt || new Date().toISOString();
    return {
        id: ws.id,
        name: ws.name || p.name || ws.id,
        tier,
        description: typeof p.description === "string" ? p.description : "",
        icon:
            p.icon === "user" || p.icon === "users" || p.icon === "building"
                ? p.icon
                : tier === "company"
                  ? "building"
                  : tier === "personal"
                    ? "user"
                    : "users",
        teamspaces: Array.isArray(p.teamspaces) ? p.teamspaces : [],
        members: Array.isArray(p.members) ? p.members : [],
        policy: p.policy ? {...defaultPolicyForTier(tier), ...p.policy} : defaultPolicyForTier(tier),
        createdAt: p.createdAt ?? now,
        updatedAt: p.updatedAt ?? now,
    };
}
