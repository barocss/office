import {useEffect, useMemo, useState} from "react";
import type {CSSProperties, FormEvent} from "react";
import {
    ArrowUpRight,
    Bot,
    Building2,
    Check,
    Copy,
    CreditCard,
    Download,
    KeyRound,
    Link2,
    Plus,
    RefreshCw,
    ScrollText,
    Settings,
    Shield,
    Trash2,
    User,
    Users,
    X,
} from "lucide-react";
import {defaultPolicyForTier} from "@barocss/office-schemas";
import type {
    TeamspaceRecord,
    UnitClassification,
    WorkspaceAuditEntry,
    WorkspaceMember,
    WorkspaceMemberRole,
    WorkspacePolicy,
    WorkspaceProfile,
    WorkspaceTier,
} from "@barocss/office-schemas";
import {useLocale} from "../lib/i18n.ts";
import {Badge, Button, IconButton, Input, SegmentedControl, Select} from "../ui/index.tsx";
import type {SegmentedOption, SelectOption} from "../ui/index.tsx";

export interface WorkspaceSettingsAuthUser {
    id: string;
    email: string;
    name: string;
    avatarColor?: string;
    createdAt?: string;
}

export interface WorkspaceSettingsModalProps {
    profile: WorkspaceProfile;
    unitCount: number;
    auditLogs: WorkspaceAuditEntry[];
    serverConnected?: boolean;
    currentUser?: WorkspaceSettingsAuthUser | null;
    onAccountDeleted?: () => void;
    onUpdateProfile: (next: WorkspaceProfile, auditAction?: string, auditDetail?: string) => void;
    onDeleteWorkspace?: () => void;
    canDelete?: boolean;
    onClose: () => void;
}

interface ServerInvitationRecord {
    id: string;
    workspaceId: string;
    email: string;
    role: WorkspaceMemberRole;
    invitedBy: string;
    expiresAt: string;
    acceptedAt?: string | null;
    createdAt: string;
}

interface ServerAgentTokenRecord {
    id: string;
    workspaceId: string;
    name: string;
    actor: string;
    role: "admin" | "editor" | "viewer";
    toolset?: string;
    createdBy: string;
    createdAt: string;
    revokedAt?: string | null;
}

type SettingsTab = "general" | "teamspaces" | "members" | "governance" | "audit" | "billing" | "privacy";

const ROLE_OPTIONS: Array<SelectOption<WorkspaceMemberRole>> = [
    {value: "owner", label: "Owner"},
    {value: "admin", label: "Admin"},
    {value: "editor", label: "Editor"},
    {value: "viewer", label: "Viewer"},
];

const INVITE_ROLE_OPTIONS: Array<SelectOption<WorkspaceMemberRole>> = [
    {value: "admin", label: "Admin"},
    {value: "editor", label: "Editor"},
    {value: "viewer", label: "Viewer"},
];

const AGENT_TOKEN_ROLE_OPTIONS: Array<SelectOption<"editor" | "viewer">> = [
    {value: "editor", label: "Editor"},
    {value: "viewer", label: "Viewer"},
];

const AGENT_TOOLSET_OPTIONS: Array<SelectOption<string>> = [
    {value: "compact", label: "compact"},
    {value: "sheets,collab", label: "sheets,collab"},
    {value: "spec", label: "spec"},
];

const CLASSIFICATION_OPTIONS: Array<SelectOption<UnitClassification>> = [
    {value: "public", label: "Public (공개)"},
    {value: "internal", label: "Internal (사내)"},
    {value: "confidential", label: "Confidential (대외비)"},
    {value: "restricted", label: "Restricted (극비)"},
];

const BACKDROP_STYLE: CSSProperties = {
    position: "fixed",
    inset: 0,
    zIndex: 9700,
    background: "rgba(9, 9, 11, 0.52)",
    backdropFilter: "blur(2px)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    padding: "24px 16px",
};

const MODAL_STYLE: CSSProperties = {
    width: "100%",
    maxWidth: 820,
    maxHeight: "calc(100vh - 48px)",
    background: "var(--ds-bg-surface)",
    border: "1px solid var(--ds-border)",
    borderRadius: "var(--ds-radius-lg)",
    boxShadow: "var(--ds-shadow-modal)",
    color: "var(--ds-text)",
    fontFamily: "var(--ds-font-sans)",
    display: "flex",
    flexDirection: "column",
    overflow: "hidden",
};

const SECTION_CARD_STYLE: CSSProperties = {
    background: "var(--ds-bg-surface)",
    border: "1px solid var(--ds-border)",
    borderRadius: "var(--ds-radius-md)",
    padding: "14px 16px",
    display: "flex",
    flexDirection: "column",
    gap: 12,
};

function tierLabel(tier: WorkspaceTier, t: (ko: string, en: string) => string): string {
    if (tier === "company") return t("회사용 (Company)", "Company");
    if (tier === "team") return t("팀용 (Team)", "Team");
    return t("개인용 (Personal)", "Personal");
}

function escapeCsvCell(value: string): string {
    if (/[",\r\n]/.test(value)) {
        return `"${value.replace(/"/g, '""')}"`;
    }
    return value;
}

function formatAuditTime(ts: string): string {
    try {
        const d = new Date(ts);
        if (Number.isNaN(d.getTime())) return ts;
        const pad = (n: number) => String(n).padStart(2, "0");
        return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
    } catch {
        return ts;
    }
}

function PolicyToggleRow({
    checked,
    title,
    description,
    testId,
    onToggle,
}: {
    checked: boolean;
    title: string;
    description: string;
    testId?: string;
    onToggle: (next: boolean) => void;
}) {
    return (
        <div
            style={{
                display: "flex",
                alignItems: "center",
                justifyContent: "space-between",
                gap: 14,
                padding: "10px 12px",
                borderRadius: "var(--ds-radius-sm)",
                border: "1px solid var(--ds-border)",
                background: "var(--ds-bg-canvas)",
            }}
        >
            <div style={{minWidth: 0}}>
                <div style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>{title}</div>
                <div style={{fontSize: 11.5, color: "var(--ds-text-muted)", marginTop: 2, lineHeight: 1.4}}>
                    {description}
                </div>
            </div>
            <button
                type="button"
                role="switch"
                aria-checked={checked}
                data-testid={testId}
                onClick={() => onToggle(!checked)}
                style={{
                    width: 38,
                    height: 22,
                    borderRadius: "var(--ds-radius-pill)",
                    border: checked ? "1px solid var(--ds-primary)" : "1px solid var(--ds-border-strong)",
                    background: checked ? "var(--ds-primary)" : "var(--ds-bg-subtle)",
                    padding: 2,
                    cursor: "pointer",
                    display: "inline-flex",
                    alignItems: "center",
                    justifyContent: checked ? "flex-end" : "flex-start",
                    flexShrink: 0,
                    transition:
                        "background var(--ds-dur-fast) var(--ds-ease), border-color var(--ds-dur-fast) var(--ds-ease)",
                }}
            >
                <span
                    style={{
                        width: 16,
                        height: 16,
                        borderRadius: "var(--ds-radius-pill)",
                        background: checked ? "var(--ds-primary-fg)" : "var(--ds-text-muted)",
                        display: "block",
                        boxShadow: "var(--ds-shadow-xs)",
                    }}
                />
            </button>
        </div>
    );
}

async function copyTextToClipboard(text: string): Promise<boolean> {
    try {
        if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
            await navigator.clipboard.writeText(text);
            return true;
        }
    } catch {
        // Fall back to execCommand copy below
    }
    try {
        const ta = document.createElement("textarea");
        ta.value = text;
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        const ok = document.execCommand("copy");
        document.body.removeChild(ta);
        return ok;
    } catch {
        return false;
    }
}

export function WorkspaceSettingsModal({
    profile,
    unitCount,
    auditLogs,
    serverConnected = false,
    currentUser = null,
    onAccountDeleted,
    onUpdateProfile,
    onDeleteWorkspace,
    canDelete = false,
    onClose,
}: WorkspaceSettingsModalProps) {
    const {t} = useLocale();
    const [tab, setTab] = useState<SettingsTab>("general");

    // General state
    const [nameDraft, setNameDraft] = useState(profile.name);
    const [descDraft, setDescDraft] = useState(profile.description);
    const [confirmDelete, setConfirmDelete] = useState(false);

    // Teamspace draft state
    const [tsKey, setTsKey] = useState("");
    const [tsName, setTsName] = useState("");
    const [tsDesc, setTsDesc] = useState("");
    const [tsDefaultRole, setTsDefaultRole] = useState<WorkspaceMemberRole>("editor");

    // Member draft state
    const [memberKind, setMemberKind] = useState<"human" | "agent">("human");
    const [memberName, setMemberName] = useState("");
    const [memberEmail, setMemberEmail] = useState("");
    const [memberToolset, setMemberToolset] = useState("compact");
    const [memberRole, setMemberRole] = useState<WorkspaceMemberRole>("editor");

    // Server-backed Invite Links state
    const [inviteEmail, setInviteEmail] = useState("");
    const [inviteRole, setInviteRole] = useState<WorkspaceMemberRole>("editor");
    const [invitations, setInvitations] = useState<ServerInvitationRecord[]>([]);
    const [generatedInviteUrl, setGeneratedInviteUrl] = useState<string | null>(null);
    const [inviteBusy, setInviteBusy] = useState(false);
    const [inviteError, setInviteError] = useState<string | null>(null);
    const [copiedKey, setCopiedKey] = useState<string | null>(null);

    // Server-backed DB MCP Agent Tokens state
    const [tokenName, setTokenName] = useState("");
    const [tokenRole, setTokenRole] = useState<"editor" | "viewer">("editor");
    const [tokenToolset, setTokenToolset] = useState("compact");
    const [agentTokens, setAgentTokens] = useState<ServerAgentTokenRecord[]>([]);
    const [tokensLoading, setTokensLoading] = useState(false);
    const [tokenBusy, setTokenBusy] = useState(false);
    const [tokenError, setTokenError] = useState<string | null>(null);
    const [revokingTokenId, setRevokingTokenId] = useState<string | null>(null);
    const [createdTokenSecret, setCreatedTokenSecret] = useState<{
        token: string;
        record: ServerAgentTokenRecord;
    } | null>(null);

    // Account & Privacy (GDPR) state
    const [exportBusy, setExportBusy] = useState(false);
    const [exportStatus, setExportStatus] = useState<string | null>(null);
    const [exportError, setExportError] = useState<string | null>(null);
    const [deletePassword, setDeletePassword] = useState("");
    const [deleteConfirmEmail, setDeleteConfirmEmail] = useState("");
    const [deleteBusy, setDeleteBusy] = useState(false);
    const [deleteError, setDeleteError] = useState<string | null>(null);
    const [serverRuntimeInfo, setServerRuntimeInfo] = useState<{
        storage?: string;
        blobStorage?: string;
        trustProxy?: boolean;
        corsRestricted?: boolean;
    } | null>(null);
    const [billingInfo, setBillingInfo] = useState<{
        provider: "polar" | "lemonsqueezy" | "none";
        enforceQuotas: boolean;
        subscription: {
            plan: "free" | "pro" | "business";
            status: string;
            currentPeriodEnd?: string | null;
        };
        limits: {
            plan: "free" | "pro" | "business";
            label: string;
            monthlyPriceUsd: number;
            maxUnits: number;
            maxBlobBytes: number;
            maxMcpCallsPerMonth: number;
            maxSeats: number;
        };
        usage: {
            periodYm: string;
            unitCount: number;
            memberCount: number;
            blobBytes: number;
            mcpCalls: number;
        };
        checkoutUrls: {pro: string | null; business: string | null};
        portalUrl: string | null;
    } | null>(null);

    useEffect(() => {
        if (!serverConnected) return;
        let cancelled = false;
        fetch("/api/health", {credentials: "include"})
            .then(r => (r.ok ? r.json() : null))
            .then((data: {storage?: string; blobStorage?: string; trustProxy?: boolean; corsRestricted?: boolean} | null) => {
                if (!cancelled && data) setServerRuntimeInfo(data);
            })
            .catch(() => {
                // Ignore health probe failures in offline/static mode
            });
        fetch(`/api/w/${encodeURIComponent(profile.id)}/billing`, {credentials: "include"})
            .then(r => (r.ok ? r.json() : null))
            .then(data => {
                if (!cancelled && data && data.subscription && data.limits && data.usage) {
                    setBillingInfo(data);
                }
            })
            .catch(() => {
                // Ignore billing fetch failures in offline/static mode
            });
        return () => {
            cancelled = true;
        };
    }, [serverConnected, profile.id]);

    // Constitution draft state
    const [newGuardrail, setNewGuardrail] = useState("");

    // Audit filter state
    const [auditFilter, setAuditFilter] = useState<"all" | "allowed" | "blocked">("all");

    useEffect(() => {
        setNameDraft(profile.name);
        setDescDraft(profile.description);
        setGeneratedInviteUrl(null);
        setCreatedTokenSecret(null);
        setInviteError(null);
        setTokenError(null);
    }, [profile.id, profile.name, profile.description]);

    const loadServerMembersData = async () => {
        if (!serverConnected) return;
        setTokensLoading(true);
        try {
            const wsIdEnc = encodeURIComponent(profile.id);
            const [invRes, tokRes] = await Promise.all([
                fetch(`/api/w/${wsIdEnc}/invitations`, {credentials: "include"}).catch(() => null),
                fetch(`/api/w/${wsIdEnc}/agent-tokens`, {credentials: "include"}).catch(() => null),
            ]);
            if (invRes && invRes.ok) {
                const invData = (await invRes.json()) as {invitations?: ServerInvitationRecord[]};
                if (Array.isArray(invData.invitations)) {
                    setInvitations(invData.invitations);
                }
            }
            if (tokRes && tokRes.ok) {
                const tokData = (await tokRes.json()) as {tokens?: ServerAgentTokenRecord[]};
                if (Array.isArray(tokData.tokens)) {
                    setAgentTokens(tokData.tokens);
                }
            }
        } finally {
            setTokensLoading(false);
        }
    };

    useEffect(() => {
        if (!serverConnected || tab !== "members") return;
        void loadServerMembersData();
    }, [serverConnected, tab, profile.id]);

    const handleCopy = async (key: string, text: string) => {
        const ok = await copyTextToClipboard(text);
        if (ok) {
            setCopiedKey(key);
            window.setTimeout(() => {
                setCopiedKey(prev => (prev === key ? null : prev));
            }, 1800);
        }
    };

    const handleCreateServerInvite = async (e: FormEvent) => {
        e.preventDefault();
        if (!serverConnected) return;
        const email = inviteEmail.trim();
        if (!email) return;
        setInviteBusy(true);
        setInviteError(null);
        try {
            const res = await fetch(`/api/w/${encodeURIComponent(profile.id)}/invitations`, {
                method: "POST",
                credentials: "include",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({email, role: inviteRole}),
            });
            const data = (await res.json().catch(() => null)) as {
                invitation?: ServerInvitationRecord;
                token?: string;
                invitePath?: string;
                error?: string;
                message?: string;
            } | null;
            if (!res.ok) {
                setInviteError(
                    data?.error ||
                        data?.message ||
                        t("초대 링크를 발급할 수 없습니다.", "Could not create invitation link."),
                );
                return;
            }
            const invitePath =
                data?.invitePath || (data?.token ? `/?invite=${encodeURIComponent(data.token)}` : "");
            if (invitePath) {
                const fullUrl = invitePath.startsWith("http")
                    ? invitePath
                    : `${window.location.origin}${invitePath.startsWith("/") ? invitePath : `/${invitePath}`}`;
                setGeneratedInviteUrl(fullUrl);
            }
            if (data?.invitation) {
                setInvitations(prev => [data.invitation!, ...prev.filter(i => i.id !== data.invitation!.id)]);
            }
            setInviteEmail("");
        } catch {
            setInviteError(t("서버 요청 중 오류가 발생했습니다.", "Network error while creating invitation."));
        } finally {
            setInviteBusy(false);
        }
    };

    const handleCreateAgentToken = async (e: FormEvent) => {
        e.preventDefault();
        if (!serverConnected) return;
        const name = tokenName.trim();
        if (!name) return;
        setTokenBusy(true);
        setTokenError(null);
        try {
            const actorSlug =
                name
                    .toLowerCase()
                    .replace(/[^a-z0-9_-]+/g, "-")
                    .replace(/^-+|-+$/g, "") || `agent-${Date.now().toString(36)}`;
            const res = await fetch(`/api/w/${encodeURIComponent(profile.id)}/agent-tokens`, {
                method: "POST",
                credentials: "include",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({
                    name,
                    actor: actorSlug,
                    role: tokenRole,
                    toolset: tokenToolset,
                }),
            });
            const data = (await res.json().catch(() => null)) as {
                token?: string;
                record?: ServerAgentTokenRecord;
                error?: string;
                message?: string;
            } | null;
            if (!res.ok || !data?.token || !data?.record) {
                setTokenError(
                    data?.error ||
                        data?.message ||
                        t("MCP 에이전트 토큰을 발급할 수 없습니다.", "Could not create MCP agent token."),
                );
                return;
            }
            setCreatedTokenSecret({token: data.token, record: data.record});
            setAgentTokens(prev => [data.record!, ...prev.filter(item => item.id !== data.record!.id)]);
            setTokenName("");
        } catch {
            setTokenError(t("서버 요청 중 오류가 발생했습니다.", "Network error while creating token."));
        } finally {
            setTokenBusy(false);
        }
    };

    const handleRevokeAgentToken = async (tok: ServerAgentTokenRecord) => {
        if (!serverConnected) return;
        setRevokingTokenId(tok.id);
        setTokenError(null);
        try {
            const res = await fetch(
                `/api/w/${encodeURIComponent(profile.id)}/agent-tokens/${encodeURIComponent(tok.id)}`,
                {
                    method: "DELETE",
                    credentials: "include",
                },
            );
            if (!res.ok) {
                const data = (await res.json().catch(() => null)) as {error?: string; message?: string} | null;
                setTokenError(
                    data?.error || data?.message || t("토큰을 폐기할 수 없습니다.", "Could not revoke token."),
                );
                return;
            }
            setAgentTokens(prev => prev.filter(item => item.id !== tok.id));
            if (createdTokenSecret?.record.id === tok.id) {
                setCreatedTokenSecret(null);
            }
        } catch {
            setTokenError(t("토큰 폐기 요청 중 오류가 발생했습니다.", "Network error while revoking token."));
        } finally {
            setRevokingTokenId(null);
        }
    };

    useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
            if (e.key === "Escape") onClose();
        };
        window.addEventListener("keydown", onKeyDown);
        return () => window.removeEventListener("keydown", onKeyDown);
    }, [onClose]);

    const showTeamspaces = profile.tier === "company";
    const showMembers = profile.tier === "team" || profile.tier === "company";
    const showGovernance = profile.tier === "team" || profile.tier === "company";
    const showAudit = profile.tier === "company" || auditLogs.length > 0;

    const tabOptions = useMemo<Array<SegmentedOption<SettingsTab>>>(() => {
        const list: Array<SegmentedOption<SettingsTab>> = [
            {
                value: "general",
                label: t("일반", "General"),
                icon: <Settings size={12} />,
            },
        ];
        if (showTeamspaces) {
            list.push({
                value: "teamspaces",
                label: t("부서", "Teamspaces"),
                icon: <Building2 size={12} />,
                badge: profile.teamspaces.length,
            });
        }
        if (showMembers) {
            list.push({
                value: "members",
                label: t("멤버 & AI", "Members & AI"),
                icon: <Users size={12} />,
                badge: profile.members.length,
            });
        }
        if (showGovernance) {
            list.push({
                value: "governance",
                label: t("거버넌스", "Governance"),
                icon: <Shield size={12} />,
            });
        }
        if (showAudit) {
            list.push({
                value: "audit",
                label: t("감사 로그", "Audit Log"),
                icon: <ScrollText size={12} />,
                badge: auditLogs.length,
            });
        }
        list.push({
            value: "billing",
            label: t("결제 & 사용량", "Billing & Usage"),
            icon: <CreditCard size={12} />,
        });
        list.push({
            value: "privacy",
            label: t("계정 & 개인정보", "Account & Privacy"),
            icon: <KeyRound size={12} />,
        });
        return list;
    }, [showTeamspaces, showMembers, showGovernance, showAudit, profile.teamspaces.length, profile.members.length, auditLogs.length, t]);

    useEffect(() => {
        if (!tabOptions.some(opt => opt.value === tab)) {
            setTab("general");
        }
    }, [tab, tabOptions]);

    const filteredAuditLogs = useMemo(() => {
        if (auditFilter === "all") return auditLogs;
        return auditLogs.filter(entry => entry.outcome === auditFilter);
    }, [auditLogs, auditFilter]);

    const emitUpdate = (partial: Partial<WorkspaceProfile>, auditAction?: string, auditDetail?: string) => {
        onUpdateProfile(
            {
                ...profile,
                ...partial,
                updatedAt: new Date().toISOString(),
            },
            auditAction,
            auditDetail,
        );
    };

    const handleSaveGeneral = (e: FormEvent) => {
        e.preventDefault();
        const trimmedName = nameDraft.trim();
        if (!trimmedName) return;
        emitUpdate(
            {
                name: trimmedName,
                description: descDraft.trim(),
            },
            "policy.updated",
            `워크스페이스 기본 정보 수정: ${trimmedName}`,
        );
    };

    const handleUpgradeTier = () => {
        const now = new Date().toISOString();
        if (profile.tier === "personal") {
            const nextPolicy = defaultPolicyForTier("team");
            const preservedPolicy: WorkspacePolicy = {
                ...nextPolicy,
                orgConstitution:
                    profile.policy.orgConstitution.length > 0
                        ? profile.policy.orgConstitution
                        : nextPolicy.orgConstitution,
            };
            emitUpdate(
                {
                    tier: "team",
                    icon: "users",
                    policy: preservedPolicy,
                },
                "policy.updated",
                "워크스페이스 등급 업그레이드: personal → team",
            );
            return;
        }
        if (profile.tier === "team") {
            const nextPolicy = defaultPolicyForTier("company");
            const preservedPolicy: WorkspacePolicy = {
                ...nextPolicy,
                orgConstitution:
                    profile.policy.orgConstitution.length > 0
                        ? profile.policy.orgConstitution
                        : nextPolicy.orgConstitution,
            };
            const seededTeamspaces: TeamspaceRecord[] =
                profile.teamspaces.length > 0
                    ? profile.teamspaces
                    : [
                          {
                              id: `ts-eng-${Date.now().toString(36)}`,
                              key: "ENG",
                              name: t("엔지니어링", "Engineering"),
                              description: t("제품 아키텍처·스펙·코드 연동 부서", "Architecture, specs, and engineering"),
                              defaultRole: "editor",
                              memberIds: profile.members.map(m => m.id),
                              createdAt: now,
                          },
                          {
                              id: `ts-prd-${(Date.now() + 1).toString(36)}`,
                              key: "PRD",
                              name: t("프로덕트", "Product"),
                              description: t("로드맵·PRD·릴리스 기획 부서", "Roadmap, PRDs, and release planning"),
                              defaultRole: "editor",
                              memberIds: profile.members.map(m => m.id),
                              createdAt: now,
                          },
                      ];
            emitUpdate(
                {
                    tier: "company",
                    icon: "building",
                    policy: preservedPolicy,
                    teamspaces: seededTeamspaces,
                },
                "policy.updated",
                "워크스페이스 등급 업그레이드: team → company",
            );
        }
    };

    const handleAddTeamspace = (e: FormEvent) => {
        e.preventDefault();
        const key = tsKey.trim().toUpperCase().replace(/[^A-Z0-9_-]/g, "").slice(0, 8);
        const name = tsName.trim();
        if (!key || !name) return;
        const record: TeamspaceRecord = {
            id: `ts-${key.toLowerCase()}-${Date.now().toString(36)}`,
            key,
            name,
            description: tsDesc.trim(),
            defaultRole: tsDefaultRole,
            memberIds: [],
            createdAt: new Date().toISOString(),
        };
        emitUpdate(
            {teamspaces: [...profile.teamspaces, record]},
            "teamspace.updated",
            `부서 추가: [${key}] ${name}`,
        );
        setTsKey("");
        setTsName("");
        setTsDesc("");
        setTsDefaultRole("editor");
    };

    const handleRemoveTeamspace = (ts: TeamspaceRecord) => {
        emitUpdate(
            {teamspaces: profile.teamspaces.filter(item => item.id !== ts.id)},
            "teamspace.updated",
            `부서 삭제: [${ts.key}] ${ts.name}`,
        );
    };

    const handleChangeTeamspaceRole = (ts: TeamspaceRecord, role: WorkspaceMemberRole) => {
        emitUpdate(
            {
                teamspaces: profile.teamspaces.map(item =>
                    item.id === ts.id ? {...item, defaultRole: role} : item,
                ),
            },
            "teamspace.updated",
            `부서 기본 역할 변경: [${ts.key}] → ${role}`,
        );
    };

    const handleAddMember = (e: FormEvent) => {
        e.preventDefault();
        const trimmedName = memberName.trim();
        if (!trimmedName) return;
        const nextMember: WorkspaceMember = {
            id: `${memberKind === "agent" ? "agent" : "usr"}-${Date.now().toString(36)}`,
            name: trimmedName,
            email: memberKind === "human" && memberEmail.trim() ? memberEmail.trim() : undefined,
            role: memberRole,
            kind: memberKind,
            teamspaceIds: [],
            agentToolset: memberKind === "agent" ? memberToolset.trim() || "compact" : undefined,
            addedAt: new Date().toISOString(),
        };
        emitUpdate(
            {members: [...profile.members, nextMember]},
            "member.updated",
            `${memberKind === "agent" ? "AI 에이전트" : "멤버"} 추가: ${trimmedName} (${memberRole})`,
        );
        setMemberName("");
        setMemberEmail("");
        setMemberToolset("compact");
        setMemberRole("editor");
    };

    const handleChangeMemberRole = (member: WorkspaceMember, role: WorkspaceMemberRole) => {
        emitUpdate(
            {
                members: profile.members.map(item => (item.id === member.id ? {...item, role} : item)),
            },
            "member.updated",
            `역할 변경: ${member.name} → ${role}`,
        );
    };

    const handleRemoveMember = (member: WorkspaceMember) => {
        emitUpdate(
            {members: profile.members.filter(item => item.id !== member.id)},
            "member.updated",
            `멤버 제거: ${member.name}`,
        );
    };

    const handleTogglePolicy = (
        key: "requireWorktreeForAgents" | "allowExternalShare" | "allowAgentAccessRestricted" | "enforceSpecSignoff",
        nextVal: boolean,
        label: string,
    ) => {
        emitUpdate(
            {
                policy: {
                    ...profile.policy,
                    [key]: nextVal,
                },
            },
            "policy.updated",
            `${label}: ${nextVal ? "활성화" : "비활성화"}`,
        );
    };

    const handleChangeDefaultClassification = (nextClassification: UnitClassification) => {
        emitUpdate(
            {
                policy: {
                    ...profile.policy,
                    defaultClassification: nextClassification,
                },
            },
            "policy.updated",
            `기본 기밀 등급 변경: ${nextClassification}`,
        );
    };

    const handleAddGuardrail = (e: FormEvent) => {
        e.preventDefault();
        const rule = newGuardrail.trim();
        if (!rule) return;
        emitUpdate(
            {
                policy: {
                    ...profile.policy,
                    orgConstitution: [...profile.policy.orgConstitution, rule],
                },
            },
            "policy.updated",
            `전사 Constitution 규칙 추가: ${rule.slice(0, 60)}`,
        );
        setNewGuardrail("");
    };

    const handleRemoveGuardrail = (index: number) => {
        const removed = profile.policy.orgConstitution[index];
        emitUpdate(
            {
                policy: {
                    ...profile.policy,
                    orgConstitution: profile.policy.orgConstitution.filter((_, i) => i !== index),
                },
            },
            "policy.updated",
            `전사 Constitution 규칙 삭제: ${(removed ?? "").slice(0, 60)}`,
        );
    };

    const handleExportAuditCsv = () => {
        const headers = ["timestamp", "actor", "actorKind", "action", "targetId", "detail", "outcome"];
        const rows = filteredAuditLogs.map(entry =>
            [
                entry.timestamp,
                entry.actor,
                entry.actorKind,
                entry.action,
                entry.targetId ?? "",
                entry.detail,
                entry.outcome,
            ]
                .map(cell => escapeCsvCell(String(cell)))
                .join(","),
        );
        const csv = `${headers.join(",")}\n${rows.join("\n")}\n`;
        const blob = new Blob([csv], {type: "text/csv;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `workspace-audit-${profile.id}.csv`;
        a.click();
        URL.revokeObjectURL(url);
    };

    const ownerCount = profile.members.filter(m => m.role === "owner").length;
    const isGeneralDirty = nameDraft.trim() !== profile.name || descDraft.trim() !== profile.description;

    return (
        <div style={BACKDROP_STYLE} onClick={onClose}>
            <div
                data-testid="workspace-settings-modal"
                role="dialog"
                aria-modal="true"
                aria-label={t("워크스페이스 설정", "Workspace Settings")}
                style={MODAL_STYLE}
                onClick={e => e.stopPropagation()}
            >
                {/* Header */}
                <div
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        padding: "14px 18px",
                        borderBottom: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                        gap: 10,
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 9, minWidth: 0}}>
                        <span
                            style={{
                                width: 28,
                                height: 28,
                                borderRadius: "var(--ds-radius-sm)",
                                background: "var(--ds-bg-subtle)",
                                border: "1px solid var(--ds-border)",
                                color: "var(--ds-text)",
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                flexShrink: 0,
                            }}
                        >
                            {profile.tier === "company" ? (
                                <Building2 size={15} />
                            ) : profile.tier === "team" ? (
                                <Users size={15} />
                            ) : (
                                <User size={15} />
                            )}
                        </span>
                        <div style={{minWidth: 0}}>
                            <div style={{display: "flex", alignItems: "center", gap: 7, flexWrap: "wrap"}}>
                                <span
                                    style={{
                                        fontSize: 14,
                                        fontWeight: 600,
                                        color: "var(--ds-text)",
                                        letterSpacing: "-0.015em",
                                    }}
                                >
                                    {profile.name}
                                </span>
                                <Badge tone={profile.tier === "company" ? "dark" : "neutral"} mono>
                                    {profile.tier.toUpperCase()}
                                </Badge>
                                <Badge mono>{unitCount} units</Badge>
                            </div>
                            <div style={{fontSize: 11.5, color: "var(--ds-text-muted)", marginTop: 1}}>
                                {t("워크스페이스 설정 · 등급 · 거버넌스", "Workspace settings, tier & governance")}
                            </div>
                        </div>
                    </div>
                    <IconButton size="xs" onClick={onClose} aria-label={t("닫기", "Close")}>
                        <X size={14} />
                    </IconButton>
                </div>

                {/* Tier-Adaptive Tab Bar */}
                <div
                    style={{
                        padding: "9px 18px",
                        borderBottom: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-canvas)",
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 8,
                        overflowX: "auto",
                    }}
                >
                    <SegmentedControl
                        value={tab}
                        onChange={setTab}
                        options={tabOptions}
                        ariaLabel={t("워크스페이스 설정 탭", "Workspace settings tabs")}
                    />
                </div>

                {/* Tab Body */}
                <div
                    style={{
                        flex: 1,
                        overflowY: "auto",
                        padding: "16px 18px 20px",
                        background: "var(--ds-bg-canvas)",
                        display: "flex",
                        flexDirection: "column",
                        gap: 14,
                    }}
                >
                    {/* 1. GENERAL TAB */}
                    {tab === "general" && (
                        <>
                            <form onSubmit={handleSaveGeneral} style={SECTION_CARD_STYLE}>
                                <div style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                    {t("기본 정보", "Workspace Profile")}
                                </div>
                                <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                    <span style={{fontSize: 11.5, fontWeight: 500, color: "var(--ds-text-secondary)"}}>
                                        {t("이름", "Name")}
                                    </span>
                                    <Input
                                        value={nameDraft}
                                        onChange={e => setNameDraft(e.target.value)}
                                        style={{width: "100%", boxSizing: "border-box"}}
                                    />
                                </label>
                                <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                    <span style={{fontSize: 11.5, fontWeight: 500, color: "var(--ds-text-secondary)"}}>
                                        {t("설명", "Description")}
                                    </span>
                                    <Input
                                        value={descDraft}
                                        onChange={e => setDescDraft(e.target.value)}
                                        placeholder={t("워크스페이스 설명을 입력하세요...", "Add a short description...")}
                                        style={{width: "100%", boxSizing: "border-box"}}
                                    />
                                </label>
                                <div style={{display: "flex", justifyContent: "flex-end"}}>
                                    <Button
                                        type="submit"
                                        variant="primary"
                                        size="sm"
                                        disabled={!nameDraft.trim() || !isGeneralDirty}
                                    >
                                        {t("변경 사항 저장", "Save Changes")}
                                    </Button>
                                </div>
                            </form>

                            {/* Tier & 1-click upgrade */}
                            <div style={SECTION_CARD_STYLE}>
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 12,
                                        flexWrap: "wrap",
                                    }}
                                >
                                    <div style={{minWidth: 0}}>
                                        <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                            <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                                {t("워크스페이스 등급", "Workspace Tier")}
                                            </span>
                                            <Badge tone={profile.tier === "company" ? "dark" : "neutral"}>
                                                {tierLabel(profile.tier, t)}
                                            </Badge>
                                        </div>
                                        <div style={{fontSize: 11.5, color: "var(--ds-text-muted)", marginTop: 4}}>
                                            {profile.tier === "personal"
                                                ? t(
                                                      "기존 문서와 유닛을 그대로 유지한 채 팀 협업·역할·AI 스코프 기능을 활성화할 수 있습니다.",
                                                      "Upgrade to Team to unlock collaboration, member roles, and AI scopes while keeping all units.",
                                                  )
                                                : profile.tier === "team"
                                                  ? t(
                                                        "기존 유닛을 유지한 채 부서(Teamspace), 기밀 등급, Worktree PR 강제 및 감사 로그를 활성화합니다.",
                                                        "Upgrade to Company to enable Teamspaces, classification, Worktree PR enforcement, and audit logs.",
                                                    )
                                                  : t(
                                                        "최고 등급(Company)이 활성화되어 있습니다. 부서·거버넌스·감사 로그를 모두 사용할 수 있습니다.",
                                                        "Company tier is active with Teamspaces, org governance, and audit logging enabled.",
                                                    )}
                                        </div>
                                    </div>
                                    {profile.tier !== "company" && (
                                        <Button
                                            variant="primary"
                                            size="sm"
                                            rightIcon={<ArrowUpRight size={13} />}
                                            onClick={handleUpgradeTier}
                                            data-testid="workspace-tier-upgrade-btn"
                                        >
                                            {profile.tier === "personal"
                                                ? t("개인 → 팀 업그레이드", "Upgrade: Personal → Team")
                                                : t("팀 → 회사 업그레이드", "Upgrade: Team → Company")}
                                        </Button>
                                    )}
                                </div>
                            </div>

                            {/* Cloud Storage & Server Runtime */}
                            <div style={SECTION_CARD_STYLE} data-testid="workspace-storage-runtime-card">
                                <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap"}}>
                                    <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                        {t("스토리지 & 클라우드 런타임", "Storage & Cloud Runtime")}
                                    </span>
                                    <Badge tone={serverConnected ? "success" : "neutral"} dot>
                                        {serverConnected
                                            ? t("서버 연결됨", "Server Connected")
                                            : t("브라우저 로컬", "Browser Local")}
                                    </Badge>
                                </div>
                                <div style={{display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 8}}>
                                    <div
                                        style={{
                                            padding: "8px 10px",
                                            borderRadius: "var(--ds-radius-md)",
                                            background: "var(--ds-bg-subtle)",
                                            border: "1px solid var(--ds-border-subtle)",
                                        }}
                                    >
                                        <div style={{fontSize: 11, color: "var(--ds-text-muted)"}}>
                                            {t("데이터베이스 엔진", "Database Engine")}
                                        </div>
                                        <div style={{fontSize: 12.5, fontWeight: 600, marginTop: 2, fontFamily: "var(--ds-font-mono)"}}>
                                            {serverRuntimeInfo?.storage === "sqlite"
                                                ? "SQLite WAL"
                                                : serverRuntimeInfo?.storage === "json"
                                                  ? "JSON Files"
                                                  : "IndexedDB"}
                                        </div>
                                    </div>
                                    <div
                                        style={{
                                            padding: "8px 10px",
                                            borderRadius: "var(--ds-radius-md)",
                                            background: "var(--ds-bg-subtle)",
                                            border: "1px solid var(--ds-border-subtle)",
                                        }}
                                    >
                                        <div style={{fontSize: 11, color: "var(--ds-text-muted)"}}>
                                            {t("첨부파일 Blob 스토리지", "Binary Blob Storage")}
                                        </div>
                                        <div style={{fontSize: 12.5, fontWeight: 600, marginTop: 2, fontFamily: "var(--ds-font-mono)"}}>
                                            {serverRuntimeInfo?.blobStorage === "r2"
                                                ? "Cloudflare R2 (SigV4)"
                                                : serverRuntimeInfo?.blobStorage === "s3"
                                                  ? "AWS S3 / S3-Compat"
                                                  : serverConnected
                                                    ? "Local Disk (/data/blobs)"
                                                    : "Browser Local"}
                                        </div>
                                    </div>
                                    <div
                                        style={{
                                            padding: "8px 10px",
                                            borderRadius: "var(--ds-radius-md)",
                                            background: "var(--ds-bg-subtle)",
                                            border: "1px solid var(--ds-border-subtle)",
                                        }}
                                    >
                                        <div style={{fontSize: 11, color: "var(--ds-text-muted)"}}>
                                            {t("프록시 & CORS 보안", "Proxy & CORS Guard")}
                                        </div>
                                        <div style={{fontSize: 12.5, fontWeight: 600, marginTop: 2}}>
                                            {serverRuntimeInfo?.trustProxy ? "TRUST_PROXY" : "Direct"} ·{" "}
                                            {serverRuntimeInfo?.corsRestricted ? "Strict CORS" : "Dev CORS"}
                                        </div>
                                    </div>
                                </div>
                            </div>

                            {/* Danger Zone */}
                            {canDelete && onDeleteWorkspace && (
                                <div
                                    style={{
                                        ...SECTION_CARD_STYLE,
                                        borderColor: "var(--ds-danger-border)",
                                        background: "var(--ds-danger-bg)",
                                    }}
                                >
                                    <div
                                        style={{
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            gap: 12,
                                            flexWrap: "wrap",
                                        }}
                                    >
                                        <div>
                                            <div style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-danger)"}}>
                                                {t("위험 영역 · 워크스페이스 삭제", "Danger Zone · Delete Workspace")}
                                            </div>
                                            <div style={{fontSize: 11.5, color: "var(--ds-text-secondary)", marginTop: 2}}>
                                                {t(
                                                    "워크스페이스와 포함된 로컬 데이터가 영구적으로 제거됩니다.",
                                                    "Permanently deletes this workspace and its local state.",
                                                )}
                                            </div>
                                        </div>
                                        {confirmDelete ? (
                                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                <Button
                                                    variant="secondary"
                                                    size="sm"
                                                    onClick={() => setConfirmDelete(false)}
                                                >
                                                    {t("취소", "Cancel")}
                                                </Button>
                                                <Button
                                                    variant="danger"
                                                    size="sm"
                                                    icon={<Trash2 size={12} />}
                                                    onClick={() => {
                                                        onDeleteWorkspace();
                                                        onClose();
                                                    }}
                                                    data-testid="workspace-delete-confirm-btn"
                                                >
                                                    {t("영구 삭제 확인", "Confirm Delete")}
                                                </Button>
                                            </div>
                                        ) : (
                                            <Button
                                                variant="danger"
                                                size="sm"
                                                icon={<Trash2 size={12} />}
                                                onClick={() => setConfirmDelete(true)}
                                                data-testid="workspace-delete-btn"
                                            >
                                                {t("워크스페이스 삭제", "Delete Workspace")}
                                            </Button>
                                        )}
                                    </div>
                                </div>
                            )}
                        </>
                    )}

                    {/* 2. TEAMSPACES TAB (Company only) */}
                    {tab === "teamspaces" && showTeamspaces && (
                        <>
                            <form onSubmit={handleAddTeamspace} style={SECTION_CARD_STYLE}>
                                <div style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                    {t("새 부서(Teamspace) 추가", "Add Teamspace")}
                                </div>
                                <div
                                    style={{
                                        display: "grid",
                                        gridTemplateColumns: "100px 1fr 1.2fr 120px auto",
                                        gap: 8,
                                        alignItems: "center",
                                    }}
                                >
                                    <Input
                                        value={tsKey}
                                        onChange={e => setTsKey(e.target.value.toUpperCase())}
                                        placeholder="KEY (SEC)"
                                        maxLength={8}
                                        style={{fontFamily: "var(--ds-font-mono)", fontSize: 12}}
                                    />
                                    <Input
                                        value={tsName}
                                        onChange={e => setTsName(e.target.value)}
                                        placeholder={t("부서 이름 (예: 보안팀)", "Name (e.g. Security)")}
                                    />
                                    <Input
                                        value={tsDesc}
                                        onChange={e => setTsDesc(e.target.value)}
                                        placeholder={t("설명 (선택)", "Description (optional)")}
                                    />
                                    <Select
                                        value={tsDefaultRole}
                                        onChange={setTsDefaultRole}
                                        options={ROLE_OPTIONS}
                                        ariaLabel={t("기본 역할", "Default role")}
                                        style={{width: "100%"}}
                                    />
                                    <Button
                                        type="submit"
                                        variant="primary"
                                        size="md"
                                        icon={<Plus size={13} />}
                                        disabled={!tsKey.trim() || !tsName.trim()}
                                    >
                                        {t("추가", "Add")}
                                    </Button>
                                </div>
                            </form>

                            <div style={SECTION_CARD_STYLE}>
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                    }}
                                >
                                    <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                        {t("등록된 부서 목록", "Active Teamspaces")}
                                    </span>
                                    <Badge mono>{profile.teamspaces.length}</Badge>
                                </div>

                                {profile.teamspaces.length === 0 ? (
                                    <div style={{fontSize: 12, color: "var(--ds-text-muted)", padding: "12px 0"}}>
                                        {t(
                                            "등록된 부서가 없습니다. 위 양식에서 첫 번째 부서를 추가하세요.",
                                            "No teamspaces yet. Add one above to organize departments.",
                                        )}
                                    </div>
                                ) : (
                                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                        {profile.teamspaces.map(ts => (
                                            <div
                                                key={ts.id}
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    gap: 10,
                                                    padding: "9px 11px",
                                                    borderRadius: "var(--ds-radius-sm)",
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-canvas)",
                                                }}
                                            >
                                                <div style={{minWidth: 0, flex: 1}}>
                                                    <div style={{display: "flex", alignItems: "center", gap: 7}}>
                                                        <Badge tone="dark" mono>
                                                            {ts.key}
                                                        </Badge>
                                                        <span
                                                            style={{
                                                                fontSize: 12.5,
                                                                fontWeight: 600,
                                                                color: "var(--ds-text)",
                                                            }}
                                                        >
                                                            {ts.name}
                                                        </span>
                                                    </div>
                                                    {ts.description && (
                                                        <div
                                                            style={{
                                                                fontSize: 11.5,
                                                                color: "var(--ds-text-muted)",
                                                                marginTop: 3,
                                                            }}
                                                        >
                                                            {ts.description}
                                                        </div>
                                                    )}
                                                </div>
                                                <div style={{display: "flex", alignItems: "center", gap: 6, flexShrink: 0}}>
                                                    <Select
                                                        value={ts.defaultRole}
                                                        onChange={role => handleChangeTeamspaceRole(ts, role)}
                                                        options={ROLE_OPTIONS}
                                                        ariaLabel={t("부서 기본 역할", "Teamspace default role")}
                                                    />
                                                    <IconButton
                                                        size="xs"
                                                        title={t("부서 삭제", "Remove teamspace")}
                                                        style={{color: "var(--ds-danger)"}}
                                                        onClick={() => handleRemoveTeamspace(ts)}
                                                    >
                                                        <Trash2 size={13} />
                                                    </IconButton>
                                                </div>
                                            </div>
                                        ))}
                                    </div>
                                )}
                            </div>
                        </>
                    )}

                    {/* 3. MEMBERS & AI TAB (Team & Company) */}
                    {tab === "members" && showMembers && (
                        <>
                            {serverConnected && (
                                <>
                                    {/* Server-backed Real Invite Link Card */}
                                    <form
                                        onSubmit={handleCreateServerInvite}
                                        style={SECTION_CARD_STYLE}
                                        data-testid="server-invite-card"
                                    >
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                                flexWrap: "wrap",
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 7}}>
                                                <Link2 size={14} style={{color: "var(--ds-text-secondary)"}} />
                                                <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                                    {t("실제 초대 링크 발급", "Workspace Invite Links")}
                                                </span>
                                                <Badge tone="success" dot>
                                                    LIVE
                                                </Badge>
                                            </div>
                                            {invitations.length > 0 && (
                                                <Badge mono>{invitations.length}</Badge>
                                            )}
                                        </div>

                                        <div
                                            style={{
                                                display: "grid",
                                                gridTemplateColumns: "1fr 120px auto",
                                                gap: 8,
                                                alignItems: "center",
                                            }}
                                        >
                                            <Input
                                                type="email"
                                                required
                                                data-testid="server-invite-email-input"
                                                value={inviteEmail}
                                                onChange={e => setInviteEmail(e.target.value)}
                                                placeholder={t("초대할 이메일 (예: alex@company.com)", "Email to invite (e.g. alex@company.com)")}
                                            />
                                            <Select
                                                value={inviteRole}
                                                onChange={setInviteRole}
                                                options={INVITE_ROLE_OPTIONS}
                                                ariaLabel={t("초대 역할", "Invitation role")}
                                                testId="server-invite-role-select"
                                                style={{width: "100%"}}
                                            />
                                            <Button
                                                type="submit"
                                                variant="secondary"
                                                size="md"
                                                icon={<Link2 size={13} />}
                                                disabled={inviteBusy || !inviteEmail.trim()}
                                                data-testid="server-invite-submit-btn"
                                            >
                                                {inviteBusy
                                                    ? t("발급 중...", "Creating...")
                                                    : t("초대 링크 생성", "Create Link")}
                                            </Button>
                                        </div>

                                        {inviteError && (
                                            <div
                                                role="alert"
                                                style={{
                                                    padding: "7px 10px",
                                                    borderRadius: "var(--ds-radius-sm)",
                                                    border: "1px solid var(--ds-danger-border)",
                                                    background: "var(--ds-danger-bg)",
                                                    color: "var(--ds-danger)",
                                                    fontSize: 11.5,
                                                }}
                                            >
                                                {inviteError}
                                            </div>
                                        )}

                                        {generatedInviteUrl && (
                                            <div
                                                data-testid="server-invite-link-box"
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    gap: 8,
                                                    padding: "8px 10px",
                                                    borderRadius: "var(--ds-radius-sm)",
                                                    border: "1px solid var(--ds-success-border)",
                                                    background: "var(--ds-success-bg)",
                                                }}
                                            >
                                                <code
                                                    style={{
                                                        fontFamily: "var(--ds-font-mono)",
                                                        fontSize: 11.5,
                                                        color: "var(--ds-text)",
                                                        overflow: "hidden",
                                                        textOverflow: "ellipsis",
                                                        whiteSpace: "nowrap",
                                                        minWidth: 0,
                                                        flex: 1,
                                                    }}
                                                    title={generatedInviteUrl}
                                                >
                                                    {generatedInviteUrl}
                                                </code>
                                                <Button
                                                    variant="secondary"
                                                    size="xs"
                                                    icon={
                                                        copiedKey === "invite-url" ? (
                                                            <Check size={12} />
                                                        ) : (
                                                            <Copy size={12} />
                                                        )
                                                    }
                                                    onClick={() => void handleCopy("invite-url", generatedInviteUrl)}
                                                    data-testid="server-invite-copy-btn"
                                                >
                                                    {copiedKey === "invite-url"
                                                        ? t("복사됨", "Copied")
                                                        : t("복사", "Copy")}
                                                </Button>
                                            </div>
                                        )}

                                        {invitations.length > 0 && (
                                            <div style={{display: "flex", flexDirection: "column", gap: 5}}>
                                                {invitations.slice(0, 6).map(inv => {
                                                    const isAccepted = Boolean(inv.acceptedAt);
                                                    return (
                                                        <div
                                                            key={inv.id}
                                                            style={{
                                                                display: "flex",
                                                                alignItems: "center",
                                                                justifyContent: "space-between",
                                                                gap: 8,
                                                                padding: "6px 9px",
                                                                borderRadius: "var(--ds-radius-sm)",
                                                                border: "1px solid var(--ds-border)",
                                                                background: "var(--ds-bg-canvas)",
                                                                fontSize: 11.5,
                                                            }}
                                                        >
                                                            <div
                                                                style={{
                                                                    display: "flex",
                                                                    alignItems: "center",
                                                                    gap: 7,
                                                                    minWidth: 0,
                                                                }}
                                                            >
                                                                <span
                                                                    style={{
                                                                        color: "var(--ds-text)",
                                                                        fontWeight: 500,
                                                                        overflow: "hidden",
                                                                        textOverflow: "ellipsis",
                                                                        whiteSpace: "nowrap",
                                                                    }}
                                                                >
                                                                    {inv.email}
                                                                </span>
                                                                <Badge mono>{inv.role}</Badge>
                                                            </div>
                                                            <Badge tone={isAccepted ? "success" : "warn"} dot>
                                                                {isAccepted
                                                                    ? t("수락됨", "Accepted")
                                                                    : t("대기 중", "Pending")}
                                                            </Badge>
                                                        </div>
                                                    );
                                                })}
                                            </div>
                                        )}
                                    </form>

                                    {/* Server-backed DB MCP Agent Tokens Card */}
                                    <div style={SECTION_CARD_STYLE} data-testid="server-agent-tokens-card">
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                                flexWrap: "wrap",
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 7}}>
                                                <KeyRound size={14} style={{color: "var(--ds-text-secondary)"}} />
                                                <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                                    {t("MCP 에이전트 토큰 발급 & 회수", "MCP Agent Tokens (DB-Backed)")}
                                                </span>
                                                <Badge mono>{agentTokens.filter(tok => !tok.revokedAt).length}</Badge>
                                            </div>
                                            <IconButton
                                                size="xs"
                                                title={t("토큰 목록 새로고침", "Refresh tokens")}
                                                onClick={() => void loadServerMembersData()}
                                                disabled={tokensLoading}
                                            >
                                                <RefreshCw size={12} />
                                            </IconButton>
                                        </div>

                                        <form
                                            onSubmit={handleCreateAgentToken}
                                            style={{
                                                display: "grid",
                                                gridTemplateColumns: "1fr 110px 136px auto",
                                                gap: 8,
                                                alignItems: "center",
                                            }}
                                        >
                                            <Input
                                                required
                                                data-testid="mcp-token-name-input"
                                                value={tokenName}
                                                onChange={e => setTokenName(e.target.value)}
                                                placeholder={t("토큰 이름 (예: claude-code-agent)", "Token name (e.g. claude-code-agent)")}
                                            />
                                            <Select
                                                value={tokenRole}
                                                onChange={setTokenRole}
                                                options={AGENT_TOKEN_ROLE_OPTIONS}
                                                ariaLabel={t("토큰 역할", "Token role")}
                                                testId="mcp-token-role-select"
                                                style={{width: "100%"}}
                                            />
                                            <Select
                                                value={tokenToolset}
                                                onChange={setTokenToolset}
                                                options={AGENT_TOOLSET_OPTIONS}
                                                ariaLabel={t("MCP Toolset", "MCP Toolset")}
                                                testId="mcp-token-toolset-select"
                                                style={{width: "100%"}}
                                            />
                                            <Button
                                                type="submit"
                                                variant="primary"
                                                size="md"
                                                icon={<KeyRound size={12} />}
                                                disabled={tokenBusy || !tokenName.trim()}
                                                data-testid="mcp-token-create-btn"
                                            >
                                                {tokenBusy ? t("발급 중...", "Issuing...") : t("토큰 발급", "Issue Token")}
                                            </Button>
                                        </form>

                                        {tokenError && (
                                            <div
                                                role="alert"
                                                style={{
                                                    padding: "7px 10px",
                                                    borderRadius: "var(--ds-radius-sm)",
                                                    border: "1px solid var(--ds-danger-border)",
                                                    background: "var(--ds-danger-bg)",
                                                    color: "var(--ds-danger)",
                                                    fontSize: 11.5,
                                                }}
                                            >
                                                {tokenError}
                                            </div>
                                        )}

                                        {createdTokenSecret && (() => {
                                            const mcpUrl = `${window.location.origin}/api/w/${encodeURIComponent(profile.id)}/mcp`;
                                            const mcpSnippet = JSON.stringify(
                                                {
                                                    mcpServers: {
                                                        "barocss-office": {
                                                            type: "http",
                                                            url: mcpUrl,
                                                            headers: {
                                                                Authorization: `Bearer ${createdTokenSecret.token}`,
                                                            },
                                                        },
                                                    },
                                                },
                                                null,
                                                2,
                                            );
                                            return (
                                                <div
                                                    data-testid="mcp-token-secret-box"
                                                    style={{
                                                        padding: "11px 12px",
                                                        borderRadius: "var(--ds-radius-sm)",
                                                        border: "1px solid var(--ds-warn-border)",
                                                        background: "var(--ds-warn-bg)",
                                                        display: "flex",
                                                        flexDirection: "column",
                                                        gap: 9,
                                                    }}
                                                >
                                                    <div
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            gap: 8,
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                fontSize: 11.5,
                                                                fontWeight: 600,
                                                                color: "var(--ds-warn)",
                                                            }}
                                                        >
                                                            {t(
                                                                "1회성 시크릿 — 지금 복사해 두세요. 창을 닫으면 다시 확인할 수 없습니다.",
                                                                "One-time secret — copy now. It will not be shown again.",
                                                            )}
                                                        </span>
                                                        <IconButton
                                                            size="xs"
                                                            aria-label={t("시크릿 박스 닫기", "Dismiss secret")}
                                                            onClick={() => setCreatedTokenSecret(null)}
                                                        >
                                                            <X size={12} />
                                                        </IconButton>
                                                    </div>

                                                    <div
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            gap: 8,
                                                            padding: "7px 9px",
                                                            borderRadius: "var(--ds-radius-xs)",
                                                            border: "1px solid var(--ds-border)",
                                                            background: "var(--ds-bg-surface)",
                                                        }}
                                                    >
                                                        <code
                                                            data-testid="mcp-token-plaintext"
                                                            style={{
                                                                fontFamily: "var(--ds-font-mono)",
                                                                fontSize: 11.5,
                                                                color: "var(--ds-text)",
                                                                overflow: "hidden",
                                                                textOverflow: "ellipsis",
                                                                whiteSpace: "nowrap",
                                                                flex: 1,
                                                                minWidth: 0,
                                                            }}
                                                        >
                                                            {createdTokenSecret.token}
                                                        </code>
                                                        <Button
                                                            variant="secondary"
                                                            size="xs"
                                                            icon={
                                                                copiedKey === "mcp-token" ? (
                                                                    <Check size={12} />
                                                                ) : (
                                                                    <Copy size={12} />
                                                                )
                                                            }
                                                            onClick={() =>
                                                                void handleCopy("mcp-token", createdTokenSecret.token)
                                                            }
                                                            data-testid="mcp-token-copy-btn"
                                                        >
                                                            {copiedKey === "mcp-token"
                                                                ? t("복사됨", "Copied")
                                                                : t("토큰 복사", "Copy Token")}
                                                        </Button>
                                                    </div>

                                                    <div style={{display: "flex", flexDirection: "column", gap: 5}}>
                                                        <div
                                                            style={{
                                                                display: "flex",
                                                                alignItems: "center",
                                                                justifyContent: "space-between",
                                                                gap: 8,
                                                            }}
                                                        >
                                                            <span
                                                                style={{
                                                                    fontSize: 11,
                                                                    fontWeight: 600,
                                                                    color: "var(--ds-text-secondary)",
                                                                }}
                                                            >
                                                                {t(
                                                                    "Claude / Codex HTTP MCP 설정 스니펫",
                                                                    "Claude / Codex HTTP MCP Snippet",
                                                                )}
                                                            </span>
                                                            <Button
                                                                variant="secondary"
                                                                size="xs"
                                                                icon={
                                                                    copiedKey === "mcp-snippet" ? (
                                                                        <Check size={12} />
                                                                    ) : (
                                                                        <Copy size={12} />
                                                                    )
                                                                }
                                                                onClick={() =>
                                                                    void handleCopy("mcp-snippet", mcpSnippet)
                                                                }
                                                                data-testid="mcp-snippet-copy-btn"
                                                            >
                                                                {copiedKey === "mcp-snippet"
                                                                    ? t("스니펫 복사됨", "Copied")
                                                                    : t("스니펫 복사", "Copy Snippet")}
                                                            </Button>
                                                        </div>
                                                        <pre
                                                            style={{
                                                                margin: 0,
                                                                padding: "8px 10px",
                                                                borderRadius: "var(--ds-radius-xs)",
                                                                border: "1px solid var(--ds-border)",
                                                                background: "var(--ds-bg-surface)",
                                                                fontFamily: "var(--ds-font-mono)",
                                                                fontSize: 10.5,
                                                                lineHeight: 1.45,
                                                                color: "var(--ds-text)",
                                                                overflowX: "auto",
                                                            }}
                                                        >
                                                            {mcpSnippet}
                                                        </pre>
                                                    </div>
                                                </div>
                                            );
                                        })()}

                                        {agentTokens.filter(tok => !tok.revokedAt).length === 0 ? (
                                            <div style={{fontSize: 12, color: "var(--ds-text-muted)", padding: "6px 0"}}>
                                                {tokensLoading
                                                    ? t("토큰 목록을 불러오는 중...", "Loading agent tokens...")
                                                    : t(
                                                          "발급된 활성 MCP 에이전트 토큰이 없습니다.",
                                                          "No active MCP agent tokens issued yet.",
                                                      )}
                                            </div>
                                        ) : (
                                            <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                                {agentTokens
                                                    .filter(tok => !tok.revokedAt)
                                                    .map(tok => (
                                                        <div
                                                            key={tok.id}
                                                            data-testid={`mcp-token-row-${tok.id}`}
                                                            style={{
                                                                display: "flex",
                                                                alignItems: "center",
                                                                justifyContent: "space-between",
                                                                gap: 10,
                                                                padding: "8px 10px",
                                                                borderRadius: "var(--ds-radius-sm)",
                                                                border: "1px solid var(--ds-border)",
                                                                background: "var(--ds-bg-canvas)",
                                                            }}
                                                        >
                                                            <div style={{minWidth: 0}}>
                                                                <div
                                                                    style={{
                                                                        display: "flex",
                                                                        alignItems: "center",
                                                                        gap: 6,
                                                                        flexWrap: "wrap",
                                                                    }}
                                                                >
                                                                    <span
                                                                        style={{
                                                                            fontSize: 12.5,
                                                                            fontWeight: 600,
                                                                            color: "var(--ds-text)",
                                                                        }}
                                                                    >
                                                                        {tok.name}
                                                                    </span>
                                                                    <Badge tone="dark" mono>
                                                                        {tok.role}
                                                                    </Badge>
                                                                    {tok.toolset && (
                                                                        <Badge mono>{tok.toolset}</Badge>
                                                                    )}
                                                                </div>
                                                                <div
                                                                    style={{
                                                                        fontSize: 11,
                                                                        fontFamily: "var(--ds-font-mono)",
                                                                        color: "var(--ds-text-muted)",
                                                                        marginTop: 2,
                                                                    }}
                                                                >
                                                                    actor: {tok.actor} · {formatAuditTime(tok.createdAt)}
                                                                </div>
                                                            </div>
                                                            <Button
                                                                variant="danger"
                                                                size="xs"
                                                                disabled={revokingTokenId === tok.id}
                                                                onClick={() => void handleRevokeAgentToken(tok)}
                                                                data-testid={`mcp-token-revoke-${tok.id}`}
                                                            >
                                                                {revokingTokenId === tok.id
                                                                    ? t("폐기 중...", "Revoking...")
                                                                    : t("폐기 (Revoke)", "Revoke")}
                                                            </Button>
                                                        </div>
                                                    ))}
                                            </div>
                                        )}
                                    </div>
                                </>
                            )}

                            <form onSubmit={handleAddMember} style={SECTION_CARD_STYLE}>
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 8,
                                        flexWrap: "wrap",
                                    }}
                                >
                                    <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                        {t("구성원 또는 AI 에이전트 초대", "Add Member or Scoped AI Agent")}
                                    </span>
                                    <SegmentedControl
                                        value={memberKind}
                                        onChange={setMemberKind}
                                        ariaLabel={t("초대 유형", "Member kind")}
                                        options={[
                                            {value: "human", label: t("구성원", "Human"), icon: <User size={11} />},
                                            {value: "agent", label: t("AI 에이전트", "AI Agent"), icon: <Bot size={11} />},
                                        ]}
                                    />
                                </div>

                                <div
                                    style={{
                                        display: "grid",
                                        gridTemplateColumns: "1fr 1.1fr 116px auto",
                                        gap: 8,
                                        alignItems: "center",
                                    }}
                                >
                                    <Input
                                        value={memberName}
                                        onChange={e => setMemberName(e.target.value)}
                                        placeholder={
                                            memberKind === "agent"
                                                ? t("에이전트 이름 (예: Codex Spec Reviewer)", "Agent name (e.g. Codex Reviewer)")
                                                : t("이름 (예: 김서연)", "Name (e.g. Alex Kim)")
                                        }
                                    />
                                    {memberKind === "agent" ? (
                                        <Input
                                            value={memberToolset}
                                            onChange={e => setMemberToolset(e.target.value)}
                                            placeholder="toolset (compact / sheets,collab / spec)"
                                            style={{fontFamily: "var(--ds-font-mono)", fontSize: 12}}
                                        />
                                    ) : (
                                        <Input
                                            type="email"
                                            value={memberEmail}
                                            onChange={e => setMemberEmail(e.target.value)}
                                            placeholder={t("이메일 (예: alex@acme.io)", "Email (optional)")}
                                        />
                                    )}
                                    <Select
                                        value={memberRole}
                                        onChange={setMemberRole}
                                        options={ROLE_OPTIONS}
                                        ariaLabel={t("멤버 역할", "Member role")}
                                        style={{width: "100%"}}
                                    />
                                    <Button
                                        type="submit"
                                        variant="primary"
                                        size="md"
                                        icon={<Plus size={13} />}
                                        disabled={!memberName.trim()}
                                    >
                                        {t("추가", "Add")}
                                    </Button>
                                </div>
                            </form>

                            <div style={SECTION_CARD_STYLE}>
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                    }}
                                >
                                    <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                        {t("구성원 & AI 에이전트 목록", "Members & AI Agents")}
                                    </span>
                                    <Badge mono>{profile.members.length}</Badge>
                                </div>

                                {profile.members.length === 0 ? (
                                    <div style={{fontSize: 12, color: "var(--ds-text-muted)", padding: "12px 0"}}>
                                        {t("등록된 멤버가 없습니다.", "No members yet.")}
                                    </div>
                                ) : (
                                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                        {profile.members.map(member => {
                                            const isLastOwner = member.role === "owner" && ownerCount <= 1;
                                            return (
                                                <div
                                                    key={member.id}
                                                    style={{
                                                        display: "flex",
                                                        alignItems: "center",
                                                        justifyContent: "space-between",
                                                        gap: 10,
                                                        padding: "9px 11px",
                                                        borderRadius: "var(--ds-radius-sm)",
                                                        border: "1px solid var(--ds-border)",
                                                        background: "var(--ds-bg-canvas)",
                                                    }}
                                                >
                                                    <div style={{display: "flex", alignItems: "center", gap: 9, minWidth: 0}}>
                                                        <span
                                                            style={{
                                                                width: 26,
                                                                height: 26,
                                                                borderRadius: "var(--ds-radius-sm)",
                                                                background:
                                                                    member.kind === "agent"
                                                                        ? "var(--ds-primary)"
                                                                        : "var(--ds-bg-subtle)",
                                                                color:
                                                                    member.kind === "agent"
                                                                        ? "var(--ds-primary-fg)"
                                                                        : "var(--ds-text-secondary)",
                                                                border: "1px solid var(--ds-border)",
                                                                display: "inline-flex",
                                                                alignItems: "center",
                                                                justifyContent: "center",
                                                                flexShrink: 0,
                                                            }}
                                                        >
                                                            {member.kind === "agent" ? (
                                                                <Bot size={13} />
                                                            ) : (
                                                                <User size={13} />
                                                            )}
                                                        </span>
                                                        <div style={{minWidth: 0}}>
                                                            <div
                                                                style={{
                                                                    display: "flex",
                                                                    alignItems: "center",
                                                                    gap: 6,
                                                                    flexWrap: "wrap",
                                                                }}
                                                            >
                                                                <span
                                                                    style={{
                                                                        fontSize: 12.5,
                                                                        fontWeight: 600,
                                                                        color: "var(--ds-text)",
                                                                    }}
                                                                >
                                                                    {member.name}
                                                                </span>
                                                                {member.kind === "agent" && (
                                                                    <Badge tone="dark" mono>
                                                                        AI · {member.agentToolset || "compact"}
                                                                    </Badge>
                                                                )}
                                                            </div>
                                                            {member.email && (
                                                                <div
                                                                    style={{
                                                                        fontSize: 11,
                                                                        color: "var(--ds-text-muted)",
                                                                        marginTop: 1,
                                                                    }}
                                                                >
                                                                    {member.email}
                                                                </div>
                                                            )}
                                                        </div>
                                                    </div>
                                                    <div
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "center",
                                                            gap: 6,
                                                            flexShrink: 0,
                                                        }}
                                                    >
                                                        <Select
                                                            value={member.role}
                                                            onChange={nextRole =>
                                                                handleChangeMemberRole(member, nextRole)
                                                            }
                                                            options={ROLE_OPTIONS}
                                                            ariaLabel={`${member.name} role`}
                                                        />
                                                        <IconButton
                                                            size="xs"
                                                            disabled={isLastOwner}
                                                            title={
                                                                isLastOwner
                                                                    ? t("최소 1명의 소유자가 필요합니다", "At least one owner is required")
                                                                    : t("제거", "Remove")
                                                            }
                                                            style={{
                                                                color: isLastOwner ? undefined : "var(--ds-danger)",
                                                            }}
                                                            onClick={() => handleRemoveMember(member)}
                                                        >
                                                            <Trash2 size={13} />
                                                        </IconButton>
                                                    </div>
                                                </div>
                                            );
                                        })}
                                    </div>
                                )}
                            </div>
                        </>
                    )}

                    {/* 4. GOVERNANCE TAB (Team & Company) */}
                    {tab === "governance" && showGovernance && (
                        <>
                            <div style={SECTION_CARD_STYLE}>
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 8,
                                    }}
                                >
                                    <div>
                                        <div style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                            {t("보안 & AI 거버넌스 정책", "Security & AI Governance Policies")}
                                        </div>
                                        <div style={{fontSize: 11.5, color: "var(--ds-text-muted)", marginTop: 2}}>
                                            {t(
                                                "변경 즉시 워크스페이스와 MCP 에이전트 런타임에 적용되며 감사 로그에 기록됩니다.",
                                                "Changes take effect immediately across workspace actions and AI agents.",
                                            )}
                                        </div>
                                    </div>
                                    <Select
                                        value={profile.policy.defaultClassification}
                                        onChange={handleChangeDefaultClassification}
                                        options={CLASSIFICATION_OPTIONS}
                                        ariaLabel={t("기본 기밀 등급", "Default classification")}
                                    />
                                </div>

                                <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                                    <PolicyToggleRow
                                        checked={profile.policy.requireWorktreeForAgents}
                                        testId="policy-toggle-worktree"
                                        title={t(
                                            "AI 에이전트 직접 쓰기 차단 · Worktree PR 강제",
                                            "Block direct AI writes · Enforce Worktree PRs",
                                        )}
                                        description={t(
                                            "AI 에이전트 및 MCP 도구가 원본 문서를 직접 수정하지 못하고, Worktree PR 제안으로만 제출하도록 제한합니다.",
                                            "Prevent AI agents from mutating live units directly; require Worktree PR review & merge.",
                                        )}
                                        onToggle={next =>
                                            handleTogglePolicy(
                                                "requireWorktreeForAgents",
                                                next,
                                                "AI Worktree PR 강제",
                                            )
                                        }
                                    />
                                    <PolicyToggleRow
                                        checked={profile.policy.allowExternalShare}
                                        testId="policy-toggle-external-share"
                                        title={t("외부 공유 링크 허용", "Allow external share links")}
                                        description={t(
                                            "읽기/검토/응답용 외부 URL 공유 링크 생성을 허용합니다.",
                                            "Allow creating external view, review, and form-fill links.",
                                        )}
                                        onToggle={next =>
                                            handleTogglePolicy("allowExternalShare", next, "외부 공유 링크 허용")
                                        }
                                    />
                                    <PolicyToggleRow
                                        checked={profile.policy.allowAgentAccessRestricted}
                                        testId="policy-toggle-restricted"
                                        title={t(
                                            "Restricted 기밀 문서 AI 접근 허용",
                                            "Allow AI access to Restricted units",
                                        )}
                                        description={t(
                                            "비활성화 시 Restricted 등급으로 분류된 문서는 AI 에이전트 컨텍스트 및 MCP 조회에서 자동 차단됩니다.",
                                            "When off, units marked Restricted are blocked from AI context and MCP reads.",
                                        )}
                                        onToggle={next =>
                                            handleTogglePolicy(
                                                "allowAgentAccessRestricted",
                                                next,
                                                "Restricted 문서 AI 접근",
                                            )
                                        }
                                    />
                                    <PolicyToggleRow
                                        checked={profile.policy.enforceSpecSignoff}
                                        testId="policy-toggle-spec-signoff"
                                        title={t(
                                            "Spec Studio 필수 승인 게이트 강제",
                                            "Enforce Spec Studio sign-off gate",
                                        )}
                                        description={t(
                                            "프로덕션 배포 전 Spec 문서의 필수 리뷰어 승인을 요구합니다.",
                                            "Require mandatory reviewer sign-offs on Spec documents before launch.",
                                        )}
                                        onToggle={next =>
                                            handleTogglePolicy(
                                                "enforceSpecSignoff",
                                                next,
                                                "Spec Studio 승인 게이트 강제",
                                            )
                                        }
                                    />
                                </div>
                            </div>

                            {/* Org Constitution Editor */}
                            <div style={SECTION_CARD_STYLE}>
                                <div>
                                    <div style={{display: "flex", alignItems: "center", gap: 7}}>
                                        <span style={{fontSize: 12.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                            {t("전사 공통 Constitution (Org Guardrails)", "Org Constitution (Guardrails)")}
                                        </span>
                                        <Badge mono>{profile.policy.orgConstitution.length}</Badge>
                                    </div>
                                    <div style={{fontSize: 11.5, color: "var(--ds-text-muted)", marginTop: 2}}>
                                        {t(
                                            "여기에 정의된 원칙은 워크스페이스 내 모든 Spec Studio 프로젝트에 자동 상속됩니다.",
                                            "Rules defined here are automatically inherited by all Spec Studio projects.",
                                        )}
                                    </div>
                                </div>

                                {profile.policy.orgConstitution.length === 0 ? (
                                    <div style={{fontSize: 12, color: "var(--ds-text-muted)", padding: "6px 0"}}>
                                        {t(
                                            "등록된 전사 원칙이 없습니다. 아래에서 첫 번째 가드레일을 추가하세요.",
                                            "No organization guardrails yet. Add one below.",
                                        )}
                                    </div>
                                ) : (
                                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                        {profile.policy.orgConstitution.map((rule, idx) => (
                                            <div
                                                key={`${idx}-${rule}`}
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    gap: 10,
                                                    padding: "8px 10px",
                                                    borderRadius: "var(--ds-radius-sm)",
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-canvas)",
                                                }}
                                            >
                                                <div style={{display: "flex", alignItems: "flex-start", gap: 8, minWidth: 0}}>
                                                    <Badge mono style={{marginTop: 1}}>
                                                        #{idx + 1}
                                                    </Badge>
                                                    <span
                                                        style={{
                                                            fontSize: 12,
                                                            lineHeight: 1.45,
                                                            color: "var(--ds-text)",
                                                        }}
                                                    >
                                                        {rule}
                                                    </span>
                                                </div>
                                                <IconButton
                                                    size="xs"
                                                    title={t("원칙 삭제", "Remove guardrail")}
                                                    style={{color: "var(--ds-danger)"}}
                                                    onClick={() => handleRemoveGuardrail(idx)}
                                                >
                                                    <Trash2 size={13} />
                                                </IconButton>
                                            </div>
                                        ))}
                                    </div>
                                )}

                                <form
                                    onSubmit={handleAddGuardrail}
                                    style={{display: "flex", alignItems: "center", gap: 8}}
                                >
                                    <Input
                                        value={newGuardrail}
                                        onChange={e => setNewGuardrail(e.target.value)}
                                        placeholder={t(
                                            "새 전사 가드레일 입력 (예: 고객 PII는 외부 모델로 전송하지 않는다)...",
                                            "Add an org-wide guardrail (e.g. Never send customer PII to external models)...",
                                        )}
                                        style={{flex: 1}}
                                    />
                                    <Button
                                        type="submit"
                                        variant="primary"
                                        size="md"
                                        icon={<Plus size={13} />}
                                        disabled={!newGuardrail.trim()}
                                    >
                                        {t("추가", "Add")}
                                    </Button>
                                </form>
                            </div>
                        </>
                    )}

                    {/* 5. AUDIT LOG TAB */}
                    {tab === "audit" && showAudit && (
                        <div style={SECTION_CARD_STYLE}>
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                    gap: 10,
                                    flexWrap: "wrap",
                                }}
                            >
                                <SegmentedControl
                                    value={auditFilter}
                                    onChange={setAuditFilter}
                                    ariaLabel={t("감사 로그 필터", "Audit log filter")}
                                    options={[
                                        {value: "all", label: t("전체", "All"), badge: auditLogs.length},
                                        {
                                            value: "allowed",
                                            label: t("허용", "Allowed"),
                                            badge: auditLogs.filter(e => e.outcome === "allowed").length,
                                        },
                                        {
                                            value: "blocked",
                                            label: t("차단", "Blocked"),
                                            badge: auditLogs.filter(e => e.outcome === "blocked").length,
                                            dot: auditLogs.some(e => e.outcome === "blocked") ? "danger" : false,
                                        },
                                    ]}
                                />
                                <Button
                                    variant="secondary"
                                    size="sm"
                                    icon={<Download size={12} />}
                                    onClick={handleExportAuditCsv}
                                    disabled={filteredAuditLogs.length === 0}
                                >
                                    {t("CSV 내보내기", "Export CSV")}
                                </Button>
                            </div>

                            {filteredAuditLogs.length === 0 ? (
                                <div
                                    style={{
                                        padding: "24px 12px",
                                        textAlign: "center",
                                        fontSize: 12,
                                        color: "var(--ds-text-muted)",
                                        border: "1px dashed var(--ds-border)",
                                        borderRadius: "var(--ds-radius-sm)",
                                    }}
                                >
                                    {t("조건에 맞는 감사 로그 항목이 없습니다.", "No audit log entries match this filter.")}
                                </div>
                            ) : (
                                <div
                                    style={{
                                        border: "1px solid var(--ds-border)",
                                        borderRadius: "var(--ds-radius-sm)",
                                        overflowX: "auto",
                                        background: "var(--ds-bg-canvas)",
                                    }}
                                >
                                    <table
                                        style={{
                                            width: "100%",
                                            borderCollapse: "collapse",
                                            fontFamily: "var(--ds-font-mono)",
                                            fontSize: 11,
                                            color: "var(--ds-text)",
                                        }}
                                    >
                                        <thead>
                                            <tr
                                                style={{
                                                    borderBottom: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-subtle)",
                                                    textAlign: "left",
                                                    color: "var(--ds-text-muted)",
                                                }}
                                            >
                                                <th style={{padding: "7px 9px", fontWeight: 600, whiteSpace: "nowrap"}}>
                                                    {t("시각", "Timestamp")}
                                                </th>
                                                <th style={{padding: "7px 9px", fontWeight: 600, whiteSpace: "nowrap"}}>
                                                    {t("주체", "Actor")}
                                                </th>
                                                <th style={{padding: "7px 9px", fontWeight: 600, whiteSpace: "nowrap"}}>
                                                    {t("작업", "Action")}
                                                </th>
                                                <th style={{padding: "7px 9px", fontWeight: 600, whiteSpace: "nowrap"}}>
                                                    {t("대상", "Target")}
                                                </th>
                                                <th style={{padding: "7px 9px", fontWeight: 600}}>
                                                    {t("상세", "Detail")}
                                                </th>
                                                <th style={{padding: "7px 9px", fontWeight: 600, whiteSpace: "nowrap"}}>
                                                    {t("결과", "Outcome")}
                                                </th>
                                            </tr>
                                        </thead>
                                        <tbody>
                                            {filteredAuditLogs.map(entry => (
                                                <tr
                                                    key={entry.id}
                                                    style={{
                                                        borderBottom: "1px solid var(--ds-border-subtle)",
                                                    }}
                                                >
                                                    <td
                                                        style={{
                                                            padding: "7px 9px",
                                                            color: "var(--ds-text-muted)",
                                                            whiteSpace: "nowrap",
                                                        }}
                                                    >
                                                        {formatAuditTime(entry.timestamp)}
                                                    </td>
                                                    <td style={{padding: "7px 9px", whiteSpace: "nowrap"}}>
                                                        <span style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                                            {entry.actorKind === "agent" ? (
                                                                <Bot size={11} />
                                                            ) : (
                                                                <User size={11} />
                                                            )}
                                                            <span>{entry.actor}</span>
                                                        </span>
                                                    </td>
                                                    <td style={{padding: "7px 9px", whiteSpace: "nowrap", fontWeight: 600}}>
                                                        {entry.action}
                                                    </td>
                                                    <td
                                                        style={{
                                                            padding: "7px 9px",
                                                            color: "var(--ds-text-secondary)",
                                                            whiteSpace: "nowrap",
                                                        }}
                                                    >
                                                        {entry.targetId ?? "—"}
                                                    </td>
                                                    <td
                                                        style={{
                                                            padding: "7px 9px",
                                                            fontFamily: "var(--ds-font-sans)",
                                                            color: "var(--ds-text-secondary)",
                                                            maxWidth: 260,
                                                        }}
                                                    >
                                                        {entry.detail}
                                                    </td>
                                                    <td style={{padding: "7px 9px", whiteSpace: "nowrap"}}>
                                                        <Badge
                                                            tone={entry.outcome === "blocked" ? "danger" : "success"}
                                                            dot
                                                        >
                                                            {entry.outcome === "blocked"
                                                                ? t("차단", "Blocked")
                                                                : t("허용", "Allowed")}
                                                        </Badge>
                                                    </td>
                                                </tr>
                                            ))}
                                        </tbody>
                                    </table>
                                </div>
                            )}
                        </div>
                    )}

                    {/* ── TAB: BILLING & USAGE (MoR QUOTAS) ──────────── */}
                    {tab === "billing" && (() => {
                        const fallbackPlan =
                            profile.tier === "company" ? "business" : profile.tier === "team" ? "pro" : "free";
                        const activePlan = billingInfo?.subscription.plan ?? fallbackPlan;
                        const activeLimits = billingInfo?.limits ?? {
                            plan: activePlan,
                            label:
                                activePlan === "business"
                                    ? "Business (Company)"
                                    : activePlan === "pro"
                                      ? "Pro (Team)"
                                      : "Free (Personal)",
                            monthlyPriceUsd: activePlan === "business" ? 59 : activePlan === "pro" ? 19 : 0,
                            maxUnits: activePlan === "business" ? 10000 : activePlan === "pro" ? 500 : 25,
                            maxBlobBytes:
                                activePlan === "business"
                                    ? 50 * 1024 * 1024 * 1024
                                    : activePlan === "pro"
                                      ? 5 * 1024 * 1024 * 1024
                                      : 100 * 1024 * 1024,
                            maxMcpCallsPerMonth:
                                activePlan === "business" ? 250000 : activePlan === "pro" ? 25000 : 1000,
                            maxSeats: activePlan === "business" ? 250 : activePlan === "pro" ? 15 : 1,
                        };
                        const usage = billingInfo?.usage ?? {
                            periodYm: new Date().toISOString().slice(0, 7),
                            unitCount,
                            memberCount: Math.max(1, profile.members.length),
                            blobBytes: 0,
                            mcpCalls: 0,
                        };
                        const formatBytes = (b: number) => {
                            if (b >= 1024 * 1024 * 1024) return `${(b / (1024 * 1024 * 1024)).toFixed(1)} GB`;
                            if (b >= 1024 * 1024) return `${(b / (1024 * 1024)).toFixed(1)} MB`;
                            if (b >= 1024) return `${(b / 1024).toFixed(1)} KB`;
                            return `${b} B`;
                        };
                        const meters = [
                            {
                                label: t("워크스페이스 유닛", "Workspace Units"),
                                current: usage.unitCount,
                                max: activeLimits.maxUnits,
                                display: `${usage.unitCount.toLocaleString()} / ${activeLimits.maxUnits.toLocaleString()}`,
                            },
                            {
                                label: t("월간 AI MCP 호출", "Monthly AI MCP Calls"),
                                current: usage.mcpCalls,
                                max: activeLimits.maxMcpCallsPerMonth,
                                display: `${usage.mcpCalls.toLocaleString()} / ${activeLimits.maxMcpCallsPerMonth.toLocaleString()}`,
                            },
                            {
                                label: t("첨부파일 Blob 스토리지", "Binary Blob Storage"),
                                current: usage.blobBytes,
                                max: activeLimits.maxBlobBytes,
                                display: `${formatBytes(usage.blobBytes)} / ${formatBytes(activeLimits.maxBlobBytes)}`,
                            },
                            {
                                label: t("팀 멤버 좌석", "Workspace Seats"),
                                current: usage.memberCount,
                                max: activeLimits.maxSeats,
                                display: `${usage.memberCount} / ${activeLimits.maxSeats}`,
                            },
                        ];
                        const planCards = [
                            {
                                id: "free" as const,
                                name: "Free",
                                tierDesc: t("개인용 (Personal)", "Personal"),
                                price: "$0",
                                perks: [
                                    t("유닛 25개 · 100MB 스토리지", "25 units · 100 MB storage"),
                                    t("월 1,000회 AI MCP 호출", "1,000 monthly MCP calls"),
                                    t("17개 오피스 앱 전체 무료", "All 17 office apps included"),
                                ],
                                checkoutUrl: null,
                            },
                            {
                                id: "pro" as const,
                                name: "Pro",
                                tierDesc: t("팀용 (Team)", "Team"),
                                price: "$19",
                                perks: [
                                    t("유닛 500개 · 5GB R2 스토리지", "500 units · 5 GB R2 storage"),
                                    t("월 25,000회 AI MCP 호출 · 15석", "25,000 MCP calls/mo · 15 seats"),
                                    t("공개 공유 링크 & 라이브 OG 카드", "Public share links & live OG cards"),
                                ],
                                checkoutUrl: billingInfo?.checkoutUrls.pro ?? null,
                            },
                            {
                                id: "business" as const,
                                name: "Business",
                                tierDesc: t("회사용 (Company)", "Company"),
                                price: "$59",
                                perks: [
                                    t("유닛 10,000개 · 50GB 스토리지", "10,000 units · 50 GB storage"),
                                    t("월 250,000회 MCP · 250석", "250,000 MCP calls/mo · 250 seats"),
                                    t("부서(Teamspace)·감사 로그·Worktree 강제", "Teamspaces, Audit Logs, Worktree PR"),
                                ],
                                checkoutUrl: billingInfo?.checkoutUrls.business ?? null,
                            },
                        ];
                        return (
                            <div
                                data-testid="workspace-settings-billing-tab"
                                style={{display: "flex", flexDirection: "column", gap: 14}}
                            >
                                {/* Active Plan Summary */}
                                <div style={SECTION_CARD_STYLE}>
                                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, flexWrap: "wrap"}}>
                                        <div>
                                            <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                                <CreditCard size={15} style={{color: "var(--ds-primary)"}} />
                                                <span style={{fontSize: 13.5, fontWeight: 700}}>
                                                    {activeLimits.label}
                                                </span>
                                                <Badge tone="success" dot>
                                                    {(billingInfo?.subscription.status ?? "active").toUpperCase()}
                                                </Badge>
                                                {billingInfo?.provider && billingInfo.provider !== "none" && (
                                                    <Badge tone="neutral">
                                                        {billingInfo.provider === "polar" ? "Polar.sh MoR" : "Lemon Squeezy MoR"}
                                                    </Badge>
                                                )}
                                            </div>
                                            <div style={{fontSize: 12, color: "var(--ds-text-muted)", marginTop: 3}}>
                                                {t(
                                                    `집계 월: ${usage.periodYm} · 월 $${activeLimits.monthlyPriceUsd}/워크스페이스`,
                                                    `Billing period: ${usage.periodYm} · $${activeLimits.monthlyPriceUsd}/mo per workspace`,
                                                )}
                                                {billingInfo?.subscription.currentPeriodEnd && (
                                                    <>
                                                        {" · "}
                                                        {t("갱신일", "Renews")}{" "}
                                                        {new Date(billingInfo.subscription.currentPeriodEnd).toLocaleDateString()}
                                                    </>
                                                )}
                                            </div>
                                        </div>
                                        {billingInfo?.portalUrl && (
                                            <a
                                                href={billingInfo.portalUrl}
                                                target="_blank"
                                                rel="noopener noreferrer"
                                                style={{textDecoration: "none"}}
                                            >
                                                <Button variant="secondary" size="sm" rightIcon={<ArrowUpRight size={13} />}>
                                                    {t("구독 관리 포털", "Customer Portal")}
                                                </Button>
                                            </a>
                                        )}
                                    </div>
                                </div>

                                {/* Live Usage Meters */}
                                <div style={SECTION_CARD_STYLE}>
                                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                        <span style={{fontSize: 12.5, fontWeight: 700}}>
                                            {t("실시간 리소스 사용량 & 쿼터", "Live Usage & Plan Quotas")}
                                        </span>
                                        <Badge tone={billingInfo?.enforceQuotas ? "dark" : "neutral"}>
                                            {billingInfo?.enforceQuotas
                                                ? t("쿼터 강제 활성", "Quotas Enforced")
                                                : t("사용량 추적 모드", "Metering Active")}
                                        </Badge>
                                    </div>
                                    <div style={{display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(260px, 1fr))", gap: 12}}>
                                        {meters.map(m => {
                                            const pct = Math.min(100, m.max > 0 ? Math.round((m.current / m.max) * 100) : 0);
                                            const barColor =
                                                pct >= 90 ? "#dc2626" : pct >= 75 ? "#d97706" : "var(--ds-primary, #2563eb)";
                                            return (
                                                <div
                                                    key={m.label}
                                                    style={{
                                                        padding: "10px 12px",
                                                        borderRadius: "var(--ds-radius-md)",
                                                        background: "var(--ds-bg-subtle)",
                                                        border: "1px solid var(--ds-border-subtle)",
                                                        display: "flex",
                                                        flexDirection: "column",
                                                        gap: 6,
                                                    }}
                                                >
                                                    <div style={{display: "flex", justifyContent: "space-between", fontSize: 12}}>
                                                        <span style={{fontWeight: 600}}>{m.label}</span>
                                                        <span style={{fontFamily: "var(--ds-font-mono)", fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                                                            {m.display}
                                                        </span>
                                                    </div>
                                                    <div
                                                        style={{
                                                            height: 6,
                                                            borderRadius: 999,
                                                            background: "var(--ds-border)",
                                                            overflow: "hidden",
                                                        }}
                                                    >
                                                        <div
                                                            style={{
                                                                width: `${Math.max(pct > 0 ? 4 : 0, pct)}%`,
                                                                height: "100%",
                                                                background: barColor,
                                                                borderRadius: 999,
                                                            }}
                                                        />
                                                    </div>
                                                </div>
                                            );
                                        })}
                                    </div>
                                </div>

                                {/* 3-Tier Plan Comparison & Checkout */}
                                <div style={{display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: 10}}>
                                    {planCards.map(card => {
                                        const isCurrent = activePlan === card.id;
                                        return (
                                            <div
                                                key={card.id}
                                                style={{
                                                    ...SECTION_CARD_STYLE,
                                                    borderColor: isCurrent ? "var(--ds-primary)" : "var(--ds-border)",
                                                    justifyContent: "space-between",
                                                }}
                                            >
                                                <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                                                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                                        <strong style={{fontSize: 13.5}}>{card.name}</strong>
                                                        {isCurrent && <Badge tone="dark">{t("현재 플랜", "Current")}</Badge>}
                                                    </div>
                                                    <div style={{display: "flex", alignItems: "baseline", gap: 4}}>
                                                        <span style={{fontSize: 22, fontWeight: 800}}>{card.price}</span>
                                                        <span style={{fontSize: 11.5, color: "var(--ds-text-muted)"}}>/mo · {card.tierDesc}</span>
                                                    </div>
                                                    <ul style={{margin: 0, paddingLeft: 16, fontSize: 11.5, color: "var(--ds-text-secondary)", display: "flex", flexDirection: "column", gap: 4}}>
                                                        {card.perks.map(perk => (
                                                            <li key={perk}>{perk}</li>
                                                        ))}
                                                    </ul>
                                                </div>
                                                <div style={{marginTop: 6}}>
                                                    {isCurrent ? (
                                                        <Button variant="secondary" size="sm" disabled style={{width: "100%"}}>
                                                            {t("사용 중", "Active Plan")}
                                                        </Button>
                                                    ) : card.checkoutUrl ? (
                                                        <a
                                                            href={card.checkoutUrl}
                                                            target="_blank"
                                                            rel="noopener noreferrer"
                                                            style={{textDecoration: "none", display: "block"}}
                                                        >
                                                            <Button
                                                                variant="primary"
                                                                size="sm"
                                                                rightIcon={<ArrowUpRight size={13} />}
                                                                style={{width: "100%"}}
                                                            >
                                                                {t(`${card.name} 업그레이드`, `Upgrade to ${card.name}`)}
                                                            </Button>
                                                        </a>
                                                    ) : (
                                                        <Button
                                                            variant="secondary"
                                                            size="sm"
                                                            style={{width: "100%"}}
                                                            onClick={handleUpgradeTier}
                                                            disabled={card.id === "free"}
                                                        >
                                                            {card.id === "free"
                                                                ? t("기본 티어", "Starter Tier")
                                                                : t("셀프호스트 티어 전환", "Switch Tier")}
                                                        </Button>
                                                    )}
                                                </div>
                                            </div>
                                        );
                                    })}
                                </div>
                            </div>
                        );
                    })()}

                    {/* ── TAB: ACCOUNT & PRIVACY (GDPR) ─────────────── */}
                    {tab === "privacy" && (
                        <div
                            data-testid="workspace-settings-privacy-tab"
                            style={{display: "flex", flexDirection: "column", gap: 14}}
                        >
                            {/* Security Hardening Overview */}
                            <div style={SECTION_CARD_STYLE}>
                                <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap"}}>
                                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                        <Shield size={15} style={{color: "var(--ds-primary)"}} />
                                        <span style={{fontSize: 13, fontWeight: 700}}>
                                            {t("계정 보안 & SaaS 보호 정책", "Account Security & SaaS Protections")}
                                        </span>
                                    </div>
                                    <Badge tone={currentUser ? "success" : "neutral"} dot>
                                        {currentUser
                                            ? t("로그인됨", "Signed in")
                                            : t("로컬 모드", "Local Mode")}
                                    </Badge>
                                </div>
                                {currentUser ? (
                                    <div
                                        style={{
                                            display: "flex",
                                            alignItems: "center",
                                            gap: 10,
                                            padding: "10px 12px",
                                            borderRadius: "var(--ds-radius-md)",
                                            background: "var(--ds-bg-subtle)",
                                            border: "1px solid var(--ds-border-subtle)",
                                        }}
                                    >
                                        <span
                                            style={{
                                                width: 30,
                                                height: 30,
                                                borderRadius: "999px",
                                                background: currentUser.avatarColor || "var(--ds-primary)",
                                                color: "#fff",
                                                display: "inline-flex",
                                                alignItems: "center",
                                                justifyContent: "center",
                                                fontSize: 12,
                                                fontWeight: 700,
                                                flexShrink: 0,
                                            }}
                                        >
                                            {(currentUser.name || currentUser.email).slice(0, 1).toUpperCase()}
                                        </span>
                                        <div style={{minWidth: 0}}>
                                            <div style={{fontSize: 13, fontWeight: 600}}>{currentUser.name}</div>
                                            <div style={{fontSize: 12, color: "var(--ds-text-muted)", fontFamily: "var(--ds-font-mono)"}}>
                                                {currentUser.email}
                                            </div>
                                        </div>
                                    </div>
                                ) : (
                                    <p style={{margin: 0, fontSize: 12, color: "var(--ds-text-muted)", lineHeight: 1.5}}>
                                        {t(
                                            "현재 브라우저 로컬 세션으로 사용 중입니다. 클라우드/셀프호스팅 서버에 로그인하면 전체 계정 GDPR JSON 내보내기 및 영구 계정 삭제를 사용할 수 있습니다.",
                                            "Running in local browser mode. Sign in to a cloud or self-hosted server to export your full account archive or permanently delete your account.",
                                        )}
                                    </p>
                                )}
                                <div style={{display: "flex", flexWrap: "wrap", gap: 6}}>
                                    <Badge tone="neutral">HttpOnly + SameSite=Lax</Badge>
                                    <Badge tone="neutral">Sliding-Window Rate Limit</Badge>
                                    <Badge tone="neutral">Origin / CSRF Guard</Badge>
                                    <Badge tone="neutral">scrypt Password KDF</Badge>
                                </div>
                            </div>

                            {/* GDPR Account Data Export */}
                            <div style={SECTION_CARD_STYLE}>
                                <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, flexWrap: "wrap"}}>
                                    <div>
                                        <div style={{fontSize: 13, fontWeight: 700}}>
                                            {t("내 계정 데이터 내보내기 (GDPR)", "Export Account Data (GDPR)")}
                                        </div>
                                        <div style={{fontSize: 12, color: "var(--ds-text-muted)", marginTop: 2}}>
                                            {t(
                                                "프로필, 워크스페이스 멤버십, 세션 기록, AI 에이전트 토큰 메타데이터, 감사 로그를 JSON 파일로 다운로드합니다. 비밀번호 해시나 비밀 토큰 값은 포함되지 않습니다.",
                                                "Download your profile, workspace memberships, sessions, agent token metadata, and audit logs as JSON. Password hashes and raw secrets are never exported.",
                                            )}
                                        </div>
                                    </div>
                                    <Button
                                        variant="secondary"
                                        size="sm"
                                        data-testid="gdpr-export-btn"
                                        disabled={exportBusy}
                                        onClick={async () => {
                                            setExportBusy(true);
                                            setExportError(null);
                                            setExportStatus(null);
                                            try {
                                                let exportPayload: unknown;
                                                let filename = `barocss-workspace-${profile.id}.json`;
                                                if (serverConnected && currentUser) {
                                                    const res = await fetch("/api/auth/account/export", {
                                                        method: "GET",
                                                        credentials: "include",
                                                    });
                                                    const data = (await res.json().catch(() => null)) as
                                                        | {error?: string; workspaces?: unknown[]; user?: {id?: string}}
                                                        | null;
                                                    if (!res.ok || !data) {
                                                        setExportError(
                                                            data?.error ||
                                                                t("계정 데이터를 내보낼 수 없습니다.", "Could not export account data."),
                                                        );
                                                        return;
                                                    }
                                                    exportPayload = data;
                                                    filename = `barocss-account-${data.user?.id ?? currentUser.id}.json`;
                                                } else {
                                                    exportPayload = {
                                                        exportedAt: new Date().toISOString(),
                                                        schemaVersion: "barocss-office-local-export-v1",
                                                        workspace: profile,
                                                        unitCount,
                                                        auditLogs,
                                                    };
                                                }
                                                const blob = new Blob([JSON.stringify(exportPayload, null, 2)], {
                                                    type: "application/json;charset=utf-8",
                                                });
                                                const url = URL.createObjectURL(blob);
                                                const a = document.createElement("a");
                                                a.href = url;
                                                a.download = filename;
                                                document.body.appendChild(a);
                                                a.click();
                                                document.body.removeChild(a);
                                                URL.revokeObjectURL(url);
                                                setExportStatus(
                                                    t(`내보내기 완료: ${filename}`, `Exported ${filename}`),
                                                );
                                            } catch {
                                                setExportError(
                                                    t("데이터 내보내기 중 오류가 발생했습니다.", "Network error while exporting data."),
                                                );
                                            } finally {
                                                setExportBusy(false);
                                            }
                                        }}
                                    >
                                        <Download size={13} />
                                        {exportBusy
                                            ? t("내보내는 중...", "Exporting...")
                                            : t("JSON 다운로드", "Download JSON")}
                                    </Button>
                                </div>
                                {exportStatus && (
                                    <div
                                        data-testid="gdpr-export-status"
                                        style={{fontSize: 12, color: "var(--ds-success-text, #15803d)", display: "flex", alignItems: "center", gap: 6}}
                                    >
                                        <Check size={13} />
                                        <span>{exportStatus}</span>
                                    </div>
                                )}
                                {exportError && (
                                    <div style={{fontSize: 12, color: "var(--ds-danger-text, #dc2626)"}}>
                                        {exportError}
                                    </div>
                                )}
                            </div>

                            {/* GDPR Permanent Account Deletion */}
                            <div
                                style={{
                                    ...SECTION_CARD_STYLE,
                                    borderColor: "color-mix(in srgb, var(--ds-danger, #dc2626) 35%, var(--ds-border))",
                                }}
                            >
                                <div>
                                    <div style={{fontSize: 13, fontWeight: 700, color: "var(--ds-danger, #dc2626)"}}>
                                        {t("계정 영구 삭제 (Danger Zone)", "Permanently Delete Account (Danger Zone)")}
                                    </div>
                                    <div style={{fontSize: 12, color: "var(--ds-text-muted)", marginTop: 2, lineHeight: 1.5}}>
                                        {t(
                                            "계정, 모든 로그인 세션, 발급한 AI 에이전트 토큰, 그리고 나만 속한 개인/단독 워크스페이스가 즉시 영구 삭제됩니다. 이 작업은 되돌릴 수 없습니다.",
                                            "Immediately and permanently deletes your account, active sessions, issued AI agent tokens, and any solo workspaces. This action cannot be undone.",
                                        )}
                                    </div>
                                </div>
                                <form
                                    onSubmit={async e => {
                                        e.preventDefault();
                                        if (!serverConnected || !currentUser) return;
                                        setDeleteBusy(true);
                                        setDeleteError(null);
                                        try {
                                            const res = await fetch("/api/auth/account", {
                                                method: "DELETE",
                                                credentials: "include",
                                                headers: {"content-type": "application/json"},
                                                body: JSON.stringify({
                                                    password: deletePassword,
                                                    confirmEmail: deleteConfirmEmail.trim(),
                                                }),
                                            });
                                            const data = (await res.json().catch(() => null)) as {error?: string} | null;
                                            if (!res.ok) {
                                                setDeleteError(
                                                    data?.error ||
                                                        t("계정을 삭제할 수 없습니다.", "Could not delete account."),
                                                );
                                                return;
                                            }
                                            setDeletePassword("");
                                            setDeleteConfirmEmail("");
                                            onAccountDeleted?.();
                                            onClose();
                                        } catch {
                                            setDeleteError(
                                                t("계정 삭제 요청 중 오류가 발생했습니다.", "Network error while deleting account."),
                                            );
                                        } finally {
                                            setDeleteBusy(false);
                                        }
                                    }}
                                    style={{display: "flex", flexDirection: "column", gap: 10}}
                                >
                                    <div style={{display: "grid", gridTemplateColumns: "minmax(0, 1fr) minmax(0, 1fr)", gap: 10}}>
                                        <Input
                                            data-testid="gdpr-delete-email"
                                            type="email"
                                            value={deleteConfirmEmail}
                                            onChange={e => setDeleteConfirmEmail(e.target.value)}
                                            placeholder={currentUser?.email ?? "user@example.com"}
                                            disabled={!serverConnected || !currentUser || deleteBusy}
                                            aria-label={t("이메일 확인", "Confirm email")}
                                        />
                                        <Input
                                            data-testid="gdpr-delete-password"
                                            type="password"
                                            value={deletePassword}
                                            onChange={e => setDeletePassword(e.target.value)}
                                            placeholder={t("현재 비밀번호 입력", "Current password")}
                                            disabled={!serverConnected || !currentUser || deleteBusy}
                                            aria-label={t("비밀번호 확인", "Confirm password")}
                                        />
                                    </div>
                                    {deleteError && (
                                        <div
                                            data-testid="gdpr-delete-error"
                                            style={{fontSize: 12, color: "var(--ds-danger-text, #dc2626)"}}
                                        >
                                            {deleteError}
                                        </div>
                                    )}
                                    <div style={{display: "flex", justifyContent: "flex-end"}}>
                                        <Button
                                            type="submit"
                                            variant="danger"
                                            size="sm"
                                            data-testid="gdpr-delete-submit"
                                            disabled={
                                                !serverConnected ||
                                                !currentUser ||
                                                deleteBusy ||
                                                !deletePassword ||
                                                deleteConfirmEmail.trim().toLowerCase() !==
                                                    (currentUser?.email ?? "").toLowerCase()
                                            }
                                        >
                                            <Trash2 size={13} />
                                            {deleteBusy
                                                ? t("삭제 중...", "Deleting...")
                                                : t("계정 영구 삭제", "Delete Account Permanently")}
                                        </Button>
                                    </div>
                                </form>
                            </div>
                        </div>
                    )}
                </div>

                {/* Footer */}
                <div
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        padding: "11px 18px",
                        borderTop: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                    }}
                >
                    <span
                        style={{
                            fontSize: 11,
                            fontFamily: "var(--ds-font-mono)",
                            color: "var(--ds-text-muted)",
                        }}
                    >
                        id: {profile.id}
                    </span>
                    <Button variant="secondary" size="sm" onClick={onClose}>
                        {t("닫기", "Close")}
                    </Button>
                </div>
            </div>
        </div>
    );
}

export default WorkspaceSettingsModal;
