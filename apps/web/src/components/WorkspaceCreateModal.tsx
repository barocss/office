import {useEffect, useState} from "react";
import type {CSSProperties, FormEvent, ReactNode} from "react";
import {
    BarChart3,
    Building2,
    CalendarRange,
    Check,
    Film,
    Flag,
    Globe,
    KanbanSquare,
    Layers,
    Network,
    Sparkles,
    User,
    Users,
    Workflow,
    X,
} from "lucide-react";
import type {WorkspaceTier} from "@barocss/office-schemas";
import {useLocale} from "../lib/i18n.ts";
import {Badge, Button, IconButton, Input} from "../ui/index.tsx";

export type NonDocStarterKind =
    | "workflow"
    | "flags"
    | "api"
    | "timeline"
    | "diagram"
    | "dashboard"
    | "design"
    | "issue"
    | "schedule";

export interface WorkspaceCreateModalProps {
    onCreate: (input: {
        name: string;
        tier: WorkspaceTier;
        description: string;
        starterDomains?: NonDocStarterKind[];
    }) => void;
    onClose: () => void;
}

interface StarterDomainOption {
    kind: NonDocStarterKind;
    labelKo: string;
    labelEn: string;
    icon: ReactNode;
}

const STARTER_DOMAIN_OPTIONS: StarterDomainOption[] = [
    {kind: "workflow", labelKo: "Workflow", labelEn: "Workflow", icon: <Workflow size={13} />},
    {kind: "flags", labelKo: "Feature Flags", labelEn: "Feature Flags", icon: <Flag size={13} />},
    {kind: "api", labelKo: "API Spec", labelEn: "API Spec", icon: <Globe size={13} />},
    {kind: "diagram", labelKo: "Diagram", labelEn: "Diagram", icon: <Network size={13} />},
    {kind: "issue", labelKo: "Issues", labelEn: "Issues", icon: <KanbanSquare size={13} />},
    {kind: "dashboard", labelKo: "Dashboard", labelEn: "Dashboard", icon: <BarChart3 size={13} />},
    {kind: "design", labelKo: "Design", labelEn: "Design", icon: <Layers size={13} />},
    {kind: "schedule", labelKo: "Schedule", labelEn: "Schedule", icon: <CalendarRange size={13} />},
    {kind: "timeline", labelKo: "Timeline", labelEn: "Timeline", icon: <Film size={13} />},
];

const STARTER_PRESETS: Array<{
    id: string;
    labelKo: string;
    labelEn: string;
    domains: NonDocStarterKind[];
}> = [
    {id: "core", labelKo: "기본 Core만", labelEn: "Core Only", domains: []},
    {
        id: "engineering",
        labelKo: "엔지니어링 Pack",
        labelEn: "Engineering Pack",
        domains: ["workflow", "flags", "api", "diagram", "issue"],
    },
    {
        id: "product",
        labelKo: "프로덕트·디자인 Pack",
        labelEn: "Product & Design",
        domains: ["design", "dashboard", "schedule", "timeline"],
    },
    {
        id: "all",
        labelKo: "전체 9개 도메인",
        labelEn: "All 9 Domains",
        domains: ["workflow", "flags", "api", "diagram", "issue", "dashboard", "design", "schedule", "timeline"],
    },
];

interface TierOption {
    tier: WorkspaceTier;
    testId: string;
    titleKo: string;
    titleEn: string;
    badgeLabel: string;
    subtitleKo: string;
    subtitleEn: string;
    bulletsKo: [string, string, string];
    bulletsEn: [string, string, string];
    placeholderKo: string;
    placeholderEn: string;
    descriptionPlaceholderKo: string;
    descriptionPlaceholderEn: string;
    icon: ReactNode;
}

const TIER_OPTIONS: TierOption[] = [
    {
        tier: "personal",
        testId: "tier-card-personal",
        titleKo: "개인용",
        titleEn: "Personal",
        badgeLabel: "Personal",
        subtitleKo: "마찰 제로 · 로컬 퍼스트",
        subtitleEn: "Zero friction · Local-first",
        bulletsKo: [
            "단일 소유자·군더더기 없는 UI",
            "개인 노트·할 일 DB·목표 시트 기본 세트",
            "자유로운 로컬 AI 편집",
        ],
        bulletsEn: [
            "Single owner with distraction-free UI",
            "Starter pack: Notes, Task DB & Goal Sheet",
            "Unrestricted local AI editing",
        ],
        placeholderKo: "예: 개인 노트 & 세컨드 브레인",
        placeholderEn: "e.g. Personal Notes & Second Brain",
        descriptionPlaceholderKo: "예: 매일 기록하는 지식 베이스와 개인 프로젝트 관리",
        descriptionPlaceholderEn: "e.g. Daily knowledge base and personal goals",
        icon: <User size={16} />,
    },
    {
        tier: "team",
        testId: "tier-card-team",
        titleKo: "팀용",
        titleEn: "Team",
        badgeLabel: "Team",
        subtitleKo: "프로젝트 협업 · 실시간 동기화",
        subtitleEn: "Project collab · Real-time sync",
        bulletsKo: [
            "프로젝트 & Spec 승인 게이트",
            "멤버 역할(Owner/Editor/Viewer)",
            "AI 에이전트 스코프 토큰",
        ],
        bulletsEn: [
            "Projects & Spec sign-off gates",
            "Member roles (Owner / Editor / Viewer)",
            "Scoped AI agent toolset tokens",
        ],
        placeholderKo: "예: Product Squad",
        placeholderEn: "e.g. Product Squad",
        descriptionPlaceholderKo: "예: Q3 로드맵, 스펙 리뷰 및 스프린트 협업 공간",
        descriptionPlaceholderEn: "e.g. Q3 roadmap, spec reviews, and sprint workspace",
        icon: <Users size={16} />,
    },
    {
        tier: "company",
        testId: "tier-card-company",
        titleKo: "회사용",
        titleEn: "Company",
        badgeLabel: "Company",
        subtitleKo: "전사 거버넌스 · 보안 · 감사",
        subtitleEn: "Org governance · Security · Audit",
        bulletsKo: [
            "부서(Teamspace) 격리 & 기밀 등급",
            "AI 직접 쓰기 차단(Worktree PR 강제)",
            "전사 Constitution 상속 & 감사 로그",
        ],
        bulletsEn: [
            "Teamspace isolation & data classification",
            "Block direct AI writes (Worktree PR enforced)",
            "Org Constitution inheritance & audit log",
        ],
        placeholderKo: "예: Acme Corp 전사 오피스",
        placeholderEn: "e.g. Acme Corp Enterprise Office",
        descriptionPlaceholderKo: "예: 엔지니어링·프로덕트·보안 전사 거버넌스 워크스페이스",
        descriptionPlaceholderEn: "e.g. Company-wide governed workspace across departments",
        icon: <Building2 size={16} />,
    },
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
    maxWidth: 760,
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

export function WorkspaceCreateModal({onCreate, onClose}: WorkspaceCreateModalProps) {
    const {locale, t} = useLocale();
    const [tier, setTier] = useState<WorkspaceTier>("personal");
    const [name, setName] = useState("");
    const [description, setDescription] = useState("");
    const [starterDomains, setStarterDomains] = useState<NonDocStarterKind[]>([]);

    const activeTier = TIER_OPTIONS.find(opt => opt.tier === tier) ?? TIER_OPTIONS[0];

    const toggleDomain = (kind: NonDocStarterKind) => {
        setStarterDomains(prev => (prev.includes(kind) ? prev.filter(k => k !== kind) : [...prev, kind]));
    };

    const isPresetActive = (domains: NonDocStarterKind[]) =>
        domains.length === starterDomains.length && domains.every(d => starterDomains.includes(d));

    useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
            if (e.key === "Escape") onClose();
        };
        window.addEventListener("keydown", onKeyDown);
        return () => window.removeEventListener("keydown", onKeyDown);
    }, [onClose]);

    const handleSubmit = (e: FormEvent) => {
        e.preventDefault();
        const trimmedName = name.trim();
        if (!trimmedName) return;
        onCreate({
            name: trimmedName,
            tier,
            description: description.trim(),
            starterDomains,
        });
    };

    return (
        <div style={BACKDROP_STYLE} onClick={onClose}>
            <div
                data-testid="workspace-create-modal"
                role="dialog"
                aria-modal="true"
                aria-label={t("새 워크스페이스 만들기", "Create New Workspace")}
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
                            <Layers size={15} />
                        </span>
                        <div style={{minWidth: 0}}>
                            <div
                                style={{
                                    fontSize: 14,
                                    fontWeight: 600,
                                    letterSpacing: "-0.015em",
                                    color: "var(--ds-text)",
                                }}
                            >
                                {t("새 워크스페이스 만들기", "Create New Workspace")}
                            </div>
                            <div style={{fontSize: 11.5, color: "var(--ds-text-muted)", marginTop: 1}}>
                                {t(
                                    "개인 노트부터 팀 협업, 전사 거버넌스까지 목적에 맞는 등급을 선택하세요.",
                                    "Pick a tier matched to your workflow — upgrade anytime without migrating units.",
                                )}
                            </div>
                        </div>
                    </div>
                    <IconButton size="xs" onClick={onClose} aria-label={t("닫기", "Close")}>
                        <X size={14} />
                    </IconButton>
                </div>

                {/* Body */}
                <form onSubmit={handleSubmit} style={{display: "flex", flexDirection: "column", flex: 1, minHeight: 0}}>
                    <div
                        style={{
                            padding: "18px",
                            overflowY: "auto",
                            display: "flex",
                            flexDirection: "column",
                            gap: 18,
                            background: "var(--ds-bg-canvas)",
                        }}
                    >
                        {/* Tier Selection Grid */}
                        <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                }}
                            >
                                <span
                                    style={{
                                        fontSize: 11.5,
                                        fontWeight: 600,
                                        color: "var(--ds-text-secondary)",
                                        letterSpacing: "-0.01em",
                                    }}
                                >
                                    {t("워크스페이스 등급", "Workspace Tier")}
                                </span>
                                <span style={{fontSize: 11, color: "var(--ds-text-muted)"}}>
                                    {t("나중에 설정에서 1클릭 업그레이드 가능", "1-click upgrade anytime in Settings")}
                                </span>
                            </div>

                            <div
                                role="radiogroup"
                                aria-label={t("워크스페이스 등급 선택", "Select workspace tier")}
                                style={{
                                    display: "grid",
                                    gridTemplateColumns: "repeat(3, minmax(0, 1fr))",
                                    gap: 10,
                                }}
                            >
                                {TIER_OPTIONS.map(opt => {
                                    const selected = opt.tier === tier;
                                    const bullets = locale === "en" ? opt.bulletsEn : opt.bulletsKo;
                                    return (
                                        <button
                                            key={opt.tier}
                                            type="button"
                                            role="radio"
                                            aria-checked={selected}
                                            data-testid={opt.testId}
                                            onClick={() => setTier(opt.tier)}
                                            style={{
                                                textAlign: "left",
                                                padding: "13px 13px 14px",
                                                borderRadius: "var(--ds-radius-md)",
                                                border: selected
                                                    ? "1.5px solid var(--ds-primary)"
                                                    : "1px solid var(--ds-border)",
                                                background: selected
                                                    ? "var(--ds-bg-surface)"
                                                    : "var(--ds-bg-surface)",
                                                boxShadow: selected ? "var(--ds-shadow-sm)" : "var(--ds-shadow-xs)",
                                                cursor: "pointer",
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 10,
                                                transition:
                                                    "border-color var(--ds-dur-fast) var(--ds-ease), box-shadow var(--ds-dur-fast) var(--ds-ease)",
                                                fontFamily: "var(--ds-font-sans)",
                                                color: "var(--ds-text)",
                                            }}
                                        >
                                            <div
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    gap: 6,
                                                }}
                                            >
                                                <span
                                                    style={{
                                                        width: 28,
                                                        height: 28,
                                                        borderRadius: "var(--ds-radius-sm)",
                                                        background: selected
                                                            ? "var(--ds-primary)"
                                                            : "var(--ds-bg-subtle)",
                                                        color: selected
                                                            ? "var(--ds-primary-fg)"
                                                            : "var(--ds-text-secondary)",
                                                        border: selected
                                                            ? "1px solid var(--ds-primary)"
                                                            : "1px solid var(--ds-border)",
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        justifyContent: "center",
                                                        flexShrink: 0,
                                                    }}
                                                >
                                                    {opt.icon}
                                                </span>

                                                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                    <Badge tone={selected ? "dark" : "neutral"} mono>
                                                        {opt.badgeLabel}
                                                    </Badge>
                                                    <span
                                                        aria-hidden="true"
                                                        style={{
                                                            width: 16,
                                                            height: 16,
                                                            borderRadius: "var(--ds-radius-pill)",
                                                            border: selected
                                                                ? "1px solid var(--ds-primary)"
                                                                : "1px solid var(--ds-border-strong)",
                                                            background: selected
                                                                ? "var(--ds-primary)"
                                                                : "transparent",
                                                            color: "var(--ds-primary-fg)",
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            justifyContent: "center",
                                                        }}
                                                    >
                                                        {selected ? <Check size={10} strokeWidth={3} /> : null}
                                                    </span>
                                                </div>
                                            </div>

                                            <div>
                                                <div
                                                    style={{
                                                        fontSize: 13.5,
                                                        fontWeight: 600,
                                                        color: "var(--ds-text)",
                                                        letterSpacing: "-0.015em",
                                                    }}
                                                >
                                                    {t(opt.titleKo, opt.titleEn)}
                                                </div>
                                                <div
                                                    style={{
                                                        fontSize: 11.5,
                                                        color: "var(--ds-text-muted)",
                                                        marginTop: 2,
                                                    }}
                                                >
                                                    {t(opt.subtitleKo, opt.subtitleEn)}
                                                </div>
                                            </div>

                                            <ul
                                                style={{
                                                    margin: 0,
                                                    padding: 0,
                                                    listStyle: "none",
                                                    display: "flex",
                                                    flexDirection: "column",
                                                    gap: 5,
                                                    borderTop: "1px solid var(--ds-border-subtle)",
                                                    paddingTop: 9,
                                                }}
                                            >
                                                {bullets.map(bullet => (
                                                    <li
                                                        key={bullet}
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "flex-start",
                                                            gap: 6,
                                                            fontSize: 11.5,
                                                            lineHeight: 1.4,
                                                            color: "var(--ds-text-secondary)",
                                                        }}
                                                    >
                                                        <span
                                                            aria-hidden="true"
                                                            style={{
                                                                width: 4,
                                                                height: 4,
                                                                borderRadius: "var(--ds-radius-pill)",
                                                                background: selected
                                                                    ? "var(--ds-text)"
                                                                    : "var(--ds-text-faint)",
                                                                marginTop: 6,
                                                                flexShrink: 0,
                                                            }}
                                                        />
                                                        <span>{bullet}</span>
                                                    </li>
                                                ))}
                                            </ul>
                                        </button>
                                    );
                                })}
                            </div>
                        </div>

                        {/* Starter Domain Apps Pack (v2.2 9 Non-Doc Domains) */}
                        <div
                            style={{
                                background: "var(--ds-bg-surface)",
                                border: "1px solid var(--ds-border)",
                                borderRadius: "var(--ds-radius-md)",
                                padding: "14px",
                                display: "flex",
                                flexDirection: "column",
                                gap: 10,
                            }}
                        >
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                    flexWrap: "wrap",
                                    gap: 8,
                                }}
                            >
                                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                    <Sparkles size={13} style={{color: "var(--ds-text-secondary)"}} />
                                    <span style={{fontSize: 12, fontWeight: 600, color: "var(--ds-text)"}}>
                                        {t("스타터 협업 앱 추가 (선택)", "Include Starter Domain Apps (Optional)")}
                                    </span>
                                    <Badge tone={starterDomains.length > 0 ? "dark" : "neutral"} mono>
                                        +{starterDomains.length}
                                    </Badge>
                                </div>
                                <div style={{display: "flex", alignItems: "center", gap: 5, flexWrap: "wrap"}}>
                                    {STARTER_PRESETS.map(preset => {
                                        const active = isPresetActive(preset.domains);
                                        return (
                                            <button
                                                key={preset.id}
                                                type="button"
                                                data-testid={`starter-preset-${preset.id}`}
                                                onClick={() => setStarterDomains(preset.domains)}
                                                style={{
                                                    fontSize: 11,
                                                    fontWeight: active ? 600 : 500,
                                                    padding: "3px 8px",
                                                    borderRadius: "var(--ds-radius-pill)",
                                                    border: active
                                                        ? "1px solid var(--ds-primary)"
                                                        : "1px solid var(--ds-border)",
                                                    background: active
                                                        ? "var(--ds-primary)"
                                                        : "var(--ds-bg-subtle)",
                                                    color: active
                                                        ? "var(--ds-primary-fg)"
                                                        : "var(--ds-text-secondary)",
                                                    cursor: "pointer",
                                                    fontFamily: "var(--ds-font-sans)",
                                                }}
                                            >
                                                {t(preset.labelKo, preset.labelEn)}
                                            </button>
                                        );
                                    })}
                                </div>
                            </div>

                            <div
                                style={{
                                    display: "grid",
                                    gridTemplateColumns: "repeat(3, minmax(0, 1fr))",
                                    gap: 7,
                                }}
                            >
                                {STARTER_DOMAIN_OPTIONS.map(opt => {
                                    const checked = starterDomains.includes(opt.kind);
                                    return (
                                        <button
                                            key={opt.kind}
                                            type="button"
                                            role="checkbox"
                                            aria-checked={checked}
                                            data-testid={`starter-domain-${opt.kind}`}
                                            onClick={() => toggleDomain(opt.kind)}
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 6,
                                                padding: "7px 10px",
                                                borderRadius: "var(--ds-radius-sm)",
                                                border: checked
                                                    ? "1px solid var(--ds-primary)"
                                                    : "1px solid var(--ds-border)",
                                                background: checked
                                                    ? "var(--ds-bg-subtle)"
                                                    : "var(--ds-bg-surface)",
                                                color: "var(--ds-text)",
                                                fontSize: 12,
                                                fontWeight: checked ? 600 : 500,
                                                cursor: "pointer",
                                                fontFamily: "var(--ds-font-sans)",
                                            }}
                                        >
                                            <span style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                                {opt.icon}
                                                <span>{t(opt.labelKo, opt.labelEn)}</span>
                                            </span>
                                            <span
                                                aria-hidden="true"
                                                style={{
                                                    width: 14,
                                                    height: 14,
                                                    borderRadius: 4,
                                                    border: checked
                                                        ? "1px solid var(--ds-primary)"
                                                        : "1px solid var(--ds-border-strong)",
                                                    background: checked ? "var(--ds-primary)" : "transparent",
                                                    color: "var(--ds-primary-fg)",
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                }}
                                            >
                                                {checked ? <Check size={9} strokeWidth={3} /> : null}
                                            </span>
                                        </button>
                                    );
                                })}
                            </div>
                        </div>

                        {/* Metadata Form Fields */}
                        <div
                            style={{
                                background: "var(--ds-bg-surface)",
                                border: "1px solid var(--ds-border)",
                                borderRadius: "var(--ds-radius-md)",
                                padding: "14px",
                                display: "flex",
                                flexDirection: "column",
                                gap: 12,
                            }}
                        >
                            <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                <span style={{fontSize: 12, fontWeight: 600, color: "var(--ds-text)"}}>
                                    {t("워크스페이스 이름", "Workspace Name")}
                                </span>
                                <Input
                                    autoFocus
                                    data-testid="workspace-create-name-input"
                                    value={name}
                                    onChange={e => setName(e.target.value)}
                                    placeholder={t(activeTier.placeholderKo, activeTier.placeholderEn)}
                                    style={{width: "100%", boxSizing: "border-box"}}
                                />
                            </label>

                            <label style={{display: "flex", flexDirection: "column", gap: 5}}>
                                <span
                                    style={{
                                        fontSize: 12,
                                        fontWeight: 500,
                                        color: "var(--ds-text-secondary)",
                                        display: "flex",
                                        alignItems: "center",
                                        gap: 6,
                                    }}
                                >
                                    <span>{t("설명", "Description")}</span>
                                    <span style={{fontSize: 11, color: "var(--ds-text-muted)", fontWeight: 400}}>
                                        {t("(선택)", "(Optional)")}
                                    </span>
                                </span>
                                <Input
                                    value={description}
                                    onChange={e => setDescription(e.target.value)}
                                    placeholder={t(
                                        activeTier.descriptionPlaceholderKo,
                                        activeTier.descriptionPlaceholderEn,
                                    )}
                                    style={{width: "100%", boxSizing: "border-box"}}
                                />
                            </label>
                        </div>
                    </div>

                    {/* Footer */}
                    <div
                        style={{
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            padding: "12px 18px",
                            borderTop: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-surface)",
                            gap: 10,
                        }}
                    >
                        <div style={{fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                            {tier === "company"
                                ? t(
                                      "Worktree PR 강제 · Restricted AI 차단 · 전사 Constitution 기본 적용",
                                      "Defaults: Worktree PR enforced, Restricted AI blocked, Org Constitution active",
                                  )
                                : tier === "team"
                                  ? t(
                                        "프로젝트 협업 · 멤버 역할 관리 · AI 에이전트 스코프 준비",
                                        "Ready for project collaboration, roles, and scoped AI agents",
                                    )
                                  : t(
                                        "로컬 즉시 시작 · 불필요한 승인 절차 없음",
                                        "Instant local start with zero approval overhead",
                                    )}
                        </div>
                        <div style={{display: "flex", alignItems: "center", gap: 8, flexShrink: 0}}>
                            <Button variant="secondary" size="md" onClick={onClose}>
                                {t("취소", "Cancel")}
                            </Button>
                            <Button
                                type="submit"
                                variant="primary"
                                size="md"
                                data-testid="workspace-create-submit"
                                disabled={!name.trim()}
                            >
                                {t("워크스페이스 생성", "Create Workspace")}
                            </Button>
                        </div>
                    </div>
                </form>
            </div>
        </div>
    );
}

export default WorkspaceCreateModal;
