import {useEffect, useMemo, useRef, useState} from "react";
import {
    BarChart3,
    Building2,
    CalendarRange,
    Check,
    ChevronDown,
    ChevronRight,
    ClipboardCheck,
    ClipboardList,
    Code2,
    Database,
    FileText,
    Film,
    Flag,
    Globe,
    KanbanSquare,
    Layers,
    Network,
    Home,
    Lock,
    LogOut,
    PanelLeftClose,
    Plus,
    Presentation,
    Search,
    Settings,
    Sheet,
    User,
    Users,
    Workflow,
} from "lucide-react";
import type {OfficeUnitMeta, ProjectRecord, WorkspaceProfile, WorkspaceTier} from "@barocss/office-schemas";
import {useLocale} from "../lib/i18n.ts";
import {Button, IconButton} from "../ui/index.tsx";

export type SidebarAppKind = "doc" | "sheet" | "slide" | "board" | "form" | "database" | "notebook" | "spec" | "workflow" | "flags" | "api" | "timeline" | "diagram" | "dashboard" | "design" | "issue" | "schedule";

export interface WorkspaceSidebarProps {
    open: boolean;
    isOverlay: boolean;
    multiWorkspaceEnabled: boolean;
    profiles: WorkspaceProfile[];
    activeProfile: WorkspaceProfile;
    units: OfficeUnitMeta[];
    projects: ProjectRecord[];
    activeUnitId: string;
    homeActive: boolean;
    classifyUnit: (meta: OfficeUnitMeta) => SidebarAppKind;
    currentUser?: {name: string; email: string; avatarColor: string} | null;
    onClose: () => void;
    onOpenHome: () => void;
    onOpenSearch: () => void;
    onOpenUnit: (kind: SidebarAppKind, unitId: string) => void;
    onCreateUnit: (kind: SidebarAppKind) => void;
    onSwitchWorkspace: (workspaceId: string) => void;
    onOpenCreateWorkspace: () => void;
    onOpenSettings: () => void;
    onLogout?: () => void;
}

interface SidebarUnitEntry {
    meta: OfficeUnitMeta;
    kind: SidebarAppKind;
}

interface SidebarTreeGroup {
    id: string;
    label: string;
    items: SidebarUnitEntry[];
    emptyHint?: string;
}

const CREATE_APP_OPTIONS: Array<{kind: SidebarAppKind; labelKo: string; labelEn: string}> = [
    {kind: "doc", labelKo: "문서", labelEn: "Docs"},
    {kind: "sheet", labelKo: "시트", labelEn: "Sheets"},
    {kind: "slide", labelKo: "슬라이드", labelEn: "Slides"},
    {kind: "board", labelKo: "보드", labelEn: "Boards"},
    {kind: "form", labelKo: "폼", labelEn: "Forms"},
    {kind: "database", labelKo: "데이터베이스", labelEn: "Database"},
    {kind: "notebook", labelKo: "노트북", labelEn: "Notebook"},
    {kind: "spec", labelKo: "기획서", labelEn: "Spec"},
    {kind: "workflow", labelKo: "워크플로우", labelEn: "Workflow"},
    {kind: "flags", labelKo: "Feature Flags", labelEn: "Flags"},
    {kind: "api", labelKo: "API 스펙", labelEn: "API Spec"},
    {kind: "timeline", labelKo: "영상 타임라인", labelEn: "Timeline"},
    {kind: "diagram", labelKo: "다이어그램", labelEn: "Diagram"},
    {kind: "dashboard", labelKo: "대시보드", labelEn: "Dashboard"},
    {kind: "design", labelKo: "디자인", labelEn: "Design"},
    {kind: "issue", labelKo: "이슈 트래커", labelEn: "Issues"},
    {kind: "schedule", labelKo: "일정표", labelEn: "Schedule"},
];

const TIER_SECTIONS: Array<{tier: WorkspaceTier; label: string}> = [
    {tier: "personal", label: "개인 · Personal"},
    {tier: "team", label: "팀 · Team"},
    {tier: "company", label: "회사 · Company"},
];

function TierIcon({tier, size = 13}: {tier: WorkspaceTier; size?: number}) {
    if (tier === "company") return <Building2 size={size} />;
    if (tier === "team") return <Users size={size} />;
    return <User size={size} />;
}

function AppKindIcon({kind, size = 13}: {kind: SidebarAppKind; size?: number}) {
    switch (kind) {
        case "doc":
            return <FileText size={size} />;
        case "sheet":
            return <Sheet size={size} />;
        case "slide":
            return <Presentation size={size} />;
        case "board":
            return <Workflow size={size} />;
        case "form":
            return <ClipboardList size={size} />;
        case "database":
            return <Database size={size} />;
        case "notebook":
            return <Code2 size={size} />;
        case "spec":
            return <ClipboardCheck size={size} />;
        case "workflow":
            return <Workflow size={size} />;
        case "flags":
            return <Flag size={size} />;
        case "api":
            return <Globe size={size} />;
        case "timeline":
            return <Film size={size} />;
        case "diagram":
            return <Network size={size} />;
        case "dashboard":
            return <BarChart3 size={size} />;
        case "design":
            return <Layers size={size} />;
        case "issue":
            return <KanbanSquare size={size} />;
        case "schedule":
            return <CalendarRange size={size} />;
    }
}

export function WorkspaceSidebar({
    open,
    isOverlay,
    multiWorkspaceEnabled,
    profiles,
    activeProfile,
    units,
    projects,
    activeUnitId,
    homeActive,
    classifyUnit,
    currentUser,
    onClose,
    onOpenHome,
    onOpenSearch,
    onOpenUnit,
    onCreateUnit,
    onSwitchWorkspace,
    onOpenCreateWorkspace,
    onOpenSettings,
    onLogout,
}: WorkspaceSidebarProps) {
    const {t} = useLocale();
    const [wsMenuOpen, setWsMenuOpen] = useState(false);
    const [createMenuOpen, setCreateMenuOpen] = useState(false);
    const [collapsedGroups, setCollapsedGroups] = useState<Record<string, boolean>>({});

    const wsMenuRef = useRef<HTMLDivElement | null>(null);
    const createMenuRef = useRef<HTMLDivElement | null>(null);

    useEffect(() => {
        if (!open) {
            setWsMenuOpen(false);
            setCreateMenuOpen(false);
        }
    }, [open]);

    useEffect(() => {
        if (!wsMenuOpen && !createMenuOpen && !isOverlay) return;
        const onMouseDown = (e: MouseEvent) => {
            const target = e.target as Node;
            if (wsMenuOpen && wsMenuRef.current && !wsMenuRef.current.contains(target)) {
                setWsMenuOpen(false);
            }
            if (createMenuOpen && createMenuRef.current && !createMenuRef.current.contains(target)) {
                setCreateMenuOpen(false);
            }
        };
        const onKeyDown = (e: KeyboardEvent) => {
            if (e.key !== "Escape") return;
            if (wsMenuOpen) {
                setWsMenuOpen(false);
                return;
            }
            if (createMenuOpen) {
                setCreateMenuOpen(false);
                return;
            }
            if (isOverlay && open) {
                onClose();
            }
        };
        document.addEventListener("mousedown", onMouseDown);
        window.addEventListener("keydown", onKeyDown);
        return () => {
            document.removeEventListener("mousedown", onMouseDown);
            window.removeEventListener("keydown", onKeyDown);
        };
    }, [wsMenuOpen, createMenuOpen, isOverlay, open, onClose]);

    const groupedProfiles = useMemo(() => {
        return TIER_SECTIONS.map(section => ({
            ...section,
            items: profiles.filter(p => p.tier === section.tier),
        })).filter(section => section.items.length > 0);
    }, [profiles]);

    const classifiedUnits = useMemo<SidebarUnitEntry[]>(
        () => units.map(meta => ({meta, kind: classifyUnit(meta)})),
        [units, classifyUnit],
    );

    const treeGroups = useMemo<SidebarTreeGroup[]>(() => {
        // Company tier: group by Teamspaces + unassigned
        if (activeProfile.tier === "company" && activeProfile.teamspaces.length > 0) {
            const teamspaceIds = new Set(activeProfile.teamspaces.map(ts => ts.id));
            const groups: SidebarTreeGroup[] = activeProfile.teamspaces.map(ts => ({
                id: `ts:${ts.id}`,
                label: ts.name,
                items: classifiedUnits.filter(entry => entry.meta.teamspaceId === ts.id),
                emptyHint: t("문서가 없습니다", "No files"),
            }));
            const unassigned = classifiedUnits.filter(
                entry => !entry.meta.teamspaceId || !teamspaceIds.has(entry.meta.teamspaceId),
            );
            if (unassigned.length > 0) {
                groups.push({
                    id: "ts:unassigned",
                    label: t("기타 문서", "Other Files"),
                    items: unassigned,
                });
            }
            return groups;
        }

        // Team tier: group by Projects + remaining workspace files
        if (activeProfile.tier === "team" && projects.length > 0) {
            const assignedIds = new Set<string>();
            const groups: SidebarTreeGroup[] = projects.map(proj => {
                const projectUnitIds = new Set<string>(proj.linkedUnitIds);
                if (proj.primarySpecId) projectUnitIds.add(proj.primarySpecId);
                const items = classifiedUnits.filter(entry => projectUnitIds.has(entry.meta.id));
                for (const item of items) assignedIds.add(item.meta.id);
                return {
                    id: `proj:${proj.id}`,
                    label: proj.name,
                    items,
                    emptyHint: t("연결된 파일 없음", "No linked files"),
                };
            });
            const remaining = classifiedUnits.filter(entry => !assignedIds.has(entry.meta.id));
            if (remaining.length > 0) {
                groups.push({
                    id: "team:workspace-files",
                    label: t("워크스페이스 파일", "Workspace Files"),
                    items: remaining,
                });
            }
            return groups;
        }

        // Personal tier or fallback: 3 clean capability groups
        const personalGroups: SidebarTreeGroup[] = [
            {
                id: "personal:docs",
                label: t("기획 · 문서", "Specs & Docs"),
                items: classifiedUnits.filter(e => e.kind === "spec" || e.kind === "doc"),
            },
            {
                id: "personal:data",
                label: t("데이터 · 시트 · 노트북", "Data, Sheets & Notebooks"),
                items: classifiedUnits.filter(
                    e => e.kind === "sheet" || e.kind === "database" || e.kind === "notebook" || e.kind === "form",
                ),
            },
            {
                id: "personal:visual",
                label: t("슬라이드 · 보드", "Slides & Boards"),
                items: classifiedUnits.filter(e => e.kind === "slide" || e.kind === "board"),
            },
            {
                id: "personal:dev",
                label: t("워크플로우 · 플래그 · API", "Workflows, Flags & APIs"),
                items: classifiedUnits.filter(e => e.kind === "workflow" || e.kind === "flags" || e.kind === "api" || e.kind === "timeline" || e.kind === "diagram" || e.kind === "dashboard" || e.kind === "design" || e.kind === "issue" || e.kind === "schedule"),
            },
        ];
        return personalGroups.filter(g => g.items.length > 0);
    }, [activeProfile.tier, activeProfile.teamspaces, projects, classifiedUnits, t]);

    if (!open) return null;

    const toggleGroup = (groupId: string) => {
        const key = `${activeProfile.id}:${groupId}`;
        setCollapsedGroups(prev => ({...prev, [key]: !prev[key]}));
    };

    const isGroupCollapsed = (groupId: string) => Boolean(collapsedGroups[`${activeProfile.id}:${groupId}`]);

    const closeIfOverlay = () => {
        if (isOverlay) onClose();
    };

    const sidebarContent = (
        <aside
            data-testid="workspace-sidebar"
            aria-label={t("워크스페이스 사이드바", "Workspace Sidebar")}
            style={{
                width: 240,
                minWidth: 240,
                height: "100%",
                flexShrink: 0,
                display: "flex",
                flexDirection: "column",
                background: "var(--ds-bg-surface)",
                borderRight: "1px solid var(--ds-border)",
                color: "var(--ds-text)",
                fontFamily: "var(--ds-font-sans)",
                userSelect: "none",
                ...(isOverlay
                    ? {
                          position: "fixed",
                          top: 0,
                          bottom: 0,
                          left: 0,
                          zIndex: 9100,
                          boxShadow: "var(--ds-shadow-modal)",
                      }
                    : {
                          position: "relative",
                      }),
            }}
        >
            {/* 1. Top Header (46px) */}
            <div
                style={{
                    height: 46,
                    padding: "0 8px 0 10px",
                    borderBottom: "1px solid var(--ds-border)",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 6,
                    flexShrink: 0,
                }}
            >
                {multiWorkspaceEnabled ? (
                    <div ref={wsMenuRef} style={{position: "relative", flex: 1, minWidth: 0}}>
                        <button
                            type="button"
                            data-testid="sidebar-ws-switcher"
                            aria-expanded={wsMenuOpen}
                            aria-haspopup="menu"
                            className={`ds-menu-item ${wsMenuOpen ? "is-active" : ""}`}
                            onClick={() => {
                                setCreateMenuOpen(false);
                                setWsMenuOpen(prev => !prev);
                            }}
                            style={{
                                height: 30,
                                padding: "0 6px",
                                gap: 6,
                                borderRadius: "var(--ds-radius-sm)",
                            }}
                        >
                            <span
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 7,
                                    minWidth: 0,
                                    flex: 1,
                                }}
                            >
                                <span
                                    style={{
                                        width: 20,
                                        height: 20,
                                        borderRadius: "var(--ds-radius-xs)",
                                        background: "var(--ds-bg-subtle)",
                                        border: "1px solid var(--ds-border)",
                                        color: "var(--ds-text)",
                                        display: "inline-flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        flexShrink: 0,
                                    }}
                                >
                                    <TierIcon tier={activeProfile.tier} size={12} />
                                </span>
                                <span
                                    style={{
                                        fontSize: 12.5,
                                        fontWeight: 600,
                                        letterSpacing: "-0.01em",
                                        color: "var(--ds-text)",
                                        overflow: "hidden",
                                        textOverflow: "ellipsis",
                                        whiteSpace: "nowrap",
                                    }}
                                    title={activeProfile.name}
                                >
                                    {activeProfile.name}
                                </span>
                            </span>
                            <ChevronDown size={12} style={{color: "var(--ds-text-muted)", flexShrink: 0}} />
                        </button>

                        {wsMenuOpen && (
                            <div
                                className="ds-popover"
                                role="menu"
                                data-testid="sidebar-ws-popover"
                                style={{
                                    left: 0,
                                    top: "calc(100% + 6px)",
                                    width: 222,
                                    maxHeight: "70vh",
                                    overflowY: "auto",
                                    boxShadow: "var(--ds-shadow-popover)",
                                }}
                            >
                                {groupedProfiles.map((section, idx) => (
                                    <div key={section.tier}>
                                        {idx > 0 && <div className="ds-menu-sep" role="separator" />}
                                        <div className="ds-menu-label">{section.label}</div>
                                        {section.items.map(profile => {
                                            const isCurrent = profile.id === activeProfile.id;
                                            return (
                                                <button
                                                    key={profile.id}
                                                    type="button"
                                                    role="menuitem"
                                                    data-testid={`sidebar-ws-option-${profile.id}`}
                                                    className={`ds-menu-item ${isCurrent ? "is-active" : ""}`}
                                                    onClick={() => {
                                                        setWsMenuOpen(false);
                                                        onSwitchWorkspace(profile.id);
                                                    }}
                                                >
                                                    <span className="ds-menu-item-left" style={{flex: 1}}>
                                                        <span
                                                            style={{
                                                                color: isCurrent
                                                                    ? "var(--ds-text)"
                                                                    : "var(--ds-text-muted)",
                                                                display: "inline-flex",
                                                                flexShrink: 0,
                                                            }}
                                                        >
                                                            <TierIcon tier={profile.tier} size={13} />
                                                        </span>
                                                        <span
                                                            style={{
                                                                overflow: "hidden",
                                                                textOverflow: "ellipsis",
                                                                whiteSpace: "nowrap",
                                                            }}
                                                        >
                                                            {profile.name}
                                                        </span>
                                                    </span>
                                                    {isCurrent && (
                                                        <Check
                                                            size={12}
                                                            style={{color: "var(--ds-text)", flexShrink: 0}}
                                                        />
                                                    )}
                                                </button>
                                            );
                                        })}
                                    </div>
                                ))}

                                <div className="ds-menu-sep" role="separator" />
                                <button
                                    type="button"
                                    role="menuitem"
                                    data-testid="sidebar-ws-create-btn"
                                    className="ds-menu-item"
                                    onClick={() => {
                                        setWsMenuOpen(false);
                                        onOpenCreateWorkspace();
                                        closeIfOverlay();
                                    }}
                                >
                                    <span className="ds-menu-item-left">
                                        <Plus size={13} style={{color: "var(--ds-text-muted)"}} />
                                        <span>{t("새 워크스페이스", "New Workspace")}</span>
                                    </span>
                                </button>
                                <button
                                    type="button"
                                    role="menuitem"
                                    data-testid="sidebar-ws-settings-btn"
                                    className="ds-menu-item"
                                    onClick={() => {
                                        setWsMenuOpen(false);
                                        onOpenSettings();
                                        closeIfOverlay();
                                    }}
                                >
                                    <span className="ds-menu-item-left">
                                        <Settings size={13} style={{color: "var(--ds-text-muted)"}} />
                                        <span>{t("워크스페이스 설정", "Workspace Settings")}</span>
                                    </span>
                                </button>
                            </div>
                        )}
                    </div>
                ) : (
                    <div
                        style={{
                            display: "flex",
                            alignItems: "center",
                            gap: 8,
                            minWidth: 0,
                            flex: 1,
                            paddingLeft: 2,
                        }}
                    >
                        <span
                            style={{
                                width: 20,
                                height: 20,
                                borderRadius: "var(--ds-radius-xs)",
                                background: "var(--ds-primary)",
                                color: "var(--ds-primary-fg)",
                                fontSize: 11,
                                fontWeight: 700,
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                flexShrink: 0,
                                letterSpacing: "-0.02em",
                            }}
                        >
                            B
                        </span>
                        <span
                            style={{
                                fontSize: 12.5,
                                fontWeight: 600,
                                letterSpacing: "-0.02em",
                                color: "var(--ds-text)",
                                overflow: "hidden",
                                textOverflow: "ellipsis",
                                whiteSpace: "nowrap",
                            }}
                        >
                            BaroCSS Office
                        </span>
                    </div>
                )}

                {isOverlay && (
                    <IconButton
                        size="xs"
                        title={t("사이드바 접기 (⌘\\)", "Collapse sidebar (⌘\\)")}
                        aria-label={t("사이드바 접기", "Collapse sidebar")}
                        data-testid="sidebar-collapse-btn"
                        onClick={onClose}
                    >
                        <PanelLeftClose size={14} />
                    </IconButton>
                )}
            </div>

            {/* 2. Quick Navigation */}
            <nav
                aria-label={t("빠른 탐색", "Quick Navigation")}
                style={{
                    padding: "8px 8px 4px",
                    display: "flex",
                    flexDirection: "column",
                    gap: 2,
                    flexShrink: 0,
                }}
            >
                <button
                    type="button"
                    data-testid="sidebar-home-btn"
                    className={`ds-menu-item ${homeActive ? "is-active" : ""}`}
                    onClick={() => {
                        onOpenHome();
                        closeIfOverlay();
                    }}
                    style={{
                        height: 30,
                        padding: "0 8px",
                        borderRadius: "var(--ds-radius-sm)",
                        color: homeActive ? "var(--ds-text)" : "var(--ds-text-secondary)",
                    }}
                >
                    <span className="ds-menu-item-left">
                        <Home
                            size={14}
                            style={{color: homeActive ? "var(--ds-text)" : "var(--ds-text-muted)", flexShrink: 0}}
                        />
                        <span>{t("홈", "Home")}</span>
                    </span>
                </button>

                <button
                    type="button"
                    data-testid="sidebar-search-btn"
                    className="ds-menu-item"
                    onClick={() => {
                        onOpenSearch();
                        closeIfOverlay();
                    }}
                    style={{
                        height: 30,
                        padding: "0 8px",
                        borderRadius: "var(--ds-radius-sm)",
                        color: "var(--ds-text-secondary)",
                    }}
                >
                    <span className="ds-menu-item-left">
                        <Search size={14} style={{color: "var(--ds-text-muted)", flexShrink: 0}} />
                        <span>{t("빠른 검색", "Quick Search")}</span>
                    </span>
                    <kbd
                        style={{
                            fontFamily: "var(--ds-font-mono)",
                            fontSize: 10,
                            lineHeight: 1,
                            color: "var(--ds-text-faint)",
                            background: "var(--ds-bg-canvas)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: "var(--ds-radius-xs)",
                            padding: "2px 4px",
                            flexShrink: 0,
                        }}
                    >
                        ⌘K
                    </kbd>
                </button>
            </nav>

            {/* 3. Tier-Adaptive Collapsible Tree */}
            <div
                style={{
                    flex: 1,
                    overflowY: "auto",
                    padding: "6px 8px",
                    display: "flex",
                    flexDirection: "column",
                    gap: 10,
                    minHeight: 0,
                }}
            >
                {treeGroups.length === 0 ? (
                    <div
                        style={{
                            padding: "20px 8px",
                            textAlign: "center",
                            fontSize: 12,
                            color: "var(--ds-text-faint)",
                        }}
                    >
                        {t("파일이 없습니다", "No files")}
                    </div>
                ) : (
                    treeGroups.map(group => {
                        const collapsed = isGroupCollapsed(group.id);
                        return (
                            <section key={group.id} style={{display: "flex", flexDirection: "column", gap: 2}}>
                                <button
                                    type="button"
                                    className="ds-menu-item"
                                    aria-expanded={!collapsed}
                                    onClick={() => toggleGroup(group.id)}
                                    style={{
                                        height: 24,
                                        padding: "0 6px",
                                        borderRadius: "var(--ds-radius-xs)",
                                        fontSize: 11,
                                        fontWeight: 600,
                                        color: "var(--ds-text-muted)",
                                        letterSpacing: "0.01em",
                                    }}
                                >
                                    <span
                                        style={{
                                            display: "inline-flex",
                                            alignItems: "center",
                                            gap: 4,
                                            minWidth: 0,
                                            flex: 1,
                                        }}
                                    >
                                        {collapsed ? (
                                            <ChevronRight
                                                size={11}
                                                style={{color: "var(--ds-text-faint)", flexShrink: 0}}
                                            />
                                        ) : (
                                            <ChevronDown
                                                size={11}
                                                style={{color: "var(--ds-text-faint)", flexShrink: 0}}
                                            />
                                        )}
                                        <span
                                            style={{
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                                whiteSpace: "nowrap",
                                            }}
                                            title={group.label}
                                        >
                                            {group.label}
                                        </span>
                                    </span>
                                    <span
                                        style={{
                                            fontSize: 10.5,
                                            fontVariantNumeric: "tabular-nums",
                                            color: "var(--ds-text-faint)",
                                            padding: "0 4px",
                                            borderRadius: "var(--ds-radius-xs)",
                                            background: "var(--ds-bg-subtle)",
                                            lineHeight: "16px",
                                            flexShrink: 0,
                                        }}
                                    >
                                        {group.items.length}
                                    </span>
                                </button>

                                {!collapsed && (
                                    <div style={{display: "flex", flexDirection: "column", gap: 1}}>
                                        {group.items.length === 0 ? (
                                            <div
                                                style={{
                                                    padding: "4px 8px 4px 22px",
                                                    fontSize: 11.5,
                                                    color: "var(--ds-text-faint)",
                                                }}
                                            >
                                                {group.emptyHint ?? t("파일이 없습니다", "No files")}
                                            </div>
                                        ) : (
                                            group.items.map(({meta, kind}) => {
                                                const isActive = !homeActive && meta.id === activeUnitId;
                                                const isSensitive =
                                                    meta.classification === "restricted" ||
                                                    meta.classification === "confidential";
                                                return (
                                                    <button
                                                        key={meta.id}
                                                        type="button"
                                                        data-testid={`sidebar-unit-${meta.id}`}
                                                        className={`ds-menu-item ${isActive ? "is-active" : ""}`}
                                                        title={meta.title}
                                                        onClick={() => {
                                                            onOpenUnit(kind, meta.id);
                                                            closeIfOverlay();
                                                        }}
                                                        style={{
                                                            height: 28,
                                                            padding: "0 8px 0 10px",
                                                            borderRadius: "var(--ds-radius-sm)",
                                                            color: isActive
                                                                ? "var(--ds-text)"
                                                                : "var(--ds-text-secondary)",
                                                            fontWeight: isActive ? 600 : 500,
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                display: "inline-flex",
                                                                alignItems: "center",
                                                                gap: 7,
                                                                minWidth: 0,
                                                                flex: 1,
                                                            }}
                                                        >
                                                            <span
                                                                style={{
                                                                    color: isActive
                                                                        ? "var(--ds-text)"
                                                                        : "var(--ds-text-muted)",
                                                                    display: "inline-flex",
                                                                    flexShrink: 0,
                                                                }}
                                                            >
                                                                <AppKindIcon kind={kind} size={13} />
                                                            </span>
                                                            <span
                                                                style={{
                                                                    overflow: "hidden",
                                                                    textOverflow: "ellipsis",
                                                                    whiteSpace: "nowrap",
                                                                }}
                                                            >
                                                                {meta.title || t("제목 없음", "Untitled")}
                                                            </span>
                                                        </span>
                                                        {isSensitive && (
                                                            <Lock
                                                                size={11}
                                                                style={{
                                                                    color: "var(--ds-text-faint)",
                                                                    flexShrink: 0,
                                                                }}
                                                                aria-label={meta.classification}
                                                            />
                                                        )}
                                                    </button>
                                                );
                                            })
                                        )}
                                    </div>
                                )}
                            </section>
                        );
                    })
                )}
            </div>

            {/* 4. Sticky Footer */}
            <div
                style={{
                    borderTop: "1px solid var(--ds-border)",
                    padding: 8,
                    display: "flex",
                    flexDirection: "column",
                    gap: 4,
                    flexShrink: 0,
                    background: "var(--ds-bg-surface)",
                }}
            >
                <div ref={createMenuRef} style={{position: "relative"}}>
                    <Button
                        variant="secondary"
                        size="sm"
                        icon={<Plus size={13} />}
                        data-testid="sidebar-new-file-btn"
                        aria-expanded={createMenuOpen}
                        aria-haspopup="menu"
                        onClick={() => {
                            setWsMenuOpen(false);
                            setCreateMenuOpen(prev => !prev);
                        }}
                        style={{
                            width: "100%",
                            justifyContent: "flex-start",
                            padding: "0 9px",
                        }}
                    >
                        {t("새 파일", "New File")}
                    </Button>

                    {createMenuOpen && (
                        <div
                            className="ds-popover"
                            role="menu"
                            data-testid="sidebar-create-popover"
                            style={{
                                top: "auto",
                                bottom: "calc(100% + 6px)",
                                left: 0,
                                width: "100%",
                                minWidth: 200,
                                boxShadow: "var(--ds-shadow-popover)",
                            }}
                        >
                            {CREATE_APP_OPTIONS.map(opt => (
                                <button
                                    key={opt.kind}
                                    type="button"
                                    role="menuitem"
                                    data-testid={`sidebar-create-${opt.kind}`}
                                    className="ds-menu-item"
                                    onClick={() => {
                                        setCreateMenuOpen(false);
                                        onCreateUnit(opt.kind);
                                        closeIfOverlay();
                                    }}
                                >
                                    <span className="ds-menu-item-left">
                                        <span style={{color: "var(--ds-text-muted)", display: "inline-flex"}}>
                                            <AppKindIcon kind={opt.kind} size={13} />
                                        </span>
                                        <span>{t(opt.labelKo, opt.labelEn)}</span>
                                    </span>
                                </button>
                            ))}
                        </div>
                    )}
                </div>

                {multiWorkspaceEnabled && (
                    <button
                        type="button"
                        data-testid="sidebar-settings-btn"
                        className="ds-menu-item"
                        onClick={() => {
                            onOpenSettings();
                            closeIfOverlay();
                        }}
                        style={{
                            height: 28,
                            padding: "0 8px",
                            borderRadius: "var(--ds-radius-sm)",
                            color: "var(--ds-text-secondary)",
                        }}
                    >
                        <span className="ds-menu-item-left">
                            <Settings size={13} style={{color: "var(--ds-text-muted)", flexShrink: 0}} />
                            <span>{t("워크스페이스 설정", "Workspace Settings")}</span>
                        </span>
                    </button>
                )}

                {currentUser && (
                    <div
                        data-testid="sidebar-user-footer"
                        style={{
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            gap: 6,
                            padding: "6px 4px 2px",
                            marginTop: 2,
                            borderTop: "1px solid var(--ds-border-subtle)",
                        }}
                    >
                        <div style={{display: "flex", alignItems: "center", gap: 7, minWidth: 0, flex: 1}}>
                            <span
                                style={{
                                    width: 20,
                                    height: 20,
                                    borderRadius: "var(--ds-radius-pill)",
                                    background: currentUser.avatarColor || "var(--ds-primary)",
                                    color: currentUser.avatarColor ? "#ffffff" : "var(--ds-primary-fg)",
                                    fontSize: 10.5,
                                    fontWeight: 700,
                                    display: "inline-flex",
                                    alignItems: "center",
                                    justifyContent: "center",
                                    flexShrink: 0,
                                }}
                            >
                                {(currentUser.name || currentUser.email || "U").slice(0, 1).toUpperCase()}
                            </span>
                            <div
                                style={{
                                    display: "flex",
                                    flexDirection: "column",
                                    minWidth: 0,
                                    flex: 1,
                                    lineHeight: 1.25,
                                }}
                            >
                                <span
                                    style={{
                                        fontSize: 11.5,
                                        fontWeight: 600,
                                        color: "var(--ds-text)",
                                        overflow: "hidden",
                                        textOverflow: "ellipsis",
                                        whiteSpace: "nowrap",
                                    }}
                                    title={currentUser.name}
                                >
                                    {currentUser.name}
                                </span>
                                <span
                                    style={{
                                        fontSize: 10.5,
                                        color: "var(--ds-text-muted)",
                                        overflow: "hidden",
                                        textOverflow: "ellipsis",
                                        whiteSpace: "nowrap",
                                    }}
                                    title={currentUser.email}
                                >
                                    {currentUser.email}
                                </span>
                            </div>
                        </div>
                        {onLogout && (
                            <IconButton
                                size="xs"
                                title={t("로그아웃", "Sign Out")}
                                aria-label={t("로그아웃", "Sign Out")}
                                data-testid="sidebar-logout-btn"
                                onClick={onLogout}
                            >
                                <LogOut size={13} />
                            </IconButton>
                        )}
                    </div>
                )}
            </div>
        </aside>
    );

    if (isOverlay) {
        return (
            <>
                <div
                    data-testid="workspace-sidebar-backdrop"
                    onClick={onClose}
                    style={{
                        position: "fixed",
                        inset: 0,
                        background: "rgba(9,9,11,0.32)",
                        zIndex: 9090,
                    }}
                />
                {sidebarContent}
            </>
        );
    }

    return sidebarContent;
}

export default WorkspaceSidebar;
