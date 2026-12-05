import {useMemo, useState} from "react";
import type {MouseEvent} from "react";
import {
    ArrowUpRight,
    BarChart3,
    Building2,
    CalendarRange,
    Check,
    ClipboardCheck,
    ClipboardList,
    Code2,
    Copy,
    Database,
    FileSpreadsheet,
    FileText,
    Film,
    Flag,
    FolderKanban,
    Globe,
    KanbanSquare,
    Layers,
    Network,
    LayoutGrid,
    List,
    Pencil,
    Plus,
    Presentation,
    RotateCcw,
    Search,
    Settings,
    Trash2,
    Workflow,
    X,
} from "lucide-react";
import type {
    OfficeUnitMeta,
    ProjectRecord,
    ProjectStatus,
    UnitClassification,
    WorkspaceProfile,
} from "@barocss/office-schemas";
import {Badge, Button, IconButton, Input, SegmentedControl} from "../ui/index.tsx";
import type {BadgeTone, SegmentedOption} from "../ui/index.tsx";

export type HomeAppKind = "doc" | "sheet" | "slide" | "board" | "form" | "database" | "notebook" | "spec" | "workflow" | "flags" | "api" | "timeline" | "diagram" | "dashboard" | "design" | "issue" | "schedule";

export interface WorkspaceHomeViewProps {
    profile: WorkspaceProfile;
    multiWorkspaceEnabled: boolean;
    units: OfficeUnitMeta[];
    projects: ProjectRecord[];
    classifyUnit: (meta: OfficeUnitMeta) => HomeAppKind;
    onOpenUnit: (kind: HomeAppKind, unitId: string) => void;
    onCreateUnit: (kind: HomeAppKind) => void;
    onRenameUnit: (unitId: string, newTitle: string) => void;
    onDuplicateUnit: (unitId: string) => void;
    onDeleteUnit: (unitId: string) => void;
    onOpenSettings?: () => void;
}

interface AppKindMeta {
    kind: HomeAppKind;
    label: string;
    enLabel: string;
    ext: string;
}

const APP_KINDS: AppKindMeta[] = [
    {kind: "doc", label: "문서", enLabel: "Docs", ext: ".doc"},
    {kind: "sheet", label: "시트", enLabel: "Sheets", ext: ".sheet"},
    {kind: "slide", label: "슬라이드", enLabel: "Slides", ext: ".slide"},
    {kind: "board", label: "보드", enLabel: "Boards", ext: ".board"},
    {kind: "form", label: "폼", enLabel: "Forms", ext: ".form"},
    {kind: "database", label: "DB", enLabel: "Database", ext: ".db"},
    {kind: "notebook", label: "노트북", enLabel: "Notebook", ext: ".nb"},
    {kind: "spec", label: "기획서", enLabel: "Specs", ext: ".spec"},
    {kind: "workflow", label: "워크플로우", enLabel: "Workflow", ext: ".wf"},
    {kind: "flags", label: "플래그", enLabel: "Flags", ext: ".flags"},
    {kind: "api", label: "API 스펙", enLabel: "API Spec", ext: ".api"},
    {kind: "timeline", label: "타임라인", enLabel: "Timeline", ext: ".tl"},
    {kind: "diagram", label: "다이어그램", enLabel: "Diagram", ext: ".diag"},
    {kind: "dashboard", label: "대시보드", enLabel: "Dashboard", ext: ".dash"},
    {kind: "design", label: "디자인", enLabel: "Design", ext: ".des"},
    {kind: "issue", label: "이슈", enLabel: "Issues", ext: ".iss"},
    {kind: "schedule", label: "일정표", enLabel: "Schedule", ext: ".sch"},
];

const APP_KIND_MAP: Record<HomeAppKind, AppKindMeta> = {
    doc: APP_KINDS[0],
    sheet: APP_KINDS[1],
    slide: APP_KINDS[2],
    board: APP_KINDS[3],
    form: APP_KINDS[4],
    database: APP_KINDS[5],
    notebook: APP_KINDS[6],
    spec: APP_KINDS[7],
    workflow: APP_KINDS[8],
    flags: APP_KINDS[9],
    api: APP_KINDS[10],
    timeline: APP_KINDS[11],
    diagram: APP_KINDS[12],
    dashboard: APP_KINDS[13],
    design: APP_KINDS[14],
    issue: APP_KINDS[15],
    schedule: APP_KINDS[16],
};

function KindIcon({kind, size = 14}: {kind: HomeAppKind; size?: number}) {
    if (kind === "doc") return <FileText size={size} />;
    if (kind === "sheet") return <FileSpreadsheet size={size} />;
    if (kind === "slide") return <Presentation size={size} />;
    if (kind === "board" || kind === "workflow") return <Workflow size={size} />;
    if (kind === "form") return <ClipboardList size={size} />;
    if (kind === "database") return <Database size={size} />;
    if (kind === "notebook") return <Code2 size={size} />;
    if (kind === "flags") return <Flag size={size} />;
    if (kind === "api") return <Globe size={size} />;
    if (kind === "timeline") return <Film size={size} />;
    if (kind === "diagram") return <Network size={size} />;
    if (kind === "dashboard") return <BarChart3 size={size} />;
    if (kind === "design") return <Layers size={size} />;
    if (kind === "issue") return <KanbanSquare size={size} />;
    if (kind === "schedule") return <CalendarRange size={size} />;
    return <ClipboardCheck size={size} />;
}

function formatDateYMD(iso?: string): string {
    if (!iso) return "-";
    const parsed = new Date(iso);
    if (Number.isNaN(parsed.getTime())) {
        return iso.slice(0, 10);
    }
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, "0");
    const d = String(parsed.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
}

function projectStatusLabel(status: ProjectStatus): string {
    if (status === "discovery") return "탐색";
    if (status === "planning") return "기획";
    if (status === "in_progress") return "진행 중";
    if (status === "launched") return "출시됨";
    return "보관됨";
}

function projectStatusTone(status: ProjectStatus): BadgeTone {
    if (status === "launched") return "success";
    if (status === "in_progress") return "warn";
    return "neutral";
}

function classificationBadgeProps(
    classification?: UnitClassification,
): {label: string; tone: BadgeTone} | null {
    if (classification === "restricted") {
        return {label: "RESTRICTED", tone: "danger"};
    }
    if (classification === "confidential") {
        return {label: "CONFIDENTIAL", tone: "warn"};
    }
    return null;
}

function classificationFullLabel(classification: UnitClassification): string {
    if (classification === "restricted") return "RESTRICTED";
    if (classification === "confidential") return "CONFIDENTIAL";
    if (classification === "internal") return "INTERNAL";
    return "PUBLIC";
}

const VIEW_MODE_OPTIONS: Array<SegmentedOption<"grid" | "list">> = [
    {value: "grid", label: "카드", icon: <LayoutGrid size={12} />},
    {value: "list", label: "목록", icon: <List size={12} />},
];

export function WorkspaceHomeView({
    profile,
    multiWorkspaceEnabled,
    units,
    projects,
    classifyUnit,
    onOpenUnit,
    onCreateUnit,
    onRenameUnit,
    onDuplicateUnit,
    onDeleteUnit,
    onOpenSettings,
}: WorkspaceHomeViewProps) {
    const [searchQuery, setSearchQuery] = useState("");
    const [appFilter, setAppFilter] = useState<"all" | HomeAppKind>("all");
    const [teamspaceFilter, setTeamspaceFilter] = useState<string>("all");
    const [viewMode, setViewMode] = useState<"grid" | "list">("grid");

    const [renamingId, setRenamingId] = useState<string | null>(null);
    const [renameDraft, setRenameDraft] = useState("");

    const [hoveredCreate, setHoveredCreate] = useState<HomeAppKind | null>(null);
    const [hoveredProjectId, setHoveredProjectId] = useState<string | null>(null);
    const [hoveredUnitId, setHoveredUnitId] = useState<string | null>(null);

    const isCompanyGovernance = multiWorkspaceEnabled && profile.tier === "company";
    const showTeamspaceFilter = isCompanyGovernance && profile.teamspaces.length > 0;
    const showProjectsStrip = projects.length > 0 && profile.tier !== "personal";

    const teamspaceById = useMemo(() => {
        const map = new Map<string, (typeof profile.teamspaces)[number]>();
        for (const ts of profile.teamspaces) {
            map.set(ts.id, ts);
        }
        return map;
    }, [profile.teamspaces]);

    const effectiveTeamspaceFilter =
        teamspaceFilter === "all" || teamspaceById.has(teamspaceFilter) ? teamspaceFilter : "all";

    const enrichedUnits = useMemo(() => {
        return units
            .map(meta => ({
                meta,
                appKind: classifyUnit(meta),
            }))
            .sort((a, b) => {
                const ta = Date.parse(a.meta.updatedAt || a.meta.createdAt || "") || 0;
                const tb = Date.parse(b.meta.updatedAt || b.meta.createdAt || "") || 0;
                return tb - ta;
            });
    }, [units, classifyUnit]);

    const countsByKind = useMemo(() => {
        const counts: Record<"all" | HomeAppKind, number> = {
            all: 0,
            doc: 0,
            sheet: 0,
            slide: 0,
            board: 0,
            form: 0,
            database: 0,
            notebook: 0,
            spec: 0,
            workflow: 0,
            flags: 0,
            api: 0,
            timeline: 0,
            diagram: 0,
            dashboard: 0,
            design: 0,
            issue: 0,
            schedule: 0,
        };
        for (const item of enrichedUnits) {
            if (
                showTeamspaceFilter &&
                effectiveTeamspaceFilter !== "all" &&
                item.meta.teamspaceId !== effectiveTeamspaceFilter
            ) {
                continue;
            }
            counts.all += 1;
            counts[item.appKind] += 1;
        }
        return counts;
    }, [enrichedUnits, showTeamspaceFilter, effectiveTeamspaceFilter]);

    const filteredUnits = useMemo(() => {
        const normalizedQuery = searchQuery.trim().toLowerCase();
        return enrichedUnits.filter(({meta, appKind}) => {
            if (appFilter !== "all" && appKind !== appFilter) return false;
            if (
                showTeamspaceFilter &&
                effectiveTeamspaceFilter !== "all" &&
                meta.teamspaceId !== effectiveTeamspaceFilter
            ) {
                return false;
            }
            if (normalizedQuery) {
                const titleMatch = meta.title.toLowerCase().includes(normalizedQuery);
                const idMatch = meta.id.toLowerCase().includes(normalizedQuery);
                if (!titleMatch && !idMatch) return false;
            }
            return true;
        });
    }, [enrichedUnits, appFilter, showTeamspaceFilter, effectiveTeamspaceFilter, searchQuery]);

    const hasActiveFilters =
        searchQuery.trim().length > 0 ||
        appFilter !== "all" ||
        (showTeamspaceFilter && effectiveTeamspaceFilter !== "all");

    const resetFilters = () => {
        setSearchQuery("");
        setAppFilter("all");
        setTeamspaceFilter("all");
    };

    const startRename = (e: MouseEvent, unit: OfficeUnitMeta) => {
        e.stopPropagation();
        setRenamingId(unit.id);
        setRenameDraft(unit.title);
    };

    const cancelRename = (e?: MouseEvent) => {
        if (e) e.stopPropagation();
        setRenamingId(null);
        setRenameDraft("");
    };

    const commitRename = (unitId: string, e?: MouseEvent) => {
        if (e) e.stopPropagation();
        const trimmed = renameDraft.trim();
        if (trimmed.length > 0) {
            onRenameUnit(unitId, trimmed);
        }
        setRenamingId(null);
        setRenameDraft("");
    };

    const handleDuplicate = (e: MouseEvent, unitId: string) => {
        e.stopPropagation();
        onDuplicateUnit(unitId);
    };

    const handleDelete = (e: MouseEvent, unitId: string) => {
        e.stopPropagation();
        if (renamingId === unitId) {
            setRenamingId(null);
            setRenameDraft("");
        }
        onDeleteUnit(unitId);
    };

    return (
        <div
            data-testid="workspace-home-view"
            style={{
                flex: 1,
                minHeight: 0,
                overflowY: "auto",
                background: "var(--ds-bg-canvas)",
                color: "var(--ds-text)",
                fontFamily: "var(--ds-font-sans)",
            }}
        >
            <div
                style={{
                    maxWidth: 1080,
                    margin: "0 auto",
                    padding: "28px 32px 48px",
                    display: "flex",
                    flexDirection: "column",
                    gap: 28,
                }}
            >
                {/* 1. Header Row */}
                <header
                    style={{
                        display: "flex",
                        alignItems: "flex-start",
                        justifyContent: "space-between",
                        gap: 16,
                        flexWrap: "wrap",
                    }}
                >
                    <div style={{minWidth: 0, flex: 1}}>
                        <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                            <h1
                                style={{
                                    margin: 0,
                                    fontSize: 22,
                                    fontWeight: 700,
                                    lineHeight: 1.25,
                                    letterSpacing: "-0.02em",
                                    color: "var(--ds-text)",
                                }}
                            >
                                {profile.name}
                            </h1>
                            {multiWorkspaceEnabled && profile.tier !== "personal" && (
                                <Badge mono>{profile.tier.toUpperCase()}</Badge>
                            )}
                        </div>
                        {profile.description && (
                            <p
                                style={{
                                    margin: "4px 0 0",
                                    fontSize: 13,
                                    lineHeight: 1.45,
                                    color: "var(--ds-text-muted)",
                                }}
                            >
                                {profile.description}
                            </p>
                        )}
                    </div>

                    {multiWorkspaceEnabled && onOpenSettings && (
                        <Button
                            variant="secondary"
                            size="sm"
                            icon={<Settings size={13} />}
                            onClick={onOpenSettings}
                            data-testid="workspace-home-settings-btn"
                        >
                            워크스페이스 설정
                        </Button>
                    )}
                </header>

                {/* 2. Quick-Create 8-App Strip */}
                <section aria-label="새로 만들기">
                    <div
                        style={{
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            marginBottom: 10,
                        }}
                    >
                        <h2
                            style={{
                                margin: 0,
                                fontSize: 12,
                                fontWeight: 600,
                                color: "var(--ds-text-muted)",
                                letterSpacing: "0.01em",
                            }}
                        >
                            새로 만들기
                        </h2>
                    </div>

                    <div className="ds-home-create-grid">
                        {APP_KINDS.map(item => {
                            const isHovered = hoveredCreate === item.kind;
                            return (
                                <button
                                    key={item.kind}
                                    type="button"
                                    data-testid={`home-create-${item.kind}`}
                                    aria-label={`${item.label} (${item.enLabel}) 새로 만들기`}
                                    onClick={() => onCreateUnit(item.kind)}
                                    onMouseEnter={() => setHoveredCreate(item.kind)}
                                    onMouseLeave={() => setHoveredCreate(prev => (prev === item.kind ? null : prev))}
                                    style={{
                                        display: "flex",
                                        flexDirection: "column",
                                        alignItems: "flex-start",
                                        gap: 10,
                                        padding: "11px 12px",
                                        borderRadius: 8,
                                        border: `1px solid ${isHovered ? "var(--ds-border-strong)" : "var(--ds-border)"}`,
                                        background: isHovered ? "var(--ds-bg-hover)" : "var(--ds-bg-surface)",
                                        color: "var(--ds-text)",
                                        fontFamily: "var(--ds-font-sans)",
                                        textAlign: "left",
                                        cursor: "pointer",
                                        transition: "background var(--ds-dur-fast) var(--ds-ease), border-color var(--ds-dur-fast) var(--ds-ease)",
                                    }}
                                >
                                    <div
                                        style={{
                                            width: "100%",
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            gap: 6,
                                        }}
                                    >
                                        <span
                                            style={{
                                                display: "inline-flex",
                                                alignItems: "center",
                                                justifyContent: "center",
                                                width: 26,
                                                height: 26,
                                                borderRadius: 6,
                                                background: "var(--ds-bg-subtle)",
                                                border: "1px solid var(--ds-border)",
                                                color: "var(--ds-text)",
                                                flexShrink: 0,
                                            }}
                                        >
                                            <KindIcon kind={item.kind} size={13} />
                                        </span>
                                        <Plus
                                            size={12}
                                            style={{
                                                color: isHovered ? "var(--ds-text)" : "var(--ds-text-faint)",
                                                transition: "color var(--ds-dur-fast) var(--ds-ease)",
                                                flexShrink: 0,
                                            }}
                                        />
                                    </div>
                                    <div style={{minWidth: 0, width: "100%"}}>
                                        <div
                                            style={{
                                                fontSize: 12.5,
                                                fontWeight: 600,
                                                lineHeight: 1.3,
                                                color: "var(--ds-text)",
                                                whiteSpace: "nowrap",
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                            }}
                                        >
                                            {item.label}
                                        </div>
                                        <div
                                            style={{
                                                fontSize: 11,
                                                lineHeight: 1.3,
                                                color: "var(--ds-text-muted)",
                                                marginTop: 1,
                                            }}
                                        >
                                            {item.enLabel}
                                        </div>
                                    </div>
                                </button>
                            );
                        })}
                    </div>
                </section>

                {/* 3. Active Projects Strip */}
                {showProjectsStrip && (
                    <section aria-label="프로젝트">
                        <div
                            style={{
                                display: "flex",
                                alignItems: "center",
                                gap: 6,
                                marginBottom: 10,
                            }}
                        >
                            <FolderKanban size={13} style={{color: "var(--ds-text-muted)"}} />
                            <h2
                                style={{
                                    margin: 0,
                                    fontSize: 12,
                                    fontWeight: 600,
                                    color: "var(--ds-text-muted)",
                                    letterSpacing: "0.01em",
                                }}
                            >
                                프로젝트
                            </h2>
                            <span
                                style={{
                                    fontSize: 11,
                                    color: "var(--ds-text-faint)",
                                    fontFamily: "var(--ds-font-mono)",
                                    fontVariantNumeric: "tabular-nums",
                                }}
                            >
                                {projects.length}
                            </span>
                        </div>

                        <div
                            style={{
                                display: "grid",
                                gridTemplateColumns: "repeat(auto-fill, minmax(240px, 1fr))",
                                gap: 10,
                            }}
                        >
                            {projects.map(proj => {
                                const canOpen = Boolean(proj.primarySpecId);
                                const isHovered = hoveredProjectId === proj.id && canOpen;
                                return (
                                    <button
                                        key={proj.id}
                                        type="button"
                                        disabled={!canOpen}
                                        data-testid={`home-project-${proj.id}`}
                                        onClick={() => {
                                            if (proj.primarySpecId) {
                                                onOpenUnit("spec", proj.primarySpecId);
                                            }
                                        }}
                                        onMouseEnter={() => setHoveredProjectId(proj.id)}
                                        onMouseLeave={() =>
                                            setHoveredProjectId(prev => (prev === proj.id ? null : prev))
                                        }
                                        style={{
                                            display: "flex",
                                            flexDirection: "column",
                                            gap: 8,
                                            padding: "12px 14px",
                                            borderRadius: 8,
                                            border: `1px solid ${isHovered ? "var(--ds-border-strong)" : "var(--ds-border)"}`,
                                            background: isHovered ? "var(--ds-bg-hover)" : "var(--ds-bg-surface)",
                                            color: "var(--ds-text)",
                                            fontFamily: "var(--ds-font-sans)",
                                            textAlign: "left",
                                            cursor: canOpen ? "pointer" : "default",
                                            opacity: canOpen ? 1 : 0.72,
                                            transition: "background var(--ds-dur-fast) var(--ds-ease), border-color var(--ds-dur-fast) var(--ds-ease)",
                                        }}
                                    >
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                                width: "100%",
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 6, minWidth: 0}}>
                                                <Badge mono>{proj.key}</Badge>
                                                <Badge tone={projectStatusTone(proj.status)} dot>
                                                    {projectStatusLabel(proj.status)}
                                                </Badge>
                                            </div>
                                            {canOpen && (
                                                <ArrowUpRight
                                                    size={13}
                                                    style={{
                                                        color: isHovered ? "var(--ds-text)" : "var(--ds-text-faint)",
                                                        flexShrink: 0,
                                                    }}
                                                />
                                            )}
                                        </div>

                                        <div
                                            style={{
                                                fontSize: 13.5,
                                                fontWeight: 600,
                                                color: "var(--ds-text)",
                                                lineHeight: 1.35,
                                                whiteSpace: "nowrap",
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                                width: "100%",
                                            }}
                                        >
                                            {proj.name}
                                        </div>

                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                                fontSize: 11.5,
                                                color: "var(--ds-text-muted)",
                                                width: "100%",
                                            }}
                                        >
                                            <span style={{fontVariantNumeric: "tabular-nums"}}>
                                                연결된 파일 {proj.linkedUnitIds.length}개
                                            </span>
                                            {proj.targetRelease && (
                                                <span
                                                    style={{
                                                        fontFamily: "var(--ds-font-mono)",
                                                        fontSize: 10.5,
                                                        color: "var(--ds-text-faint)",
                                                    }}
                                                >
                                                    {proj.targetRelease}
                                                </span>
                                            )}
                                        </div>
                                    </button>
                                );
                            })}
                        </div>
                    </section>
                )}

                {/* 4. Search + Filter Bar + Grid/List Toggle & 5. Files View */}
                <section aria-label="파일 목록" style={{display: "flex", flexDirection: "column", gap: 12}}>
                    {/* Top row: Search + View Mode SegmentedControl */}
                    <div
                        style={{
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            gap: 10,
                            flexWrap: "wrap",
                        }}
                    >
                        <div
                            style={{
                                position: "relative",
                                display: "flex",
                                alignItems: "center",
                                flex: 1,
                                maxWidth: 320,
                                minWidth: 200,
                            }}
                        >
                            <Search
                                size={13}
                                style={{
                                    position: "absolute",
                                    left: 10,
                                    color: "var(--ds-text-faint)",
                                    pointerEvents: "none",
                                }}
                            />
                            <Input
                                value={searchQuery}
                                onChange={e => setSearchQuery(e.target.value)}
                                placeholder="파일 제목 또는 ID 검색..."
                                aria-label="파일 제목 또는 ID 검색"
                                data-testid="workspace-home-search-input"
                                style={{
                                    width: "100%",
                                    paddingLeft: 30,
                                    paddingRight: searchQuery ? 28 : 10,
                                }}
                            />
                            {searchQuery && (
                                <IconButton
                                    size="xs"
                                    aria-label="검색어 지우기"
                                    onClick={() => setSearchQuery("")}
                                    style={{position: "absolute", right: 4}}
                                >
                                    <X size={12} />
                                </IconButton>
                            )}
                        </div>

                        <div style={{display: "flex", alignItems: "center", gap: 10}}>
                            <span
                                style={{
                                    fontSize: 12,
                                    color: "var(--ds-text-muted)",
                                    fontVariantNumeric: "tabular-nums",
                                }}
                            >
                                {filteredUnits.length}개 항목
                            </span>
                            <SegmentedControl
                                options={VIEW_MODE_OPTIONS}
                                value={viewMode}
                                onChange={setViewMode}
                                ariaLabel="파일 보기 방식"
                            />
                        </div>
                    </div>

                    {/* App Filter Pills */}
                    <div
                        role="group"
                        aria-label="앱 필터"
                        style={{
                            display: "flex",
                            alignItems: "center",
                            gap: 6,
                            flexWrap: "wrap",
                        }}
                    >
                        {([{kind: "all", label: "전체"}, ...APP_KINDS] as Array<{
                            kind: "all" | HomeAppKind;
                            label: string;
                        }>).map(opt => {
                            const isActive = appFilter === opt.kind;
                            const count = countsByKind[opt.kind];
                            return (
                                <button
                                    key={opt.kind}
                                    type="button"
                                    data-testid={`home-filter-${opt.kind}`}
                                    aria-pressed={isActive}
                                    onClick={() => setAppFilter(opt.kind)}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 5,
                                        height: 26,
                                        padding: "0 10px",
                                        borderRadius: "var(--ds-radius-sm)",
                                        border: `1px solid ${isActive ? "var(--ds-primary)" : "var(--ds-border)"}`,
                                        background: isActive ? "var(--ds-primary)" : "var(--ds-bg-surface)",
                                        color: isActive ? "var(--ds-primary-fg)" : "var(--ds-text-secondary)",
                                        fontFamily: "var(--ds-font-sans)",
                                        fontSize: 12,
                                        fontWeight: isActive ? 600 : 500,
                                        lineHeight: 1,
                                        cursor: "pointer",
                                        transition: "background var(--ds-dur-fast) var(--ds-ease), border-color var(--ds-dur-fast) var(--ds-ease), color var(--ds-dur-fast) var(--ds-ease)",
                                    }}
                                >
                                    <span>{opt.label}</span>
                                    <span
                                        style={{
                                            fontSize: 10.5,
                                            fontFamily: "var(--ds-font-mono)",
                                            fontVariantNumeric: "tabular-nums",
                                            color: isActive ? "var(--ds-primary-fg)" : "var(--ds-text-faint)",
                                            opacity: isActive ? 0.8 : 1,
                                        }}
                                    >
                                        {count}
                                    </span>
                                </button>
                            );
                        })}
                    </div>

                    {/* Subtle Teamspace Filter Row (Company Tier) */}
                    {showTeamspaceFilter && (
                        <div
                            role="group"
                            aria-label="부서 필터"
                            style={{
                                display: "flex",
                                alignItems: "center",
                                gap: 6,
                                flexWrap: "wrap",
                                paddingTop: 2,
                            }}
                        >
                            <span
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    fontSize: 11.5,
                                    color: "var(--ds-text-faint)",
                                    marginRight: 2,
                                }}
                            >
                                <Building2 size={12} />
                                <span>부서</span>
                            </span>
                            <button
                                type="button"
                                data-testid="home-teamspace-all"
                                aria-pressed={effectiveTeamspaceFilter === "all"}
                                onClick={() => setTeamspaceFilter("all")}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    height: 24,
                                    padding: "0 8px",
                                    borderRadius: "var(--ds-radius-xs)",
                                    border: `1px solid ${
                                        effectiveTeamspaceFilter === "all"
                                            ? "var(--ds-border-strong)"
                                            : "transparent"
                                    }`,
                                    background:
                                        effectiveTeamspaceFilter === "all"
                                            ? "var(--ds-bg-subtle)"
                                            : "transparent",
                                    color:
                                        effectiveTeamspaceFilter === "all"
                                            ? "var(--ds-text)"
                                            : "var(--ds-text-muted)",
                                    fontFamily: "var(--ds-font-sans)",
                                    fontSize: 11.5,
                                    fontWeight: effectiveTeamspaceFilter === "all" ? 600 : 500,
                                    cursor: "pointer",
                                }}
                            >
                                전체 부서
                            </button>
                            {profile.teamspaces.map(ts => {
                                const isActive = effectiveTeamspaceFilter === ts.id;
                                return (
                                    <button
                                        key={ts.id}
                                        type="button"
                                        data-testid={`home-teamspace-${ts.id}`}
                                        aria-pressed={isActive}
                                        onClick={() => setTeamspaceFilter(ts.id)}
                                        style={{
                                            display: "inline-flex",
                                            alignItems: "center",
                                            gap: 5,
                                            height: 24,
                                            padding: "0 8px",
                                            borderRadius: "var(--ds-radius-xs)",
                                            border: `1px solid ${
                                                isActive ? "var(--ds-border-strong)" : "transparent"
                                            }`,
                                            background: isActive ? "var(--ds-bg-subtle)" : "transparent",
                                            color: isActive ? "var(--ds-text)" : "var(--ds-text-muted)",
                                            fontFamily: "var(--ds-font-sans)",
                                            fontSize: 11.5,
                                            fontWeight: isActive ? 600 : 500,
                                            cursor: "pointer",
                                        }}
                                    >
                                        <span>{ts.name}</span>
                                    </button>
                                );
                            })}
                        </div>
                    )}

                    {/* 5. Files Content: Empty State / Grid View / List View */}
                    {filteredUnits.length === 0 ? (
                        <div
                            data-testid="workspace-home-empty"
                            style={{
                                display: "flex",
                                flexDirection: "column",
                                alignItems: "center",
                                justifyContent: "center",
                                gap: 12,
                                padding: "44px 24px",
                                borderRadius: 8,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                textAlign: "center",
                            }}
                        >
                            <p
                                style={{
                                    margin: 0,
                                    fontSize: 13,
                                    color: "var(--ds-text-muted)",
                                }}
                            >
                                {hasActiveFilters
                                    ? "검색 또는 필터 조건에 일치하는 파일이 없습니다."
                                    : "표시할 파일이 없습니다."}
                            </p>
                            <Button
                                variant="secondary"
                                size="sm"
                                icon={<RotateCcw size={12} />}
                                onClick={resetFilters}
                                data-testid="workspace-home-reset-filters-btn"
                            >
                                필터 초기화
                            </Button>
                        </div>
                    ) : viewMode === "grid" ? (
                        <div
                            data-testid="workspace-home-grid"
                            style={{
                                display: "grid",
                                gridTemplateColumns: "repeat(auto-fill, minmax(230px, 1fr))",
                                gap: 10,
                            }}
                        >
                            {filteredUnits.map(({meta, appKind}) => {
                                const kindMeta = APP_KIND_MAP[appKind];
                                const isRenaming = renamingId === meta.id;
                                const isHovered = hoveredUnitId === meta.id;
                                const classBadge = classificationBadgeProps(meta.classification);
                                const teamspace = meta.teamspaceId ? teamspaceById.get(meta.teamspaceId) : undefined;

                                return (
                                    <div
                                        key={meta.id}
                                        role="button"
                                        tabIndex={0}
                                        data-testid={`home-unit-card-${meta.id}`}
                                        onClick={() => {
                                            if (!isRenaming) onOpenUnit(appKind, meta.id);
                                        }}
                                        onKeyDown={e => {
                                            if (!isRenaming && (e.key === "Enter" || e.key === " ")) {
                                                e.preventDefault();
                                                onOpenUnit(appKind, meta.id);
                                            }
                                        }}
                                        onMouseEnter={() => setHoveredUnitId(meta.id)}
                                        onMouseLeave={() =>
                                            setHoveredUnitId(prev => (prev === meta.id ? null : prev))
                                        }
                                        style={{
                                            display: "flex",
                                            flexDirection: "column",
                                            justifyContent: "space-between",
                                            background: "var(--ds-bg-surface)",
                                            border: `1px solid ${
                                                isHovered ? "var(--ds-border-strong)" : "var(--ds-border)"
                                            }`,
                                            borderRadius: 8,
                                            padding: 14,
                                            cursor: isRenaming ? "default" : "pointer",
                                            transition: "border-color var(--ds-dur-fast) var(--ds-ease), background var(--ds-dur-fast) var(--ds-ease)",
                                            minWidth: 0,
                                        }}
                                    >
                                        {/* Top Row: Icon + .kind mono tag + optional classification badge + inline actions */}
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 6,
                                                minWidth: 0,
                                            }}
                                        >
                                            <div
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    gap: 6,
                                                    minWidth: 0,
                                                    overflow: "hidden",
                                                }}
                                            >
                                                <span
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        justifyContent: "center",
                                                        width: 24,
                                                        height: 24,
                                                        borderRadius: 6,
                                                        background: "var(--ds-bg-subtle)",
                                                        border: "1px solid var(--ds-border)",
                                                        color: "var(--ds-text)",
                                                        flexShrink: 0,
                                                    }}
                                                >
                                                    <KindIcon kind={appKind} size={13} />
                                                </span>
                                                <span
                                                    style={{
                                                        fontFamily: "var(--ds-font-mono)",
                                                        fontSize: 11,
                                                        color: "var(--ds-text-muted)",
                                                        whiteSpace: "nowrap",
                                                    }}
                                                >
                                                    {kindMeta.ext}
                                                </span>
                                                {classBadge && (
                                                    <Badge tone={classBadge.tone} mono>
                                                        {classBadge.label}
                                                    </Badge>
                                                )}
                                            </div>

                                            <div
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 2,
                                                    flexShrink: 0,
                                                    opacity: isHovered || isRenaming ? 1 : 0.65,
                                                    transition: "opacity var(--ds-dur-fast) var(--ds-ease)",
                                                }}
                                                onClick={e => e.stopPropagation()}
                                            >
                                                <IconButton
                                                    size="xs"
                                                    title="이름 변경"
                                                    aria-label={`${meta.title} 이름 변경`}
                                                    data-testid={`home-unit-rename-${meta.id}`}
                                                    onClick={e => startRename(e, meta)}
                                                >
                                                    <Pencil size={12} />
                                                </IconButton>
                                                <IconButton
                                                    size="xs"
                                                    title="복제"
                                                    aria-label={`${meta.title} 복제`}
                                                    data-testid={`home-unit-duplicate-${meta.id}`}
                                                    onClick={e => handleDuplicate(e, meta.id)}
                                                >
                                                    <Copy size={12} />
                                                </IconButton>
                                                <IconButton
                                                    size="xs"
                                                    title="삭제"
                                                    aria-label={`${meta.title} 삭제`}
                                                    data-testid={`home-unit-delete-${meta.id}`}
                                                    onClick={e => handleDelete(e, meta.id)}
                                                >
                                                    <Trash2 size={12} />
                                                </IconButton>
                                            </div>
                                        </div>

                                        {/* Middle: 1-2 line title or inline rename input */}
                                        <div style={{marginTop: 12, minHeight: 38}}>
                                            {isRenaming ? (
                                                <div
                                                    style={{
                                                        display: "flex",
                                                        alignItems: "center",
                                                        gap: 4,
                                                    }}
                                                    onClick={e => e.stopPropagation()}
                                                >
                                                    <Input
                                                        autoFocus
                                                        value={renameDraft}
                                                        onChange={e => setRenameDraft(e.target.value)}
                                                        onKeyDown={e => {
                                                            if (e.key === "Enter") {
                                                                e.preventDefault();
                                                                commitRename(meta.id);
                                                            } else if (e.key === "Escape") {
                                                                e.preventDefault();
                                                                cancelRename();
                                                            }
                                                        }}
                                                        aria-label="새 파일 제목"
                                                        data-testid={`home-unit-rename-input-${meta.id}`}
                                                        style={{
                                                            flex: 1,
                                                            minWidth: 0,
                                                            height: 28,
                                                            fontSize: 12.5,
                                                        }}
                                                    />
                                                    <IconButton
                                                        size="xs"
                                                        bordered
                                                        title="저장"
                                                        aria-label="이름 저장"
                                                        onClick={e => commitRename(meta.id, e)}
                                                    >
                                                        <Check size={12} />
                                                    </IconButton>
                                                    <IconButton
                                                        size="xs"
                                                        bordered
                                                        title="취소"
                                                        aria-label="이름 변경 취소"
                                                        onClick={e => cancelRename(e)}
                                                    >
                                                        <X size={12} />
                                                    </IconButton>
                                                </div>
                                            ) : (
                                                <div
                                                    style={{
                                                        fontSize: 13.5,
                                                        fontWeight: 600,
                                                        lineHeight: 1.4,
                                                        color: "var(--ds-text)",
                                                        display: "-webkit-box",
                                                        WebkitLineClamp: 2,
                                                        WebkitBoxOrient: "vertical",
                                                        overflow: "hidden",
                                                        wordBreak: "break-word",
                                                    }}
                                                >
                                                    {meta.title}
                                                </div>
                                            )}
                                        </div>

                                        {/* Footer: Teamspace tag + YYYY-MM-DD */}
                                        <div
                                            style={{
                                                marginTop: 12,
                                                paddingTop: 10,
                                                borderTop: "1px solid var(--ds-border-subtle)",
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                            }}
                                        >
                                            <div style={{minWidth: 0, display: "flex", alignItems: "center", gap: 4}}>
                                                {teamspace ? (
                                                    <Badge style={{maxWidth: 130, overflow: "hidden", textOverflow: "ellipsis"}}>
                                                        {teamspace.name}
                                                    </Badge>
                                                ) : (
                                                    <span
                                                        style={{
                                                            fontSize: 11,
                                                            color: "var(--ds-text-faint)",
                                                            whiteSpace: "nowrap",
                                                            overflow: "hidden",
                                                            textOverflow: "ellipsis",
                                                        }}
                                                    >
                                                        {kindMeta.label}
                                                    </span>
                                                )}
                                            </div>

                                            <span
                                                style={{
                                                    fontFamily: "var(--ds-font-mono)",
                                                    fontSize: 11,
                                                    color: "var(--ds-text-faint)",
                                                    fontVariantNumeric: "tabular-nums",
                                                    flexShrink: 0,
                                                }}
                                            >
                                                {formatDateYMD(meta.updatedAt || meta.createdAt)}
                                            </span>
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    ) : (
                        /* List View */
                        <div
                            data-testid="workspace-home-list"
                            style={{
                                background: "var(--ds-bg-surface)",
                                border: "1px solid var(--ds-border)",
                                borderRadius: 8,
                                overflowX: "auto",
                            }}
                        >
                            <table
                                style={{
                                    width: "100%",
                                    borderCollapse: "collapse",
                                    fontSize: 12.5,
                                    textAlign: "left",
                                }}
                            >
                                <thead>
                                    <tr
                                        style={{
                                            borderBottom: "1px solid var(--ds-border)",
                                            background: "var(--ds-bg-subtle)",
                                            color: "var(--ds-text-muted)",
                                            fontSize: 11.5,
                                            fontWeight: 600,
                                        }}
                                    >
                                        <th style={{padding: "9px 14px", fontWeight: 600}}>이름</th>
                                        <th style={{padding: "9px 12px", fontWeight: 600, width: 120}}>앱</th>
                                        {isCompanyGovernance && (
                                            <th style={{padding: "9px 12px", fontWeight: 600, width: 210}}>
                                                부서/등급
                                            </th>
                                        )}
                                        <th style={{padding: "9px 12px", fontWeight: 600, width: 110}}>수정일</th>
                                        <th
                                            style={{
                                                padding: "9px 14px",
                                                fontWeight: 600,
                                                width: 104,
                                                textAlign: "right",
                                            }}
                                        >
                                            작업
                                        </th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {filteredUnits.map(({meta, appKind}, index) => {
                                        const kindMeta = APP_KIND_MAP[appKind];
                                        const isRenaming = renamingId === meta.id;
                                        const isHovered = hoveredUnitId === meta.id;
                                        const teamspace = meta.teamspaceId
                                            ? teamspaceById.get(meta.teamspaceId)
                                            : undefined;
                                        const effectiveClass: UnitClassification =
                                            meta.classification ?? profile.policy.defaultClassification;
                                        const classBadge = classificationBadgeProps(meta.classification);

                                        return (
                                            <tr
                                                key={meta.id}
                                                data-testid={`home-unit-row-${meta.id}`}
                                                onClick={() => {
                                                    if (!isRenaming) onOpenUnit(appKind, meta.id);
                                                }}
                                                onMouseEnter={() => setHoveredUnitId(meta.id)}
                                                onMouseLeave={() =>
                                                    setHoveredUnitId(prev => (prev === meta.id ? null : prev))
                                                }
                                                style={{
                                                    borderTop:
                                                        index === 0 ? "none" : "1px solid var(--ds-border-subtle)",
                                                    background: isHovered
                                                        ? "var(--ds-bg-hover)"
                                                        : "var(--ds-bg-surface)",
                                                    cursor: isRenaming ? "default" : "pointer",
                                                    transition: "background var(--ds-dur-fast) var(--ds-ease)",
                                                }}
                                            >
                                                <td style={{padding: "10px 14px", minWidth: 220}}>
                                                    {isRenaming ? (
                                                        <div
                                                            style={{
                                                                display: "flex",
                                                                alignItems: "center",
                                                                gap: 6,
                                                                maxWidth: 360,
                                                            }}
                                                            onClick={e => e.stopPropagation()}
                                                        >
                                                            <Input
                                                                autoFocus
                                                                value={renameDraft}
                                                                onChange={e => setRenameDraft(e.target.value)}
                                                                onKeyDown={e => {
                                                                    if (e.key === "Enter") {
                                                                        e.preventDefault();
                                                                        commitRename(meta.id);
                                                                    } else if (e.key === "Escape") {
                                                                        e.preventDefault();
                                                                        cancelRename();
                                                                    }
                                                                }}
                                                                aria-label="새 파일 제목"
                                                                data-testid={`home-unit-rename-input-${meta.id}`}
                                                                style={{flex: 1, height: 26, fontSize: 12.5}}
                                                            />
                                                            <IconButton
                                                                size="xs"
                                                                bordered
                                                                title="저장"
                                                                aria-label="이름 저장"
                                                                onClick={e => commitRename(meta.id, e)}
                                                            >
                                                                <Check size={12} />
                                                            </IconButton>
                                                            <IconButton
                                                                size="xs"
                                                                bordered
                                                                title="취소"
                                                                aria-label="이름 변경 취소"
                                                                onClick={e => cancelRename(e)}
                                                            >
                                                                <X size={12} />
                                                            </IconButton>
                                                        </div>
                                                    ) : (
                                                        <div
                                                            style={{
                                                                display: "flex",
                                                                alignItems: "center",
                                                                gap: 8,
                                                                minWidth: 0,
                                                            }}
                                                        >
                                                            <span
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    justifyContent: "center",
                                                                    width: 24,
                                                                    height: 24,
                                                                    borderRadius: 6,
                                                                    background: "var(--ds-bg-subtle)",
                                                                    border: "1px solid var(--ds-border)",
                                                                    color: "var(--ds-text)",
                                                                    flexShrink: 0,
                                                                }}
                                                            >
                                                                <KindIcon kind={appKind} size={13} />
                                                            </span>
                                                            <span
                                                                style={{
                                                                    fontWeight: 600,
                                                                    color: "var(--ds-text)",
                                                                    overflow: "hidden",
                                                                    textOverflow: "ellipsis",
                                                                    whiteSpace: "nowrap",
                                                                }}
                                                            >
                                                                {meta.title}
                                                            </span>
                                                            {!isCompanyGovernance && classBadge && (
                                                                <Badge tone={classBadge.tone} mono>
                                                                    {classBadge.label}
                                                                </Badge>
                                                            )}
                                                        </div>
                                                    )}
                                                </td>

                                                <td style={{padding: "10px 12px", whiteSpace: "nowrap"}}>
                                                    <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                                        <span style={{color: "var(--ds-text-secondary)"}}>
                                                            {kindMeta.label}
                                                        </span>
                                                        <span
                                                            style={{
                                                                fontFamily: "var(--ds-font-mono)",
                                                                fontSize: 11,
                                                                color: "var(--ds-text-faint)",
                                                            }}
                                                        >
                                                            {kindMeta.ext}
                                                        </span>
                                                    </div>
                                                </td>

                                                {isCompanyGovernance && (
                                                    <td style={{padding: "10px 12px", whiteSpace: "nowrap"}}>
                                                        <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                                            {teamspace ? (
                                                                <Badge>{teamspace.name}</Badge>
                                                            ) : (
                                                                <span
                                                                    style={{
                                                                        fontSize: 11.5,
                                                                        color: "var(--ds-text-faint)",
                                                                    }}
                                                                >
                                                                    미지정
                                                                </span>
                                                            )}
                                                            <Badge
                                                                mono
                                                                tone={
                                                                    effectiveClass === "restricted"
                                                                        ? "danger"
                                                                        : effectiveClass === "confidential"
                                                                          ? "warn"
                                                                          : "neutral"
                                                                }
                                                            >
                                                                {classificationFullLabel(effectiveClass)}
                                                            </Badge>
                                                        </div>
                                                    </td>
                                                )}

                                                <td
                                                    style={{
                                                        padding: "10px 12px",
                                                        whiteSpace: "nowrap",
                                                        fontFamily: "var(--ds-font-mono)",
                                                        fontSize: 11.5,
                                                        color: "var(--ds-text-muted)",
                                                        fontVariantNumeric: "tabular-nums",
                                                    }}
                                                >
                                                    {formatDateYMD(meta.updatedAt || meta.createdAt)}
                                                </td>

                                                <td
                                                    style={{padding: "10px 14px", textAlign: "right", whiteSpace: "nowrap"}}
                                                    onClick={e => e.stopPropagation()}
                                                >
                                                    <div style={{display: "inline-flex", alignItems: "center", gap: 2}}>
                                                        <IconButton
                                                            size="xs"
                                                            title="이름 변경"
                                                            aria-label={`${meta.title} 이름 변경`}
                                                            data-testid={`home-unit-rename-${meta.id}`}
                                                            onClick={e => startRename(e, meta)}
                                                        >
                                                            <Pencil size={12} />
                                                        </IconButton>
                                                        <IconButton
                                                            size="xs"
                                                            title="복제"
                                                            aria-label={`${meta.title} 복제`}
                                                            data-testid={`home-unit-duplicate-${meta.id}`}
                                                            onClick={e => handleDuplicate(e, meta.id)}
                                                        >
                                                            <Copy size={12} />
                                                        </IconButton>
                                                        <IconButton
                                                            size="xs"
                                                            title="삭제"
                                                            aria-label={`${meta.title} 삭제`}
                                                            data-testid={`home-unit-delete-${meta.id}`}
                                                            onClick={e => handleDelete(e, meta.id)}
                                                        >
                                                            <Trash2 size={12} />
                                                        </IconButton>
                                                    </div>
                                                </td>
                                            </tr>
                                        );
                                    })}
                                </tbody>
                            </table>
                        </div>
                    )}
                </section>
            </div>
        </div>
    );
}

export default WorkspaceHomeView;
