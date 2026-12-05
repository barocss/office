import {useMemo, useRef, useState} from "react";
import {
    BarChart3,
    Building2,
    CalendarRange,
    Check,
    ClipboardCheck,
    ClipboardList,
    Code2,
    Copy,
    Database,
    Download,
    ExternalLink,
    FileSpreadsheet,
    FileText,
    Film,
    Flag,
    FolderOpen,
    Globe,
    KanbanSquare,
    Layers,
    Network,
    History,
    Link2,
    Pencil,
    Plus,
    Presentation,
    RotateCcw,
    Save,
    Search,
    Trash2,
    Upload,
    Workflow,
    X,
} from "lucide-react";
import type {Workspace} from "@barocss/office-core";
import type {
    OfficeUnitMeta,
    SerializedWorkspaceSnapshot,
    UnitClassification,
    WorkspaceProfile,
} from "@barocss/office-schemas";
import {exportWorkspaceSnapshot, importWorkspaceSnapshot} from "@barocss/office-sdk";
import type {WorkspaceCheckpoint} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";
import {Badge, Button, IconButton, Input, SegmentedControl, Select} from "../ui/index.tsx";
import type {BadgeTone, SelectOption} from "../ui/index.tsx";

export type WorkspaceAppKind = "doc" | "sheet" | "slide" | "board" | "form" | "database" | "notebook" | "spec" | "workflow" | "flags" | "api" | "timeline" | "diagram" | "dashboard" | "design" | "issue" | "schedule";

const CHECKPOINT_STORAGE_KEY = "barocss_office_checkpoints_v1";

function loadCheckpoints(): WorkspaceCheckpoint[] {
    if (typeof window === "undefined") return [];
    try {
        const raw = window.localStorage.getItem(CHECKPOINT_STORAGE_KEY);
        if (!raw) return [];
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) ? (parsed as WorkspaceCheckpoint[]) : [];
    } catch {
        return [];
    }
}

function saveCheckpoints(items: WorkspaceCheckpoint[]): void {
    if (typeof window === "undefined") return;
    try {
        window.localStorage.setItem(CHECKPOINT_STORAGE_KEY, JSON.stringify(items.slice(0, 15)));
    } catch {
        // Ignore storage quota errors
    }
}

export interface WorkspaceFilesModalProps {
    workspace?: Workspace;
    units: OfficeUnitMeta[];
    activeUnitId: string;
    classifyUnit: (meta: OfficeUnitMeta) => WorkspaceAppKind;
    hrefForUnit: (kind: WorkspaceAppKind, unitId: string) => string;
    onOpenUnit: (kind: WorkspaceAppKind, unitId: string) => void;
    onCreateUnit: (kind: WorkspaceAppKind, title: string) => void;
    onRenameUnit: (unitId: string, nextTitle: string) => void;
    onDuplicateUnit: (kind: WorkspaceAppKind, unitId: string) => void;
    onDeleteUnit: (unitId: string) => void;
    onWorkspaceRestored?: (notice: string) => void;
    profile?: WorkspaceProfile | null;
    onChangeUnitTeamspace?: (unitId: string, teamspaceId: string | null) => void;
    onChangeUnitClassification?: (unitId: string, classification: UnitClassification) => void;
    onClose: () => void;
}

const CLASSIFICATION_OPTIONS: Array<SelectOption<UnitClassification>> = [
    {value: "public", label: "Public"},
    {value: "internal", label: "Internal"},
    {value: "confidential", label: "Confidential"},
    {value: "restricted", label: "Restricted"},
];

function classificationTone(classification: UnitClassification): BadgeTone {
    if (classification === "restricted") return "danger";
    if (classification === "confidential") return "warn";
    return "neutral";
}

function classificationLabel(classification: UnitClassification): string {
    if (classification === "restricted") return "Restricted";
    if (classification === "confidential") return "Confidential";
    if (classification === "internal") return "Internal";
    return "Public";
}

const KIND_META: Record<WorkspaceAppKind, {labelKo: string; labelEn: string; color: string; ext: string}> = {
    doc: {labelKo: "Docs", labelEn: "Docs", color: "#2563eb", ext: ".doc"},
    sheet: {labelKo: "Sheets", labelEn: "Sheets", color: "#059669", ext: ".sheet"},
    slide: {labelKo: "Slides", labelEn: "Slides", color: "#ea580c", ext: ".slide"},
    board: {labelKo: "Boards", labelEn: "Boards", color: "#7c3aed", ext: ".board"},
    form: {labelKo: "Forms", labelEn: "Forms", color: "#09090b", ext: ".form"},
    database: {labelKo: "Database", labelEn: "Database", color: "#0284c7", ext: ".db"},
    notebook: {labelKo: "Notebook", labelEn: "Notebook", color: "#0f766e", ext: ".nb"},
    spec: {labelKo: "Specs", labelEn: "Specs", color: "#18181b", ext: ".spec"},
    workflow: {labelKo: "Workflow", labelEn: "Workflow", color: "#4f46e5", ext: ".wf"},
    flags: {labelKo: "Flags", labelEn: "Flags", color: "#059669", ext: ".flags"},
    api: {labelKo: "API Spec", labelEn: "API Spec", color: "#0369a1", ext: ".api"},
    timeline: {labelKo: "Timeline", labelEn: "Timeline", color: "#be185d", ext: ".tl"},
    diagram: {labelKo: "Diagram", labelEn: "Diagram", color: "#6d28d9", ext: ".diag"},
    dashboard: {labelKo: "Dashboard", labelEn: "Dashboard", color: "#0f766e", ext: ".dash"},
    design: {labelKo: "Design", labelEn: "Design", color: "#db2777", ext: ".des"},
    issue: {labelKo: "Issues", labelEn: "Issues", color: "#d97706", ext: ".iss"},
    schedule: {labelKo: "Schedule", labelEn: "Schedule", color: "#2563eb", ext: ".sch"},
};

function KindIcon({kind, size = 14}: {kind: WorkspaceAppKind; size?: number}) {
    if (kind === "doc") return <FileText size={size} />;
    if (kind === "sheet") return <FileSpreadsheet size={size} />;
    if (kind === "slide") return <Presentation size={size} />;
    if (kind === "board" || kind === "workflow") return <Workflow size={size} />;
    if (kind === "database") return <Database size={size} />;
    if (kind === "notebook") return <Code2 size={size} />;
    if (kind === "spec") return <ClipboardCheck size={size} />;
    if (kind === "flags") return <Flag size={size} />;
    if (kind === "api") return <Globe size={size} />;
    if (kind === "timeline") return <Film size={size} />;
    if (kind === "diagram") return <Network size={size} />;
    if (kind === "dashboard") return <BarChart3 size={size} />;
    if (kind === "design") return <Layers size={size} />;
    if (kind === "issue") return <KanbanSquare size={size} />;
    if (kind === "schedule") return <CalendarRange size={size} />;
    return <ClipboardList size={size} />;
}

export default function WorkspaceFilesModal({
    workspace,
    units,
    activeUnitId,
    classifyUnit,
    hrefForUnit,
    onOpenUnit,
    onCreateUnit,
    onRenameUnit,
    onDuplicateUnit,
    onDeleteUnit,
    onWorkspaceRestored,
    profile,
    onChangeUnitTeamspace,
    onChangeUnitClassification,
    onClose,
}: WorkspaceFilesModalProps) {
    const {locale, t} = useLocale();
    const [tab, setTab] = useState<"files" | "snapshots">("files");
    const [filter, setFilter] = useState<"all" | WorkspaceAppKind>("all");
    const [teamspaceFilter, setTeamspaceFilter] = useState<string>("all");
    const [query, setQuery] = useState("");
    const [newKind, setNewKind] = useState<WorkspaceAppKind>("doc");
    const [newTitle, setNewTitle] = useState("");
    const [renamingId, setRenamingId] = useState<string | null>(null);
    const [renameDraft, setRenameDraft] = useState("");
    const [checkpoints, setCheckpoints] = useState<WorkspaceCheckpoint[]>(() => loadCheckpoints());
    const [checkpointLabel, setCheckpointLabel] = useState("");
    const [statusMsg, setStatusMsg] = useState("");
    const [copiedViewLink, setCopiedViewLink] = useState(false);
    const importRef = useRef<HTMLInputElement | null>(null);

    const teamspaces = profile?.teamspaces ?? [];
    const showGovernance = profile?.tier === "company" || teamspaces.length > 0;
    const defaultClassification: UnitClassification = profile?.policy.defaultClassification ?? "internal";

    const teamspaceById = useMemo(() => {
        const map = new Map<string, (typeof teamspaces)[number]>();
        for (const ts of teamspaces) map.set(ts.id, ts);
        return map;
    }, [teamspaces]);

    const teamspaceOptions = useMemo<Array<SelectOption<string>>>(
        () => [
            {value: "", label: t("부서 미지정", "Unassigned")},
            ...teamspaces.map(ts => ({value: ts.id, label: `${ts.key} · ${ts.name}`})),
        ],
        [teamspaces, t],
    );

    const enriched = useMemo(
        () =>
            units.map(meta => ({
                meta,
                appKind: classifyUnit(meta),
            })),
        [units, classifyUnit],
    );

    const visible = useMemo(() => {
        const q = query.trim().toLowerCase();
        return enriched.filter(item => {
            if (filter !== "all" && item.appKind !== filter) return false;
            if (showGovernance && teamspaceFilter !== "all") {
                if (teamspaceFilter === "unassigned") {
                    if (item.meta.teamspaceId) return false;
                } else if (item.meta.teamspaceId !== teamspaceFilter) {
                    return false;
                }
            }
            if (!q) return true;
            const ts = item.meta.teamspaceId ? teamspaceById.get(item.meta.teamspaceId) : undefined;
            const cls = item.meta.classification ?? defaultClassification;
            return `${item.meta.title} ${item.meta.id} ${item.appKind} ${ts?.name ?? ""} ${ts?.key ?? ""} ${cls}`
                .toLowerCase()
                .includes(q);
        });
    }, [enriched, filter, showGovernance, teamspaceFilter, query, teamspaceById, defaultClassification]);

    const handleCreate = (e: React.FormEvent) => {
        e.preventDefault();
        const fallback =
            newKind === "doc"
                ? t("새 문서", "Untitled Doc")
                : newKind === "sheet"
                  ? t("새 시트", "Untitled Sheet")
                  : newKind === "slide"
                    ? t("새 슬라이드", "Untitled Deck")
                    : newKind === "board"
                      ? t("새 화이트보드", "Untitled Board")
                      : newKind === "database"
                        ? t("새 데이터베이스", "Untitled Database")
                        : newKind === "notebook"
                          ? t("새 노트북", "Untitled Notebook")
                          : newKind === "spec"
                            ? t("새 기획서 (PRD)", "Untitled Spec")
                            : t("새 입력 폼", "Untitled Form");
        onCreateUnit(newKind, newTitle.trim() || fallback);
        setNewTitle("");
    };

    const handleExportJson = () => {
        if (!workspace) return;
        const snapshot = exportWorkspaceSnapshot(workspace);
        const blob = new Blob([`${JSON.stringify(snapshot, null, 2)}\n`], {type: "application/json;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = "barocss-workspace.json";
        a.click();
        URL.revokeObjectURL(url);
        setStatusMsg(
            t(
                `workspace.json 내보내기 완료 (${snapshot.units.length}개 유닛 · CLI/MCP 호환)`,
                `Exported workspace.json (${snapshot.units.length} units · CLI/MCP compatible)`,
            ),
        );
    };

    const handleImportFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file || !workspace) return;
        const reader = new FileReader();
        reader.onload = () => {
            try {
                const parsed = JSON.parse(String(reader.result ?? "{}")) as SerializedWorkspaceSnapshot;
                if (!parsed || !Array.isArray(parsed.units)) {
                    throw new Error(t("유효한 workspace.json 형식이 아닙니다.", "Invalid workspace.json format."));
                }
                const res = importWorkspaceSnapshot(workspace, parsed, {replace: true});
                const msg = t(
                    `${res.importedUnits}개 유닛 복원 완료${res.migrated ? " (자동 스키마 마이그레이션 적용)" : ""}`,
                    `Imported ${res.importedUnits} units${res.migrated ? " (auto-migrated schema)" : ""}`,
                );
                setStatusMsg(msg);
                onWorkspaceRestored?.(msg);
            } catch (err) {
                setStatusMsg(err instanceof Error ? err.message : String(err));
            }
        };
        reader.readAsText(file, "utf-8");
        e.target.value = "";
    };

    const handleSaveCheckpoint = (e: React.FormEvent) => {
        e.preventDefault();
        if (!workspace) return;
        const snapshot = exportWorkspaceSnapshot(workspace);
        const item: WorkspaceCheckpoint = {
            id: `cp-${Date.now().toString(36)}`,
            label: checkpointLabel.trim() || t(`체크포인트 #${checkpoints.length + 1}`, `Checkpoint #${checkpoints.length + 1}`),
            createdAt: new Date().toLocaleString(locale === "en" ? "en-US" : "ko-KR", {hour12: false}),
            unitCount: snapshot.units.length,
            snapshot,
        };
        const next = [item, ...checkpoints].slice(0, 15);
        setCheckpoints(next);
        saveCheckpoints(next);
        setCheckpointLabel("");
        setStatusMsg(t(`체크포인트 저장됨: ${item.label}`, `Saved checkpoint: ${item.label}`));
    };

    const handleRestoreCheckpoint = (cp: WorkspaceCheckpoint) => {
        if (!workspace) return;
        const res = importWorkspaceSnapshot(workspace, cp.snapshot, {replace: true});
        const msg = t(`체크포인트 복원됨: ${cp.label} (${res.importedUnits}개 유닛)`, `Restored checkpoint: ${cp.label} (${res.importedUnits} units)`);
        setStatusMsg(msg);
        onWorkspaceRestored?.(msg);
    };

    const handleDeleteCheckpoint = (id: string) => {
        const next = checkpoints.filter(c => c.id !== id);
        setCheckpoints(next);
        saveCheckpoints(next);
    };

    const handleCopyReadOnlyLink = () => {
        if (typeof window === "undefined") return;
        const url = new URL(window.location.href);
        url.searchParams.set("access", "view");
        navigator.clipboard?.writeText(url.toString()).catch(() => {});
        setCopiedViewLink(true);
        setTimeout(() => setCopiedViewLink(false), 1800);
    };

    return (
        <div className="files-modal-backdrop" onClick={onClose}>
            <div
                className="files-modal"
                onClick={e => e.stopPropagation()}
                role="dialog"
                aria-label={t("워크스페이스 파일 관리", "Workspace Files")}
                style={{
                    maxWidth: showGovernance ? 840 : undefined,
                    background: "var(--ds-bg-surface)",
                    border: "1px solid var(--ds-border)",
                    borderRadius: "var(--ds-radius-lg)",
                    boxShadow: "var(--ds-shadow-modal)",
                    color: "var(--ds-text)",
                }}
            >
                <div
                    className="files-modal-head"
                    style={{
                        background: "var(--ds-bg-surface)",
                        borderBottom: "1px solid var(--ds-border)",
                        color: "var(--ds-text)",
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                        <FolderOpen size={16} style={{color: "var(--ds-text)"}} />
                        <strong style={{color: "var(--ds-text)"}}>{t("워크스페이스 파일 매니저", "Workspace Files")}</strong>
                        <Badge mono>{units.length} units</Badge>
                    </div>
                    <div style={{display: "flex", alignItems: "center", gap: 6}}>
                        <Button
                            variant="secondary"
                            size="xs"
                            icon={copiedViewLink ? <Check size={12} /> : <Link2 size={12} />}
                            onClick={handleCopyReadOnlyLink}
                            title={t("읽기 전용 공유 링크 복사 (?access=view)", "Copy read-only share link (?access=view)")}
                        >
                            {copiedViewLink ? t("복사됨", "Copied") : t("읽기 전용 링크", "View-Only Link")}
                        </Button>
                        <IconButton size="xs" onClick={onClose} aria-label="Close">
                            <X size={14} />
                        </IconButton>
                    </div>
                </div>

                {/* Primary Modal Tabs: Files | Snapshots & Backup */}
                <div
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        padding: "8px 14px",
                        borderBottom: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-canvas)",
                        gap: 8,
                        flexWrap: "wrap",
                    }}
                >
                    <SegmentedControl
                        value={tab}
                        onChange={setTab}
                        ariaLabel={t("파일 매니저 탭", "File manager tabs")}
                        options={[
                            {
                                value: "files",
                                label: t("파일 목록", "Files"),
                                badge: units.length,
                            },
                            {
                                value: "snapshots",
                                label: t("스냅샷 · JSON 백업", "Snapshots & JSON"),
                                icon: <History size={11} />,
                                badge: checkpoints.length,
                            },
                        ]}
                    />
                    {workspace && (
                        <div style={{display: "flex", alignItems: "center", gap: 6}}>
                            <input ref={importRef} type="file" accept=".json,application/json" style={{display: "none"}} onChange={handleImportFile} />
                            <Button variant="secondary" size="xs" icon={<Download size={12} />} onClick={handleExportJson}>
                                Export .json
                            </Button>
                            <Button variant="secondary" size="xs" icon={<Upload size={12} />} onClick={() => importRef.current?.click()}>
                                Import .json
                            </Button>
                        </div>
                    )}
                </div>

                {statusMsg && (
                    <div
                        style={{
                            padding: "7px 14px",
                            fontSize: 12,
                            background: "var(--ds-bg-subtle)",
                            borderBottom: "1px solid var(--ds-border)",
                            color: "var(--ds-text)",
                        }}
                    >
                        {statusMsg}
                    </div>
                )}

                {tab === "files" ? (
                    <>
                        {/* Quick Create New File Bar */}
                        <form
                            className="files-create-bar"
                            onSubmit={handleCreate}
                            style={{
                                background: "var(--ds-bg-canvas)",
                                borderBottom: "1px solid var(--ds-border)",
                            }}
                        >
                            <Select
                                value={newKind}
                                onChange={setNewKind}
                                ariaLabel={t("새 파일 종류", "New file type")}
                                options={(["doc", "sheet", "slide", "board", "form", "database", "notebook", "spec", "workflow", "flags", "api", "timeline", "diagram", "dashboard", "design", "issue", "schedule"] as WorkspaceAppKind[]).map(k => ({
                                    value: k,
                                    label: locale === "en" ? KIND_META[k].labelEn : KIND_META[k].labelKo,
                                }))}
                            />
                            <Input
                                style={{flex: 1, height: 28}}
                                value={newTitle}
                                onChange={e => setNewTitle(e.target.value)}
                                placeholder={t("새 파일 이름 입력 후 Enter...", "Enter new file title...")}
                            />
                            <Button type="submit" variant="primary" size="sm" icon={<Plus size={13} />}>
                                {t("새로 만들기", "Create")}
                            </Button>
                        </form>

                        {/* Teamspace Filter Bar (Company / Teamspaces active) */}
                        {showGovernance && (
                            <div
                                data-testid="files-teamspace-filter"
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    gap: 6,
                                    padding: "7px 14px",
                                    background: "var(--ds-bg-canvas)",
                                    borderBottom: "1px solid var(--ds-border)",
                                    flexWrap: "wrap",
                                }}
                            >
                                <span
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 4,
                                        fontSize: 11,
                                        fontWeight: 600,
                                        color: "var(--ds-text-muted)",
                                        marginRight: 2,
                                    }}
                                >
                                    <Building2 size={12} />
                                    {t("부서 필터", "Teamspace")}
                                </span>
                                <Button
                                    variant={teamspaceFilter === "all" ? "primary" : "ghost"}
                                    size="xs"
                                    onClick={() => setTeamspaceFilter("all")}
                                >
                                    {t("전체 부서", "All Teamspaces")} ({units.length})
                                </Button>
                                {teamspaces.map(ts => {
                                    const cnt = units.filter(u => u.teamspaceId === ts.id).length;
                                    return (
                                        <Button
                                            key={ts.id}
                                            variant={teamspaceFilter === ts.id ? "primary" : "ghost"}
                                            size="xs"
                                            onClick={() => setTeamspaceFilter(ts.id)}
                                        >
                                            {ts.name} ({cnt})
                                        </Button>
                                    );
                                })}
                                {units.some(u => !u.teamspaceId) && (
                                    <Button
                                        variant={teamspaceFilter === "unassigned" ? "primary" : "ghost"}
                                        size="xs"
                                        onClick={() => setTeamspaceFilter("unassigned")}
                                    >
                                        {t("미지정", "Unassigned")} ({units.filter(u => !u.teamspaceId).length})
                                    </Button>
                                )}
                            </div>
                        )}

                        {/* Filter + Search Bar */}
                        <div
                            className="files-filter-bar"
                            style={{
                                background: "var(--ds-bg-surface)",
                                borderBottom: "1px solid var(--ds-border-subtle)",
                            }}
                        >
                            <div className="files-filter-pills" role="tablist">
                                <Button
                                    role="tab"
                                    aria-selected={filter === "all"}
                                    variant={filter === "all" ? "primary" : "ghost"}
                                    size="xs"
                                    onClick={() => setFilter("all")}
                                >
                                    {t("전체", "All")} ({units.length})
                                </Button>
                                {(["doc", "sheet", "slide", "board", "form", "database", "notebook", "spec", "workflow", "flags", "api", "timeline", "diagram", "dashboard", "design", "issue", "schedule"] as WorkspaceAppKind[]).map(k => {
                                    const cnt = enriched.filter(i => i.appKind === k).length;
                                    return (
                                        <Button
                                            key={k}
                                            role="tab"
                                            aria-selected={filter === k}
                                            variant={filter === k ? "primary" : "ghost"}
                                            size="xs"
                                            onClick={() => setFilter(k)}
                                        >
                                            {KIND_META[k].labelEn} ({cnt})
                                        </Button>
                                    );
                                })}
                            </div>
                            <div
                                className="files-search-wrap"
                                style={{
                                    border: "1px solid var(--ds-border)",
                                    borderRadius: "var(--ds-radius-sm)",
                                    background: "var(--ds-bg-canvas)",
                                }}
                            >
                                <Search size={13} style={{color: "var(--ds-text-muted)"}} />
                                <input
                                    type="search"
                                    value={query}
                                    onChange={e => setQuery(e.target.value)}
                                    placeholder={t("파일 검색...", "Search files...")}
                                    style={{color: "var(--ds-text)"}}
                                />
                            </div>
                        </div>

                        {/* Unit List */}
                        <div className="files-list" style={{background: "var(--ds-bg-surface)"}}>
                            {visible.length === 0 ? (
                                <div className="docs-search-empty" style={{color: "var(--ds-text-muted)"}}>
                                    {t("조건에 맞는 파일이 없습니다.", "No matching files.")}
                                </div>
                            ) : (
                                visible.map(({meta, appKind}) => {
                                    const info = KIND_META[appKind];
                                    const isCurrent = meta.id === activeUnitId;
                                    const isRenaming = renamingId === meta.id;
                                    const unitClassification: UnitClassification =
                                        meta.classification ?? defaultClassification;
                                    const unitTeamspace = meta.teamspaceId
                                        ? teamspaceById.get(meta.teamspaceId)
                                        : undefined;
                                    return (
                                        <div
                                            key={meta.id}
                                            className={`files-row ${isCurrent ? "current" : ""}`}
                                            style={{
                                                background: isCurrent ? "var(--ds-bg-subtle)" : "transparent",
                                                borderColor: isCurrent ? "var(--ds-border-strong)" : "transparent",
                                            }}
                                        >
                                            <span className="app-badge" style={{background: info.color, flexShrink: 0}}>
                                                <KindIcon kind={appKind} size={13} />
                                            </span>

                                            {isRenaming ? (
                                                <form
                                                    className="files-rename-form"
                                                    onSubmit={e => {
                                                        e.preventDefault();
                                                        if (renameDraft.trim()) onRenameUnit(meta.id, renameDraft.trim());
                                                        setRenamingId(null);
                                                    }}
                                                >
                                                    <Input
                                                        autoFocus
                                                        style={{flex: 1, height: 26, fontSize: 12.5}}
                                                        value={renameDraft}
                                                        onChange={e => setRenameDraft(e.target.value)}
                                                        onKeyDown={e => {
                                                            if (e.key === "Escape") setRenamingId(null);
                                                        }}
                                                    />
                                                    <IconButton type="submit" size="xs" bordered title={t("저장", "Save")}>
                                                        <Check size={13} />
                                                    </IconButton>
                                                </form>
                                            ) : (
                                                <button
                                                    type="button"
                                                    className="files-row-main"
                                                    onClick={() => {
                                                        onOpenUnit(appKind, meta.id);
                                                        onClose();
                                                    }}
                                                >
                                                    <div className="files-row-title" style={{color: "var(--ds-text)"}}>
                                                        <strong style={{color: "var(--ds-text)"}}>{meta.title}</strong>
                                                        {isCurrent && (
                                                            <Badge tone="dark" style={{height: 18, padding: "0 6px", fontSize: 10}}>
                                                                {t("열림", "Open")}
                                                            </Badge>
                                                        )}
                                                        {showGovernance && (
                                                            <Badge
                                                                tone={classificationTone(unitClassification)}
                                                                style={{height: 18, padding: "0 6px", fontSize: 10}}
                                                            >
                                                                {classificationLabel(unitClassification)}
                                                            </Badge>
                                                        )}
                                                        {showGovernance && unitTeamspace && (
                                                            <Badge
                                                                mono
                                                                style={{height: 18, padding: "0 6px", fontSize: 10}}
                                                            >
                                                                {unitTeamspace.key}
                                                            </Badge>
                                                        )}
                                                    </div>
                                                    <div className="files-row-meta" style={{color: "var(--ds-text-muted)"}}>
                                                        <code>{meta.id}</code>
                                                        <span>·</span>
                                                        <span>{info.ext}</span>
                                                    </div>
                                                </button>
                                            )}

                                            {showGovernance && !isRenaming && (
                                                <div
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 4,
                                                        flexShrink: 0,
                                                    }}
                                                    onClick={e => e.stopPropagation()}
                                                >
                                                    {onChangeUnitTeamspace && teamspaces.length > 0 && (
                                                        <Select
                                                            value={meta.teamspaceId ?? ""}
                                                            onChange={nextTs =>
                                                                onChangeUnitTeamspace(meta.id, nextTs || null)
                                                            }
                                                            options={teamspaceOptions}
                                                            ariaLabel={t("부서 지정", "Assign teamspace")}
                                                            testId={`unit-teamspace-select-${meta.id}`}
                                                            style={{maxWidth: 112}}
                                                        />
                                                    )}
                                                    {onChangeUnitClassification && (
                                                        <Select
                                                            value={unitClassification}
                                                            onChange={nextCls =>
                                                                onChangeUnitClassification(meta.id, nextCls)
                                                            }
                                                            options={CLASSIFICATION_OPTIONS}
                                                            ariaLabel={t("기밀 등급", "Classification")}
                                                            testId={`unit-classification-select-${meta.id}`}
                                                            style={{maxWidth: 108}}
                                                        />
                                                    )}
                                                </div>
                                            )}

                                            <div className="files-row-actions">
                                                <IconButton
                                                    size="xs"
                                                    title={t("이름 변경", "Rename")}
                                                    onClick={() => {
                                                        setRenamingId(meta.id);
                                                        setRenameDraft(meta.title);
                                                    }}
                                                >
                                                    <Pencil size={13} />
                                                </IconButton>
                                                <IconButton
                                                    size="xs"
                                                    title={t("복제", "Duplicate")}
                                                    onClick={() => onDuplicateUnit(appKind, meta.id)}
                                                >
                                                    <Copy size={13} />
                                                </IconButton>
                                                <a
                                                    href={hrefForUnit(appKind, meta.id)}
                                                    target="_blank"
                                                    rel="noreferrer"
                                                    className="ds-icon-btn ds-icon-btn-xs"
                                                    title={t("새 탭에서 열기", "Open in new tab")}
                                                >
                                                    <ExternalLink size={13} />
                                                </a>
                                                <IconButton
                                                    size="xs"
                                                    disabled={units.length <= 1}
                                                    title={t("삭제", "Delete")}
                                                    style={{color: units.length <= 1 ? undefined : "var(--ds-danger)"}}
                                                    onClick={() => onDeleteUnit(meta.id)}
                                                >
                                                    <Trash2 size={13} />
                                                </IconButton>
                                            </div>
                                        </div>
                                    );
                                })
                            )}
                        </div>
                    </>
                ) : (
                    <>
                        {/* Save Checkpoint Bar */}
                        <form
                            className="files-create-bar"
                            onSubmit={handleSaveCheckpoint}
                            style={{
                                background: "var(--ds-bg-canvas)",
                                borderBottom: "1px solid var(--ds-border)",
                            }}
                        >
                            <Input
                                style={{flex: 1}}
                                value={checkpointLabel}
                                onChange={e => setCheckpointLabel(e.target.value)}
                                placeholder={t("체크포인트 이름 (예: Q4 실적 확정 전)...", "Checkpoint label (e.g. Before Q4 actuals)...")}
                            />
                            <Button type="submit" variant="primary" size="md" icon={<Save size={13} />}>
                                {t("체크포인트 저장", "Save Snapshot")}
                            </Button>
                        </form>

                        <div
                            style={{
                                padding: "8px 14px",
                                fontSize: 12,
                                color: "var(--ds-text-secondary)",
                                background: "var(--ds-bg-surface)",
                                borderBottom: "1px solid var(--ds-border-subtle)",
                            }}
                        >
                            {t(
                                "Export .json으로 내보낸 파일은 그대로 `npx @barocss/office-sdk mcp --file ./barocss-workspace.json`에서 Claude·Codex와 연동할 수 있습니다.",
                                "Files exported via Export .json open directly in Claude/Codex with `npx @barocss/office-sdk mcp --file ./barocss-workspace.json`.",
                            )}
                        </div>

                        <div className="files-list" style={{background: "var(--ds-bg-surface)"}}>
                            {checkpoints.length === 0 ? (
                                <div className="docs-search-empty" style={{color: "var(--ds-text-muted)"}}>
                                    {t("저장된 체크포인트가 없습니다. 상단에서 현재 워크스페이스 상태를 스냅샷으로 저장해 보세요.", "No saved checkpoints yet. Save one above for instant time-travel restore.")}
                                </div>
                            ) : (
                                checkpoints.map(cp => (
                                    <div key={cp.id} className="files-row">
                                        <span className="app-badge" style={{background: "var(--ds-primary)", color: "var(--ds-primary-fg)", flexShrink: 0}}>
                                            <History size={13} />
                                        </span>
                                        <div className="files-row-main" style={{cursor: "default"}}>
                                            <div className="files-row-title" style={{color: "var(--ds-text)"}}>
                                                <strong style={{color: "var(--ds-text)"}}>{cp.label}</strong>
                                                <Badge mono>{cp.unitCount} units</Badge>
                                            </div>
                                            <div className="files-row-meta" style={{color: "var(--ds-text-muted)"}}>
                                                <span>{cp.createdAt}</span>
                                                <span>·</span>
                                                <code>v{cp.snapshot.version}</code>
                                            </div>
                                        </div>
                                        <div className="files-row-actions">
                                            <Button
                                                variant="secondary"
                                                size="xs"
                                                icon={<RotateCcw size={12} />}
                                                onClick={() => handleRestoreCheckpoint(cp)}
                                            >
                                                {t("복원", "Restore")}
                                            </Button>
                                            <IconButton
                                                size="xs"
                                                title={t("삭제", "Delete")}
                                                style={{color: "var(--ds-danger)"}}
                                                onClick={() => handleDeleteCheckpoint(cp.id)}
                                            >
                                                <Trash2 size={13} />
                                            </IconButton>
                                        </div>
                                    </div>
                                ))
                            )}
                        </div>
                    </>
                )}
            </div>
        </div>
    );
}
