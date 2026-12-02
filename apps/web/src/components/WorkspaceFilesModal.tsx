import {useMemo, useRef, useState} from "react";
import {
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
    FolderOpen,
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
import type {OfficeUnitMeta, SerializedWorkspaceSnapshot} from "@barocss/office-schemas";
import {exportWorkspaceSnapshot, importWorkspaceSnapshot} from "@barocss/office-sdk";
import type {WorkspaceCheckpoint} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";

export type WorkspaceAppKind = "doc" | "sheet" | "slide" | "board" | "form" | "database" | "notebook" | "spec";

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

interface WorkspaceFilesModalProps {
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
    onClose: () => void;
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
};

function KindIcon({kind, size = 14}: {kind: WorkspaceAppKind; size?: number}) {
    if (kind === "doc") return <FileText size={size} />;
    if (kind === "sheet") return <FileSpreadsheet size={size} />;
    if (kind === "slide") return <Presentation size={size} />;
    if (kind === "board") return <Workflow size={size} />;
    if (kind === "database") return <Database size={size} />;
    if (kind === "notebook") return <Code2 size={size} />;
    if (kind === "spec") return <ClipboardCheck size={size} />;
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
    onClose,
}: WorkspaceFilesModalProps) {
    const {locale, t} = useLocale();
    const [tab, setTab] = useState<"files" | "snapshots">("files");
    const [filter, setFilter] = useState<"all" | WorkspaceAppKind>("all");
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
            if (!q) return true;
            return `${item.meta.title} ${item.meta.id} ${item.appKind}`.toLowerCase().includes(q);
        });
    }, [enriched, filter, query]);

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
            <div className="files-modal" onClick={e => e.stopPropagation()} role="dialog" aria-label={t("워크스페이스 파일 관리", "Workspace Files")}>
                <div className="files-modal-head">
                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                        <FolderOpen size={16} color="#09090b" />
                        <strong>{t("워크스페이스 파일 매니저", "Workspace Files")}</strong>
                        <span className="docs-spec-meta">{units.length} units</span>
                    </div>
                    <div style={{display: "flex", alignItems: "center", gap: 6}}>
                        <button
                            type="button"
                            className="form-open-sheet-btn"
                            style={{height: 26, fontSize: 11.5}}
                            onClick={handleCopyReadOnlyLink}
                            title={t("읽기 전용 공유 링크 복사 (?access=view)", "Copy read-only share link (?access=view)")}
                        >
                            {copiedViewLink ? <Check size={12} /> : <Link2 size={12} />}
                            <span>{copiedViewLink ? t("복사됨", "Copied") : t("읽기 전용 링크", "View-Only Link")}</span>
                        </button>
                        <button type="button" className="docs-search-close" onClick={onClose} aria-label="Close">
                            <X size={14} />
                        </button>
                    </div>
                </div>

                {/* Primary Modal Tabs: Files | Snapshots & Backup */}
                <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", padding: "8px 14px", borderBottom: "1px solid #e4e4e7", background: "#fafafa", gap: 8}}>
                    <div className="files-filter-pills" role="tablist">
                        <button
                            type="button"
                            role="tab"
                            aria-selected={tab === "files"}
                            className={`files-filter-pill ${tab === "files" ? "active" : ""}`}
                            onClick={() => setTab("files")}
                        >
                            {t("파일 목록", "Files")} ({units.length})
                        </button>
                        <button
                            type="button"
                            role="tab"
                            aria-selected={tab === "snapshots"}
                            className={`files-filter-pill ${tab === "snapshots" ? "active" : ""}`}
                            onClick={() => setTab("snapshots")}
                        >
                            <History size={11} style={{marginRight: 4, verticalAlign: "-1px"}} />
                            {t("스냅샷 · JSON 백업", "Snapshots & JSON")} ({checkpoints.length})
                        </button>
                    </div>
                    {workspace && (
                        <div style={{display: "flex", alignItems: "center", gap: 6}}>
                            <input ref={importRef} type="file" accept=".json,application/json" style={{display: "none"}} onChange={handleImportFile} />
                            <button type="button" className="form-open-sheet-btn" style={{height: 26, fontSize: 11.5}} onClick={handleExportJson}>
                                <Download size={12} />
                                <span>Export .json</span>
                            </button>
                            <button type="button" className="form-open-sheet-btn" style={{height: 26, fontSize: 11.5}} onClick={() => importRef.current?.click()}>
                                <Upload size={12} />
                                <span>Import .json</span>
                            </button>
                        </div>
                    )}
                </div>

                {statusMsg && (
                    <div style={{padding: "7px 14px", fontSize: 12, background: "#f4f4f5", borderBottom: "1px solid #e4e4e7", color: "#18181b"}}>
                        {statusMsg}
                    </div>
                )}

                {tab === "files" ? (
                    <>
                        {/* Quick Create New File Bar */}
                        <form className="files-create-bar" onSubmit={handleCreate}>
                            <select
                                className="files-kind-select"
                                value={newKind}
                                onChange={e => setNewKind(e.target.value as WorkspaceAppKind)}
                                aria-label={t("새 파일 종류", "New file type")}
                            >
                                {(["doc", "sheet", "slide", "board", "form", "database", "notebook", "spec"] as WorkspaceAppKind[]).map(k => (
                                    <option key={k} value={k}>
                                        {locale === "en" ? KIND_META[k].labelEn : KIND_META[k].labelKo}
                                    </option>
                                ))}
                            </select>
                            <input
                                className="files-create-input"
                                value={newTitle}
                                onChange={e => setNewTitle(e.target.value)}
                                placeholder={t("새 파일 이름 입력 후 Enter...", "Enter new file title...")}
                            />
                            <button type="submit" className="site-btn-primary" style={{height: 32, padding: "0 12px", fontSize: 12.5, display: "inline-flex", alignItems: "center", gap: 5}}>
                                <Plus size={13} />
                                <span>{t("새로 만들기", "Create")}</span>
                            </button>
                        </form>

                        {/* Filter + Search Bar */}
                        <div className="files-filter-bar">
                            <div className="files-filter-pills" role="tablist">
                                <button
                                    type="button"
                                    role="tab"
                                    aria-selected={filter === "all"}
                                    className={`files-filter-pill ${filter === "all" ? "active" : ""}`}
                                    onClick={() => setFilter("all")}
                                >
                                    {t("전체", "All")} ({units.length})
                                </button>
                                {(["doc", "sheet", "slide", "board", "form", "database", "notebook", "spec"] as WorkspaceAppKind[]).map(k => {
                                    const cnt = enriched.filter(i => i.appKind === k).length;
                                    return (
                                        <button
                                            key={k}
                                            type="button"
                                            role="tab"
                                            aria-selected={filter === k}
                                            className={`files-filter-pill ${filter === k ? "active" : ""}`}
                                            onClick={() => setFilter(k)}
                                        >
                                            {KIND_META[k].labelEn} ({cnt})
                                        </button>
                                    );
                                })}
                            </div>
                            <div className="files-search-wrap">
                                <Search size={13} color="#71717a" />
                                <input
                                    type="search"
                                    value={query}
                                    onChange={e => setQuery(e.target.value)}
                                    placeholder={t("파일 검색...", "Search files...")}
                                />
                            </div>
                        </div>

                        {/* Unit List */}
                        <div className="files-list">
                            {visible.length === 0 ? (
                                <div className="docs-search-empty">{t("조건에 맞는 파일이 없습니다.", "No matching files.")}</div>
                            ) : (
                                visible.map(({meta, appKind}) => {
                                    const info = KIND_META[appKind];
                                    const isCurrent = meta.id === activeUnitId;
                                    const isRenaming = renamingId === meta.id;
                                    return (
                                        <div key={meta.id} className={`files-row ${isCurrent ? "current" : ""}`}>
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
                                                    <input
                                                        autoFocus
                                                        className="files-create-input"
                                                        style={{height: 26}}
                                                        value={renameDraft}
                                                        onChange={e => setRenameDraft(e.target.value)}
                                                        onKeyDown={e => {
                                                            if (e.key === "Escape") setRenamingId(null);
                                                        }}
                                                    />
                                                    <button type="submit" className="form-icon-btn" title={t("저장", "Save")}>
                                                        <Check size={13} />
                                                    </button>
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
                                                    <div className="files-row-title">
                                                        <strong>{meta.title}</strong>
                                                        {isCurrent && <span className="files-active-badge">{t("열림", "Open")}</span>}
                                                    </div>
                                                    <div className="files-row-meta">
                                                        <code>{meta.id}</code>
                                                        <span>·</span>
                                                        <span>{info.ext}</span>
                                                    </div>
                                                </button>
                                            )}

                                            <div className="files-row-actions">
                                                <button
                                                    type="button"
                                                    className="form-icon-btn"
                                                    title={t("이름 변경", "Rename")}
                                                    onClick={() => {
                                                        setRenamingId(meta.id);
                                                        setRenameDraft(meta.title);
                                                    }}
                                                >
                                                    <Pencil size={13} />
                                                </button>
                                                <button
                                                    type="button"
                                                    className="form-icon-btn"
                                                    title={t("복제", "Duplicate")}
                                                    onClick={() => onDuplicateUnit(appKind, meta.id)}
                                                >
                                                    <Copy size={13} />
                                                </button>
                                                <a
                                                    href={hrefForUnit(appKind, meta.id)}
                                                    target="_blank"
                                                    rel="noreferrer"
                                                    className="form-icon-btn"
                                                    title={t("새 탭에서 열기", "Open in new tab")}
                                                >
                                                    <ExternalLink size={13} />
                                                </a>
                                                <button
                                                    type="button"
                                                    className="form-icon-btn danger"
                                                    disabled={units.length <= 1}
                                                    title={t("삭제", "Delete")}
                                                    onClick={() => onDeleteUnit(meta.id)}
                                                >
                                                    <Trash2 size={13} />
                                                </button>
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
                        <form className="files-create-bar" onSubmit={handleSaveCheckpoint}>
                            <input
                                className="files-create-input"
                                value={checkpointLabel}
                                onChange={e => setCheckpointLabel(e.target.value)}
                                placeholder={t("체크포인트 이름 (예: Q4 실적 확정 전)...", "Checkpoint label (e.g. Before Q4 actuals)...")}
                            />
                            <button type="submit" className="site-btn-primary" style={{height: 32, padding: "0 12px", fontSize: 12.5, display: "inline-flex", alignItems: "center", gap: 5}}>
                                <Save size={13} />
                                <span>{t("체크포인트 저장", "Save Snapshot")}</span>
                            </button>
                        </form>

                        <div style={{padding: "8px 14px", fontSize: 12, color: "#52525b", borderBottom: "1px solid #f4f4f5"}}>
                            {t(
                                "Export .json으로 내보낸 파일은 그대로 `npx @barocss/office-sdk mcp --file ./barocss-workspace.json`에서 Claude·Codex와 연동할 수 있습니다.",
                                "Files exported via Export .json open directly in Claude/Codex with `npx @barocss/office-sdk mcp --file ./barocss-workspace.json`.",
                            )}
                        </div>

                        <div className="files-list">
                            {checkpoints.length === 0 ? (
                                <div className="docs-search-empty">
                                    {t("저장된 체크포인트가 없습니다. 상단에서 현재 워크스페이스 상태를 스냅샷으로 저장해 보세요.", "No saved checkpoints yet. Save one above for instant time-travel restore.")}
                                </div>
                            ) : (
                                checkpoints.map(cp => (
                                    <div key={cp.id} className="files-row">
                                        <span className="app-badge" style={{background: "#09090b", flexShrink: 0}}>
                                            <History size={13} />
                                        </span>
                                        <div className="files-row-main" style={{cursor: "default"}}>
                                            <div className="files-row-title">
                                                <strong>{cp.label}</strong>
                                                <span className="docs-spec-meta">{cp.unitCount} units</span>
                                            </div>
                                            <div className="files-row-meta">
                                                <span>{cp.createdAt}</span>
                                                <span>·</span>
                                                <code>v{cp.snapshot.version}</code>
                                            </div>
                                        </div>
                                        <div className="files-row-actions">
                                            <button
                                                type="button"
                                                className="form-open-sheet-btn"
                                                style={{height: 26, fontSize: 11.5}}
                                                onClick={() => handleRestoreCheckpoint(cp)}
                                            >
                                                <RotateCcw size={12} />
                                                <span>{t("복원", "Restore")}</span>
                                            </button>
                                            <button
                                                type="button"
                                                className="form-icon-btn danger"
                                                title={t("삭제", "Delete")}
                                                onClick={() => handleDeleteCheckpoint(cp.id)}
                                            >
                                                <Trash2 size={13} />
                                            </button>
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
