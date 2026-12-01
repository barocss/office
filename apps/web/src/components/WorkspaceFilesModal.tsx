import {useMemo, useState} from "react";
import {
    Check,
    ClipboardList,
    Copy,
    ExternalLink,
    FileSpreadsheet,
    FileText,
    FolderOpen,
    Pencil,
    Plus,
    Presentation,
    Search,
    Trash2,
    Workflow,
    X,
} from "lucide-react";
import type {OfficeUnitMeta} from "@barocss/office-schemas";
import {useLocale} from "../lib/i18n.ts";

export type WorkspaceAppKind = "doc" | "sheet" | "slide" | "board" | "form";

interface WorkspaceFilesModalProps {
    units: OfficeUnitMeta[];
    activeUnitId: string;
    classifyUnit: (meta: OfficeUnitMeta) => WorkspaceAppKind;
    hrefForUnit: (kind: WorkspaceAppKind, unitId: string) => string;
    onOpenUnit: (kind: WorkspaceAppKind, unitId: string) => void;
    onCreateUnit: (kind: WorkspaceAppKind, title: string) => void;
    onRenameUnit: (unitId: string, nextTitle: string) => void;
    onDuplicateUnit: (kind: WorkspaceAppKind, unitId: string) => void;
    onDeleteUnit: (unitId: string) => void;
    onClose: () => void;
}

const KIND_META: Record<WorkspaceAppKind, {labelKo: string; labelEn: string; color: string; ext: string}> = {
    doc: {labelKo: "Docs", labelEn: "Docs", color: "#2563eb", ext: ".doc"},
    sheet: {labelKo: "Sheets", labelEn: "Sheets", color: "#059669", ext: ".sheet"},
    slide: {labelKo: "Slides", labelEn: "Slides", color: "#ea580c", ext: ".slide"},
    board: {labelKo: "Boards", labelEn: "Boards", color: "#7c3aed", ext: ".board"},
    form: {labelKo: "Forms", labelEn: "Forms", color: "#09090b", ext: ".form"},
};

function KindIcon({kind, size = 14}: {kind: WorkspaceAppKind; size?: number}) {
    if (kind === "doc") return <FileText size={size} />;
    if (kind === "sheet") return <FileSpreadsheet size={size} />;
    if (kind === "slide") return <Presentation size={size} />;
    if (kind === "board") return <Workflow size={size} />;
    return <ClipboardList size={size} />;
}

export default function WorkspaceFilesModal({
    units,
    activeUnitId,
    classifyUnit,
    hrefForUnit,
    onOpenUnit,
    onCreateUnit,
    onRenameUnit,
    onDuplicateUnit,
    onDeleteUnit,
    onClose,
}: WorkspaceFilesModalProps) {
    const {locale, t} = useLocale();
    const [filter, setFilter] = useState<"all" | WorkspaceAppKind>("all");
    const [query, setQuery] = useState("");
    const [newKind, setNewKind] = useState<WorkspaceAppKind>("doc");
    const [newTitle, setNewTitle] = useState("");
    const [renamingId, setRenamingId] = useState<string | null>(null);
    const [renameDraft, setRenameDraft] = useState("");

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
                      : t("새 입력 폼", "Untitled Form");
        onCreateUnit(newKind, newTitle.trim() || fallback);
        setNewTitle("");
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
                    <button type="button" className="docs-search-close" onClick={onClose} aria-label="Close">
                        <X size={14} />
                    </button>
                </div>

                {/* Quick Create New File Bar */}
                <form className="files-create-bar" onSubmit={handleCreate}>
                    <select
                        className="files-kind-select"
                        value={newKind}
                        onChange={e => setNewKind(e.target.value as WorkspaceAppKind)}
                        aria-label={t("새 파일 종류", "New file type")}
                    >
                        {(["doc", "sheet", "slide", "board", "form"] as WorkspaceAppKind[]).map(k => (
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
                        {(["doc", "sheet", "slide", "board", "form"] as WorkspaceAppKind[]).map(k => {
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
            </div>
        </div>
    );
}
