import {useEffect, useMemo, useState} from "react";
import {
    AlertTriangle,
    Bot,
    CheckCircle2,
    ChevronDown,
    ChevronRight,
    ClipboardList,
    Code2,
    Database,
    FileSpreadsheet,
    FileText,
    GitBranch,
    GitMerge,
    GitPullRequest,
    Presentation,
    RefreshCw,
    ShieldAlert,
    Trash2,
    Workflow,
    X,
} from "lucide-react";
import type {OfficeUnitKind} from "@barocss/office-schemas";
import type {LintIssue, WorktreeConflict, WorktreeDiffReport, WorktreeUnitDiff} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";

export type WorktreeReviewItem = WorktreeDiffReport & {
    hasConflicts?: boolean;
    conflicts?: WorktreeConflict[];
};

export interface WorktreeReviewModalProps {
    worktrees: WorktreeReviewItem[];
    onMerge: (worktreeId: string, force?: boolean) => void;
    onDiscard: (worktreeId: string) => void;
    onRefresh?: () => void;
    onClose: () => void;
}

const UNIT_KIND_ORDER: OfficeUnitKind[] = ["spec", "doc", "sheet", "slide", "board", "form", "database", "notebook"];

const UNIT_KIND_META: Record<OfficeUnitKind, {labelKo: string; labelEn: string; short: string}> = {
    spec: {labelKo: "기획서 (Specs)", labelEn: "Specs", short: "SPEC"},
    doc: {labelKo: "문서 (Docs)", labelEn: "Docs", short: "DOC"},
    sheet: {labelKo: "시트 (Sheets)", labelEn: "Sheets", short: "SHEET"},
    slide: {labelKo: "슬라이드 (Slides)", labelEn: "Slides", short: "SLIDE"},
    board: {labelKo: "보드 (Boards)", labelEn: "Boards", short: "BOARD"},
    form: {labelKo: "폼 (Forms)", labelEn: "Forms", short: "FORM"},
    database: {labelKo: "데이터베이스 (Database)", labelEn: "Database", short: "DB"},
    notebook: {labelKo: "노트북 (Notebook)", labelEn: "Notebook", short: "NB"},
};

function UnitKindIcon({kind, size = 13}: {kind: OfficeUnitKind; size?: number}) {
    switch (kind) {
        case "doc":
            return <FileText size={size} />;
        case "sheet":
            return <FileSpreadsheet size={size} />;
        case "slide":
            return <Presentation size={size} />;
        case "board":
            return <Workflow size={size} />;
        case "database":
            return <Database size={size} />;
        case "notebook":
            return <Code2 size={size} />;
        default:
            return <ClipboardList size={size} />;
    }
}

function getConflicts(wt: WorktreeReviewItem): WorktreeConflict[] {
    return Array.isArray(wt.conflicts) ? wt.conflicts : [];
}

function hasWorktreeConflicts(wt: WorktreeReviewItem): boolean {
    if (typeof wt.hasConflicts === "boolean") return wt.hasConflicts;
    return getConflicts(wt).length > 0;
}

function collectLintIssues(wt: WorktreeDiffReport): LintIssue[] {
    if (!wt.lint || !Array.isArray(wt.lint.reports)) return [];
    const issues: LintIssue[] = [];
    for (const r of wt.lint.reports) {
        if (Array.isArray(r.issues)) {
            issues.push(...r.issues);
        }
    }
    return issues;
}

function formatTimestamp(iso: string, locale: "ko" | "en"): string {
    const parsed = new Date(iso);
    if (Number.isNaN(parsed.getTime())) return iso;
    const diffSec = Math.round((Date.now() - parsed.getTime()) / 1000);
    const timeStr = parsed.toLocaleTimeString(locale === "en" ? "en-US" : "ko-KR", {
        hour: "2-digit",
        minute: "2-digit",
        second: "2-digit",
        hour12: false,
    });
    if (diffSec < 60 && diffSec >= 0) {
        return locale === "en" ? `just now · ${timeStr}` : `방금 전 · ${timeStr}`;
    }
    if (diffSec >= 60 && diffSec < 3600) {
        const mins = Math.floor(diffSec / 60);
        return locale === "en" ? `${mins}m ago · ${timeStr}` : `${mins}분 전 · ${timeStr}`;
    }
    return parsed.toLocaleString(locale === "en" ? "en-US" : "ko-KR", {
        month: "short",
        day: "numeric",
        hour: "2-digit",
        minute: "2-digit",
        hour12: false,
    });
}

type DiffLineKind = "added" | "removed" | "modified" | "context";

interface ParsedDiffEntry {
    kind: DiffLineKind;
    prefix?: string;
    before?: string;
    after?: string;
    text: string;
}

function parseDiffDetail(line: string, unitKind: OfficeUnitKind): ParsedDiffEntry {
    const trimmed = line.trim();

    if (trimmed.startsWith("+ ")) {
        return {kind: "added", text: trimmed.slice(2)};
    }
    if (trimmed.startsWith("- ")) {
        return {kind: "removed", text: trimmed.slice(2)};
    }
    if (trimmed.startsWith("~ ")) {
        const body = trimmed.slice(2);
        const tagMatch = body.match(/^(\[[^\]]+\])\s*(.*)$/);
        const prefix = tagMatch ? tagMatch[1] : undefined;
        const rest = tagMatch ? tagMatch[2] : body;
        const arrowIdx = rest.indexOf(" → ");
        if (arrowIdx !== -1) {
            return {
                kind: "modified",
                prefix,
                before: rest.slice(0, arrowIdx),
                after: rest.slice(arrowIdx + 3),
                text: body,
            };
        }
        return {kind: "modified", prefix, text: rest};
    }

    // Sheet cell diff pattern: `B2: "(빈 셀)" → "1200" (계산값: 1200)` or `B2: "1000" → (삭제됨)`
    if (unitKind === "sheet" || trimmed.includes(" → ")) {
        const refMatch = trimmed.match(/^([A-Z]+[0-9]+):\s*(.*)$/);
        const prefix = refMatch ? refMatch[1] : undefined;
        const rest = refMatch ? refMatch[2] : trimmed;
        const arrowIdx = rest.indexOf(" → ");
        if (arrowIdx !== -1) {
            const left = rest.slice(0, arrowIdx).trim();
            const right = rest.slice(arrowIdx + 3).trim();
            const isEmptyBefore = left === '"(빈 셀)"' || left === '""' || left === "(빈 셀)" || left === "(empty)";
            const isDeletedAfter = right === "(삭제됨)" || right === "(deleted)" || right === '""';
            if (isEmptyBefore && !isDeletedAfter) {
                return {kind: "added", prefix, after: right, text: prefix ? `${prefix}: ${right}` : right};
            }
            if (isDeletedAfter && !isEmptyBefore) {
                return {kind: "removed", prefix, before: left, text: prefix ? `${prefix}: ${left}` : left};
            }
            return {kind: "modified", prefix, before: left, after: right, text: trimmed};
        }
    }

    return {kind: "context", text: trimmed};
}

function summarizeUnitDiffCounters(ud: WorktreeUnitDiff, parsed: ParsedDiffEntry[]) {
    let added = 0;
    let removed = 0;
    let modified = 0;
    for (const item of parsed) {
        if (item.kind === "added") added += 1;
        else if (item.kind === "removed") removed += 1;
        else if (item.kind === "modified") modified += 1;
    }

    // Fallback when unit diffs are structured summaries (e.g., slides, forms, boards, databases, notebooks)
    if (added === 0 && removed === 0 && modified === 0 && ud.changeCount > 0) {
        if (ud.summary.includes("+") || ud.summary.includes("생성") || ud.summary.includes("추가")) {
            added = ud.changeCount;
        } else if (ud.summary.includes("삭제")) {
            removed = ud.changeCount;
        } else {
            modified = ud.changeCount;
        }
    }

    return {added, removed, modified};
}

const MONO_FONT = "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace";

export function WorktreeReviewModal({
    worktrees,
    onMerge,
    onDiscard,
    onRefresh,
    onClose,
}: WorktreeReviewModalProps) {
    const {locale, t} = useLocale();
    const [selectedId, setSelectedId] = useState<string | null>(() => worktrees[0]?.worktreeId ?? null);
    const [collapsedUnits, setCollapsedUnits] = useState<Record<string, boolean>>({});
    const [lintExpanded, setLintExpanded] = useState(true);

    // Keep selectedId valid as worktrees list updates (e.g. after merge/discard/refresh)
    useEffect(() => {
        if (worktrees.length === 0) {
            setSelectedId(null);
            return;
        }
        if (!selectedId || !worktrees.some(w => w.worktreeId === selectedId)) {
            setSelectedId(worktrees[0].worktreeId);
        }
    }, [worktrees, selectedId]);

    // Close modal on Escape
    useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
            if (e.key === "Escape") onClose();
        };
        window.addEventListener("keydown", onKeyDown);
        return () => window.removeEventListener("keydown", onKeyDown);
    }, [onClose]);

    const selected = useMemo(
        () => worktrees.find(w => w.worktreeId === selectedId) ?? worktrees[0] ?? null,
        [worktrees, selectedId],
    );

    const totalConflictingWorktrees = useMemo(
        () => worktrees.filter(wt => hasWorktreeConflicts(wt)).length,
        [worktrees],
    );

    const selectedConflicts = useMemo(() => (selected ? getConflicts(selected) : []), [selected]);
    const selectedHasConflicts = selected ? hasWorktreeConflicts(selected) : false;
    const conflictUnitSet = useMemo(() => new Set(selectedConflicts.map(c => c.unitId)), [selectedConflicts]);

    const selectedLintIssues = useMemo(() => (selected ? collectLintIssues(selected) : []), [selected]);

    const groupedDiffs = useMemo(() => {
        if (!selected) return [] as Array<{kind: OfficeUnitKind; diffs: WorktreeUnitDiff[]}>;
        const map = new Map<OfficeUnitKind, WorktreeUnitDiff[]>();
        for (const ud of selected.unitDiffs) {
            const list = map.get(ud.kind) ?? [];
            list.push(ud);
            map.set(ud.kind, list);
        }
        const groups: Array<{kind: OfficeUnitKind; diffs: WorktreeUnitDiff[]}> = [];
        for (const kind of UNIT_KIND_ORDER) {
            const diffs = map.get(kind);
            if (diffs && diffs.length > 0) {
                groups.push({kind, diffs});
            }
        }
        return groups;
    }, [selected]);

    const selectedTotalChanges = useMemo(
        () => (selected ? selected.unitDiffs.reduce((acc, d) => acc + d.changeCount, 0) : 0),
        [selected],
    );

    const toggleUnitCollapse = (key: string) => {
        setCollapsedUnits(prev => ({...prev, [key]: !prev[key]}));
    };

    return (
        <div className="files-modal-backdrop" onClick={onClose}>
            <div
                className="files-modal"
                style={{
                    maxWidth: 880,
                    width: "100%",
                    maxHeight: "calc(100vh - 96px)",
                    background: "#ffffff",
                    border: "1px solid #e4e4e7",
                    borderRadius: 10,
                }}
                onClick={e => e.stopPropagation()}
                role="dialog"
                aria-modal="true"
                aria-label={t("AI Worktree PR 리뷰 인박스", "AI Worktree PR Review Inbox")}
            >
                {/* Modal Top Header */}
                <div className="files-modal-head" style={{background: "#ffffff", padding: "12px 16px"}}>
                    <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                        <GitPullRequest size={16} color="#09090b" style={{flexShrink: 0}} />
                        <strong style={{fontSize: 14, fontWeight: 700, color: "#09090b", letterSpacing: "-0.01em"}}>
                            {t("AI Worktree 리뷰 인박스", "AI Worktree Review Inbox")}
                        </strong>
                        <span className="docs-spec-meta">
                            {worktrees.length} {t("대기", "pending")}
                        </span>
                        {totalConflictingWorktrees > 0 && (
                            <span
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    fontSize: 11,
                                    fontWeight: 600,
                                    padding: "1px 7px",
                                    borderRadius: 999,
                                    background: "#fef2f2",
                                    color: "#991b1b",
                                    border: "1px solid #fecaca",
                                }}
                            >
                                <AlertTriangle size={11} />
                                {t(`충돌 ${totalConflictingWorktrees}건`, `${totalConflictingWorktrees} conflicted`)}
                            </span>
                        )}
                    </div>

                    <div style={{display: "flex", alignItems: "center", gap: 6, flexShrink: 0}}>
                        {onRefresh && (
                            <button
                                type="button"
                                className="form-open-sheet-btn"
                                style={{height: 26, fontSize: 11.5}}
                                onClick={onRefresh}
                                title={t("Worktree 목록 새로고침", "Refresh Worktree inbox")}
                            >
                                <RefreshCw size={12} />
                                <span>{t("새로고침", "Refresh")}</span>
                            </button>
                        )}
                        <button
                            type="button"
                            className="docs-search-close"
                            onClick={onClose}
                            aria-label={t("닫기", "Close")}
                        >
                            <X size={14} />
                        </button>
                    </div>
                </div>

                {/* Body: Empty State or 2-Pane PR Inbox */}
                {worktrees.length === 0 || !selected ? (
                    <div
                        style={{
                            padding: "44px 28px",
                            background: "#fafafa",
                            display: "flex",
                            flexDirection: "column",
                            alignItems: "center",
                            justifyContent: "center",
                            textAlign: "center",
                            gap: 14,
                            minHeight: 360,
                        }}
                    >
                        <div
                            style={{
                                width: 44,
                                height: 44,
                                borderRadius: 10,
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                color: "#09090b",
                            }}
                        >
                            <GitBranch size={20} />
                        </div>

                        <div style={{maxWidth: 460, display: "flex", flexDirection: "column", gap: 6}}>
                            <h3 style={{margin: 0, fontSize: 15, fontWeight: 700, color: "#09090b"}}>
                                {t("검토 대기 중인 AI Worktree 초안이 없습니다", "No pending AI Worktree drafts")}
                            </h3>
                            <p style={{margin: 0, fontSize: 12.5, lineHeight: 1.6, color: "#52525b"}}>
                                {t(
                                    "AI 에이전트가 MCP의 worktree_create 도구 또는 워크스페이스 데모 시뮬레이션으로 격리된 브랜치를 생성해 수정하면, 이 PR 인박스에서 Diff·Lint·3-Way 충돌을 검증한 뒤 안전하게 병합할 수 있습니다.",
                                    "When an AI agent branches an isolated draft via the worktree_create MCP tool or the workspace demo simulation, its unit diffs, lint checks, and 3-way conflict alerts appear here for review before merging.",
                                )}
                            </p>
                        </div>

                        <div
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 8,
                                flexWrap: "wrap",
                                justifyContent: "center",
                                padding: "8px 14px",
                                borderRadius: 8,
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                fontFamily: MONO_FONT,
                                fontSize: 11.5,
                                color: "#27272a",
                            }}
                        >
                            <span>worktree_create</span>
                            <span style={{color: "#a1a1aa"}}>→</span>
                            <span>worktree_diff</span>
                            <span style={{color: "#a1a1aa"}}>→</span>
                            <span>worktree_merge</span>
                        </div>

                        {onRefresh && (
                            <button
                                type="button"
                                className="site-btn-primary"
                                style={{
                                    height: 32,
                                    padding: "0 14px",
                                    fontSize: 12.5,
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 6,
                                    marginTop: 4,
                                }}
                                onClick={onRefresh}
                            >
                                <RefreshCw size={13} />
                                <span>{t("새로고침", "Refresh")}</span>
                            </button>
                        )}
                    </div>
                ) : (
                    <div
                        style={{
                            display: "flex",
                            flex: 1,
                            minHeight: 460,
                            overflow: "hidden",
                            background: "#ffffff",
                        }}
                    >
                        {/* Left Pane (260px): Pending Worktree List */}
                        <aside
                            style={{
                                width: 260,
                                flexShrink: 0,
                                borderRight: "1px solid #e4e4e7",
                                background: "#fafafa",
                                display: "flex",
                                flexDirection: "column",
                                overflow: "hidden",
                            }}
                            aria-label={t("대기 중인 Worktree 목록", "Pending Worktree list")}
                        >
                            <div
                                style={{
                                    padding: "9px 12px",
                                    borderBottom: "1px solid #e4e4e7",
                                    fontSize: 11,
                                    fontWeight: 600,
                                    color: "#71717a",
                                    textTransform: "uppercase",
                                    letterSpacing: "0.04em",
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                }}
                            >
                                <span>{t("초안 목록", "Pull Requests")}</span>
                                <span style={{fontFamily: MONO_FONT}}>{worktrees.length}</span>
                            </div>

                            <div style={{flex: 1, overflowY: "auto", padding: 8, display: "flex", flexDirection: "column", gap: 6}}>
                                {worktrees.map(wt => {
                                    const isSelected = wt.worktreeId === selected.worktreeId;
                                    const wtConflicts = hasWorktreeConflicts(wt);
                                    const wtConflictCount = getConflicts(wt).length;
                                    const lintErrs = wt.lint?.totalErrors ?? 0;
                                    const lintWarns = wt.lint?.totalWarnings ?? 0;
                                    const totalLintIssues = lintErrs + lintWarns;
                                    const lintOk = Boolean(wt.lint?.ok) && totalLintIssues === 0;
                                    const lintWarnOnly = Boolean(wt.lint?.ok) && lintWarns > 0;
                                    const changedUnitsCount = wt.unitDiffs.length;

                                    return (
                                        <button
                                            key={wt.worktreeId}
                                            type="button"
                                            onClick={() => setSelectedId(wt.worktreeId)}
                                            aria-current={isSelected ? "true" : undefined}
                                            style={{
                                                textAlign: "left",
                                                width: "100%",
                                                padding: "10px 10px 10px 11px",
                                                borderRadius: 7,
                                                border: isSelected ? "1px solid #09090b" : "1px solid #e4e4e7",
                                                borderLeft: isSelected ? "3px solid #09090b" : "1px solid #e4e4e7",
                                                background: isSelected ? "#ffffff" : "#fafafa",
                                                cursor: "pointer",
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 7,
                                                transition: "background 0.12s ease, border-color 0.12s ease",
                                            }}
                                        >
                                            {/* Title */}
                                            <div
                                                style={{
                                                    fontSize: 12.5,
                                                    fontWeight: isSelected ? 700 : 600,
                                                    color: "#09090b",
                                                    lineHeight: 1.35,
                                                    display: "-webkit-box",
                                                    WebkitLineClamp: 2,
                                                    WebkitBoxOrient: "vertical",
                                                    overflow: "hidden",
                                                    wordBreak: "break-word",
                                                }}
                                            >
                                                {wt.title}
                                            </div>

                                            {/* Author + Units Count */}
                                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6}}>
                                                <span
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 4,
                                                        fontSize: 11,
                                                        fontWeight: 500,
                                                        color: "#3f3f46",
                                                        background: "#f4f4f5",
                                                        border: "1px solid #e4e4e7",
                                                        borderRadius: 4,
                                                        padding: "1px 6px",
                                                        maxWidth: 140,
                                                        overflow: "hidden",
                                                        textOverflow: "ellipsis",
                                                        whiteSpace: "nowrap",
                                                    }}
                                                >
                                                    <span aria-hidden="true">🤖</span>
                                                    <span style={{overflow: "hidden", textOverflow: "ellipsis"}}>{wt.author}</span>
                                                </span>
                                                <span
                                                    style={{
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 11,
                                                        color: "#52525b",
                                                        flexShrink: 0,
                                                    }}
                                                >
                                                    {changedUnitsCount} {t("유닛", changedUnitsCount === 1 ? "unit" : "units")}
                                                </span>
                                            </div>

                                            {/* Status Badges: Lint + Conflict */}
                                            <div style={{display: "flex", alignItems: "center", flexWrap: "wrap", gap: 5}}>
                                                {lintOk ? (
                                                    <span
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 4,
                                                            fontSize: 10.5,
                                                            fontWeight: 600,
                                                            color: "#065f46",
                                                            background: "#ecfdf5",
                                                            border: "1px solid #a7f3d0",
                                                            borderRadius: 999,
                                                            padding: "1px 7px",
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                width: 6,
                                                                height: 6,
                                                                borderRadius: "50%",
                                                                background: "#10b981",
                                                                display: "inline-block",
                                                            }}
                                                        />
                                                        Lint OK
                                                    </span>
                                                ) : (
                                                    <span
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 4,
                                                            fontSize: 10.5,
                                                            fontWeight: 600,
                                                            color: lintWarnOnly ? "#92400e" : "#991b1b",
                                                            background: lintWarnOnly ? "#fffbeb" : "#fef2f2",
                                                            border: lintWarnOnly ? "1px solid #fde68a" : "1px solid #fecaca",
                                                            borderRadius: 999,
                                                            padding: "1px 7px",
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                width: 6,
                                                                height: 6,
                                                                borderRadius: "50%",
                                                                background: lintWarnOnly ? "#f59e0b" : "#ef4444",
                                                                display: "inline-block",
                                                            }}
                                                        />
                                                        {totalLintIssues} {totalLintIssues === 1 ? "issue" : "issues"}
                                                    </span>
                                                )}

                                                {wtConflicts && (
                                                    <span
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 3,
                                                            fontSize: 10.5,
                                                            fontWeight: 700,
                                                            color: "#991b1b",
                                                            background: "#fef2f2",
                                                            border: "1px solid #fca5a5",
                                                            borderRadius: 999,
                                                            padding: "1px 7px",
                                                        }}
                                                    >
                                                        <AlertTriangle size={10} />
                                                        {wtConflictCount > 0
                                                            ? t(`충돌 ${wtConflictCount}`, `${wtConflictCount} conflict${wtConflictCount > 1 ? "s" : ""}`)
                                                            : t("충돌", "Conflict")}
                                                    </span>
                                                )}
                                            </div>
                                        </button>
                                    );
                                })}
                            </div>
                        </aside>

                        {/* Right Pane: Selected Worktree Detail Review */}
                        <section
                            style={{
                                flex: 1,
                                minWidth: 0,
                                display: "flex",
                                flexDirection: "column",
                                overflow: "hidden",
                                background: "#ffffff",
                            }}
                        >
                            {/* PR Header + Action Bar */}
                            <div
                                style={{
                                    padding: "14px 18px",
                                    borderBottom: "1px solid #e4e4e7",
                                    background: "#ffffff",
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 10,
                                }}
                            >
                                <div style={{display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: 12}}>
                                    <div style={{minWidth: 0, display: "flex", flexDirection: "column", gap: 5}}>
                                        <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                                            <h3
                                                style={{
                                                    margin: 0,
                                                    fontSize: 15,
                                                    fontWeight: 700,
                                                    color: "#09090b",
                                                    lineHeight: 1.3,
                                                    wordBreak: "break-word",
                                                }}
                                            >
                                                {selected.title}
                                            </h3>
                                            <span
                                                style={{
                                                    fontSize: 11,
                                                    fontWeight: 600,
                                                    padding: "1px 8px",
                                                    borderRadius: 999,
                                                    border: selectedHasConflicts
                                                        ? "1px solid #fca5a5"
                                                        : selected.lint.ok
                                                          ? "1px solid #a7f3d0"
                                                          : "1px solid #fde68a",
                                                    background: selectedHasConflicts
                                                        ? "#fef2f2"
                                                        : selected.lint.ok
                                                          ? "#ecfdf5"
                                                          : "#fffbeb",
                                                    color: selectedHasConflicts
                                                        ? "#991b1b"
                                                        : selected.lint.ok
                                                          ? "#065f46"
                                                          : "#92400e",
                                                    flexShrink: 0,
                                                }}
                                            >
                                                {selectedHasConflicts
                                                    ? t("충돌 확인 필요", "Needs Resolution")
                                                    : selected.lint.ok
                                                      ? t("병합 가능", "Ready to Merge")
                                                      : t("Lint 오류 있음", "Lint Errors")}
                                            </span>
                                        </div>

                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                flexWrap: "wrap",
                                                gap: 8,
                                                fontSize: 11.5,
                                                color: "#52525b",
                                            }}
                                        >
                                            <span
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    color: "#09090b",
                                                    fontWeight: 600,
                                                }}
                                            >
                                                <Bot size={12} color="#52525b" />
                                                {selected.author}
                                            </span>
                                            <span style={{color: "#d4d4d8"}}>·</span>
                                            <code
                                                style={{
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 11,
                                                    color: "#3f3f46",
                                                    background: "#f4f4f5",
                                                    border: "1px solid #e4e4e7",
                                                    borderRadius: 4,
                                                    padding: "0 5px",
                                                }}
                                            >
                                                {selected.worktreeId}
                                            </code>
                                            <span style={{color: "#d4d4d8"}}>·</span>
                                            <span>{formatTimestamp(selected.createdAt, locale)}</span>
                                            <span style={{color: "#d4d4d8"}}>·</span>
                                            <span style={{fontFamily: MONO_FONT, fontSize: 11}}>
                                                {selected.unitDiffs.length} {t("유닛", "units")} · {selectedTotalChanges}{" "}
                                                {t("변경", "changes")}
                                            </span>
                                        </div>
                                    </div>
                                </div>

                                {/* Top Action Bar */}
                                <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                                    <button
                                        type="button"
                                        className="site-btn-primary"
                                        style={{
                                            height: 30,
                                            padding: "0 12px",
                                            fontSize: 12,
                                            fontWeight: 600,
                                            display: "inline-flex",
                                            alignItems: "center",
                                            gap: 6,
                                            background: "#09090b",
                                            borderColor: "#09090b",
                                            color: "#ffffff",
                                        }}
                                        onClick={() => onMerge(selected.worktreeId)}
                                    >
                                        <GitMerge size={13} />
                                        <span>{t("병합 승인 (Merge)", "Approve & Merge")}</span>
                                    </button>

                                    {selectedHasConflicts && (
                                        <button
                                            type="button"
                                            style={{
                                                height: 30,
                                                padding: "0 12px",
                                                fontSize: 12,
                                                fontWeight: 600,
                                                borderRadius: 6,
                                                border: "1px solid #dc2626",
                                                background: "#fef2f2",
                                                color: "#991b1b",
                                                cursor: "pointer",
                                                display: "inline-flex",
                                                alignItems: "center",
                                                gap: 5,
                                            }}
                                            onClick={() => onMerge(selected.worktreeId, true)}
                                            title={t(
                                                "충돌을 무시하고 현재 Worktree 변경사항으로 라이브 워크스페이스를 덮어씁니다",
                                                "Override live conflicts with this Worktree's changes",
                                            )}
                                        >
                                            <ShieldAlert size={13} />
                                            <span>{t("강제 병합 (Force)", "Force Merge")}</span>
                                        </button>
                                    )}

                                    <button
                                        type="button"
                                        style={{
                                            height: 30,
                                            padding: "0 11px",
                                            fontSize: 12,
                                            fontWeight: 600,
                                            borderRadius: 6,
                                            border: "1px solid #e4e4e7",
                                            background: "#ffffff",
                                            color: "#991b1b",
                                            cursor: "pointer",
                                            display: "inline-flex",
                                            alignItems: "center",
                                            gap: 5,
                                            marginLeft: "auto",
                                        }}
                                        onClick={() => onDiscard(selected.worktreeId)}
                                    >
                                        <Trash2 size={12} />
                                        <span>{t("초안 거절 (Discard)", "Discard Draft")}</span>
                                    </button>
                                </div>
                            </div>

                            {/* Scrollable Review Details */}
                            <div
                                style={{
                                    flex: 1,
                                    overflowY: "auto",
                                    padding: "14px 18px 20px",
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 14,
                                }}
                            >
                                {/* 1. 3-Way Conflict Alert Banner */}
                                {selectedHasConflicts && (
                                    <div
                                        role="alert"
                                        style={{
                                            border: "1px solid #fecaca",
                                            background: "#fef2f2",
                                            borderRadius: 8,
                                            overflow: "hidden",
                                        }}
                                    >
                                        <div
                                            style={{
                                                padding: "9px 12px",
                                                borderBottom: selectedConflicts.length > 0 ? "1px solid #fecaca" : undefined,
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 7, color: "#991b1b"}}>
                                                <AlertTriangle size={14} style={{flexShrink: 0}} />
                                                <strong style={{fontSize: 12.5}}>
                                                    {t("3-Way 병합 충돌 감지", "3-Way Merge Conflicts Detected")}
                                                </strong>
                                                {selectedConflicts.length > 0 && (
                                                    <span
                                                        style={{
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 11,
                                                            background: "#ffffff",
                                                            border: "1px solid #fecaca",
                                                            borderRadius: 999,
                                                            padding: "0 6px",
                                                            color: "#991b1b",
                                                        }}
                                                    >
                                                        {selectedConflicts.length}
                                                    </span>
                                                )}
                                            </div>
                                            <span style={{fontSize: 11, color: "#991b1b"}}>
                                                {t("일반 병합 차단됨 · 강제 병합 또는 거절 필요", "Standard merge blocked · Force or discard")}
                                            </span>
                                        </div>

                                        {selectedConflicts.length > 0 ? (
                                            <div style={{padding: "8px 12px", display: "flex", flexDirection: "column", gap: 7}}>
                                                {selectedConflicts.map((c, idx) => (
                                                    <div
                                                        key={`${c.unitId}-${idx}`}
                                                        style={{
                                                            background: "#ffffff",
                                                            border: "1px solid #fecaca",
                                                            borderRadius: 6,
                                                            padding: "8px 10px",
                                                            display: "flex",
                                                            flexDirection: "column",
                                                            gap: 4,
                                                        }}
                                                    >
                                                        <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                                            <span
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    gap: 4,
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 10.5,
                                                                    fontWeight: 700,
                                                                    color: "#991b1b",
                                                                    background: "#fef2f2",
                                                                    border: "1px solid #fecaca",
                                                                    borderRadius: 4,
                                                                    padding: "1px 5px",
                                                                }}
                                                            >
                                                                <UnitKindIcon kind={c.kind} size={11} />
                                                                {UNIT_KIND_META[c.kind]?.short ?? c.kind.toUpperCase()}
                                                            </span>
                                                            <code
                                                                style={{
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 11.5,
                                                                    fontWeight: 700,
                                                                    color: "#09090b",
                                                                }}
                                                            >
                                                                {c.unitId}
                                                            </code>
                                                            <span
                                                                style={{
                                                                    marginLeft: "auto",
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 10.5,
                                                                    color: "#71717a",
                                                                }}
                                                            >
                                                                base:{c.baseFingerprint.slice(0, 8)} → live:{c.liveFingerprint.slice(0, 8)}
                                                            </span>
                                                        </div>
                                                        <div style={{fontSize: 12, color: "#7f1d1d", lineHeight: 1.45}}>
                                                            {c.reason}
                                                        </div>
                                                    </div>
                                                ))}
                                            </div>
                                        ) : (
                                            <div style={{padding: "8px 12px", fontSize: 12, color: "#7f1d1d"}}>
                                                {t(
                                                    "Worktree 분기 이후 라이브 워크스페이스의 동일 유닛 또는 셀이 수정되었습니다. 강제 병합(Force)을 선택하면 현재 초안으로 덮어씁니다.",
                                                    "Live workspace units or cells changed after this Worktree branched. Use Force Merge to overwrite live state with this draft.",
                                                )}
                                            </div>
                                        )}
                                    </div>
                                )}

                                {/* 2. Lint Summary Strip */}
                                {(() => {
                                    const errors = selected.lint?.totalErrors ?? 0;
                                    const warnings = selected.lint?.totalWarnings ?? 0;
                                    const isClean = Boolean(selected.lint?.ok) && selectedLintIssues.length === 0;
                                    const hasErr = !selected.lint?.ok || errors > 0;

                                    const stripBorder = isClean ? "#a7f3d0" : hasErr ? "#fecaca" : "#fde68a";
                                    const stripBg = isClean ? "#ecfdf5" : hasErr ? "#fef2f2" : "#fffbeb";
                                    const stripText = isClean ? "#065f46" : hasErr ? "#991b1b" : "#92400e";

                                    return (
                                        <div
                                            style={{
                                                border: `1px solid ${stripBorder}`,
                                                background: stripBg,
                                                borderRadius: 8,
                                                overflow: "hidden",
                                            }}
                                        >
                                            <button
                                                type="button"
                                                onClick={() => {
                                                    if (selectedLintIssues.length > 0) setLintExpanded(v => !v);
                                                }}
                                                style={{
                                                    width: "100%",
                                                    background: "transparent",
                                                    border: "none",
                                                    padding: "8px 12px",
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    gap: 8,
                                                    color: stripText,
                                                    cursor: selectedLintIssues.length > 0 ? "pointer" : "default",
                                                    textAlign: "left",
                                                }}
                                            >
                                                <div style={{display: "flex", alignItems: "center", gap: 7, fontSize: 12, fontWeight: 600}}>
                                                    {isClean ? (
                                                        <CheckCircle2 size={14} color="#059669" />
                                                    ) : (
                                                        <AlertTriangle size={14} color={hasErr ? "#dc2626" : "#d97706"} />
                                                    )}
                                                    <span>
                                                        {isClean
                                                            ? t("Lint 검사 통과 · 모든 수식·구조·레이아웃 정상", "Lint Passed · All formulas, structure, and layouts valid")
                                                            : t(
                                                                  `Lint 검사 결과 · 오류 ${errors}건, 경고 ${warnings}건`,
                                                                  `Lint Check · ${errors} error${errors === 1 ? "" : "s"}, ${warnings} warning${warnings === 1 ? "" : "s"}`,
                                                              )}
                                                    </span>
                                                </div>
                                                {selectedLintIssues.length > 0 && (
                                                    <span style={{display: "inline-flex", alignItems: "center", gap: 4, fontSize: 11, fontWeight: 600}}>
                                                        {lintExpanded ? t("접기", "Hide") : t("세부 보기", "Details")}
                                                        {lintExpanded ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
                                                    </span>
                                                )}
                                            </button>

                                            {selectedLintIssues.length > 0 && lintExpanded && (
                                                <div
                                                    style={{
                                                        borderTop: `1px solid ${stripBorder}`,
                                                        background: "#ffffff",
                                                        display: "flex",
                                                        flexDirection: "column",
                                                    }}
                                                >
                                                    {selectedLintIssues.map((issue, idx) => {
                                                        const isErr = issue.severity === "error";
                                                        return (
                                                            <div
                                                                key={`${issue.unitId}-${issue.code}-${issue.location}-${idx}`}
                                                                style={{
                                                                    padding: "7px 12px",
                                                                    borderTop: idx > 0 ? "1px solid #f4f4f5" : undefined,
                                                                    display: "flex",
                                                                    alignItems: "flex-start",
                                                                    gap: 8,
                                                                    fontSize: 11.5,
                                                                }}
                                                            >
                                                                <span
                                                                    style={{
                                                                        fontFamily: MONO_FONT,
                                                                        fontSize: 10,
                                                                        fontWeight: 700,
                                                                        padding: "1px 5px",
                                                                        borderRadius: 4,
                                                                        flexShrink: 0,
                                                                        marginTop: 1,
                                                                        background: isErr ? "#fef2f2" : "#fffbeb",
                                                                        color: isErr ? "#991b1b" : "#92400e",
                                                                        border: isErr ? "1px solid #fecaca" : "1px solid #fde68a",
                                                                    }}
                                                                >
                                                                    {isErr ? "ERR" : "WARN"}
                                                                </span>
                                                                <div style={{minWidth: 0, flex: 1, display: "flex", flexDirection: "column", gap: 2}}>
                                                                    <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                                                        <code
                                                                            style={{
                                                                                fontFamily: MONO_FONT,
                                                                                fontSize: 11,
                                                                                fontWeight: 700,
                                                                                color: "#09090b",
                                                                            }}
                                                                        >
                                                                            {issue.code}
                                                                        </code>
                                                                        <code
                                                                            style={{
                                                                                fontFamily: MONO_FONT,
                                                                                fontSize: 10.5,
                                                                                color: "#52525b",
                                                                                background: "#f4f4f5",
                                                                                borderRadius: 3,
                                                                                padding: "0 5px",
                                                                            }}
                                                                        >
                                                                            {issue.unitId}
                                                                            {issue.location ? ` · ${issue.location}` : ""}
                                                                        </code>
                                                                    </div>
                                                                    <span style={{color: "#3f3f46", lineHeight: 1.45, wordBreak: "break-word"}}>
                                                                        {issue.message}
                                                                    </span>
                                                                </div>
                                                            </div>
                                                        );
                                                    })}
                                                </div>
                                            )}
                                        </div>
                                    );
                                })()}

                                {/* 3. Per-Unit Diff Cards grouped by unit kind */}
                                {groupedDiffs.length === 0 ? (
                                    <div
                                        style={{
                                            padding: "24px 16px",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 8,
                                            background: "#fafafa",
                                            textAlign: "center",
                                            fontSize: 12.5,
                                            color: "#71717a",
                                        }}
                                    >
                                        {t("이 Worktree에는 아직 기록된 유닛 변경사항이 없습니다.", "No unit changes recorded in this Worktree yet.")}
                                    </div>
                                ) : (
                                    groupedDiffs.map(({kind, diffs}) => {
                                        const kindInfo = UNIT_KIND_META[kind];
                                        return (
                                            <div key={kind} style={{display: "flex", flexDirection: "column", gap: 8}}>
                                                {/* Kind Group Label */}
                                                <div
                                                    style={{
                                                        display: "flex",
                                                        alignItems: "center",
                                                        gap: 6,
                                                        fontSize: 11,
                                                        fontWeight: 700,
                                                        color: "#52525b",
                                                        textTransform: "uppercase",
                                                        letterSpacing: "0.04em",
                                                    }}
                                                >
                                                    <UnitKindIcon kind={kind} size={13} />
                                                    <span>{locale === "en" ? kindInfo.labelEn : kindInfo.labelKo}</span>
                                                    <span
                                                        style={{
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 10.5,
                                                            color: "#71717a",
                                                            background: "#f4f4f5",
                                                            borderRadius: 999,
                                                            padding: "0 6px",
                                                        }}
                                                    >
                                                        {diffs.length}
                                                    </span>
                                                </div>

                                                {/* Individual Unit Diff Cards */}
                                                {diffs.map(ud => {
                                                    const collapseKey = `${selected.worktreeId}:${ud.unitId}`;
                                                    const isCollapsed = Boolean(collapsedUnits[collapseKey]);
                                                    const parsed = ud.details.map(line => parseDiffDetail(line, ud.kind));
                                                    const counters = summarizeUnitDiffCounters(ud, parsed);
                                                    const unitConflicted = conflictUnitSet.has(ud.unitId);
                                                    const extraCount = Math.max(0, ud.changeCount - ud.details.length);

                                                    return (
                                                        <div
                                                            key={ud.unitId}
                                                            style={{
                                                                border: unitConflicted ? "1px solid #fca5a5" : "1px solid #e4e4e7",
                                                                borderRadius: 8,
                                                                overflow: "hidden",
                                                                background: "#ffffff",
                                                            }}
                                                        >
                                                            {/* Card Header */}
                                                            <button
                                                                type="button"
                                                                onClick={() => toggleUnitCollapse(collapseKey)}
                                                                style={{
                                                                    width: "100%",
                                                                    border: "none",
                                                                    borderBottom: isCollapsed ? "none" : "1px solid #e4e4e7",
                                                                    background: "#fafafa",
                                                                    padding: "8px 12px",
                                                                    display: "flex",
                                                                    alignItems: "center",
                                                                    justifyContent: "space-between",
                                                                    gap: 10,
                                                                    cursor: "pointer",
                                                                    textAlign: "left",
                                                                }}
                                                            >
                                                                <div style={{display: "flex", alignItems: "center", gap: 7, minWidth: 0, flexWrap: "wrap"}}>
                                                                    {isCollapsed ? (
                                                                        <ChevronRight size={13} color="#71717a" />
                                                                    ) : (
                                                                        <ChevronDown size={13} color="#71717a" />
                                                                    )}
                                                                    <code
                                                                        style={{
                                                                            fontFamily: MONO_FONT,
                                                                            fontSize: 12,
                                                                            fontWeight: 700,
                                                                            color: "#09090b",
                                                                        }}
                                                                    >
                                                                        {ud.unitId}
                                                                    </code>
                                                                    <span style={{fontSize: 11.5, color: "#52525b"}}>{ud.summary}</span>
                                                                    {unitConflicted && (
                                                                        <span
                                                                            style={{
                                                                                fontSize: 10,
                                                                                fontWeight: 700,
                                                                                color: "#991b1b",
                                                                                background: "#fef2f2",
                                                                                border: "1px solid #fecaca",
                                                                                borderRadius: 999,
                                                                                padding: "0 6px",
                                                                            }}
                                                                        >
                                                                            {t("충돌", "Conflict")}
                                                                        </span>
                                                                    )}
                                                                </div>

                                                                {/* +added / -removed / ~modified Counters */}
                                                                <div
                                                                    style={{
                                                                        display: "inline-flex",
                                                                        alignItems: "center",
                                                                        gap: 5,
                                                                        fontFamily: MONO_FONT,
                                                                        fontSize: 11,
                                                                        fontWeight: 700,
                                                                        flexShrink: 0,
                                                                    }}
                                                                >
                                                                    {counters.added > 0 && (
                                                                        <span
                                                                            style={{
                                                                                color: "#065f46",
                                                                                background: "#ecfdf5",
                                                                                border: "1px solid #a7f3d0",
                                                                                borderRadius: 4,
                                                                                padding: "0 5px",
                                                                            }}
                                                                        >
                                                                            +{counters.added}
                                                                        </span>
                                                                    )}
                                                                    {counters.removed > 0 && (
                                                                        <span
                                                                            style={{
                                                                                color: "#991b1b",
                                                                                background: "#fef2f2",
                                                                                border: "1px solid #fecaca",
                                                                                borderRadius: 4,
                                                                                padding: "0 5px",
                                                                            }}
                                                                        >
                                                                            -{counters.removed}
                                                                        </span>
                                                                    )}
                                                                    {counters.modified > 0 && (
                                                                        <span
                                                                            style={{
                                                                                color: "#27272a",
                                                                                background: "#f4f4f5",
                                                                                border: "1px solid #d4d4d8",
                                                                                borderRadius: 4,
                                                                                padding: "0 5px",
                                                                            }}
                                                                        >
                                                                            ~{counters.modified}
                                                                        </span>
                                                                    )}
                                                                </div>
                                                            </button>

                                                            {/* Diff Lines Body */}
                                                            {!isCollapsed && (
                                                                <div
                                                                    style={{
                                                                        fontFamily: MONO_FONT,
                                                                        fontSize: 11.5,
                                                                        lineHeight: 1.55,
                                                                        display: "flex",
                                                                        flexDirection: "column",
                                                                    }}
                                                                >
                                                                    {parsed.length === 0 ? (
                                                                        <div style={{padding: "8px 12px", background: "#f4f4f5", color: "#52525b"}}>
                                                                            {ud.summary}
                                                                        </div>
                                                                    ) : (
                                                                        parsed.map((entry, idx) => {
                                                                            const borderTop = idx > 0 ? "1px solid #f4f4f5" : undefined;

                                                                            if (entry.kind === "modified" && entry.before !== undefined && entry.after !== undefined) {
                                                                                return (
                                                                                    <div key={idx} style={{borderTop}}>
                                                                                        <div
                                                                                            style={{
                                                                                                display: "flex",
                                                                                                alignItems: "flex-start",
                                                                                                gap: 8,
                                                                                                padding: "3px 12px",
                                                                                                background: "#fef2f2",
                                                                                                color: "#991b1b",
                                                                                            }}
                                                                                        >
                                                                                            <span style={{width: 12, flexShrink: 0, fontWeight: 700, userSelect: "none"}}>-</span>
                                                                                            <span style={{wordBreak: "break-word", overflowWrap: "anywhere"}}>
                                                                                                {entry.prefix && (
                                                                                                    <strong style={{marginRight: 6}}>{entry.prefix}</strong>
                                                                                                )}
                                                                                                {entry.before}
                                                                                            </span>
                                                                                        </div>
                                                                                        <div
                                                                                            style={{
                                                                                                display: "flex",
                                                                                                alignItems: "flex-start",
                                                                                                gap: 8,
                                                                                                padding: "3px 12px",
                                                                                                background: "#ecfdf5",
                                                                                                color: "#065f46",
                                                                                            }}
                                                                                        >
                                                                                            <span style={{width: 12, flexShrink: 0, fontWeight: 700, userSelect: "none"}}>+</span>
                                                                                            <span style={{wordBreak: "break-word", overflowWrap: "anywhere"}}>
                                                                                                {entry.prefix && (
                                                                                                    <strong style={{marginRight: 6}}>{entry.prefix}</strong>
                                                                                                )}
                                                                                                {entry.after}
                                                                                            </span>
                                                                                        </div>
                                                                                    </div>
                                                                                );
                                                                            }

                                                                            const isAdd = entry.kind === "added";
                                                                            const isRem = entry.kind === "removed";
                                                                            const isMod = entry.kind === "modified";
                                                                            const bg = isAdd
                                                                                ? "#ecfdf5"
                                                                                : isRem
                                                                                  ? "#fef2f2"
                                                                                  : "#f4f4f5";
                                                                            const fg = isAdd
                                                                                ? "#065f46"
                                                                                : isRem
                                                                                  ? "#991b1b"
                                                                                  : "#3f3f46";
                                                                            const gutter = isAdd ? "+" : isRem ? "-" : isMod ? "~" : "·";

                                                                            return (
                                                                                <div
                                                                                    key={idx}
                                                                                    style={{
                                                                                        display: "flex",
                                                                                        alignItems: "flex-start",
                                                                                        gap: 8,
                                                                                        padding: "4px 12px",
                                                                                        borderTop,
                                                                                        background: bg,
                                                                                        color: fg,
                                                                                    }}
                                                                                >
                                                                                    <span style={{width: 12, flexShrink: 0, fontWeight: 700, userSelect: "none"}}>
                                                                                        {gutter}
                                                                                    </span>
                                                                                    <span style={{wordBreak: "break-word", overflowWrap: "anywhere"}}>
                                                                                        {entry.prefix && (
                                                                                            <strong style={{marginRight: 6}}>{entry.prefix}</strong>
                                                                                        )}
                                                                                        {entry.prefix
                                                                                            ? (entry.after ?? entry.before ?? entry.text)
                                                                                            : entry.text}
                                                                                    </span>
                                                                                </div>
                                                                            );
                                                                        })
                                                                    )}

                                                                    {extraCount > 0 && (
                                                                        <div
                                                                            style={{
                                                                                padding: "5px 12px",
                                                                                borderTop: "1px solid #e4e4e7",
                                                                                background: "#fafafa",
                                                                                color: "#71717a",
                                                                                fontSize: 11,
                                                                            }}
                                                                        >
                                                                            {t(
                                                                                `+ 외 ${extraCount}개 변경 항목 더 있음`,
                                                                                `+ ${extraCount} more change${extraCount === 1 ? "" : "s"} in this unit`,
                                                                            )}
                                                                        </div>
                                                                    )}
                                                                </div>
                                                            )}
                                                        </div>
                                                    );
                                                })}
                                            </div>
                                        );
                                    })
                                )}
                            </div>
                        </section>
                    </div>
                )}
            </div>
        </div>
    );
}

export default WorktreeReviewModal;
