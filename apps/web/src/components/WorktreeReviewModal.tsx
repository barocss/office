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
import {Badge, Button, IconButton} from "../ui/index.tsx";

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

const UNIT_KIND_ORDER: OfficeUnitKind[] = [
    "spec",
    "doc",
    "sheet",
    "slide",
    "board",
    "form",
    "database",
    "notebook",
    "workflow",
    "flags",
    "api",
    "timeline",
    "diagram",
    "dashboard",
    "design",
    "issue",
    "schedule",
];

const UNIT_KIND_META: Record<OfficeUnitKind, {labelKo: string; labelEn: string; short: string}> = {
    spec: {labelKo: "기획서 (Specs)", labelEn: "Specs", short: "SPEC"},
    doc: {labelKo: "문서 (Docs)", labelEn: "Docs", short: "DOC"},
    sheet: {labelKo: "시트 (Sheets)", labelEn: "Sheets", short: "SHEET"},
    slide: {labelKo: "슬라이드 (Slides)", labelEn: "Slides", short: "SLIDE"},
    board: {labelKo: "보드 (Boards)", labelEn: "Boards", short: "BOARD"},
    form: {labelKo: "폼 (Forms)", labelEn: "Forms", short: "FORM"},
    database: {labelKo: "데이터베이스 (Database)", labelEn: "Database", short: "DB"},
    notebook: {labelKo: "노트북 (Notebook)", labelEn: "Notebook", short: "NB"},
    workflow: {labelKo: "워크플로우 (Workflow)", labelEn: "Workflow", short: "WF"},
    flags: {labelKo: "피처 플래그 (Flags)", labelEn: "Feature Flags", short: "FLAG"},
    api: {labelKo: "API 스펙 (OpenAPI)", labelEn: "API Spec", short: "API"},
    timeline: {labelKo: "영상 타임라인 (Timeline)", labelEn: "Timeline", short: "TL"},
    diagram: {labelKo: "다이어그램 (Diagram)", labelEn: "Diagram", short: "DIAG"},
    dashboard: {labelKo: "대시보드 (Dashboard)", labelEn: "Dashboard", short: "DASH"},
    design: {labelKo: "디자인 (Design)", labelEn: "Design", short: "DES"},
    issue: {labelKo: "이슈 트래커 (Issues)", labelEn: "Issues", short: "ISS"},
    schedule: {labelKo: "일정표 (Schedule)", labelEn: "Schedule", short: "SCH"},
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
                    background: "var(--ds-bg-surface)",
                    border: "1px solid var(--ds-border)",
                    borderRadius: "var(--ds-radius-lg)",
                    boxShadow: "var(--ds-shadow-modal)",
                    color: "var(--ds-text)",
                }}
                onClick={e => e.stopPropagation()}
                role="dialog"
                aria-modal="true"
                aria-label={t("AI Worktree PR 리뷰 인박스", "AI Worktree PR Review Inbox")}
            >
                {/* Modal Top Header */}
                <div
                    className="files-modal-head"
                    style={{
                        background: "var(--ds-bg-surface)",
                        borderBottom: "1px solid var(--ds-border)",
                        padding: "12px 16px",
                        color: "var(--ds-text)",
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                        <GitPullRequest size={16} style={{color: "var(--ds-text)", flexShrink: 0}} />
                        <strong style={{fontSize: 14, fontWeight: 700, color: "var(--ds-text)", letterSpacing: "-0.01em"}}>
                            {t("AI Worktree 리뷰 인박스", "AI Worktree Review Inbox")}
                        </strong>
                        <Badge mono>
                            {worktrees.length} {t("대기", "pending")}
                        </Badge>
                        {totalConflictingWorktrees > 0 && (
                            <Badge tone="danger">
                                <AlertTriangle size={11} />
                                {t(`충돌 ${totalConflictingWorktrees}건`, `${totalConflictingWorktrees} conflicted`)}
                            </Badge>
                        )}
                    </div>

                    <div style={{display: "flex", alignItems: "center", gap: 6, flexShrink: 0}}>
                        {onRefresh && (
                            <Button
                                variant="secondary"
                                size="xs"
                                icon={<RefreshCw size={12} />}
                                onClick={onRefresh}
                                title={t("Worktree 목록 새로고침", "Refresh Worktree inbox")}
                            >
                                {t("새로고침", "Refresh")}
                            </Button>
                        )}
                        <IconButton size="xs" onClick={onClose} aria-label={t("닫기", "Close")}>
                            <X size={14} />
                        </IconButton>
                    </div>
                </div>

                {/* Body: Empty State or 2-Pane PR Inbox */}
                {worktrees.length === 0 || !selected ? (
                    <div
                        style={{
                            padding: "44px 28px",
                            background: "var(--ds-bg-canvas)",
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
                                borderRadius: "var(--ds-radius-md)",
                                background: "var(--ds-bg-surface)",
                                border: "1px solid var(--ds-border)",
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                color: "var(--ds-text)",
                            }}
                        >
                            <GitBranch size={20} />
                        </div>

                        <div style={{maxWidth: 460, display: "flex", flexDirection: "column", gap: 6}}>
                            <h3 style={{margin: 0, fontSize: 15, fontWeight: 700, color: "var(--ds-text)"}}>
                                {t("검토 대기 중인 AI Worktree 초안이 없습니다", "No pending AI Worktree drafts")}
                            </h3>
                            <p style={{margin: 0, fontSize: 12.5, lineHeight: 1.6, color: "var(--ds-text-secondary)"}}>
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
                                borderRadius: "var(--ds-radius-md)",
                                background: "var(--ds-bg-surface)",
                                border: "1px solid var(--ds-border)",
                                fontFamily: MONO_FONT,
                                fontSize: 11.5,
                                color: "var(--ds-text-secondary)",
                            }}
                        >
                            <span>worktree_create</span>
                            <span style={{color: "var(--ds-text-faint)"}}>→</span>
                            <span>worktree_diff</span>
                            <span style={{color: "var(--ds-text-faint)"}}>→</span>
                            <span>worktree_merge</span>
                        </div>

                        {onRefresh && (
                            <Button
                                variant="primary"
                                size="md"
                                icon={<RefreshCw size={13} />}
                                onClick={onRefresh}
                                style={{marginTop: 4}}
                            >
                                {t("새로고침", "Refresh")}
                            </Button>
                        )}
                    </div>
                ) : (
                    <div
                        style={{
                            display: "flex",
                            flex: 1,
                            minHeight: 460,
                            overflow: "hidden",
                            background: "var(--ds-bg-surface)",
                        }}
                    >
                        {/* Left Pane (260px): Pending Worktree List */}
                        <aside
                            style={{
                                width: 260,
                                flexShrink: 0,
                                borderRight: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-canvas)",
                                display: "flex",
                                flexDirection: "column",
                                overflow: "hidden",
                            }}
                            aria-label={t("대기 중인 Worktree 목록", "Pending Worktree list")}
                        >
                            <div
                                style={{
                                    padding: "9px 12px",
                                    borderBottom: "1px solid var(--ds-border)",
                                    fontSize: 11,
                                    fontWeight: 600,
                                    color: "var(--ds-text-muted)",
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
                                                borderRadius: "var(--ds-radius-sm)",
                                                border: isSelected ? "1px solid var(--ds-primary)" : "1px solid var(--ds-border)",
                                                borderLeft: isSelected ? "3px solid var(--ds-primary)" : "1px solid var(--ds-border)",
                                                background: isSelected ? "var(--ds-bg-surface)" : "var(--ds-bg-canvas)",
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
                                                    color: "var(--ds-text)",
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
                                                <Badge style={{maxWidth: 140, overflow: "hidden"}}>
                                                    <Bot size={11} style={{flexShrink: 0}} />
                                                    <span style={{overflow: "hidden", textOverflow: "ellipsis"}}>{wt.author}</span>
                                                </Badge>
                                                <span
                                                    style={{
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 11,
                                                        color: "var(--ds-text-muted)",
                                                        flexShrink: 0,
                                                    }}
                                                >
                                                    {changedUnitsCount} {t("유닛", changedUnitsCount === 1 ? "unit" : "units")}
                                                </span>
                                            </div>

                                            {/* Status Badges: Lint + Conflict */}
                                            <div style={{display: "flex", alignItems: "center", flexWrap: "wrap", gap: 5}}>
                                                {lintOk ? (
                                                    <Badge tone="success" dot>
                                                        Lint OK
                                                    </Badge>
                                                ) : (
                                                    <Badge tone={lintWarnOnly ? "warn" : "danger"} dot>
                                                        {totalLintIssues} {totalLintIssues === 1 ? "issue" : "issues"}
                                                    </Badge>
                                                )}

                                                {wtConflicts && (
                                                    <Badge tone="danger">
                                                        <AlertTriangle size={10} />
                                                        {wtConflictCount > 0
                                                            ? t(`충돌 ${wtConflictCount}`, `${wtConflictCount} conflict${wtConflictCount > 1 ? "s" : ""}`)
                                                            : t("충돌", "Conflict")}
                                                    </Badge>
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
                                background: "var(--ds-bg-surface)",
                            }}
                        >
                            {/* PR Header + Action Bar */}
                            <div
                                style={{
                                    padding: "14px 18px",
                                    borderBottom: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-surface)",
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
                                                    color: "var(--ds-text)",
                                                    lineHeight: 1.3,
                                                    wordBreak: "break-word",
                                                }}
                                            >
                                                {selected.title}
                                            </h3>
                                            <Badge
                                                tone={
                                                    selectedHasConflicts
                                                        ? "danger"
                                                        : selected.lint.ok
                                                          ? "success"
                                                          : "warn"
                                                }
                                                dot
                                            >
                                                {selectedHasConflicts
                                                    ? t("충돌 확인 필요", "Needs Resolution")
                                                    : selected.lint.ok
                                                      ? t("병합 가능", "Ready to Merge")
                                                      : t("Lint 오류 있음", "Lint Errors")}
                                            </Badge>
                                        </div>

                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                flexWrap: "wrap",
                                                gap: 8,
                                                fontSize: 11.5,
                                                color: "var(--ds-text-muted)",
                                            }}
                                        >
                                            <span
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    color: "var(--ds-text)",
                                                    fontWeight: 600,
                                                }}
                                            >
                                                <Bot size={12} style={{color: "var(--ds-text-muted)"}} />
                                                {selected.author}
                                            </span>
                                            <span style={{color: "var(--ds-border-strong)"}}>·</span>
                                            <Badge mono style={{height: 20, padding: "0 5px"}}>
                                                {selected.worktreeId}
                                            </Badge>
                                            <span style={{color: "var(--ds-border-strong)"}}>·</span>
                                            <span>{formatTimestamp(selected.createdAt, locale)}</span>
                                            <span style={{color: "var(--ds-border-strong)"}}>·</span>
                                            <span style={{fontFamily: MONO_FONT, fontSize: 11}}>
                                                {selected.unitDiffs.length} {t("유닛", "units")} · {selectedTotalChanges}{" "}
                                                {t("변경", "changes")}
                                            </span>
                                        </div>
                                    </div>
                                </div>

                                {/* Top Action Bar */}
                                <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                                    <Button
                                        variant="primary"
                                        size="sm"
                                        icon={<GitMerge size={13} />}
                                        onClick={() => onMerge(selected.worktreeId)}
                                    >
                                        {t("병합 승인 (Merge)", "Approve & Merge")}
                                    </Button>

                                    {selectedHasConflicts && (
                                        <Button
                                            variant="danger"
                                            size="sm"
                                            icon={<ShieldAlert size={13} />}
                                            onClick={() => onMerge(selected.worktreeId, true)}
                                            title={t(
                                                "충돌을 무시하고 현재 Worktree 변경사항으로 라이브 워크스페이스를 덮어씁니다",
                                                "Override live conflicts with this Worktree's changes",
                                            )}
                                        >
                                            {t("강제 병합 (Force)", "Force Merge")}
                                        </Button>
                                    )}

                                    <Button
                                        variant="danger"
                                        size="sm"
                                        icon={<Trash2 size={12} />}
                                        style={{marginLeft: "auto"}}
                                        onClick={() => onDiscard(selected.worktreeId)}
                                    >
                                        {t("초안 거절 (Discard)", "Discard Draft")}
                                    </Button>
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
                                            border: "1px solid var(--ds-danger-border)",
                                            background: "var(--ds-danger-bg)",
                                            borderRadius: "var(--ds-radius-md)",
                                            overflow: "hidden",
                                        }}
                                    >
                                        <div
                                            style={{
                                                padding: "9px 12px",
                                                borderBottom: selectedConflicts.length > 0 ? "1px solid var(--ds-danger-border)" : undefined,
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 7, color: "var(--ds-danger)"}}>
                                                <AlertTriangle size={14} style={{flexShrink: 0}} />
                                                <strong style={{fontSize: 12.5}}>
                                                    {t("3-Way 병합 충돌 감지", "3-Way Merge Conflicts Detected")}
                                                </strong>
                                                {selectedConflicts.length > 0 && (
                                                    <Badge tone="danger" mono>
                                                        {selectedConflicts.length}
                                                    </Badge>
                                                )}
                                            </div>
                                            <span style={{fontSize: 11, color: "var(--ds-danger)"}}>
                                                {t("일반 병합 차단됨 · 강제 병합 또는 거절 필요", "Standard merge blocked · Force or discard")}
                                            </span>
                                        </div>

                                        {selectedConflicts.length > 0 ? (
                                            <div style={{padding: "8px 12px", display: "flex", flexDirection: "column", gap: 7}}>
                                                {selectedConflicts.map((c, idx) => (
                                                    <div
                                                        key={`${c.unitId}-${idx}`}
                                                        style={{
                                                            background: "var(--ds-bg-surface)",
                                                            border: "1px solid var(--ds-danger-border)",
                                                            borderRadius: "var(--ds-radius-sm)",
                                                            padding: "8px 10px",
                                                            display: "flex",
                                                            flexDirection: "column",
                                                            gap: 4,
                                                        }}
                                                    >
                                                        <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                                            <Badge tone="danger" mono>
                                                                <UnitKindIcon kind={c.kind} size={11} />
                                                                {UNIT_KIND_META[c.kind]?.short ?? c.kind.toUpperCase()}
                                                            </Badge>
                                                            <code
                                                                style={{
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 11.5,
                                                                    fontWeight: 700,
                                                                    color: "var(--ds-text)",
                                                                }}
                                                            >
                                                                {c.unitId}
                                                            </code>
                                                            <span
                                                                style={{
                                                                    marginLeft: "auto",
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 10.5,
                                                                    color: "var(--ds-text-muted)",
                                                                }}
                                                            >
                                                                base:{c.baseFingerprint.slice(0, 8)} → live:{c.liveFingerprint.slice(0, 8)}
                                                            </span>
                                                        </div>
                                                        <div style={{fontSize: 12, color: "var(--ds-danger)", lineHeight: 1.45}}>
                                                            {c.reason}
                                                        </div>
                                                    </div>
                                                ))}
                                            </div>
                                        ) : (
                                            <div style={{padding: "8px 12px", fontSize: 12, color: "var(--ds-danger)"}}>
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

                                    const stripBorder = isClean
                                        ? "var(--ds-success-border)"
                                        : hasErr
                                          ? "var(--ds-danger-border)"
                                          : "var(--ds-warn-border)";
                                    const stripBg = isClean
                                        ? "var(--ds-success-bg)"
                                        : hasErr
                                          ? "var(--ds-danger-bg)"
                                          : "var(--ds-warn-bg)";
                                    const stripText = isClean
                                        ? "var(--ds-success)"
                                        : hasErr
                                          ? "var(--ds-danger)"
                                          : "var(--ds-warn)";

                                    return (
                                        <div
                                            style={{
                                                border: `1px solid ${stripBorder}`,
                                                background: stripBg,
                                                borderRadius: "var(--ds-radius-md)",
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
                                                        <CheckCircle2 size={14} style={{color: "var(--ds-success)"}} />
                                                    ) : (
                                                        <AlertTriangle size={14} style={{color: hasErr ? "var(--ds-danger)" : "var(--ds-warn)"}} />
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
                                                        background: "var(--ds-bg-surface)",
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
                                                                    borderTop: idx > 0 ? "1px solid var(--ds-border-subtle)" : undefined,
                                                                    display: "flex",
                                                                    alignItems: "flex-start",
                                                                    gap: 8,
                                                                    fontSize: 11.5,
                                                                }}
                                                            >
                                                                <Badge tone={isErr ? "danger" : "warn"} mono style={{marginTop: 1}}>
                                                                    {isErr ? "ERR" : "WARN"}
                                                                </Badge>
                                                                <div style={{minWidth: 0, flex: 1, display: "flex", flexDirection: "column", gap: 2}}>
                                                                    <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                                                        <code
                                                                            style={{
                                                                                fontFamily: MONO_FONT,
                                                                                fontSize: 11,
                                                                                fontWeight: 700,
                                                                                color: "var(--ds-text)",
                                                                            }}
                                                                        >
                                                                            {issue.code}
                                                                        </code>
                                                                        <Badge mono style={{height: 18, padding: "0 5px"}}>
                                                                            {issue.unitId}
                                                                            {issue.location ? ` · ${issue.location}` : ""}
                                                                        </Badge>
                                                                    </div>
                                                                    <span style={{color: "var(--ds-text-secondary)", lineHeight: 1.45, wordBreak: "break-word"}}>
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
                                            border: "1px solid var(--ds-border)",
                                            borderRadius: "var(--ds-radius-md)",
                                            background: "var(--ds-bg-canvas)",
                                            textAlign: "center",
                                            fontSize: 12.5,
                                            color: "var(--ds-text-muted)",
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
                                                        color: "var(--ds-text-muted)",
                                                        textTransform: "uppercase",
                                                        letterSpacing: "0.04em",
                                                    }}
                                                >
                                                    <UnitKindIcon kind={kind} size={13} />
                                                    <span>{locale === "en" ? kindInfo.labelEn : kindInfo.labelKo}</span>
                                                    <Badge mono style={{height: 18, padding: "0 6px"}}>
                                                        {diffs.length}
                                                    </Badge>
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
                                                                border: unitConflicted
                                                                    ? "1px solid var(--ds-danger-border)"
                                                                    : "1px solid var(--ds-border)",
                                                                borderRadius: "var(--ds-radius-md)",
                                                                overflow: "hidden",
                                                                background: "var(--ds-bg-surface)",
                                                            }}
                                                        >
                                                            {/* Card Header */}
                                                            <button
                                                                type="button"
                                                                onClick={() => toggleUnitCollapse(collapseKey)}
                                                                style={{
                                                                    width: "100%",
                                                                    border: "none",
                                                                    borderBottom: isCollapsed ? "none" : "1px solid var(--ds-border)",
                                                                    background: "var(--ds-bg-canvas)",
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
                                                                        <ChevronRight size={13} style={{color: "var(--ds-text-muted)"}} />
                                                                    ) : (
                                                                        <ChevronDown size={13} style={{color: "var(--ds-text-muted)"}} />
                                                                    )}
                                                                    <code
                                                                        style={{
                                                                            fontFamily: MONO_FONT,
                                                                            fontSize: 12,
                                                                            fontWeight: 700,
                                                                            color: "var(--ds-text)",
                                                                        }}
                                                                    >
                                                                        {ud.unitId}
                                                                    </code>
                                                                    <span style={{fontSize: 11.5, color: "var(--ds-text-muted)"}}>{ud.summary}</span>
                                                                    {unitConflicted && (
                                                                        <Badge tone="danger">
                                                                            {t("충돌", "Conflict")}
                                                                        </Badge>
                                                                    )}
                                                                </div>

                                                                {/* +added / -removed / ~modified Counters */}
                                                                <div
                                                                    style={{
                                                                        display: "inline-flex",
                                                                        alignItems: "center",
                                                                        gap: 5,
                                                                        flexShrink: 0,
                                                                    }}
                                                                >
                                                                    {counters.added > 0 && (
                                                                        <Badge tone="success" mono style={{height: 19, padding: "0 5px"}}>
                                                                            +{counters.added}
                                                                        </Badge>
                                                                    )}
                                                                    {counters.removed > 0 && (
                                                                        <Badge tone="danger" mono style={{height: 19, padding: "0 5px"}}>
                                                                            -{counters.removed}
                                                                        </Badge>
                                                                    )}
                                                                    {counters.modified > 0 && (
                                                                        <Badge tone="neutral" mono style={{height: 19, padding: "0 5px"}}>
                                                                            ~{counters.modified}
                                                                        </Badge>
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
                                                                        <div style={{padding: "8px 12px", background: "var(--ds-bg-subtle)", color: "var(--ds-text-muted)"}}>
                                                                            {ud.summary}
                                                                        </div>
                                                                    ) : (
                                                                        parsed.map((entry, idx) => {
                                                                            const borderTop = idx > 0 ? "1px solid var(--ds-border-subtle)" : undefined;

                                                                            if (entry.kind === "modified" && entry.before !== undefined && entry.after !== undefined) {
                                                                                return (
                                                                                    <div key={idx} style={{borderTop}}>
                                                                                        <div
                                                                                            style={{
                                                                                                display: "flex",
                                                                                                alignItems: "flex-start",
                                                                                                gap: 8,
                                                                                                padding: "3px 12px",
                                                                                                background: "var(--ds-danger-bg)",
                                                                                                color: "var(--ds-danger)",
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
                                                                                                background: "var(--ds-success-bg)",
                                                                                                color: "var(--ds-success)",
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
                                                                                ? "var(--ds-success-bg)"
                                                                                : isRem
                                                                                  ? "var(--ds-danger-bg)"
                                                                                  : "var(--ds-bg-subtle)";
                                                                            const fg = isAdd
                                                                                ? "var(--ds-success)"
                                                                                : isRem
                                                                                  ? "var(--ds-danger)"
                                                                                  : "var(--ds-text-secondary)";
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
                                                                                borderTop: "1px solid var(--ds-border)",
                                                                                background: "var(--ds-bg-canvas)",
                                                                                color: "var(--ds-text-muted)",
                                                                                fontSize: 11,
                                                                            }}
                                                                        >
                                                                            {t(
                                                                                `+ 외 ${extraCount}개 변경 항목 더 있음`,
                                                                                `+ ${extraCount} more change${extraCount === 1 ? "" : "s"} in this unit`,
                                                                            )}
                                                                        </div>
                                                                    )}

                                                                    {(ud.beforeSvg || ud.afterSvg) && (
                                                                        <div
                                                                            data-testid={`worktree-svg-diff-${ud.unitId}`}
                                                                            style={{
                                                                                borderTop: "1px solid var(--ds-border)",
                                                                                padding: 10,
                                                                                background: "var(--ds-bg-canvas)",
                                                                                display: "grid",
                                                                                gridTemplateColumns:
                                                                                    ud.beforeSvg && ud.afterSvg
                                                                                        ? "repeat(2, minmax(0, 1fr))"
                                                                                        : "minmax(0, 1fr)",
                                                                                gap: 10,
                                                                            }}
                                                                        >
                                                                            {ud.beforeSvg && (
                                                                                <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                                                                    <span style={{fontSize: 10.5, fontWeight: 700, color: "var(--ds-danger)"}}>
                                                                                        BEFORE (Live)
                                                                                    </span>
                                                                                    <div style={{background: "#ffffff", borderRadius: 6, border: "1px solid var(--ds-border)", padding: 6}}>
                                                                                        <img
                                                                                            src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(ud.beforeSvg)}`}
                                                                                            alt={`${ud.unitId} before SVG`}
                                                                                            style={{width: "100%", maxHeight: 170, objectFit: "contain"}}
                                                                                        />
                                                                                    </div>
                                                                                </div>
                                                                            )}
                                                                            {ud.afterSvg && (
                                                                                <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                                                                    <span style={{fontSize: 10.5, fontWeight: 700, color: "var(--ds-success)"}}>
                                                                                        AFTER (Worktree Draft)
                                                                                    </span>
                                                                                    <div style={{background: "#ffffff", borderRadius: 6, border: "1px solid var(--ds-border)", padding: 6}}>
                                                                                        <img
                                                                                            src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(ud.afterSvg)}`}
                                                                                            alt={`${ud.unitId} after SVG`}
                                                                                            style={{width: "100%", maxHeight: 170, objectFit: "contain"}}
                                                                                        />
                                                                                    </div>
                                                                                </div>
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
