import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, FileText, GripVertical, KanbanSquare, Plus, Search, Trash2} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {IssuePriority, IssueStatus} from "@barocss/office-sdk";

export interface IssueTrackerStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

const COLUMNS: Array<{status: IssueStatus; label: string; accent: string}> = [
    {status: "backlog", label: "Backlog", accent: "#71717a"},
    {status: "todo", label: "To Do", accent: "#2563eb"},
    {status: "in_progress", label: "In Progress", accent: "#d97706"},
    {status: "in_review", label: "In Review", accent: "#7c3aed"},
    {status: "done", label: "Done", accent: "#059669"},
];

const PRIORITY_STYLE: Record<IssuePriority, {bg: string; fg: string}> = {
    urgent: {bg: "#fef2f2", fg: "#dc2626"},
    high: {bg: "#fff7ed", fg: "#ea580c"},
    medium: {bg: "#eff6ff", fg: "#2563eb"},
    low: {bg: "#f4f4f5", fg: "#52525b"},
};

export default function IssueTrackerStage({workspace, unit, onMutated}: IssueTrackerStageProps) {
    const [rev, setRev] = useState(0);
    const [title, setTitle] = useState("");
    const [priority, setPriority] = useState<IssuePriority>("medium");
    const [assignee, setAssignee] = useState("");
    const [points, setPoints] = useState(2);
    const [sprintFilter, setSprintFilter] = useState<string>("all");
    const [priorityFilter, setPriorityFilter] = useState<"all" | IssuePriority>("all");
    const [searchQuery, setSearchQuery] = useState("");
    const [draggedId, setDraggedId] = useState<string | null>(null);
    const [dragOverCol, setDragOverCol] = useState<IssueStatus | null>(null);
    const [showMarkdown, setShowMarkdown] = useState(false);

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const tracker = useMemo(() => createOffice(workspace).issue(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => tracker.getSpec(), [tracker, rev]);
    const lint = useMemo(() => tracker.lint(), [tracker, rev]);

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddIssue = () => {
        if (!title.trim()) return;
        tracker.upsertIssue({
            title: title.trim(),
            status: "todo",
            priority,
            assignee: assignee.trim(),
            points,
            sprintId: spec.sprints[0]?.id ?? "",
        });
        setTitle("");
        bump();
    };

    const filteredIssues = useMemo(() => {
        const q = searchQuery.trim().toLowerCase();
        return spec.issues.filter(item => {
            if (sprintFilter !== "all" && item.sprintId !== sprintFilter) return false;
            if (priorityFilter !== "all" && item.priority !== priorityFilter) return false;
            if (q && !`${item.key} ${item.title} ${item.assignee}`.toLowerCase().includes(q)) return false;
            return true;
        });
    }, [spec.issues, sprintFilter, priorityFilter, searchQuery]);

    const totalPoints = filteredIssues.reduce((acc, i) => acc + i.points, 0);
    const donePoints = filteredIssues.filter(i => i.status === "done").reduce((acc, i) => acc + i.points, 0);
    const completionPct = totalPoints > 0 ? Math.round((donePoints / totalPoints) * 100) : 0;
    const markdownReport = useMemo(() => (showMarkdown ? tracker.exportMarkdown() : ""), [tracker, showMarkdown, rev]);

    const handleDropOnColumn = (targetStatus: IssueStatus, dataTransferId?: string) => {
        const id = dataTransferId || draggedId;
        if (!id) return;
        const existing = spec.issues.find(i => i.id === id);
        if (existing && existing.status !== targetStatus) {
            tracker.moveStatus(id, targetStatus);
            bump();
        }
        setDraggedId(null);
        setDragOverCol(null);
    };

    return (
        <div
            data-testid="issue-stage"
            style={{
                flex: 1,
                minHeight: 0,
                display: "flex",
                flexDirection: "column",
                background: "var(--ds-bg-canvas)",
                color: "var(--ds-text)",
                fontFamily: "var(--ds-font-sans)",
            }}
        >
            {/* Header */}
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    padding: "10px 16px",
                    borderBottom: "1px solid var(--ds-border)",
                    background: "var(--ds-bg-surface)",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 10}}>
                    <KanbanSquare size={16} />
                    <strong style={{fontSize: 14}}>{spec.header.title}</strong>
                    <span style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
                        {spec.header.projectKey} · {spec.issues.length} issues · {donePoints}/{totalPoints} pts
                    </span>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8}}>
                    <button
                        type="button"
                        data-testid="issue-md-preview-btn"
                        onClick={() => setShowMarkdown(v => !v)}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            padding: "4px 9px",
                            borderRadius: 6,
                            border: "1px solid var(--ds-border)",
                            background: showMarkdown ? "var(--ds-primary)" : "var(--ds-bg-canvas)",
                            color: showMarkdown ? "var(--ds-primary-fg)" : "var(--ds-text)",
                            fontSize: 12,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        <FileText size={12} />
                        {showMarkdown ? "Hide MD" : "MD Report"}
                    </button>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="Markdown"
                        exportFilename={`${unit.id}.md`}
                        exportMime="text/markdown;charset=utf-8"
                        getExportText={() => tracker.exportMarkdown()}
                    />
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            padding: "3px 8px",
                            borderRadius: 999,
                            border: "1px solid var(--ds-border)",
                            color: lint.ok && lint.warningCount === 0 ? "#059669" : lint.ok ? "#d97706" : "#dc2626",
                            fontSize: 12,
                            fontWeight: 600,
                        }}
                    >
                        {lint.ok && lint.warningCount === 0 ? <CheckCircle2 size={13} /> : <AlertTriangle size={13} />}
                        {lint.ok && lint.warningCount === 0
                            ? "Sprint Healthy"
                            : `E:${lint.errorCount} W:${lint.warningCount}`}
                    </span>
                </div>
            </div>

            {/* Quick Add Bar */}
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    gap: 8,
                    padding: "10px 16px",
                    borderBottom: "1px solid var(--ds-border)",
                    background: "var(--ds-bg-surface)",
                }}
            >
                <input
                    value={title}
                    onChange={e => setTitle(e.target.value)}
                    onKeyDown={e => {
                        if (e.key === "Enter") handleAddIssue();
                    }}
                    placeholder="새 이슈 제목 입력 후 Enter..."
                    style={{flex: 1, padding: "6px 10px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 13}}
                />
                <select
                    value={priority}
                    onChange={e => setPriority(e.target.value as IssuePriority)}
                    style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12.5}}
                >
                    <option value="urgent">Urgent</option>
                    <option value="high">High</option>
                    <option value="medium">Medium</option>
                    <option value="low">Low</option>
                </select>
                <input
                    value={assignee}
                    onChange={e => setAssignee(e.target.value)}
                    placeholder="담당자"
                    style={{width: 110, padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12.5}}
                />
                <input
                    type="number"
                    min={0}
                    max={21}
                    value={points}
                    onChange={e => setPoints(Number(e.target.value) || 0)}
                    style={{width: 56, padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)", fontSize: 12.5}}
                    title="Story Points"
                />
                <button
                    type="button"
                    onClick={handleAddIssue}
                    style={{display: "inline-flex", alignItems: "center", gap: 4, padding: "6px 12px", borderRadius: 6, border: "none", background: "var(--ds-primary)", color: "var(--ds-primary-fg)", fontWeight: 600, fontSize: 12.5, cursor: "pointer"}}
                >
                    <Plus size={13} /> 이슈 추가
                </button>
            </div>

            {/* Filter & Sprint Progress Bar */}
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 10,
                    padding: "8px 16px",
                    borderBottom: "1px solid var(--ds-border)",
                    background: "var(--ds-bg-canvas)",
                    flexWrap: "wrap",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                    <div style={{position: "relative", display: "inline-flex", alignItems: "center"}}>
                        <Search size={12} style={{position: "absolute", left: 8, color: "var(--ds-text-muted)"}} />
                        <input
                            data-testid="issue-search-input"
                            value={searchQuery}
                            onChange={e => setSearchQuery(e.target.value)}
                            placeholder="이슈·담당자 검색..."
                            style={{
                                width: 170,
                                padding: "4px 8px 4px 26px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                color: "var(--ds-text)",
                                fontSize: 12,
                            }}
                        />
                    </div>
                    {spec.sprints.length > 0 && (
                        <select
                            data-testid="issue-sprint-filter"
                            value={sprintFilter}
                            onChange={e => setSprintFilter(e.target.value)}
                            style={{
                                padding: "4px 8px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                color: "var(--ds-text)",
                                fontSize: 12,
                            }}
                        >
                            <option value="all">All Sprints ({spec.issues.length})</option>
                            {spec.sprints.map(sp => (
                                <option key={sp.id} value={sp.id}>
                                    {sp.name}
                                </option>
                            ))}
                        </select>
                    )}
                    <div style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                        {(["all", "urgent", "high", "medium", "low"] as const).map(p => {
                            const active = priorityFilter === p;
                            return (
                                <button
                                    key={p}
                                    type="button"
                                    data-testid={`issue-priority-filter-${p}`}
                                    onClick={() => setPriorityFilter(p)}
                                    style={{
                                        padding: "3px 8px",
                                        borderRadius: 999,
                                        border: active ? "1px solid var(--ds-primary)" : "1px solid var(--ds-border)",
                                        background: active ? "var(--ds-primary)" : "var(--ds-bg-surface)",
                                        color: active ? "var(--ds-primary-fg)" : "var(--ds-text-secondary)",
                                        fontSize: 11.5,
                                        fontWeight: active ? 600 : 500,
                                        cursor: "pointer",
                                        textTransform: "capitalize",
                                    }}
                                >
                                    {p}
                                </button>
                            );
                        })}
                    </div>
                </div>
                <div style={{display: "inline-flex", alignItems: "center", gap: 8, fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                    <span>Sprint Progress</span>
                    <div style={{width: 96, height: 6, borderRadius: 999, background: "var(--ds-border)", overflow: "hidden"}}>
                        <div style={{width: `${completionPct}%`, height: "100%", background: "#059669", transition: "width 150ms ease"}} />
                    </div>
                    <strong style={{color: "var(--ds-text)"}}>{completionPct}%</strong>
                </div>
            </div>

            {showMarkdown && (
                <div
                    data-testid="issue-md-preview-pane"
                    style={{
                        maxHeight: 210,
                        overflow: "auto",
                        padding: "12px 16px",
                        borderBottom: "1px solid var(--ds-border)",
                        background: "#09090b",
                        color: "#e4e4e7",
                        fontFamily: "monospace",
                        fontSize: 12,
                        whiteSpace: "pre-wrap",
                    }}
                >
                    {markdownReport}
                </div>
            )}

            {/* Kanban Columns */}
            <div
                style={{
                    flex: 1,
                    minHeight: 0,
                    overflow: "auto",
                    padding: 16,
                    display: "grid",
                    gridTemplateColumns: "repeat(5, minmax(220px, 1fr))",
                    gap: 12,
                    alignItems: "start",
                }}
            >
                {COLUMNS.map(col => {
                    const colIssues = filteredIssues.filter(i => i.status === col.status);
                    const isOver = dragOverCol === col.status;
                    return (
                        <div
                            key={col.status}
                            data-testid={`kanban-col-${col.status}`}
                            onDragOver={e => {
                                e.preventDefault();
                                if (dragOverCol !== col.status) setDragOverCol(col.status);
                            }}
                            onDragLeave={() => {
                                if (dragOverCol === col.status) setDragOverCol(null);
                            }}
                            onDrop={e => {
                                e.preventDefault();
                                const dtId = e.dataTransfer?.getData("text/plain");
                                handleDropOnColumn(col.status, dtId);
                            }}
                            style={{
                                borderRadius: 10,
                                border: isOver ? `2px dashed ${col.accent}` : "1px solid var(--ds-border)",
                                background: isOver ? "var(--ds-bg-subtle)" : "var(--ds-bg-surface)",
                                padding: 10,
                                minHeight: 140,
                                display: "flex",
                                flexDirection: "column",
                                gap: 8,
                                transition: "border-color 120ms ease, background 120ms ease",
                            }}
                        >
                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", padding: "2px 4px"}}>
                                <span style={{display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12.5, fontWeight: 700}}>
                                    <span style={{width: 8, height: 8, borderRadius: 999, background: col.accent}} />
                                    {col.label}
                                </span>
                                <span style={{fontSize: 11.5, color: "var(--ds-text-muted)"}}>{colIssues.length}</span>
                            </div>

                            {colIssues.map(item => {
                                const ps = PRIORITY_STYLE[item.priority] ?? PRIORITY_STYLE.medium;
                                return (
                                    <div
                                        key={item.id}
                                        draggable
                                        data-testid={`issue-card-${item.id}`}
                                        onDragStart={e => {
                                            setDraggedId(item.id);
                                            e.dataTransfer?.setData("text/plain", item.id);
                                            if (e.dataTransfer) e.dataTransfer.effectAllowed = "move";
                                        }}
                                        onDragEnd={() => {
                                            setDraggedId(null);
                                            setDragOverCol(null);
                                        }}
                                        style={{
                                            padding: 10,
                                            borderRadius: 8,
                                            border: "1px solid var(--ds-border)",
                                            background: "var(--ds-bg-canvas)",
                                            opacity: draggedId === item.id ? 0.55 : 1,
                                            cursor: "grab",
                                            display: "flex",
                                            flexDirection: "column",
                                            gap: 6,
                                        }}
                                    >
                                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: 11}}>
                                            <span style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                                <GripVertical size={11} style={{color: "var(--ds-text-muted)"}} />
                                                <code style={{color: "var(--ds-text-muted)", fontWeight: 600}}>{item.key}</code>
                                            </span>
                                            <div style={{display: "flex", alignItems: "center", gap: 4}}>
                                                <span style={{padding: "1px 6px", borderRadius: 999, background: ps.bg, color: ps.fg, fontWeight: 700, fontSize: 10.5}}>
                                                    {item.priority}
                                                </span>
                                                <button
                                                    type="button"
                                                    onClick={() => {
                                                        tracker.removeIssue(item.id);
                                                        bump();
                                                    }}
                                                    style={{border: "none", background: "transparent", color: "var(--ds-text-muted)", cursor: "pointer"}}
                                                    title="삭제"
                                                >
                                                    <Trash2 size={11} />
                                                </button>
                                            </div>
                                        </div>
                                        <div style={{fontSize: 13, fontWeight: 600, lineHeight: 1.35}}>{item.title}</div>
                                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                                            <span>{item.assignee || "Unassigned"}</span>
                                            <span>{item.points}pt</span>
                                        </div>
                                        <select
                                            value={item.status}
                                            onChange={e => {
                                                tracker.moveStatus(item.id, e.target.value as IssueStatus);
                                                bump();
                                            }}
                                            style={{marginTop: 2, padding: "4px 6px", borderRadius: 5, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 11.5}}
                                        >
                                            {COLUMNS.map(c => (
                                                <option key={c.status} value={c.status}>{c.label}</option>
                                            ))}
                                        </select>
                                    </div>
                                );
                            })}
                        </div>
                    );
                })}
            </div>
        </div>
    );
}
