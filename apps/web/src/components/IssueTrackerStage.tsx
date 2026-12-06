import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CheckCircle2, KanbanSquare, Plus, Trash2} from "lucide-react";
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

    const totalPoints = spec.issues.reduce((acc, i) => acc + i.points, 0);
    const donePoints = spec.issues.filter(i => i.status === "done").reduce((acc, i) => acc + i.points, 0);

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
                    const colIssues = spec.issues.filter(i => i.status === col.status);
                    return (
                        <div
                            key={col.status}
                            style={{
                                borderRadius: 10,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                padding: 10,
                                display: "flex",
                                flexDirection: "column",
                                gap: 8,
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
                                        style={{
                                            padding: 10,
                                            borderRadius: 8,
                                            border: "1px solid var(--ds-border)",
                                            background: "var(--ds-bg-canvas)",
                                            display: "flex",
                                            flexDirection: "column",
                                            gap: 6,
                                        }}
                                    >
                                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: 11}}>
                                            <code style={{color: "var(--ds-text-muted)", fontWeight: 600}}>{item.key}</code>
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
