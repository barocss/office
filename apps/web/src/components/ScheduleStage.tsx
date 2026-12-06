import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, CalendarRange, CheckCircle2, Download, Plus, Trash2} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {ScheduleItemKind} from "@barocss/office-sdk";

export interface ScheduleStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

function dayDiff(a: string, b: string): number {
    const tA = Date.parse(a);
    const tB = Date.parse(b);
    if (Number.isNaN(tA) || Number.isNaN(tB)) return 0;
    return Math.round((tB - tA) / 86_400_000);
}

export default function ScheduleStage({workspace, unit, onMutated}: ScheduleStageProps) {
    const [rev, setRev] = useState(0);
    const [title, setTitle] = useState("");
    const [kind, setKind] = useState<ScheduleItemKind>("task");
    const [startDate, setStartDate] = useState("2026-12-07");
    const [endDate, setEndDate] = useState("2026-12-11");
    const [owner, setOwner] = useState("");
    const [track, setTrack] = useState("Engineering");

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const schedule = useMemo(() => createOffice(workspace).schedule(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => schedule.getSpec(), [schedule, rev]);
    const lint = useMemo(() => schedule.lint(), [schedule, rev]);

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddItem = () => {
        if (!title.trim()) return;
        schedule.upsertItem({
            title: title.trim(),
            kind,
            startDate,
            endDate: kind === "milestone" ? startDate : endDate,
            owner: owner.trim(),
            track: track.trim() || "Engineering",
            color: kind === "milestone" ? "#7c3aed" : kind === "event" ? "#059669" : "#2563eb",
        });
        setTitle("");
        bump();
    };

    const handleExportIcs = () => {
        const blob = new Blob([schedule.exportIcs()], {type: "text/calendar;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${unit.id}.ics`;
        a.click();
        URL.revokeObjectURL(url);
    };

    const minDate = spec.items[0]?.startDate ?? "2026-12-07";
    const maxDate = spec.items.reduce((acc, i) => (i.endDate > acc ? i.endDate : acc), minDate);
    const totalDays = Math.max(14, dayDiff(minDate, maxDate) + 2);

    return (
        <div
            data-testid="schedule-stage"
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
                    <CalendarRange size={16} />
                    <strong style={{fontSize: 14}}>{spec.header.title}</strong>
                    <span style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
                        {spec.header.timezone} · {spec.items.length} items
                    </span>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8}}>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="ICS"
                        exportFilename={`${unit.id}.ics`}
                        exportMime="text/calendar;charset=utf-8"
                        getExportText={() => schedule.exportIcs()}
                    />
                    <button
                        type="button"
                        onClick={handleExportIcs}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            padding: "4px 10px",
                            borderRadius: 6,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-canvas)",
                            color: "var(--ds-text)",
                            fontSize: 12,
                            fontWeight: 600,
                            cursor: "pointer",
                        }}
                    >
                        <Download size={13} /> Export .ics
                    </button>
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
                        {lint.ok && lint.warningCount === 0 ? "Schedule Clean" : `E:${lint.errorCount} W:${lint.warningCount}`}
                    </span>
                </div>
            </div>

            {/* Body */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* Gantt / List View */}
                <div style={{flex: 1, minWidth: 0, overflow: "auto", padding: 16, display: "flex", flexDirection: "column", gap: 10}}>
                    {spec.items.map(item => {
                        const offsetDays = Math.max(0, dayDiff(minDate, item.startDate));
                        const spanDays = Math.max(1, dayDiff(item.startDate, item.endDate) + 1);
                        const leftPct = Math.min(92, (offsetDays / totalDays) * 100);
                        const widthPct = Math.max(6, Math.min(100 - leftPct, (spanDays / totalDays) * 100));
                        return (
                            <div
                                key={item.id}
                                style={{
                                    padding: 12,
                                    borderRadius: 10,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-surface)",
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 8,
                                }}
                            >
                                <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12}}>
                                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                        <span
                                            style={{
                                                padding: "2px 7px",
                                                borderRadius: 999,
                                                background: item.color,
                                                color: "#ffffff",
                                                fontSize: 10.5,
                                                fontWeight: 700,
                                                textTransform: "uppercase",
                                            }}
                                        >
                                            {item.kind}
                                        </span>
                                        <strong style={{fontSize: 13.5}}>{item.title}</strong>
                                        <span style={{fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                                            {item.track}{item.owner ? ` · ${item.owner}` : ""}
                                        </span>
                                    </div>
                                    <div style={{display: "flex", alignItems: "center", gap: 10, fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                                        <code>{item.startDate} → {item.endDate}</code>
                                        <span>{item.progress}%</span>
                                        <button
                                            type="button"
                                            onClick={() => {
                                                schedule.removeItem(item.id);
                                                bump();
                                            }}
                                            style={{border: "none", background: "transparent", color: "var(--ds-text-muted)", cursor: "pointer"}}
                                            title="일정 삭제"
                                        >
                                            <Trash2 size={12} />
                                        </button>
                                    </div>
                                </div>

                                {/* Gantt Bar */}
                                <div style={{position: "relative", height: 18, borderRadius: 6, background: "var(--ds-bg-canvas)", border: "1px solid var(--ds-border)", overflow: "hidden"}}>
                                    <div
                                        style={{
                                            position: "absolute",
                                            left: `${leftPct}%`,
                                            width: `${widthPct}%`,
                                            top: 0,
                                            bottom: 0,
                                            borderRadius: 5,
                                            background: item.color,
                                            opacity: 0.85,
                                        }}
                                    />
                                </div>
                            </div>
                        );
                    })}
                </div>

                {/* Right Add Panel */}
                <aside
                    style={{
                        width: 290,
                        flexShrink: 0,
                        borderLeft: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                        padding: 14,
                        overflowY: "auto",
                        display: "flex",
                        flexDirection: "column",
                        gap: 10,
                        fontSize: 12.5,
                    }}
                >
                    <div style={{fontWeight: 700, fontSize: 12}}>일정 / 마일스톤 추가</div>
                    <select
                        value={kind}
                        onChange={e => setKind(e.target.value as ScheduleItemKind)}
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    >
                        <option value="task">Gantt Task</option>
                        <option value="event">Calendar Event</option>
                        <option value="milestone">Milestone</option>
                    </select>
                    <input
                        value={title}
                        onChange={e => setTitle(e.target.value)}
                        placeholder="일정 제목 (예: v2.2 GA 릴리즈)"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <label style={{display: "flex", flexDirection: "column", gap: 4, fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                        시작일
                        <input
                            type="date"
                            value={startDate}
                            onChange={e => setStartDate(e.target.value)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                        />
                    </label>
                    {kind !== "milestone" && (
                        <label style={{display: "flex", flexDirection: "column", gap: 4, fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                            종료일
                            <input
                                type="date"
                                value={endDate}
                                onChange={e => setEndDate(e.target.value)}
                                style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                            />
                        </label>
                    )}
                    <input
                        value={track}
                        onChange={e => setTrack(e.target.value)}
                        placeholder="트랙 (예: Engineering, Design)"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <input
                        value={owner}
                        onChange={e => setOwner(e.target.value)}
                        placeholder="담당자"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <button
                        type="button"
                        onClick={handleAddItem}
                        style={{display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 5, padding: "7px 10px", borderRadius: 6, border: "none", background: "var(--ds-primary)", color: "var(--ds-primary-fg)", fontWeight: 600, cursor: "pointer"}}
                    >
                        <Plus size={13} /> 일정 추가
                    </button>
                </aside>
            </div>
        </div>
    );
}
