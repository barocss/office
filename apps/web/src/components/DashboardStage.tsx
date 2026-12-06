import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, BarChart3, CheckCircle2, Plus, Trash2} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import {NonDocStageActions} from "./NonDocStageActions.tsx";
import type {DashboardStatusTone, DashboardWidgetKind} from "@barocss/office-sdk";

export interface DashboardStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

const TONE_COLORS: Record<DashboardStatusTone, {bg: string; fg: string}> = {
    ok: {bg: "#ecfdf5", fg: "#059669"},
    warn: {bg: "#fffbeb", fg: "#d97706"},
    danger: {bg: "#fef2f2", fg: "#dc2626"},
    neutral: {bg: "#f4f4f5", fg: "#52525b"},
};

export default function DashboardStage({workspace, unit, onMutated}: DashboardStageProps) {
    const [rev, setRev] = useState(0);
    const [kind, setKind] = useState<DashboardWidgetKind>("kpi");
    const [title, setTitle] = useState("");
    const [value, setValue] = useState("");
    const [delta, setDelta] = useState("");
    const [sourceUnitId, setSourceUnitId] = useState("");
    const [sourceRef, setSourceRef] = useState("");

    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return unsub;
    }, [unit]);

    const dash = useMemo(() => createOffice(workspace).dashboard(unit.id), [workspace, unit.id, rev]);
    const spec = useMemo(() => dash.getSpec(), [dash, rev]);
    const widgets = useMemo(() => dash.resolveWidgets(), [dash, rev]);
    const lint = useMemo(() => dash.lint(), [dash, rev]);

    const bump = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const handleAddWidget = () => {
        const wTitle = title.trim() || "New Metric";
        dash.upsertWidget({
            kind,
            title: wTitle,
            colSpan: kind === "kpi" || kind === "status" ? 4 : 6,
            value: value.trim() || (kind === "kpi" ? "₩145M" : "Operational"),
            delta: delta.trim(),
            ...(sourceUnitId.trim() ? {sourceUnitId: sourceUnitId.trim()} : {}),
            ...(sourceRef.trim() ? {sourceRef: sourceRef.trim()} : {}),
            ...(kind === "bar_chart" || kind === "line_chart"
                ? {
                      data: [
                          {label: "Q1", value: 42},
                          {label: "Q2", value: 58},
                          {label: "Q3", value: 71},
                          {label: "Q4", value: 94},
                      ],
                  }
                : {}),
        });
        setTitle("");
        setValue("");
        setDelta("");
        bump();
    };

    return (
        <div
            data-testid="dashboard-stage"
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
                    <BarChart3 size={16} />
                    <strong style={{fontSize: 14}}>{spec.header.title}</strong>
                    <span style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
                        12-Col Live Grid · {widgets.length} widgets
                    </span>
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 8}}>
                    <NonDocStageActions
                        workspace={workspace}
                        unitId={unit.id}
                        exportLabel="JSON"
                        exportFilename={`${unit.id}.json`}
                        exportMime="application/json;charset=utf-8"
                        getExportText={() => JSON.stringify(widgets, null, 2)}
                    />
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            padding: "3px 8px",
                            borderRadius: 999,
                            border: "1px solid var(--ds-border)",
                            color: lint.ok ? "#059669" : "#dc2626",
                            fontSize: 12,
                            fontWeight: 600,
                        }}
                    >
                        {lint.ok ? <CheckCircle2 size={13} /> : <AlertTriangle size={13} />}
                        {lint.ok ? "Bindings Healthy" : `Errors: ${lint.errorCount}`}
                    </span>
                </div>
            </div>

            {/* Body */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* 12-Col Grid */}
                <div style={{flex: 1, minWidth: 0, overflow: "auto", padding: 16}}>
                    <div
                        style={{
                            display: "grid",
                            gridTemplateColumns: "repeat(12, minmax(0, 1fr))",
                            gap: 12,
                        }}
                    >
                        {widgets.map(w => {
                            const maxVal = Math.max(1, ...w.data.map(d => d.value));
                            const tone = TONE_COLORS[w.statusTone] ?? TONE_COLORS.ok;
                            return (
                                <div
                                    key={w.id}
                                    style={{
                                        gridColumn: `span ${w.colSpan}`,
                                        padding: 14,
                                        borderRadius: 10,
                                        border: "1px solid var(--ds-border)",
                                        background: "var(--ds-bg-surface)",
                                        display: "flex",
                                        flexDirection: "column",
                                        gap: 8,
                                    }}
                                >
                                    <div style={{display: "flex", justifyContent: "space-between", alignItems: "center"}}>
                                        <span style={{fontSize: 12, fontWeight: 600, color: "var(--ds-text-muted)"}}>
                                            {w.title}
                                        </span>
                                        <button
                                            type="button"
                                            onClick={() => {
                                                dash.removeWidget(w.id);
                                                bump();
                                            }}
                                            style={{border: "none", background: "transparent", color: "var(--ds-text-muted)", cursor: "pointer"}}
                                            title="위젯 삭제"
                                        >
                                            <Trash2 size={12} />
                                        </button>
                                    </div>

                                    {w.kind === "kpi" && (
                                        <div>
                                            <div style={{fontSize: 26, fontWeight: 700, letterSpacing: "-0.02em"}}>
                                                {w.resolvedValue || "-"}
                                            </div>
                                            {w.delta && (
                                                <div style={{fontSize: 12, color: "#059669", fontWeight: 600, marginTop: 2}}>
                                                    {w.delta}
                                                </div>
                                            )}
                                            {w.sourceUnitId && w.sourceRef && (
                                                <div style={{fontSize: 10.5, color: w.bindingError ? "#dc2626" : "var(--ds-text-muted)", marginTop: 4}}>
                                                    Live: <code>{w.sourceUnitId}!{w.sourceRef}</code>
                                                </div>
                                            )}
                                        </div>
                                    )}

                                    {w.kind === "status" && (
                                        <div
                                            style={{
                                                display: "inline-flex",
                                                alignSelf: "flex-start",
                                                padding: "4px 10px",
                                                borderRadius: 999,
                                                background: tone.bg,
                                                color: tone.fg,
                                                fontSize: 12.5,
                                                fontWeight: 700,
                                            }}
                                        >
                                            {w.resolvedValue || "OK"}
                                        </div>
                                    )}

                                    {(w.kind === "bar_chart" || w.kind === "line_chart") && (
                                        <div style={{display: "flex", alignItems: "flex-end", gap: 10, height: 110, paddingTop: 8}}>
                                            {w.data.map((pt, idx) => (
                                                <div
                                                    key={idx}
                                                    style={{flex: 1, display: "flex", flexDirection: "column", alignItems: "center", gap: 4}}
                                                >
                                                    <div
                                                        style={{
                                                            width: "100%",
                                                            maxWidth: 42,
                                                            height: `${Math.max(10, Math.round((pt.value / maxVal) * 80))}px`,
                                                            borderRadius: 5,
                                                            background: "var(--ds-primary)",
                                                        }}
                                                        title={`${pt.label}: ${pt.value}`}
                                                    />
                                                    <span style={{fontSize: 10.5, color: "var(--ds-text-muted)"}}>
                                                        {pt.label}
                                                    </span>
                                                </div>
                                            ))}
                                        </div>
                                    )}
                                </div>
                            );
                        })}
                    </div>
                </div>

                {/* Right Panel */}
                <aside
                    style={{
                        width: 300,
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
                    <div style={{fontWeight: 700, fontSize: 12}}>위젯 추가</div>
                    <select
                        value={kind}
                        onChange={e => setKind(e.target.value as DashboardWidgetKind)}
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    >
                        <option value="kpi">KPI Card</option>
                        <option value="bar_chart">Bar Chart</option>
                        <option value="line_chart">Line Chart</option>
                        <option value="status">Status Badge</option>
                    </select>
                    <input
                        value={title}
                        onChange={e => setTitle(e.target.value)}
                        placeholder="위젯 제목 (예: Q4 총 매출)"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <input
                        value={value}
                        onChange={e => setValue(e.target.value)}
                        placeholder="기본 표시 값 (예: ₩145,000,000)"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <input
                        value={delta}
                        onChange={e => setDelta(e.target.value)}
                        placeholder="변동폭 (선택, 예: +24% YoY)"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <input
                        value={sourceUnitId}
                        onChange={e => setSourceUnitId(e.target.value)}
                        placeholder="연동 시트 ID (선택, 예: sheet-q4-rev)"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <input
                        value={sourceRef}
                        onChange={e => setSourceRef(e.target.value)}
                        placeholder="연동 셀 (선택, 예: B5)"
                        style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-canvas)", color: "var(--ds-text)"}}
                    />
                    <button
                        type="button"
                        onClick={handleAddWidget}
                        style={{display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 5, padding: "7px 10px", borderRadius: 6, border: "none", background: "var(--ds-primary)", color: "var(--ds-primary-fg)", fontWeight: 600, cursor: "pointer"}}
                    >
                        <Plus size={13} /> 위젯 추가
                    </button>
                </aside>
            </div>
        </div>
    );
}
