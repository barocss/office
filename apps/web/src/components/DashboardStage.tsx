import {useEffect, useMemo, useState} from "react";
import {AlertTriangle, BarChart3, CheckCircle2, Link2, Plus, Trash2} from "lucide-react";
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
        const unsubUnit = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        const unsubMeta = workspace.subscribeMeta(() => setRev(r => r + 1));
        return () => {
            unsubUnit();
            unsubMeta();
        };
    }, [workspace, unit]);

    const sheetUnits = useMemo(
        () => workspace.listUnits().filter(u => u.kind === "sheet"),
        [workspace, rev],
    );

    const liveCellPreview = useMemo(() => {
        if (!sourceUnitId.trim() || !sourceRef.trim()) return null;
        try {
            const val = createOffice(workspace).sheet(sourceUnitId.trim()).evaluateCell(sourceRef.trim().toUpperCase());
            return val === null || val === undefined || val === "" ? "(empty)" : String(val);
        } catch {
            return null;
        }
    }, [workspace, sourceUnitId, sourceRef, rev]);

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

                                    {w.kind === "bar_chart" && w.data.length > 0 && (
                                        <svg
                                            data-testid="dashboard-svg-bar-chart"
                                            viewBox="0 0 360 132"
                                            style={{width: "100%", height: 132, overflow: "visible"}}
                                            role="img"
                                            aria-label={`${w.title} bar chart`}
                                        >
                                            {[24, 58, 92].map(y => (
                                                <line key={y} x1="12" y1={y} x2="348" y2={y} stroke="#e4e4e7" strokeDasharray="3 3" />
                                            ))}
                                            {w.data.map((pt, idx) => {
                                                const slot = 336 / w.data.length;
                                                const barW = Math.min(44, slot * 0.56);
                                                const x = 12 + idx * slot + (slot - barW) / 2;
                                                const h = Math.max(8, Math.round((pt.value / maxVal) * 76));
                                                const y = 104 - h;
                                                return (
                                                    <g key={idx}>
                                                        <rect x={x} y={y} width={barW} height={h} rx={5} fill="#18181b" />
                                                        <text x={x + barW / 2} y={y - 5} textAnchor="middle" fontSize="10" fontWeight="600" fill="#52525b">
                                                            {pt.value}
                                                        </text>
                                                        <text x={x + barW / 2} y={122} textAnchor="middle" fontSize="10.5" fill="#71717a">
                                                            {pt.label}
                                                        </text>
                                                    </g>
                                                );
                                            })}
                                        </svg>
                                    )}

                                    {w.kind === "line_chart" && w.data.length > 0 && (() => {
                                        const pts = w.data.map((pt, idx) => {
                                            const x = w.data.length === 1 ? 180 : 24 + (idx * 312) / (w.data.length - 1);
                                            const y = 100 - Math.round((pt.value / maxVal) * 74);
                                            return {x, y, label: pt.label, value: pt.value};
                                        });
                                        const linePath = pts.map(p => `${p.x},${p.y}`).join(" ");
                                        const areaPath = `24,104 ${linePath} ${pts[pts.length - 1].x},104`;
                                        return (
                                            <svg
                                                data-testid="dashboard-svg-line-chart"
                                                viewBox="0 0 360 132"
                                                style={{width: "100%", height: 132, overflow: "visible"}}
                                                role="img"
                                                aria-label={`${w.title} line chart`}
                                            >
                                                {[26, 65, 104].map(y => (
                                                    <line key={y} x1="16" y1={y} x2="344" y2={y} stroke="#e4e4e7" strokeDasharray="3 3" />
                                                ))}
                                                <polygon points={areaPath} fill="rgba(37, 99, 235, 0.12)" />
                                                <polyline points={linePath} fill="none" stroke="#2563eb" strokeWidth="2.5" strokeLinejoin="round" strokeLinecap="round" />
                                                {pts.map((p, idx) => (
                                                    <g key={idx}>
                                                        <circle cx={p.x} cy={p.y} r="4" fill="#ffffff" stroke="#2563eb" strokeWidth="2" />
                                                        <text x={p.x} y={p.y - 8} textAnchor="middle" fontSize="10" fontWeight="600" fill="#1d4ed8">
                                                            {p.value}
                                                        </text>
                                                        <text x={p.x} y={122} textAnchor="middle" fontSize="10.5" fill="#71717a">
                                                            {p.label}
                                                        </text>
                                                    </g>
                                                ))}
                                            </svg>
                                        );
                                    })()}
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
                    <div
                        style={{
                            padding: 10,
                            borderRadius: 8,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-canvas)",
                            display: "flex",
                            flexDirection: "column",
                            gap: 7,
                        }}
                    >
                        <div style={{display: "flex", alignItems: "center", gap: 5, fontSize: 11.5, fontWeight: 700, color: "var(--ds-text-secondary)"}}>
                            <Link2 size={12} /> SheetUnit 실시간 셀 바인딩
                        </div>
                        <select
                            data-testid="dashboard-sheet-picker"
                            value={sourceUnitId}
                            onChange={e => setSourceUnitId(e.target.value)}
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 12}}
                        >
                            <option value="">연동 시트 선택 안 함 (정적 값)</option>
                            {sheetUnits.map(su => (
                                <option key={su.id} value={su.id}>
                                    {su.title} ({su.id})
                                </option>
                            ))}
                        </select>
                        <input
                            data-testid="dashboard-cell-ref-input"
                            value={sourceRef}
                            onChange={e => setSourceRef(e.target.value)}
                            placeholder="연동 셀 (예: B5)"
                            style={{padding: "6px 8px", borderRadius: 6, border: "1px solid var(--ds-border)", background: "var(--ds-bg-surface)", color: "var(--ds-text)", fontSize: 12}}
                        />
                        {sourceUnitId && (
                            <div style={{display: "flex", gap: 4, flexWrap: "wrap"}}>
                                {["B2", "B5", "B6"].map(ref => (
                                    <button
                                        key={ref}
                                        type="button"
                                        onClick={() => setSourceRef(ref)}
                                        style={{
                                            padding: "2px 7px",
                                            borderRadius: 999,
                                            border: sourceRef.toUpperCase() === ref ? "1px solid var(--ds-primary)" : "1px solid var(--ds-border)",
                                            background: sourceRef.toUpperCase() === ref ? "var(--ds-primary)" : "var(--ds-bg-surface)",
                                            color: sourceRef.toUpperCase() === ref ? "var(--ds-primary-fg)" : "var(--ds-text-secondary)",
                                            fontSize: 11,
                                            cursor: "pointer",
                                        }}
                                    >
                                        {ref}
                                    </button>
                                ))}
                            </div>
                        )}
                        {liveCellPreview !== null && (
                            <div
                                data-testid="dashboard-live-cell-preview"
                                style={{
                                    padding: "5px 8px",
                                    borderRadius: 6,
                                    background: "#ecfdf5",
                                    color: "#047857",
                                    fontSize: 11.5,
                                    fontWeight: 600,
                                }}
                            >
                                Live Value: <code>{sourceUnitId}!{sourceRef.toUpperCase()}</code> = {liveCellPreview}
                            </div>
                        )}
                    </div>
                    <button
                        type="button"
                        data-testid="dashboard-add-widget-btn"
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
