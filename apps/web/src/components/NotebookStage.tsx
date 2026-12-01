import {useMemo, useRef, useState} from "react";
import type {KeyboardEvent, ReactNode} from "react";
import {
    AlertCircle,
    ArrowDown,
    ArrowUp,
    BarChart3,
    Check,
    ChevronDown,
    ChevronRight,
    Clock,
    Code2,
    Copy,
    Database,
    Eye,
    FileSpreadsheet,
    FileText,
    Link2,
    PanelLeftClose,
    PanelLeftOpen,
    Pencil,
    Play,
    Plus,
    Table2,
    Trash2,
} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {NotebookFacade} from "@barocss/office-sdk";
import type {
    NotebookCell,
    NotebookCellType,
    NotebookChartOutput,
    NotebookTableOutput,
} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";

export interface NotebookStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

const MONO_FONT = "'JetBrains Mono', ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace";

const CELL_TYPE_META: Record<
    NotebookCellType,
    {label: string; dot: string; bg: string; fg: string}
> = {
    sql: {label: "SQL", dot: "#059669", bg: "#ecfdf5", fg: "#065f46"},
    js: {label: "JS", dot: "#0284c7", bg: "#f0f9ff", fg: "#075985"},
    markdown: {label: "MD", dot: "#71717a", bg: "#f4f4f5", fg: "#3f3f46"},
};

function safeParseJson<T>(raw: string): T | null {
    if (!raw) return null;
    try {
        return JSON.parse(raw) as T;
    } catch {
        return null;
    }
}

function formatNumberDisplay(val: unknown): string {
    if (val === null || val === undefined) return "—";
    if (typeof val === "number") {
        if (!Number.isFinite(val)) return String(val);
        return val.toLocaleString("ko-KR", {maximumFractionDigits: 4});
    }
    if (typeof val === "boolean") return val ? "true" : "false";
    return String(val);
}

function isColumnNumeric(table: NotebookTableOutput, col: string): boolean {
    let seenNumeric = false;
    for (const row of table.rows) {
        const v = row[col];
        if (v === null || v === undefined || v === "") continue;
        if (typeof v === "number") {
            seenNumeric = true;
        } else {
            return false;
        }
    }
    return seenNumeric;
}

function renderInlineMarkdown(text: string): ReactNode[] {
    const parts = text.split(/(`[^`]+`|\*\*[^*]+\*\*)/g);
    return parts.map((part, idx) => {
        if (part.startsWith("`") && part.endsWith("`") && part.length >= 2) {
            return (
                <code
                    key={idx}
                    style={{
                        fontFamily: MONO_FONT,
                        fontSize: "0.84em",
                        background: "#f4f4f5",
                        border: "1px solid #e4e4e7",
                        borderRadius: 4,
                        padding: "1px 5px",
                        color: "#18181b",
                    }}
                >
                    {part.slice(1, -1)}
                </code>
            );
        }
        if (part.startsWith("**") && part.endsWith("**") && part.length >= 4) {
            return (
                <strong key={idx} style={{fontWeight: 600, color: "#09090b"}}>
                    {part.slice(2, -2)}
                </strong>
            );
        }
        return <span key={idx}>{part}</span>;
    });
}

function MarkdownPreview({source}: {source: string}) {
    const lines = source.split("\n");
    return (
        <div style={{display: "flex", flexDirection: "column", gap: 6, color: "#3f3f46", fontSize: 13.5, lineHeight: 1.7}}>
            {lines.map((line, i) => {
                const trimmed = line.trim();
                if (!trimmed) return <div key={i} style={{height: 4}} />;
                if (trimmed.startsWith("### ")) {
                    return (
                        <h3
                            key={i}
                            style={{
                                margin: "2px 0 2px",
                                fontSize: 13.5,
                                fontWeight: 650,
                                color: "#09090b",
                                letterSpacing: "-0.01em",
                            }}
                        >
                            {renderInlineMarkdown(trimmed.slice(4))}
                        </h3>
                    );
                }
                if (trimmed.startsWith("## ")) {
                    return (
                        <h2
                            key={i}
                            style={{
                                margin: "4px 0 2px",
                                fontSize: 16,
                                fontWeight: 650,
                                color: "#09090b",
                                letterSpacing: "-0.015em",
                            }}
                        >
                            {renderInlineMarkdown(trimmed.slice(3))}
                        </h2>
                    );
                }
                if (trimmed.startsWith("# ")) {
                    return (
                        <h1
                            key={i}
                            style={{
                                margin: "2px 0 4px",
                                fontSize: 19,
                                fontWeight: 700,
                                color: "#09090b",
                                letterSpacing: "-0.02em",
                            }}
                        >
                            {renderInlineMarkdown(trimmed.slice(2))}
                        </h1>
                    );
                }
                if (trimmed.startsWith("- ") || trimmed.startsWith("* ")) {
                    return (
                        <div key={i} style={{display: "flex", alignItems: "flex-start", gap: 8, paddingLeft: 2}}>
                            <span style={{color: "#a1a1aa", userSelect: "none", lineHeight: 1.7}}>•</span>
                            <span>{renderInlineMarkdown(trimmed.slice(2))}</span>
                        </div>
                    );
                }
                return (
                    <p key={i} style={{margin: 0}}>
                        {renderInlineMarkdown(trimmed)}
                    </p>
                );
            })}
        </div>
    );
}

function NotebookSvgChart({chart}: {chart: NotebookChartOutput}) {
    const data = chart.data ?? [];
    if (data.length === 0) {
        return <div style={{fontSize: 12, color: "#71717a", padding: "12px 0"}}>차트 데이터가 없습니다.</div>;
    }

    const maxVal = Math.max(...data.map(d => Math.abs(d.value)), 1);
    const niceMax = Math.ceil(maxVal / 10) * 10 || maxVal;

    if (chart.kind === "line") {
        const w = 680;
        const h = 210;
        const padL = 48;
        const padR = 24;
        const padT = 20;
        const padB = 34;
        const innerW = w - padL - padR;
        const innerH = h - padT - padB;
        const minVal = Math.min(0, ...data.map(d => d.value));
        const span = Math.max(niceMax - minVal, 1);

        const coords = data.map((pt, i) => {
            const x = data.length === 1 ? padL + innerW / 2 : padL + (i / (data.length - 1)) * innerW;
            const y = padT + innerH - ((pt.value - minVal) / span) * innerH;
            return {x, y, pt};
        });
        const poly = coords.map(c => `${c.x.toFixed(1)},${c.y.toFixed(1)}`).join(" ");
        const area = `${padL},${padT + innerH} ${poly} ${coords[coords.length - 1].x.toFixed(1)},${padT + innerH}`;
        const gridTicks = [0, 0.5, 1];

        return (
            <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                {chart.title && (
                    <div style={{fontSize: 13, fontWeight: 600, color: "#09090b", letterSpacing: "-0.01em"}}>
                        {chart.title}
                    </div>
                )}
                <div
                    style={{
                        border: "1px solid #f4f4f5",
                        borderRadius: 8,
                        background: "#fafafa",
                        padding: "12px 14px 8px",
                    }}
                >
                    <svg viewBox={`0 0 ${w} ${h}`} style={{width: "100%", height: "auto", display: "block"}}>
                        {gridTicks.map((ratio, idx) => {
                            const y = padT + innerH * (1 - ratio);
                            const tickVal = minVal + span * ratio;
                            return (
                                <g key={idx}>
                                    <line
                                        x1={padL}
                                        y1={y}
                                        x2={w - padR}
                                        y2={y}
                                        stroke="#e4e4e7"
                                        strokeDasharray={ratio === 0 ? undefined : "3 3"}
                                        strokeWidth={1}
                                    />
                                    <text
                                        x={padL - 8}
                                        y={y + 4}
                                        textAnchor="end"
                                        fontSize={10}
                                        fill="#71717a"
                                        fontFamily={MONO_FONT}
                                    >
                                        {formatNumberDisplay(Math.round(tickVal * 10) / 10)}
                                    </text>
                                </g>
                            );
                        })}
                        <polygon points={area} fill="rgba(9, 9, 11, 0.05)" />
                        <polyline
                            fill="none"
                            stroke="#18181b"
                            strokeWidth={2}
                            strokeLinejoin="round"
                            strokeLinecap="round"
                            points={poly}
                        />
                        {coords.map((c, idx) => (
                            <g key={idx}>
                                <circle cx={c.x} cy={c.y} r={3.5} fill="#ffffff" stroke="#18181b" strokeWidth={2} />
                                <text
                                    x={c.x}
                                    y={Math.max(12, c.y - 9)}
                                    textAnchor="middle"
                                    fontSize={10}
                                    fontWeight={600}
                                    fill="#18181b"
                                    fontFamily={MONO_FONT}
                                >
                                    {formatNumberDisplay(c.pt.value)}
                                </text>
                                <text
                                    x={c.x}
                                    y={h - 10}
                                    textAnchor="middle"
                                    fontSize={10.5}
                                    fill="#52525b"
                                >
                                    {c.pt.label.length > 14 ? `${c.pt.label.slice(0, 13)}…` : c.pt.label}
                                </text>
                            </g>
                        ))}
                    </svg>
                </div>
            </div>
        );
    }

    // Cohesive Swiss monochrome bar chart with subtle vertical gridlines and axis ticks
    const w = 680;
    const rowH = 38;
    const padT = 10;
    const padB = 26;
    const h = padT + data.length * rowH + padB;
    const labelW = 152;
    const valW = 58;
    const barAreaW = w - labelW - valW - 16;
    const gridSteps = [0, 0.25, 0.5, 0.75, 1];
    const barShades = ["#18181b", "#3f3f46", "#52525b", "#71717a", "#a1a1aa"];

    return (
        <div style={{display: "flex", flexDirection: "column", gap: 10}}>
            {chart.title && (
                <div style={{fontSize: 13, fontWeight: 600, color: "#09090b", letterSpacing: "-0.01em"}}>
                    {chart.title}
                </div>
            )}
            <div
                style={{
                    border: "1px solid #f4f4f5",
                    borderRadius: 8,
                    background: "#fafafa",
                    padding: "14px 16px 10px",
                }}
            >
                <svg viewBox={`0 0 ${w} ${h}`} style={{width: "100%", height: "auto", display: "block"}}>
                    {/* Subtle vertical scale gridlines */}
                    {gridSteps.map((step, i) => {
                        const x = labelW + step * barAreaW;
                        const tick = Math.round(niceMax * step * 10) / 10;
                        return (
                            <g key={i}>
                                <line
                                    x1={x}
                                    y1={padT}
                                    x2={x}
                                    y2={padT + data.length * rowH}
                                    stroke={step === 0 ? "#d4d4d8" : "#e4e4e7"}
                                    strokeDasharray={step === 0 ? undefined : "3 3"}
                                    strokeWidth={1}
                                />
                                <text
                                    x={x}
                                    y={h - 6}
                                    textAnchor="middle"
                                    fontSize={10}
                                    fill="#71717a"
                                    fontFamily={MONO_FONT}
                                >
                                    {formatNumberDisplay(tick)}
                                </text>
                            </g>
                        );
                    })}

                    {/* Data Bars */}
                    {data.map((pt, idx) => {
                        const y = padT + idx * rowH;
                        const barW = Math.max(4, (Math.max(0, pt.value) / niceMax) * barAreaW);
                        const fill = barShades[idx % barShades.length];
                        const shortLabel = pt.label.length > 20 ? `${pt.label.slice(0, 19)}…` : pt.label;
                        return (
                            <g key={idx}>
                                <text
                                    x={labelW - 12}
                                    y={y + 22}
                                    textAnchor="end"
                                    fontSize={12}
                                    fontWeight={500}
                                    fill="#27272a"
                                >
                                    {shortLabel}
                                </text>
                                <rect
                                    x={labelW}
                                    y={y + 10}
                                    width={barAreaW}
                                    height={16}
                                    rx={4}
                                    fill="#f4f4f5"
                                />
                                <rect
                                    x={labelW}
                                    y={y + 10}
                                    width={barW}
                                    height={16}
                                    rx={4}
                                    fill={fill}
                                />
                                <text
                                    x={w - 4}
                                    y={y + 22}
                                    textAnchor="end"
                                    fontSize={11.5}
                                    fontWeight={600}
                                    fill="#09090b"
                                    fontFamily={MONO_FONT}
                                >
                                    {formatNumberDisplay(pt.value)}
                                </text>
                            </g>
                        );
                    })}
                </svg>
            </div>
        </div>
    );
}

export default function NotebookStage({workspace, unit, onMutated}: NotebookStageProps) {
    const {t} = useLocale();
    const [rev, setRev] = useState(0);
    const [sidebarOpen, setSidebarOpen] = useState(true);
    const [expandedSources, setExpandedSources] = useState<Record<string, boolean>>({"sheet-q4-rev": true});
    const [copiedKey, setCopiedKey] = useState<string | null>(null);
    const [editingMdIds, setEditingMdIds] = useState<Record<string, boolean>>({});
    const cellRefs = useRef<Record<string, HTMLElement | null>>({});

    const notebook = useMemo(() => new NotebookFacade(workspace, unit), [workspace, unit]);
    const spec = useMemo(() => notebook.getSpec(), [notebook, rev]);
    const dataSources = useMemo(() => notebook.listDataSources(), [notebook, rev]);

    const codeStats = useMemo(() => {
        const execCells = spec.cells.filter(c => c.type !== "markdown");
        const ranCells = execCells.filter(c => c.lastRunAt);
        const totalMs = ranCells.reduce((acc, c) => acc + (c.durationMs || 0), 0);
        return {total: spec.cells.length, exec: execCells.length, ran: ranCells.length, totalMs};
    }, [spec.cells]);

    const refresh = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const copyText = (key: string, text: string) => {
        if (typeof navigator !== "undefined" && navigator.clipboard) {
            navigator.clipboard.writeText(text).catch(() => {});
        }
        setCopiedKey(key);
        setTimeout(() => {
            setCopiedKey(prev => (prev === key ? null : prev));
        }, 1600);
    };

    const handleRunAll = () => {
        notebook.runAll();
        refresh();
    };

    const handleRunCell = (cellId: string) => {
        notebook.runCell(cellId);
        refresh();
    };

    const handleAddCell = (type: NotebookCellType) => {
        const firstSource = dataSources[0]?.id ?? "sheet-q4-rev";
        const defaultSrc =
            type === "sql"
                ? `SELECT *\nFROM ${firstSource}\nLIMIT 10`
                : type === "js"
                  ? `const rows = tables["${firstSource}"] ?? [];\nreturn rows.length;`
                  : `### ${t("분석 메모", "Analysis Note")}\n${t("핵심 인사이트를 작성하세요.", "Write your findings here.")}`;
        const created = notebook.addCell({
            type,
            name: `${type}_${spec.cells.length + 1}`,
            source: defaultSrc,
        });
        if (type === "markdown") {
            setEditingMdIds(prev => ({...prev, [created.id]: true}));
        }
        refresh();
        requestAnimationFrame(() => {
            cellRefs.current[created.id]?.scrollIntoView({behavior: "smooth", block: "center"});
        });
    };

    const handleEditorKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>, cell: NotebookCell) => {
        if ((e.metaKey || e.ctrlKey) && e.key === "Enter") {
            e.preventDefault();
            if (cell.type === "markdown") {
                setEditingMdIds(prev => ({...prev, [cell.id]: false}));
            } else {
                handleRunCell(cell.id);
            }
            return;
        }
        if (e.key === "Tab") {
            e.preventDefault();
            const target = e.currentTarget;
            const start = target.selectionStart;
            const end = target.selectionEnd;
            const nextVal = `${cell.source.slice(0, start)}  ${cell.source.slice(end)}`;
            notebook.updateCell(cell.id, {source: nextVal});
            refresh();
            requestAnimationFrame(() => {
                target.selectionStart = target.selectionEnd = start + 2;
            });
        }
    };

    const scrollToCell = (cellId: string) => {
        cellRefs.current[cellId]?.scrollIntoView({behavior: "smooth", block: "center"});
    };

    return (
        <div
            className="nb-stage-root"
            style={{
                flex: 1,
                minHeight: 0,
                display: "flex",
                flexDirection: "column",
                background: "#ffffff",
                color: "#09090b",
            }}
        >
            <style>{`
                .nb-btn { transition: background 120ms ease, border-color 120ms ease, color 120ms ease; }
                .nb-btn:hover { background: #f4f4f5 !important; border-color: #d4d4d8 !important; color: #09090b !important; }
                .nb-btn-primary { transition: background 120ms ease; }
                .nb-btn-primary:hover { background: #27272a !important; }
                .nb-icon-btn { transition: background 120ms ease, color 120ms ease, border-color 120ms ease; }
                .nb-icon-btn:hover:not(:disabled) { background: #f4f4f5 !important; color: #09090b !important; }
                .nb-icon-btn.danger:hover:not(:disabled) { background: #fef2f2 !important; color: #dc2626 !important; }
                .nb-cell-card { transition: border-color 140ms ease, box-shadow 140ms ease; }
                .nb-cell-card:focus-within { border-color: #a1a1aa !important; box-shadow: 0 2px 10px rgba(9, 9, 11, 0.05) !important; }
                .nb-md-block { transition: background 120ms ease, border-color 120ms ease; }
                .nb-md-block:hover { background: #fafafa !important; border-color: #e4e4e7 !important; }
                .nb-md-block .nb-md-actions { opacity: 0.45; transition: opacity 120ms ease; }
                .nb-md-block:hover .nb-md-actions, .nb-md-block:focus-within .nb-md-actions { opacity: 1; }
                .nb-code-input:focus { outline: none; }
                .nb-name-input:hover { background: #f4f4f5 !important; }
                .nb-name-input:focus { outline: none; border-color: #a1a1aa !important; background: #ffffff !important; }
                .nb-rail-item:hover { background: #f4f4f5 !important; }
                .nb-col-chip:hover { background: #e4e4e7 !important; color: #09090b !important; }
            `}</style>

            {/* Single Slim Sub-Toolbar (42px — zero title duplication) */}
            <div
                style={{
                    height: 42,
                    padding: "0 14px",
                    background: "#ffffff",
                    borderBottom: "1px solid #e4e4e7",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 10,
                    flexShrink: 0,
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                    <button
                        type="button"
                        className="nb-btn"
                        onClick={() => setSidebarOpen(v => !v)}
                        title={sidebarOpen ? t("사이드바 숨기기", "Hide sidebar") : t("데이터 소스 & 개요 보기", "Show data sources & outline")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 9px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: sidebarOpen ? "#f4f4f5" : "#ffffff",
                            color: "#27272a",
                            fontSize: 11.5,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        {sidebarOpen ? <PanelLeftClose size={13} /> : <PanelLeftOpen size={13} />}
                        <span>{t("데이터 · 개요", "Schema & Outline")}</span>
                    </button>

                    <span style={{width: 1, height: 16, background: "#e4e4e7"}} />

                    <div
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 6,
                            fontSize: 11.5,
                            color: "#71717a",
                            fontFamily: MONO_FONT,
                        }}
                    >
                        <span
                            style={{
                                width: 6,
                                height: 6,
                                borderRadius: 999,
                                background: codeStats.ran === codeStats.exec && codeStats.exec > 0 ? "#10b981" : "#a1a1aa",
                            }}
                        />
                        <span>
                            {t(`${codeStats.total}셀`, `${codeStats.total} cells`)}
                            {codeStats.ran > 0 ? ` · ${codeStats.totalMs}ms` : ""}
                        </span>
                    </div>
                </div>

                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                    <button
                        type="button"
                        className="nb-btn"
                        onClick={() => handleAddCell("sql")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            height: 28,
                            padding: "0 9px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                            color: "#27272a",
                            fontSize: 11.5,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        <Plus size={12} />
                        <span>SQL</span>
                    </button>
                    <button
                        type="button"
                        className="nb-btn"
                        onClick={() => handleAddCell("js")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            height: 28,
                            padding: "0 9px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                            color: "#27272a",
                            fontSize: 11.5,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        <Plus size={12} />
                        <span>JS</span>
                    </button>
                    <button
                        type="button"
                        className="nb-btn"
                        onClick={() => handleAddCell("markdown")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            height: 28,
                            padding: "0 9px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                            color: "#27272a",
                            fontSize: 11.5,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        <Plus size={12} />
                        <span>Markdown</span>
                    </button>

                    <span style={{width: 1, height: 16, background: "#e4e4e7", margin: "0 2px"}} />

                    <button
                        type="button"
                        className="nb-btn-primary"
                        onClick={handleRunAll}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 11px",
                            borderRadius: 6,
                            border: "1px solid #09090b",
                            background: "#09090b",
                            color: "#ffffff",
                            fontSize: 11.5,
                            fontWeight: 600,
                            cursor: "pointer",
                        }}
                    >
                        <Play size={11} fill="#ffffff" />
                        <span>{t("모두 실행", "Run All")}</span>
                    </button>
                </div>
            </div>

            {/* 2-Pane Studio Body: Collapsible Left Rail + Clean Editorial Canvas */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {sidebarOpen && (
                    <aside
                        style={{
                            width: 252,
                            flexShrink: 0,
                            borderRight: "1px solid #e4e4e7",
                            background: "#fafafa",
                            overflowY: "auto",
                            padding: "14px 12px 24px",
                            display: "flex",
                            flexDirection: "column",
                            gap: 18,
                        }}
                    >
                        {/* Live Data Sources Explorer */}
                        <section style={{display: "flex", flexDirection: "column", gap: 6}}>
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                    padding: "0 4px",
                                    fontSize: 10.5,
                                    fontWeight: 650,
                                    letterSpacing: "0.05em",
                                    color: "#71717a",
                                    textTransform: "uppercase",
                                }}
                            >
                                <span>{t("데이터 소스 (FROM)", "Data Sources")}</span>
                                <span style={{fontFamily: MONO_FONT, fontWeight: 500}}>{dataSources.length}</span>
                            </div>

                            {dataSources.length === 0 ? (
                                <div style={{fontSize: 11.5, color: "#a1a1aa", padding: "4px 6px"}}>
                                    {t("연결할 시트/DB가 없습니다.", "No sheets or databases.")}
                                </div>
                            ) : (
                                <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                    {dataSources.map(ds => {
                                        const expanded = Boolean(expandedSources[ds.id]);
                                        const isCopied = copiedKey === `ds:${ds.id}`;
                                        return (
                                            <div
                                                key={ds.id}
                                                style={{
                                                    borderRadius: 7,
                                                    border: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    overflow: "hidden",
                                                }}
                                            >
                                                <div
                                                    style={{
                                                        display: "flex",
                                                        alignItems: "center",
                                                        gap: 4,
                                                        padding: "6px 7px",
                                                    }}
                                                >
                                                    <button
                                                        type="button"
                                                        onClick={() =>
                                                            setExpandedSources(prev => ({...prev, [ds.id]: !expanded}))
                                                        }
                                                        style={{
                                                            border: "none",
                                                            background: "transparent",
                                                            padding: 2,
                                                            color: "#71717a",
                                                            display: "inline-flex",
                                                            cursor: "pointer",
                                                        }}
                                                        aria-label="Toggle columns"
                                                    >
                                                        {expanded ? <ChevronDown size={12} /> : <ChevronRight size={12} />}
                                                    </button>
                                                    {ds.kind === "sheet" ? (
                                                        <FileSpreadsheet size={12} color="#059669" style={{flexShrink: 0}} />
                                                    ) : (
                                                        <Database size={12} color="#0284c7" style={{flexShrink: 0}} />
                                                    )}
                                                    <button
                                                        type="button"
                                                        onClick={() => copyText(`ds:${ds.id}`, ds.id)}
                                                        title={t("클릭하여 테이블 ID 복사", "Click to copy table ID")}
                                                        style={{
                                                            flex: 1,
                                                            minWidth: 0,
                                                            border: "none",
                                                            background: "transparent",
                                                            textAlign: "left",
                                                            padding: "0 2px",
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 11.5,
                                                            fontWeight: 550,
                                                            color: "#18181b",
                                                            whiteSpace: "nowrap",
                                                            overflow: "hidden",
                                                            textOverflow: "ellipsis",
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        {ds.id}
                                                    </button>
                                                    <span
                                                        style={{
                                                            fontSize: 10,
                                                            fontFamily: MONO_FONT,
                                                            color: "#a1a1aa",
                                                            flexShrink: 0,
                                                        }}
                                                    >
                                                        {ds.rowCount}
                                                    </span>
                                                    <button
                                                        type="button"
                                                        onClick={() => copyText(`ds:${ds.id}`, ds.id)}
                                                        style={{
                                                            border: "none",
                                                            background: "transparent",
                                                            padding: 2,
                                                            color: isCopied ? "#059669" : "#a1a1aa",
                                                            display: "inline-flex",
                                                            cursor: "pointer",
                                                        }}
                                                        title={t("테이블 이름 복사", "Copy table name")}
                                                    >
                                                        {isCopied ? <Check size={11} /> : <Copy size={11} />}
                                                    </button>
                                                </div>

                                                {expanded && ds.columns.length > 0 && (
                                                    <div
                                                        style={{
                                                            borderTop: "1px solid #f4f4f5",
                                                            background: "#fcfcfd",
                                                            padding: "6px 8px 8px",
                                                            display: "flex",
                                                            flexWrap: "wrap",
                                                            gap: 4,
                                                        }}
                                                    >
                                                        {ds.columns.map(col => {
                                                            const colKey = `col:${ds.id}:${col}`;
                                                            const sqlIdent = /[^a-zA-Z0-9_]/.test(col) ? `\`${col}\`` : col;
                                                            const colCopied = copiedKey === colKey;
                                                            return (
                                                                <button
                                                                    key={col}
                                                                    type="button"
                                                                    className="nb-col-chip"
                                                                    onClick={() => copyText(colKey, sqlIdent)}
                                                                    title={t(`클릭하여 ${sqlIdent} 복사`, `Copy ${sqlIdent}`)}
                                                                    style={{
                                                                        border: "1px solid #e4e4e7",
                                                                        background: colCopied ? "#ecfdf5" : "#f4f4f5",
                                                                        color: colCopied ? "#065f46" : "#52525b",
                                                                        borderRadius: 4,
                                                                        padding: "2px 6px",
                                                                        fontSize: 10.5,
                                                                        fontFamily: MONO_FONT,
                                                                        cursor: "pointer",
                                                                        maxWidth: "100%",
                                                                        overflow: "hidden",
                                                                        textOverflow: "ellipsis",
                                                                        whiteSpace: "nowrap",
                                                                    }}
                                                                >
                                                                    {colCopied ? "✓ " : ""}
                                                                    {col}
                                                                </button>
                                                            );
                                                        })}
                                                    </div>
                                                )}
                                            </div>
                                        );
                                    })}
                                </div>
                            )}
                        </section>

                        {/* Cell Outline */}
                        <section style={{display: "flex", flexDirection: "column", gap: 4}}>
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                    padding: "0 4px 2px",
                                    fontSize: 10.5,
                                    fontWeight: 650,
                                    letterSpacing: "0.05em",
                                    color: "#71717a",
                                    textTransform: "uppercase",
                                }}
                            >
                                <span>{t("노트북 셀 개요", "Notebook Cells")}</span>
                                <span style={{fontFamily: MONO_FONT, fontWeight: 500}}>{spec.cells.length}</span>
                            </div>

                            {spec.cells.map((cell, idx) => {
                                const meta = CELL_TYPE_META[cell.type];
                                const statusDot =
                                    cell.type === "markdown"
                                        ? "#d4d4d8"
                                        : cell.outputKind === "error"
                                          ? "#dc2626"
                                          : cell.lastRunAt
                                            ? "#10b981"
                                            : "#d4d4d8";
                                return (
                                    <button
                                        key={cell.id}
                                        type="button"
                                        className="nb-rail-item"
                                        onClick={() => scrollToCell(cell.id)}
                                        style={{
                                            display: "flex",
                                            alignItems: "center",
                                            gap: 7,
                                            padding: "6px 7px",
                                            borderRadius: 6,
                                            border: "none",
                                            background: "transparent",
                                            textAlign: "left",
                                            cursor: "pointer",
                                            width: "100%",
                                        }}
                                    >
                                        <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "#a1a1aa", width: 16}}>
                                            {String(idx + 1).padStart(2, "0")}
                                        </span>
                                        <span
                                            style={{
                                                fontSize: 9.5,
                                                fontFamily: MONO_FONT,
                                                fontWeight: 700,
                                                padding: "1px 5px",
                                                borderRadius: 4,
                                                background: meta.bg,
                                                color: meta.fg,
                                                flexShrink: 0,
                                            }}
                                        >
                                            {meta.label}
                                        </span>
                                        <span
                                            style={{
                                                flex: 1,
                                                minWidth: 0,
                                                fontFamily: MONO_FONT,
                                                fontSize: 11.5,
                                                color: "#27272a",
                                                whiteSpace: "nowrap",
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                            }}
                                        >
                                            {cell.name || cell.id}
                                        </span>
                                        <span
                                            style={{
                                                width: 6,
                                                height: 6,
                                                borderRadius: 999,
                                                background: statusDot,
                                                flexShrink: 0,
                                            }}
                                        />
                                    </button>
                                );
                            })}
                        </section>

                        {/* Quick Cross-Unit Bindings */}
                        <section style={{display: "flex", flexDirection: "column", gap: 5}}>
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    gap: 5,
                                    padding: "0 4px",
                                    fontSize: 10.5,
                                    fontWeight: 650,
                                    letterSpacing: "0.05em",
                                    color: "#71717a",
                                    textTransform: "uppercase",
                                }}
                            >
                                <Link2 size={11} />
                                <span>{t("라이브 바인딩", "Live Bindings")}</span>
                            </div>
                            <div style={{fontSize: 11, color: "#71717a", lineHeight: 1.5, padding: "0 4px"}}>
                                {t(
                                    "아래 토큰을 문서·슬라이드에 붙여넣으면 실행 결과가 자동 연동됩니다.",
                                    "Paste into Docs or Slides to bind live outputs.",
                                )}
                            </div>
                            {spec.cells
                                .filter(c => c.type !== "markdown")
                                .map(cell => {
                                    const token = `{{${unit.id}!${cell.name || cell.id}}}`;
                                    const key = `rail-bind:${cell.id}`;
                                    const copied = copiedKey === key;
                                    return (
                                        <button
                                            key={cell.id}
                                            type="button"
                                            className="nb-btn"
                                            onClick={() => copyText(key, token)}
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 6,
                                                padding: "5px 8px",
                                                borderRadius: 6,
                                                border: "1px solid #e4e4e7",
                                                background: "#ffffff",
                                                color: "#3f3f46",
                                                fontSize: 10.5,
                                                fontFamily: MONO_FONT,
                                                cursor: "pointer",
                                                width: "100%",
                                            }}
                                        >
                                            <span style={{overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap"}}>
                                                {token}
                                            </span>
                                            {copied ? (
                                                <Check size={11} color="#059669" style={{flexShrink: 0}} />
                                            ) : (
                                                <Copy size={11} color="#a1a1aa" style={{flexShrink: 0}} />
                                            )}
                                        </button>
                                    );
                                })}
                        </section>
                    </aside>
                )}

                {/* Main Editorial Notebook Canvas */}
                <div className="nb-canvas-scroll" style={{flex: 1, overflowY: "auto", background: "#ffffff"}}>
                    <div
                        style={{
                            maxWidth: 820,
                            margin: "0 auto",
                            padding: "32px 32px 88px",
                            display: "flex",
                            flexDirection: "column",
                            gap: 20,
                        }}
                    >
                        {/* Borderless Editorial Header (Notion / Observable Style) */}
                        <header
                            style={{
                                paddingBottom: 18,
                                borderBottom: "1px solid #f4f4f5",
                                display: "flex",
                                flexDirection: "column",
                                gap: 6,
                            }}
                        >
                            <input
                                value={spec.title}
                                onChange={e => {
                                    notebook.setHeader({title: e.target.value});
                                    refresh();
                                }}
                                placeholder={t("노트북 제목", "Untitled Notebook")}
                                style={{
                                    border: "none",
                                    outline: "none",
                                    background: "transparent",
                                    fontSize: 26,
                                    fontWeight: 700,
                                    letterSpacing: "-0.025em",
                                    color: "#09090b",
                                    width: "100%",
                                    padding: 0,
                                }}
                            />
                            <input
                                value={spec.description}
                                onChange={e => {
                                    notebook.setHeader({description: e.target.value});
                                    refresh();
                                }}
                                placeholder={t("이 노트북의 분석 목적이나 데이터 소스를 간단히 설명하세요...", "Add a short description...")}
                                style={{
                                    border: "none",
                                    outline: "none",
                                    background: "transparent",
                                    fontSize: 13.5,
                                    lineHeight: 1.5,
                                    color: "#71717a",
                                    width: "100%",
                                    padding: 0,
                                }}
                            />
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    gap: 8,
                                    paddingTop: 6,
                                    fontSize: 11,
                                    color: "#a1a1aa",
                                    fontFamily: MONO_FONT,
                                    flexWrap: "wrap",
                                }}
                            >
                                <span
                                    style={{
                                        padding: "2px 7px",
                                        borderRadius: 5,
                                        background: "#f4f4f5",
                                        color: "#52525b",
                                    }}
                                >
                                    {unit.id}
                                </span>
                                <span>·</span>
                                <span>{t("⌘Enter로 셀 즉시 실행", "Press ⌘Enter to run cell")}</span>
                                <span>·</span>
                                <span>{t("SQL + JS 실시간 CRDT 노트북", "Live SQL + JS CRDT Notebook")}</span>
                            </div>
                        </header>

                        {/* Cell Stream */}
                        {spec.cells.length === 0 ? (
                            <div
                                style={{
                                    border: "1px dashed #d4d4d8",
                                    borderRadius: 10,
                                    padding: "40px 20px",
                                    textAlign: "center",
                                    color: "#71717a",
                                    fontSize: 13,
                                }}
                            >
                                {t(
                                    "셀이 비어 있습니다. 아래 버튼으로 SQL, JS 또는 Markdown 셀을 추가해 보세요.",
                                    "No cells yet. Add an SQL, JS, or Markdown cell below.",
                                )}
                            </div>
                        ) : (
                            spec.cells.map((cell, idx) => {
                                const isMd = cell.type === "markdown";
                                const isEditingMd = isMd && (Boolean(editingMdIds[cell.id]) || !cell.source.trim());
                                const typeMeta = CELL_TYPE_META[cell.type];
                                const bindingToken = cell.name ? `{{${unit.id}!${cell.name}}}` : `{{${unit.id}!${cell.id}}}`;
                                const copyKey = `bind:${cell.id}`;
                                const isCopiedBinding = copiedKey === copyKey;
                                const lines = cell.source.split("\n");
                                const lineCount = Math.max(2, lines.length);
                                const editorHeight = lineCount * 21 + 28;

                                const parsedTable =
                                    cell.outputKind === "table"
                                        ? safeParseJson<NotebookTableOutput>(cell.outputJson)
                                        : null;
                                const parsedChart =
                                    cell.outputKind === "chart"
                                        ? safeParseJson<NotebookChartOutput>(cell.outputJson)
                                        : null;
                                const parsedScalar =
                                    cell.outputKind === "scalar" ? safeParseJson<unknown>(cell.outputJson) : null;
                                const parsedError =
                                    cell.outputKind === "error"
                                        ? safeParseJson<string>(cell.outputJson) ?? cell.outputJson
                                        : null;

                                // Editorial seamless Markdown block (no heavy card chrome)
                                if (isMd && !isEditingMd) {
                                    return (
                                        <article
                                            key={cell.id}
                                            ref={el => {
                                                cellRefs.current[cell.id] = el;
                                            }}
                                            className="nb-md-block"
                                            onDoubleClick={() => setEditingMdIds(prev => ({...prev, [cell.id]: true}))}
                                            style={{
                                                borderRadius: 8,
                                                border: "1px solid transparent",
                                                padding: "10px 14px 12px",
                                                cursor: "text",
                                                position: "relative",
                                            }}
                                        >
                                            <div
                                                className="nb-md-actions"
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    marginBottom: 4,
                                                }}
                                            >
                                                <div
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 6,
                                                        fontSize: 10.5,
                                                        fontFamily: MONO_FONT,
                                                        color: "#a1a1aa",
                                                    }}
                                                >
                                                    <span>{String(idx + 1).padStart(2, "0")}</span>
                                                    <span>·</span>
                                                    <span>MARKDOWN</span>
                                                    {cell.name && <span>@{cell.name}</span>}
                                                </div>
                                                <div style={{display: "flex", alignItems: "center", gap: 3}}>
                                                    <button
                                                        type="button"
                                                        className="nb-icon-btn"
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            setEditingMdIds(prev => ({...prev, [cell.id]: true}));
                                                        }}
                                                        title={t("마크다운 편집", "Edit Markdown")}
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 4,
                                                            height: 22,
                                                            padding: "0 7px",
                                                            borderRadius: 5,
                                                            border: "1px solid #e4e4e7",
                                                            background: "#ffffff",
                                                            color: "#52525b",
                                                            fontSize: 11,
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <Pencil size={10} />
                                                        <span>{t("편집", "Edit")}</span>
                                                    </button>
                                                    <button
                                                        type="button"
                                                        className="nb-icon-btn"
                                                        disabled={idx === 0}
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            notebook.moveCell(idx, idx - 1);
                                                            refresh();
                                                        }}
                                                        style={{
                                                            width: 22,
                                                            height: 22,
                                                            borderRadius: 5,
                                                            border: "none",
                                                            background: "transparent",
                                                            color: idx === 0 ? "#e4e4e7" : "#71717a",
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            justifyContent: "center",
                                                            cursor: idx === 0 ? "default" : "pointer",
                                                        }}
                                                    >
                                                        <ArrowUp size={11} />
                                                    </button>
                                                    <button
                                                        type="button"
                                                        className="nb-icon-btn"
                                                        disabled={idx === spec.cells.length - 1}
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            notebook.moveCell(idx, idx + 1);
                                                            refresh();
                                                        }}
                                                        style={{
                                                            width: 22,
                                                            height: 22,
                                                            borderRadius: 5,
                                                            border: "none",
                                                            background: "transparent",
                                                            color: idx === spec.cells.length - 1 ? "#e4e4e7" : "#71717a",
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            justifyContent: "center",
                                                            cursor: idx === spec.cells.length - 1 ? "default" : "pointer",
                                                        }}
                                                    >
                                                        <ArrowDown size={11} />
                                                    </button>
                                                    <button
                                                        type="button"
                                                        className="nb-icon-btn danger"
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            notebook.removeCell(cell.id);
                                                            refresh();
                                                        }}
                                                        style={{
                                                            width: 22,
                                                            height: 22,
                                                            borderRadius: 5,
                                                            border: "none",
                                                            background: "transparent",
                                                            color: "#a1a1aa",
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            justifyContent: "center",
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <Trash2 size={11} />
                                                    </button>
                                                </div>
                                            </div>
                                            <MarkdownPreview source={cell.source} />
                                        </article>
                                    );
                                }

                                // Executable Code Cell (SQL / JS) or Active Editing Markdown Cell
                                return (
                                    <article
                                        key={cell.id}
                                        ref={el => {
                                            cellRefs.current[cell.id] = el;
                                        }}
                                        className="nb-cell-card"
                                        style={{
                                            background: "#ffffff",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 10,
                                            overflow: "hidden",
                                            boxShadow: "0 1px 2px rgba(9, 9, 11, 0.03)",
                                        }}
                                    >
                                        {/* Slim 36px Cell Header */}
                                        <div
                                            style={{
                                                height: 36,
                                                padding: "0 10px 0 12px",
                                                background: "#fafafa",
                                                borderBottom: "1px solid #e4e4e7",
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                                                <span
                                                    style={{
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 10.5,
                                                        fontWeight: 600,
                                                        color: "#a1a1aa",
                                                        width: 18,
                                                    }}
                                                >
                                                    {String(idx + 1).padStart(2, "0")}
                                                </span>

                                                {/* Compact Language Selector */}
                                                <div style={{position: "relative", display: "inline-flex", alignItems: "center"}}>
                                                    <span
                                                        style={{
                                                            position: "absolute",
                                                            left: 7,
                                                            width: 6,
                                                            height: 6,
                                                            borderRadius: 999,
                                                            background: typeMeta.dot,
                                                            pointerEvents: "none",
                                                        }}
                                                    />
                                                    <select
                                                        aria-label={t("셀 유형", "Cell type")}
                                                        value={cell.type}
                                                        onChange={e => {
                                                            notebook.updateCell(cell.id, {
                                                                type: e.target.value as NotebookCellType,
                                                            });
                                                            refresh();
                                                        }}
                                                        style={{
                                                            appearance: "none",
                                                            WebkitAppearance: "none",
                                                            height: 22,
                                                            padding: "0 18px 0 18px",
                                                            borderRadius: 5,
                                                            border: "1px solid #e4e4e7",
                                                            background: "#ffffff",
                                                            color: "#18181b",
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 10.5,
                                                            fontWeight: 650,
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <option value="sql">SQL</option>
                                                        <option value="js">JS</option>
                                                        <option value="markdown">MD</option>
                                                    </select>
                                                    <ChevronDown
                                                        size={10}
                                                        color="#71717a"
                                                        style={{position: "absolute", right: 5, pointerEvents: "none"}}
                                                    />
                                                </div>

                                                {/* Clean Borderless-Until-Hover Cell Name */}
                                                <label
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 2,
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 11.5,
                                                        color: "#a1a1aa",
                                                    }}
                                                    title={t("문서/슬라이드 바인딩 식별자", "Binding identifier")}
                                                >
                                                    <span>@</span>
                                                    <input
                                                        className="nb-name-input"
                                                        value={cell.name}
                                                        onChange={e => {
                                                            notebook.updateCell(cell.id, {name: e.target.value});
                                                            refresh();
                                                        }}
                                                        placeholder="cell_name"
                                                        style={{
                                                            width: 136,
                                                            height: 22,
                                                            padding: "0 6px",
                                                            borderRadius: 5,
                                                            border: "1px solid transparent",
                                                            background: "transparent",
                                                            color: "#18181b",
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 11.5,
                                                            fontWeight: 550,
                                                        }}
                                                    />
                                                </label>
                                            </div>

                                            {/* Right Controls */}
                                            <div style={{display: "flex", alignItems: "center", gap: 4}}>
                                                {!isMd && cell.lastRunAt && (
                                                    <span
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 3,
                                                            padding: "0 6px",
                                                            height: 20,
                                                            borderRadius: 4,
                                                            background: cell.outputKind === "error" ? "#fef2f2" : "#f4f4f5",
                                                            color: cell.outputKind === "error" ? "#b91c1c" : "#71717a",
                                                            fontSize: 10.5,
                                                            fontFamily: MONO_FONT,
                                                        }}
                                                        title={cell.lastRunAt}
                                                    >
                                                        <Clock size={9.5} />
                                                        <span>{cell.durationMs}ms</span>
                                                    </span>
                                                )}

                                                {isMd ? (
                                                    <button
                                                        type="button"
                                                        className="nb-btn"
                                                        onClick={() =>
                                                            setEditingMdIds(prev => ({...prev, [cell.id]: false}))
                                                        }
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 4,
                                                            height: 24,
                                                            padding: "0 8px",
                                                            borderRadius: 5,
                                                            border: "1px solid #e4e4e7",
                                                            background: "#ffffff",
                                                            color: "#18181b",
                                                            fontSize: 11,
                                                            fontWeight: 500,
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <Eye size={11} />
                                                        <span>{t("완료", "Done")}</span>
                                                    </button>
                                                ) : (
                                                    <button
                                                        type="button"
                                                        className="nb-btn-primary"
                                                        onClick={() => handleRunCell(cell.id)}
                                                        title={t("실행 (⌘Enter)", "Run cell (⌘Enter)")}
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 4,
                                                            height: 24,
                                                            padding: "0 9px",
                                                            borderRadius: 5,
                                                            border: "1px solid #18181b",
                                                            background: "#18181b",
                                                            color: "#ffffff",
                                                            fontSize: 11,
                                                            fontWeight: 600,
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <Play size={9.5} fill="#ffffff" />
                                                        <span>{t("실행", "Run")}</span>
                                                    </button>
                                                )}

                                                <button
                                                    type="button"
                                                    className="nb-icon-btn"
                                                    disabled={idx === 0}
                                                    onClick={() => {
                                                        notebook.moveCell(idx, idx - 1);
                                                        refresh();
                                                    }}
                                                    title={t("위로 이동", "Move up")}
                                                    style={{
                                                        width: 24,
                                                        height: 24,
                                                        borderRadius: 5,
                                                        border: "none",
                                                        background: "transparent",
                                                        color: idx === 0 ? "#d4d4d8" : "#71717a",
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        justifyContent: "center",
                                                        cursor: idx === 0 ? "default" : "pointer",
                                                    }}
                                                >
                                                    <ArrowUp size={12} />
                                                </button>
                                                <button
                                                    type="button"
                                                    className="nb-icon-btn"
                                                    disabled={idx === spec.cells.length - 1}
                                                    onClick={() => {
                                                        notebook.moveCell(idx, idx + 1);
                                                        refresh();
                                                    }}
                                                    title={t("아래로 이동", "Move down")}
                                                    style={{
                                                        width: 24,
                                                        height: 24,
                                                        borderRadius: 5,
                                                        border: "none",
                                                        background: "transparent",
                                                        color: idx === spec.cells.length - 1 ? "#d4d4d8" : "#71717a",
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        justifyContent: "center",
                                                        cursor: idx === spec.cells.length - 1 ? "default" : "pointer",
                                                    }}
                                                >
                                                    <ArrowDown size={12} />
                                                </button>
                                                <button
                                                    type="button"
                                                    className="nb-icon-btn danger"
                                                    onClick={() => {
                                                        notebook.removeCell(cell.id);
                                                        refresh();
                                                    }}
                                                    title={t("셀 삭제", "Delete cell")}
                                                    style={{
                                                        width: 24,
                                                        height: 24,
                                                        borderRadius: 5,
                                                        border: "none",
                                                        background: "transparent",
                                                        color: "#a1a1aa",
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        justifyContent: "center",
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    <Trash2 size={12} />
                                                </button>
                                            </div>
                                        </div>

                                        {/* Studio Code Editor Surface with Line-Number Gutter (Zero Resize Handle Clutter) */}
                                        <div style={{display: "flex", background: "#fcfcfd"}}>
                                            <div
                                                aria-hidden="true"
                                                style={{
                                                    width: 38,
                                                    flexShrink: 0,
                                                    padding: "12px 10px 12px 0",
                                                    background: "#f8fafc",
                                                    borderRight: "1px solid #f1f5f9",
                                                    textAlign: "right",
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 11,
                                                    lineHeight: "21px",
                                                    color: "#a1a1aa",
                                                    userSelect: "none",
                                                }}
                                            >
                                                {Array.from({length: lineCount}, (_, n) => (
                                                    <div key={n}>{n + 1}</div>
                                                ))}
                                            </div>
                                            <textarea
                                                className="nb-code-input"
                                                value={cell.source}
                                                spellCheck={false}
                                                wrap="off"
                                                onChange={e => {
                                                    notebook.updateCell(cell.id, {source: e.target.value});
                                                    refresh();
                                                }}
                                                onKeyDown={e => handleEditorKeyDown(e, cell)}
                                                placeholder={
                                                    cell.type === "sql"
                                                        ? "SELECT * FROM sheet-q4-rev LIMIT 10"
                                                        : cell.type === "js"
                                                          ? "return sum(tables['sheet-q4-rev'].map(r => r['Q4 매출 (원)']));"
                                                          : "### Heading\nWrite Markdown notes..."
                                                }
                                                style={{
                                                    flex: 1,
                                                    display: "block",
                                                    width: "100%",
                                                    height: editorHeight,
                                                    minHeight: 68,
                                                    boxSizing: "border-box",
                                                    border: "none",
                                                    resize: "none",
                                                    whiteSpace: "pre",
                                                    overflowX: "auto",
                                                    overflowY: "hidden",
                                                    padding: "12px 14px",
                                                    background: "#fcfcfd",
                                                    color: "#18181b",
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 12.5,
                                                    lineHeight: "21px",
                                                    tabSize: 2,
                                                }}
                                            />
                                        </div>

                                        {/* Precision Output Area */}
                                        {!isMd && cell.outputKind !== "none" && (
                                            <div
                                                style={{
                                                    borderTop: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    padding: "14px 16px 16px",
                                                }}
                                            >
                                                {/* SCALAR KPI CARD */}
                                                {cell.outputKind === "scalar" && (
                                                    <div
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            gap: 16,
                                                            flexWrap: "wrap",
                                                            padding: "14px 18px",
                                                            borderRadius: 8,
                                                            border: "1px solid #e4e4e7",
                                                            background: "#fafafa",
                                                        }}
                                                    >
                                                        <div style={{display: "flex", flexDirection: "column", gap: 3}}>
                                                            <span
                                                                style={{
                                                                    fontSize: 10.5,
                                                                    fontFamily: MONO_FONT,
                                                                    color: "#71717a",
                                                                    textTransform: "uppercase",
                                                                    letterSpacing: "0.04em",
                                                                }}
                                                            >
                                                                {cell.name || cell.id} · SCALAR
                                                            </span>
                                                            <div
                                                                style={{
                                                                    fontSize: 28,
                                                                    fontWeight: 700,
                                                                    letterSpacing: "-0.025em",
                                                                    color: "#09090b",
                                                                    fontVariantNumeric: "tabular-nums",
                                                                    lineHeight: 1.15,
                                                                }}
                                                            >
                                                                {formatNumberDisplay(parsedScalar)}
                                                            </div>
                                                        </div>
                                                        <button
                                                            type="button"
                                                            className="nb-btn"
                                                            onClick={() => copyText(copyKey, bindingToken)}
                                                            style={{
                                                                display: "inline-flex",
                                                                alignItems: "center",
                                                                gap: 5,
                                                                height: 26,
                                                                padding: "0 9px",
                                                                borderRadius: 6,
                                                                border: "1px solid #e4e4e7",
                                                                background: "#ffffff",
                                                                color: "#3f3f46",
                                                                fontSize: 11,
                                                                fontFamily: MONO_FONT,
                                                                cursor: "pointer",
                                                            }}
                                                        >
                                                            {isCopiedBinding ? (
                                                                <Check size={11} color="#059669" />
                                                            ) : (
                                                                <Copy size={11} />
                                                            )}
                                                            <span>
                                                                {isCopiedBinding ? t("복사됨", "Copied") : bindingToken}
                                                            </span>
                                                        </button>
                                                    </div>
                                                )}

                                                {/* TABLE OUTPUT (Numeric Header + Cell Alignment Matched!) */}
                                                {cell.outputKind === "table" && parsedTable && (
                                                    <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                                                        <div
                                                            style={{
                                                                display: "flex",
                                                                alignItems: "center",
                                                                justifyContent: "space-between",
                                                                gap: 8,
                                                            }}
                                                        >
                                                            <div
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    gap: 6,
                                                                    fontSize: 11,
                                                                    color: "#71717a",
                                                                    fontFamily: MONO_FONT,
                                                                }}
                                                            >
                                                                <Table2 size={12} color="#71717a" />
                                                                <span>
                                                                    {t(
                                                                        `${parsedTable.rows.length}행 · ${parsedTable.columns.length}열`,
                                                                        `${parsedTable.rows.length} rows · ${parsedTable.columns.length} cols`,
                                                                    )}
                                                                </span>
                                                            </div>
                                                            <button
                                                                type="button"
                                                                className="nb-btn"
                                                                onClick={() => copyText(copyKey, bindingToken)}
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    gap: 5,
                                                                    height: 22,
                                                                    padding: "0 8px",
                                                                    borderRadius: 5,
                                                                    border: "1px solid #e4e4e7",
                                                                    background: "#ffffff",
                                                                    color: "#52525b",
                                                                    fontSize: 10.5,
                                                                    fontFamily: MONO_FONT,
                                                                    cursor: "pointer",
                                                                }}
                                                            >
                                                                {isCopiedBinding ? (
                                                                    <Check size={10.5} color="#059669" />
                                                                ) : (
                                                                    <Copy size={10.5} />
                                                                )}
                                                                <span>
                                                                    {isCopiedBinding ? t("복사됨", "Copied") : bindingToken}
                                                                </span>
                                                            </button>
                                                        </div>

                                                        {parsedTable.columns.length === 0 ? (
                                                            <div style={{fontSize: 12, color: "#71717a", padding: "8px 0"}}>
                                                                {t("결과 행이 없습니다.", "Empty result set.")}
                                                            </div>
                                                        ) : (
                                                            <div
                                                                style={{
                                                                    overflowX: "auto",
                                                                    border: "1px solid #e4e4e7",
                                                                    borderRadius: 8,
                                                                }}
                                                            >
                                                                <table
                                                                    style={{
                                                                        width: "100%",
                                                                        borderCollapse: "collapse",
                                                                        fontSize: 12.5,
                                                                    }}
                                                                >
                                                                    <thead>
                                                                        <tr style={{background: "#fafafa"}}>
                                                                            {parsedTable.columns.map(col => {
                                                                                const numCol = isColumnNumeric(parsedTable, col);
                                                                                return (
                                                                                    <th
                                                                                        key={col}
                                                                                        style={{
                                                                                            padding: "8px 16px",
                                                                                            fontSize: 11.5,
                                                                                            fontWeight: 600,
                                                                                            color: "#52525b",
                                                                                            textAlign: numCol ? "right" : "left",
                                                                                            borderBottom: "1px solid #e4e4e7",
                                                                                            whiteSpace: "nowrap",
                                                                                        }}
                                                                                    >
                                                                                        {col}
                                                                                    </th>
                                                                                );
                                                                            })}
                                                                        </tr>
                                                                    </thead>
                                                                    <tbody>
                                                                        {parsedTable.rows.length === 0 ? (
                                                                            <tr>
                                                                                <td
                                                                                    colSpan={parsedTable.columns.length}
                                                                                    style={{
                                                                                        padding: "16px",
                                                                                        textAlign: "center",
                                                                                        color: "#a1a1aa",
                                                                                        fontSize: 12,
                                                                                    }}
                                                                                >
                                                                                    {t("일치하는 행이 없습니다.", "No matching rows.")}
                                                                                </td>
                                                                            </tr>
                                                                        ) : (
                                                                            parsedTable.rows.map((row, rIdx) => (
                                                                                <tr
                                                                                    key={rIdx}
                                                                                    style={{
                                                                                        borderTop:
                                                                                            rIdx === 0
                                                                                                ? "none"
                                                                                                : "1px solid #f4f4f5",
                                                                                        background: "#ffffff",
                                                                                    }}
                                                                                >
                                                                                    {parsedTable.columns.map(col => {
                                                                                        const val = row[col];
                                                                                        const numCol = isColumnNumeric(parsedTable, col);
                                                                                        const isNum = typeof val === "number";
                                                                                        return (
                                                                                            <td
                                                                                                key={col}
                                                                                                style={{
                                                                                                    padding: "9px 16px",
                                                                                                    color:
                                                                                                        val === null
                                                                                                            ? "#a1a1aa"
                                                                                                            : "#18181b",
                                                                                                    fontFamily: isNum
                                                                                                        ? MONO_FONT
                                                                                                        : "inherit",
                                                                                                    fontVariantNumeric: isNum
                                                                                                        ? "tabular-nums"
                                                                                                        : undefined,
                                                                                                    textAlign:
                                                                                                        numCol || isNum
                                                                                                            ? "right"
                                                                                                            : "left",
                                                                                                    whiteSpace: "nowrap",
                                                                                                }}
                                                                                            >
                                                                                                {formatNumberDisplay(val)}
                                                                                            </td>
                                                                                        );
                                                                                    })}
                                                                                </tr>
                                                                            ))
                                                                        )}
                                                                    </tbody>
                                                                </table>
                                                            </div>
                                                        )}
                                                    </div>
                                                )}

                                                {/* CHART OUTPUT */}
                                                {cell.outputKind === "chart" && parsedChart && (
                                                    <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                                                        <div
                                                            style={{
                                                                display: "flex",
                                                                alignItems: "center",
                                                                justifyContent: "space-between",
                                                                gap: 8,
                                                            }}
                                                        >
                                                            <span
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    gap: 6,
                                                                    fontSize: 11,
                                                                    fontFamily: MONO_FONT,
                                                                    color: "#71717a",
                                                                    textTransform: "uppercase",
                                                                }}
                                                            >
                                                                <BarChart3 size={12} />
                                                                <span>
                                                                    {parsedChart.kind} chart · {parsedChart.data.length} pts
                                                                </span>
                                                            </span>
                                                            <button
                                                                type="button"
                                                                className="nb-btn"
                                                                onClick={() => copyText(copyKey, bindingToken)}
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    gap: 5,
                                                                    height: 22,
                                                                    padding: "0 8px",
                                                                    borderRadius: 5,
                                                                    border: "1px solid #e4e4e7",
                                                                    background: "#ffffff",
                                                                    color: "#52525b",
                                                                    fontSize: 10.5,
                                                                    fontFamily: MONO_FONT,
                                                                    cursor: "pointer",
                                                                }}
                                                            >
                                                                {isCopiedBinding ? (
                                                                    <Check size={10.5} color="#059669" />
                                                                ) : (
                                                                    <Copy size={10.5} />
                                                                )}
                                                                <span>
                                                                    {isCopiedBinding ? t("복사됨", "Copied") : bindingToken}
                                                                </span>
                                                            </button>
                                                        </div>
                                                        <NotebookSvgChart chart={parsedChart} />
                                                    </div>
                                                )}

                                                {/* ERROR OUTPUT */}
                                                {cell.outputKind === "error" && (
                                                    <div
                                                        role="alert"
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "flex-start",
                                                            gap: 8,
                                                            padding: "10px 12px",
                                                            borderRadius: 6,
                                                            background: "#fef2f2",
                                                            border: "1px solid #fecaca",
                                                            color: "#991b1b",
                                                            fontSize: 12,
                                                            fontFamily: MONO_FONT,
                                                            lineHeight: 1.5,
                                                        }}
                                                    >
                                                        <AlertCircle size={14} style={{flexShrink: 0, marginTop: 2}} />
                                                        <span style={{wordBreak: "break-word"}}>{parsedError}</span>
                                                    </div>
                                                )}
                                            </div>
                                        )}
                                    </article>
                                );
                            })
                        )}

                        {/* Subtle Bottom Insert Cell Strip */}
                        <div
                            style={{
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "center",
                                gap: 8,
                                paddingTop: 6,
                            }}
                        >
                            <button
                                type="button"
                                className="nb-btn"
                                onClick={() => handleAddCell("sql")}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    height: 28,
                                    padding: "0 11px",
                                    borderRadius: 999,
                                    border: "1px dashed #d4d4d8",
                                    background: "#ffffff",
                                    color: "#52525b",
                                    fontSize: 11.5,
                                    fontWeight: 500,
                                    cursor: "pointer",
                                }}
                            >
                                <Database size={11} />
                                <span>{t("SQL 셀 추가", "Add SQL")}</span>
                            </button>
                            <button
                                type="button"
                                className="nb-btn"
                                onClick={() => handleAddCell("js")}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    height: 28,
                                    padding: "0 11px",
                                    borderRadius: 999,
                                    border: "1px dashed #d4d4d8",
                                    background: "#ffffff",
                                    color: "#52525b",
                                    fontSize: 11.5,
                                    fontWeight: 500,
                                    cursor: "pointer",
                                }}
                            >
                                <Code2 size={11} />
                                <span>{t("JS 셀 추가", "Add JS")}</span>
                            </button>
                            <button
                                type="button"
                                className="nb-btn"
                                onClick={() => handleAddCell("markdown")}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    height: 28,
                                    padding: "0 11px",
                                    borderRadius: 999,
                                    border: "1px dashed #d4d4d8",
                                    background: "#ffffff",
                                    color: "#52525b",
                                    fontSize: 11.5,
                                    fontWeight: 500,
                                    cursor: "pointer",
                                }}
                            >
                                <FileText size={11} />
                                <span>{t("Markdown 추가", "Add Markdown")}</span>
                            </button>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    );
}
