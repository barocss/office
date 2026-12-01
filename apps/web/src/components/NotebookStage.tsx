import {useMemo, useState} from "react";
import type {KeyboardEvent, ReactNode} from "react";
import {
    AlertCircle,
    ArrowDown,
    ArrowUp,
    BarChart3,
    Check,
    Clock,
    Code2,
    Copy,
    Database,
    Eye,
    FileSpreadsheet,
    FileText,
    Pencil,
    Play,
    Plus,
    Table2,
    Terminal,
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

const CELL_TYPE_OPTIONS: Array<{type: NotebookCellType; label: string; badge: string}> = [
    {type: "sql", label: "SQL", badge: "SQL"},
    {type: "js", label: "JS", badge: "JS"},
    {type: "markdown", label: "MD", badge: "MD"},
];

const MONO_FONT = "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace";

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

function renderInlineMarkdown(text: string): ReactNode[] {
    const parts = text.split(/(`[^`]+`|\*\*[^*]+\*\*)/g);
    return parts.map((part, idx) => {
        if (part.startsWith("`") && part.endsWith("`") && part.length >= 2) {
            return (
                <code
                    key={idx}
                    style={{
                        fontFamily: MONO_FONT,
                        fontSize: "0.86em",
                        background: "#f4f4f5",
                        border: "1px solid #e4e4e7",
                        borderRadius: 4,
                        padding: "1px 5px",
                        color: "#09090b",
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
        <div style={{display: "flex", flexDirection: "column", gap: 6, color: "#27272a", fontSize: 13.5, lineHeight: 1.65}}>
            {lines.map((line, i) => {
                const trimmed = line.trim();
                if (!trimmed) return <div key={i} style={{height: 4}} />;
                if (trimmed.startsWith("### ")) {
                    return (
                        <h3 key={i} style={{margin: "4px 0 0", fontSize: 14.5, fontWeight: 600, color: "#09090b"}}>
                            {renderInlineMarkdown(trimmed.slice(4))}
                        </h3>
                    );
                }
                if (trimmed.startsWith("## ")) {
                    return (
                        <h2 key={i} style={{margin: "4px 0 0", fontSize: 16, fontWeight: 650, color: "#09090b", letterSpacing: "-0.01em"}}>
                            {renderInlineMarkdown(trimmed.slice(3))}
                        </h2>
                    );
                }
                if (trimmed.startsWith("# ")) {
                    return (
                        <h1 key={i} style={{margin: "2px 0 2px", fontSize: 19, fontWeight: 700, color: "#09090b", letterSpacing: "-0.02em"}}>
                            {renderInlineMarkdown(trimmed.slice(2))}
                        </h1>
                    );
                }
                if (trimmed.startsWith("- ") || trimmed.startsWith("* ")) {
                    return (
                        <div key={i} style={{display: "flex", gap: 8, paddingLeft: 4}}>
                            <span style={{color: "#71717a"}}>•</span>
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
    const points = chart.data ?? [];
    if (points.length === 0) {
        return (
            <div style={{fontSize: 12, color: "#71717a", padding: "12px 0"}}>
                No chart data points.
            </div>
        );
    }

    if (chart.kind === "line") {
        const width = 680;
        const height = 210;
        const padLeft = 52;
        const padRight = 24;
        const padTop = 20;
        const padBottom = 34;
        const plotW = width - padLeft - padRight;
        const plotH = height - padTop - padBottom;
        const values = points.map(p => p.value);
        const minV = Math.min(0, ...values);
        const maxV = Math.max(...values, minV + 1);
        const span = maxV - minV || 1;
        const coords = points.map((p, idx) => {
            const x = padLeft + (points.length === 1 ? plotW / 2 : (idx / (points.length - 1)) * plotW);
            const y = padTop + plotH - ((p.value - minV) / span) * plotH;
            return {x, y, label: p.label, value: p.value};
        });
        const poly = coords.map(c => `${c.x},${c.y}`).join(" ");
        return (
            <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                {chart.title && (
                    <div style={{fontSize: 13, fontWeight: 600, color: "#09090b"}}>{chart.title}</div>
                )}
                <svg viewBox={`0 0 ${width} ${height}`} style={{width: "100%", maxWidth: 720, height: "auto", display: "block"}}>
                    {[0, 0.25, 0.5, 0.75, 1].map((t, i) => {
                        const y = padTop + plotH * (1 - t);
                        const tickVal = minV + span * t;
                        return (
                            <g key={i}>
                                <line x1={padLeft} y1={y} x2={width - padRight} y2={y} stroke="#e4e4e7" strokeWidth={1} />
                                <text x={padLeft - 8} y={y + 3.5} textAnchor="end" fontSize={10} fill="#71717a" fontFamily={MONO_FONT}>
                                    {formatNumberDisplay(Math.round(tickVal * 10) / 10)}
                                </text>
                            </g>
                        );
                    })}
                    <polyline fill="none" stroke="#09090b" strokeWidth={2} points={poly} />
                    {coords.map((c, idx) => (
                        <g key={idx}>
                            <circle cx={c.x} cy={c.y} r={4} fill="#ffffff" stroke="#09090b" strokeWidth={2} />
                            <text x={c.x} y={c.y - 10} textAnchor="middle" fontSize={10.5} fontWeight={600} fill="#09090b" fontFamily={MONO_FONT}>
                                {formatNumberDisplay(c.value)}
                            </text>
                            <text x={c.x} y={height - 10} textAnchor="middle" fontSize={10.5} fill="#52525b">
                                {c.label.length > 14 ? `${c.label.slice(0, 13)}…` : c.label}
                            </text>
                        </g>
                    ))}
                </svg>
            </div>
        );
    }

    // Horizontal bar chart (Swiss-minimal monochrome + subtle accent for leader)
    const width = 680;
    const rowH = 34;
    const padTop = 8;
    const padBottom = 10;
    const labelW = 160;
    const valueW = 84;
    const barAreaW = width - labelW - valueW - 24;
    const height = padTop + padBottom + points.length * rowH;
    const maxVal = Math.max(...points.map(p => Math.abs(p.value)), 1);
    const topVal = Math.max(...points.map(p => p.value));

    return (
        <div style={{display: "flex", flexDirection: "column", gap: 8}}>
            {chart.title && (
                <div style={{fontSize: 13, fontWeight: 600, color: "#09090b"}}>{chart.title}</div>
            )}
            <svg viewBox={`0 0 ${width} ${height}`} style={{width: "100%", maxWidth: 740, height: "auto", display: "block"}}>
                {/* Subtle vertical baseline */}
                <line x1={labelW} y1={padTop} x2={labelW} y2={height - padBottom} stroke="#d4d4d8" strokeWidth={1} />
                {points.map((pt, idx) => {
                    const y = padTop + idx * rowH;
                    const barW = Math.max(2, (Math.abs(pt.value) / maxVal) * barAreaW);
                    const isLeader = pt.value === topVal && points.length > 1;
                    const fill = isLeader ? "#2563eb" : "#09090b";
                    const labelText = pt.label.length > 20 ? `${pt.label.slice(0, 19)}…` : pt.label;
                    return (
                        <g key={idx}>
                            <text
                                x={labelW - 10}
                                y={y + 20}
                                textAnchor="end"
                                fontSize={11.5}
                                fontWeight={isLeader ? 600 : 500}
                                fill="#27272a"
                            >
                                {labelText}
                            </text>
                            <rect
                                x={labelW}
                                y={y + 7}
                                width={barAreaW}
                                height={18}
                                rx={3}
                                fill="#f4f4f5"
                            />
                            <rect
                                x={labelW}
                                y={y + 7}
                                width={barW}
                                height={18}
                                rx={3}
                                fill={fill}
                            />
                            <text
                                x={labelW + barAreaW + 10}
                                y={y + 20}
                                textAnchor="start"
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
    );
}

export default function NotebookStage({workspace, unit, onMutated}: NotebookStageProps) {
    const {t} = useLocale();
    const [rev, setRev] = useState(0);
    const [copiedKey, setCopiedKey] = useState<string | null>(null);
    const [editingMdIds, setEditingMdIds] = useState<Record<string, boolean>>({});

    const notebook = useMemo(() => new NotebookFacade(workspace, unit), [workspace, unit]);
    const spec = useMemo(() => notebook.getSpec(), [notebook, rev]);
    const dataSources = useMemo(() => notebook.listDataSources(), [notebook, rev]);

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
                  : `## ${t("분석 메모", "Analysis Note")}\n${t("핵심 인사이트를 작성하세요.", "Write your findings here.")}`;
        const created = notebook.addCell({
            type,
            name: `${type}_${spec.cells.length + 1}`,
            source: defaultSrc,
        });
        if (type === "markdown") {
            setEditingMdIds(prev => ({...prev, [created.id]: true}));
        }
        refresh();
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

    return (
        <div
            className="nb-stage-root"
            style={{
                flex: 1,
                minHeight: 0,
                display: "flex",
                flexDirection: "column",
                background: "#fafafa",
                color: "#09090b",
            }}
        >
            <style>{`
                .nb-btn:hover { background: #f4f4f5 !important; border-color: #d4d4d8 !important; }
                .nb-btn-primary:hover { background: #27272a !important; }
                .nb-icon-btn:hover:not(:disabled) { background: #f4f4f5 !important; color: #09090b !important; }
                .nb-icon-btn.danger:hover:not(:disabled) { background: #fef2f2 !important; color: #dc2626 !important; border-color: #fecaca !important; }
                .nb-source-pill:hover { background: #f4f4f5 !important; border-color: #a1a1aa !important; }
                .nb-code-input:focus { outline: none; background: #ffffff !important; }
                .nb-name-input:focus { outline: none; border-color: #09090b !important; background: #ffffff !important; }
            `}</style>

            {/* Top Action Bar */}
            <div
                style={{
                    minHeight: 48,
                    padding: "8px 20px",
                    background: "#ffffff",
                    borderBottom: "1px solid #e4e4e7",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 12,
                    flexWrap: "wrap",
                    flexShrink: 0,
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 10, minWidth: 0}}>
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            justifyContent: "center",
                            width: 24,
                            height: 24,
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#fafafa",
                            color: "#09090b",
                            flexShrink: 0,
                        }}
                    >
                        <Terminal size={13} />
                    </span>
                    <span
                        style={{
                            fontSize: 13.5,
                            fontWeight: 650,
                            color: "#09090b",
                            whiteSpace: "nowrap",
                            overflow: "hidden",
                            textOverflow: "ellipsis",
                            maxWidth: 260,
                        }}
                        title={spec.title}
                    >
                        {spec.title}
                    </span>
                    <span
                        style={{
                            fontSize: 10.5,
                            fontFamily: MONO_FONT,
                            padding: "2px 7px",
                            borderRadius: 999,
                            border: "1px solid #e4e4e7",
                            background: "#fafafa",
                            color: "#52525b",
                        }}
                    >
                        {unit.id}
                    </span>
                </div>

                <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                    <button
                        type="button"
                        className="nb-btn-primary"
                        onClick={handleRunAll}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 6,
                            height: 30,
                            padding: "0 12px",
                            borderRadius: 6,
                            border: "1px solid #09090b",
                            background: "#09090b",
                            color: "#ffffff",
                            fontSize: 12,
                            fontWeight: 600,
                            cursor: "pointer",
                        }}
                    >
                        <Play size={12} fill="#ffffff" />
                        <span>{t("모두 실행", "Run All")}</span>
                    </button>

                    <span style={{width: 1, height: 18, background: "#e4e4e7", margin: "0 2px"}} />

                    <button
                        type="button"
                        className="nb-btn"
                        onClick={() => handleAddCell("sql")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 30,
                            padding: "0 10px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                            color: "#09090b",
                            fontSize: 12,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        <Plus size={12} />
                        <span>{t("SQL 셀", "SQL Cell")}</span>
                    </button>
                    <button
                        type="button"
                        className="nb-btn"
                        onClick={() => handleAddCell("js")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 30,
                            padding: "0 10px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                            color: "#09090b",
                            fontSize: 12,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        <Plus size={12} />
                        <span>{t("JS 셀", "JS Cell")}</span>
                    </button>
                    <button
                        type="button"
                        className="nb-btn"
                        onClick={() => handleAddCell("markdown")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 30,
                            padding: "0 10px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                            color: "#09090b",
                            fontSize: 12,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        <Plus size={12} />
                        <span>{t("Markdown 셀", "Markdown Cell")}</span>
                    </button>
                </div>
            </div>

            {/* Live Workspace Data Sources Strip */}
            <div
                style={{
                    padding: "7px 20px",
                    background: "#fafafa",
                    borderBottom: "1px solid #e4e4e7",
                    display: "flex",
                    alignItems: "center",
                    gap: 8,
                    flexWrap: "wrap",
                    flexShrink: 0,
                }}
            >
                <span style={{fontSize: 11, fontWeight: 600, color: "#71717a", letterSpacing: "0.02em", textTransform: "uppercase"}}>
                    {t("연결 가능 데이터 소스 (FROM)", "Live Data Sources (FROM)")}
                </span>
                {dataSources.length === 0 ? (
                    <span style={{fontSize: 11.5, color: "#a1a1aa"}}>
                        {t("워크스페이스에 시트 또는 데이터베이스가 없습니다.", "No sheets or databases in workspace.")}
                    </span>
                ) : (
                    dataSources.map(ds => {
                        const key = `ds:${ds.id}`;
                        const isCopied = copiedKey === key;
                        return (
                            <button
                                key={ds.id}
                                type="button"
                                className="nb-source-pill"
                                onClick={() => copyText(key, ds.id)}
                                title={
                                    ds.columns.length > 0
                                        ? `${ds.title} (${ds.rowCount} rows) — Columns: ${ds.columns.join(", ")}`
                                        : `${ds.title} (${ds.rowCount} rows)`
                                }
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    padding: "3px 8px",
                                    borderRadius: 999,
                                    border: "1px solid #e4e4e7",
                                    background: "#ffffff",
                                    color: "#27272a",
                                    fontSize: 11,
                                    fontFamily: MONO_FONT,
                                    cursor: "pointer",
                                }}
                            >
                                {ds.kind === "sheet" ? (
                                    <FileSpreadsheet size={11} color="#059669" />
                                ) : (
                                    <Database size={11} color="#2563eb" />
                                )}
                                <span>{ds.id}</span>
                                <span style={{color: "#a1a1aa"}}>({ds.rowCount})</span>
                                {isCopied ? <Check size={10} color="#059669" /> : <Copy size={10} color="#a1a1aa" />}
                            </button>
                        );
                    })
                )}
            </div>

            {/* Scrollable Notebook Canvas */}
            <div style={{flex: 1, overflowY: "auto", padding: "24px 20px 64px"}}>
                <div style={{maxWidth: 920, margin: "0 auto", display: "flex", flexDirection: "column", gap: 16}}>
                    {/* Notebook Header Card */}
                    <section
                        style={{
                            background: "#ffffff",
                            border: "1px solid #e4e4e7",
                            borderRadius: 10,
                            padding: "20px 22px",
                            display: "flex",
                            flexDirection: "column",
                            gap: 8,
                        }}
                    >
                        <input
                            value={spec.title}
                            onChange={e => {
                                notebook.setHeader({title: e.target.value});
                                refresh();
                            }}
                            placeholder={t("노트북 제목을 입력하세요", "Notebook title")}
                            style={{
                                border: "none",
                                outline: "none",
                                background: "transparent",
                                fontSize: 22,
                                fontWeight: 700,
                                letterSpacing: "-0.02em",
                                color: "#09090b",
                                width: "100%",
                            }}
                        />
                        <textarea
                            rows={2}
                            value={spec.description}
                            onChange={e => {
                                notebook.setHeader({description: e.target.value});
                                refresh();
                            }}
                            placeholder={t("노트북 설명을 입력하세요", "Notebook description")}
                            style={{
                                border: "none",
                                outline: "none",
                                resize: "none",
                                background: "transparent",
                                fontSize: 13,
                                lineHeight: 1.5,
                                color: "#52525b",
                                width: "100%",
                                fontFamily: "inherit",
                            }}
                        />
                        <div style={{display: "flex", alignItems: "center", gap: 10, fontSize: 11, color: "#71717a", paddingTop: 2}}>
                            <span style={{fontFamily: MONO_FONT}}>
                                {t(`${spec.cells.length}개 셀`, `${spec.cells.length} cells`)}
                            </span>
                            <span>·</span>
                            <span>
                                {t("⌘Enter / Ctrl+Enter로 셀 실행", "Press ⌘Enter / Ctrl+Enter to run cell")}
                            </span>
                            <span>·</span>
                            <span style={{fontFamily: MONO_FONT}}>
                                {`{{${unit.id}!<cellName>}}`}
                            </span>
                        </div>
                    </section>

                    {/* Cell Stack */}
                    {spec.cells.length === 0 ? (
                        <div
                            style={{
                                background: "#ffffff",
                                border: "1px dashed #d4d4d8",
                                borderRadius: 10,
                                padding: "36px 20px",
                                textAlign: "center",
                                color: "#71717a",
                                fontSize: 13,
                            }}
                        >
                            {t(
                                "셀이 없습니다. 상단에서 + SQL 셀, + JS 셀 또는 + Markdown 셀을 추가해 보세요.",
                                "No cells yet. Add an SQL, JS, or Markdown cell from the toolbar above.",
                            )}
                        </div>
                    ) : (
                        spec.cells.map((cell, idx) => {
                            const isMd = cell.type === "markdown";
                            const isEditingMd = isMd && (Boolean(editingMdIds[cell.id]) || !cell.source.trim());
                            const bindingToken = cell.name ? `{{${unit.id}!${cell.name}}}` : `{{${unit.id}!${cell.id}}}`;
                            const copyKey = `bind:${cell.id}`;
                            const isCopiedBinding = copiedKey === copyKey;
                            const lineCount = Math.max(3, Math.min(18, cell.source.split("\n").length + 1));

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
                                cell.outputKind === "error" ? safeParseJson<string>(cell.outputJson) ?? cell.outputJson : null;

                            return (
                                <article
                                    key={cell.id}
                                    style={{
                                        background: "#ffffff",
                                        border: "1px solid #e4e4e7",
                                        borderRadius: 10,
                                        overflow: "hidden",
                                    }}
                                >
                                    {/* Cell Header Toolbar */}
                                    <div
                                        style={{
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            gap: 8,
                                            padding: "7px 12px",
                                            background: "#fafafa",
                                            borderBottom: "1px solid #e4e4e7",
                                            flexWrap: "wrap",
                                        }}
                                    >
                                        <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                                            {/* Cell Index Badge */}
                                            <span
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                    minWidth: 24,
                                                    height: 22,
                                                    padding: "0 6px",
                                                    borderRadius: 5,
                                                    border: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 11,
                                                    fontWeight: 600,
                                                    color: "#71717a",
                                                }}
                                            >
                                                {String(idx + 1).padStart(2, "0")}
                                            </span>

                                            {/* Cell Type Selector (SQL / JS / MD) */}
                                            <div
                                                role="group"
                                                aria-label={t("셀 유형", "Cell type")}
                                                style={{
                                                    display: "inline-flex",
                                                    border: "1px solid #e4e4e7",
                                                    borderRadius: 6,
                                                    overflow: "hidden",
                                                    background: "#ffffff",
                                                }}
                                            >
                                                {CELL_TYPE_OPTIONS.map(opt => {
                                                    const active = cell.type === opt.type;
                                                    return (
                                                        <button
                                                            key={opt.type}
                                                            type="button"
                                                            onClick={() => {
                                                                notebook.updateCell(cell.id, {type: opt.type});
                                                                refresh();
                                                            }}
                                                            style={{
                                                                border: "none",
                                                                borderRight: opt.type !== "markdown" ? "1px solid #e4e4e7" : "none",
                                                                padding: "3px 8px",
                                                                fontSize: 11,
                                                                fontFamily: MONO_FONT,
                                                                fontWeight: active ? 700 : 500,
                                                                background: active ? "#09090b" : "#ffffff",
                                                                color: active ? "#ffffff" : "#71717a",
                                                                cursor: "pointer",
                                                            }}
                                                        >
                                                            {opt.label}
                                                        </button>
                                                    );
                                                })}
                                            </div>

                                            {/* Editable Cell Name Identifier */}
                                            <label
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    fontSize: 11.5,
                                                    color: "#71717a",
                                                    fontFamily: MONO_FONT,
                                                }}
                                                title={t(
                                                    "문서/슬라이드 바인딩에 사용할 셀 이름 ({{nb!name}})",
                                                    "Cell identifier for Docs/Slides binding ({{nb!name}})",
                                                )}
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
                                                        width: 132,
                                                        height: 24,
                                                        padding: "0 7px",
                                                        borderRadius: 5,
                                                        border: "1px solid #e4e4e7",
                                                        background: "#ffffff",
                                                        color: "#09090b",
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 11.5,
                                                    }}
                                                />
                                            </label>
                                        </div>

                                        {/* Right Cell Controls */}
                                        <div style={{display: "flex", alignItems: "center", gap: 5}}>
                                            {!isMd && cell.lastRunAt && (
                                                <span
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 4,
                                                        padding: "2px 7px",
                                                        borderRadius: 999,
                                                        border: "1px solid #e4e4e7",
                                                        background: "#ffffff",
                                                        color: "#71717a",
                                                        fontSize: 10.5,
                                                        fontFamily: MONO_FONT,
                                                    }}
                                                    title={cell.lastRunAt}
                                                >
                                                    <Clock size={10} />
                                                    <span>{cell.durationMs}ms</span>
                                                </span>
                                            )}

                                            {isMd ? (
                                                <button
                                                    type="button"
                                                    className="nb-btn"
                                                    onClick={() =>
                                                        setEditingMdIds(prev => ({...prev, [cell.id]: !isEditingMd}))
                                                    }
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 5,
                                                        height: 26,
                                                        padding: "0 9px",
                                                        borderRadius: 6,
                                                        border: "1px solid #e4e4e7",
                                                        background: "#ffffff",
                                                        color: "#09090b",
                                                        fontSize: 11.5,
                                                        fontWeight: 500,
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    {isEditingMd ? <Eye size={11} /> : <Pencil size={11} />}
                                                    <span>{isEditingMd ? t("미리보기", "Preview") : t("편집", "Edit")}</span>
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
                                                        gap: 5,
                                                        height: 26,
                                                        padding: "0 10px",
                                                        borderRadius: 6,
                                                        border: "1px solid #09090b",
                                                        background: "#09090b",
                                                        color: "#ffffff",
                                                        fontSize: 11.5,
                                                        fontWeight: 600,
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    <Play size={10} fill="#ffffff" />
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
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                    width: 26,
                                                    height: 26,
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    color: idx === 0 ? "#d4d4d8" : "#52525b",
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
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                    width: 26,
                                                    height: 26,
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    color: idx === spec.cells.length - 1 ? "#d4d4d8" : "#52525b",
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
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                    width: 26,
                                                    height: 26,
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    color: "#71717a",
                                                    cursor: "pointer",
                                                }}
                                            >
                                                <Trash2 size={12} />
                                            </button>
                                        </div>
                                    </div>

                                    {/* Cell Editor / Markdown View */}
                                    <div style={{background: isMd && !isEditingMd ? "#ffffff" : "#fcfcfd"}}>
                                        {isMd && !isEditingMd ? (
                                            <div
                                                onDoubleClick={() =>
                                                    setEditingMdIds(prev => ({...prev, [cell.id]: true}))
                                                }
                                                style={{padding: "16px 18px", cursor: "text"}}
                                                title={t("더블 클릭하여 편집", "Double-click to edit")}
                                            >
                                                <MarkdownPreview source={cell.source} />
                                            </div>
                                        ) : (
                                            <div style={{position: "relative"}}>
                                                <textarea
                                                    className="nb-code-input"
                                                    rows={lineCount}
                                                    value={cell.source}
                                                    spellCheck={false}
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
                                                              : "# Heading\nWrite Markdown notes..."
                                                    }
                                                    style={{
                                                        display: "block",
                                                        width: "100%",
                                                        boxSizing: "border-box",
                                                        border: "none",
                                                        resize: "vertical",
                                                        padding: "13px 16px",
                                                        background: "#fcfcfd",
                                                        color: "#09090b",
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 12.5,
                                                        lineHeight: 1.6,
                                                        tabSize: 2,
                                                    }}
                                                />
                                                <div
                                                    style={{
                                                        position: "absolute",
                                                        right: 10,
                                                        bottom: 7,
                                                        pointerEvents: "none",
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 4,
                                                        fontSize: 10,
                                                        fontFamily: MONO_FONT,
                                                        color: "#a1a1aa",
                                                    }}
                                                >
                                                    {cell.type === "sql" ? (
                                                        <Database size={10} />
                                                    ) : cell.type === "js" ? (
                                                        <Code2 size={10} />
                                                    ) : (
                                                        <FileText size={10} />
                                                    )}
                                                    <span>⌘↵</span>
                                                </div>
                                            </div>
                                        )}
                                    </div>

                                    {/* Cell Output Area */}
                                    {!isMd && cell.outputKind !== "none" && (
                                        <div
                                            style={{
                                                borderTop: "1px solid #e4e4e7",
                                                background: "#ffffff",
                                                padding: "14px 16px",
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
                                                    <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                                        <span
                                                            style={{
                                                                fontSize: 11,
                                                                fontFamily: MONO_FONT,
                                                                color: "#71717a",
                                                                textTransform: "uppercase",
                                                                letterSpacing: "0.03em",
                                                            }}
                                                        >
                                                            {cell.name || cell.id} · SCALAR
                                                        </span>
                                                        <div
                                                            style={{
                                                                fontSize: 28,
                                                                fontWeight: 700,
                                                                letterSpacing: "-0.02em",
                                                                color: "#09090b",
                                                                fontVariantNumeric: "tabular-nums",
                                                                lineHeight: 1.15,
                                                            }}
                                                        >
                                                            {formatNumberDisplay(parsedScalar)}
                                                        </div>
                                                    </div>

                                                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                                        <span
                                                            style={{
                                                                fontSize: 11,
                                                                fontFamily: MONO_FONT,
                                                                color: "#71717a",
                                                                padding: "4px 8px",
                                                                borderRadius: 6,
                                                                border: "1px solid #e4e4e7",
                                                                background: "#ffffff",
                                                            }}
                                                        >
                                                            {cell.durationMs}ms
                                                        </span>
                                                        <button
                                                            type="button"
                                                            className="nb-btn"
                                                            onClick={() => copyText(copyKey, bindingToken)}
                                                            style={{
                                                                display: "inline-flex",
                                                                alignItems: "center",
                                                                gap: 6,
                                                                height: 30,
                                                                padding: "0 10px",
                                                                borderRadius: 6,
                                                                border: "1px solid #e4e4e7",
                                                                background: "#ffffff",
                                                                color: "#09090b",
                                                                fontSize: 11.5,
                                                                fontFamily: MONO_FONT,
                                                                fontWeight: 500,
                                                                cursor: "pointer",
                                                            }}
                                                        >
                                                            {isCopiedBinding ? (
                                                                <Check size={12} color="#059669" />
                                                            ) : (
                                                                <Copy size={12} />
                                                            )}
                                                            <span>
                                                                {isCopiedBinding
                                                                    ? t("복사됨", "Copied")
                                                                    : `${bindingToken} ${t("복사", "Copy")}`}
                                                            </span>
                                                        </button>
                                                    </div>
                                                </div>
                                            )}

                                            {/* TABLE OUTPUT */}
                                            {cell.outputKind === "table" && parsedTable && (
                                                <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                                                    <div
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            gap: 8,
                                                            flexWrap: "wrap",
                                                        }}
                                                    >
                                                        <div
                                                            style={{
                                                                display: "inline-flex",
                                                                alignItems: "center",
                                                                gap: 8,
                                                                fontSize: 11.5,
                                                                color: "#52525b",
                                                                fontFamily: MONO_FONT,
                                                            }}
                                                        >
                                                            <Table2 size={13} color="#52525b" />
                                                            <span>
                                                                {t(
                                                                    `${parsedTable.rows.length}행 · ${parsedTable.columns.length}열`,
                                                                    `${parsedTable.rows.length} rows · ${parsedTable.columns.length} cols`,
                                                                )}
                                                            </span>
                                                            <span
                                                                style={{
                                                                    padding: "1px 6px",
                                                                    borderRadius: 999,
                                                                    border: "1px solid #e4e4e7",
                                                                    background: "#fafafa",
                                                                    color: "#71717a",
                                                                    fontSize: 10.5,
                                                                }}
                                                            >
                                                                {cell.durationMs}ms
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
                                                                height: 24,
                                                                padding: "0 8px",
                                                                borderRadius: 5,
                                                                border: "1px solid #e4e4e7",
                                                                background: "#ffffff",
                                                                color: "#52525b",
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
                                                            <span>{isCopiedBinding ? t("복사됨", "Copied") : bindingToken}</span>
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
                                                                borderRadius: 7,
                                                            }}
                                                        >
                                                            <table
                                                                style={{
                                                                    width: "100%",
                                                                    borderCollapse: "collapse",
                                                                    fontSize: 12.5,
                                                                    textAlign: "left",
                                                                }}
                                                            >
                                                                <thead>
                                                                    <tr style={{background: "#fafafa"}}>
                                                                        {parsedTable.columns.map(col => (
                                                                            <th
                                                                                key={col}
                                                                                style={{
                                                                                    padding: "8px 12px",
                                                                                    fontWeight: 600,
                                                                                    color: "#27272a",
                                                                                    borderBottom: "1px solid #e4e4e7",
                                                                                    whiteSpace: "nowrap",
                                                                                }}
                                                                            >
                                                                                {col}
                                                                            </th>
                                                                        ))}
                                                                    </tr>
                                                                </thead>
                                                                <tbody>
                                                                    {parsedTable.rows.length === 0 ? (
                                                                        <tr>
                                                                            <td
                                                                                colSpan={parsedTable.columns.length}
                                                                                style={{
                                                                                    padding: "14px 12px",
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
                                                                                    borderTop: rIdx === 0 ? "none" : "1px solid #f4f4f5",
                                                                                    background: rIdx % 2 === 1 ? "#fcfcfd" : "#ffffff",
                                                                                }}
                                                                            >
                                                                                {parsedTable.columns.map(col => {
                                                                                    const val = row[col];
                                                                                    const isNum = typeof val === "number";
                                                                                    return (
                                                                                        <td
                                                                                            key={col}
                                                                                            style={{
                                                                                                padding: "7px 12px",
                                                                                                color: val === null ? "#a1a1aa" : "#09090b",
                                                                                                fontFamily: isNum ? MONO_FONT : "inherit",
                                                                                                fontVariantNumeric: isNum ? "tabular-nums" : undefined,
                                                                                                textAlign: isNum ? "right" : "left",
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
                                                                {parsedChart.kind} chart · {parsedChart.data.length} pts · {cell.durationMs}ms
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
                                                                height: 24,
                                                                padding: "0 8px",
                                                                borderRadius: 5,
                                                                border: "1px solid #e4e4e7",
                                                                background: "#ffffff",
                                                                color: "#52525b",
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
                                                            <span>{isCopiedBinding ? t("복사됨", "Copied") : bindingToken}</span>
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
                </div>
            </div>
        </div>
    );
}
