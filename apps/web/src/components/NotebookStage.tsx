import {useEffect, useMemo, useRef, useState} from "react";
import type {CSSProperties, KeyboardEvent, ReactNode} from "react";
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
    LayoutDashboard,
    Link2,
    PanelLeftClose,
    PanelLeftOpen,
    Pencil,
    PieChart,
    Play,
    Plus,
    Presentation,
    RefreshCw,
    Share2,
    SlidersHorizontal,
    Table2,
    Trash2,
    X,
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

type NotebookParam = ReturnType<NotebookFacade["getParams"]>[number];
type NotebookParamKind = NotebookParam["kind"];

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

    if (chart.kind === "pie") {
        const donutPalette = ["#18181b", "#3f3f46", "#71717a", "#a1a1aa", "#d4d4d8", "#52525b", "#27272a"];
        const slices = data.map((pt, idx) => ({
            label: pt.label,
            rawVal: pt.value,
            val: Math.max(0, Number.isFinite(pt.value) ? pt.value : 0),
            color: donutPalette[idx % donutPalette.length],
        }));
        const total = slices.reduce((acc, s) => acc + s.val, 0);
        const cx = 104;
        const cy = 104;
        const outerR = 82;
        const innerR = 52;

        let cursorAngle = -Math.PI / 2;
        const arcItems = slices.map(s => {
            const ratio = total > 0 ? s.val / total : 0;
            const sweep = ratio * Math.PI * 2;
            const start = cursorAngle;
            const end = start + sweep;
            cursorAngle = end;

            let pathD = "";
            if (ratio > 0 && ratio < 0.9999) {
                const x1 = cx + outerR * Math.cos(start);
                const y1 = cy + outerR * Math.sin(start);
                const x2 = cx + outerR * Math.cos(end);
                const y2 = cy + outerR * Math.sin(end);
                const x3 = cx + innerR * Math.cos(end);
                const y3 = cy + innerR * Math.sin(end);
                const x4 = cx + innerR * Math.cos(start);
                const y4 = cy + innerR * Math.sin(start);
                const largeArc = sweep > Math.PI ? 1 : 0;
                pathD = `M ${x1.toFixed(2)} ${y1.toFixed(2)} A ${outerR} ${outerR} 0 ${largeArc} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} L ${x3.toFixed(2)} ${y3.toFixed(2)} A ${innerR} ${innerR} 0 ${largeArc} 0 ${x4.toFixed(2)} ${y4.toFixed(2)} Z`;
            }
            return {...s, ratio, pathD};
        });

        const totalDisplay = formatNumberDisplay(Math.round(total * 100) / 100);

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
                        padding: "16px 20px",
                        display: "flex",
                        alignItems: "center",
                        gap: 24,
                        flexWrap: "wrap",
                    }}
                >
                    <svg
                        viewBox="0 0 208 208"
                        style={{width: 192, height: 192, flexShrink: 0, display: "block"}}
                        aria-label={chart.title || "Donut chart"}
                    >
                        {total <= 0 ? (
                            <circle
                                cx={cx}
                                cy={cy}
                                r={(outerR + innerR) / 2}
                                fill="none"
                                stroke="#e4e4e7"
                                strokeWidth={outerR - innerR}
                            />
                        ) : (
                            arcItems.map((slice, idx) => {
                                if (slice.ratio <= 0) return null;
                                if (slice.ratio >= 0.9999) {
                                    return (
                                        <circle
                                            key={idx}
                                            cx={cx}
                                            cy={cy}
                                            r={(outerR + innerR) / 2}
                                            fill="none"
                                            stroke={slice.color}
                                            strokeWidth={outerR - innerR}
                                        />
                                    );
                                }
                                return (
                                    <path
                                        key={idx}
                                        d={slice.pathD}
                                        fill={slice.color}
                                        stroke="#fafafa"
                                        strokeWidth={1.5}
                                        strokeLinejoin="round"
                                    />
                                );
                            })
                        )}
                        <text
                            x={cx}
                            y={cy - 8}
                            textAnchor="middle"
                            fontSize={9.5}
                            fontWeight={600}
                            fill="#71717a"
                            letterSpacing="0.06em"
                        >
                            TOTAL
                        </text>
                        <text
                            x={cx}
                            y={cy + 12}
                            textAnchor="middle"
                            fontSize={totalDisplay.length > 9 ? 12.5 : 15.5}
                            fontWeight={700}
                            fill="#09090b"
                            fontFamily={MONO_FONT}
                        >
                            {totalDisplay}
                        </text>
                    </svg>

                    <div
                        style={{
                            flex: 1,
                            minWidth: 210,
                            display: "flex",
                            flexDirection: "column",
                            gap: 2,
                        }}
                    >
                        {arcItems.map((slice, idx) => {
                            const pct = total > 0 ? (slice.ratio * 100).toFixed(1) : "0.0";
                            return (
                                <div
                                    key={idx}
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 12,
                                        padding: "6px 4px",
                                        borderTop: idx === 0 ? "none" : "1px solid #f4f4f5",
                                    }}
                                >
                                    <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0, flex: 1}}>
                                        <span
                                            style={{
                                                width: 10,
                                                height: 10,
                                                borderRadius: 3,
                                                background: slice.color,
                                                flexShrink: 0,
                                            }}
                                        />
                                        <span
                                            style={{
                                                fontSize: 12,
                                                fontWeight: 500,
                                                color: "#27272a",
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                                whiteSpace: "nowrap",
                                            }}
                                            title={slice.label}
                                        >
                                            {slice.label}
                                        </span>
                                    </div>
                                    <div
                                        style={{
                                            display: "inline-flex",
                                            alignItems: "baseline",
                                            gap: 10,
                                            flexShrink: 0,
                                            fontFamily: MONO_FONT,
                                            fontVariantNumeric: "tabular-nums",
                                        }}
                                    >
                                        <span style={{fontSize: 12, fontWeight: 600, color: "#09090b"}}>
                                            {formatNumberDisplay(slice.rawVal)}
                                        </span>
                                        <span
                                            style={{
                                                fontSize: 11,
                                                color: "#71717a",
                                                minWidth: 44,
                                                textAlign: "right",
                                            }}
                                        >
                                            {pct}%
                                        </span>
                                    </div>
                                </div>
                            );
                        })}
                    </div>
                </div>
            </div>
        );
    }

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

/* -------------------------------------------------------------------------- */
/* Lightweight Swiss-Minimal Syntax Highlighter & Synchronized Code Editor    */
/* -------------------------------------------------------------------------- */

const SQL_KEYWORDS = new Set([
    "SELECT",
    "DISTINCT",
    "FROM",
    "AS",
    "INNER",
    "LEFT",
    "RIGHT",
    "OUTER",
    "FULL",
    "CROSS",
    "JOIN",
    "ON",
    "WHERE",
    "AND",
    "OR",
    "NOT",
    "IS",
    "NULL",
    "TRUE",
    "FALSE",
    "CONTAINS",
    "LIKE",
    "GROUP",
    "BY",
    "ORDER",
    "ASC",
    "DESC",
    "LIMIT",
    "OFFSET",
    "HAVING",
]);

const SQL_FUNCS = new Set(["SUM", "AVG", "COUNT", "MIN", "MAX"]);

const JS_KEYWORDS = new Set([
    "const",
    "let",
    "var",
    "return",
    "if",
    "else",
    "for",
    "of",
    "in",
    "while",
    "function",
    "new",
    "throw",
    "try",
    "catch",
    "finally",
    "true",
    "false",
    "null",
    "undefined",
    "typeof",
    "switch",
    "case",
    "default",
    "break",
    "continue",
    "async",
    "await",
    "class",
]);

const JS_BUILTINS = new Set([
    "tables",
    "cells",
    "params",
    "sum",
    "avg",
    "min",
    "max",
    "round",
    "Math",
    "Number",
    "String",
    "Boolean",
    "Array",
    "Object",
    "JSON",
]);

const SQL_TOKEN_RE =
    /(\/\*[\s\S]*?(?:\*\/|$)|--[^\n]*|\{\{[^}\n]*\}\}|'(?:''|[^'])*'|"(?:""|[^"])*"|`[^`]*`|(?<![\p{L}\p{N}_$\-])\d+(?:\.\d+)?(?![\p{L}\p{N}_$\-])|(?<![\p{L}\p{N}_$\-])[A-Za-z_][A-Za-z0-9_]*(?![\p{L}\p{N}_$\-]))/gu;

const JS_TOKEN_RE =
    /(\/\*[\s\S]*?(?:\*\/|$)|\/\/[^\n]*|'(?:\\.|[^'\\])*'|"(?:\\.|[^"\\])*"|`(?:\\.|[^`\\])*`|(?<![\p{L}\p{N}_$])\d[\d_]*(?:\.[\d_]+)?(?![\p{L}\p{N}_$])|(?<![\p{L}\p{N}_$])[A-Za-z_$][A-Za-z0-9_$]*(?![\p{L}\p{N}_$]))/gu;

function highlightCodeTokens(source: string, cellType: NotebookCellType): ReactNode[] {
    if (!source) return [];

    if (cellType === "markdown") {
        const lines = source.split("\n");
        const nodes: ReactNode[] = [];
        lines.forEach((line, lineIdx) => {
            if (lineIdx > 0) nodes.push("\n");
            if (/^\s*#{1,6}\s/.test(line)) {
                nodes.push(
                    <span key={`md-h-${lineIdx}`} style={{color: "#1d4ed8"}}>
                        {line}
                    </span>,
                );
                return;
            }
            const parts = line.split(/(`[^`]*`|\*\*[^*]*\*\*)/g);
            parts.forEach((p, pi) => {
                if (!p) return;
                if (p.startsWith("`") && p.endsWith("`") && p.length >= 2) {
                    nodes.push(
                        <span key={`md-${lineIdx}-${pi}`} style={{color: "#059669"}}>
                            {p}
                        </span>,
                    );
                } else if (p.startsWith("**") && p.endsWith("**") && p.length >= 4) {
                    nodes.push(
                        <span key={`md-${lineIdx}-${pi}`} style={{color: "#0f766e"}}>
                            {p}
                        </span>,
                    );
                } else {
                    nodes.push(
                        <span key={`md-${lineIdx}-${pi}`} style={{color: "#18181b"}}>
                            {p}
                        </span>,
                    );
                }
            });
        });
        return nodes;
    }

    const re = cellType === "sql" ? SQL_TOKEN_RE : JS_TOKEN_RE;
    re.lastIndex = 0;
    const nodes: ReactNode[] = [];
    let lastIdx = 0;
    let match: RegExpExecArray | null;
    let keyIdx = 0;

    while ((match = re.exec(source)) !== null) {
        if (match.index > lastIdx) {
            nodes.push(
                <span key={keyIdx++} style={{color: "#18181b"}}>
                    {source.slice(lastIdx, match.index)}
                </span>,
            );
        }
        const tok = match[0];
        let color = "#18181b";

        if (tok.startsWith("/*") || tok.startsWith("--") || tok.startsWith("//")) {
            color = "#a1a1aa";
        } else if (cellType === "sql" && tok.startsWith("{{") && tok.endsWith("}}")) {
            color = "#0f766e";
        } else if (tok.startsWith("'") || tok.startsWith('"')) {
            color = "#059669";
        } else if (tok.startsWith("`")) {
            color = cellType === "sql" ? "#0f766e" : "#059669";
        } else if (/^\d/.test(tok)) {
            color = "#b45309";
        } else if (cellType === "sql") {
            const upper = tok.toUpperCase();
            if (SQL_KEYWORDS.has(upper)) {
                color = "#1d4ed8";
            } else if (SQL_FUNCS.has(upper)) {
                color = "#0f766e";
            }
        } else if (cellType === "js") {
            if (JS_KEYWORDS.has(tok)) {
                color = "#1d4ed8";
            } else if (JS_BUILTINS.has(tok)) {
                color = "#0f766e";
            }
        }

        nodes.push(
            <span key={keyIdx++} style={{color}}>
                {tok}
            </span>,
        );
        lastIdx = match.index + tok.length;
    }

    if (lastIdx < source.length) {
        nodes.push(
            <span key={keyIdx++} style={{color: "#18181b"}}>
                {source.slice(lastIdx)}
            </span>,
        );
    }

    return nodes;
}

const SHARED_CODE_LAYER_STYLE: CSSProperties = {
    fontFamily: MONO_FONT,
    fontSize: 12.5,
    lineHeight: "21px",
    padding: "12px 14px",
    whiteSpace: "pre",
    tabSize: 2,
    boxSizing: "border-box",
    margin: 0,
    border: "none",
    fontWeight: 400,
    letterSpacing: "normal",
    wordSpacing: "normal",
};

interface CodeCellEditorProps {
    cell: NotebookCell;
    lineCount: number;
    editorHeight: number;
    placeholder: string;
    onChange: (nextSource: string) => void;
    onKeyDown: (e: KeyboardEvent<HTMLTextAreaElement>) => void;
}

function CodeCellEditor({cell, lineCount, editorHeight, placeholder, onChange, onKeyDown}: CodeCellEditorProps) {
    const preRef = useRef<HTMLPreElement | null>(null);
    const highlighted = useMemo(() => highlightCodeTokens(cell.source, cell.type), [cell.source, cell.type]);

    return (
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
            <div
                style={{
                    position: "relative",
                    flex: 1,
                    minWidth: 0,
                    height: editorHeight,
                    minHeight: 68,
                    background: "#fcfcfd",
                    overflow: "hidden",
                }}
            >
                <pre
                    ref={preRef}
                    aria-hidden="true"
                    style={{
                        ...SHARED_CODE_LAYER_STYLE,
                        position: "absolute",
                        inset: 0,
                        overflow: "hidden",
                        pointerEvents: "none",
                        background: "transparent",
                        color: "#18181b",
                        zIndex: 0,
                    }}
                >
                    {highlighted}
                    {cell.source.endsWith("\n") || cell.source.length === 0 ? " " : ""}
                </pre>
                <textarea
                    className="nb-code-input"
                    value={cell.source}
                    spellCheck={false}
                    wrap="off"
                    onChange={e => onChange(e.target.value)}
                    onKeyDown={onKeyDown}
                    onScroll={e => {
                        if (preRef.current) {
                            preRef.current.scrollLeft = e.currentTarget.scrollLeft;
                            preRef.current.scrollTop = e.currentTarget.scrollTop;
                        }
                    }}
                    placeholder={placeholder}
                    style={{
                        ...SHARED_CODE_LAYER_STYLE,
                        position: "relative",
                        display: "block",
                        width: "100%",
                        height: "100%",
                        resize: "none",
                        overflowX: "auto",
                        overflowY: "hidden",
                        background: "transparent",
                        color: "transparent",
                        WebkitTextFillColor: "transparent",
                        caretColor: "#09090b",
                        zIndex: 1,
                    }}
                />
            </div>
        </div>
    );
}

export default function NotebookStage({workspace, unit, onMutated}: NotebookStageProps) {
    const {t} = useLocale();
    const [rev, setRev] = useState(0);
    const [appMode, setAppMode] = useState<boolean>(() => {
        if (typeof window === "undefined") return false;
        return new URLSearchParams(window.location.search).get("mode") === "app";
    });
    const [sidebarOpen, setSidebarOpen] = useState(true);
    const [expandedSources, setExpandedSources] = useState<Record<string, boolean>>({"sheet-q4-rev": true});
    const [copiedKey, setCopiedKey] = useState<string | null>(null);
    const [exportToast, setExportToast] = useState<Record<string, {ok: boolean; text: string}>>({});
    const [editingMdIds, setEditingMdIds] = useState<Record<string, boolean>>({});
    const [collapsedCodeIds, setCollapsedCodeIds] = useState<Record<string, boolean>>({});
    const [paramPopoverOpen, setParamPopoverOpen] = useState(false);
    const [paramKind, setParamKind] = useState<NotebookParamKind>("slider");
    const [paramName, setParamName] = useState("");
    const [paramLabel, setParamLabel] = useState("");
    const [paramMin, setParamMin] = useState("0");
    const [paramMax, setParamMax] = useState("100");
    const [paramStep, setParamStep] = useState("1");
    const [paramOptions, setParamOptions] = useState("Core, Enterprise");
    const [paramDefault, setParamDefault] = useState("0");
    const [paramFormError, setParamFormError] = useState<string | null>(null);
    const paramPopoverRef = useRef<HTMLDivElement | null>(null);
    const cellRefs = useRef<Record<string, HTMLElement | null>>({});
    const autoRanAppModeRef = useRef(false);

    const notebook = useMemo(() => new NotebookFacade(workspace, unit), [workspace, unit]);
    const spec = useMemo(() => notebook.getSpec(), [notebook, rev]);
    const params = spec.params ?? [];
    const dataSources = useMemo(() => notebook.listDataSources(), [notebook, rev]);

    const downstreamNamesByCellId = useMemo(() => {
        const nameById = new Map(spec.cells.map(c => [c.id, c.name || c.id]));
        const out: Record<string, string[]> = {};
        for (const c of spec.cells) {
            if (c.type === "markdown") continue;
            const depIds = notebook.getDownstreamCellIds(c.id);
            if (depIds.length > 0) {
                out[c.id] = depIds.map(id => nameById.get(id) ?? id);
            }
        }
        return out;
    }, [notebook, spec.cells]);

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

    // Auto-run once if opened directly in ?mode=app and no cells have been evaluated yet
    useEffect(() => {
        if (appMode && !autoRanAppModeRef.current && codeStats.exec > 0 && codeStats.ran === 0) {
            autoRanAppModeRef.current = true;
            notebook.runAll();
            setRev(r => r + 1);
            onMutated?.();
        }
    }, [appMode, codeStats.exec, codeStats.ran, notebook, onMutated]);

    const copyText = (key: string, text: string) => {
        if (typeof navigator !== "undefined" && navigator.clipboard) {
            navigator.clipboard.writeText(text).catch(() => {});
        }
        setCopiedKey(key);
        setTimeout(() => {
            setCopiedKey(prev => (prev === key ? null : prev));
        }, 1600);
    };

    const showExportToast = (key: string, ok: boolean, text: string) => {
        setExportToast(prev => ({...prev, [key]: {ok, text}}));
        setTimeout(() => {
            setExportToast(prev => {
                if (!prev[key]) return prev;
                const next = {...prev};
                delete next[key];
                return next;
            });
        }, 2800);
    };

    const toggleAppMode = (next: boolean) => {
        setAppMode(next);
        if (typeof window !== "undefined") {
            try {
                const url = new URL(window.location.href);
                if (next) url.searchParams.set("mode", "app");
                else url.searchParams.delete("mode");
                window.history.replaceState({}, "", url.toString());
            } catch {
                // Ignore history errors in sandboxed frames
            }
        }
        if (next && codeStats.exec > 0 && codeStats.ran === 0) {
            notebook.runAll();
            refresh();
        }
    };

    const copyAppModeLink = () => {
        let link = "?mode=app";
        if (typeof window !== "undefined") {
            try {
                const url = new URL(window.location.href);
                url.searchParams.set("mode", "app");
                link = url.toString();
            } catch {
                link = `${window.location.pathname}?mode=app`;
            }
        }
        copyText("app-link", link);
    };

    const handleExportToSheet = (cell: NotebookCell) => {
        const toastKey = `${cell.id}:sheet`;
        try {
            const res = notebook.exportTableToSheet(cell.id);
            refresh();
            showExportToast(
                toastKey,
                true,
                t(`시트 저장됨 (${res.sheetId})`, `Saved to ${res.sheetId}`),
            );
        } catch (err) {
            const msg = err instanceof Error ? err.message : String(err);
            showExportToast(toastKey, false, msg);
        }
    };

    const handleInsertToSlide = (cell: NotebookCell) => {
        const toastKey = `${cell.id}:slide`;
        try {
            let firstSlideUnitId = workspace.listUnits().find(u => u.kind === "slide")?.id;
            if (!firstSlideUnitId) {
                const created = workspace.createUnit({
                    id: "slide-nb-charts",
                    kind: "slide",
                    title: t("노트북 차트 슬라이드", "Notebook Charts"),
                });
                firstSlideUnitId = created.id;
            }
            const res = notebook.insertChartToSlide(cell.id, firstSlideUnitId);
            refresh();
            showExportToast(
                toastKey,
                true,
                t(`슬라이드 삽입 완료 (${res.slideUnitId})`, `Inserted to ${res.slideUnitId}`),
            );
        } catch (err) {
            const msg = err instanceof Error ? err.message : String(err);
            showExportToast(toastKey, false, msg);
        }
    };

    // Close parameter popover on outside click or Escape
    useEffect(() => {
        if (!paramPopoverOpen) return;
        const onMouseDown = (e: MouseEvent) => {
            if (paramPopoverRef.current && !paramPopoverRef.current.contains(e.target as Node)) {
                setParamPopoverOpen(false);
            }
        };
        const onKeyDown = (e: globalThis.KeyboardEvent) => {
            if (e.key === "Escape") setParamPopoverOpen(false);
        };
        window.addEventListener("mousedown", onMouseDown);
        window.addEventListener("keydown", onKeyDown);
        return () => {
            window.removeEventListener("mousedown", onMouseDown);
            window.removeEventListener("keydown", onKeyDown);
        };
    }, [paramPopoverOpen]);

    const handleRunAll = () => {
        notebook.runAll();
        refresh();
    };

    const handleRunCell = (cellId: string) => {
        notebook.runCellWithDownstream(cellId);
        refresh();
    };

    const handleParamValueChange = (param: NotebookParam, nextVal: string | number) => {
        notebook.setParamValue(param.name, nextVal, true);
        refresh();
    };

    const handleRemoveParam = (paramId: string) => {
        notebook.removeParam(paramId);
        refresh();
    };

    const handleAddMinRevenuePreset = () => {
        notebook.upsertParam({
            name: "min_revenue",
            label: t("최소 매출 (원)", "Min Revenue"),
            kind: "slider",
            value: 30000000,
            min: 0,
            max: 60000000,
            step: 5000000,
        });
        setParamFormError(null);
        setParamPopoverOpen(false);
        refresh();
    };

    const handleSubmitNewParam = () => {
        const cleanName = paramName.trim().replace(/\s+/g, "_");
        if (!cleanName) {
            setParamFormError(t("파라미터 이름을 입력하세요.", "Parameter name is required."));
            return;
        }
        const label = paramLabel.trim() || cleanName;
        if (paramKind === "slider") {
            const minNum = Number(paramMin);
            const maxNum = Number(paramMax);
            const stepNum = Number(paramStep);
            const defNum = Number(paramDefault);
            const min = Number.isFinite(minNum) ? minNum : 0;
            const max = Number.isFinite(maxNum) ? maxNum : Math.max(min + 100, 100);
            const step = Number.isFinite(stepNum) && stepNum > 0 ? stepNum : 1;
            const value = Number.isFinite(defNum) ? defNum : min;
            notebook.upsertParam({name: cleanName, label, kind: "slider", value, min, max, step});
        } else if (paramKind === "select") {
            const opts = paramOptions
                .split(",")
                .map(s => s.trim())
                .filter(Boolean);
            const finalOpts = opts.length > 0 ? opts : ["Option 1", "Option 2"];
            const value = paramDefault.trim() && finalOpts.includes(paramDefault.trim())
                ? paramDefault.trim()
                : finalOpts[0];
            notebook.upsertParam({name: cleanName, label, kind: "select", value, options: finalOpts});
        } else {
            notebook.upsertParam({name: cleanName, label, kind: "text", value: paramDefault});
        }
        setParamName("");
        setParamLabel("");
        setParamFormError(null);
        setParamPopoverOpen(false);
        refresh();
    };

    const renderInteractiveParamsStrip = (isAppView: boolean) => {
        if (params.length === 0) return null;
        return (
            <section
                aria-label={t("인터랙티브 파라미터", "Interactive Parameters")}
                style={{
                    border: "1px solid #e4e4e7",
                    borderRadius: 10,
                    background: "#fafafa",
                    padding: "12px 14px",
                    display: "flex",
                    flexDirection: "column",
                    gap: 10,
                }}
            >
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
                            fontSize: 10.5,
                            fontWeight: 650,
                            fontFamily: MONO_FONT,
                            letterSpacing: "0.05em",
                            textTransform: "uppercase",
                            color: "#52525b",
                        }}
                    >
                        <SlidersHorizontal size={11.5} color="#52525b" />
                        <span>{t("인터랙티브 파라미터", "Interactive Parameters")}</span>
                        <span
                            style={{
                                padding: "1px 5px",
                                borderRadius: 4,
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                color: "#71717a",
                                fontSize: 10,
                            }}
                        >
                            {params.length}
                        </span>
                    </div>
                    {!isAppView && (
                        <button
                            type="button"
                            className="nb-btn"
                            onClick={() => setParamPopoverOpen(true)}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                height: 22,
                                padding: "0 7px",
                                borderRadius: 5,
                                border: "1px solid #e4e4e7",
                                background: "#ffffff",
                                color: "#3f3f46",
                                fontSize: 10.5,
                                fontWeight: 500,
                                cursor: "pointer",
                            }}
                        >
                            <Plus size={10.5} />
                            <span>{t("파라미터 추가", "Add Param")}</span>
                        </button>
                    )}
                </div>

                <div
                    style={{
                        display: "grid",
                        gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))",
                        gap: 10,
                    }}
                >
                    {params.map(p => {
                        const token = `{{${p.name}}}`;
                        const tokenKey = `param-tok:${p.id}`;
                        const tokenCopied = copiedKey === tokenKey;
                        return (
                            <div
                                key={p.id}
                                style={{
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 8,
                                    background: "#ffffff",
                                    padding: "10px 12px",
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 7,
                                }}
                            >
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 6,
                                    }}
                                >
                                    <div style={{display: "flex", alignItems: "center", gap: 6, minWidth: 0}}>
                                        <span
                                            style={{
                                                fontSize: 12,
                                                fontWeight: 600,
                                                color: "#09090b",
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                                whiteSpace: "nowrap",
                                            }}
                                            title={p.label}
                                        >
                                            {p.label}
                                        </span>
                                        {!isAppView && (
                                            <button
                                                type="button"
                                                onClick={() => copyText(tokenKey, token)}
                                                title={t(
                                                    `클릭하여 ${token} 복사 (JS: params.${p.name})`,
                                                    `Copy ${token} (JS: params.${p.name})`,
                                                )}
                                                style={{
                                                    border: "1px solid #e4e4e7",
                                                    background: tokenCopied ? "#ecfdf5" : "#fafafa",
                                                    color: tokenCopied ? "#059669" : "#71717a",
                                                    borderRadius: 4,
                                                    padding: "1px 5px",
                                                    fontSize: 10,
                                                    fontFamily: MONO_FONT,
                                                    cursor: "pointer",
                                                    flexShrink: 0,
                                                }}
                                            >
                                                {tokenCopied ? "✓" : token}
                                            </button>
                                        )}
                                    </div>
                                    <div style={{display: "flex", alignItems: "center", gap: 5, flexShrink: 0}}>
                                        {p.kind === "slider" && (
                                            <span
                                                style={{
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 11.5,
                                                    fontWeight: 650,
                                                    color: "#09090b",
                                                    fontVariantNumeric: "tabular-nums",
                                                }}
                                            >
                                                {formatNumberDisplay(p.value)}
                                            </span>
                                        )}
                                        {!isAppView && (
                                            <button
                                                type="button"
                                                className="nb-icon-btn danger"
                                                onClick={() => handleRemoveParam(p.id)}
                                                title={t("파라미터 삭제", "Remove parameter")}
                                                style={{
                                                    width: 20,
                                                    height: 20,
                                                    borderRadius: 4,
                                                    border: "none",
                                                    background: "transparent",
                                                    color: "#a1a1aa",
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                    cursor: "pointer",
                                                }}
                                            >
                                                <X size={11} />
                                            </button>
                                        )}
                                    </div>
                                </div>

                                {p.kind === "slider" && (
                                    <div style={{display: "flex", flexDirection: "column", gap: 3}}>
                                        <input
                                            type="range"
                                            aria-label={p.label}
                                            min={p.min ?? 0}
                                            max={p.max ?? 100}
                                            step={p.step ?? 1}
                                            value={Number(p.value) || 0}
                                            onChange={e => handleParamValueChange(p, Number(e.target.value))}
                                            style={{
                                                width: "100%",
                                                accentColor: "#09090b",
                                                cursor: "pointer",
                                                margin: "2px 0",
                                            }}
                                        />
                                        <div
                                            style={{
                                                display: "flex",
                                                justifyContent: "space-between",
                                                fontSize: 10,
                                                fontFamily: MONO_FONT,
                                                color: "#a1a1aa",
                                                fontVariantNumeric: "tabular-nums",
                                            }}
                                        >
                                            <span>{formatNumberDisplay(p.min ?? 0)}</span>
                                            <span>{formatNumberDisplay(p.max ?? 100)}</span>
                                        </div>
                                    </div>
                                )}

                                {p.kind === "select" && (
                                    <select
                                        aria-label={p.label}
                                        value={String(p.value)}
                                        onChange={e => handleParamValueChange(p, e.target.value)}
                                        style={{
                                            width: "100%",
                                            height: 28,
                                            padding: "0 8px",
                                            borderRadius: 6,
                                            border: "1px solid #e4e4e7",
                                            background: "#ffffff",
                                            color: "#09090b",
                                            fontSize: 12,
                                            cursor: "pointer",
                                        }}
                                    >
                                        {(p.options ?? []).map(opt => (
                                            <option key={opt} value={opt}>
                                                {opt}
                                            </option>
                                        ))}
                                    </select>
                                )}

                                {p.kind === "text" && (
                                    <input
                                        type="text"
                                        aria-label={p.label}
                                        value={String(p.value)}
                                        onChange={e => handleParamValueChange(p, e.target.value)}
                                        placeholder={p.label}
                                        style={{
                                            width: "100%",
                                            height: 28,
                                            padding: "0 8px",
                                            borderRadius: 6,
                                            border: "1px solid #e4e4e7",
                                            background: "#ffffff",
                                            color: "#09090b",
                                            fontSize: 12,
                                            boxSizing: "border-box",
                                        }}
                                    />
                                )}
                            </div>
                        );
                    })}
                </div>
            </section>
        );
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

    const isAppLinkCopied = copiedKey === "app-link";

    if (appMode) {
        const appBlocks: Array<{kind: "scalar_group"; cells: NotebookCell[]} | {kind: "single"; cell: NotebookCell}> = [];
        for (const cell of spec.cells) {
            if (cell.type !== "markdown" && cell.outputKind === "none") continue;
            if (cell.outputKind === "scalar") {
                const prev = appBlocks[appBlocks.length - 1];
                if (prev && prev.kind === "scalar_group") {
                    prev.cells.push(cell);
                } else {
                    appBlocks.push({kind: "scalar_group", cells: [cell]});
                }
            } else {
                appBlocks.push({kind: "single", cell});
            }
        }

        return (
            <div
                className="nb-stage-root nb-app-mode"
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
                `}</style>

                {/* Sleek Executive Dashboard Banner */}
                <div
                    style={{
                        height: 44,
                        padding: "0 18px",
                        background: "#fafafa",
                        borderBottom: "1px solid #e4e4e7",
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 12,
                        flexShrink: 0,
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 10, minWidth: 0}}>
                        <span
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 6,
                                padding: "3px 8px",
                                borderRadius: 999,
                                border: "1px solid #e4e4e7",
                                background: "#ffffff",
                                fontSize: 10.5,
                                fontWeight: 650,
                                fontFamily: MONO_FONT,
                                letterSpacing: "0.04em",
                                color: "#18181b",
                            }}
                        >
                            <span
                                style={{
                                    width: 6,
                                    height: 6,
                                    borderRadius: 999,
                                    background: "#10b981",
                                }}
                            />
                            <span>{t("앱 모드 · LIVE REPORT", "APP MODE · LIVE REPORT")}</span>
                        </span>
                        <span style={{fontSize: 11.5, color: "#71717a", fontFamily: MONO_FONT}}>
                            {codeStats.ran > 0
                                ? t(`${codeStats.ran}/${codeStats.exec} 실행됨 · ${codeStats.totalMs}ms`, `${codeStats.ran}/${codeStats.exec} live · ${codeStats.totalMs}ms`)
                                : t("실행 대기 중", "Ready to run")}
                        </span>
                    </div>

                    <div style={{display: "flex", alignItems: "center", gap: 6}}>
                        <button
                            type="button"
                            className="nb-btn"
                            onClick={copyAppModeLink}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 5,
                                height: 28,
                                padding: "0 10px",
                                borderRadius: 6,
                                border: "1px solid #e4e4e7",
                                background: "#ffffff",
                                color: isAppLinkCopied ? "#059669" : "#27272a",
                                fontSize: 11.5,
                                fontWeight: 500,
                                cursor: "pointer",
                            }}
                        >
                            {isAppLinkCopied ? <Check size={12} color="#059669" /> : <Share2 size={12} />}
                            <span>
                                {isAppLinkCopied
                                    ? t("대시보드 링크 복사됨", "Link Copied")
                                    : t("대시보드 링크 복사", "Copy App Link")}
                            </span>
                        </button>

                        <button
                            type="button"
                            className="nb-btn"
                            onClick={handleRunAll}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 5,
                                height: 28,
                                padding: "0 10px",
                                borderRadius: 6,
                                border: "1px solid #e4e4e7",
                                background: "#ffffff",
                                color: "#18181b",
                                fontSize: 11.5,
                                fontWeight: 550,
                                cursor: "pointer",
                            }}
                        >
                            <RefreshCw size={12} />
                            <span>{t("새로고침 실행", "Refresh Data")}</span>
                        </button>

                        <button
                            type="button"
                            className="nb-btn-primary"
                            onClick={() => toggleAppMode(false)}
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
                            <Pencil size={11} />
                            <span>{t("편집 모드", "Edit Mode")}</span>
                        </button>
                    </div>
                </div>

                {/* Clean Executive Report Body */}
                <div style={{flex: 1, overflowY: "auto", background: "#ffffff"}}>
                    <div
                        style={{
                            maxWidth: 900,
                            margin: "0 auto",
                            padding: "36px 32px 88px",
                            display: "flex",
                            flexDirection: "column",
                            gap: 24,
                        }}
                    >
                        <header
                            style={{
                                paddingBottom: 20,
                                borderBottom: "1px solid #e4e4e7",
                                display: "flex",
                                flexDirection: "column",
                                gap: 8,
                            }}
                        >
                            <h1
                                style={{
                                    margin: 0,
                                    fontSize: 28,
                                    fontWeight: 700,
                                    letterSpacing: "-0.025em",
                                    color: "#09090b",
                                    lineHeight: 1.2,
                                }}
                            >
                                {spec.title || t("데이터 대시보드", "Data Dashboard")}
                            </h1>
                            {spec.description && (
                                <p style={{margin: 0, fontSize: 14, lineHeight: 1.6, color: "#52525b"}}>
                                    {spec.description}
                                </p>
                            )}
                        </header>

                        {renderInteractiveParamsStrip(true)}

                        {appBlocks.length === 0 ? (
                            <div
                                style={{
                                    border: "1px dashed #d4d4d8",
                                    borderRadius: 10,
                                    padding: "44px 24px",
                                    textAlign: "center",
                                    display: "flex",
                                    flexDirection: "column",
                                    alignItems: "center",
                                    gap: 12,
                                }}
                            >
                                <div style={{fontSize: 13.5, color: "#52525b"}}>
                                    {t("아직 실행된 분석 결과가 없습니다.", "No evaluated outputs to display yet.")}
                                </div>
                                <button
                                    type="button"
                                    className="nb-btn-primary"
                                    onClick={handleRunAll}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 6,
                                        height: 32,
                                        padding: "0 14px",
                                        borderRadius: 6,
                                        border: "1px solid #09090b",
                                        background: "#09090b",
                                        color: "#ffffff",
                                        fontSize: 12,
                                        fontWeight: 600,
                                        cursor: "pointer",
                                    }}
                                >
                                    <RefreshCw size={12} />
                                    <span>{t("새로고침 실행", "Refresh Data")}</span>
                                </button>
                            </div>
                        ) : (
                            appBlocks.map((block, bIdx) => {
                                if (block.kind === "scalar_group") {
                                    return (
                                        <section
                                            key={`kpi-grp-${bIdx}`}
                                            style={{
                                                display: "grid",
                                                gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))",
                                                gap: 14,
                                            }}
                                        >
                                            {block.cells.map(cell => {
                                                const val = safeParseJson<unknown>(cell.outputJson);
                                                return (
                                                    <div
                                                        key={cell.id}
                                                        style={{
                                                            padding: "18px 20px",
                                                            borderRadius: 10,
                                                            border: "1px solid #e4e4e7",
                                                            background: "#fafafa",
                                                            display: "flex",
                                                            flexDirection: "column",
                                                            gap: 6,
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                fontSize: 11,
                                                                fontFamily: MONO_FONT,
                                                                color: "#71717a",
                                                                textTransform: "uppercase",
                                                                letterSpacing: "0.04em",
                                                            }}
                                                        >
                                                            {cell.name || cell.id}
                                                        </span>
                                                        <div
                                                            style={{
                                                                fontSize: 30,
                                                                fontWeight: 700,
                                                                letterSpacing: "-0.025em",
                                                                color: "#09090b",
                                                                fontVariantNumeric: "tabular-nums",
                                                                lineHeight: 1.15,
                                                            }}
                                                        >
                                                            {formatNumberDisplay(val)}
                                                        </div>
                                                    </div>
                                                );
                                            })}
                                        </section>
                                    );
                                }

                                const {cell} = block;
                                if (cell.type === "markdown") {
                                    return (
                                        <section key={cell.id} style={{padding: "2px 0"}}>
                                            <MarkdownPreview source={cell.source} />
                                        </section>
                                    );
                                }

                                if (cell.outputKind === "table") {
                                    const parsedTable = safeParseJson<NotebookTableOutput>(cell.outputJson);
                                    if (!parsedTable) return null;
                                    const sheetToast = exportToast[`${cell.id}:sheet`];
                                    return (
                                        <section
                                            key={cell.id}
                                            style={{
                                                border: "1px solid #e4e4e7",
                                                borderRadius: 10,
                                                background: "#ffffff",
                                                padding: "16px 18px",
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 12,
                                            }}
                                        >
                                            <div
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    gap: 8,
                                                    flexWrap: "wrap",
                                                }}
                                            >
                                                <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                                    <span style={{fontSize: 13.5, fontWeight: 600, color: "#09090b"}}>
                                                        {cell.name || cell.id}
                                                    </span>
                                                    <span style={{fontSize: 11, fontFamily: MONO_FONT, color: "#71717a"}}>
                                                        {t(
                                                            `${parsedTable.rows.length}행 · ${parsedTable.columns.length}열`,
                                                            `${parsedTable.rows.length} rows · ${parsedTable.columns.length} cols`,
                                                        )}
                                                    </span>
                                                </div>
                                                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                    {sheetToast && (
                                                        <span
                                                            style={{
                                                                fontSize: 11,
                                                                fontFamily: MONO_FONT,
                                                                color: sheetToast.ok ? "#059669" : "#dc2626",
                                                                background: sheetToast.ok ? "#ecfdf5" : "#fef2f2",
                                                                border: `1px solid ${sheetToast.ok ? "#a7f3d0" : "#fecaca"}`,
                                                                borderRadius: 5,
                                                                padding: "2px 7px",
                                                            }}
                                                        >
                                                            {sheetToast.text}
                                                        </span>
                                                    )}
                                                    <button
                                                        type="button"
                                                        className="nb-btn"
                                                        onClick={() => handleExportToSheet(cell)}
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 5,
                                                            height: 24,
                                                            padding: "0 8px",
                                                            borderRadius: 5,
                                                            border: "1px solid #e4e4e7",
                                                            background: "#ffffff",
                                                            color: "#3f3f46",
                                                            fontSize: 11,
                                                            fontWeight: 500,
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <FileSpreadsheet size={11} color="#059669" />
                                                        <span>{t("시트로 저장", "Export to Sheet")}</span>
                                                    </button>
                                                </div>
                                            </div>
                                            {parsedTable.columns.length > 0 && (
                                                <div style={{overflowX: "auto", border: "1px solid #e4e4e7", borderRadius: 8}}>
                                                    <table style={{width: "100%", borderCollapse: "collapse", fontSize: 12.5}}>
                                                        <thead>
                                                            <tr style={{background: "#fafafa"}}>
                                                                {parsedTable.columns.map(col => {
                                                                    const numCol = isColumnNumeric(parsedTable, col);
                                                                    return (
                                                                        <th
                                                                            key={col}
                                                                            style={{
                                                                                padding: "9px 16px",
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
                                                            {parsedTable.rows.map((row, rIdx) => (
                                                                <tr
                                                                    key={rIdx}
                                                                    style={{
                                                                        borderTop: rIdx === 0 ? "none" : "1px solid #f4f4f5",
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
                                                                                    color: val === null ? "#a1a1aa" : "#18181b",
                                                                                    fontFamily: isNum ? MONO_FONT : "inherit",
                                                                                    fontVariantNumeric: isNum ? "tabular-nums" : undefined,
                                                                                    textAlign: numCol || isNum ? "right" : "left",
                                                                                    whiteSpace: "nowrap",
                                                                                }}
                                                                            >
                                                                                {formatNumberDisplay(val)}
                                                                            </td>
                                                                        );
                                                                    })}
                                                                </tr>
                                                            ))}
                                                        </tbody>
                                                    </table>
                                                </div>
                                            )}
                                        </section>
                                    );
                                }

                                if (cell.outputKind === "chart") {
                                    const parsedChart = safeParseJson<NotebookChartOutput>(cell.outputJson);
                                    if (!parsedChart) return null;
                                    const slideToast = exportToast[`${cell.id}:slide`];
                                    return (
                                        <section
                                            key={cell.id}
                                            style={{
                                                border: "1px solid #e4e4e7",
                                                borderRadius: 10,
                                                background: "#ffffff",
                                                padding: "16px 18px",
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 10,
                                            }}
                                        >
                                            <div
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    gap: 8,
                                                    flexWrap: "wrap",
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
                                                    {parsedChart.kind === "pie" ? <PieChart size={12} /> : <BarChart3 size={12} />}
                                                    <span>
                                                        {cell.name || cell.id} · {parsedChart.kind}
                                                    </span>
                                                </span>
                                                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                    {slideToast && (
                                                        <span
                                                            style={{
                                                                fontSize: 11,
                                                                fontFamily: MONO_FONT,
                                                                color: slideToast.ok ? "#059669" : "#dc2626",
                                                                background: slideToast.ok ? "#ecfdf5" : "#fef2f2",
                                                                border: `1px solid ${slideToast.ok ? "#a7f3d0" : "#fecaca"}`,
                                                                borderRadius: 5,
                                                                padding: "2px 7px",
                                                            }}
                                                        >
                                                            {slideToast.text}
                                                        </span>
                                                    )}
                                                    <button
                                                        type="button"
                                                        className="nb-btn"
                                                        onClick={() => handleInsertToSlide(cell)}
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 5,
                                                            height: 24,
                                                            padding: "0 8px",
                                                            borderRadius: 5,
                                                            border: "1px solid #e4e4e7",
                                                            background: "#ffffff",
                                                            color: "#3f3f46",
                                                            fontSize: 11,
                                                            fontWeight: 500,
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <Presentation size={11} color="#0284c7" />
                                                        <span>{t("슬라이드에 삽입", "Send to Slide")}</span>
                                                    </button>
                                                </div>
                                            </div>
                                            <NotebookSvgChart chart={parsedChart} />
                                        </section>
                                    );
                                }

                                if (cell.outputKind === "error") {
                                    const parsedError = safeParseJson<string>(cell.outputJson) ?? cell.outputJson;
                                    return (
                                        <div
                                            key={cell.id}
                                            role="alert"
                                            style={{
                                                display: "flex",
                                                alignItems: "flex-start",
                                                gap: 8,
                                                padding: "12px 14px",
                                                borderRadius: 8,
                                                background: "#fef2f2",
                                                border: "1px solid #fecaca",
                                                color: "#991b1b",
                                                fontSize: 12,
                                                fontFamily: MONO_FONT,
                                            }}
                                        >
                                            <AlertCircle size={14} style={{flexShrink: 0, marginTop: 2}} />
                                            <span>{parsedError}</span>
                                        </div>
                                    );
                                }

                                return null;
                            })
                        )}
                    </div>
                </div>
            </div>
        );
    }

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
                .nb-code-input::selection { background: rgba(29, 78, 216, 0.16); color: transparent; -webkit-text-fill-color: transparent; }
                .nb-code-input::placeholder { color: #a1a1aa; -webkit-text-fill-color: #a1a1aa; }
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

                    {/* + Parameter Button & Compact Monochrome Popover */}
                    <div ref={paramPopoverRef} style={{position: "relative", display: "inline-flex"}}>
                        <button
                            type="button"
                            className="nb-btn"
                            onClick={() => {
                                setParamFormError(null);
                                setParamPopoverOpen(v => !v);
                            }}
                            title={t("인터랙티브 입력 파라미터 추가", "Add interactive input parameter")}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                height: 28,
                                padding: "0 9px",
                                borderRadius: 6,
                                border: `1px solid ${paramPopoverOpen ? "#09090b" : "#e4e4e7"}`,
                                background: paramPopoverOpen ? "#f4f4f5" : "#ffffff",
                                color: "#18181b",
                                fontSize: 11.5,
                                fontWeight: 500,
                                cursor: "pointer",
                            }}
                        >
                            <Plus size={12} />
                            <span>{t("파라미터", "Param")}</span>
                            {params.length > 0 && (
                                <span
                                    style={{
                                        fontFamily: MONO_FONT,
                                        fontSize: 10,
                                        padding: "0 4px",
                                        borderRadius: 4,
                                        background: "#f4f4f5",
                                        color: "#52525b",
                                    }}
                                >
                                    {params.length}
                                </span>
                            )}
                        </button>

                        {paramPopoverOpen && (
                            <div
                                role="dialog"
                                aria-label={t("파라미터 추가", "Add Parameter")}
                                style={{
                                    position: "absolute",
                                    top: 34,
                                    right: 0,
                                    width: 304,
                                    background: "#ffffff",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 10,
                                    boxShadow: "0 10px 28px rgba(9, 9, 11, 0.08)",
                                    padding: 14,
                                    zIndex: 50,
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 10,
                                }}
                            >
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                    }}
                                >
                                    <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                        <SlidersHorizontal size={12.5} color="#09090b" />
                                        <span style={{fontSize: 12, fontWeight: 650, color: "#09090b"}}>
                                            {t("인터랙티브 파라미터 추가", "Add Input Parameter")}
                                        </span>
                                    </div>
                                    <button
                                        type="button"
                                        className="nb-icon-btn"
                                        onClick={() => setParamPopoverOpen(false)}
                                        style={{
                                            width: 22,
                                            height: 22,
                                            borderRadius: 5,
                                            border: "none",
                                            background: "transparent",
                                            color: "#71717a",
                                            display: "inline-flex",
                                            alignItems: "center",
                                            justifyContent: "center",
                                            cursor: "pointer",
                                        }}
                                    >
                                        <X size={12} />
                                    </button>
                                </div>

                                {/* 1-Click Preset */}
                                <button
                                    type="button"
                                    className="nb-btn"
                                    onClick={handleAddMinRevenuePreset}
                                    style={{
                                        display: "flex",
                                        flexDirection: "column",
                                        alignItems: "flex-start",
                                        gap: 2,
                                        padding: "8px 10px",
                                        borderRadius: 7,
                                        border: "1px dashed #d4d4d8",
                                        background: "#fafafa",
                                        cursor: "pointer",
                                        textAlign: "left",
                                    }}
                                >
                                    <span style={{fontSize: 11, fontWeight: 600, color: "#09090b"}}>
                                        {t("⚡ 프리셋: min_revenue 슬라이더", "⚡ Preset: min_revenue slider")}
                                    </span>
                                    <span style={{fontSize: 10.5, fontFamily: MONO_FONT, color: "#71717a"}}>
                                        0 .. 60,000,000 · SQL {"{{min_revenue}}"}
                                    </span>
                                </button>

                                <div style={{height: 1, background: "#f4f4f5"}} />

                                {/* Segmented Kind Selector */}
                                <div
                                    style={{
                                        display: "grid",
                                        gridTemplateColumns: "repeat(3, 1fr)",
                                        gap: 4,
                                        padding: 3,
                                        borderRadius: 7,
                                        background: "#f4f4f5",
                                    }}
                                >
                                    {(["slider", "select", "text"] as const).map(k => {
                                        const active = paramKind === k;
                                        return (
                                            <button
                                                key={k}
                                                type="button"
                                                onClick={() => {
                                                    setParamKind(k);
                                                    setParamDefault(k === "slider" ? paramMin || "0" : "");
                                                }}
                                                style={{
                                                    height: 24,
                                                    borderRadius: 5,
                                                    border: active ? "1px solid #e4e4e7" : "1px solid transparent",
                                                    background: active ? "#ffffff" : "transparent",
                                                    color: active ? "#09090b" : "#71717a",
                                                    fontSize: 11,
                                                    fontWeight: active ? 600 : 500,
                                                    cursor: "pointer",
                                                    textTransform: "capitalize",
                                                }}
                                            >
                                                {k === "slider"
                                                    ? t("슬라이더", "Slider")
                                                    : k === "select"
                                                      ? t("선택", "Select")
                                                      : t("텍스트", "Text")}
                                            </button>
                                        );
                                    })}
                                </div>

                                <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8}}>
                                    <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                                        <span style={{fontSize: 10.5, fontWeight: 600, color: "#52525b"}}>
                                            {t("변수명", "Name")}
                                        </span>
                                        <input
                                            type="text"
                                            value={paramName}
                                            onChange={e => setParamName(e.target.value)}
                                            placeholder="min_revenue"
                                            style={{
                                                height: 28,
                                                padding: "0 8px",
                                                borderRadius: 6,
                                                border: "1px solid #e4e4e7",
                                                fontSize: 11.5,
                                                fontFamily: MONO_FONT,
                                                color: "#09090b",
                                                boxSizing: "border-box",
                                                width: "100%",
                                            }}
                                        />
                                    </label>
                                    <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                                        <span style={{fontSize: 10.5, fontWeight: 600, color: "#52525b"}}>
                                            {t("라벨", "Label")}
                                        </span>
                                        <input
                                            type="text"
                                            value={paramLabel}
                                            onChange={e => setParamLabel(e.target.value)}
                                            placeholder={t("최소 매출", "Min Revenue")}
                                            style={{
                                                height: 28,
                                                padding: "0 8px",
                                                borderRadius: 6,
                                                border: "1px solid #e4e4e7",
                                                fontSize: 11.5,
                                                color: "#09090b",
                                                boxSizing: "border-box",
                                                width: "100%",
                                            }}
                                        />
                                    </label>
                                </div>

                                {paramKind === "slider" && (
                                    <div style={{display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 6}}>
                                        <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                                            <span style={{fontSize: 10.5, fontWeight: 600, color: "#52525b"}}>Min</span>
                                            <input
                                                type="number"
                                                value={paramMin}
                                                onChange={e => setParamMin(e.target.value)}
                                                style={{
                                                    height: 28,
                                                    padding: "0 7px",
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    fontSize: 11.5,
                                                    fontFamily: MONO_FONT,
                                                    color: "#09090b",
                                                    boxSizing: "border-box",
                                                    width: "100%",
                                                }}
                                            />
                                        </label>
                                        <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                                            <span style={{fontSize: 10.5, fontWeight: 600, color: "#52525b"}}>Max</span>
                                            <input
                                                type="number"
                                                value={paramMax}
                                                onChange={e => setParamMax(e.target.value)}
                                                style={{
                                                    height: 28,
                                                    padding: "0 7px",
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    fontSize: 11.5,
                                                    fontFamily: MONO_FONT,
                                                    color: "#09090b",
                                                    boxSizing: "border-box",
                                                    width: "100%",
                                                }}
                                            />
                                        </label>
                                        <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                                            <span style={{fontSize: 10.5, fontWeight: 600, color: "#52525b"}}>Step</span>
                                            <input
                                                type="number"
                                                value={paramStep}
                                                onChange={e => setParamStep(e.target.value)}
                                                style={{
                                                    height: 28,
                                                    padding: "0 7px",
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    fontSize: 11.5,
                                                    fontFamily: MONO_FONT,
                                                    color: "#09090b",
                                                    boxSizing: "border-box",
                                                    width: "100%",
                                                }}
                                            />
                                        </label>
                                    </div>
                                )}

                                {paramKind === "select" && (
                                    <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                                        <span style={{fontSize: 10.5, fontWeight: 600, color: "#52525b"}}>
                                            {t("옵션 (쉼표 구분)", "Options (comma-separated)")}
                                        </span>
                                        <input
                                            type="text"
                                            value={paramOptions}
                                            onChange={e => setParamOptions(e.target.value)}
                                            placeholder="Core, Enterprise"
                                            style={{
                                                height: 28,
                                                padding: "0 8px",
                                                borderRadius: 6,
                                                border: "1px solid #e4e4e7",
                                                fontSize: 11.5,
                                                color: "#09090b",
                                                boxSizing: "border-box",
                                                width: "100%",
                                            }}
                                        />
                                    </label>
                                )}

                                <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                                    <span style={{fontSize: 10.5, fontWeight: 600, color: "#52525b"}}>
                                        {t("기본값", "Default Value")}
                                    </span>
                                    <input
                                        type={paramKind === "slider" ? "number" : "text"}
                                        value={paramDefault}
                                        onChange={e => setParamDefault(e.target.value)}
                                        placeholder={paramKind === "slider" ? "0" : ""}
                                        style={{
                                            height: 28,
                                            padding: "0 8px",
                                            borderRadius: 6,
                                            border: "1px solid #e4e4e7",
                                            fontSize: 11.5,
                                            fontFamily: paramKind === "slider" ? MONO_FONT : "inherit",
                                            color: "#09090b",
                                            boxSizing: "border-box",
                                            width: "100%",
                                        }}
                                    />
                                </label>

                                {paramFormError && (
                                    <div style={{fontSize: 11, color: "#dc2626"}}>{paramFormError}</div>
                                )}

                                <button
                                    type="button"
                                    className="nb-btn-primary"
                                    onClick={handleSubmitNewParam}
                                    style={{
                                        height: 30,
                                        borderRadius: 6,
                                        border: "1px solid #09090b",
                                        background: "#09090b",
                                        color: "#ffffff",
                                        fontSize: 11.5,
                                        fontWeight: 600,
                                        cursor: "pointer",
                                    }}
                                >
                                    {t("파라미터 추가", "Add Parameter")}
                                </button>
                            </div>
                        )}
                    </div>

                    <span style={{width: 1, height: 16, background: "#e4e4e7", margin: "0 2px"}} />

                    <button
                        type="button"
                        className="nb-btn"
                        onClick={() => toggleAppMode(true)}
                        title={t("코드 없이 리포트만 보는 앱 모드로 전환", "Switch to clean executive App Mode")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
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
                        <LayoutDashboard size={12} />
                        <span>{t("앱 모드", "App Mode")}</span>
                    </button>

                    <button
                        type="button"
                        className="nb-btn"
                        onClick={copyAppModeLink}
                        title={t("?mode=app 대시보드 공유 링크 복사", "Copy ?mode=app dashboard link")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 9px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                            color: isAppLinkCopied ? "#059669" : "#27272a",
                            fontSize: 11.5,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        {isAppLinkCopied ? <Check size={12} color="#059669" /> : <Share2 size={12} />}
                        <span>{isAppLinkCopied ? t("복사됨", "Copied") : t("대시보드 링크 복사", "Copy App Link")}</span>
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

                        {/* Interactive Parameters Controls Strip */}
                        {renderInteractiveParamsStrip(false)}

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
                                const isCodeCollapsed = !isMd && Boolean(collapsedCodeIds[cell.id]);
                                const downstreamNames = !isMd ? (downstreamNamesByCellId[cell.id] ?? []) : [];
                                const hasVisibleOutput = !isMd && cell.outputKind !== "none";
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
                                                padding: "0 10px 0 8px",
                                                background: "#fafafa",
                                                borderBottom:
                                                    !isCodeCollapsed || hasVisibleOutput
                                                        ? "1px solid #e4e4e7"
                                                        : "none",
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 6, minWidth: 0}}>
                                                {!isMd && (
                                                    <button
                                                        type="button"
                                                        className="nb-icon-btn"
                                                        aria-label={
                                                            isCodeCollapsed
                                                                ? t("코드 펼치기", "Expand code")
                                                                : t("코드 접기", "Collapse code")
                                                        }
                                                        aria-expanded={!isCodeCollapsed}
                                                        title={
                                                            isCodeCollapsed
                                                                ? t("코드 펼치기", "Expand code")
                                                                : t("코드 접기", "Collapse code")
                                                        }
                                                        onClick={() =>
                                                            setCollapsedCodeIds(prev => ({
                                                                ...prev,
                                                                [cell.id]: !isCodeCollapsed,
                                                            }))
                                                        }
                                                        style={{
                                                            width: 22,
                                                            height: 22,
                                                            borderRadius: 5,
                                                            border: "none",
                                                            background: "transparent",
                                                            color: "#71717a",
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            justifyContent: "center",
                                                            cursor: "pointer",
                                                            flexShrink: 0,
                                                        }}
                                                    >
                                                        {isCodeCollapsed ? (
                                                            <ChevronRight size={13} />
                                                        ) : (
                                                            <ChevronDown size={13} />
                                                        )}
                                                    </button>
                                                )}

                                                <span
                                                    style={{
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 10.5,
                                                        fontWeight: 600,
                                                        color: "#a1a1aa",
                                                        width: 18,
                                                        flexShrink: 0,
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
                                                            width: 124,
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

                                                {/* Subtle DAG Downstream Dependency Badge */}
                                                {downstreamNames.length > 0 && (
                                                    <span
                                                        title={t(
                                                            `실행 시 자동 갱신: ${downstreamNames.join(", ")}`,
                                                            `Auto-runs downstream: ${downstreamNames.join(", ")}`,
                                                        )}
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            height: 20,
                                                            padding: "0 6px",
                                                            borderRadius: 4,
                                                            border: "1px solid #e4e4e7",
                                                            background: "#ffffff",
                                                            color: "#71717a",
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 10,
                                                            whiteSpace: "nowrap",
                                                            overflow: "hidden",
                                                            textOverflow: "ellipsis",
                                                            maxWidth: 168,
                                                        }}
                                                    >
                                                        → {downstreamNames[0]}
                                                        {downstreamNames.length > 1
                                                            ? ` +${downstreamNames.length - 1}`
                                                            : ""}
                                                    </span>
                                                )}

                                                {isCodeCollapsed && (
                                                    <span
                                                        style={{
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 10,
                                                            color: "#a1a1aa",
                                                            whiteSpace: "nowrap",
                                                        }}
                                                    >
                                                        {t(`${lines.length}줄 접힘`, `${lines.length} lines`)}
                                                    </span>
                                                )}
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
                                                        title={
                                                            downstreamNames.length > 0
                                                                ? t(
                                                                      `실행 및 하위 셀 자동 갱신: ${downstreamNames.join(", ")} (⌘Enter)`,
                                                                      `Run cell & downstream: ${downstreamNames.join(", ")} (⌘Enter)`,
                                                                  )
                                                                : t("실행 (⌘Enter)", "Run cell (⌘Enter)")
                                                        }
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

                                        {/* Studio Code Editor Surface with Synchronized Syntax Highlighting & Line-Number Gutter */}
                                        {!isCodeCollapsed && (
                                            <CodeCellEditor
                                                cell={cell}
                                                lineCount={lineCount}
                                                editorHeight={editorHeight}
                                                placeholder={
                                                    cell.type === "sql"
                                                        ? "SELECT * FROM sheet-q4-rev LIMIT 10"
                                                        : cell.type === "js"
                                                          ? "return sum(tables['sheet-q4-rev'].map(r => r['Q4 매출 (원)']));"
                                                          : "### Heading\nWrite Markdown notes..."
                                                }
                                                onChange={nextVal => {
                                                    notebook.updateCell(cell.id, {source: nextVal});
                                                    refresh();
                                                }}
                                                onKeyDown={e => handleEditorKeyDown(e, cell)}
                                            />
                                        )}

                                        {/* Precision Output Area */}
                                        {hasVisibleOutput && (
                                            <div
                                                style={{
                                                    borderTop: isCodeCollapsed ? "none" : "1px solid #e4e4e7",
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
                                                                flexWrap: "wrap",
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
                                                            <div style={{display: "inline-flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                                                {exportToast[`${cell.id}:sheet`] && (
                                                                    <span
                                                                        role="status"
                                                                        style={{
                                                                            display: "inline-flex",
                                                                            alignItems: "center",
                                                                            gap: 4,
                                                                            height: 22,
                                                                            padding: "0 7px",
                                                                            borderRadius: 5,
                                                                            fontSize: 10.5,
                                                                            fontFamily: MONO_FONT,
                                                                            color: exportToast[`${cell.id}:sheet`].ok ? "#059669" : "#dc2626",
                                                                            background: exportToast[`${cell.id}:sheet`].ok ? "#ecfdf5" : "#fef2f2",
                                                                            border: `1px solid ${exportToast[`${cell.id}:sheet`].ok ? "#a7f3d0" : "#fecaca"}`,
                                                                        }}
                                                                    >
                                                                        {exportToast[`${cell.id}:sheet`].ok && <Check size={10} />}
                                                                        <span>{exportToast[`${cell.id}:sheet`].text}</span>
                                                                    </span>
                                                                )}
                                                                <button
                                                                    type="button"
                                                                    className="nb-btn"
                                                                    onClick={() => handleExportToSheet(cell)}
                                                                    title={t("결과 표를 새 시트로 저장", "Export table to a new Sheet unit")}
                                                                    style={{
                                                                        display: "inline-flex",
                                                                        alignItems: "center",
                                                                        gap: 5,
                                                                        height: 22,
                                                                        padding: "0 8px",
                                                                        borderRadius: 5,
                                                                        border: "1px solid #e4e4e7",
                                                                        background: "#ffffff",
                                                                        color: "#3f3f46",
                                                                        fontSize: 10.5,
                                                                        fontWeight: 500,
                                                                        cursor: "pointer",
                                                                    }}
                                                                >
                                                                    <FileSpreadsheet size={10.5} color="#059669" />
                                                                    <span>{t("시트로 저장", "Export to Sheet")}</span>
                                                                </button>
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
                                                                flexWrap: "wrap",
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
                                                                {parsedChart.kind === "pie" ? <PieChart size={12} /> : <BarChart3 size={12} />}
                                                                <span>
                                                                    {parsedChart.kind} chart · {parsedChart.data.length} pts
                                                                </span>
                                                            </span>
                                                            <div style={{display: "inline-flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                                                {exportToast[`${cell.id}:slide`] && (
                                                                    <span
                                                                        role="status"
                                                                        style={{
                                                                            display: "inline-flex",
                                                                            alignItems: "center",
                                                                            gap: 4,
                                                                            height: 22,
                                                                            padding: "0 7px",
                                                                            borderRadius: 5,
                                                                            fontSize: 10.5,
                                                                            fontFamily: MONO_FONT,
                                                                            color: exportToast[`${cell.id}:slide`].ok ? "#059669" : "#dc2626",
                                                                            background: exportToast[`${cell.id}:slide`].ok ? "#ecfdf5" : "#fef2f2",
                                                                            border: `1px solid ${exportToast[`${cell.id}:slide`].ok ? "#a7f3d0" : "#fecaca"}`,
                                                                        }}
                                                                    >
                                                                        {exportToast[`${cell.id}:slide`].ok && <Check size={10} />}
                                                                        <span>{exportToast[`${cell.id}:slide`].text}</span>
                                                                    </span>
                                                                )}
                                                                <button
                                                                    type="button"
                                                                    className="nb-btn"
                                                                    onClick={() => handleInsertToSlide(cell)}
                                                                    title={t("네이티브 차트를 슬라이드에 삽입", "Insert native chart into Slide deck")}
                                                                    style={{
                                                                        display: "inline-flex",
                                                                        alignItems: "center",
                                                                        gap: 5,
                                                                        height: 22,
                                                                        padding: "0 8px",
                                                                        borderRadius: 5,
                                                                        border: "1px solid #e4e4e7",
                                                                        background: "#ffffff",
                                                                        color: "#3f3f46",
                                                                        fontSize: 10.5,
                                                                        fontWeight: 500,
                                                                        cursor: "pointer",
                                                                    }}
                                                                >
                                                                    <Presentation size={10.5} color="#0284c7" />
                                                                    <span>{t("슬라이드에 삽입", "Send to Slide")}</span>
                                                                </button>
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
