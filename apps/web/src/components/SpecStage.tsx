import {useCallback, useEffect, useMemo, useRef, useState} from "react";
import type {CSSProperties, ReactNode} from "react";
import {
    AlertCircle,
    AlertTriangle,
    ArrowUpRight,
    BarChart3,
    BookOpen,
    Calendar,
    Check,
    CheckCircle2,
    ChevronDown,
    ChevronRight,
    ClipboardList,
    Database,
    Download,
    FileSpreadsheet,
    FileText,
    FolderKanban,
    GitBranch,
    LayoutTemplate,
    Link2,
    PanelLeftClose,
    PanelLeftOpen,
    PanelRightClose,
    PanelRightOpen,
    Play,
    Plus,
    Presentation,
    RefreshCw,
    Scale,
    ShieldCheck,
    Sparkles,
    Star,
    Table2,
    Trash2,
    User,
    Wrench,
    X,
} from "lucide-react";
import {DocUnit, SheetUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {OfficeUnitKind, OfficeUnitMeta, ProjectRecord} from "@barocss/office-schemas";
import {extractSlideDeck} from "@barocss/office-slide";
import {
    BINDING_TOKEN_RE,
    DatabaseFacade,
    FormFacade,
    NotebookFacade,
    SPEC_TEMPLATES,
    SheetFacade,
    SpecFacade,
    buildTraceabilityGraph,
    renderSlideUnitSvg,
    renderUnitPreview,
    resolveSheetBinding,
    syncCrossUnitBindings,
} from "@barocss/office-sdk";
import type {
    NotebookChartOutput,
    NotebookTableOutput,
    SpecAcceptanceCriterion,
    SpecDecision,
    SpecDecisionStatus,
    SpecEmbed,
    SpecEmbedTargetKind,
    SpecEmbedViewMode,
    SpecLintIssue,
    SpecPriority,
    SpecReqPriority,
    SpecReqStatus,
    SpecRequirement,
    SpecSection,
    SpecSignoff,
    SpecSignoffRole,
    SpecSignoffStatus,
    SpecStandardTemplateKind,
    SpecStatus,
    SpecTemplateKind,
    TraceabilityEdge,
} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";

export interface SpecStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onOpenUnit?: (
        kind: "doc" | "sheet" | "slide" | "board" | "form" | "database" | "notebook" | "spec",
        unitId: string,
    ) => void;
    onMutated?: () => void;
}

type InspectorTab = "readiness" | "trace" | "signoff";

interface InlineToast {
    ok: boolean;
    text: string;
    openKind?: OfficeUnitKind;
    openUnitId?: string;
}

const MONO_FONT = "'JetBrains Mono', ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace";

const SPEC_STATUS_META: Record<
    SpecStatus,
    {ko: string; en: string; dot: string; bg: string; fg: string; border: string}
> = {
    draft: {ko: "초안", en: "Draft", dot: "#71717a", bg: "#f4f4f5", fg: "#3f3f46", border: "#e4e4e7"},
    in_review: {ko: "검토 중", en: "In Review", dot: "#f59e0b", bg: "#fffbeb", fg: "#92400e", border: "#fde68a"},
    approved: {ko: "승인됨", en: "Approved", dot: "#10b981", bg: "#ecfdf5", fg: "#065f46", border: "#a7f3d0"},
    in_progress: {ko: "진행 중", en: "In Progress", dot: "#2563eb", bg: "#eff6ff", fg: "#1e40af", border: "#bfdbfe"},
    shipped: {ko: "출시됨", en: "Shipped", dot: "#059669", bg: "#ecfdf5", fg: "#065f46", border: "#a7f3d0"},
    archived: {ko: "보관됨", en: "Archived", dot: "#a1a1aa", bg: "#f4f4f5", fg: "#71717a", border: "#e4e4e7"},
};

const REQ_STATUS_META: Record<
    SpecReqStatus,
    {ko: string; en: string; dot: string; bg: string; fg: string; border: string}
> = {
    draft: {ko: "초안", en: "Draft", dot: "#a1a1aa", bg: "#f4f4f5", fg: "#52525b", border: "#e4e4e7"},
    ready: {ko: "준비됨", en: "Ready", dot: "#71717a", bg: "#f4f4f5", fg: "#27272a", border: "#d4d4d8"},
    in_progress: {ko: "개발 중", en: "In Progress", dot: "#2563eb", bg: "#eff6ff", fg: "#1e40af", border: "#bfdbfe"},
    implemented: {ko: "구현 완료", en: "Implemented", dot: "#f59e0b", bg: "#fffbeb", fg: "#92400e", border: "#fde68a"},
    verified: {ko: "검증 완료", en: "Verified", dot: "#10b981", bg: "#ecfdf5", fg: "#065f46", border: "#a7f3d0"},
    cut: {ko: "범위 제외", en: "Cut", dot: "#ef4444", bg: "#fef2f2", fg: "#991b1b", border: "#fecaca"},
};

const DECISION_STATUS_META: Record<
    SpecDecisionStatus,
    {ko: string; en: string; dot: string; accent: string; bg: string; fg: string; border: string}
> = {
    proposed: {
        ko: "검토 중",
        en: "Proposed",
        dot: "#f59e0b",
        accent: "#f59e0b",
        bg: "#fffbeb",
        fg: "#92400e",
        border: "#fde68a",
    },
    accepted: {
        ko: "채택됨",
        en: "Accepted",
        dot: "#10b981",
        accent: "#10b981",
        bg: "#ecfdf5",
        fg: "#065f46",
        border: "#a7f3d0",
    },
    superseded: {
        ko: "대체됨",
        en: "Superseded",
        dot: "#a1a1aa",
        accent: "#a1a1aa",
        bg: "#f4f4f5",
        fg: "#52525b",
        border: "#e4e4e7",
    },
    rejected: {
        ko: "기각됨",
        en: "Rejected",
        dot: "#ef4444",
        accent: "#ef4444",
        bg: "#fef2f2",
        fg: "#991b1b",
        border: "#fecaca",
    },
};

const SIGNOFF_STATUS_META: Record<
    SpecSignoffStatus,
    {ko: string; en: string; dot: string; bg: string; fg: string; border: string}
> = {
    approved: {ko: "승인", en: "Approved", dot: "#10b981", bg: "#ecfdf5", fg: "#065f46", border: "#a7f3d0"},
    changes_requested: {ko: "수정 요청", en: "Changes", dot: "#ef4444", bg: "#fef2f2", fg: "#991b1b", border: "#fecaca"},
    pending: {ko: "대기", en: "Pending", dot: "#a1a1aa", bg: "#f4f4f5", fg: "#52525b", border: "#e4e4e7"},
    waived: {ko: "면제", en: "Waived", dot: "#71717a", bg: "#fafafa", fg: "#71717a", border: "#e4e4e7"},
};

const ALL_SIGNOFF_ROLES: SpecSignoffRole[] = [
    "PM",
    "Design",
    "Eng",
    "QA",
    "Security",
    "Finance",
    "Marketing",
    "Exec",
];

const STANDARD_TEMPLATES: SpecStandardTemplateKind[] = ["prd", "rfc", "proposal", "gtm"];

const ARTIFACT_KINDS: SpecEmbedTargetKind[] = ["sheet", "database", "notebook", "slide", "board", "form"];

function kindMeta(kind: OfficeUnitKind | "unknown"): {
    short: string;
    ko: string;
    en: string;
    openKo: string;
    openEn: string;
    dot: string;
} {
    switch (kind) {
        case "sheet":
            return {short: "SHEET", ko: "시트", en: "Sheet", openKo: "시트 열기", openEn: "Open Sheet", dot: "#059669"};
        case "database":
            return {short: "DB", ko: "데이터베이스", en: "Database", openKo: "DB 열기", openEn: "Open DB", dot: "#2563eb"};
        case "notebook":
            return {short: "NB", ko: "노트북", en: "Notebook", openKo: "노트북 열기", openEn: "Open Notebook", dot: "#0284c7"};
        case "slide":
            return {short: "SLIDE", ko: "슬라이드", en: "Slides", openKo: "덱 열기", openEn: "Open Deck", dot: "#d97706"};
        case "board":
            return {short: "BOARD", ko: "보드", en: "Board", openKo: "보드 열기", openEn: "Open Board", dot: "#7c3aed"};
        case "form":
            return {short: "FORM", ko: "폼", en: "Form", openKo: "폼 열기", openEn: "Open Form", dot: "#db2777"};
        case "doc":
            return {short: "DOC", ko: "문서", en: "Doc", openKo: "문서 열기", openEn: "Open Doc", dot: "#52525b"};
        case "spec":
            return {short: "SPEC", ko: "기획서", en: "Spec", openKo: "기획서 열기", openEn: "Open Spec", dot: "#09090b"};
        default:
            return {short: "UNIT", ko: "유닛", en: "Unit", openKo: "열기", openEn: "Open", dot: "#71717a"};
    }
}

function KindIcon({kind, size = 13, color}: {kind: OfficeUnitKind | "unknown"; size?: number; color?: string}) {
    const stroke = color ?? "#52525b";
    switch (kind) {
        case "sheet":
            return <FileSpreadsheet size={size} color={stroke} />;
        case "database":
            return <Database size={size} color={stroke} />;
        case "notebook":
            return <BarChart3 size={size} color={stroke} />;
        case "slide":
            return <Presentation size={size} color={stroke} />;
        case "board":
            return <LayoutTemplate size={size} color={stroke} />;
        case "form":
            return <ClipboardList size={size} color={stroke} />;
        case "spec":
            return <BookOpen size={size} color={stroke} />;
        default:
            return <FileText size={size} color={stroke} />;
    }
}

function defaultViewModeForKind(kind: SpecEmbedTargetKind): SpecEmbedViewMode {
    switch (kind) {
        case "sheet":
            return "kpi_card";
        case "database":
            return "kanban";
        case "notebook":
            return "chart";
        case "slide":
            return "strip";
        case "board":
            return "svg";
        case "form":
            return "summary";
        case "doc":
            return "summary";
    }
}

function viewModesForKind(kind: SpecEmbedTargetKind): Array<{value: SpecEmbedViewMode; ko: string; en: string}> {
    switch (kind) {
        case "sheet":
            return [
                {value: "kpi_card", ko: "KPI 카드 + 시트", en: "KPI Cards + Table"},
                {value: "range_table", ko: "범위 테이블", en: "Range Table"},
            ];
        case "database":
            return [
                {value: "kanban", ko: "진행 요약 + 레코드", en: "Progress + Records"},
                {value: "table", ko: "테이블 요약", en: "Table Summary"},
            ];
        case "notebook":
            return [
                {value: "chart", ko: "차트 / 출력 미리보기", en: "Chart / Output Preview"},
                {value: "summary", ko: "셀 요약", en: "Cell Summary"},
            ];
        case "slide":
            return [{value: "strip", ko: "슬라이드 스트립", en: "Slide Strip"}];
        case "board":
            return [{value: "svg", ko: "실시간 SVG 미리보기", en: "Live SVG Preview"}];
        case "form":
            return [{value: "summary", ko: "응답 집계 요약", en: "Response Summary"}];
        case "doc":
            return [{value: "summary", ko: "문서 미리보기", en: "Doc Preview"}];
    }
}

function safeParseJson<T>(raw: string): T | null {
    if (!raw) return null;
    try {
        return JSON.parse(raw) as T;
    } catch {
        return null;
    }
}

function formatNum(val: unknown): string {
    if (val === null || val === undefined || val === "") return "—";
    if (typeof val === "number") {
        if (!Number.isFinite(val)) return String(val);
        return val.toLocaleString("ko-KR", {maximumFractionDigits: 2});
    }
    return String(val);
}

function readinessTone(score: number): {dot: string; bg: string; fg: string; border: string} {
    if (score >= 80) return {dot: "#10b981", bg: "#ecfdf5", fg: "#065f46", border: "#a7f3d0"};
    if (score >= 50) return {dot: "#f59e0b", bg: "#fffbeb", fg: "#92400e", border: "#fde68a"};
    return {dot: "#71717a", bg: "#f4f4f5", fg: "#3f3f46", border: "#e4e4e7"};
}

function priorityStyle(p: SpecPriority | SpecReqPriority): {bg: string; fg: string; border: string} {
    if (p === "P0") return {bg: "#18181b", fg: "#ffffff", border: "#18181b"};
    if (p === "P1") return {bg: "#f4f4f5", fg: "#09090b", border: "#d4d4d8"};
    return {bg: "#fafafa", fg: "#71717a", border: "#e4e4e7"};
}

function dbRecordStatusStyle(raw: string): {bg: string; fg: string; border: string; dot: string} {
    const v = raw.trim().toLowerCase();
    if (v === "완료" || v === "done" || v === "completed" || v === "verified") {
        return {bg: "#ecfdf5", fg: "#065f46", border: "#a7f3d0", dot: "#10b981"};
    }
    if (v === "진행 중" || v === "in progress" || v === "in_progress" || v === "doing") {
        return {bg: "#eff6ff", fg: "#1e40af", border: "#bfdbfe", dot: "#2563eb"};
    }
    if (v === "검토" || v === "review" || v === "in_review") {
        return {bg: "#fffbeb", fg: "#92400e", border: "#fde68a", dot: "#f59e0b"};
    }
    return {bg: "#f4f4f5", fg: "#52525b", border: "#e4e4e7", dot: "#a1a1aa"};
}

function isDbStatusDone(raw: unknown): boolean {
    const v = String(raw ?? "").trim().toLowerCase();
    return v === "완료" || v === "done" || v === "completed" || v === "verified" || v === "true";
}

function readSpecMetaQuick(workspace: Workspace, meta: OfficeUnitMeta): {
    specKey: string;
    title: string;
    status: SpecStatus;
    projectId: string;
} {
    try {
        const opened = workspace.openUnit(meta.id);
        if (opened instanceof DocUnit) {
            const headerNode = (opened.readModel().children ?? []).find(c => c.type === "spec-header");
            const a = (headerNode?.attrs ?? {}) as Record<string, unknown>;
            const rawStatus = typeof a.status === "string" ? (a.status as SpecStatus) : "draft";
            const status: SpecStatus = rawStatus in SPEC_STATUS_META ? rawStatus : "draft";
            const title =
                typeof a.title === "string" && a.title.trim() && a.title !== "새 기획서"
                    ? a.title.trim()
                    : meta.title;
            return {
                specKey: typeof a.specKey === "string" && a.specKey.trim() ? a.specKey.trim() : "SPEC",
                title,
                status,
                projectId: typeof a.projectId === "string" ? a.projectId : "",
            };
        }
    } catch {
        // Fallback to unit meta
    }
    return {specKey: "SPEC", title: meta.title, status: "draft", projectId: ""};
}

function extractBindingTokens(text: string): Array<{
    raw: string;
    unitId: string;
    ref: string;
    format?: string;
    cached?: string;
}> {
    if (!text || !text.includes("{{")) return [];
    const re = new RegExp(BINDING_TOKEN_RE.source, "g");
    const out: Array<{raw: string; unitId: string; ref: string; format?: string; cached?: string}> = [];
    const seen = new Set<string>();
    let m: RegExpExecArray | null;
    while ((m = re.exec(text)) !== null) {
        const unitId = m[1] ?? "";
        const ref = m[2] ?? "";
        const format = m[3];
        const cached = m[4]?.trim();
        const key = `${unitId}!${ref}:${format ?? ""}`;
        if (unitId && ref && !seen.has(key)) {
            seen.add(key);
            out.push({raw: m[0], unitId, ref, format, cached});
        }
    }
    return out;
}

function bestSectionForKind(sections: SpecSection[], kind: SpecEmbedTargetKind, activeSectionId: string | null): string {
    if (activeSectionId && sections.some(s => s.sectionId === activeSectionId)) {
        return activeSectionId;
    }
    const preferredKeys: Record<SpecEmbedTargetKind, string[]> = {
        sheet: ["goals_kpis", "budget_timeline", "overview"],
        notebook: ["goals_kpis", "market_opportunity", "overview"],
        database: ["requirements", "solution_plan", "channels"],
        board: ["architecture", "overview", "context"],
        slide: ["rollout_risks", "executive_summary", "enablement"],
        form: ["user_scenarios", "market_opportunity", "overview"],
        doc: ["overview", "context", "executive_summary"],
    };
    for (const key of preferredKeys[kind]) {
        const match = sections.find(s => s.sectionKey === key);
        if (match) return match.sectionId;
    }
    return sections[0]?.sectionId ?? "";
}

function svgToDataUri(svg: string): string {
    return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

/* ──────────────────────────── Reusable Primitives ──────────────────────────── */

interface SelectPillOption<T extends string> {
    value: T;
    label: string;
}

function SelectPill<T extends string>({
    value,
    options,
    onChange,
    dotColor,
    bg = "#ffffff",
    fg = "#18181b",
    border = "#e4e4e7",
    mono = false,
    height = 24,
    fontSize = 11.5,
    fullWidth = false,
    ariaLabel,
}: {
    value: T;
    options: Array<SelectPillOption<T>>;
    onChange: (next: T) => void;
    dotColor?: string;
    bg?: string;
    fg?: string;
    border?: string;
    mono?: boolean;
    height?: number;
    fontSize?: number;
    fullWidth?: boolean;
    ariaLabel?: string;
}) {
    return (
        <div
            style={{
                position: "relative",
                display: fullWidth ? "flex" : "inline-flex",
                alignItems: "center",
                width: fullWidth ? "100%" : undefined,
            }}
        >
            {dotColor && (
                <span
                    aria-hidden="true"
                    style={{
                        position: "absolute",
                        left: 8,
                        width: 6,
                        height: 6,
                        borderRadius: 999,
                        background: dotColor,
                        pointerEvents: "none",
                        zIndex: 1,
                    }}
                />
            )}
            <select
                aria-label={ariaLabel}
                value={value}
                onChange={e => onChange(e.target.value as T)}
                style={{
                    appearance: "none",
                    WebkitAppearance: "none",
                    MozAppearance: "none",
                    width: fullWidth ? "100%" : undefined,
                    height,
                    paddingLeft: dotColor ? 20 : 9,
                    paddingRight: 24,
                    borderRadius: 6,
                    border: `1px solid ${border}`,
                    background: bg,
                    color: fg,
                    fontSize,
                    fontWeight: 550,
                    fontFamily: mono ? MONO_FONT : "inherit",
                    lineHeight: 1,
                    cursor: "pointer",
                    outline: "none",
                }}
            >
                {options.map(opt => (
                    <option key={opt.value} value={opt.value}>
                        {opt.label}
                    </option>
                ))}
            </select>
            <ChevronDown
                size={11}
                color={fg}
                style={{
                    position: "absolute",
                    right: 7,
                    pointerEvents: "none",
                    opacity: 0.72,
                }}
            />
        </div>
    );
}

function AutoTextarea({
    value,
    onChange,
    placeholder,
    minRows = 2,
    style,
    className,
    onFocus,
}: {
    value: string;
    onChange: (next: string) => void;
    placeholder?: string;
    minRows?: number;
    style?: CSSProperties;
    className?: string;
    onFocus?: () => void;
}) {
    const ref = useRef<HTMLTextAreaElement | null>(null);

    useEffect(() => {
        const el = ref.current;
        if (!el) return;
        el.style.height = "auto";
        el.style.height = `${Math.max(el.scrollHeight, minRows * 20)}px`;
    }, [value, minRows]);

    return (
        <textarea
            ref={ref}
            rows={minRows}
            value={value}
            onChange={e => onChange(e.target.value)}
            onFocus={onFocus}
            placeholder={placeholder}
            className={className}
            style={{
                width: "100%",
                resize: "none",
                overflow: "hidden",
                boxSizing: "border-box",
                fontFamily: "inherit",
                ...style,
            }}
        />
    );
}

/* ──────────────────────────── Live 6-App Embed Renderers ──────────────────────────── */

function MiniSvgChart({chart}: {chart: NotebookChartOutput}) {
    const data = chart.data.slice(0, 8);
    if (data.length === 0) return null;
    const maxVal = Math.max(...data.map(d => Math.abs(d.value)), 1);

    return (
        <div style={{display: "flex", flexDirection: "column", gap: 8}}>
            {chart.title && (
                <div style={{fontSize: 11.5, fontWeight: 600, color: "#18181b"}}>{chart.title}</div>
            )}
            <svg
                viewBox={`0 0 460 ${Math.max(96, data.length * 24 + 14)}`}
                style={{width: "100%", height: "auto", display: "block"}}
                role="img"
                aria-label={chart.title || "Chart"}
            >
                {data.map((d, i) => {
                    const y = 6 + i * 24;
                    const barW = Math.max(4, Math.round((Math.abs(d.value) / maxVal) * 240));
                    return (
                        <g key={`${d.label}-${i}`}>
                            <text
                                x={0}
                                y={y + 13}
                                fontSize={10.5}
                                fill="#52525b"
                                fontFamily="inherit"
                            >
                                {d.label.length > 14 ? `${d.label.slice(0, 14)}…` : d.label}
                            </text>
                            <rect
                                x={116}
                                y={y + 3}
                                width={240}
                                height={12}
                                rx={3}
                                fill="#f4f4f5"
                            />
                            <rect
                                x={116}
                                y={y + 3}
                                width={barW}
                                height={12}
                                rx={3}
                                fill={i === 0 ? "#09090b" : "#3f3f46"}
                            />
                            <text
                                x={364}
                                y={y + 13}
                                fontSize={10.5}
                                fill="#18181b"
                                fontFamily={MONO_FONT}
                                fontWeight={600}
                            >
                                {formatNum(d.value)}
                            </text>
                        </g>
                    );
                })}
            </svg>
        </div>
    );
}

function LiveEmbedCard({
    workspace,
    embed,
    onOpenUnit,
    onRemove,
    onRerunNotebook,
    t,
}: {
    workspace: Workspace;
    embed: SpecEmbed;
    onOpenUnit?: SpecStageProps["onOpenUnit"];
    onRemove: () => void;
    onRerunNotebook: (unitId: string) => void;
    t: (ko: string, en: string) => string;
}) {
    const km = kindMeta(embed.targetKind);
    const targetMeta = embed.targetUnitId ? workspace.getUnitMeta(embed.targetUnitId) : null;

    let body: ReactNode = null;

    if (!targetMeta) {
        body = (
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    gap: 8,
                    padding: "12px 14px",
                    fontSize: 12,
                    color: "#92400e",
                    background: "#fffbeb",
                }}
            >
                <AlertTriangle size={14} color="#d97706" />
                <span>
                    {t(
                        `임베드 대상 유닛을 찾을 수 없습니다: ${embed.targetUnitId || "(미지정)"}`,
                        `Embedded target unit not found: ${embed.targetUnitId || "(empty)"}`,
                    )}
                </span>
            </div>
        );
    } else if (embed.targetKind === "sheet") {
        const opened = workspace.openUnit(embed.targetUnitId);
        if (opened instanceof SheetUnit) {
            const sheetFacade = new SheetFacade(opened);
            const rangeStr =
                typeof embed.config?.range === "string" && embed.config.range.trim()
                    ? embed.config.range.trim()
                    : "A1:E6";
            let grid: ReturnType<SheetFacade["readRangeEvaluated"]> = [];
            try {
                grid = sheetFacade.readRangeEvaluated(rangeStr);
            } catch {
                grid = sheetFacade.readRangeEvaluated("A1:D5");
            }
            const nonEmptyRows = grid.filter(row => row.some(c => c.formatted.trim() !== "" && c.value !== null));
            const headerRow = nonEmptyRows[0] ?? [];
            const dataRows = nonEmptyRows.slice(1);

            // Extract up to 3 KPI highlight tiles (formula cells or numeric totals)
            const kpis: Array<{label: string; value: string; ref: string}> = [];
            if (embed.viewMode === "kpi_card") {
                for (let r = 1; r < nonEmptyRows.length; r++) {
                    const row = nonEmptyRows[r];
                    const rowLabel = row[0]?.formatted?.trim() || "";
                    for (let c = 1; c < row.length; c++) {
                        const cell = row[c];
                        if ((cell.formula || typeof cell.value === "number") && cell.formatted.trim()) {
                            const colLabel = headerRow[c]?.formatted?.trim() || cell.ref;
                            if (cell.formula || r === nonEmptyRows.length - 1 || kpis.length < 3) {
                                kpis.push({
                                    label: rowLabel ? `${rowLabel} · ${colLabel}` : colLabel,
                                    value: cell.formatted,
                                    ref: cell.ref,
                                });
                            }
                        }
                    }
                }
            }
            const topKpis = kpis.slice(-3);

            body = (
                <div style={{padding: "12px 14px", display: "flex", flexDirection: "column", gap: 10}}>
                    {embed.viewMode === "kpi_card" && topKpis.length > 0 && (
                        <div
                            style={{
                                display: "grid",
                                gridTemplateColumns: `repeat(${Math.min(topKpis.length, 3)}, minmax(0, 1fr))`,
                                gap: 8,
                            }}
                        >
                            {topKpis.map(k => (
                                <div
                                    key={k.ref}
                                    style={{
                                        padding: "9px 11px",
                                        borderRadius: 7,
                                        background: "#fafafa",
                                        border: "1px solid #e4e4e7",
                                    }}
                                >
                                    <div
                                        style={{
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            gap: 6,
                                            marginBottom: 4,
                                        }}
                                    >
                                        <span
                                            style={{
                                                fontSize: 10.5,
                                                color: "#71717a",
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                                whiteSpace: "nowrap",
                                            }}
                                        >
                                            {k.label}
                                        </span>
                                        <span
                                            style={{
                                                fontFamily: MONO_FONT,
                                                fontSize: 9.5,
                                                color: "#a1a1aa",
                                                flexShrink: 0,
                                            }}
                                        >
                                            {k.ref}
                                        </span>
                                    </div>
                                    <div
                                        style={{
                                            fontSize: 16,
                                            fontWeight: 700,
                                            color: "#09090b",
                                            fontVariantNumeric: "tabular-nums",
                                            letterSpacing: "-0.02em",
                                            overflow: "hidden",
                                            textOverflow: "ellipsis",
                                            whiteSpace: "nowrap",
                                        }}
                                    >
                                        {k.value}
                                    </div>
                                </div>
                            ))}
                        </div>
                    )}

                    {nonEmptyRows.length > 0 ? (
                        <div style={{overflowX: "auto", border: "1px solid #e4e4e7", borderRadius: 6}}>
                            <table
                                style={{
                                    width: "100%",
                                    borderCollapse: "collapse",
                                    fontSize: 11.5,
                                    fontVariantNumeric: "tabular-nums",
                                }}
                            >
                                <thead>
                                    <tr style={{background: "#fafafa", borderBottom: "1px solid #e4e4e7"}}>
                                        {headerRow.map(c => (
                                            <th
                                                key={c.ref}
                                                style={{
                                                    padding: "6px 9px",
                                                    textAlign: typeof c.value === "number" ? "right" : "left",
                                                    fontWeight: 600,
                                                    color: "#3f3f46",
                                                    whiteSpace: "nowrap",
                                                }}
                                            >
                                                {c.formatted || c.ref}
                                            </th>
                                        ))}
                                    </tr>
                                </thead>
                                <tbody>
                                    {dataRows.slice(0, 6).map((row, ri) => (
                                        <tr
                                            key={ri}
                                            style={{
                                                borderTop: ri > 0 ? "1px solid #f4f4f5" : undefined,
                                            }}
                                        >
                                            {row.map(c => (
                                                <td
                                                    key={c.ref}
                                                    style={{
                                                        padding: "5px 9px",
                                                        textAlign: typeof c.value === "number" ? "right" : "left",
                                                        color: c.formula ? "#09090b" : "#3f3f46",
                                                        fontWeight: c.formula ? 600 : 400,
                                                        fontFamily: typeof c.value === "number" ? MONO_FONT : "inherit",
                                                        whiteSpace: "nowrap",
                                                    }}
                                                >
                                                    {c.formatted || "—"}
                                                </td>
                                            ))}
                                        </tr>
                                    ))}
                                </tbody>
                            </table>
                        </div>
                    ) : (
                        <div style={{fontSize: 12, color: "#71717a"}}>
                            {t(`범위 ${rangeStr}에 데이터가 없습니다.`, `No data in range ${rangeStr}.`)}
                        </div>
                    )}
                </div>
            );
        }
    } else if (embed.targetKind === "database") {
        const opened = workspace.openUnit(embed.targetUnitId);
        if (opened instanceof DocUnit) {
            const db = new DatabaseFacade(workspace, opened);
            const dbSpec = db.getSpec();
            const records = db.queryRecords({limit: 100});
            const titleCol = dbSpec.columns.find(c => c.id === "c-title") ?? dbSpec.columns.find(c => c.type === "text");
            const statusCol =
                dbSpec.columns.find(c => c.id === "c-status") ?? dbSpec.columns.find(c => c.type === "select");
            const ownerCol =
                dbSpec.columns.find(c => c.id === "c-owner") ?? dbSpec.columns.find(c => c.type === "person");
            const checkCol = dbSpec.columns.find(c => c.type === "checkbox");

            const doneCount = records.filter(r => {
                if (statusCol && isDbStatusDone(r.values[statusCol.id])) return true;
                if (checkCol && r.values[checkCol.id] === true) return true;
                return false;
            }).length;
            const pct = records.length > 0 ? Math.round((doneCount / records.length) * 100) : 0;

            body = (
                <div style={{padding: "12px 14px", display: "flex", flexDirection: "column", gap: 10}}>
                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10}}>
                        <span style={{fontSize: 11.5, fontWeight: 550, color: "#27272a"}}>
                            {t(
                                `완료 ${doneCount} / 전체 ${records.length}건`,
                                `${doneCount} of ${records.length} completed`,
                            )}
                        </span>
                        <span
                            style={{
                                fontFamily: MONO_FONT,
                                fontSize: 11,
                                fontWeight: 600,
                                color: "#09090b",
                                fontVariantNumeric: "tabular-nums",
                            }}
                        >
                            {pct}%
                        </span>
                    </div>
                    <div style={{height: 5, borderRadius: 999, background: "#f4f4f5", overflow: "hidden"}}>
                        <div
                            style={{
                                width: `${pct}%`,
                                height: "100%",
                                background: "#09090b",
                                transition: "width 180ms ease",
                            }}
                        />
                    </div>
                    <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                        {records.slice(0, 4).map(rec => {
                            const recTitle = titleCol ? String(rec.values[titleCol.id] ?? rec.id) : rec.id;
                            const recStatus = statusCol ? String(rec.values[statusCol.id] ?? "") : "";
                            const recOwner = ownerCol ? String(rec.values[ownerCol.id] ?? "") : "";
                            const st = dbRecordStatusStyle(recStatus);
                            return (
                                <div
                                    key={rec.id}
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 8,
                                        padding: "6px 9px",
                                        borderRadius: 6,
                                        background: "#fafafa",
                                        border: "1px solid #f4f4f5",
                                        fontSize: 12,
                                    }}
                                >
                                    <span
                                        style={{
                                            color: "#18181b",
                                            fontWeight: 500,
                                            overflow: "hidden",
                                            textOverflow: "ellipsis",
                                            whiteSpace: "nowrap",
                                            minWidth: 0,
                                            flex: 1,
                                        }}
                                    >
                                        {recTitle}
                                    </span>
                                    <div style={{display: "flex", alignItems: "center", gap: 6, flexShrink: 0}}>
                                        {recOwner && (
                                            <span style={{fontSize: 11, color: "#71717a"}}>{recOwner}</span>
                                        )}
                                        {recStatus && (
                                            <span
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    padding: "2px 7px",
                                                    borderRadius: 999,
                                                    fontSize: 10.5,
                                                    fontWeight: 550,
                                                    background: st.bg,
                                                    color: st.fg,
                                                    border: `1px solid ${st.border}`,
                                                }}
                                            >
                                                <span
                                                    style={{
                                                        width: 5,
                                                        height: 5,
                                                        borderRadius: 999,
                                                        background: st.dot,
                                                    }}
                                                />
                                                {recStatus}
                                            </span>
                                        )}
                                    </div>
                                </div>
                            );
                        })}
                        {records.length === 0 && (
                            <div style={{fontSize: 12, color: "#71717a"}}>
                                {t("등록된 레코드가 없습니다.", "No records yet.")}
                            </div>
                        )}
                    </div>
                </div>
            );
        }
    } else if (embed.targetKind === "notebook") {
        const opened = workspace.openUnit(embed.targetUnitId);
        if (opened instanceof DocUnit) {
            const nb = new NotebookFacade(workspace, opened);
            const nbSpec = nb.getSpec();
            const chartCell = nbSpec.cells.find(c => c.outputKind === "chart" && c.outputJson);
            const tableCell = nbSpec.cells.find(c => c.outputKind === "table" && c.outputJson);
            const scalarCell = nbSpec.cells.find(c => c.outputKind === "scalar" && c.outputJson);
            const chosenCell = chartCell ?? tableCell ?? scalarCell ?? null;

            if (!chosenCell) {
                const execCount = nbSpec.cells.filter(c => c.type !== "markdown").length;
                body = (
                    <div
                        style={{
                            padding: "14px",
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            gap: 10,
                            background: "#fafafa",
                        }}
                    >
                        <div style={{fontSize: 12, color: "#52525b"}}>
                            {t(
                                `실행 가능한 분석 셀 ${execCount}개 · 아직 실행 결과가 없습니다.`,
                                `${execCount} executable cell(s) · Not run yet.`,
                            )}
                        </div>
                        <button
                            type="button"
                            className="spec-btn"
                            onClick={() => onRerunNotebook(embed.targetUnitId)}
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
                                fontWeight: 550,
                                cursor: "pointer",
                            }}
                        >
                            <Play size={11} />
                            <span>{t("지금 실행", "Run Now")}</span>
                        </button>
                    </div>
                );
            } else if (chosenCell.outputKind === "chart") {
                const parsed = safeParseJson<NotebookChartOutput>(chosenCell.outputJson);
                body = (
                    <div style={{padding: "12px 14px"}}>
                        {parsed ? (
                            <MiniSvgChart chart={parsed} />
                        ) : (
                            <div style={{fontSize: 12, color: "#71717a"}}>{t("차트 데이터 없음", "No chart data")}</div>
                        )}
                    </div>
                );
            } else if (chosenCell.outputKind === "table") {
                const parsed = safeParseJson<NotebookTableOutput>(chosenCell.outputJson);
                body = (
                    <div style={{padding: "12px 14px"}}>
                        {parsed && parsed.columns.length > 0 ? (
                            <div style={{overflowX: "auto", border: "1px solid #e4e4e7", borderRadius: 6}}>
                                <table
                                    style={{
                                        width: "100%",
                                        borderCollapse: "collapse",
                                        fontSize: 11.5,
                                        fontVariantNumeric: "tabular-nums",
                                    }}
                                >
                                    <thead>
                                        <tr style={{background: "#fafafa", borderBottom: "1px solid #e4e4e7"}}>
                                            {parsed.columns.slice(0, 5).map(col => (
                                                <th
                                                    key={col}
                                                    style={{
                                                        padding: "6px 9px",
                                                        textAlign: "left",
                                                        fontWeight: 600,
                                                        color: "#3f3f46",
                                                        whiteSpace: "nowrap",
                                                    }}
                                                >
                                                    {col}
                                                </th>
                                            ))}
                                        </tr>
                                    </thead>
                                    <tbody>
                                        {parsed.rows.slice(0, 5).map((row, ri) => (
                                            <tr key={ri} style={{borderTop: ri > 0 ? "1px solid #f4f4f5" : undefined}}>
                                                {parsed.columns.slice(0, 5).map(col => (
                                                    <td
                                                        key={col}
                                                        style={{
                                                            padding: "5px 9px",
                                                            color: "#27272a",
                                                            fontFamily:
                                                                typeof row[col] === "number" ? MONO_FONT : "inherit",
                                                        }}
                                                    >
                                                        {formatNum(row[col])}
                                                    </td>
                                                ))}
                                            </tr>
                                        ))}
                                    </tbody>
                                </table>
                            </div>
                        ) : (
                            <div style={{fontSize: 12, color: "#71717a"}}>{t("빈 테이블 출력", "Empty table output")}</div>
                        )}
                    </div>
                );
            } else {
                const parsedScalar = safeParseJson<unknown>(chosenCell.outputJson);
                body = (
                    <div style={{padding: "14px", display: "flex", alignItems: "baseline", gap: 10}}>
                        <span style={{fontFamily: MONO_FONT, fontSize: 11, color: "#71717a"}}>{chosenCell.name}</span>
                        <span
                            style={{
                                fontFamily: MONO_FONT,
                                fontSize: 20,
                                fontWeight: 700,
                                color: "#09090b",
                                fontVariantNumeric: "tabular-nums",
                            }}
                        >
                            {formatNum(parsedScalar ?? chosenCell.outputJson)}
                        </span>
                    </div>
                );
            }
        }
    } else if (embed.targetKind === "slide") {
        const opened = workspace.openUnit(embed.targetUnitId);
        if (opened instanceof DocUnit) {
            const deck = extractSlideDeck(opened);
            body = (
                <div style={{padding: "12px 14px", display: "flex", flexDirection: "column", gap: 9}}>
                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", fontSize: 11.5}}>
                        <span style={{color: "#52525b"}}>
                            {t(`총 ${deck.length}장 슬라이드`, `${deck.length} slides in deck`)}
                        </span>
                        <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "#a1a1aa"}}>16:9</span>
                    </div>
                    {deck.length > 0 ? (
                        <div
                            style={{
                                display: "grid",
                                gridTemplateColumns: `repeat(${Math.min(deck.length, 4)}, minmax(0, 1fr))`,
                                gap: 8,
                            }}
                        >
                            {deck.slice(0, 4).map((slide, idx) => {
                                let thumbUri: string | null = null;
                                try {
                                    thumbUri = svgToDataUri(renderSlideUnitSvg(opened, {slideIndex: idx}).svg);
                                } catch {
                                    thumbUri = null;
                                }
                                return (
                                    <div
                                        key={`slide-${slide.slideNumber}-${idx}`}
                                        style={{
                                            borderRadius: 6,
                                            border: "1px solid #e4e4e7",
                                            background: "#fafafa",
                                            overflow: "hidden",
                                        }}
                                    >
                                        {thumbUri && (
                                            <img
                                                src={thumbUri}
                                                alt={slide.title || `Slide ${idx + 1}`}
                                                style={{
                                                    width: "100%",
                                                    aspectRatio: "16 / 9",
                                                    objectFit: "cover",
                                                    display: "block",
                                                    background: "#ffffff",
                                                    borderBottom: "1px solid #e4e4e7",
                                                }}
                                            />
                                        )}
                                        <div style={{padding: "5px 7px", display: "flex", alignItems: "center", gap: 5}}>
                                            <span
                                                style={{
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 9.5,
                                                    color: "#71717a",
                                                    flexShrink: 0,
                                                }}
                                            >
                                                {String(idx + 1).padStart(2, "0")}
                                            </span>
                                            <span
                                                style={{
                                                    fontSize: 11,
                                                    color: "#18181b",
                                                    fontWeight: 500,
                                                    overflow: "hidden",
                                                    textOverflow: "ellipsis",
                                                    whiteSpace: "nowrap",
                                                }}
                                            >
                                                {slide.title || t(`슬라이드 ${idx + 1}`, `Slide ${idx + 1}`)}
                                            </span>
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    ) : (
                        <div style={{fontSize: 12, color: "#71717a"}}>
                            {t("아직 생성된 슬라이드가 없습니다.", "No slides yet.")}
                        </div>
                    )}
                </div>
            );
        }
    } else if (embed.targetKind === "board") {
        const opened = workspace.openUnit(embed.targetUnitId);
        let svgStr = "";
        let objCount = 0;
        try {
            if (opened instanceof DocUnit) {
                const boardDeck = extractSlideDeck(opened);
                if (boardDeck.length > 0) {
                    objCount = boardDeck[0].objects.length;
                    svgStr = renderSlideUnitSvg(opened, {slideIndex: 0}).svg;
                } else {
                    svgStr = renderUnitPreview(workspace, embed.targetUnitId).svg;
                }
            }
        } catch {
            svgStr = "";
        }
        body = (
            <div style={{padding: "12px 14px", display: "flex", flexDirection: "column", gap: 8}}>
                {svgStr ? (
                    <div
                        style={{
                            borderRadius: 7,
                            border: "1px solid #e4e4e7",
                            overflow: "hidden",
                            background: "#fafafa",
                        }}
                    >
                        <img
                            src={svgToDataUri(svgStr)}
                            alt={embed.title || embed.targetUnitId}
                            style={{
                                width: "100%",
                                maxHeight: 240,
                                objectFit: "contain",
                                display: "block",
                                background: "#ffffff",
                            }}
                        />
                    </div>
                ) : (
                    <div style={{fontSize: 12, color: "#71717a"}}>
                        {t("보드 미리보기를 생성할 수 없습니다.", "Could not render board preview.")}
                    </div>
                )}
                {objCount > 0 && (
                    <div style={{fontSize: 11, fontFamily: MONO_FONT, color: "#71717a"}}>
                        {t(`캔버스 요소 ${objCount}개`, `${objCount} canvas elements`)}
                    </div>
                )}
            </div>
        );
    } else if (embed.targetKind === "form") {
        const opened = workspace.openUnit(embed.targetUnitId);
        if (opened instanceof DocUnit) {
            const formFacade = new FormFacade(workspace, opened);
            const summary = formFacade.getSummary();
            const ratingStat = summary.fieldStats.find(f => f.type === "rating" && typeof f.average === "number");
            const choiceStat = summary.fieldStats.find(
                f => f.optionCounts && Object.keys(f.optionCounts).length > 0,
            );
            const topChoices = choiceStat?.optionCounts
                ? Object.entries(choiceStat.optionCounts)
                      .sort((a, b) => b[1] - a[1])
                      .slice(0, 4)
                : [];
            const maxChoice = Math.max(...topChoices.map(([, c]) => c), 1);

            body = (
                <div style={{padding: "12px 14px", display: "flex", flexDirection: "column", gap: 10}}>
                    <div style={{display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap"}}>
                        <div
                            style={{
                                padding: "8px 12px",
                                borderRadius: 7,
                                background: "#fafafa",
                                border: "1px solid #e4e4e7",
                                minWidth: 110,
                            }}
                        >
                            <div style={{fontSize: 10.5, color: "#71717a", marginBottom: 2}}>
                                {t("총 응답 수", "Responses")}
                            </div>
                            <div
                                style={{
                                    fontSize: 17,
                                    fontWeight: 700,
                                    color: "#09090b",
                                    fontVariantNumeric: "tabular-nums",
                                }}
                            >
                                {summary.totalResponses}
                            </div>
                        </div>
                        {ratingStat && typeof ratingStat.average === "number" && (
                            <div
                                style={{
                                    padding: "8px 12px",
                                    borderRadius: 7,
                                    background: "#fafafa",
                                    border: "1px solid #e4e4e7",
                                    minWidth: 130,
                                }}
                            >
                                <div style={{fontSize: 10.5, color: "#71717a", marginBottom: 2}}>
                                    {ratingStat.label}
                                </div>
                                <div
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 4,
                                        fontSize: 17,
                                        fontWeight: 700,
                                        color: "#09090b",
                                        fontVariantNumeric: "tabular-nums",
                                    }}
                                >
                                    <Star size={14} color="#f59e0b" fill="#f59e0b" />
                                    <span>{ratingStat.average.toFixed(1)}</span>
                                    <span style={{fontSize: 11.5, fontWeight: 500, color: "#71717a"}}>/ 5</span>
                                </div>
                            </div>
                        )}
                    </div>

                    {choiceStat && topChoices.length > 0 && (
                        <div style={{display: "flex", flexDirection: "column", gap: 5}}>
                            <div style={{fontSize: 11, fontWeight: 550, color: "#52525b"}}>{choiceStat.label}</div>
                            {topChoices.map(([opt, count]) => (
                                <div key={opt} style={{display: "flex", alignItems: "center", gap: 8, fontSize: 11.5}}>
                                    <span
                                        style={{
                                            width: 110,
                                            flexShrink: 0,
                                            color: "#27272a",
                                            overflow: "hidden",
                                            textOverflow: "ellipsis",
                                            whiteSpace: "nowrap",
                                        }}
                                    >
                                        {opt}
                                    </span>
                                    <div
                                        style={{
                                            flex: 1,
                                            height: 6,
                                            borderRadius: 999,
                                            background: "#f4f4f5",
                                            overflow: "hidden",
                                        }}
                                    >
                                        <div
                                            style={{
                                                width: `${Math.round((count / maxChoice) * 100)}%`,
                                                height: "100%",
                                                background: "#18181b",
                                            }}
                                        />
                                    </div>
                                    <span
                                        style={{
                                            width: 28,
                                            textAlign: "right",
                                            fontFamily: MONO_FONT,
                                            fontSize: 11,
                                            color: "#52525b",
                                        }}
                                    >
                                        {count}
                                    </span>
                                </div>
                            ))}
                        </div>
                    )}
                </div>
            );
        }
    } else {
        let svgStr = "";
        try {
            svgStr = renderUnitPreview(workspace, embed.targetUnitId).svg;
        } catch {
            svgStr = "";
        }
        body = (
            <div style={{padding: "12px 14px"}}>
                {svgStr ? (
                    <img
                        src={svgToDataUri(svgStr)}
                        alt={embed.title || embed.targetUnitId}
                        style={{
                            width: "100%",
                            maxHeight: 200,
                            objectFit: "contain",
                            display: "block",
                            border: "1px solid #e4e4e7",
                            borderRadius: 6,
                        }}
                    />
                ) : (
                    <div style={{fontSize: 12, color: "#71717a"}}>{targetMeta.title}</div>
                )}
            </div>
        );
    }

    return (
        <div
            className="spec-card"
            style={{
                border: "1px solid #e4e4e7",
                borderRadius: 9,
                background: "#ffffff",
                overflow: "hidden",
            }}
        >
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 8,
                    padding: "7px 12px",
                    background: "#fafafa",
                    borderBottom: "1px solid #e4e4e7",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 7, minWidth: 0}}>
                    <KindIcon kind={embed.targetKind} size={13} color={km.dot} />
                    <span
                        style={{
                            fontFamily: MONO_FONT,
                            fontSize: 10,
                            fontWeight: 600,
                            padding: "1px 5px",
                            borderRadius: 4,
                            background: "#f4f4f5",
                            border: "1px solid #e4e4e7",
                            color: "#3f3f46",
                            flexShrink: 0,
                        }}
                    >
                        {km.short}
                    </span>
                    <span
                        style={{
                            fontSize: 12.5,
                            fontWeight: 600,
                            color: "#09090b",
                            overflow: "hidden",
                            textOverflow: "ellipsis",
                            whiteSpace: "nowrap",
                        }}
                    >
                        {embed.title || targetMeta?.title || embed.targetUnitId}
                    </span>
                    {embed.caption && (
                        <span
                            style={{
                                fontSize: 11,
                                color: "#71717a",
                                overflow: "hidden",
                                textOverflow: "ellipsis",
                                whiteSpace: "nowrap",
                            }}
                        >
                            · {embed.caption}
                        </span>
                    )}
                </div>

                <div style={{display: "flex", alignItems: "center", gap: 5, flexShrink: 0}}>
                    {embed.targetKind === "notebook" && targetMeta && (
                        <button
                            type="button"
                            className="spec-btn"
                            onClick={() => onRerunNotebook(embed.targetUnitId)}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                height: 24,
                                padding: "0 8px",
                                borderRadius: 5,
                                border: "1px solid #e4e4e7",
                                background: "#ffffff",
                                color: "#27272a",
                                fontSize: 11,
                                fontWeight: 500,
                                cursor: "pointer",
                            }}
                        >
                            <RefreshCw size={10} />
                            <span>{t("재실행", "Re-run")}</span>
                        </button>
                    )}
                    {targetMeta && onOpenUnit && (
                        <button
                            type="button"
                            className="spec-btn"
                            onClick={() => onOpenUnit(embed.targetKind, embed.targetUnitId)}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 3,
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
                            <span>{t(km.openKo, km.openEn)}</span>
                            <ArrowUpRight size={11} />
                        </button>
                    )}
                    <button
                        type="button"
                        className="spec-icon-btn"
                        onClick={onRemove}
                        title={t("임베드 제거", "Remove embed")}
                        aria-label={t("임베드 제거", "Remove embed")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            justifyContent: "center",
                            width: 24,
                            height: 24,
                            borderRadius: 5,
                            border: "1px solid transparent",
                            background: "transparent",
                            color: "#71717a",
                            cursor: "pointer",
                        }}
                    >
                        <X size={13} />
                    </button>
                </div>
            </div>
            {body}
        </div>
    );
}

/* ──────────────────────────── Requirement Card ──────────────────────────── */

function RequirementCard({
    workspace,
    req,
    onUpdate,
    onDelete,
    onOpenUnit,
    onSyncToDb,
    t,
}: {
    workspace: Workspace;
    req: SpecRequirement;
    onUpdate: (patch: Partial<SpecRequirement>) => void;
    onDelete: () => void;
    onOpenUnit?: SpecStageProps["onOpenUnit"];
    onSyncToDb: () => void;
    t: (ko: string, en: string) => string;
}) {
    const stMeta = REQ_STATUS_META[req.status];
    const prioMeta = priorityStyle(req.priority);
    const doneCount = req.acceptanceCriteria.filter(ac => ac.done).length;

    const kpiLive = useMemo(() => {
        const ref = req.linkedKpiRef.trim();
        if (!ref || !ref.includes("!")) return null;
        const [unitId, cellRef] = ref.split("!");
        if (!unitId || !cellRef) return null;
        return resolveSheetBinding(workspace, unitId.trim(), cellRef.trim());
    }, [workspace, req.linkedKpiRef]);

    const updateAc = (idx: number, patch: Partial<SpecAcceptanceCriterion>) => {
        const next = req.acceptanceCriteria.map((ac, i) => (i === idx ? {...ac, ...patch} : ac));
        onUpdate({acceptanceCriteria: next});
    };

    const addAc = () => {
        const nextId = `ac-${Date.now().toString(36)}-${req.acceptanceCriteria.length + 1}`;
        onUpdate({
            acceptanceCriteria: [...req.acceptanceCriteria, {id: nextId, text: "", done: false}],
        });
    };

    const removeAc = (idx: number) => {
        onUpdate({
            acceptanceCriteria: req.acceptanceCriteria.filter((_, i) => i !== idx),
        });
    };

    return (
        <div
            className="spec-card"
            style={{
                border: "1px solid #e4e4e7",
                borderRadius: 9,
                background: "#ffffff",
                overflow: "hidden",
            }}
        >
            {/* Header Strip */}
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 8,
                    padding: "7px 12px",
                    background: "#fafafa",
                    borderBottom: "1px solid #f4f4f5",
                    flexWrap: "wrap",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                    <span
                        style={{
                            fontFamily: MONO_FONT,
                            fontSize: 11,
                            fontWeight: 650,
                            color: "#09090b",
                            background: "#f4f4f5",
                            border: "1px solid #e4e4e7",
                            borderRadius: 5,
                            padding: "2px 7px",
                        }}
                    >
                        {req.reqId}
                    </span>

                    <SelectPill<SpecReqPriority>
                        ariaLabel={t("요구사항 우선순위", "Requirement priority")}
                        value={req.priority}
                        onChange={priority => onUpdate({priority})}
                        options={[
                            {value: "P0", label: "P0"},
                            {value: "P1", label: "P1"},
                            {value: "P2", label: "P2"},
                        ]}
                        bg={prioMeta.bg}
                        fg={prioMeta.fg}
                        border={prioMeta.border}
                        mono
                        height={22}
                        fontSize={10.5}
                    />

                    <SelectPill<SpecReqStatus>
                        ariaLabel={t("요구사항 상태", "Requirement status")}
                        value={req.status}
                        onChange={status => onUpdate({status})}
                        options={(Object.keys(REQ_STATUS_META) as SpecReqStatus[]).map(k => ({
                            value: k,
                            label: t(REQ_STATUS_META[k].ko, REQ_STATUS_META[k].en),
                        }))}
                        dotColor={stMeta.dot}
                        bg={stMeta.bg}
                        fg={stMeta.fg}
                        border={stMeta.border}
                        height={22}
                        fontSize={11}
                    />
                </div>

                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                    <div
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            height: 22,
                            padding: "0 7px",
                            borderRadius: 5,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                        }}
                    >
                        <User size={10} color="#71717a" />
                        <input
                            type="text"
                            value={req.owner}
                            onChange={e => onUpdate({owner: e.target.value})}
                            placeholder={t("담당자", "Owner")}
                            style={{
                                width: 68,
                                border: "none",
                                outline: "none",
                                background: "transparent",
                                fontSize: 11,
                                color: "#27272a",
                            }}
                        />
                    </div>
                    <button
                        type="button"
                        className="spec-icon-btn"
                        onClick={onDelete}
                        title={t("요구사항 삭제", "Delete requirement")}
                        aria-label={t("요구사항 삭제", "Delete requirement")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            justifyContent: "center",
                            width: 22,
                            height: 22,
                            borderRadius: 5,
                            border: "none",
                            background: "transparent",
                            color: "#a1a1aa",
                            cursor: "pointer",
                        }}
                    >
                        <Trash2 size={12} />
                    </button>
                </div>
            </div>

            {/* Body */}
            <div style={{padding: "10px 12px", display: "flex", flexDirection: "column", gap: 8}}>
                <input
                    type="text"
                    value={req.title}
                    onChange={e => onUpdate({title: e.target.value})}
                    placeholder={t("요구사항 제목을 입력하세요", "Enter requirement title")}
                    style={{
                        width: "100%",
                        border: "none",
                        outline: "none",
                        fontSize: 13.5,
                        fontWeight: 600,
                        color: "#09090b",
                        background: "transparent",
                        padding: 0,
                    }}
                />
                <AutoTextarea
                    value={req.userStory}
                    onChange={userStory => onUpdate({userStory})}
                    placeholder={t(
                        "사용자 스토리 (예: ~로서 ~을 할 수 있어야 한다)",
                        "User story (e.g., As a ..., I want to ...)",
                    )}
                    minRows={1}
                    style={{
                        border: "none",
                        outline: "none",
                        background: "transparent",
                        fontSize: 12.5,
                        lineHeight: 1.55,
                        color: "#52525b",
                        padding: 0,
                    }}
                />

                {/* Acceptance Criteria */}
                <div
                    style={{
                        paddingTop: 8,
                        borderTop: "1px solid #f4f4f5",
                        display: "flex",
                        flexDirection: "column",
                        gap: 5,
                    }}
                >
                    <div
                        style={{
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            fontSize: 10.5,
                            fontWeight: 600,
                            color: "#71717a",
                            textTransform: "uppercase",
                            letterSpacing: "0.04em",
                        }}
                    >
                        <span>{t("인수 기준 (Acceptance Criteria)", "Acceptance Criteria")}</span>
                        <span style={{fontFamily: MONO_FONT, fontVariantNumeric: "tabular-nums"}}>
                            {doneCount}/{req.acceptanceCriteria.length}
                        </span>
                    </div>

                    {req.acceptanceCriteria.map((ac, idx) => (
                        <div key={ac.id} style={{display: "flex", alignItems: "center", gap: 7}}>
                            <button
                                type="button"
                                onClick={() => updateAc(idx, {done: !ac.done})}
                                aria-label={ac.done ? t("미완료로 변경", "Mark incomplete") : t("완료로 표시", "Mark complete")}
                                style={{
                                    width: 15,
                                    height: 15,
                                    borderRadius: 4,
                                    border: `1px solid ${ac.done ? "#09090b" : "#d4d4d8"}`,
                                    background: ac.done ? "#09090b" : "#ffffff",
                                    color: "#ffffff",
                                    display: "inline-flex",
                                    alignItems: "center",
                                    justifyContent: "center",
                                    flexShrink: 0,
                                    cursor: "pointer",
                                    padding: 0,
                                }}
                            >
                                {ac.done && <Check size={10} strokeWidth={3} />}
                            </button>
                            <input
                                type="text"
                                value={ac.text}
                                onChange={e => updateAc(idx, {text: e.target.value})}
                                placeholder={t("검증 가능한 완료 조건을 입력하세요...", "Describe verifiable criteria...")}
                                style={{
                                    flex: 1,
                                    border: "none",
                                    outline: "none",
                                    background: "transparent",
                                    fontSize: 12,
                                    color: ac.done ? "#a1a1aa" : "#27272a",
                                    textDecoration: ac.done ? "line-through" : "none",
                                    padding: "2px 0",
                                }}
                            />
                            <button
                                type="button"
                                className="spec-icon-btn"
                                onClick={() => removeAc(idx)}
                                aria-label={t("인수 기준 삭제", "Delete criterion")}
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
                        </div>
                    ))}

                    <div>
                        <button
                            type="button"
                            className="spec-btn"
                            onClick={addAc}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                height: 22,
                                padding: "0 7px",
                                borderRadius: 5,
                                border: "1px dashed #d4d4d8",
                                background: "#ffffff",
                                color: "#52525b",
                                fontSize: 11,
                                fontWeight: 500,
                                cursor: "pointer",
                            }}
                        >
                            <Plus size={11} />
                            <span>{t("AC 추가", "Add AC")}</span>
                        </button>
                    </div>
                </div>

                {/* Traceability Footer */}
                <div
                    style={{
                        paddingTop: 8,
                        borderTop: "1px solid #f4f4f5",
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 8,
                        flexWrap: "wrap",
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                        {req.linkedDbUnitId && req.linkedDbRecordId ? (
                            <button
                                type="button"
                                className="spec-btn"
                                onClick={() => onOpenUnit?.("database", req.linkedDbUnitId)}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    height: 22,
                                    padding: "0 8px",
                                    borderRadius: 5,
                                    border: "1px solid #e4e4e7",
                                    background: "#fafafa",
                                    color: "#18181b",
                                    fontFamily: MONO_FONT,
                                    fontSize: 10.5,
                                    cursor: onOpenUnit ? "pointer" : "default",
                                }}
                            >
                                <Link2 size={10} color="#2563eb" />
                                <span>
                                    {req.linkedDbUnitId}#{req.linkedDbRecordId.slice(0, 10)}
                                </span>
                                {onOpenUnit && <ArrowUpRight size={10} color="#71717a" />}
                            </button>
                        ) : (
                            <button
                                type="button"
                                className="spec-btn"
                                onClick={onSyncToDb}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    height: 22,
                                    padding: "0 8px",
                                    borderRadius: 5,
                                    border: "1px dashed #d4d4d8",
                                    background: "#ffffff",
                                    color: "#71717a",
                                    fontSize: 10.5,
                                    cursor: "pointer",
                                }}
                            >
                                <Database size={10} />
                                <span>{t("DB 태스크 동기화", "Sync to DB")}</span>
                            </button>
                        )}

                        <div
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                height: 22,
                                padding: "0 7px",
                                borderRadius: 5,
                                border: "1px solid #e4e4e7",
                                background: "#ffffff",
                            }}
                        >
                            <span style={{fontFamily: MONO_FONT, fontSize: 10, color: "#a1a1aa"}}>KPI</span>
                            <input
                                type="text"
                                value={req.linkedKpiRef}
                                onChange={e => onUpdate({linkedKpiRef: e.target.value})}
                                placeholder="sheet-id!B5"
                                style={{
                                    width: 108,
                                    border: "none",
                                    outline: "none",
                                    background: "transparent",
                                    fontFamily: MONO_FONT,
                                    fontSize: 10.5,
                                    color: "#27272a",
                                }}
                            />
                            {kpiLive && !kpiLive.error && (
                                <span
                                    style={{
                                        fontFamily: MONO_FONT,
                                        fontSize: 10.5,
                                        fontWeight: 600,
                                        color: "#065f46",
                                        background: "#ecfdf5",
                                        padding: "0 5px",
                                        borderRadius: 4,
                                    }}
                                >
                                    {kpiLive.value}
                                </span>
                            )}
                        </div>
                    </div>
                </div>
            </div>
        </div>
    );
}

/* ──────────────────────────── Decision Log (ADR) Card ──────────────────────────── */

function DecisionCard({
    decision,
    onUpdate,
    onDelete,
    t,
}: {
    decision: SpecDecision;
    onUpdate: (patch: Partial<SpecDecision>) => void;
    onDelete: () => void;
    t: (ko: string, en: string) => string;
}) {
    const st = DECISION_STATUS_META[decision.status];

    return (
        <div
            className="spec-card"
            style={{
                border: "1px solid #e4e4e7",
                borderLeft: `3px solid ${st.accent}`,
                borderRadius: 8,
                background: "#ffffff",
                padding: "10px 12px",
                display: "flex",
                flexDirection: "column",
                gap: 8,
            }}
        >
            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap"}}>
                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                    <Scale size={12} color="#52525b" />
                    <span
                        style={{
                            fontFamily: MONO_FONT,
                            fontSize: 11,
                            fontWeight: 650,
                            color: "#09090b",
                            background: "#f4f4f5",
                            border: "1px solid #e4e4e7",
                            borderRadius: 5,
                            padding: "1px 6px",
                        }}
                    >
                        {decision.decisionId}
                    </span>
                    <SelectPill<SpecDecisionStatus>
                        ariaLabel={t("의사결정 상태", "Decision status")}
                        value={decision.status}
                        onChange={status => onUpdate({status})}
                        options={(Object.keys(DECISION_STATUS_META) as SpecDecisionStatus[]).map(k => ({
                            value: k,
                            label: t(DECISION_STATUS_META[k].ko, DECISION_STATUS_META[k].en),
                        }))}
                        dotColor={st.dot}
                        bg={st.bg}
                        fg={st.fg}
                        border={st.border}
                        height={22}
                        fontSize={11}
                    />
                </div>
                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                    <div
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            height: 22,
                            padding: "0 7px",
                            borderRadius: 5,
                            border: "1px solid #e4e4e7",
                            background: "#fafafa",
                        }}
                    >
                        <User size={10} color="#71717a" />
                        <input
                            type="text"
                            value={decision.owner}
                            onChange={e => onUpdate({owner: e.target.value})}
                            placeholder={t("의사결정자", "Owner")}
                            style={{
                                width: 76,
                                border: "none",
                                outline: "none",
                                background: "transparent",
                                fontSize: 11,
                                color: "#27272a",
                            }}
                        />
                    </div>
                    <button
                        type="button"
                        className="spec-icon-btn"
                        onClick={onDelete}
                        title={t("의사결정 삭제", "Delete decision")}
                        aria-label={t("의사결정 삭제", "Delete decision")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            justifyContent: "center",
                            width: 22,
                            height: 22,
                            borderRadius: 5,
                            border: "none",
                            background: "transparent",
                            color: "#a1a1aa",
                            cursor: "pointer",
                        }}
                    >
                        <Trash2 size={12} />
                    </button>
                </div>
            </div>

            <input
                type="text"
                value={decision.title}
                onChange={e => onUpdate({title: e.target.value})}
                placeholder={t("의사결정 제목", "Decision title")}
                style={{
                    width: "100%",
                    border: "none",
                    outline: "none",
                    fontSize: 13,
                    fontWeight: 600,
                    color: "#09090b",
                    background: "transparent",
                    padding: 0,
                }}
            />

            <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8}}>
                <div style={{background: "#fafafa", border: "1px solid #f4f4f5", borderRadius: 6, padding: "7px 9px"}}>
                    <div style={{fontSize: 10, fontWeight: 600, color: "#71717a", marginBottom: 3}}>
                        {t("배경 (Context)", "Context")}
                    </div>
                    <AutoTextarea
                        value={decision.context}
                        onChange={context => onUpdate({context})}
                        placeholder={t("문제 배경과 제약 조건...", "Context and constraints...")}
                        minRows={2}
                        style={{
                            border: "none",
                            outline: "none",
                            background: "transparent",
                            fontSize: 12,
                            lineHeight: 1.5,
                            color: "#27272a",
                            padding: 0,
                        }}
                    />
                </div>
                <div style={{background: "#fafafa", border: "1px solid #f4f4f5", borderRadius: 6, padding: "7px 9px"}}>
                    <div style={{fontSize: 10, fontWeight: 600, color: "#71717a", marginBottom: 3}}>
                        {t("결정 사항 (Decision)", "Decision")}
                    </div>
                    <AutoTextarea
                        value={decision.decision}
                        onChange={dec => onUpdate({decision: dec})}
                        placeholder={t("확정된 선택 및 근거...", "Chosen option and rationale...")}
                        minRows={2}
                        style={{
                            border: "none",
                            outline: "none",
                            background: "transparent",
                            fontSize: 12,
                            lineHeight: 1.5,
                            color: "#27272a",
                            padding: 0,
                        }}
                    />
                </div>
            </div>

            <div style={{background: "#fafafa", border: "1px solid #f4f4f5", borderRadius: 6, padding: "6px 9px"}}>
                <div style={{fontSize: 10, fontWeight: 600, color: "#71717a", marginBottom: 2}}>
                    {t("영향 및 결과 (Consequences)", "Consequences")}
                </div>
                <AutoTextarea
                    value={decision.consequences}
                    onChange={consequences => onUpdate({consequences})}
                    placeholder={t("트레이드오프 및 후속 영향...", "Trade-offs and downstream impact...")}
                    minRows={1}
                    style={{
                        border: "none",
                        outline: "none",
                        background: "transparent",
                        fontSize: 12,
                        lineHeight: 1.5,
                        color: "#52525b",
                        padding: 0,
                    }}
                />
            </div>
        </div>
    );
}

/* ──────────────────────────── Main Component: SpecStage ──────────────────────────── */

export default function SpecStage({workspace, unit, onOpenUnit, onMutated}: SpecStageProps) {
    const {locale, t} = useLocale();
    const [rev, setRev] = useState(0);
    const [leftOpen, setLeftOpen] = useState(true);
    const [rightOpen, setRightOpen] = useState(true);
    const [inspectorTab, setInspectorTab] = useState<InspectorTab>("readiness");
    const [toast, setToast] = useState<InlineToast | null>(null);
    const toastTimerRef = useRef<number | null>(null);

    // Left rail state
    const [projectFilter, setProjectFilter] = useState<string>("__all__");
    const [newProjOpen, setNewProjOpen] = useState(false);
    const [newProjName, setNewProjName] = useState("");
    const [newProjKey, setNewProjKey] = useState("");
    const [newProjRelease, setNewProjRelease] = useState("");
    const [newProjOwner, setNewProjOwner] = useState("");

    const [newSpecOpen, setNewSpecOpen] = useState(false);
    const [newSpecTemplate, setNewSpecTemplate] = useState<SpecStandardTemplateKind>("prd");
    const [newSpecTitle, setNewSpecTitle] = useState("");

    // Active section & Embed Picker modal state
    const [activeSectionId, setActiveSectionId] = useState<string | null>(null);
    const [embedPickerSectionId, setEmbedPickerSectionId] = useState<string | null>(null);
    const [embedFilterKind, setEmbedFilterKind] = useState<SpecEmbedTargetKind | "all">("all");
    const [embedSelectedUnitId, setEmbedSelectedUnitId] = useState<string>("");
    const [embedViewMode, setEmbedViewMode] = useState<SpecEmbedViewMode>("summary");
    const [embedSheetRange, setEmbedSheetRange] = useState<string>("A1:E6");

    // Signoff add role state
    const [addRoleOpen, setAddRoleOpen] = useState(false);
    const [newRole, setNewRole] = useState<SpecSignoffRole>("Security");

    const unitRev = unit.revisionBase().revision;

    useEffect(() => {
        setRev(r => r + 1);
        setActiveSectionId(null);
    }, [unit]);

    useEffect(() => {
        if (!embedPickerSectionId) return;
        const onKeyDown = (e: globalThis.KeyboardEvent) => {
            if (e.key === "Escape") setEmbedPickerSectionId(null);
        };
        window.addEventListener("keydown", onKeyDown);
        return () => window.removeEventListener("keydown", onKeyDown);
    }, [embedPickerSectionId]);

    useEffect(() => {
        return () => {
            if (toastTimerRef.current !== null) window.clearTimeout(toastTimerRef.current);
        };
    }, []);

    const showToast = useCallback((next: InlineToast) => {
        setToast(next);
        if (toastTimerRef.current !== null) window.clearTimeout(toastTimerRef.current);
        toastTimerRef.current = window.setTimeout(() => {
            setToast(null);
            toastTimerRef.current = null;
        }, 3600);
    }, []);

    const refresh = useCallback(() => {
        setRev(r => r + 1);
        onMutated?.();
    }, [onMutated]);

    const facade = useMemo(() => new SpecFacade(workspace, unit), [workspace, unit]);
    const spec = useMemo(() => facade.getSpec(), [facade, rev, unitRev]);
    const lint = useMemo(() => facade.lint(), [facade, rev, unitRev]);
    const projects = useMemo(() => workspace.listProjects(), [workspace, rev, unitRev]);
    const allUnits = useMemo(() => workspace.listUnits(), [workspace, rev, unitRev]);
    const traceGraph = useMemo(() => buildTraceabilityGraph(workspace), [workspace, rev, unitRev]);

    const activeProject: ProjectRecord | null = useMemo(
        () => (spec.header.projectId ? projects.find(p => p.id === spec.header.projectId) ?? null : null),
        [projects, spec.header.projectId],
    );

    const specUnits = useMemo(() => {
        const list = allUnits
            .filter(u => u.kind === "spec")
            .map(u => ({meta: u, info: readSpecMetaQuick(workspace, u)}));
        if (projectFilter === "__all__") return list;
        return list.filter(item => item.info.projectId === projectFilter);
    }, [allUnits, workspace, projectFilter]);

    const companionArtifacts = useMemo(() => {
        const allowed = new Set<OfficeUnitKind>(ARTIFACT_KINDS);
        return allUnits.filter(u => allowed.has(u.kind));
    }, [allUnits]);

    const embeddableUnits = useMemo(() => {
        const allowed = new Set<OfficeUnitKind>([...ARTIFACT_KINDS, "doc"]);
        return allUnits.filter(
            u =>
                u.id !== unit.id &&
                allowed.has(u.kind) &&
                (embedFilterKind === "all" || u.kind === embedFilterKind),
        );
    }, [allUnits, unit.id, embedFilterKind]);

    // Traceability edges touching this spec
    const specTraceEdges = useMemo(
        () => traceGraph.edges.filter(e => e.fromUnitId === unit.id || e.toUnitId === unit.id),
        [traceGraph.edges, unit.id],
    );

    const connectedUnits = useMemo(() => {
        const map = new Map<string, {unitId: string; kind: OfficeUnitKind | "unknown"; title: string; relations: Set<string>}>();
        for (const edge of specTraceEdges) {
            const otherId = edge.fromUnitId === unit.id ? edge.toUnitId : edge.fromUnitId;
            const otherKind = edge.fromUnitId === unit.id ? edge.toKind : edge.fromKind;
            const meta = workspace.getUnitMeta(otherId);
            const cur = map.get(otherId) ?? {
                unitId: otherId,
                kind: meta?.kind ?? otherKind,
                title: meta?.title ?? otherId,
                relations: new Set<string>(),
            };
            cur.relations.add(edge.relation);
            map.set(otherId, cur);
        }
        return Array.from(map.values());
    }, [specTraceEdges, unit.id, workspace]);

    // Group requirements, embeds, decisions into sections (with safe fallback for orphans)
    const sectionChildren = useMemo(() => {
        const validIds = new Set(spec.sections.map(s => s.sectionId));
        const fallbackReqSec =
            spec.sections.find(s => s.sectionKey === "requirements")?.sectionId ??
            spec.sections[spec.sections.length - 1]?.sectionId ??
            "";
        const fallbackFirstSec = spec.sections[0]?.sectionId ?? "";

        const reqsBySec: Record<string, SpecRequirement[]> = {};
        const embedsBySec: Record<string, SpecEmbed[]> = {};
        const decisionsBySec: Record<string, SpecDecision[]> = {};
        for (const s of spec.sections) {
            reqsBySec[s.sectionId] = [];
            embedsBySec[s.sectionId] = [];
            decisionsBySec[s.sectionId] = [];
        }

        for (const r of spec.requirements) {
            const target = validIds.has(r.sectionId) ? r.sectionId : fallbackReqSec;
            if (target && reqsBySec[target]) reqsBySec[target].push(r);
        }
        for (const e of spec.embeds) {
            const target = validIds.has(e.sectionId) ? e.sectionId : fallbackFirstSec;
            if (target && embedsBySec[target]) embedsBySec[target].push(e);
        }
        for (const d of spec.decisions) {
            const target = validIds.has(d.sectionId) ? d.sectionId : fallbackReqSec;
            if (target && decisionsBySec[target]) decisionsBySec[target].push(d);
        }

        return {reqsBySec, embedsBySec, decisionsBySec};
    }, [spec.sections, spec.requirements, spec.embeds, spec.decisions]);

    /* ─────────────── Toolbar & Global Actions ─────────────── */

    const handleSyncBindings = () => {
        try {
            const report = syncCrossUnitBindings(workspace, unit.id);
            refresh();
            showToast({
                ok: report.errorCount === 0,
                text: t(
                    `바인딩 ${report.updatedCount}/${report.totalBindings}건을 동기화했습니다`,
                    `Synced ${report.updatedCount}/${report.totalBindings} live bindings`,
                ),
            });
        } catch (err) {
            showToast({ok: false, text: err instanceof Error ? err.message : String(err)});
        }
    };

    const handleSyncToDb = () => {
        try {
            const res = facade.syncToDatabase();
            refresh();
            showToast({
                ok: true,
                text: t(
                    `REQ ${res.syncedReqIds.length}건을 ${res.dbUnitId}에 동기화했습니다`,
                    `Synced ${res.syncedReqIds.length} REQs to ${res.dbUnitId}`,
                ),
                openKind: "database",
                openUnitId: res.dbUnitId,
            });
        } catch (err) {
            showToast({ok: false, text: err instanceof Error ? err.message : String(err)});
        }
    };

    const handleGenerateDeck = () => {
        try {
            const res = facade.generateDeck(undefined, {replace: true});
            refresh();
            showToast({
                ok: true,
                text: t(
                    `임원 보고 덱(${res.slideCount}장)을 생성했습니다`,
                    `Generated executive deck (${res.slideCount} slides)`,
                ),
                openKind: "slide",
                openUnitId: res.slideUnitId,
            });
        } catch (err) {
            showToast({ok: false, text: err instanceof Error ? err.message : String(err)});
        }
    };

    const handleExportMarkdown = () => {
        try {
            const md = facade.exportMarkdown();
            if (typeof window !== "undefined" && typeof document !== "undefined") {
                const blob = new Blob([md], {type: "text/markdown;charset=utf-8"});
                const url = URL.createObjectURL(blob);
                const a = document.createElement("a");
                a.href = url;
                a.download = `${(spec.header.specKey || unit.id).replace(/[^a-zA-Z0-9._-]+/g, "-")}.md`;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            }
            showToast({
                ok: true,
                text: t("Markdown 파일을 다운로드했습니다", "Downloaded Markdown export"),
            });
        } catch (err) {
            showToast({ok: false, text: err instanceof Error ? err.message : String(err)});
        }
    };

    const handleAutoFixSections = () => {
        const added = facade.autoFixMissingSections();
        refresh();
        showToast({
            ok: true,
            text:
                added > 0
                    ? t(`누락된 필수 섹션 ${added}개를 보강했습니다`, `Added ${added} missing required section(s)`)
                    : t("모든 필수 섹션이 이미 존재합니다", "All required sections are already present"),
        });
    };

    const handleAutoFixIssue = (issue: SpecLintIssue) => {
        if (issue.code === "SPEC_MISSING_REQUIRED_SECTION") {
            handleAutoFixSections();
        } else if (issue.code === "SPEC_REQ_UNLINKED_TASK") {
            handleSyncToDb();
        } else if (issue.code === "SPEC_STALE_BINDING") {
            handleSyncBindings();
        }
    };

    const handleRerunNotebook = (nbUnitId: string) => {
        try {
            const opened = workspace.openUnit(nbUnitId);
            if (opened instanceof DocUnit) {
                new NotebookFacade(workspace, opened).runAll();
                syncCrossUnitBindings(workspace, unit.id);
                refresh();
                showToast({
                    ok: true,
                    text: t(`노트북(${nbUnitId})을 재실행했습니다`, `Re-ran notebook (${nbUnitId})`),
                });
            }
        } catch (err) {
            showToast({ok: false, text: err instanceof Error ? err.message : String(err)});
        }
    };

    /* ─────────────── Left Rail Actions ─────────────── */

    const handleCreateProject = () => {
        const name = newProjName.trim();
        if (!name) return;
        const proj = workspace.createProject({
            name,
            key: newProjKey.trim() || undefined,
            targetRelease: newProjRelease.trim(),
            owner: newProjOwner.trim(),
            primarySpecId: unit.id,
            linkedUnitIds: [unit.id],
        });
        facade.setHeader({projectId: proj.id});
        setProjectFilter(proj.id);
        setNewProjName("");
        setNewProjKey("");
        setNewProjRelease("");
        setNewProjOwner("");
        setNewProjOpen(false);
        refresh();
        showToast({
            ok: true,
            text: t(`프로젝트 ${proj.key}를 생성하고 연결했습니다`, `Created and linked project ${proj.key}`),
        });
    };

    const handleCreateSpecFromTemplate = () => {
        const blueprint = SPEC_TEMPLATES[newSpecTemplate];
        const title = newSpecTitle.trim() || (locale === "en" ? blueprint.nameEn : blueprint.nameKo);
        const created = workspace.createUnit({kind: "spec", title});
        if (created instanceof DocUnit) {
            const newFacade = new SpecFacade(workspace, created);
            const targetProjectId = projectFilter !== "__all__" ? projectFilter : spec.header.projectId;
            const nextNum = allUnits.filter(u => u.kind === "spec").length + 1;
            newFacade.applyTemplate(newSpecTemplate, {
                projectId: targetProjectId,
                specKey: `${blueprint.defaultSpecKeyPrefix}-${String(nextNum).padStart(2, "0")}`,
                title,
                owner: spec.header.owner,
                targetRelease: spec.header.targetRelease,
            });
            setNewSpecTitle("");
            setNewSpecOpen(false);
            refresh();
            showToast({
                ok: true,
                text: t(`새 기획서(${newSpecTemplate.toUpperCase()})를 생성했습니다`, `Created new ${newSpecTemplate.toUpperCase()} spec`),
            });
            onOpenUnit?.("spec", created.id);
        }
    };

    const handleQuickEmbedArtifact = (artifact: OfficeUnitMeta) => {
        const kind = artifact.kind as SpecEmbedTargetKind;
        const targetSectionId = bestSectionForKind(spec.sections, kind, activeSectionId);
        facade.addEmbed({
            sectionId: targetSectionId,
            targetKind: kind,
            targetUnitId: artifact.id,
            viewMode: defaultViewModeForKind(kind),
            title: artifact.title,
            config: kind === "sheet" ? {range: "A1:E6"} : {},
        });
        refresh();
        showToast({
            ok: true,
            text: t(`"${artifact.title}"을(를) 섹션에 임베드했습니다`, `Embedded "${artifact.title}" into spec`),
        });
    };

    const openEmbedPickerFor = (sectionId: string) => {
        setEmbedPickerSectionId(sectionId);
        setEmbedFilterKind("all");
        const first = allUnits.find(u => u.id !== unit.id && (ARTIFACT_KINDS as string[]).includes(u.kind));
        if (first) {
            setEmbedSelectedUnitId(first.id);
            setEmbedViewMode(defaultViewModeForKind(first.kind as SpecEmbedTargetKind));
        } else {
            setEmbedSelectedUnitId("");
            setEmbedViewMode("summary");
        }
        setEmbedSheetRange("A1:E6");
    };

    const handleConfirmEmbedPicker = () => {
        if (!embedPickerSectionId || !embedSelectedUnitId) return;
        const targetMeta = workspace.getUnitMeta(embedSelectedUnitId);
        if (!targetMeta) return;
        const kind = targetMeta.kind as SpecEmbedTargetKind;
        facade.addEmbed({
            sectionId: embedPickerSectionId,
            targetKind: kind,
            targetUnitId: targetMeta.id,
            viewMode: embedViewMode,
            title: targetMeta.title,
            config: kind === "sheet" ? {range: embedSheetRange.trim() || "A1:E6"} : {},
        });
        setEmbedPickerSectionId(null);
        refresh();
        showToast({
            ok: true,
            text: t(`"${targetMeta.title}" 임베드를 추가했습니다`, `Added embed "${targetMeta.title}"`),
        });
    };

    /* ─────────────── Derived Visual Metadata ─────────────── */

    const scoreTone = readinessTone(lint.readinessScore);
    const statusMeta = SPEC_STATUS_META[spec.header.status];
    const headerPrioMeta = priorityStyle(spec.header.priority);
    const staleSignoffSet = useMemo(() => new Set(lint.staleSignoffIds), [lint.staleSignoffIds]);
    const availableNewRoles = ALL_SIGNOFF_ROLES.filter(r => !spec.signoffs.some(s => s.role === r));
    const approvedRequiredCount = spec.signoffs.filter(
        s => s.required && ((s.status === "approved" && !staleSignoffSet.has(s.signoffId)) || s.status === "waived"),
    ).length;
    const totalRequiredSignoffs = spec.signoffs.filter(s => s.required).length;

    const domainBars: Array<{key: keyof typeof lint.breakdown; ko: string; en: string; max: number}> = [
        {key: "structure", ko: "구조", en: "Structure", max: 25},
        {key: "metrics", ko: "지표", en: "Metrics", max: 20},
        {key: "requirements", ko: "요구사항", en: "Requirements", max: 25},
        {key: "traceability", ko: "추적성", en: "Traceability", max: 15},
        {key: "governance", ko: "거버넌스", en: "Governance", max: 15},
    ];

    const templateLabel = (kind: SpecTemplateKind): string => kind.toUpperCase();

    return (
        <div
            className="spec-stage-root"
            style={{
                flex: 1,
                minHeight: 0,
                display: "flex",
                flexDirection: "column",
                background: "#ffffff",
                color: "#09090b",
                overflow: "hidden",
            }}
        >
            <style>{`
                .spec-btn { transition: background-color 120ms ease, border-color 120ms ease, color 120ms ease; }
                .spec-btn:hover { background: #f4f4f5 !important; border-color: #d4d4d8 !important; }
                .spec-btn-primary { transition: background-color 120ms ease; }
                .spec-btn-primary:hover { background: #27272a !important; }
                .spec-icon-btn { transition: background-color 120ms ease, color 120ms ease; }
                .spec-icon-btn:hover { background: #f4f4f5 !important; color: #09090b !important; }
                .spec-rail-item { transition: background-color 120ms ease, border-color 120ms ease; }
                .spec-rail-item:hover { background: #f4f4f5 !important; }
                .spec-card { transition: border-color 140ms ease; }
                .spec-card:hover { border-color: #d4d4d8 !important; }
                .spec-textarea:focus { border-color: #a1a1aa !important; background: #ffffff !important; }
            `}</style>

            {/* ──────────── 1. Single Slim 42px Sub-Toolbar (NO duplicate title bar) ──────────── */}
            <div
                style={{
                    height: 42,
                    padding: "0 12px",
                    background: "#ffffff",
                    borderBottom: "1px solid #e4e4e7",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 8,
                    flexShrink: 0,
                }}
            >
                {/* Left cluster */}
                <div style={{display: "flex", alignItems: "center", gap: 7, minWidth: 0}}>
                    <button
                        type="button"
                        className="spec-btn"
                        onClick={() => setLeftOpen(v => !v)}
                        title={leftOpen ? t("좌측 패널 숨기기", "Hide left rail") : t("좌측 패널 열기", "Show left rail")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 9px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: leftOpen ? "#f4f4f5" : "#ffffff",
                            color: "#27272a",
                            fontSize: 11.5,
                            fontWeight: 500,
                            cursor: "pointer",
                            flexShrink: 0,
                        }}
                    >
                        {leftOpen ? <PanelLeftClose size={13} /> : <PanelLeftOpen size={13} />}
                        <span>{t("좌측 패널", "Explorer")}</span>
                    </button>

                    <span style={{width: 1, height: 16, background: "#e4e4e7", flexShrink: 0}} />

                    {/* Readiness Score Pill */}
                    <button
                        type="button"
                        onClick={() => {
                            setRightOpen(true);
                            setInspectorTab("readiness");
                        }}
                        title={t("준비도 인스펙터 열기", "Open readiness inspector")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 6,
                            height: 26,
                            padding: "0 9px",
                            borderRadius: 999,
                            border: `1px solid ${scoreTone.border}`,
                            background: scoreTone.bg,
                            color: scoreTone.fg,
                            fontSize: 11.5,
                            fontWeight: 600,
                            fontVariantNumeric: "tabular-nums",
                            cursor: "pointer",
                            flexShrink: 0,
                        }}
                    >
                        <span
                            style={{
                                width: 6,
                                height: 6,
                                borderRadius: 999,
                                background: scoreTone.dot,
                            }}
                        />
                        <span>
                            {lint.readinessScore}% {t("Ready", "Ready")}
                        </span>
                    </button>

                    {/* Template Badge */}
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            height: 24,
                            padding: "0 8px",
                            borderRadius: 5,
                            border: "1px solid #e4e4e7",
                            background: "#fafafa",
                            color: "#27272a",
                            fontFamily: MONO_FONT,
                            fontSize: 10.5,
                            fontWeight: 650,
                            letterSpacing: "0.04em",
                            flexShrink: 0,
                        }}
                    >
                        {templateLabel(spec.header.templateKind)}
                    </span>

                    {/* Inline Transient Status Toast */}
                    {toast && (
                        <div
                            role="status"
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 6,
                                height: 26,
                                padding: "0 9px",
                                borderRadius: 6,
                                border: `1px solid ${toast.ok ? "#a7f3d0" : "#fecaca"}`,
                                background: toast.ok ? "#ecfdf5" : "#fef2f2",
                                color: toast.ok ? "#065f46" : "#991b1b",
                                fontSize: 11.5,
                                fontWeight: 500,
                                maxWidth: 360,
                                overflow: "hidden",
                            }}
                        >
                            <span
                                style={{
                                    width: 5,
                                    height: 5,
                                    borderRadius: 999,
                                    background: toast.ok ? "#10b981" : "#ef4444",
                                    flexShrink: 0,
                                }}
                            />
                            <span style={{overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap"}}>
                                {toast.text}
                            </span>
                            {toast.openKind && toast.openUnitId && onOpenUnit && (
                                <button
                                    type="button"
                                    onClick={() => onOpenUnit(toast.openKind!, toast.openUnitId!)}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 2,
                                        border: "none",
                                        background: "transparent",
                                        color: "#065f46",
                                        fontWeight: 650,
                                        fontSize: 11,
                                        cursor: "pointer",
                                        padding: "0 2px",
                                        textDecoration: "underline",
                                        flexShrink: 0,
                                    }}
                                >
                                    <span>{t("열기", "Open")}</span>
                                    <ArrowUpRight size={10} />
                                </button>
                            )}
                        </div>
                    )}
                </div>

                {/* Right cluster */}
                <div style={{display: "flex", alignItems: "center", gap: 6, flexShrink: 0}}>
                    <button
                        type="button"
                        className="spec-btn"
                        onClick={handleSyncBindings}
                        title={t("문서 내 {{sheet!/nb!}} 실시간 바인딩 동기화", "Sync live {{sheet!/nb!}} data bindings")}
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
                        <RefreshCw size={12} />
                        <span>{t("바인딩 동기화", "Sync Data")}</span>
                    </button>

                    <button
                        type="button"
                        className="spec-btn"
                        onClick={handleSyncToDb}
                        title={t("요구사항을 실행 Database에 양방향 동기화", "Sync requirements bidirectionally to Database")}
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
                            fontWeight: 550,
                            cursor: "pointer",
                        }}
                    >
                        <Database size={12} />
                        <span style={{fontFamily: MONO_FONT, fontSize: 11}}>REQ → DB</span>
                    </button>

                    <button
                        type="button"
                        className="spec-btn-primary"
                        onClick={handleGenerateDeck}
                        title={t("경영진 보고 슬라이드 덱 자동 생성", "Generate executive slide deck from spec")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 10px",
                            borderRadius: 6,
                            border: "1px solid #09090b",
                            background: "#09090b",
                            color: "#ffffff",
                            fontSize: 11.5,
                            fontWeight: 550,
                            cursor: "pointer",
                        }}
                    >
                        <Presentation size={12} />
                        <span>{t("Deck 생성", "Generate Deck")}</span>
                    </button>

                    <button
                        type="button"
                        className="spec-btn"
                        onClick={handleExportMarkdown}
                        title={t("Markdown(.md)으로 내보내기", "Download as Markdown (.md)")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                            height: 28,
                            padding: "0 8px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: "#ffffff",
                            color: "#27272a",
                            fontFamily: MONO_FONT,
                            fontSize: 11,
                            fontWeight: 600,
                            cursor: "pointer",
                        }}
                    >
                        <Download size={11} />
                        <span>MD</span>
                    </button>

                    <span style={{width: 1, height: 16, background: "#e4e4e7"}} />

                    <button
                        type="button"
                        className="spec-btn"
                        onClick={() => setRightOpen(v => !v)}
                        title={rightOpen ? t("우측 인스펙터 숨기기", "Hide inspector") : t("우측 인스펙터 열기", "Show inspector")}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 9px",
                            borderRadius: 6,
                            border: "1px solid #e4e4e7",
                            background: rightOpen ? "#f4f4f5" : "#ffffff",
                            color: "#27272a",
                            fontSize: 11.5,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                    >
                        {rightOpen ? <PanelRightClose size={13} /> : <PanelRightOpen size={13} />}
                        <span>{t("인스펙터", "Inspector")}</span>
                        {lint.staleSignoffIds.length > 0 && (
                            <span
                                style={{
                                    width: 6,
                                    height: 6,
                                    borderRadius: 999,
                                    background: "#f59e0b",
                                }}
                            />
                        )}
                    </button>
                </div>
            </div>

            {/* ──────────── 3-Pane Workspace Body ──────────── */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* ──────────── 2. Left Rail (256px) ──────────── */}
                {leftOpen && (
                    <aside
                        style={{
                            width: 256,
                            flexShrink: 0,
                            background: "#fafafa",
                            borderRight: "1px solid #e4e4e7",
                            display: "flex",
                            flexDirection: "column",
                            overflowY: "auto",
                            padding: "14px 12px 24px",
                            gap: 18,
                        }}
                    >
                        {/* Project Switcher */}
                        <section style={{display: "flex", flexDirection: "column", gap: 8}}>
                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                <span
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 5,
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        letterSpacing: "0.06em",
                                        color: "#71717a",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    <FolderKanban size={11} />
                                    {t("프로젝트", "Project")}
                                </span>
                                <button
                                    type="button"
                                    className="spec-btn"
                                    onClick={() => setNewProjOpen(v => !v)}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 3,
                                        height: 22,
                                        padding: "0 7px",
                                        borderRadius: 5,
                                        border: "1px solid #e4e4e7",
                                        background: newProjOpen ? "#f4f4f5" : "#ffffff",
                                        color: "#27272a",
                                        fontSize: 10.5,
                                        fontWeight: 550,
                                        cursor: "pointer",
                                    }}
                                >
                                    <Plus size={11} />
                                    <span>{t("새 프로젝트", "New")}</span>
                                </button>
                            </div>

                            <SelectPill<string>
                                ariaLabel={t("프로젝트 선택", "Select project")}
                                value={projectFilter}
                                onChange={val => setProjectFilter(val)}
                                options={[
                                    {value: "__all__", label: t("전체 기획서 (All Specs)", "All Specs")},
                                    ...projects.map(p => ({value: p.id, label: `${p.key} · ${p.name}`})),
                                ]}
                                bg="#ffffff"
                                fg="#09090b"
                                border="#e4e4e7"
                                height={30}
                                fontSize={12}
                                fullWidth
                            />

                            {projectFilter !== "__all__" && spec.header.projectId !== projectFilter && (
                                <button
                                    type="button"
                                    className="spec-btn"
                                    onClick={() => {
                                        facade.setHeader({projectId: projectFilter});
                                        refresh();
                                        showToast({
                                            ok: true,
                                            text: t("현재 기획서를 프로젝트에 연결했습니다", "Linked current spec to project"),
                                        });
                                    }}
                                    style={{
                                        height: 24,
                                        borderRadius: 5,
                                        border: "1px dashed #d4d4d8",
                                        background: "#ffffff",
                                        color: "#52525b",
                                        fontSize: 11,
                                        cursor: "pointer",
                                    }}
                                >
                                    {t("현재 기획서를 이 프로젝트에 연결", "Link active spec to this project")}
                                </button>
                            )}

                            {/* Inline New Project Form */}
                            {newProjOpen && (
                                <div
                                    style={{
                                        padding: 10,
                                        borderRadius: 8,
                                        background: "#ffffff",
                                        border: "1px solid #e4e4e7",
                                        display: "flex",
                                        flexDirection: "column",
                                        gap: 7,
                                    }}
                                >
                                    <input
                                        type="text"
                                        value={newProjName}
                                        onChange={e => setNewProjName(e.target.value)}
                                        placeholder={t("프로젝트 이름", "Project name")}
                                        style={{
                                            height: 28,
                                            padding: "0 8px",
                                            borderRadius: 5,
                                            border: "1px solid #e4e4e7",
                                            fontSize: 12,
                                            outline: "none",
                                        }}
                                    />
                                    <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 6}}>
                                        <input
                                            type="text"
                                            value={newProjKey}
                                            onChange={e => setNewProjKey(e.target.value)}
                                            placeholder="PRJ-02"
                                            style={{
                                                height: 26,
                                                padding: "0 7px",
                                                borderRadius: 5,
                                                border: "1px solid #e4e4e7",
                                                fontFamily: MONO_FONT,
                                                fontSize: 11,
                                                outline: "none",
                                            }}
                                        />
                                        <input
                                            type="text"
                                            value={newProjRelease}
                                            onChange={e => setNewProjRelease(e.target.value)}
                                            placeholder={t("릴리즈 (예: Q4)", "Release (Q4)")}
                                            style={{
                                                height: 26,
                                                padding: "0 7px",
                                                borderRadius: 5,
                                                border: "1px solid #e4e4e7",
                                                fontSize: 11,
                                                outline: "none",
                                            }}
                                        />
                                    </div>
                                    <input
                                        type="text"
                                        value={newProjOwner}
                                        onChange={e => setNewProjOwner(e.target.value)}
                                        placeholder={t("담당자 (Owner)", "Owner")}
                                        style={{
                                            height: 26,
                                            padding: "0 8px",
                                            borderRadius: 5,
                                            border: "1px solid #e4e4e7",
                                            fontSize: 11.5,
                                            outline: "none",
                                        }}
                                    />
                                    <div style={{display: "flex", justifyContent: "flex-end", gap: 5}}>
                                        <button
                                            type="button"
                                            className="spec-btn"
                                            onClick={() => setNewProjOpen(false)}
                                            style={{
                                                height: 25,
                                                padding: "0 8px",
                                                borderRadius: 5,
                                                border: "1px solid #e4e4e7",
                                                background: "#ffffff",
                                                color: "#52525b",
                                                fontSize: 11,
                                                cursor: "pointer",
                                            }}
                                        >
                                            {t("취소", "Cancel")}
                                        </button>
                                        <button
                                            type="button"
                                            className="spec-btn-primary"
                                            onClick={handleCreateProject}
                                            disabled={!newProjName.trim()}
                                            style={{
                                                height: 25,
                                                padding: "0 9px",
                                                borderRadius: 5,
                                                border: "1px solid #09090b",
                                                background: newProjName.trim() ? "#09090b" : "#a1a1aa",
                                                color: "#ffffff",
                                                fontSize: 11,
                                                fontWeight: 550,
                                                cursor: newProjName.trim() ? "pointer" : "not-allowed",
                                            }}
                                        >
                                            {t("생성", "Create")}
                                        </button>
                                    </div>
                                </div>
                            )}
                        </section>

                        {/* Project Specs List */}
                        <section style={{display: "flex", flexDirection: "column", gap: 7}}>
                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                <span
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 5,
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        letterSpacing: "0.06em",
                                        color: "#71717a",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    {t("기획서 목록", "Specs")}
                                    <span style={{fontFamily: MONO_FONT, color: "#a1a1aa"}}>{specUnits.length}</span>
                                </span>
                                <button
                                    type="button"
                                    className="spec-btn"
                                    onClick={() => setNewSpecOpen(v => !v)}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 3,
                                        height: 22,
                                        padding: "0 7px",
                                        borderRadius: 5,
                                        border: "1px solid #e4e4e7",
                                        background: newSpecOpen ? "#f4f4f5" : "#ffffff",
                                        color: "#27272a",
                                        fontSize: 10.5,
                                        fontWeight: 550,
                                        cursor: "pointer",
                                    }}
                                >
                                    <Plus size={11} />
                                    <span>{t("템플릿으로 기획서", "New Spec")}</span>
                                </button>
                            </div>

                            {/* Inline Template Spec Creator */}
                            {newSpecOpen && (
                                <div
                                    style={{
                                        padding: 10,
                                        borderRadius: 8,
                                        background: "#ffffff",
                                        border: "1px solid #e4e4e7",
                                        display: "flex",
                                        flexDirection: "column",
                                        gap: 7,
                                    }}
                                >
                                    <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 5}}>
                                        {STANDARD_TEMPLATES.map(tk => {
                                            const selected = newSpecTemplate === tk;
                                            return (
                                                <button
                                                    key={tk}
                                                    type="button"
                                                    onClick={() => setNewSpecTemplate(tk)}
                                                    style={{
                                                        padding: "6px 7px",
                                                        borderRadius: 6,
                                                        border: `1px solid ${selected ? "#09090b" : "#e4e4e7"}`,
                                                        background: selected ? "#09090b" : "#fafafa",
                                                        color: selected ? "#ffffff" : "#27272a",
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 10.5,
                                                        fontWeight: 650,
                                                        cursor: "pointer",
                                                        textAlign: "left",
                                                    }}
                                                >
                                                    {tk.toUpperCase()}
                                                </button>
                                            );
                                        })}
                                    </div>
                                    <div style={{fontSize: 11, color: "#71717a", lineHeight: 1.45}}>
                                        {locale === "en"
                                            ? SPEC_TEMPLATES[newSpecTemplate].nameEn
                                            : SPEC_TEMPLATES[newSpecTemplate].nameKo}
                                    </div>
                                    <input
                                        type="text"
                                        value={newSpecTitle}
                                        onChange={e => setNewSpecTitle(e.target.value)}
                                        placeholder={t("기획서 제목 입력...", "Spec title...")}
                                        onKeyDown={e => {
                                            if (e.key === "Enter") handleCreateSpecFromTemplate();
                                        }}
                                        style={{
                                            height: 28,
                                            padding: "0 8px",
                                            borderRadius: 5,
                                            border: "1px solid #e4e4e7",
                                            fontSize: 12,
                                            outline: "none",
                                        }}
                                    />
                                    <div style={{display: "flex", justifyContent: "flex-end", gap: 5}}>
                                        <button
                                            type="button"
                                            className="spec-btn"
                                            onClick={() => setNewSpecOpen(false)}
                                            style={{
                                                height: 25,
                                                padding: "0 8px",
                                                borderRadius: 5,
                                                border: "1px solid #e4e4e7",
                                                background: "#ffffff",
                                                color: "#52525b",
                                                fontSize: 11,
                                                cursor: "pointer",
                                            }}
                                        >
                                            {t("취소", "Cancel")}
                                        </button>
                                        <button
                                            type="button"
                                            className="spec-btn-primary"
                                            onClick={handleCreateSpecFromTemplate}
                                            style={{
                                                height: 25,
                                                padding: "0 9px",
                                                borderRadius: 5,
                                                border: "1px solid #09090b",
                                                background: "#09090b",
                                                color: "#ffffff",
                                                fontSize: 11,
                                                fontWeight: 550,
                                                cursor: "pointer",
                                            }}
                                        >
                                            {t("생성 및 열기", "Create")}
                                        </button>
                                    </div>
                                </div>
                            )}

                            <div style={{display: "flex", flexDirection: "column", gap: 3}}>
                                {specUnits.map(({meta, info}) => {
                                    const active = meta.id === unit.id;
                                    const st = SPEC_STATUS_META[info.status];
                                    return (
                                        <button
                                            key={meta.id}
                                            type="button"
                                            className="spec-rail-item"
                                            onClick={() => onOpenUnit?.("spec", meta.id)}
                                            style={{
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 3,
                                                padding: "7px 9px",
                                                borderRadius: 7,
                                                border: `1px solid ${active ? "#e4e4e7" : "transparent"}`,
                                                background: active ? "#ffffff" : "transparent",
                                                textAlign: "left",
                                                cursor: "pointer",
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6}}>
                                                <span
                                                    style={{
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 10,
                                                        fontWeight: 600,
                                                        color: active ? "#09090b" : "#71717a",
                                                    }}
                                                >
                                                    {info.specKey}
                                                </span>
                                                <span
                                                    title={t(st.ko, st.en)}
                                                    style={{
                                                        width: 6,
                                                        height: 6,
                                                        borderRadius: 999,
                                                        background: st.dot,
                                                        flexShrink: 0,
                                                    }}
                                                />
                                            </div>
                                            <span
                                                style={{
                                                    fontSize: 12,
                                                    fontWeight: active ? 600 : 500,
                                                    color: active ? "#09090b" : "#3f3f46",
                                                    overflow: "hidden",
                                                    textOverflow: "ellipsis",
                                                    whiteSpace: "nowrap",
                                                }}
                                            >
                                                {info.title}
                                            </span>
                                        </button>
                                    );
                                })}
                                {specUnits.length === 0 && (
                                    <div style={{fontSize: 11.5, color: "#a1a1aa", padding: "6px 4px"}}>
                                        {t("이 프로젝트에 속한 기획서가 없습니다.", "No specs in this project.")}
                                    </div>
                                )}
                            </div>
                        </section>

                        {/* Linked Workspace Artifacts (All 6 Apps) */}
                        <section style={{display: "flex", flexDirection: "column", gap: 7}}>
                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                <span
                                    style={{
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        letterSpacing: "0.06em",
                                        color: "#71717a",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    {t("워크스페이스 자산 (6앱)", "Workspace Artifacts")}
                                </span>
                                <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "#a1a1aa"}}>
                                    {companionArtifacts.length}
                                </span>
                            </div>

                            <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                {companionArtifacts.map(art => {
                                    const km = kindMeta(art.kind);
                                    const alreadyEmbedded = spec.embeds.some(e => e.targetUnitId === art.id);
                                    return (
                                        <div
                                            key={art.id}
                                            className="spec-rail-item"
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 6,
                                                padding: "5px 7px",
                                                borderRadius: 6,
                                                border: "1px solid transparent",
                                            }}
                                        >
                                            <button
                                                type="button"
                                                onClick={() => onOpenUnit?.(art.kind, art.id)}
                                                style={{
                                                    display: "flex",
                                                    alignItems: "center",
                                                    gap: 7,
                                                    minWidth: 0,
                                                    flex: 1,
                                                    border: "none",
                                                    background: "transparent",
                                                    padding: 0,
                                                    textAlign: "left",
                                                    cursor: onOpenUnit ? "pointer" : "default",
                                                }}
                                            >
                                                <KindIcon kind={art.kind} size={13} color={km.dot} />
                                                <div style={{minWidth: 0, flex: 1}}>
                                                    <div
                                                        style={{
                                                            fontSize: 11.5,
                                                            fontWeight: 500,
                                                            color: "#18181b",
                                                            overflow: "hidden",
                                                            textOverflow: "ellipsis",
                                                            whiteSpace: "nowrap",
                                                        }}
                                                    >
                                                        {art.title}
                                                    </div>
                                                    <div
                                                        style={{
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 9.5,
                                                            color: "#a1a1aa",
                                                            overflow: "hidden",
                                                            textOverflow: "ellipsis",
                                                            whiteSpace: "nowrap",
                                                        }}
                                                    >
                                                        {km.short} · {art.id}
                                                    </div>
                                                </div>
                                            </button>

                                            <button
                                                type="button"
                                                className="spec-btn"
                                                onClick={() => handleQuickEmbedArtifact(art)}
                                                title={t("현재 섹션에 라이브 임베드", "Embed live card into spec")}
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 2,
                                                    height: 21,
                                                    padding: "0 6px",
                                                    borderRadius: 5,
                                                    border: `1px solid ${alreadyEmbedded ? "#d4d4d8" : "#e4e4e7"}`,
                                                    background: "#ffffff",
                                                    color: alreadyEmbedded ? "#71717a" : "#27272a",
                                                    fontSize: 10,
                                                    fontWeight: 550,
                                                    cursor: "pointer",
                                                    flexShrink: 0,
                                                }}
                                            >
                                                <Plus size={10} />
                                                <span>{t("임베드", "Embed")}</span>
                                            </button>
                                        </div>
                                    );
                                })}
                                {companionArtifacts.length === 0 && (
                                    <div style={{fontSize: 11.5, color: "#a1a1aa", padding: "4px"}}>
                                        {t("연결 가능한 시트/DB/노트북/슬라이드/보드/폼이 없습니다.", "No companion units in workspace.")}
                                    </div>
                                )}
                            </div>
                        </section>
                    </aside>
                )}

                {/* ──────────── 3. Center Editorial Spec Canvas ──────────── */}
                <main
                    style={{
                        flex: 1,
                        minWidth: 0,
                        overflowY: "auto",
                        background: "#ffffff",
                    }}
                >
                    <div
                        style={{
                            maxWidth: 840,
                            margin: "0 auto",
                            padding: "28px 32px 88px",
                            display: "flex",
                            flexDirection: "column",
                            gap: 24,
                        }}
                    >
                        {/* Borderless Editorial Metadata Header */}
                        <header style={{display: "flex", flexDirection: "column", gap: 10}}>
                            {/* Top Metadata Pills Row */}
                            <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                <input
                                    type="text"
                                    aria-label={t("기획서 키", "Spec key")}
                                    value={spec.header.specKey}
                                    onChange={e => {
                                        facade.setHeader({specKey: e.target.value});
                                        refresh();
                                    }}
                                    style={{
                                        width: Math.max(76, spec.header.specKey.length * 8 + 18),
                                        height: 24,
                                        padding: "0 8px",
                                        borderRadius: 6,
                                        border: "1px solid #e4e4e7",
                                        background: "#f4f4f5",
                                        color: "#09090b",
                                        fontFamily: MONO_FONT,
                                        fontSize: 11,
                                        fontWeight: 650,
                                        outline: "none",
                                    }}
                                />

                                <SelectPill<SpecStatus>
                                    ariaLabel={t("기획서 상태", "Spec status")}
                                    value={spec.header.status}
                                    onChange={status => {
                                        facade.setHeader({status});
                                        refresh();
                                    }}
                                    options={(Object.keys(SPEC_STATUS_META) as SpecStatus[]).map(k => ({
                                        value: k,
                                        label: t(SPEC_STATUS_META[k].ko, SPEC_STATUS_META[k].en),
                                    }))}
                                    dotColor={statusMeta.dot}
                                    bg={statusMeta.bg}
                                    fg={statusMeta.fg}
                                    border={statusMeta.border}
                                />

                                <SelectPill<SpecPriority>
                                    ariaLabel={t("우선순위", "Priority")}
                                    value={spec.header.priority}
                                    onChange={priority => {
                                        facade.setHeader({priority});
                                        refresh();
                                    }}
                                    options={[
                                        {value: "P0", label: "P0"},
                                        {value: "P1", label: "P1"},
                                        {value: "P2", label: "P2"},
                                        {value: "P3", label: "P3"},
                                    ]}
                                    bg={headerPrioMeta.bg}
                                    fg={headerPrioMeta.fg}
                                    border={headerPrioMeta.border}
                                    mono
                                />

                                {/* Inline Owner Pill */}
                                <div
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 5,
                                        height: 24,
                                        padding: "0 8px",
                                        borderRadius: 6,
                                        border: "1px solid #e4e4e7",
                                        background: "#ffffff",
                                    }}
                                >
                                    <User size={11} color="#71717a" />
                                    <input
                                        type="text"
                                        aria-label={t("담당자", "Owner")}
                                        value={spec.header.owner}
                                        onChange={e => {
                                            facade.setHeader({owner: e.target.value});
                                            refresh();
                                        }}
                                        placeholder={t("담당자 입력", "Owner")}
                                        style={{
                                            width: Math.max(76, spec.header.owner.length * 8 + 10),
                                            maxWidth: 160,
                                            border: "none",
                                            outline: "none",
                                            background: "transparent",
                                            fontSize: 11.5,
                                            color: "#27272a",
                                        }}
                                    />
                                </div>

                                {/* Inline Target Release Pill */}
                                <div
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 5,
                                        height: 24,
                                        padding: "0 8px",
                                        borderRadius: 6,
                                        border: "1px solid #e4e4e7",
                                        background: "#ffffff",
                                    }}
                                >
                                    <Calendar size={11} color="#71717a" />
                                    <input
                                        type="text"
                                        aria-label={t("목표 릴리즈", "Target Release")}
                                        value={spec.header.targetRelease}
                                        onChange={e => {
                                            facade.setHeader({targetRelease: e.target.value});
                                            refresh();
                                        }}
                                        placeholder={t("목표 릴리즈", "Target release")}
                                        style={{
                                            width: Math.max(84, spec.header.targetRelease.length * 7.5 + 10),
                                            maxWidth: 160,
                                            border: "none",
                                            outline: "none",
                                            background: "transparent",
                                            fontFamily: MONO_FONT,
                                            fontSize: 11,
                                            color: "#27272a",
                                        }}
                                    />
                                </div>

                                {activeProject && (
                                    <span
                                        style={{
                                            display: "inline-flex",
                                            alignItems: "center",
                                            gap: 4,
                                            height: 24,
                                            padding: "0 8px",
                                            borderRadius: 6,
                                            background: "#fafafa",
                                            border: "1px solid #e4e4e7",
                                            fontFamily: MONO_FONT,
                                            fontSize: 10.5,
                                            color: "#52525b",
                                        }}
                                    >
                                        <FolderKanban size={10} />
                                        {activeProject.key}
                                    </span>
                                )}
                            </div>

                            {/* Borderless Title Input */}
                            <input
                                type="text"
                                value={spec.header.title}
                                onChange={e => {
                                    facade.setHeader({title: e.target.value});
                                    refresh();
                                }}
                                placeholder={t("기획서 제목을 입력하세요", "Untitled specification")}
                                style={{
                                    width: "100%",
                                    border: "none",
                                    outline: "none",
                                    background: "transparent",
                                    fontSize: 26,
                                    fontWeight: 700,
                                    letterSpacing: "-0.025em",
                                    lineHeight: 1.25,
                                    color: "#09090b",
                                    padding: "2px 0",
                                }}
                            />

                            {/* Clean Summary Input */}
                            <AutoTextarea
                                value={spec.header.summary}
                                onChange={summary => {
                                    facade.setHeader({summary});
                                    refresh();
                                }}
                                placeholder={t(
                                    "한두 문장으로 이 기획서의 핵심 목표와 기대 효과를 요약하세요...",
                                    "Summarize the goal and expected impact in 1-2 crisp sentences...",
                                )}
                                minRows={1}
                                style={{
                                    border: "none",
                                    outline: "none",
                                    background: "transparent",
                                    fontSize: 13.5,
                                    lineHeight: 1.6,
                                    color: "#71717a",
                                    padding: 0,
                                }}
                            />
                        </header>

                        <div style={{height: 1, background: "#e4e4e7"}} />

                        {/* Template-Guided Sections */}
                        <div style={{display: "flex", flexDirection: "column", gap: 22}}>
                            {spec.sections.map((sec, idx) => {
                                const secReqs = sectionChildren.reqsBySec[sec.sectionId] ?? [];
                                const secEmbeds = sectionChildren.embedsBySec[sec.sectionId] ?? [];
                                const secDecisions = sectionChildren.decisionsBySec[sec.sectionId] ?? [];
                                const isFilled = sec.body.trim().length > 0;
                                const bindings = extractBindingTokens(sec.body);
                                const isSelected = activeSectionId === sec.sectionId;

                                return (
                                    <section
                                        key={sec.sectionId}
                                        onClick={() => setActiveSectionId(sec.sectionId)}
                                        style={{
                                            display: "flex",
                                            flexDirection: "column",
                                            gap: 11,
                                            paddingBottom: 20,
                                            borderBottom: "1px solid #f4f4f5",
                                        }}
                                    >
                                        {/* Section Header Row */}
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                                flexWrap: "wrap",
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 7, minWidth: 0, flex: 1}}>
                                                <button
                                                    type="button"
                                                    className="spec-icon-btn"
                                                    onClick={e => {
                                                        e.stopPropagation();
                                                        facade.upsertSection({
                                                            sectionId: sec.sectionId,
                                                            collapsed: !sec.collapsed,
                                                        });
                                                        refresh();
                                                    }}
                                                    aria-label={sec.collapsed ? t("섹션 펼치기", "Expand") : t("섹션 접기", "Collapse")}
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
                                                    {sec.collapsed ? <ChevronRight size={14} /> : <ChevronDown size={14} />}
                                                </button>

                                                <span
                                                    style={{
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 11,
                                                        fontWeight: 650,
                                                        color: isSelected ? "#09090b" : "#71717a",
                                                        background: "#f4f4f5",
                                                        borderRadius: 4,
                                                        padding: "2px 6px",
                                                        flexShrink: 0,
                                                    }}
                                                >
                                                    {String(idx + 1).padStart(2, "0")}
                                                </span>

                                                <input
                                                    type="text"
                                                    value={sec.title}
                                                    onChange={e => {
                                                        facade.upsertSection({
                                                            sectionId: sec.sectionId,
                                                            title: e.target.value,
                                                        });
                                                        refresh();
                                                    }}
                                                    style={{
                                                        flex: 1,
                                                        minWidth: 160,
                                                        border: "none",
                                                        outline: "none",
                                                        background: "transparent",
                                                        fontSize: 15.5,
                                                        fontWeight: 650,
                                                        letterSpacing: "-0.015em",
                                                        color: "#09090b",
                                                        padding: "2px 0",
                                                    }}
                                                />

                                                {sec.required ? (
                                                    <span
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 4,
                                                            height: 20,
                                                            padding: "0 7px",
                                                            borderRadius: 999,
                                                            fontSize: 10.5,
                                                            fontWeight: 550,
                                                            background: isFilled ? "#ecfdf5" : "#fffbeb",
                                                            color: isFilled ? "#065f46" : "#92400e",
                                                            border: `1px solid ${isFilled ? "#a7f3d0" : "#fde68a"}`,
                                                            flexShrink: 0,
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                width: 5,
                                                                height: 5,
                                                                borderRadius: 999,
                                                                background: isFilled ? "#10b981" : "#f59e0b",
                                                            }}
                                                        />
                                                        {isFilled
                                                            ? t("필수 · 완료", "Required · Done")
                                                            : t("필수 · 작성 필요", "Required · Empty")}
                                                    </span>
                                                ) : (
                                                    <span
                                                        style={{
                                                            height: 20,
                                                            padding: "0 7px",
                                                            borderRadius: 999,
                                                            fontSize: 10.5,
                                                            color: "#71717a",
                                                            background: "#f4f4f5",
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            flexShrink: 0,
                                                        }}
                                                    >
                                                        {t("선택", "Optional")}
                                                    </span>
                                                )}
                                            </div>

                                            {/* Quick Add Buttons */}
                                            <div style={{display: "flex", alignItems: "center", gap: 4, flexShrink: 0}}>
                                                <button
                                                    type="button"
                                                    className="spec-btn"
                                                    onClick={e => {
                                                        e.stopPropagation();
                                                        facade.upsertRequirement({
                                                            sectionId: sec.sectionId,
                                                            title: t("새 요구사항", "New Requirement"),
                                                            priority: "P1",
                                                            status: "draft",
                                                            owner: spec.header.owner,
                                                        });
                                                        refresh();
                                                    }}
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 3,
                                                        height: 24,
                                                        padding: "0 7px",
                                                        borderRadius: 5,
                                                        border: "1px solid #e4e4e7",
                                                        background: "#ffffff",
                                                        color: "#27272a",
                                                        fontSize: 11,
                                                        fontWeight: 500,
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    <Plus size={11} />
                                                    <span>REQ</span>
                                                </button>
                                                <button
                                                    type="button"
                                                    className="spec-btn"
                                                    onClick={e => {
                                                        e.stopPropagation();
                                                        openEmbedPickerFor(sec.sectionId);
                                                    }}
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 3,
                                                        height: 24,
                                                        padding: "0 7px",
                                                        borderRadius: 5,
                                                        border: "1px solid #e4e4e7",
                                                        background: "#ffffff",
                                                        color: "#27272a",
                                                        fontSize: 11,
                                                        fontWeight: 500,
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    <Plus size={11} />
                                                    <span>{t("요소 임베드", "Embed")}</span>
                                                </button>
                                                <button
                                                    type="button"
                                                    className="spec-btn"
                                                    onClick={e => {
                                                        e.stopPropagation();
                                                        facade.upsertDecision({
                                                            sectionId: sec.sectionId,
                                                            title: t("새 의사결정 항목", "New Architecture Decision"),
                                                            status: "proposed",
                                                            owner: spec.header.owner,
                                                        });
                                                        refresh();
                                                    }}
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 3,
                                                        height: 24,
                                                        padding: "0 7px",
                                                        borderRadius: 5,
                                                        border: "1px solid #e4e4e7",
                                                        background: "#ffffff",
                                                        color: "#27272a",
                                                        fontSize: 11,
                                                        fontWeight: 500,
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    <Plus size={11} />
                                                    <span>{t("의사결정", "Decision")}</span>
                                                </button>
                                                {!sec.required && spec.sections.length > 1 && (
                                                    <button
                                                        type="button"
                                                        className="spec-icon-btn"
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            facade.removeSection(sec.sectionId);
                                                            refresh();
                                                        }}
                                                        title={t("섹션 삭제", "Delete section")}
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            justifyContent: "center",
                                                            width: 24,
                                                            height: 24,
                                                            borderRadius: 5,
                                                            border: "none",
                                                            background: "transparent",
                                                            color: "#a1a1aa",
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        <Trash2 size={12} />
                                                    </button>
                                                )}
                                            </div>
                                        </div>

                                        {/* Section Content */}
                                        {!sec.collapsed && (
                                            <div style={{paddingLeft: 29, display: "flex", flexDirection: "column", gap: 12}}>
                                                <AutoTextarea
                                                    className="spec-textarea"
                                                    value={sec.body}
                                                    onFocus={() => setActiveSectionId(sec.sectionId)}
                                                    onChange={body => {
                                                        facade.upsertSection({sectionId: sec.sectionId, body});
                                                        refresh();
                                                    }}
                                                    placeholder={
                                                        sec.guidance ||
                                                        t("이 섹션의 핵심 내용을 작성하세요...", "Write section narrative...")
                                                    }
                                                    minRows={2}
                                                    style={{
                                                        border: "1px solid transparent",
                                                        borderRadius: 7,
                                                        background: isFilled ? "transparent" : "#fafafa",
                                                        padding: isFilled ? "4px 6px" : "10px 12px",
                                                        fontSize: 13.5,
                                                        lineHeight: 1.68,
                                                        color: "#27272a",
                                                        outline: "none",
                                                    }}
                                                />

                                                {/* Live Resolved Binding Preview Chips */}
                                                {bindings.length > 0 && (
                                                    <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                                        {bindings.map(b => {
                                                            const resolved = resolveSheetBinding(
                                                                workspace,
                                                                b.unitId,
                                                                b.ref,
                                                                b.format,
                                                            );
                                                            const isStale =
                                                                !resolved.error &&
                                                                (!b.cached || b.cached !== resolved.value);
                                                            const srcMeta = workspace.getUnitMeta(b.unitId);
                                                            return (
                                                                <button
                                                                    key={`${b.unitId}!${b.ref}`}
                                                                    type="button"
                                                                    onClick={() => {
                                                                        if (srcMeta && onOpenUnit) {
                                                                            onOpenUnit(srcMeta.kind, srcMeta.id);
                                                                        }
                                                                    }}
                                                                    title={
                                                                        resolved.error ??
                                                                        t("클릭하여 원본 유닛 열기", "Click to open source unit")
                                                                    }
                                                                    style={{
                                                                        display: "inline-flex",
                                                                        alignItems: "center",
                                                                        gap: 6,
                                                                        height: 24,
                                                                        padding: "0 8px",
                                                                        borderRadius: 6,
                                                                        border: `1px solid ${
                                                                            resolved.error
                                                                                ? "#fecaca"
                                                                                : isStale
                                                                                  ? "#fde68a"
                                                                                  : "#a7f3d0"
                                                                        }`,
                                                                        background: resolved.error
                                                                            ? "#fef2f2"
                                                                            : isStale
                                                                              ? "#fffbeb"
                                                                              : "#ecfdf5",
                                                                        color: "#18181b",
                                                                        fontFamily: MONO_FONT,
                                                                        fontSize: 11,
                                                                        cursor: srcMeta && onOpenUnit ? "pointer" : "default",
                                                                    }}
                                                                >
                                                                    <Sparkles
                                                                        size={10}
                                                                        color={
                                                                            resolved.error
                                                                                ? "#dc2626"
                                                                                : isStale
                                                                                  ? "#d97706"
                                                                                  : "#059669"
                                                                        }
                                                                    />
                                                                    <span style={{color: "#52525b"}}>
                                                                        {b.unitId}!{b.ref}
                                                                    </span>
                                                                    <span style={{color: "#a1a1aa"}}>→</span>
                                                                    <strong
                                                                        style={{
                                                                            fontWeight: 650,
                                                                            color: resolved.error ? "#991b1b" : "#065f46",
                                                                        }}
                                                                    >
                                                                        {resolved.value}
                                                                    </strong>
                                                                </button>
                                                            );
                                                        })}
                                                    </div>
                                                )}

                                                {/* Inline 6-App Live Embeds */}
                                                {secEmbeds.length > 0 && (
                                                    <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                                                        {secEmbeds.map(emb => (
                                                            <LiveEmbedCard
                                                                key={emb.embedId}
                                                                workspace={workspace}
                                                                embed={emb}
                                                                onOpenUnit={onOpenUnit}
                                                                onRerunNotebook={handleRerunNotebook}
                                                                onRemove={() => {
                                                                    facade.removeEmbed(emb.embedId);
                                                                    refresh();
                                                                }}
                                                                t={t}
                                                            />
                                                        ))}
                                                    </div>
                                                )}

                                                {/* Inline Requirement Cards */}
                                                {secReqs.length > 0 && (
                                                    <div style={{display: "flex", flexDirection: "column", gap: 9}}>
                                                        {secReqs.map(req => (
                                                            <RequirementCard
                                                                key={req.reqId}
                                                                workspace={workspace}
                                                                req={req}
                                                                onOpenUnit={onOpenUnit}
                                                                onSyncToDb={handleSyncToDb}
                                                                onUpdate={patch => {
                                                                    facade.upsertRequirement({reqId: req.reqId, ...patch});
                                                                    refresh();
                                                                }}
                                                                onDelete={() => {
                                                                    facade.removeRequirement(req.reqId);
                                                                    refresh();
                                                                }}
                                                                t={t}
                                                            />
                                                        ))}
                                                    </div>
                                                )}

                                                {/* Inline Decision Log Cards (ADR) */}
                                                {secDecisions.length > 0 && (
                                                    <div style={{display: "flex", flexDirection: "column", gap: 9}}>
                                                        {secDecisions.map(dec => (
                                                            <DecisionCard
                                                                key={dec.decisionId}
                                                                decision={dec}
                                                                onUpdate={patch => {
                                                                    facade.upsertDecision({
                                                                        decisionId: dec.decisionId,
                                                                        ...patch,
                                                                    });
                                                                    refresh();
                                                                }}
                                                                onDelete={() => {
                                                                    facade.removeDecision(dec.decisionId);
                                                                    refresh();
                                                                }}
                                                                t={t}
                                                            />
                                                        ))}
                                                    </div>
                                                )}
                                            </div>
                                        )}
                                    </section>
                                );
                            })}
                        </div>

                        {/* Bottom Add Section Dashed Pill Button */}
                        <div>
                            <button
                                type="button"
                                className="spec-btn"
                                onClick={() => {
                                    const created = facade.upsertSection({
                                        title: t(
                                            `${spec.sections.length + 1}. 새 섹션`,
                                            `${spec.sections.length + 1}. New Section`,
                                        ),
                                        required: false,
                                        order: spec.sections.length,
                                    });
                                    setActiveSectionId(created.sectionId);
                                    refresh();
                                }}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 6,
                                    height: 34,
                                    padding: "0 14px",
                                    borderRadius: 999,
                                    border: "1px dashed #d4d4d8",
                                    background: "#ffffff",
                                    color: "#52525b",
                                    fontSize: 12,
                                    fontWeight: 550,
                                    cursor: "pointer",
                                }}
                            >
                                <Plus size={13} />
                                <span>{t("새 섹션 추가", "Add Section")}</span>
                            </button>
                        </div>
                    </div>
                </main>

                {/* ──────────── 4. Right Rail (312px, 3 Tabs) ──────────── */}
                {rightOpen && (
                    <aside
                        style={{
                            width: 312,
                            flexShrink: 0,
                            background: "#fafafa",
                            borderLeft: "1px solid #e4e4e7",
                            display: "flex",
                            flexDirection: "column",
                            minHeight: 0,
                        }}
                    >
                        {/* 3-Tab Switcher */}
                        <div
                            style={{
                                display: "grid",
                                gridTemplateColumns: "1fr 1fr 1fr",
                                background: "#ffffff",
                                borderBottom: "1px solid #e4e4e7",
                                padding: "6px 8px",
                                gap: 4,
                                flexShrink: 0,
                            }}
                        >
                            {(
                                [
                                    {id: "readiness" as const, ko: "완성도", en: "Readiness"},
                                    {id: "trace" as const, ko: "추적성", en: "Trace"},
                                    {id: "signoff" as const, ko: "승인", en: "Sign-off"},
                                ] as const
                            ).map(tab => {
                                const active = inspectorTab === tab.id;
                                return (
                                    <button
                                        key={tab.id}
                                        type="button"
                                        onClick={() => setInspectorTab(tab.id)}
                                        style={{
                                            display: "inline-flex",
                                            alignItems: "center",
                                            justifyContent: "center",
                                            gap: 5,
                                            height: 28,
                                            borderRadius: 6,
                                            border: `1px solid ${active ? "#e4e4e7" : "transparent"}`,
                                            background: active ? "#f4f4f5" : "transparent",
                                            color: active ? "#09090b" : "#71717a",
                                            fontSize: 11.5,
                                            fontWeight: active ? 600 : 500,
                                            cursor: "pointer",
                                        }}
                                    >
                                        <span>{t(tab.ko, tab.en)}</span>
                                        {tab.id === "signoff" && lint.staleSignoffIds.length > 0 && (
                                            <span
                                                style={{
                                                    width: 6,
                                                    height: 6,
                                                    borderRadius: 999,
                                                    background: "#f59e0b",
                                                }}
                                            />
                                        )}
                                    </button>
                                );
                            })}
                        </div>

                        {/* Tab Content */}
                        <div
                            style={{
                                flex: 1,
                                overflowY: "auto",
                                padding: "14px 12px 24px",
                                display: "flex",
                                flexDirection: "column",
                                gap: 14,
                            }}
                        >
                            {/* ─── TAB 1: Readiness ─── */}
                            {inspectorTab === "readiness" && (
                                <>
                                    <div
                                        style={{
                                            padding: 14,
                                            borderRadius: 10,
                                            background: "#ffffff",
                                            border: "1px solid #e4e4e7",
                                            display: "flex",
                                            flexDirection: "column",
                                            gap: 12,
                                        }}
                                    >
                                        <div style={{display: "flex", alignItems: "baseline", justifyContent: "space-between"}}>
                                            <div style={{display: "flex", alignItems: "baseline", gap: 6}}>
                                                <span
                                                    style={{
                                                        fontSize: 30,
                                                        fontWeight: 750,
                                                        letterSpacing: "-0.03em",
                                                        fontVariantNumeric: "tabular-nums",
                                                        color: "#09090b",
                                                        lineHeight: 1,
                                                    }}
                                                >
                                                    {lint.readinessScore}%
                                                </span>
                                                <span style={{fontSize: 11.5, fontWeight: 550, color: "#71717a"}}>
                                                    {t("Readiness", "Readiness")}
                                                </span>
                                            </div>
                                            <div style={{display: "flex", alignItems: "center", gap: 6, fontFamily: MONO_FONT, fontSize: 10.5}}>
                                                {lint.errorCount > 0 && (
                                                    <span style={{color: "#dc2626", fontWeight: 600}}>
                                                        {lint.errorCount} ERR
                                                    </span>
                                                )}
                                                {lint.warningCount > 0 && (
                                                    <span style={{color: "#d97706", fontWeight: 600}}>
                                                        {lint.warningCount} WARN
                                                    </span>
                                                )}
                                                {lint.errorCount === 0 && lint.warningCount === 0 && (
                                                    <span style={{color: "#059669", fontWeight: 600}}>OK</span>
                                                )}
                                            </div>
                                        </div>

                                        {/* Main #09090b Progress Bar */}
                                        <div style={{height: 6, borderRadius: 999, background: "#f4f4f5", overflow: "hidden"}}>
                                            <div
                                                style={{
                                                    width: `${lint.readinessScore}%`,
                                                    height: "100%",
                                                    background: "#09090b",
                                                    transition: "width 200ms ease",
                                                }}
                                            />
                                        </div>

                                        {/* 5 Domain Breakdown Bars */}
                                        <div style={{display: "flex", flexDirection: "column", gap: 7, paddingTop: 2}}>
                                            {domainBars.map(d => {
                                                const val = lint.breakdown[d.key];
                                                const pct = Math.round((val / d.max) * 100);
                                                return (
                                                    <div key={d.key} style={{display: "flex", flexDirection: "column", gap: 3}}>
                                                        <div
                                                            style={{
                                                                display: "flex",
                                                                alignItems: "center",
                                                                justifyContent: "space-between",
                                                                fontSize: 11,
                                                            }}
                                                        >
                                                            <span style={{color: "#3f3f46", fontWeight: 500}}>
                                                                {t(d.ko, d.en)}
                                                            </span>
                                                            <span
                                                                style={{
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 10.5,
                                                                    color: "#71717a",
                                                                    fontVariantNumeric: "tabular-nums",
                                                                }}
                                                            >
                                                                {val} / {d.max}
                                                            </span>
                                                        </div>
                                                        <div
                                                            style={{
                                                                height: 4,
                                                                borderRadius: 999,
                                                                background: "#f4f4f5",
                                                                overflow: "hidden",
                                                            }}
                                                        >
                                                            <div
                                                                style={{
                                                                    width: `${pct}%`,
                                                                    height: "100%",
                                                                    background: pct === 100 ? "#10b981" : "#27272a",
                                                                }}
                                                            />
                                                        </div>
                                                    </div>
                                                );
                                            })}
                                        </div>
                                    </div>

                                    {/* Quick 1-Click Auto-Fix Bar */}
                                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                        <div
                                            style={{
                                                fontSize: 10.5,
                                                fontWeight: 650,
                                                letterSpacing: "0.06em",
                                                color: "#71717a",
                                                textTransform: "uppercase",
                                            }}
                                        >
                                            {t("원클릭 자동 보정", "Quick Auto-Fix")}
                                        </div>
                                        <div style={{display: "flex", flexWrap: "wrap", gap: 5}}>
                                            <button
                                                type="button"
                                                className="spec-btn"
                                                onClick={handleAutoFixSections}
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    height: 26,
                                                    padding: "0 8px",
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    color: "#18181b",
                                                    fontSize: 11,
                                                    fontWeight: 500,
                                                    cursor: "pointer",
                                                }}
                                            >
                                                <Wrench size={11} />
                                                <span>{t("필수 섹션 보강", "Fix Sections")}</span>
                                            </button>
                                            <button
                                                type="button"
                                                className="spec-btn"
                                                onClick={handleSyncToDb}
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    height: 26,
                                                    padding: "0 8px",
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    color: "#18181b",
                                                    fontSize: 11,
                                                    fontWeight: 500,
                                                    cursor: "pointer",
                                                }}
                                            >
                                                <Database size={11} />
                                                <span>{t("REQ → DB 동기화", "Sync REQ → DB")}</span>
                                            </button>
                                            <button
                                                type="button"
                                                className="spec-btn"
                                                onClick={handleSyncBindings}
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    height: 26,
                                                    padding: "0 8px",
                                                    borderRadius: 6,
                                                    border: "1px solid #e4e4e7",
                                                    background: "#ffffff",
                                                    color: "#18181b",
                                                    fontSize: 11,
                                                    fontWeight: 500,
                                                    cursor: "pointer",
                                                }}
                                            >
                                                <RefreshCw size={11} />
                                                <span>{t("바인딩 동기화", "Sync Bindings")}</span>
                                            </button>
                                        </div>
                                    </div>

                                    {/* Lint Issues List */}
                                    <div style={{display: "flex", flexDirection: "column", gap: 7}}>
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                fontSize: 10.5,
                                                fontWeight: 650,
                                                letterSpacing: "0.06em",
                                                color: "#71717a",
                                                textTransform: "uppercase",
                                            }}
                                        >
                                            <span>{t("진단 항목", "Lint Findings")}</span>
                                            <span style={{fontFamily: MONO_FONT}}>{lint.issues.length}</span>
                                        </div>

                                        {lint.issues.length === 0 ? (
                                            <div
                                                style={{
                                                    padding: "12px",
                                                    borderRadius: 8,
                                                    border: "1px solid #a7f3d0",
                                                    background: "#ecfdf5",
                                                    color: "#065f46",
                                                    display: "flex",
                                                    alignItems: "center",
                                                    gap: 8,
                                                    fontSize: 12,
                                                    fontWeight: 550,
                                                }}
                                            >
                                                <CheckCircle2 size={15} color="#10b981" />
                                                <span>{t("모든 준비도 검사를 통과했습니다.", "All readiness checks passed.")}</span>
                                            </div>
                                        ) : (
                                            lint.issues.map((issue, i) => {
                                                const isErr = issue.severity === "error";
                                                return (
                                                    <div
                                                        key={`${issue.code}-${issue.location}-${i}`}
                                                        style={{
                                                            padding: "9px 10px",
                                                            borderRadius: 8,
                                                            background: "#ffffff",
                                                            border: "1px solid #e4e4e7",
                                                            display: "flex",
                                                            flexDirection: "column",
                                                            gap: 6,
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
                                                            <span
                                                                style={{
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 9.5,
                                                                    fontWeight: 700,
                                                                    padding: "1px 5px",
                                                                    borderRadius: 4,
                                                                    background: isErr ? "#fef2f2" : "#fffbeb",
                                                                    color: isErr ? "#dc2626" : "#b45309",
                                                                    border: `1px solid ${isErr ? "#fecaca" : "#fde68a"}`,
                                                                }}
                                                            >
                                                                {isErr ? "ERR" : "WARN"}
                                                            </span>
                                                            <span
                                                                style={{
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 9.5,
                                                                    color: "#a1a1aa",
                                                                    overflow: "hidden",
                                                                    textOverflow: "ellipsis",
                                                                    whiteSpace: "nowrap",
                                                                }}
                                                            >
                                                                {issue.code}
                                                            </span>
                                                        </div>
                                                        <div style={{fontSize: 11.5, lineHeight: 1.48, color: "#27272a"}}>
                                                            {issue.message}
                                                        </div>
                                                        {issue.autoFixable && (
                                                            <div>
                                                                <button
                                                                    type="button"
                                                                    className="spec-btn"
                                                                    onClick={() => handleAutoFixIssue(issue)}
                                                                    style={{
                                                                        display: "inline-flex",
                                                                        alignItems: "center",
                                                                        gap: 4,
                                                                        height: 22,
                                                                        padding: "0 7px",
                                                                        borderRadius: 5,
                                                                        border: "1px solid #e4e4e7",
                                                                        background: "#fafafa",
                                                                        color: "#09090b",
                                                                        fontSize: 10.5,
                                                                        fontWeight: 550,
                                                                        cursor: "pointer",
                                                                    }}
                                                                >
                                                                    <Wrench size={10} />
                                                                    <span>{t("자동 수정", "Auto-Fix")}</span>
                                                                </button>
                                                            </div>
                                                        )}
                                                    </div>
                                                );
                                            })
                                        )}
                                    </div>
                                </>
                            )}

                            {/* ─── TAB 2: Traceability ─── */}
                            {inspectorTab === "trace" && (
                                <>
                                    <div style={{display: "flex", flexDirection: "column", gap: 7}}>
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                fontSize: 10.5,
                                                fontWeight: 650,
                                                letterSpacing: "0.06em",
                                                color: "#71717a",
                                                textTransform: "uppercase",
                                            }}
                                        >
                                            <span>{t("연결된 유닛", "Connected Units")}</span>
                                            <span style={{fontFamily: MONO_FONT}}>{connectedUnits.length}</span>
                                        </div>

                                        {connectedUnits.length === 0 ? (
                                            <div
                                                style={{
                                                    padding: 12,
                                                    borderRadius: 8,
                                                    background: "#ffffff",
                                                    border: "1px solid #e4e4e7",
                                                    fontSize: 12,
                                                    color: "#71717a",
                                                }}
                                            >
                                                {t(
                                                    "아직 연결된 워크스페이스 자산이 없습니다. 좌측 패널에서 시트·DB·노트북·보드를 임베드해 보세요.",
                                                    "No connected units yet. Embed a sheet, database, notebook, or board from the left rail.",
                                                )}
                                            </div>
                                        ) : (
                                            connectedUnits.map(cu => {
                                                const km = kindMeta(cu.kind);
                                                return (
                                                    <div
                                                        key={cu.unitId}
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            gap: 8,
                                                            padding: "8px 10px",
                                                            borderRadius: 8,
                                                            background: "#ffffff",
                                                            border: "1px solid #e4e4e7",
                                                        }}
                                                    >
                                                        <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                                                            <KindIcon kind={cu.kind} size={14} color={km.dot} />
                                                            <div style={{minWidth: 0}}>
                                                                <div
                                                                    style={{
                                                                        fontSize: 12,
                                                                        fontWeight: 600,
                                                                        color: "#09090b",
                                                                        overflow: "hidden",
                                                                        textOverflow: "ellipsis",
                                                                        whiteSpace: "nowrap",
                                                                    }}
                                                                >
                                                                    {cu.title}
                                                                </div>
                                                                <div
                                                                    style={{
                                                                        fontFamily: MONO_FONT,
                                                                        fontSize: 10,
                                                                        color: "#71717a",
                                                                    }}
                                                                >
                                                                    {km.short} · {Array.from(cu.relations).join(", ")}
                                                                </div>
                                                            </div>
                                                        </div>
                                                        {cu.kind !== "unknown" && onOpenUnit && (
                                                            <button
                                                                type="button"
                                                                className="spec-btn"
                                                                onClick={() => onOpenUnit(cu.kind as OfficeUnitKind, cu.unitId)}
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    justifyContent: "center",
                                                                    width: 26,
                                                                    height: 26,
                                                                    borderRadius: 6,
                                                                    border: "1px solid #e4e4e7",
                                                                    background: "#ffffff",
                                                                    color: "#27272a",
                                                                    cursor: "pointer",
                                                                    flexShrink: 0,
                                                                }}
                                                                title={t(km.openKo, km.openEn)}
                                                            >
                                                                <ArrowUpRight size={12} />
                                                            </button>
                                                        )}
                                                    </div>
                                                );
                                            })
                                        )}
                                    </div>

                                    {/* Raw Traceability Edges */}
                                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                fontSize: 10.5,
                                                fontWeight: 650,
                                                letterSpacing: "0.06em",
                                                color: "#71717a",
                                                textTransform: "uppercase",
                                            }}
                                        >
                                            <span style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                                <GitBranch size={11} />
                                                {t("추적성 엣지", "Traceability Edges")}
                                            </span>
                                            <span style={{fontFamily: MONO_FONT}}>{specTraceEdges.length}</span>
                                        </div>

                                        {specTraceEdges.map((edge: TraceabilityEdge, idx: number) => {
                                            const targetId = edge.fromUnitId === unit.id ? edge.toUnitId : edge.fromUnitId;
                                            const targetKind = edge.fromUnitId === unit.id ? edge.toKind : edge.fromKind;
                                            return (
                                                <div
                                                    key={`${edge.fromUnitId}-${edge.toUnitId}-${edge.relation}-${idx}`}
                                                    style={{
                                                        padding: "7px 9px",
                                                        borderRadius: 7,
                                                        background: "#ffffff",
                                                        border: "1px solid #e4e4e7",
                                                        display: "flex",
                                                        flexDirection: "column",
                                                        gap: 3,
                                                    }}
                                                >
                                                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6}}>
                                                        <span
                                                            style={{
                                                                fontFamily: MONO_FONT,
                                                                fontSize: 9.5,
                                                                fontWeight: 600,
                                                                padding: "1px 5px",
                                                                borderRadius: 4,
                                                                background: "#f4f4f5",
                                                                color: "#3f3f46",
                                                            }}
                                                        >
                                                            {edge.relation}
                                                        </span>
                                                        {targetKind !== "unknown" && onOpenUnit && (
                                                            <button
                                                                type="button"
                                                                onClick={() => onOpenUnit(targetKind, targetId)}
                                                                style={{
                                                                    border: "none",
                                                                    background: "transparent",
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 10,
                                                                    color: "#2563eb",
                                                                    cursor: "pointer",
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    gap: 2,
                                                                    padding: 0,
                                                                }}
                                                            >
                                                                <span>{targetId}</span>
                                                                <ArrowUpRight size={10} />
                                                            </button>
                                                        )}
                                                    </div>
                                                    <div style={{fontSize: 11.5, color: "#3f3f46"}}>{edge.label}</div>
                                                </div>
                                            );
                                        })}
                                    </div>
                                </>
                            )}

                            {/* ─── TAB 3: Sign-off ─── */}
                            {inspectorTab === "signoff" && (
                                <>
                                    <div
                                        style={{
                                            padding: "10px 12px",
                                            borderRadius: 8,
                                            background: "#ffffff",
                                            border: "1px solid #e4e4e7",
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            fontSize: 12,
                                        }}
                                    >
                                        <span style={{display: "inline-flex", alignItems: "center", gap: 6, fontWeight: 600}}>
                                            <ShieldCheck size={14} color="#09090b" />
                                            {t("필수 승인 현황", "Required Sign-offs")}
                                        </span>
                                        <span style={{fontFamily: MONO_FONT, fontWeight: 650, color: "#09090b"}}>
                                            {approvedRequiredCount} / {totalRequiredSignoffs}
                                        </span>
                                    </div>

                                    {spec.signoffs.map((s: SpecSignoff) => {
                                        const isStale = staleSignoffSet.has(s.signoffId);
                                        return (
                                            <div
                                                key={s.signoffId}
                                                style={{
                                                    padding: "10px 11px",
                                                    borderRadius: 8,
                                                    background: "#ffffff",
                                                    border: `1px solid ${isStale ? "#fcd34d" : "#e4e4e7"}`,
                                                    display: "flex",
                                                    flexDirection: "column",
                                                    gap: 8,
                                                }}
                                            >
                                                <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6}}>
                                                    <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                        <span
                                                            style={{
                                                                fontFamily: MONO_FONT,
                                                                fontSize: 11,
                                                                fontWeight: 700,
                                                                color: "#09090b",
                                                                background: "#f4f4f5",
                                                                border: "1px solid #e4e4e7",
                                                                borderRadius: 5,
                                                                padding: "1px 7px",
                                                            }}
                                                        >
                                                            {s.role}
                                                        </span>
                                                        <button
                                                            type="button"
                                                            onClick={() => {
                                                                facade.setSignoff({
                                                                    signoffId: s.signoffId,
                                                                    role: s.role,
                                                                    reviewer: s.reviewer,
                                                                    status: s.status,
                                                                    required: !s.required,
                                                                    comment: s.comment,
                                                                });
                                                                refresh();
                                                            }}
                                                            style={{
                                                                height: 19,
                                                                padding: "0 6px",
                                                                borderRadius: 999,
                                                                border: "1px solid #e4e4e7",
                                                                background: s.required ? "#09090b" : "#fafafa",
                                                                color: s.required ? "#ffffff" : "#71717a",
                                                                fontSize: 9.5,
                                                                fontWeight: 600,
                                                                cursor: "pointer",
                                                            }}
                                                        >
                                                            {s.required ? t("필수", "Req") : t("선택", "Opt")}
                                                        </button>
                                                    </div>
                                                    {s.signedRevision > 0 && (
                                                        <span style={{fontFamily: MONO_FONT, fontSize: 10, color: "#a1a1aa"}}>
                                                            r{s.signedRevision}
                                                        </span>
                                                    )}
                                                </div>

                                                {/* Stale Sign-off Warning Badge */}
                                                {isStale && (
                                                    <div
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            gap: 6,
                                                            padding: "6px 8px",
                                                            borderRadius: 6,
                                                            background: "#fffbeb",
                                                            border: "1px solid #fde68a",
                                                            color: "#92400e",
                                                            fontSize: 11,
                                                            fontWeight: 550,
                                                        }}
                                                    >
                                                        <span style={{display: "inline-flex", alignItems: "center", gap: 5}}>
                                                            <AlertTriangle size={12} color="#d97706" />
                                                            {t("승인 이후 변경됨 (재검토 필요)", "Changed since approval")}
                                                        </span>
                                                        <button
                                                            type="button"
                                                            onClick={() => {
                                                                facade.setSignoff({
                                                                    signoffId: s.signoffId,
                                                                    role: s.role,
                                                                    reviewer: s.reviewer,
                                                                    status: "approved",
                                                                    required: s.required,
                                                                    comment: s.comment,
                                                                });
                                                                refresh();
                                                            }}
                                                            style={{
                                                                height: 20,
                                                                padding: "0 6px",
                                                                borderRadius: 4,
                                                                border: "1px solid #d97706",
                                                                background: "#ffffff",
                                                                color: "#92400e",
                                                                fontSize: 10,
                                                                fontWeight: 600,
                                                                cursor: "pointer",
                                                                flexShrink: 0,
                                                            }}
                                                        >
                                                            {t("재승인", "Re-approve")}
                                                        </button>
                                                    </div>
                                                )}

                                                {/* Reviewer Input */}
                                                <input
                                                    type="text"
                                                    value={s.reviewer}
                                                    onChange={e => {
                                                        facade.setSignoff({
                                                            signoffId: s.signoffId,
                                                            role: s.role,
                                                            reviewer: e.target.value,
                                                            status: s.status,
                                                            required: s.required,
                                                            comment: s.comment,
                                                        });
                                                        refresh();
                                                    }}
                                                    placeholder={t("검토자 이름 입력...", "Reviewer name...")}
                                                    style={{
                                                        height: 27,
                                                        padding: "0 8px",
                                                        borderRadius: 5,
                                                        border: "1px solid #e4e4e7",
                                                        background: "#fafafa",
                                                        fontSize: 11.5,
                                                        color: "#18181b",
                                                        outline: "none",
                                                    }}
                                                />

                                                {/* 4 Status Pill Buttons */}
                                                <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 4}}>
                                                    {(
                                                        ["approved", "changes_requested", "pending", "waived"] as SpecSignoffStatus[]
                                                    ).map(stKey => {
                                                        const active = s.status === stKey;
                                                        const meta = SIGNOFF_STATUS_META[stKey];
                                                        return (
                                                            <button
                                                                key={stKey}
                                                                type="button"
                                                                onClick={() => {
                                                                    facade.setSignoff({
                                                                        signoffId: s.signoffId,
                                                                        role: s.role,
                                                                        reviewer: s.reviewer,
                                                                        status: stKey,
                                                                        required: s.required,
                                                                        comment: s.comment,
                                                                    });
                                                                    refresh();
                                                                }}
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    justifyContent: "center",
                                                                    gap: 4,
                                                                    height: 24,
                                                                    borderRadius: 5,
                                                                    border: `1px solid ${active ? meta.border : "#e4e4e7"}`,
                                                                    background: active ? meta.bg : "#ffffff",
                                                                    color: active ? meta.fg : "#71717a",
                                                                    fontSize: 10.5,
                                                                    fontWeight: active ? 650 : 500,
                                                                    cursor: "pointer",
                                                                }}
                                                            >
                                                                <span
                                                                    style={{
                                                                        width: 5,
                                                                        height: 5,
                                                                        borderRadius: 999,
                                                                        background: active ? meta.dot : "#d4d4d8",
                                                                    }}
                                                                />
                                                                {t(meta.ko, meta.en)}
                                                            </button>
                                                        );
                                                    })}
                                                </div>

                                                {/* Comment Input */}
                                                <input
                                                    type="text"
                                                    value={s.comment}
                                                    onChange={e => {
                                                        facade.setSignoff({
                                                            signoffId: s.signoffId,
                                                            role: s.role,
                                                            reviewer: s.reviewer,
                                                            status: s.status,
                                                            required: s.required,
                                                            comment: e.target.value,
                                                        });
                                                        refresh();
                                                    }}
                                                    placeholder={t("승인 코멘트...", "Review comment...")}
                                                    style={{
                                                        height: 26,
                                                        padding: "0 8px",
                                                        borderRadius: 5,
                                                        border: "1px solid #f4f4f5",
                                                        background: "#ffffff",
                                                        fontSize: 11,
                                                        color: "#52525b",
                                                        outline: "none",
                                                    }}
                                                />
                                            </div>
                                        );
                                    })}

                                    {/* Add Role */}
                                    {availableNewRoles.length > 0 && (
                                        <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                            {!addRoleOpen ? (
                                                <button
                                                    type="button"
                                                    className="spec-btn"
                                                    onClick={() => {
                                                        setNewRole(availableNewRoles[0]);
                                                        setAddRoleOpen(true);
                                                    }}
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        justifyContent: "center",
                                                        gap: 5,
                                                        height: 30,
                                                        borderRadius: 7,
                                                        border: "1px dashed #d4d4d8",
                                                        background: "#ffffff",
                                                        color: "#52525b",
                                                        fontSize: 11.5,
                                                        fontWeight: 550,
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    <Plus size={12} />
                                                    <span>{t("역할 추가", "Add Role")}</span>
                                                </button>
                                            ) : (
                                                <div
                                                    style={{
                                                        padding: 9,
                                                        borderRadius: 8,
                                                        background: "#ffffff",
                                                        border: "1px solid #e4e4e7",
                                                        display: "flex",
                                                        alignItems: "center",
                                                        gap: 6,
                                                    }}
                                                >
                                                    <div style={{flex: 1}}>
                                                        <SelectPill<SpecSignoffRole>
                                                            ariaLabel={t("추가할 승인 역할", "Role to add")}
                                                            value={newRole}
                                                            onChange={setNewRole}
                                                            options={availableNewRoles.map(r => ({value: r, label: r}))}
                                                            mono
                                                            height={26}
                                                            fullWidth
                                                        />
                                                    </div>
                                                    <button
                                                        type="button"
                                                        className="spec-btn-primary"
                                                        onClick={() => {
                                                            facade.setSignoff({
                                                                role: newRole,
                                                                status: "pending",
                                                                required: true,
                                                            });
                                                            setAddRoleOpen(false);
                                                            refresh();
                                                        }}
                                                        style={{
                                                            height: 26,
                                                            padding: "0 9px",
                                                            borderRadius: 5,
                                                            border: "1px solid #09090b",
                                                            background: "#09090b",
                                                            color: "#ffffff",
                                                            fontSize: 11,
                                                            fontWeight: 550,
                                                            cursor: "pointer",
                                                        }}
                                                    >
                                                        {t("추가", "Add")}
                                                    </button>
                                                    <button
                                                        type="button"
                                                        className="spec-icon-btn"
                                                        onClick={() => setAddRoleOpen(false)}
                                                        style={{
                                                            width: 24,
                                                            height: 24,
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
                                            )}
                                        </div>
                                    )}
                                </>
                            )}
                        </div>
                    </aside>
                )}
            </div>

            {/* ──────────── Embed Picker Modal ──────────── */}
            {embedPickerSectionId && (
                <div
                    role="dialog"
                    aria-modal="true"
                    aria-label={t("워크스페이스 요소 임베드", "Embed workspace artifact")}
                    onClick={() => setEmbedPickerSectionId(null)}
                    style={{
                        position: "fixed",
                        inset: 0,
                        background: "rgba(9, 9, 11, 0.36)",
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "center",
                        zIndex: 60,
                        padding: 20,
                    }}
                >
                    <div
                        onClick={e => e.stopPropagation()}
                        style={{
                            width: "100%",
                            maxWidth: 500,
                            borderRadius: 12,
                            background: "#ffffff",
                            border: "1px solid #e4e4e7",
                            boxShadow: "0 20px 50px rgba(0, 0, 0, 0.14)",
                            overflow: "hidden",
                            display: "flex",
                            flexDirection: "column",
                        }}
                    >
                        <div
                            style={{
                                padding: "12px 16px",
                                borderBottom: "1px solid #e4e4e7",
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "space-between",
                            }}
                        >
                            <div style={{display: "flex", alignItems: "center", gap: 7}}>
                                <Table2 size={14} color="#09090b" />
                                <span style={{fontSize: 13.5, fontWeight: 650, color: "#09090b"}}>
                                    {t("라이브 워크스페이스 요소 임베드", "Embed Live Workspace Artifact")}
                                </span>
                            </div>
                            <button
                                type="button"
                                className="spec-icon-btn"
                                onClick={() => setEmbedPickerSectionId(null)}
                                style={{
                                    width: 26,
                                    height: 26,
                                    borderRadius: 6,
                                    border: "none",
                                    background: "transparent",
                                    color: "#71717a",
                                    display: "inline-flex",
                                    alignItems: "center",
                                    justifyContent: "center",
                                    cursor: "pointer",
                                }}
                            >
                                <X size={14} />
                            </button>
                        </div>

                        <div style={{padding: 16, display: "flex", flexDirection: "column", gap: 12}}>
                            {/* Kind Filter Pills */}
                            <div style={{display: "flex", flexWrap: "wrap", gap: 5}}>
                                {(["all", ...ARTIFACT_KINDS, "doc"] as const).map(k => {
                                    const active = embedFilterKind === k;
                                    return (
                                        <button
                                            key={k}
                                            type="button"
                                            onClick={() => {
                                                setEmbedFilterKind(k);
                                                const first = allUnits.find(
                                                    u =>
                                                        u.id !== unit.id &&
                                                        (k === "all"
                                                            ? [...ARTIFACT_KINDS, "doc"].includes(u.kind as SpecEmbedTargetKind)
                                                            : u.kind === k),
                                                );
                                                if (first) {
                                                    setEmbedSelectedUnitId(first.id);
                                                    setEmbedViewMode(
                                                        defaultViewModeForKind(first.kind as SpecEmbedTargetKind),
                                                    );
                                                } else {
                                                    setEmbedSelectedUnitId("");
                                                }
                                            }}
                                            style={{
                                                height: 24,
                                                padding: "0 9px",
                                                borderRadius: 999,
                                                border: `1px solid ${active ? "#09090b" : "#e4e4e7"}`,
                                                background: active ? "#09090b" : "#fafafa",
                                                color: active ? "#ffffff" : "#52525b",
                                                fontSize: 11,
                                                fontWeight: 550,
                                                cursor: "pointer",
                                            }}
                                        >
                                            {k === "all" ? t("전체", "All") : kindMeta(k).short}
                                        </button>
                                    );
                                })}
                            </div>

                            {/* Unit List */}
                            <div
                                style={{
                                    maxHeight: 210,
                                    overflowY: "auto",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 8,
                                    padding: 5,
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 3,
                                }}
                            >
                                {embeddableUnits.map(u => {
                                    const selected = embedSelectedUnitId === u.id;
                                    const km = kindMeta(u.kind);
                                    return (
                                        <button
                                            key={u.id}
                                            type="button"
                                            onClick={() => {
                                                setEmbedSelectedUnitId(u.id);
                                                setEmbedViewMode(defaultViewModeForKind(u.kind as SpecEmbedTargetKind));
                                            }}
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                gap: 8,
                                                padding: "7px 9px",
                                                borderRadius: 6,
                                                border: `1px solid ${selected ? "#09090b" : "transparent"}`,
                                                background: selected ? "#f4f4f5" : "transparent",
                                                textAlign: "left",
                                                cursor: "pointer",
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                                                <KindIcon kind={u.kind} size={13} color={km.dot} />
                                                <span
                                                    style={{
                                                        fontSize: 12,
                                                        fontWeight: selected ? 600 : 500,
                                                        color: "#09090b",
                                                        overflow: "hidden",
                                                        textOverflow: "ellipsis",
                                                        whiteSpace: "nowrap",
                                                    }}
                                                >
                                                    {u.title}
                                                </span>
                                            </div>
                                            <span style={{fontFamily: MONO_FONT, fontSize: 10, color: "#71717a", flexShrink: 0}}>
                                                {u.id}
                                            </span>
                                        </button>
                                    );
                                })}
                                {embeddableUnits.length === 0 && (
                                    <div style={{padding: 14, textAlign: "center", fontSize: 12, color: "#a1a1aa"}}>
                                        <AlertCircle size={14} style={{marginBottom: 4}} />
                                        <div>{t("선택 가능한 유닛이 없습니다.", "No matching units found.")}</div>
                                    </div>
                                )}
                            </div>

                            {/* View Mode & Sheet Range Options */}
                            {embedSelectedUnitId && (() => {
                                const selMeta = workspace.getUnitMeta(embedSelectedUnitId);
                                if (!selMeta) return null;
                                const modes = viewModesForKind(selMeta.kind as SpecEmbedTargetKind);
                                return (
                                    <div style={{display: "grid", gridTemplateColumns: selMeta.kind === "sheet" ? "1fr 1fr" : "1fr", gap: 8}}>
                                        <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                            <span style={{fontSize: 11, fontWeight: 550, color: "#52525b"}}>
                                                {t("표시 모드", "View Mode")}
                                            </span>
                                            <SelectPill<SpecEmbedViewMode>
                                                ariaLabel={t("임베드 표시 모드", "Embed view mode")}
                                                value={embedViewMode}
                                                onChange={setEmbedViewMode}
                                                options={modes.map(m => ({value: m.value, label: t(m.ko, m.en)}))}
                                                height={30}
                                                fullWidth
                                            />
                                        </div>
                                        {selMeta.kind === "sheet" && (
                                            <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                                <span style={{fontSize: 11, fontWeight: 550, color: "#52525b"}}>
                                                    {t("시트 범위", "Sheet Range")}
                                                </span>
                                                <input
                                                    type="text"
                                                    value={embedSheetRange}
                                                    onChange={e => setEmbedSheetRange(e.target.value)}
                                                    placeholder="A1:E6"
                                                    style={{
                                                        height: 30,
                                                        padding: "0 9px",
                                                        borderRadius: 6,
                                                        border: "1px solid #e4e4e7",
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 12,
                                                        outline: "none",
                                                    }}
                                                />
                                            </div>
                                        )}
                                    </div>
                                );
                            })()}
                        </div>

                        <div
                            style={{
                                padding: "10px 16px",
                                borderTop: "1px solid #e4e4e7",
                                background: "#fafafa",
                                display: "flex",
                                justifyContent: "flex-end",
                                gap: 8,
                            }}
                        >
                            <button
                                type="button"
                                className="spec-btn"
                                onClick={() => setEmbedPickerSectionId(null)}
                                style={{
                                    height: 30,
                                    padding: "0 12px",
                                    borderRadius: 6,
                                    border: "1px solid #e4e4e7",
                                    background: "#ffffff",
                                    color: "#27272a",
                                    fontSize: 12,
                                    fontWeight: 500,
                                    cursor: "pointer",
                                }}
                            >
                                {t("취소", "Cancel")}
                            </button>
                            <button
                                type="button"
                                className="spec-btn-primary"
                                disabled={!embedSelectedUnitId}
                                onClick={handleConfirmEmbedPicker}
                                style={{
                                    height: 30,
                                    padding: "0 14px",
                                    borderRadius: 6,
                                    border: "1px solid #09090b",
                                    background: embedSelectedUnitId ? "#09090b" : "#a1a1aa",
                                    color: "#ffffff",
                                    fontSize: 12,
                                    fontWeight: 600,
                                    cursor: embedSelectedUnitId ? "pointer" : "not-allowed",
                                }}
                            >
                                {t("임베드 삽입", "Insert Embed")}
                            </button>
                        </div>
                    </div>
                </div>
            )}
        </div>
    );
}
