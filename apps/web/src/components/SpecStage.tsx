import {useCallback, useEffect, useMemo, useRef, useState} from "react";
import type {CSSProperties, ReactNode} from "react";
import {
    AlertCircle,
    AlertTriangle,
    ArrowLeft,
    ArrowUpRight,
    BarChart3,
    BookOpen,
    Calendar,
    Check,
    CheckCircle2,
    ChevronDown,
    ChevronRight,
    ClipboardList,
    Copy,
    Database,
    Download,
    Eye,
    FileSpreadsheet,
    FileText,
    FolderKanban,
    GitBranch,
    HelpCircle,
    Home,
    LayoutTemplate,
    Link2,
    ListChecks,
    Lock,
    MoreHorizontal,
    PanelLeft,
    PanelRight,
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
    buildProjectContextBundle,
    buildTraceabilityGraph,
    formatBindingDisplay,
    renderSlideUnitSvg,
    renderUnitPreview,
    resolveSheetBinding,
    syncCrossUnitBindings,
} from "@barocss/office-sdk";
import type {
    NotebookChartOutput,
    NotebookTableOutput,
    SpecAcceptanceCriterion,
    SpecClarificationQuestion,
    SpecDecision,
    SpecDecisionStatus,
    SpecDocument,
    SpecEmbed,
    SpecEmbedTargetKind,
    SpecEmbedViewMode,
    SpecLintIssue,
    SpecLintReport,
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
import {
    Badge,
    Button,
    DropdownMenu,
    IconButton,
    SegmentedControl,
    Select,
    Toolbar,
    ToolbarDivider,
} from "../ui/index.tsx";
import type {BadgeTone} from "../ui/index.tsx";

export interface SpecStageProps {
    workspace: Workspace;
    unit: DocUnit;
    serverConnected?: boolean;
    onOpenUnit?: (
        kind: "doc" | "sheet" | "slide" | "board" | "form" | "database" | "notebook" | "spec",
        unitId: string,
    ) => void;
    onMutated?: () => void;
}

type InspectorTab = "readiness" | "clarify" | "trace" | "signoff";

interface InlineToast {
    ok: boolean;
    text: string;
    openKind?: OfficeUnitKind;
    openUnitId?: string;
    openLabel?: string;
}

const MONO_FONT = "'JetBrains Mono', ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace";

const SPEC_STATUS_META: Record<
    SpecStatus,
    {ko: string; en: string; dot: string; bg: string; fg: string; border: string}
> = {
    draft: {ko: "초안", en: "Draft", dot: "var(--ds-text-muted)", bg: "var(--ds-bg-subtle)", fg: "var(--ds-text-secondary)", border: "var(--ds-border)"},
    in_review: {ko: "검토 중", en: "In Review", dot: "var(--ds-warn-dot)", bg: "var(--ds-warn-bg)", fg: "var(--ds-warn)", border: "var(--ds-warn-border)"},
    approved: {ko: "승인됨", en: "Approved", dot: "var(--ds-success-dot)", bg: "var(--ds-success-bg)", fg: "var(--ds-success)", border: "var(--ds-success-border)"},
    in_progress: {ko: "진행 중", en: "In Progress", dot: "var(--ds-info-dot)", bg: "var(--ds-info-bg)", fg: "var(--ds-info)", border: "var(--ds-info-border)"},
    shipped: {ko: "출시됨", en: "Shipped", dot: "var(--ds-success-dot)", bg: "var(--ds-success-bg)", fg: "var(--ds-success)", border: "var(--ds-success-border)"},
    archived: {ko: "보관됨", en: "Archived", dot: "var(--ds-text-faint)", bg: "var(--ds-bg-subtle)", fg: "var(--ds-text-muted)", border: "var(--ds-border)"},
};

const REQ_STATUS_META: Record<
    SpecReqStatus,
    {ko: string; en: string; dot: string; bg: string; fg: string; border: string}
> = {
    draft: {ko: "초안", en: "Draft", dot: "var(--ds-text-faint)", bg: "var(--ds-bg-subtle)", fg: "var(--ds-text-secondary)", border: "var(--ds-border)"},
    ready: {ko: "준비됨", en: "Ready", dot: "var(--ds-text-muted)", bg: "var(--ds-bg-subtle)", fg: "var(--ds-text)", border: "var(--ds-border-strong)"},
    in_progress: {ko: "개발 중", en: "In Progress", dot: "var(--ds-info-dot)", bg: "var(--ds-info-bg)", fg: "var(--ds-info)", border: "var(--ds-info-border)"},
    implemented: {ko: "구현 완료", en: "Implemented", dot: "var(--ds-warn-dot)", bg: "var(--ds-warn-bg)", fg: "var(--ds-warn)", border: "var(--ds-warn-border)"},
    verified: {ko: "검증 완료", en: "Verified", dot: "var(--ds-success-dot)", bg: "var(--ds-success-bg)", fg: "var(--ds-success)", border: "var(--ds-success-border)"},
    cut: {ko: "범위 제외", en: "Cut", dot: "var(--ds-danger-dot)", bg: "var(--ds-danger-bg)", fg: "var(--ds-danger)", border: "var(--ds-danger-border)"},
};

const DECISION_STATUS_META: Record<
    SpecDecisionStatus,
    {ko: string; en: string; dot: string; accent: string; bg: string; fg: string; border: string}
> = {
    proposed: {
        ko: "검토 중",
        en: "Proposed",
        dot: "var(--ds-warn-dot)",
        accent: "var(--ds-warn-dot)",
        bg: "var(--ds-warn-bg)",
        fg: "var(--ds-warn)",
        border: "var(--ds-warn-border)",
    },
    accepted: {
        ko: "채택됨",
        en: "Accepted",
        dot: "var(--ds-success-dot)",
        accent: "var(--ds-success-dot)",
        bg: "var(--ds-success-bg)",
        fg: "var(--ds-success)",
        border: "var(--ds-success-border)",
    },
    superseded: {
        ko: "대체됨",
        en: "Superseded",
        dot: "var(--ds-text-faint)",
        accent: "var(--ds-text-faint)",
        bg: "var(--ds-bg-subtle)",
        fg: "var(--ds-text-secondary)",
        border: "var(--ds-border)",
    },
    rejected: {
        ko: "기각됨",
        en: "Rejected",
        dot: "var(--ds-danger-dot)",
        accent: "var(--ds-danger-dot)",
        bg: "var(--ds-danger-bg)",
        fg: "var(--ds-danger)",
        border: "var(--ds-danger-border)",
    },
};

const SIGNOFF_STATUS_META: Record<
    SpecSignoffStatus,
    {ko: string; en: string; dot: string; bg: string; fg: string; border: string}
> = {
    approved: {ko: "승인", en: "Approved", dot: "var(--ds-success-dot)", bg: "var(--ds-success-bg)", fg: "var(--ds-success)", border: "var(--ds-success-border)"},
    changes_requested: {ko: "수정 요청", en: "Changes", dot: "var(--ds-danger-dot)", bg: "var(--ds-danger-bg)", fg: "var(--ds-danger)", border: "var(--ds-danger-border)"},
    pending: {ko: "대기", en: "Pending", dot: "var(--ds-text-faint)", bg: "var(--ds-bg-subtle)", fg: "var(--ds-text-secondary)", border: "var(--ds-border)"},
    waived: {ko: "면제", en: "Waived", dot: "var(--ds-text-muted)", bg: "var(--ds-bg-canvas)", fg: "var(--ds-text-muted)", border: "var(--ds-border)"},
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

const STANDARD_TEMPLATES: SpecStandardTemplateKind[] = ["prd", "ux_spec", "rfc", "proposal", "gtm"];

function formatTemplateBadge(kind: SpecTemplateKind | string): string {
    if (kind === "ux_spec") return "UX SPEC";
    return String(kind).toUpperCase();
}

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
            return {short: "SHEET", ko: "시트", en: "Sheet", openKo: "시트 열기", openEn: "Open Sheet", dot: "var(--ds-text-secondary)"};
        case "database":
            return {short: "DB", ko: "데이터베이스", en: "Database", openKo: "DB 열기", openEn: "Open DB", dot: "var(--ds-text)"};
        case "notebook":
            return {short: "NB", ko: "노트북", en: "Notebook", openKo: "노트북 열기", openEn: "Open Notebook", dot: "var(--ds-text-secondary)"};
        case "slide":
            return {short: "SLIDE", ko: "슬라이드", en: "Slides", openKo: "덱 열기", openEn: "Open Deck", dot: "var(--ds-text-secondary)"};
        case "board":
            return {short: "BOARD", ko: "보드", en: "Board", openKo: "보드 열기", openEn: "Open Board", dot: "var(--ds-text)"};
        case "form":
            return {short: "FORM", ko: "폼", en: "Form", openKo: "폼 열기", openEn: "Open Form", dot: "var(--ds-text-secondary)"};
        case "doc":
            return {short: "DOC", ko: "문서", en: "Doc", openKo: "문서 열기", openEn: "Open Doc", dot: "var(--ds-text-secondary)"};
        case "spec":
            return {short: "SPEC", ko: "기획서", en: "Spec", openKo: "기획서 열기", openEn: "Open Spec", dot: "var(--ds-text)"};
        default:
            return {short: "UNIT", ko: "유닛", en: "Unit", openKo: "열기", openEn: "Open", dot: "var(--ds-text-muted)"};
    }
}

function KindIcon({kind, size = 13, color}: {kind: OfficeUnitKind | "unknown"; size?: number; color?: string}) {
    const stroke = color ?? "var(--ds-text-secondary)";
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
    if (score >= 80) return {dot: "var(--ds-success-dot)", bg: "var(--ds-success-bg)", fg: "var(--ds-success)", border: "var(--ds-success-border)"};
    if (score >= 50) return {dot: "var(--ds-warn-dot)", bg: "var(--ds-warn-bg)", fg: "var(--ds-warn)", border: "var(--ds-warn-border)"};
    return {dot: "var(--ds-text-muted)", bg: "var(--ds-bg-subtle)", fg: "var(--ds-text-secondary)", border: "var(--ds-border)"};
}

function priorityStyle(p: SpecPriority | SpecReqPriority): {bg: string; fg: string; border: string} {
    if (p === "P0") return {bg: "var(--ds-primary)", fg: "var(--ds-primary-fg)", border: "var(--ds-primary)"};
    if (p === "P1") return {bg: "var(--ds-bg-subtle)", fg: "var(--ds-text)", border: "var(--ds-border-strong)"};
    return {bg: "var(--ds-bg-canvas)", fg: "var(--ds-text-muted)", border: "var(--ds-border)"};
}

function dbRecordStatusStyle(raw: string): {bg: string; fg: string; border: string; dot: string} {
    const v = raw.trim().toLowerCase();
    if (v === "완료" || v === "done" || v === "completed" || v === "verified") {
        return {bg: "var(--ds-success-bg)", fg: "var(--ds-success)", border: "var(--ds-success-border)", dot: "var(--ds-success-dot)"};
    }
    if (v === "진행 중" || v === "in progress" || v === "in_progress" || v === "doing") {
        return {bg: "var(--ds-info-bg)", fg: "var(--ds-info)", border: "var(--ds-info-border)", dot: "var(--ds-info-dot)"};
    }
    if (v === "검토" || v === "review" || v === "in_review") {
        return {bg: "var(--ds-warn-bg)", fg: "var(--ds-warn)", border: "var(--ds-warn-border)", dot: "var(--ds-warn-dot)"};
    }
    return {bg: "var(--ds-bg-subtle)", fg: "var(--ds-text-secondary)", border: "var(--ds-border)", dot: "var(--ds-text-faint)"};
}

function isDbStatusDone(raw: unknown): boolean {
    const v = String(raw ?? "").trim().toLowerCase();
    return v === "완료" || v === "done" || v === "completed" || v === "verified" || v === "true";
}

function readSpecMetaQuick(
    workspace: Workspace,
    meta: OfficeUnitMeta,
    skipBackgroundOpen = false,
    activeUnitId?: string,
): {
    specKey: string;
    title: string;
    status: SpecStatus;
    projectId: string;
} {
    if (skipBackgroundOpen && meta.id !== activeUnitId) {
        return {specKey: "SPEC", title: meta.title, status: "draft", projectId: ""};
    }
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
        database: ["requirements", "solution_plan", "channels", "screen_states"],
        board: ["user_flows", "architecture", "ia", "overview", "context"],
        slide: ["rollout_risks", "executive_summary", "enablement"],
        form: ["user_scenarios", "market_opportunity", "overview"],
        doc: ["overview", "context", "executive_summary", "ia"],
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

function readReviewModeFromUrl(): boolean {
    if (typeof window === "undefined") return false;
    try {
        return new URLSearchParams(window.location.search).get("mode") === "review";
    } catch {
        return false;
    }
}

function buildReviewUrl(): string {
    if (typeof window === "undefined") return "?mode=review";
    try {
        const url = new URL(window.location.href);
        url.searchParams.set("mode", "review");
        return url.toString();
    } catch {
        return "?mode=review";
    }
}

async function copyTextToClipboard(text: string): Promise<boolean> {
    try {
        if (
            typeof navigator !== "undefined" &&
            navigator.clipboard &&
            typeof navigator.clipboard.writeText === "function"
        ) {
            await navigator.clipboard.writeText(text);
            return true;
        }
    } catch {
        // Fallback below
    }
    try {
        if (typeof document !== "undefined") {
            const ta = document.createElement("textarea");
            ta.value = text;
            ta.setAttribute("readonly", "");
            ta.style.position = "fixed";
            ta.style.opacity = "0";
            ta.style.pointerEvents = "none";
            document.body.appendChild(ta);
            ta.select();
            const ok = document.execCommand("copy");
            document.body.removeChild(ta);
            return ok;
        }
    } catch {
        // Ignore in headless environments
    }
    return false;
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
    bg = "var(--ds-bg-surface)",
    fg = "var(--ds-text)",
    border = "var(--ds-border)",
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
                <div style={{fontSize: 11.5, fontWeight: 600, color: "var(--ds-text)"}}>{chart.title}</div>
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
                                fill="var(--ds-text-secondary)"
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
                                fill="var(--ds-bg-subtle)"
                            />
                            <rect
                                x={116}
                                y={y + 3}
                                width={barW}
                                height={12}
                                rx={3}
                                fill={i === 0 ? "var(--ds-primary)" : "var(--ds-text-secondary)"}
                            />
                            <text
                                x={364}
                                y={y + 13}
                                fontSize={10.5}
                                fill="var(--ds-text)"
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
    readOnly = false,
    t,
}: {
    workspace: Workspace;
    embed: SpecEmbed;
    onOpenUnit?: SpecStageProps["onOpenUnit"];
    onRemove?: () => void;
    onRerunNotebook: (unitId: string) => void;
    readOnly?: boolean;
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
                    color: "var(--ds-warn)",
                    background: "var(--ds-warn-bg)",
                }}
            >
                <AlertTriangle size={14} color="var(--ds-warn)" />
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
                                        background: "var(--ds-bg-canvas)",
                                        border: "1px solid var(--ds-border)",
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
                                                color: "var(--ds-text-muted)",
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
                                                color: "var(--ds-text-faint)",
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
                                            color: "var(--ds-text)",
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
                        <div style={{overflowX: "auto", border: "1px solid var(--ds-border)", borderRadius: 6}}>
                            <table
                                style={{
                                    width: "100%",
                                    borderCollapse: "collapse",
                                    fontSize: 11.5,
                                    fontVariantNumeric: "tabular-nums",
                                }}
                            >
                                <thead>
                                    <tr style={{background: "var(--ds-bg-canvas)", borderBottom: "1px solid var(--ds-border)"}}>
                                        {headerRow.map(c => (
                                            <th
                                                key={c.ref}
                                                style={{
                                                    padding: "6px 9px",
                                                    textAlign: typeof c.value === "number" ? "right" : "left",
                                                    fontWeight: 600,
                                                    color: "var(--ds-text-secondary)",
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
                                                borderTop: ri > 0 ? "1px solid var(--ds-bg-subtle)" : undefined,
                                            }}
                                        >
                                            {row.map(c => (
                                                <td
                                                    key={c.ref}
                                                    style={{
                                                        padding: "5px 9px",
                                                        textAlign: typeof c.value === "number" ? "right" : "left",
                                                        color: c.formula ? "var(--ds-text)" : "var(--ds-text-secondary)",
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
                        <div style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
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
                        <span style={{fontSize: 11.5, fontWeight: 550, color: "var(--ds-text)"}}>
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
                                color: "var(--ds-text)",
                                fontVariantNumeric: "tabular-nums",
                            }}
                        >
                            {pct}%
                        </span>
                    </div>
                    <div style={{height: 5, borderRadius: 999, background: "var(--ds-bg-subtle)", overflow: "hidden"}}>
                        <div
                            style={{
                                width: `${pct}%`,
                                height: "100%",
                                background: "var(--ds-primary)",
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
                                        background: "var(--ds-bg-canvas)",
                                        border: "1px solid var(--ds-bg-subtle)",
                                        fontSize: 12,
                                    }}
                                >
                                    <span
                                        style={{
                                            color: "var(--ds-text)",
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
                                            <span style={{fontSize: 11, color: "var(--ds-text-muted)"}}>{recOwner}</span>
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
                            <div style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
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
                            background: "var(--ds-bg-canvas)",
                        }}
                    >
                        <div style={{fontSize: 12, color: "var(--ds-text-secondary)"}}>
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
                                border: "1px solid var(--ds-primary)",
                                background: "var(--ds-primary)",
                                color: "var(--ds-primary-fg)",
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
                            <div style={{fontSize: 12, color: "var(--ds-text-muted)"}}>{t("차트 데이터 없음", "No chart data")}</div>
                        )}
                    </div>
                );
            } else if (chosenCell.outputKind === "table") {
                const parsed = safeParseJson<NotebookTableOutput>(chosenCell.outputJson);
                body = (
                    <div style={{padding: "12px 14px"}}>
                        {parsed && parsed.columns.length > 0 ? (
                            <div style={{overflowX: "auto", border: "1px solid var(--ds-border)", borderRadius: 6}}>
                                <table
                                    style={{
                                        width: "100%",
                                        borderCollapse: "collapse",
                                        fontSize: 11.5,
                                        fontVariantNumeric: "tabular-nums",
                                    }}
                                >
                                    <thead>
                                        <tr style={{background: "var(--ds-bg-canvas)", borderBottom: "1px solid var(--ds-border)"}}>
                                            {parsed.columns.slice(0, 5).map(col => (
                                                <th
                                                    key={col}
                                                    style={{
                                                        padding: "6px 9px",
                                                        textAlign: "left",
                                                        fontWeight: 600,
                                                        color: "var(--ds-text-secondary)",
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
                                            <tr key={ri} style={{borderTop: ri > 0 ? "1px solid var(--ds-bg-subtle)" : undefined}}>
                                                {parsed.columns.slice(0, 5).map(col => (
                                                    <td
                                                        key={col}
                                                        style={{
                                                            padding: "5px 9px",
                                                            color: "var(--ds-text)",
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
                            <div style={{fontSize: 12, color: "var(--ds-text-muted)"}}>{t("빈 테이블 출력", "Empty table output")}</div>
                        )}
                    </div>
                );
            } else {
                const parsedScalar = safeParseJson<unknown>(chosenCell.outputJson);
                body = (
                    <div style={{padding: "14px", display: "flex", alignItems: "baseline", gap: 10}}>
                        <span style={{fontFamily: MONO_FONT, fontSize: 11, color: "var(--ds-text-muted)"}}>{chosenCell.name}</span>
                        <span
                            style={{
                                fontFamily: MONO_FONT,
                                fontSize: 20,
                                fontWeight: 700,
                                color: "var(--ds-text)",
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
                        <span style={{color: "var(--ds-text-secondary)"}}>
                            {t(`총 ${deck.length}장 슬라이드`, `${deck.length} slides in deck`)}
                        </span>
                        <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "var(--ds-text-faint)"}}>16:9</span>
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
                                            border: "1px solid var(--ds-border)",
                                            background: "var(--ds-bg-canvas)",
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
                                                    background: "var(--ds-bg-surface)",
                                                    borderBottom: "1px solid var(--ds-border)",
                                                }}
                                            />
                                        )}
                                        <div style={{padding: "5px 7px", display: "flex", alignItems: "center", gap: 5}}>
                                            <span
                                                style={{
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 9.5,
                                                    color: "var(--ds-text-muted)",
                                                    flexShrink: 0,
                                                }}
                                            >
                                                {String(idx + 1).padStart(2, "0")}
                                            </span>
                                            <span
                                                style={{
                                                    fontSize: 11,
                                                    color: "var(--ds-text)",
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
                        <div style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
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
        if (!svgStr && embed.cachedSnapshot && typeof embed.cachedSnapshot === "object") {
            const snap = embed.cachedSnapshot as {svg?: unknown; cardCount?: unknown};
            if (typeof snap.svg === "string" && snap.svg.trim()) {
                svgStr = snap.svg;
            }
            if (objCount === 0 && typeof snap.cardCount === "number") {
                objCount = snap.cardCount;
            }
        }
        body = (
            <div style={{padding: "12px 14px", display: "flex", flexDirection: "column", gap: 8}}>
                {svgStr ? (
                    <div
                        style={{
                            borderRadius: 7,
                            border: "1px solid var(--ds-border)",
                            overflow: "hidden",
                            background: "var(--ds-bg-canvas)",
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
                                background: "var(--ds-bg-surface)",
                            }}
                        />
                    </div>
                ) : (
                    <div style={{fontSize: 12, color: "var(--ds-text-muted)"}}>
                        {t("보드 미리보기를 생성할 수 없습니다.", "Could not render board preview.")}
                    </div>
                )}
                {objCount > 0 && (
                    <div style={{fontSize: 11, fontFamily: MONO_FONT, color: "var(--ds-text-muted)"}}>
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
                                background: "var(--ds-bg-canvas)",
                                border: "1px solid var(--ds-border)",
                                minWidth: 110,
                            }}
                        >
                            <div style={{fontSize: 10.5, color: "var(--ds-text-muted)", marginBottom: 2}}>
                                {t("총 응답 수", "Responses")}
                            </div>
                            <div
                                style={{
                                    fontSize: 17,
                                    fontWeight: 700,
                                    color: "var(--ds-text)",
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
                                    background: "var(--ds-bg-canvas)",
                                    border: "1px solid var(--ds-border)",
                                    minWidth: 130,
                                }}
                            >
                                <div style={{fontSize: 10.5, color: "var(--ds-text-muted)", marginBottom: 2}}>
                                    {ratingStat.label}
                                </div>
                                <div
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 4,
                                        fontSize: 17,
                                        fontWeight: 700,
                                        color: "var(--ds-text)",
                                        fontVariantNumeric: "tabular-nums",
                                    }}
                                >
                                    <Star size={14} color="var(--ds-warn-dot)" fill="var(--ds-warn-dot)" />
                                    <span>{ratingStat.average.toFixed(1)}</span>
                                    <span style={{fontSize: 11.5, fontWeight: 500, color: "var(--ds-text-muted)"}}>/ 5</span>
                                </div>
                            </div>
                        )}
                    </div>

                    {choiceStat && topChoices.length > 0 && (
                        <div style={{display: "flex", flexDirection: "column", gap: 5}}>
                            <div style={{fontSize: 11, fontWeight: 550, color: "var(--ds-text-secondary)"}}>{choiceStat.label}</div>
                            {topChoices.map(([opt, count]) => (
                                <div key={opt} style={{display: "flex", alignItems: "center", gap: 8, fontSize: 11.5}}>
                                    <span
                                        style={{
                                            width: 110,
                                            flexShrink: 0,
                                            color: "var(--ds-text)",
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
                                            background: "var(--ds-bg-subtle)",
                                            overflow: "hidden",
                                        }}
                                    >
                                        <div
                                            style={{
                                                width: `${Math.round((count / maxChoice) * 100)}%`,
                                                height: "100%",
                                                background: "var(--ds-primary)",
                                            }}
                                        />
                                    </div>
                                    <span
                                        style={{
                                            width: 28,
                                            textAlign: "right",
                                            fontFamily: MONO_FONT,
                                            fontSize: 11,
                                            color: "var(--ds-text-secondary)",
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
                            border: "1px solid var(--ds-border)",
                            borderRadius: 6,
                        }}
                    />
                ) : (
                    <div style={{fontSize: 12, color: "var(--ds-text-muted)"}}>{targetMeta.title}</div>
                )}
            </div>
        );
    }

    return (
        <div
            className="spec-card"
            style={{
                border: "1px solid var(--ds-border)",
                borderRadius: 9,
                background: "var(--ds-bg-surface)",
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
                    background: "var(--ds-bg-canvas)",
                    borderBottom: "1px solid var(--ds-border)",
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
                            background: "var(--ds-bg-subtle)",
                            border: "1px solid var(--ds-border)",
                            color: "var(--ds-text-secondary)",
                            flexShrink: 0,
                        }}
                    >
                        {km.short}
                    </span>
                    <span
                        style={{
                            fontSize: 12.5,
                            fontWeight: 600,
                            color: "var(--ds-text)",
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
                                color: "var(--ds-text-muted)",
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
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                color: "var(--ds-text)",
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
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                color: "var(--ds-text)",
                                fontSize: 11,
                                fontWeight: 500,
                                cursor: "pointer",
                            }}
                        >
                            <span>{t(km.openKo, km.openEn)}</span>
                            <ArrowUpRight size={11} />
                        </button>
                    )}
                    {!readOnly && onRemove && (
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
                                color: "var(--ds-text-muted)",
                                cursor: "pointer",
                            }}
                        >
                            <X size={13} />
                        </button>
                    )}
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
    const [gwtOpen, setGwtOpen] = useState(false);
    const [gwtGiven, setGwtGiven] = useState("");
    const [gwtWhen, setGwtWhen] = useState("");
    const [gwtThen, setGwtThen] = useState("");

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

    const addGwtAc = () => {
        const g = gwtGiven.trim();
        const w = gwtWhen.trim();
        const th = gwtThen.trim();
        if (!g && !w && !th) return;
        const text = `Given ${g || "..."} / When ${w || "..."} / Then ${th || "..."}`;
        const nextId = `ac-${Date.now().toString(36)}-${req.acceptanceCriteria.length + 1}`;
        onUpdate({
            acceptanceCriteria: [...req.acceptanceCriteria, {id: nextId, text, done: false}],
        });
        setGwtGiven("");
        setGwtWhen("");
        setGwtThen("");
        setGwtOpen(false);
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
                border: "1px solid var(--ds-border)",
                borderRadius: 9,
                background: "var(--ds-bg-surface)",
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
                    background: "var(--ds-bg-canvas)",
                    borderBottom: "1px solid var(--ds-bg-subtle)",
                    flexWrap: "wrap",
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                    <span
                        style={{
                            fontFamily: MONO_FONT,
                            fontSize: 11,
                            fontWeight: 650,
                            color: "var(--ds-text)",
                            background: "var(--ds-bg-subtle)",
                            border: "1px solid var(--ds-border)",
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
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-surface)",
                        }}
                    >
                        <User size={10} color="var(--ds-text-muted)" />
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
                                color: "var(--ds-text)",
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
                            color: "var(--ds-text-faint)",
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
                        color: "var(--ds-text)",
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
                        color: "var(--ds-text-secondary)",
                        padding: 0,
                    }}
                />

                {/* Acceptance Criteria */}
                <div
                    style={{
                        paddingTop: 8,
                        borderTop: "1px solid var(--ds-bg-subtle)",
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
                            color: "var(--ds-text-muted)",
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
                                    border: `1px solid ${ac.done ? "var(--ds-primary)" : "var(--ds-border-strong)"}`,
                                    background: ac.done ? "var(--ds-primary)" : "var(--ds-bg-surface)",
                                    color: "var(--ds-primary-fg)",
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
                                    color: ac.done ? "var(--ds-text-faint)" : "var(--ds-text)",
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
                                    color: "var(--ds-text-faint)",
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

                    <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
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
                                border: "1px dashed var(--ds-border-strong)",
                                background: "var(--ds-bg-surface)",
                                color: "var(--ds-text-secondary)",
                                fontSize: 11,
                                fontWeight: 500,
                                cursor: "pointer",
                            }}
                        >
                            <Plus size={11} />
                            <span>{t("AC 추가", "Add AC")}</span>
                        </button>
                        <button
                            type="button"
                            className="spec-btn"
                            data-testid={`spec-req-gwt-btn-${req.reqId}`}
                            onClick={() => setGwtOpen(v => !v)}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                height: 22,
                                padding: "0 8px",
                                borderRadius: 5,
                                border: `1px solid ${gwtOpen ? "var(--ds-primary)" : "var(--ds-border)"}`,
                                background: gwtOpen ? "var(--ds-primary)" : "var(--ds-bg-canvas)",
                                color: gwtOpen ? "var(--ds-primary-fg)" : "var(--ds-text)",
                                fontFamily: MONO_FONT,
                                fontSize: 10.5,
                                fontWeight: 600,
                                cursor: "pointer",
                            }}
                        >
                            <ListChecks size={11} />
                            <span>Given/When/Then</span>
                        </button>
                    </div>

                    {gwtOpen && (
                        <div
                            data-testid={`spec-req-gwt-form-${req.reqId}`}
                            style={{
                                marginTop: 4,
                                padding: "8px 9px",
                                borderRadius: 7,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-canvas)",
                                display: "flex",
                                flexDirection: "column",
                                gap: 6,
                            }}
                        >
                            {(
                                [
                                    {
                                        label: "Given",
                                        value: gwtGiven,
                                        setter: setGwtGiven,
                                        placeholder: t("전제 조건 (예: 로그인된 사용자가)", "Precondition (e.g. authenticated user)"),
                                    },
                                    {
                                        label: "When",
                                        value: gwtWhen,
                                        setter: setGwtWhen,
                                        placeholder: t("행동 (예: 검색 버튼을 클릭하면)", "Action (e.g. clicks Search)"),
                                    },
                                    {
                                        label: "Then",
                                        value: gwtThen,
                                        setter: setGwtThen,
                                        placeholder: t("검증 결과 (예: 200ms 이내 결과 표시)", "Expected outcome (e.g. renders within 200ms)"),
                                    },
                                ] as const
                            ).map(row => (
                                <div key={row.label} style={{display: "flex", alignItems: "center", gap: 6}}>
                                    <span
                                        style={{
                                            width: 44,
                                            flexShrink: 0,
                                            fontFamily: MONO_FONT,
                                            fontSize: 10.5,
                                            fontWeight: 650,
                                            color: "var(--ds-text)",
                                            background: "var(--ds-bg-subtle)",
                                            border: "1px solid var(--ds-border)",
                                            borderRadius: 4,
                                            padding: "2px 0",
                                            textAlign: "center",
                                        }}
                                    >
                                        {row.label}
                                    </span>
                                    <input
                                        type="text"
                                        value={row.value}
                                        onChange={e => row.setter(e.target.value)}
                                        onKeyDown={e => {
                                            if (e.key === "Enter") {
                                                e.preventDefault();
                                                addGwtAc();
                                            }
                                        }}
                                        placeholder={row.placeholder}
                                        style={{
                                            flex: 1,
                                            height: 24,
                                            padding: "0 8px",
                                            borderRadius: 5,
                                            border: "1px solid var(--ds-border)",
                                            background: "var(--ds-bg-surface)",
                                            fontSize: 11.5,
                                            color: "var(--ds-text)",
                                            outline: "none",
                                        }}
                                    />
                                </div>
                            ))}
                            <div style={{display: "flex", justifyContent: "flex-end", gap: 5}}>
                                <button
                                    type="button"
                                    className="spec-btn"
                                    onClick={() => setGwtOpen(false)}
                                    style={{
                                        height: 22,
                                        padding: "0 8px",
                                        borderRadius: 5,
                                        border: "1px solid var(--ds-border)",
                                        background: "var(--ds-bg-surface)",
                                        color: "var(--ds-text-secondary)",
                                        fontSize: 11,
                                        cursor: "pointer",
                                    }}
                                >
                                    {t("취소", "Cancel")}
                                </button>
                                <button
                                    type="button"
                                    className="spec-btn-primary"
                                    onClick={addGwtAc}
                                    disabled={!gwtGiven.trim() && !gwtWhen.trim() && !gwtThen.trim()}
                                    style={{
                                        height: 22,
                                        padding: "0 9px",
                                        borderRadius: 5,
                                        border: "1px solid var(--ds-primary)",
                                        background:
                                            gwtGiven.trim() || gwtWhen.trim() || gwtThen.trim() ? "var(--ds-primary)" : "var(--ds-text-faint)",
                                        color: "var(--ds-primary-fg)",
                                        fontSize: 11,
                                        fontWeight: 550,
                                        cursor:
                                            gwtGiven.trim() || gwtWhen.trim() || gwtThen.trim()
                                                ? "pointer"
                                                : "not-allowed",
                                    }}
                                >
                                    {t("AC 등록", "Add GWT")}
                                </button>
                            </div>
                        </div>
                    )}
                </div>

                {/* Traceability Footer */}
                <div
                    style={{
                        paddingTop: 8,
                        borderTop: "1px solid var(--ds-bg-subtle)",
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
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-canvas)",
                                    color: "var(--ds-text)",
                                    fontFamily: MONO_FONT,
                                    fontSize: 10.5,
                                    cursor: onOpenUnit ? "pointer" : "default",
                                }}
                            >
                                <Link2 size={10} color="var(--ds-info)" />
                                <span>
                                    {req.linkedDbUnitId}#{req.linkedDbRecordId.slice(0, 10)}
                                </span>
                                {onOpenUnit && <ArrowUpRight size={10} color="var(--ds-text-muted)" />}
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
                                    border: "1px dashed var(--ds-border-strong)",
                                    background: "var(--ds-bg-surface)",
                                    color: "var(--ds-text-muted)",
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
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                            }}
                        >
                            <span style={{fontFamily: MONO_FONT, fontSize: 10, color: "var(--ds-text-faint)"}}>KPI</span>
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
                                    color: "var(--ds-text)",
                                }}
                            />
                            {kpiLive && !kpiLive.error && (
                                <span
                                    style={{
                                        fontFamily: MONO_FONT,
                                        fontSize: 10.5,
                                        fontWeight: 600,
                                        color: "var(--ds-success)",
                                        background: "var(--ds-success-bg)",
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
                border: "1px solid var(--ds-border)",
                borderLeft: `3px solid ${st.accent}`,
                borderRadius: 8,
                background: "var(--ds-bg-surface)",
                padding: "10px 12px",
                display: "flex",
                flexDirection: "column",
                gap: 8,
            }}
        >
            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap"}}>
                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                    <Scale size={12} color="var(--ds-text-secondary)" />
                    <span
                        style={{
                            fontFamily: MONO_FONT,
                            fontSize: 11,
                            fontWeight: 650,
                            color: "var(--ds-text)",
                            background: "var(--ds-bg-subtle)",
                            border: "1px solid var(--ds-border)",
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
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-canvas)",
                        }}
                    >
                        <User size={10} color="var(--ds-text-muted)" />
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
                                color: "var(--ds-text)",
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
                            color: "var(--ds-text-faint)",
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
                    color: "var(--ds-text)",
                    background: "transparent",
                    padding: 0,
                }}
            />

            <div style={{display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8}}>
                <div style={{background: "var(--ds-bg-canvas)", border: "1px solid var(--ds-bg-subtle)", borderRadius: 6, padding: "7px 9px"}}>
                    <div style={{fontSize: 10, fontWeight: 600, color: "var(--ds-text-muted)", marginBottom: 3}}>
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
                            color: "var(--ds-text)",
                            padding: 0,
                        }}
                    />
                </div>
                <div style={{background: "var(--ds-bg-canvas)", border: "1px solid var(--ds-bg-subtle)", borderRadius: 6, padding: "7px 9px"}}>
                    <div style={{fontSize: 10, fontWeight: 600, color: "var(--ds-text-muted)", marginBottom: 3}}>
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
                            color: "var(--ds-text)",
                            padding: 0,
                        }}
                    />
                </div>
            </div>

            <div style={{background: "var(--ds-bg-canvas)", border: "1px solid var(--ds-bg-subtle)", borderRadius: 6, padding: "6px 9px"}}>
                <div style={{fontSize: 10, fontWeight: 600, color: "var(--ds-text-muted)", marginBottom: 2}}>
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
                        color: "var(--ds-text-secondary)",
                        padding: 0,
                    }}
                />
            </div>
        </div>
    );
}

/* ──────────────────────────── Project Overview Hub (v1.8.0) ──────────────────────────── */

function ProjectOverviewPanel({
    workspace,
    projectId,
    currentUnitId,
    onSelectSpec,
    onQuickCreateSpec,
    onOpenUnit,
    onMutateProject,
    onBackToEditor,
    onShowToast,
    t,
}: {
    workspace: Workspace;
    projectId: string;
    currentUnitId: string;
    onSelectSpec: (unitId: string) => void;
    onQuickCreateSpec: (template: SpecStandardTemplateKind, targetProjectId: string) => void;
    onOpenUnit?: SpecStageProps["onOpenUnit"];
    onMutateProject: () => void;
    onBackToEditor: () => void;
    onShowToast: (toast: InlineToast) => void;
    t: (ko: string, en: string) => string;
}) {
    const [newRule, setNewRule] = useState("");
    const [newNonGoal, setNewNonGoal] = useState("");

    const bundle = buildProjectContextBundle(workspace, projectId);
    const project = bundle.project;

    if (!project) {
        return (
            <div
                data-testid="spec-project-overview"
                style={{
                    maxWidth: 860,
                    margin: "0 auto",
                    padding: "32px 32px 72px",
                    display: "flex",
                    flexDirection: "column",
                    gap: 16,
                }}
            >
                <div
                    style={{
                        padding: "28px 24px",
                        borderRadius: 10,
                        border: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-canvas)",
                        display: "flex",
                        flexDirection: "column",
                        alignItems: "flex-start",
                        gap: 12,
                    }}
                >
                    <div style={{fontSize: 16, fontWeight: 650, color: "var(--ds-text)"}}>
                        {t("연결된 프로젝트가 없습니다", "No Active Project Linked")}
                    </div>
                    <div style={{fontSize: 13, color: "var(--ds-text-muted)", lineHeight: 1.55}}>
                        {t(
                            "좌측 패널에서 새 프로젝트를 생성하거나 기존 프로젝트에 이 기획서를 연결하면 프로젝트 헌장(Constitution), 전체 기획서 매트릭스, 6앱 자산을 한눈에 관리할 수 있습니다.",
                            "Create or link a project in the left rail to manage Project Constitution guardrails, Non-Goals, all specs, and linked 6-app assets here.",
                        )}
                    </div>
                    <button
                        type="button"
                        className="spec-btn-primary"
                        onClick={onBackToEditor}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 6,
                            height: 30,
                            padding: "0 12px",
                            borderRadius: 6,
                            border: "1px solid var(--ds-primary)",
                            background: "var(--ds-primary)",
                            color: "var(--ds-primary-fg)",
                            fontSize: 12,
                            fontWeight: 550,
                            cursor: "pointer",
                        }}
                    >
                        <ArrowLeft size={12} />
                        <span>{t("기획서 편집으로 돌아가기", "Back to Spec Editor")}</span>
                    </button>
                </div>
            </div>
        );
    }

    const wsProfile = workspace.getWorkspaceProfile();
    const orgConstitution = (wsProfile?.policy.orgConstitution ?? []).filter(Boolean);
    const constitution = Array.isArray(project.constitution) ? project.constitution : [];
    const nonGoals = Array.isArray(project.nonGoals) ? project.nonGoals : [];
    const totalReqs = bundle.specs.reduce((sum, s) => sum + s.reqTotal, 0);
    const verifiedReqs = bundle.specs.reduce((sum, s) => sum + s.reqVerified, 0);
    const avgReadiness =
        bundle.specs.length > 0
            ? Math.round(bundle.specs.reduce((sum, s) => sum + s.readinessScore, 0) / bundle.specs.length)
            : 0;

    const handleAddRule = () => {
        const trimmed = newRule.trim();
        if (!trimmed) return;
        workspace.updateProject(project.id, {constitution: [...constitution, trimmed]});
        setNewRule("");
        onMutateProject();
    };

    const handleDeleteRule = (idx: number) => {
        workspace.updateProject(project.id, {
            constitution: constitution.filter((_, i) => i !== idx),
        });
        onMutateProject();
    };

    const handleAddNonGoal = () => {
        const trimmed = newNonGoal.trim();
        if (!trimmed) return;
        workspace.updateProject(project.id, {nonGoals: [...nonGoals, trimmed]});
        setNewNonGoal("");
        onMutateProject();
    };

    const handleDeleteNonGoal = (idx: number) => {
        workspace.updateProject(project.id, {
            nonGoals: nonGoals.filter((_, i) => i !== idx),
        });
        onMutateProject();
    };

    const handleCopyContextBundle = async () => {
        await copyTextToClipboard(bundle.markdown);
        onShowToast({
            ok: true,
            text: t("프로젝트 컨텍스트 번들 복사됨", "Project context bundle copied"),
        });
    };

    const quickCreateTemplates: Array<{kind: SpecStandardTemplateKind; label: string}> = [
        {kind: "prd", label: "PRD"},
        {kind: "ux_spec", label: "UX Spec"},
        {kind: "rfc", label: "RFC"},
        {kind: "gtm", label: "GTM"},
    ];

    return (
        <div
            data-testid="spec-project-overview"
            style={{
                maxWidth: 880,
                margin: "0 auto",
                padding: "28px 32px 84px",
                display: "flex",
                flexDirection: "column",
                gap: 24,
            }}
        >
            {/* Project Header */}
            <header style={{display: "flex", flexDirection: "column", gap: 12}}>
                <div
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 10,
                        flexWrap: "wrap",
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 7, flexWrap: "wrap"}}>
                        <span
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                height: 24,
                                padding: "0 8px",
                                borderRadius: 6,
                                background: "var(--ds-primary)",
                                color: "var(--ds-primary-fg)",
                                fontFamily: MONO_FONT,
                                fontSize: 11,
                                fontWeight: 700,
                                letterSpacing: "0.03em",
                            }}
                        >
                            {project.key}
                        </span>
                        <span
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                height: 24,
                                padding: "0 8px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-subtle)",
                                color: "var(--ds-text)",
                                fontFamily: MONO_FONT,
                                fontSize: 11,
                                fontWeight: 600,
                            }}
                        >
                            {project.status}
                        </span>
                        {project.owner && (
                            <span
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    height: 24,
                                    padding: "0 8px",
                                    borderRadius: 6,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-surface)",
                                    color: "var(--ds-text)",
                                    fontSize: 11.5,
                                }}
                            >
                                <User size={11} color="var(--ds-text-muted)" />
                                {project.owner}
                            </span>
                        )}
                        {project.targetRelease && (
                            <span
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    height: 24,
                                    padding: "0 8px",
                                    borderRadius: 6,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-surface)",
                                    color: "var(--ds-text)",
                                    fontFamily: MONO_FONT,
                                    fontSize: 11,
                                }}
                            >
                                <Calendar size={11} color="var(--ds-text-muted)" />
                                {project.targetRelease}
                            </span>
                        )}
                    </div>

                    <div style={{display: "flex", alignItems: "center", gap: 6}}>
                        <button
                            type="button"
                            className="spec-btn"
                            onClick={() => void handleCopyContextBundle()}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 5,
                                height: 28,
                                padding: "0 9px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                color: "var(--ds-text)",
                                fontSize: 11.5,
                                fontWeight: 550,
                                cursor: "pointer",
                            }}
                        >
                            <Copy size={12} />
                            <span>{t("프로젝트 컨텍스트 복사", "Copy Context")}</span>
                        </button>
                        <button
                            type="button"
                            className="spec-btn"
                            onClick={onBackToEditor}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 5,
                                height: 28,
                                padding: "0 9px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-canvas)",
                                color: "var(--ds-text)",
                                fontSize: 11.5,
                                fontWeight: 550,
                                cursor: "pointer",
                            }}
                        >
                            <ArrowLeft size={12} />
                            <span>{t("기획서 편집", "Edit Spec")}</span>
                        </button>
                    </div>
                </div>

                <div>
                    <h1
                        style={{
                            margin: 0,
                            fontSize: 24,
                            fontWeight: 700,
                            letterSpacing: "-0.025em",
                            color: "var(--ds-text)",
                            lineHeight: 1.25,
                        }}
                    >
                        {project.name}
                    </h1>
                    {project.description && (
                        <p style={{margin: "6px 0 0", fontSize: 13.5, lineHeight: 1.55, color: "var(--ds-text-muted)"}}>
                            {project.description}
                        </p>
                    )}
                </div>

                {/* KPI Strip (Monochrome 1px cards) */}
                <div
                    style={{
                        display: "grid",
                        gridTemplateColumns: "repeat(auto-fit, minmax(190px, 1fr))",
                        gap: 10,
                        marginTop: 4,
                    }}
                >
                    <div
                        style={{
                            padding: "12px 14px",
                            borderRadius: 8,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-canvas)",
                            display: "flex",
                            flexDirection: "column",
                            gap: 6,
                        }}
                    >
                        <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                            <span style={{fontSize: 11, fontWeight: 600, color: "var(--ds-text-muted)"}}>
                                {t("REQ 검증 진행률", "REQ Completion")}
                            </span>
                            <span
                                style={{
                                    fontFamily: MONO_FONT,
                                    fontSize: 10.5,
                                    color: "var(--ds-text-muted)",
                                    fontVariantNumeric: "tabular-nums",
                                }}
                            >
                                {verifiedReqs}/{totalReqs}
                            </span>
                        </div>
                        <div
                            style={{
                                fontSize: 22,
                                fontWeight: 750,
                                color: "var(--ds-text)",
                                fontVariantNumeric: "tabular-nums",
                                lineHeight: 1,
                            }}
                        >
                            {bundle.aggregateReqCompletion}%
                        </div>
                        <div style={{height: 5, borderRadius: 999, background: "var(--ds-border)", overflow: "hidden"}}>
                            <div
                                style={{
                                    width: `${bundle.aggregateReqCompletion}%`,
                                    height: "100%",
                                    background: "var(--ds-primary)",
                                    transition: "width 180ms ease",
                                }}
                            />
                        </div>
                    </div>

                    <div
                        style={{
                            padding: "12px 14px",
                            borderRadius: 8,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-canvas)",
                            display: "flex",
                            flexDirection: "column",
                            gap: 6,
                        }}
                    >
                        <span style={{fontSize: 11, fontWeight: 600, color: "var(--ds-text-muted)"}}>
                            {t("프로젝트 기획서", "Project Specs")}
                        </span>
                        <div
                            style={{
                                display: "flex",
                                alignItems: "baseline",
                                gap: 8,
                            }}
                        >
                            <span
                                style={{
                                    fontSize: 22,
                                    fontWeight: 750,
                                    color: "var(--ds-text)",
                                    fontVariantNumeric: "tabular-nums",
                                    lineHeight: 1,
                                }}
                            >
                                {bundle.specs.length}
                            </span>
                            <span style={{fontFamily: MONO_FONT, fontSize: 11, color: "var(--ds-text-muted)"}}>
                                {t(`평균 Readiness ${avgReadiness}%`, `Avg ${avgReadiness}% Ready`)}
                            </span>
                        </div>
                    </div>

                    <div
                        style={{
                            padding: "12px 14px",
                            borderRadius: 8,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-canvas)",
                            display: "flex",
                            flexDirection: "column",
                            gap: 6,
                        }}
                    >
                        <span style={{fontSize: 11, fontWeight: 600, color: "var(--ds-text-muted)"}}>
                            {t("연결된 6앱 자산", "Linked 6-App Assets")}
                        </span>
                        <div style={{display: "flex", alignItems: "baseline", gap: 8}}>
                            <span
                                style={{
                                    fontSize: 22,
                                    fontWeight: 750,
                                    color: "var(--ds-text)",
                                    fontVariantNumeric: "tabular-nums",
                                    lineHeight: 1,
                                }}
                            >
                                {bundle.linkedAssets.length}
                            </span>
                            <span style={{fontSize: 11, color: "var(--ds-text-muted)"}}>
                                {t("시트·DB·노트북·보드·슬라이드·폼", "Sheets·DB·NB·Board·Slides·Forms")}
                            </span>
                        </div>
                    </div>
                </div>
            </header>

            {/* Editable Project Constitution (Guardrails) & Non-Goals */}
            <section
                style={{
                    display: "grid",
                    gridTemplateColumns: "repeat(auto-fit, minmax(340px, 1fr))",
                    gap: 14,
                }}
            >
                {/* Constitution */}
                <div
                    data-testid="spec-project-constitution"
                    style={{
                        padding: 16,
                        borderRadius: 9,
                        border: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                        display: "flex",
                        flexDirection: "column",
                        gap: 10,
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8}}>
                        <div style={{display: "flex", alignItems: "center", gap: 6}}>
                            <ShieldCheck size={14} color="var(--ds-text)" />
                            <span style={{fontSize: 13, fontWeight: 650, color: "var(--ds-text)"}}>
                                {t("프로젝트 원칙 (Constitution)", "Project Constitution")}
                            </span>
                        </div>
                        <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "var(--ds-text-muted)"}}>
                            {orgConstitution.length + constitution.length}
                        </span>
                    </div>

                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                        {orgConstitution.map((rule, i) => (
                            <div
                                key={`org-${i}-${rule.slice(0, 16)}`}
                                data-testid="spec-org-constitution-item"
                                title={t(
                                    "전사 워크스페이스 거버넌스에서 자동 상속된 원칙",
                                    "Automatically inherited from organization workspace governance",
                                )}
                                style={{
                                    display: "flex",
                                    alignItems: "flex-start",
                                    justifyContent: "space-between",
                                    gap: 8,
                                    padding: "7px 9px",
                                    borderRadius: 6,
                                    border: "1px solid var(--ds-border-strong)",
                                    background: "var(--ds-bg-subtle)",
                                }}
                            >
                                <div style={{display: "flex", alignItems: "flex-start", gap: 7, minWidth: 0}}>
                                    <Badge tone="dark" mono style={{flexShrink: 0, marginTop: 1}}>
                                        ORG
                                    </Badge>
                                    <span style={{fontSize: 12, lineHeight: 1.48, color: "var(--ds-text)", wordBreak: "break-word"}}>
                                        {rule}
                                    </span>
                                </div>
                                <span
                                    title={t(
                                        "전사 워크스페이스 거버넌스에서 자동 상속된 원칙",
                                        "Automatically inherited from organization workspace governance",
                                    )}
                                    aria-label={t(
                                        "전사 워크스페이스 거버넌스에서 자동 상속된 원칙",
                                        "Automatically inherited from organization workspace governance",
                                    )}
                                    style={{
                                        width: 20,
                                        height: 20,
                                        color: "var(--ds-text-muted)",
                                        display: "inline-flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        flexShrink: 0,
                                    }}
                                >
                                    <Lock size={11} />
                                </span>
                            </div>
                        ))}
                        {constitution.map((rule, i) => (
                            <div
                                key={`${i}-${rule.slice(0, 16)}`}
                                style={{
                                    display: "flex",
                                    alignItems: "flex-start",
                                    justifyContent: "space-between",
                                    gap: 8,
                                    padding: "7px 9px",
                                    borderRadius: 6,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-canvas)",
                                }}
                            >
                                <div style={{display: "flex", alignItems: "flex-start", gap: 7, minWidth: 0}}>
                                    <span
                                        style={{
                                            fontFamily: MONO_FONT,
                                            fontSize: 9.5,
                                            fontWeight: 700,
                                            color: "var(--ds-text)",
                                            background: "var(--ds-bg-subtle)",
                                            border: "1px solid var(--ds-border)",
                                            borderRadius: 4,
                                            padding: "1px 5px",
                                            flexShrink: 0,
                                            marginTop: 1,
                                        }}
                                    >
                                        MUST
                                    </span>
                                    <span style={{fontSize: 12, lineHeight: 1.48, color: "var(--ds-text)", wordBreak: "break-word"}}>
                                        {rule}
                                    </span>
                                </div>
                                <button
                                    type="button"
                                    className="spec-icon-btn"
                                    onClick={() => handleDeleteRule(i)}
                                    aria-label={t("원칙 삭제", "Remove rule")}
                                    style={{
                                        width: 20,
                                        height: 20,
                                        borderRadius: 4,
                                        border: "none",
                                        background: "transparent",
                                        color: "var(--ds-text-muted)",
                                        display: "inline-flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        cursor: "pointer",
                                        flexShrink: 0,
                                    }}
                                >
                                    <X size={12} />
                                </button>
                            </div>
                        ))}
                        {orgConstitution.length === 0 && constitution.length === 0 && (
                            <div style={{fontSize: 12, color: "var(--ds-text-muted)", padding: "4px 2px"}}>
                                {t(
                                    "아직 등록된 프로젝트 불변 원칙(Guardrails)이 없습니다.",
                                    "No project guardrails defined yet.",
                                )}
                            </div>
                        )}
                    </div>

                    <div style={{display: "flex", alignItems: "center", gap: 6, marginTop: "auto", paddingTop: 4}}>
                        <input
                            type="text"
                            data-testid="spec-constitution-input"
                            value={newRule}
                            onChange={e => setNewRule(e.target.value)}
                            onKeyDown={e => {
                                if (e.key === "Enter") {
                                    e.preventDefault();
                                    handleAddRule();
                                }
                            }}
                            placeholder={t("예: 모든 API 응답 P95 < 200ms 유지", "e.g. All API endpoints must stay < 200ms P95")}
                            style={{
                                flex: 1,
                                height: 28,
                                padding: "0 9px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                fontSize: 12,
                                color: "var(--ds-text)",
                                outline: "none",
                            }}
                        />
                        <button
                            type="button"
                            className="spec-btn-primary"
                            data-testid="spec-constitution-add-btn"
                            onClick={handleAddRule}
                            disabled={!newRule.trim()}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                height: 28,
                                padding: "0 10px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-primary)",
                                background: newRule.trim() ? "var(--ds-primary)" : "var(--ds-text-faint)",
                                color: "var(--ds-primary-fg)",
                                fontSize: 11.5,
                                fontWeight: 550,
                                cursor: newRule.trim() ? "pointer" : "not-allowed",
                                flexShrink: 0,
                            }}
                        >
                            <Plus size={11} />
                            <span>{t("원칙 추가", "Add Rule")}</span>
                        </button>
                    </div>
                </div>

                {/* Non-Goals */}
                <div
                    data-testid="spec-project-nongoals"
                    style={{
                        padding: 16,
                        borderRadius: 9,
                        border: "1px solid var(--ds-border)",
                        background: "var(--ds-bg-surface)",
                        display: "flex",
                        flexDirection: "column",
                        gap: 10,
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8}}>
                        <div style={{display: "flex", alignItems: "center", gap: 6}}>
                            <AlertCircle size={14} color="var(--ds-text-secondary)" />
                            <span style={{fontSize: 13, fontWeight: 650, color: "var(--ds-text)"}}>
                                {t("비목표 (Non-Goals)", "Non-Goals (Out of Scope)")}
                            </span>
                        </div>
                        <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "var(--ds-text-muted)"}}>
                            {nonGoals.length}
                        </span>
                    </div>

                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                        {nonGoals.map((ng, i) => (
                            <div
                                key={`${i}-${ng.slice(0, 16)}`}
                                style={{
                                    display: "flex",
                                    alignItems: "flex-start",
                                    justifyContent: "space-between",
                                    gap: 8,
                                    padding: "7px 9px",
                                    borderRadius: 6,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-canvas)",
                                }}
                            >
                                <div style={{display: "flex", alignItems: "flex-start", gap: 7, minWidth: 0}}>
                                    <span
                                        style={{
                                            fontFamily: MONO_FONT,
                                            fontSize: 9.5,
                                            fontWeight: 700,
                                            color: "var(--ds-text-muted)",
                                            background: "var(--ds-bg-subtle)",
                                            border: "1px solid var(--ds-border)",
                                            borderRadius: 4,
                                            padding: "1px 5px",
                                            flexShrink: 0,
                                            marginTop: 1,
                                        }}
                                    >
                                        OUT
                                    </span>
                                    <span style={{fontSize: 12, lineHeight: 1.48, color: "var(--ds-text-secondary)", wordBreak: "break-word"}}>
                                        {ng}
                                    </span>
                                </div>
                                <button
                                    type="button"
                                    className="spec-icon-btn"
                                    onClick={() => handleDeleteNonGoal(i)}
                                    aria-label={t("비목표 삭제", "Remove non-goal")}
                                    style={{
                                        width: 20,
                                        height: 20,
                                        borderRadius: 4,
                                        border: "none",
                                        background: "transparent",
                                        color: "var(--ds-text-muted)",
                                        display: "inline-flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        cursor: "pointer",
                                        flexShrink: 0,
                                    }}
                                >
                                    <X size={12} />
                                </button>
                            </div>
                        ))}
                        {nonGoals.length === 0 && (
                            <div style={{fontSize: 12, color: "var(--ds-text-muted)", padding: "4px 2px"}}>
                                {t(
                                    "이번 릴리즈 범위에서 의도적으로 제외할 항목을 기록하세요.",
                                    "Record explicit out-of-scope items for this release.",
                                )}
                            </div>
                        )}
                    </div>

                    <div style={{display: "flex", alignItems: "center", gap: 6, marginTop: "auto", paddingTop: 4}}>
                        <input
                            type="text"
                            data-testid="spec-nongoal-input"
                            value={newNonGoal}
                            onChange={e => setNewNonGoal(e.target.value)}
                            onKeyDown={e => {
                                if (e.key === "Enter") {
                                    e.preventDefault();
                                    handleAddNonGoal();
                                }
                            }}
                            placeholder={t("예: 외부 Jira 양방향 웹훅 연동 제외", "e.g. No bi-directional Jira webhooks in v1")}
                            style={{
                                flex: 1,
                                height: 28,
                                padding: "0 9px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                                fontSize: 12,
                                color: "var(--ds-text)",
                                outline: "none",
                            }}
                        />
                        <button
                            type="button"
                            className="spec-btn"
                            data-testid="spec-nongoal-add-btn"
                            onClick={handleAddNonGoal}
                            disabled={!newNonGoal.trim()}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                height: 28,
                                padding: "0 10px",
                                borderRadius: 6,
                                border: "1px solid var(--ds-border)",
                                background: newNonGoal.trim() ? "var(--ds-bg-surface)" : "var(--ds-bg-canvas)",
                                color: newNonGoal.trim() ? "var(--ds-text)" : "var(--ds-text-faint)",
                                fontSize: 11.5,
                                fontWeight: 550,
                                cursor: newNonGoal.trim() ? "pointer" : "not-allowed",
                                flexShrink: 0,
                            }}
                        >
                            <Plus size={11} />
                            <span>{t("비목표 추가", "Add Non-Goal")}</span>
                        </button>
                    </div>
                </div>
            </section>

            {/* Project Specs Matrix */}
            <section style={{display: "flex", flexDirection: "column", gap: 10}}>
                <div
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 8,
                        flexWrap: "wrap",
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 7}}>
                        <BookOpen size={14} color="var(--ds-text)" />
                        <span style={{fontSize: 14, fontWeight: 650, color: "var(--ds-text)"}}>
                            {t("프로젝트 기획서 매트릭스", "Project Specs Matrix")}
                        </span>
                        <span style={{fontFamily: MONO_FONT, fontSize: 11, color: "var(--ds-text-muted)"}}>
                            {bundle.specs.length}
                        </span>
                    </div>

                    <div style={{display: "flex", alignItems: "center", gap: 5, flexWrap: "wrap"}}>
                        <span style={{fontSize: 11, color: "var(--ds-text-muted)", marginRight: 2}}>
                            {t("새 기획서:", "Quick Create:")}
                        </span>
                        {quickCreateTemplates.map(item => (
                            <button
                                key={item.kind}
                                type="button"
                                className="spec-btn"
                                onClick={() => onQuickCreateSpec(item.kind, project.id)}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 3,
                                    height: 24,
                                    padding: "0 8px",
                                    borderRadius: 5,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-surface)",
                                    color: "var(--ds-text)",
                                    fontFamily: MONO_FONT,
                                    fontSize: 10.5,
                                    fontWeight: 600,
                                    cursor: "pointer",
                                }}
                            >
                                <Plus size={10} />
                                <span>{item.label}</span>
                            </button>
                        ))}
                    </div>
                </div>

                <div
                    style={{
                        border: "1px solid var(--ds-border)",
                        borderRadius: 9,
                        overflow: "hidden",
                        background: "var(--ds-bg-surface)",
                    }}
                >
                    <table style={{width: "100%", borderCollapse: "collapse", fontSize: 12}}>
                        <thead>
                            <tr style={{background: "var(--ds-bg-canvas)", borderBottom: "1px solid var(--ds-border)"}}>
                                <th
                                    style={{
                                        padding: "8px 12px",
                                        textAlign: "left",
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        color: "var(--ds-text-muted)",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    Key
                                </th>
                                <th
                                    style={{
                                        padding: "8px 12px",
                                        textAlign: "left",
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        color: "var(--ds-text-muted)",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    {t("제목", "Title")}
                                </th>
                                <th
                                    style={{
                                        padding: "8px 10px",
                                        textAlign: "left",
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        color: "var(--ds-text-muted)",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    {t("템플릿", "Template")}
                                </th>
                                <th
                                    style={{
                                        padding: "8px 10px",
                                        textAlign: "left",
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        color: "var(--ds-text-muted)",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    {t("상태", "Status")}
                                </th>
                                <th
                                    style={{
                                        padding: "8px 10px",
                                        textAlign: "left",
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        color: "var(--ds-text-muted)",
                                        textTransform: "uppercase",
                                        width: 128,
                                    }}
                                >
                                    Readiness
                                </th>
                                <th
                                    style={{
                                        padding: "8px 12px",
                                        textAlign: "right",
                                        fontSize: 10.5,
                                        fontWeight: 650,
                                        color: "var(--ds-text-muted)",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    REQ
                                </th>
                            </tr>
                        </thead>
                        <tbody>
                            {bundle.specs.map(s => {
                                const isCurrent = s.unitId === currentUnitId;
                                const stMeta =
                                    s.status in SPEC_STATUS_META
                                        ? SPEC_STATUS_META[s.status as SpecStatus]
                                        : SPEC_STATUS_META.draft;
                                return (
                                    <tr
                                        key={s.unitId}
                                        className="spec-rail-item"
                                        onClick={() => onSelectSpec(s.unitId)}
                                        style={{
                                            borderBottom: "1px solid var(--ds-bg-subtle)",
                                            background: isCurrent ? "var(--ds-bg-canvas)" : "var(--ds-bg-surface)",
                                            cursor: "pointer",
                                        }}
                                    >
                                        <td
                                            style={{
                                                padding: "9px 12px",
                                                fontFamily: MONO_FONT,
                                                fontSize: 11,
                                                fontWeight: 650,
                                                color: "var(--ds-text)",
                                                whiteSpace: "nowrap",
                                            }}
                                        >
                                            {s.specKey}
                                        </td>
                                        <td style={{padding: "9px 12px", fontWeight: 550, color: "var(--ds-text)"}}>
                                            {s.title}
                                        </td>
                                        <td style={{padding: "9px 10px", whiteSpace: "nowrap"}}>
                                            <span
                                                style={{
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 10,
                                                    fontWeight: 650,
                                                    padding: "2px 6px",
                                                    borderRadius: 4,
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-subtle)",
                                                    color: "var(--ds-text)",
                                                }}
                                            >
                                                {formatTemplateBadge(s.templateKind)}
                                            </span>
                                        </td>
                                        <td style={{padding: "9px 10px", whiteSpace: "nowrap"}}>
                                            <span
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 5,
                                                    fontSize: 11,
                                                    color: "var(--ds-text-secondary)",
                                                }}
                                            >
                                                <span
                                                    style={{
                                                        width: 6,
                                                        height: 6,
                                                        borderRadius: 999,
                                                        background: stMeta.dot,
                                                    }}
                                                />
                                                {t(stMeta.ko, stMeta.en)}
                                            </span>
                                        </td>
                                        <td style={{padding: "9px 10px"}}>
                                            <div style={{display: "flex", alignItems: "center", gap: 7}}>
                                                <div
                                                    style={{
                                                        flex: 1,
                                                        height: 5,
                                                        borderRadius: 999,
                                                        background: "var(--ds-bg-subtle)",
                                                        overflow: "hidden",
                                                    }}
                                                >
                                                    <div
                                                        style={{
                                                            width: `${s.readinessScore}%`,
                                                            height: "100%",
                                                            background: "var(--ds-primary)",
                                                        }}
                                                    />
                                                </div>
                                                <span
                                                    style={{
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 11,
                                                        fontWeight: 600,
                                                        color: "var(--ds-text)",
                                                        fontVariantNumeric: "tabular-nums",
                                                        width: 32,
                                                        textAlign: "right",
                                                    }}
                                                >
                                                    {s.readinessScore}%
                                                </span>
                                            </div>
                                        </td>
                                        <td
                                            style={{
                                                padding: "9px 12px",
                                                textAlign: "right",
                                                fontFamily: MONO_FONT,
                                                fontSize: 11,
                                                color: "var(--ds-text-secondary)",
                                                fontVariantNumeric: "tabular-nums",
                                                whiteSpace: "nowrap",
                                            }}
                                        >
                                            {s.reqVerified}/{s.reqTotal}
                                        </td>
                                    </tr>
                                );
                            })}
                            {bundle.specs.length === 0 && (
                                <tr>
                                    <td
                                        colSpan={6}
                                        style={{padding: 18, textAlign: "center", fontSize: 12, color: "var(--ds-text-muted)"}}
                                    >
                                        {t("이 프로젝트에 연결된 기획서가 아직 없습니다.", "No specs in this project yet.")}
                                    </td>
                                </tr>
                            )}
                        </tbody>
                    </table>
                </div>
            </section>

            {/* Linked 6-App Assets */}
            <section style={{display: "flex", flexDirection: "column", gap: 10}}>
                <div style={{display: "flex", alignItems: "center", gap: 7}}>
                    <Table2 size={14} color="var(--ds-text)" />
                    <span style={{fontSize: 14, fontWeight: 650, color: "var(--ds-text)"}}>
                        {t("연결된 6앱 워크스페이스 자산", "Linked 6-App Workspace Assets")}
                    </span>
                    <span style={{fontFamily: MONO_FONT, fontSize: 11, color: "var(--ds-text-muted)"}}>
                        {bundle.linkedAssets.length}
                    </span>
                </div>

                {bundle.linkedAssets.length > 0 ? (
                    <div style={{display: "flex", flexWrap: "wrap", gap: 8}}>
                        {bundle.linkedAssets.map(asset => {
                            const kind = asset.kind as OfficeUnitKind;
                            const km = kindMeta(kind);
                            return (
                                <button
                                    key={asset.unitId}
                                    type="button"
                                    className="spec-btn"
                                    onClick={() => onOpenUnit?.(kind, asset.unitId)}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 7,
                                        height: 32,
                                        padding: "0 11px",
                                        borderRadius: 7,
                                        border: "1px solid var(--ds-border)",
                                        background: "var(--ds-bg-surface)",
                                        color: "var(--ds-text)",
                                        fontSize: 12,
                                        fontWeight: 500,
                                        cursor: onOpenUnit ? "pointer" : "default",
                                    }}
                                >
                                    <KindIcon kind={kind} size={13} color="var(--ds-text-secondary)" />
                                    <span
                                        style={{
                                            fontFamily: MONO_FONT,
                                            fontSize: 9.5,
                                            fontWeight: 650,
                                            padding: "1px 5px",
                                            borderRadius: 4,
                                            background: "var(--ds-bg-subtle)",
                                            border: "1px solid var(--ds-border)",
                                            color: "var(--ds-text-secondary)",
                                        }}
                                    >
                                        {km.short}
                                    </span>
                                    <span>{asset.title}</span>
                                    {onOpenUnit && <ArrowUpRight size={12} color="var(--ds-text-muted)" />}
                                </button>
                            );
                        })}
                    </div>
                ) : (
                    <div
                        style={{
                            padding: "14px 16px",
                            borderRadius: 8,
                            border: "1px dashed var(--ds-border-strong)",
                            background: "var(--ds-bg-canvas)",
                            fontSize: 12,
                            color: "var(--ds-text-muted)",
                        }}
                    >
                        {t(
                            "아직 연결된 시트·DB·노트북·슬라이드·보드·폼 자산이 없습니다.",
                            "No linked Sheets, Databases, Notebooks, Slides, Boards, or Forms yet.",
                        )}
                    </div>
                )}
            </section>
        </div>
    );
}

/* ──────────────────────────── Review / Sign-off Mode View (v1.8.0) ──────────────────────────── */

function SpecReviewView({
    workspace,
    spec,
    lint,
    activeProject,
    sectionChildren,
    staleSignoffSet,
    onExitReview,
    onCopyReviewLink,
    onOpenUnit,
    onRerunNotebook,
    onUpdateSignoff,
    toast,
    t,
}: {
    workspace: Workspace;
    spec: SpecDocument;
    lint: SpecLintReport;
    activeProject: ProjectRecord | null;
    sectionChildren: {
        reqsBySec: Record<string, SpecRequirement[]>;
        embedsBySec: Record<string, SpecEmbed[]>;
        decisionsBySec: Record<string, SpecDecision[]>;
    };
    staleSignoffSet: Set<string>;
    onExitReview: () => void;
    onCopyReviewLink: () => void;
    onOpenUnit?: SpecStageProps["onOpenUnit"];
    onRerunNotebook: (unitId: string) => void;
    onUpdateSignoff: (
        signoff: SpecSignoff,
        nextStatus: SpecSignoffStatus,
        comment: string,
        reviewer: string,
    ) => void;
    toast: InlineToast | null;
    t: (ko: string, en: string) => string;
}) {
    const [commentDrafts, setCommentDrafts] = useState<Record<string, string>>({});
    const [reviewerDrafts, setReviewerDrafts] = useState<Record<string, string>>({});

    const wsProfile = workspace.getWorkspaceProfile();
    const orgConstitution = (wsProfile?.policy.orgConstitution ?? []).filter(Boolean);
    const isPersonalTier = wsProfile?.tier === "personal";
    const enforceSpecSignoff = wsProfile?.policy.enforceSpecSignoff ?? false;
    const statusMeta = SPEC_STATUS_META[spec.header.status];
    const scoreTone = readinessTone(lint.readinessScore);
    const constitution = Array.isArray(activeProject?.constitution) ? activeProject.constitution.filter(Boolean) : [];
    const nonGoals = Array.isArray(activeProject?.nonGoals) ? activeProject.nonGoals.filter(Boolean) : [];

    const approvedRequired = spec.signoffs.filter(
        s => s.required && ((s.status === "approved" && !staleSignoffSet.has(s.signoffId)) || s.status === "waived"),
    ).length;
    const totalRequired = spec.signoffs.filter(s => s.required).length;

    return (
        <div
            data-testid="spec-review-view"
            style={{
                flex: 1,
                minHeight: 0,
                display: "flex",
                flexDirection: "column",
                background: "var(--ds-bg-canvas)",
                color: "var(--ds-text)",
                overflow: "hidden",
                position: "relative",
            }}
        >
            {/* Sticky Slim Top Bar */}
            <div
                style={{
                    height: 44,
                    padding: "0 16px",
                    background: "var(--ds-bg-surface)",
                    borderBottom: "1px solid var(--ds-border)",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 10,
                    flexShrink: 0,
                }}
            >
                <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 24,
                            padding: "0 9px",
                            borderRadius: 999,
                            background: "var(--ds-primary)",
                            color: "var(--ds-primary-fg)",
                            fontSize: 11,
                            fontWeight: 600,
                            flexShrink: 0,
                        }}
                    >
                        <Eye size={11} />
                        <span>{t("리뷰 · 승인 모드", "Review · Sign-off Mode")}</span>
                    </span>
                    <span
                        style={{
                            fontFamily: MONO_FONT,
                            fontSize: 11,
                            fontWeight: 650,
                            padding: "2px 7px",
                            borderRadius: 5,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-subtle)",
                            color: "var(--ds-text)",
                            flexShrink: 0,
                        }}
                    >
                        {spec.header.specKey}
                    </span>
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 24,
                            padding: "0 8px",
                            borderRadius: 999,
                            border: `1px solid ${scoreTone.border}`,
                            background: scoreTone.bg,
                            color: scoreTone.fg,
                            fontSize: 11,
                            fontWeight: 600,
                            fontVariantNumeric: "tabular-nums",
                            flexShrink: 0,
                        }}
                    >
                        <span style={{width: 5, height: 5, borderRadius: 999, background: scoreTone.dot}} />
                        {lint.readinessScore}% Ready
                    </span>
                    {enforceSpecSignoff && (
                        <span data-testid="spec-review-enforce-signoff-badge" style={{display: "inline-flex", flexShrink: 0}}>
                            <Badge tone="warn" dot>
                                {t("승인 게이트 필수 (Company Policy)", "Sign-off Gate Required (Company Policy)")}
                            </Badge>
                        </span>
                    )}
                </div>

                <div style={{display: "flex", alignItems: "center", gap: 6, flexShrink: 0}}>
                    <button
                        type="button"
                        className="spec-btn"
                        data-testid="spec-copy-review-link-btn"
                        onClick={onCopyReviewLink}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 9px",
                            borderRadius: 6,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-surface)",
                            color: "var(--ds-text)",
                            fontSize: 11.5,
                            fontWeight: 550,
                            cursor: "pointer",
                        }}
                    >
                        <Link2 size={12} />
                        <span>{t("리뷰 링크 복사", "Copy Review Link")}</span>
                    </button>
                    <button
                        type="button"
                        className="spec-btn-primary"
                        data-testid="spec-review-mode-toggle"
                        onClick={onExitReview}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 11px",
                            borderRadius: 6,
                            border: "1px solid var(--ds-primary)",
                            background: "var(--ds-primary)",
                            color: "var(--ds-primary-fg)",
                            fontSize: 11.5,
                            fontWeight: 550,
                            cursor: "pointer",
                        }}
                    >
                        <ArrowLeft size={12} />
                        <span>{t("편집 모드로 돌아가기", "Back to Editor")}</span>
                    </button>
                </div>
            </div>

            {toast && (
                <div
                    role="status"
                    style={{
                        position: "absolute",
                        top: 52,
                        right: 18,
                        zIndex: 40,
                        display: "inline-flex",
                        alignItems: "center",
                        gap: 6,
                        height: 28,
                        padding: "0 11px",
                        borderRadius: 7,
                        border: "1px solid var(--ds-border)",
                        background: "var(--ds-primary)",
                        color: "var(--ds-primary-fg)",
                        fontSize: 11.5,
                        fontWeight: 550,
                        boxShadow: "var(--ds-shadow-popover)",
                    }}
                >
                    <span>{toast.text}</span>
                </div>
            )}

            {/* Centered Executive Paper */}
            <div style={{flex: 1, overflowY: "auto", padding: "28px 20px 80px"}}>
                <article
                    style={{
                        maxWidth: 820,
                        margin: "0 auto",
                        background: "var(--ds-bg-surface)",
                        border: "1px solid var(--ds-border)",
                        borderRadius: 12,
                        padding: "34px 38px 42px",
                        display: "flex",
                        flexDirection: "column",
                        gap: 24,
                    }}
                >
                    {/* Project Constitution & Non-Goals Callout Strip */}
                    {(orgConstitution.length > 0 || constitution.length > 0 || nonGoals.length > 0) && (
                        <div
                            data-testid="spec-review-constitution-strip"
                            style={{
                                padding: "12px 15px",
                                borderRadius: 8,
                                border: "1px solid var(--ds-border)",
                                borderLeft: "3px solid var(--ds-primary)",
                                background: "var(--ds-bg-canvas)",
                                display: "flex",
                                flexDirection: "column",
                                gap: 8,
                            }}
                        >
                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                <ShieldCheck size={13} color="var(--ds-text)" />
                                <span style={{fontSize: 11.5, fontWeight: 650, color: "var(--ds-text)"}}>
                                    {t("프로젝트 가드레일 (Constitution & Non-Goals)", "Project Guardrails (Constitution & Non-Goals)")}
                                </span>
                                {activeProject && (
                                    <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "var(--ds-text-muted)"}}>
                                        · {activeProject.key}
                                    </span>
                                )}
                            </div>
                            {(orgConstitution.length > 0 || constitution.length > 0) && (
                                <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                    {orgConstitution.map((rule, i) => (
                                        <div
                                            key={`org-c-${i}`}
                                            data-testid="spec-org-constitution-item"
                                            title={t(
                                                "전사 워크스페이스 거버넌스에서 자동 상속된 원칙",
                                                "Automatically inherited from organization workspace governance",
                                            )}
                                            style={{display: "flex", alignItems: "center", gap: 7, fontSize: 12, color: "var(--ds-text)"}}
                                        >
                                            <Badge tone="dark" mono style={{flexShrink: 0}}>
                                                ORG
                                            </Badge>
                                            <span style={{flex: 1}}>{rule}</span>
                                            <Lock size={11} color="var(--ds-text-muted)" style={{flexShrink: 0}} />
                                        </div>
                                    ))}
                                    {constitution.map((rule, i) => (
                                        <div
                                            key={`c-${i}`}
                                            style={{display: "flex", alignItems: "baseline", gap: 7, fontSize: 12, color: "var(--ds-text)"}}
                                        >
                                            <span
                                                style={{
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 9.5,
                                                    fontWeight: 700,
                                                    color: "var(--ds-text)",
                                                    background: "var(--ds-bg-subtle)",
                                                    border: "1px solid var(--ds-border)",
                                                    borderRadius: 4,
                                                    padding: "0 4px",
                                                    flexShrink: 0,
                                                }}
                                            >
                                                MUST
                                            </span>
                                            <span>{rule}</span>
                                        </div>
                                    ))}
                                </div>
                            )}
                            {nonGoals.length > 0 && (
                                <div style={{display: "flex", flexDirection: "column", gap: 3, paddingTop: 2}}>
                                    <span style={{fontSize: 10.5, fontWeight: 650, color: "var(--ds-text-muted)"}}>
                                        {t("비목표 (Non-Goals)", "Non-Goals")}
                                    </span>
                                    {nonGoals.map((ng, i) => (
                                        <div key={`ng-${i}`} style={{fontSize: 12, color: "var(--ds-text-secondary)", paddingLeft: 6}}>
                                            — {ng}
                                        </div>
                                    ))}
                                </div>
                            )}
                        </div>
                    )}

                    {/* Formatted Read-Only Spec Header */}
                    <header style={{display: "flex", flexDirection: "column", gap: 10}}>
                        <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                            <span
                                style={{
                                    fontFamily: MONO_FONT,
                                    fontSize: 11,
                                    fontWeight: 700,
                                    padding: "2px 8px",
                                    borderRadius: 5,
                                    background: "var(--ds-bg-subtle)",
                                    border: "1px solid var(--ds-border)",
                                    color: "var(--ds-text)",
                                }}
                            >
                                {spec.header.specKey}
                            </span>
                            <span
                                style={{
                                    fontFamily: MONO_FONT,
                                    fontSize: 10.5,
                                    fontWeight: 650,
                                    padding: "2px 7px",
                                    borderRadius: 5,
                                    background: "var(--ds-bg-canvas)",
                                    border: "1px solid var(--ds-border)",
                                    color: "var(--ds-text)",
                                }}
                            >
                                {formatTemplateBadge(spec.header.templateKind)}
                            </span>
                            <span
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    padding: "2px 8px",
                                    borderRadius: 5,
                                    border: `1px solid ${statusMeta.border}`,
                                    background: statusMeta.bg,
                                    color: statusMeta.fg,
                                    fontSize: 11,
                                    fontWeight: 600,
                                }}
                            >
                                <span style={{width: 5, height: 5, borderRadius: 999, background: statusMeta.dot}} />
                                {t(statusMeta.ko, statusMeta.en)}
                            </span>
                            <span
                                style={{
                                    fontFamily: MONO_FONT,
                                    fontSize: 10.5,
                                    fontWeight: 650,
                                    padding: "2px 7px",
                                    borderRadius: 5,
                                    border: "1px solid var(--ds-border)",
                                    background: spec.header.priority === "P0" ? "var(--ds-primary)" : "var(--ds-bg-subtle)",
                                    color: spec.header.priority === "P0" ? "var(--ds-primary-fg)" : "var(--ds-text)",
                                }}
                            >
                                {spec.header.priority}
                            </span>
                            {spec.header.owner && (
                                <span style={{fontSize: 12, color: "var(--ds-text-secondary)"}}>
                                    · {spec.header.owner}
                                </span>
                            )}
                            {spec.header.targetRelease && (
                                <span style={{fontFamily: MONO_FONT, fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                                    · {spec.header.targetRelease}
                                </span>
                            )}
                        </div>

                        <h1
                            style={{
                                margin: 0,
                                fontSize: 26,
                                fontWeight: 750,
                                letterSpacing: "-0.025em",
                                color: "var(--ds-text)",
                                lineHeight: 1.25,
                            }}
                        >
                            {spec.header.title}
                        </h1>

                        {spec.header.summary.trim() && (
                            <p style={{margin: 0, fontSize: 14, lineHeight: 1.65, color: "var(--ds-text-secondary)"}}>
                                {formatBindingDisplay(spec.header.summary)}
                            </p>
                        )}
                    </header>

                    <div style={{height: 1, background: "var(--ds-border)"}} />

                    {/* Read-Only Sections */}
                    <div style={{display: "flex", flexDirection: "column", gap: 24}}>
                        {spec.sections.map((sec, idx) => {
                            const secReqs = sectionChildren.reqsBySec[sec.sectionId] ?? [];
                            const secEmbeds = sectionChildren.embedsBySec[sec.sectionId] ?? [];
                            const secDecisions = sectionChildren.decisionsBySec[sec.sectionId] ?? [];
                            const bindings = extractBindingTokens(sec.body);

                            return (
                                <section
                                    key={sec.sectionId}
                                    style={{
                                        display: "flex",
                                        flexDirection: "column",
                                        gap: 12,
                                        paddingBottom: 20,
                                        borderBottom: "1px solid var(--ds-bg-subtle)",
                                    }}
                                >
                                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                        <span
                                            style={{
                                                fontFamily: MONO_FONT,
                                                fontSize: 11,
                                                fontWeight: 650,
                                                color: "var(--ds-text-muted)",
                                                background: "var(--ds-bg-subtle)",
                                                borderRadius: 4,
                                                padding: "2px 6px",
                                            }}
                                        >
                                            {String(idx + 1).padStart(2, "0")}
                                        </span>
                                        <h2
                                            style={{
                                                margin: 0,
                                                fontSize: 16,
                                                fontWeight: 680,
                                                letterSpacing: "-0.015em",
                                                color: "var(--ds-text)",
                                            }}
                                        >
                                            {sec.title}
                                        </h2>
                                    </div>

                                    {/* Read-only Prose */}
                                    <div
                                        style={{
                                            fontSize: 13.5,
                                            lineHeight: 1.7,
                                            color: sec.body.trim() ? "var(--ds-text)" : "var(--ds-text-faint)",
                                            whiteSpace: "pre-wrap",
                                            paddingLeft: 4,
                                        }}
                                    >
                                        {sec.body.trim()
                                            ? formatBindingDisplay(sec.body)
                                            : t("(내용 미작성)", "(Not filled yet)")}
                                    </div>

                                    {bindings.length > 0 && (
                                        <div style={{display: "flex", flexWrap: "wrap", gap: 6}}>
                                            {bindings.map(b => {
                                                const resolved = resolveSheetBinding(workspace, b.unitId, b.ref, b.format);
                                                return (
                                                    <span
                                                        key={`${b.unitId}!${b.ref}`}
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 5,
                                                            height: 22,
                                                            padding: "0 8px",
                                                            borderRadius: 5,
                                                            border: "1px solid var(--ds-border)",
                                                            background: "var(--ds-bg-canvas)",
                                                            fontFamily: MONO_FONT,
                                                            fontSize: 11,
                                                            color: "var(--ds-text)",
                                                        }}
                                                    >
                                                        <span style={{color: "var(--ds-text-muted)"}}>
                                                            {b.unitId}!{b.ref}
                                                        </span>
                                                        <span>→</span>
                                                        <strong style={{color: "var(--ds-text)"}}>{resolved.value}</strong>
                                                    </span>
                                                );
                                            })}
                                        </div>
                                    )}

                                    {/* Live 6-App Embeds (Read-only) */}
                                    {secEmbeds.length > 0 && (
                                        <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                                            {secEmbeds.map(emb => (
                                                <LiveEmbedCard
                                                    key={emb.embedId}
                                                    workspace={workspace}
                                                    embed={emb}
                                                    onOpenUnit={onOpenUnit}
                                                    onRerunNotebook={onRerunNotebook}
                                                    readOnly
                                                    t={t}
                                                />
                                            ))}
                                        </div>
                                    )}

                                    {/* Read-Only Requirements */}
                                    {secReqs.length > 0 && (
                                        <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                                            {secReqs.map(req => {
                                                const reqSt = REQ_STATUS_META[req.status];
                                                const reqPrio = priorityStyle(req.priority);
                                                return (
                                                    <div
                                                        key={req.reqId}
                                                        style={{
                                                            border: "1px solid var(--ds-border)",
                                                            borderRadius: 8,
                                                            background: "var(--ds-bg-surface)",
                                                            padding: "11px 13px",
                                                            display: "flex",
                                                            flexDirection: "column",
                                                            gap: 7,
                                                        }}
                                                    >
                                                        <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap"}}>
                                                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                                <span
                                                                    style={{
                                                                        fontFamily: MONO_FONT,
                                                                        fontSize: 11,
                                                                        fontWeight: 700,
                                                                        padding: "1px 6px",
                                                                        borderRadius: 4,
                                                                        background: "var(--ds-bg-subtle)",
                                                                        border: "1px solid var(--ds-border)",
                                                                        color: "var(--ds-text)",
                                                                    }}
                                                                >
                                                                    {req.reqId}
                                                                </span>
                                                                <span
                                                                    style={{
                                                                        fontFamily: MONO_FONT,
                                                                        fontSize: 10.5,
                                                                        fontWeight: 650,
                                                                        padding: "1px 6px",
                                                                        borderRadius: 4,
                                                                        background: reqPrio.bg,
                                                                        color: reqPrio.fg,
                                                                        border: `1px solid ${reqPrio.border}`,
                                                                    }}
                                                                >
                                                                    {req.priority}
                                                                </span>
                                                                <span
                                                                    style={{
                                                                        display: "inline-flex",
                                                                        alignItems: "center",
                                                                        gap: 4,
                                                                        fontSize: 11,
                                                                        padding: "1px 7px",
                                                                        borderRadius: 4,
                                                                        background: reqSt.bg,
                                                                        color: reqSt.fg,
                                                                        border: `1px solid ${reqSt.border}`,
                                                                    }}
                                                                >
                                                                    <span style={{width: 5, height: 5, borderRadius: 999, background: reqSt.dot}} />
                                                                    {t(reqSt.ko, reqSt.en)}
                                                                </span>
                                                            </div>
                                                            {req.owner && (
                                                                <span style={{fontSize: 11.5, color: "var(--ds-text-muted)"}}>
                                                                    {req.owner}
                                                                </span>
                                                            )}
                                                        </div>
                                                        <div style={{fontSize: 13.5, fontWeight: 600, color: "var(--ds-text)"}}>
                                                            {req.title}
                                                        </div>
                                                        {req.userStory.trim() && (
                                                            <div style={{fontSize: 12.5, lineHeight: 1.55, color: "var(--ds-text-secondary)"}}>
                                                                {req.userStory}
                                                            </div>
                                                        )}
                                                        {req.acceptanceCriteria.length > 0 && (
                                                            <div
                                                                style={{
                                                                    paddingTop: 6,
                                                                    borderTop: "1px solid var(--ds-bg-subtle)",
                                                                    display: "flex",
                                                                    flexDirection: "column",
                                                                    gap: 4,
                                                                }}
                                                            >
                                                                {req.acceptanceCriteria.map(ac => (
                                                                    <div
                                                                        key={ac.id}
                                                                        style={{
                                                                            display: "flex",
                                                                            alignItems: "flex-start",
                                                                            gap: 7,
                                                                            fontSize: 12,
                                                                            color: ac.done ? "var(--ds-text-muted)" : "var(--ds-text)",
                                                                            textDecoration: ac.done ? "line-through" : "none",
                                                                        }}
                                                                    >
                                                                        <span
                                                                            style={{
                                                                                width: 14,
                                                                                height: 14,
                                                                                borderRadius: 3,
                                                                                border: `1px solid ${ac.done ? "var(--ds-primary)" : "var(--ds-border-strong)"}`,
                                                                                background: ac.done ? "var(--ds-primary)" : "var(--ds-bg-surface)",
                                                                                color: "var(--ds-primary-fg)",
                                                                                display: "inline-flex",
                                                                                alignItems: "center",
                                                                                justifyContent: "center",
                                                                                flexShrink: 0,
                                                                                marginTop: 2,
                                                                            }}
                                                                        >
                                                                            {ac.done && <Check size={9} strokeWidth={3} />}
                                                                        </span>
                                                                        <span>{ac.text}</span>
                                                                    </div>
                                                                ))}
                                                            </div>
                                                        )}
                                                    </div>
                                                );
                                            })}
                                        </div>
                                    )}

                                    {/* Read-Only Decisions */}
                                    {secDecisions.length > 0 && (
                                        <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                                            {secDecisions.map(dec => {
                                                const st = DECISION_STATUS_META[dec.status];
                                                return (
                                                    <div
                                                        key={dec.decisionId}
                                                        style={{
                                                            border: "1px solid var(--ds-border)",
                                                            borderLeft: `3px solid ${st.accent}`,
                                                            borderRadius: 8,
                                                            padding: "10px 12px",
                                                            background: "var(--ds-bg-canvas)",
                                                            display: "flex",
                                                            flexDirection: "column",
                                                            gap: 6,
                                                        }}
                                                    >
                                                        <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                                            <span
                                                                style={{
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 10.5,
                                                                    fontWeight: 700,
                                                                    padding: "1px 6px",
                                                                    borderRadius: 4,
                                                                    background: "var(--ds-bg-surface)",
                                                                    border: "1px solid var(--ds-border)",
                                                                    color: "var(--ds-text)",
                                                                }}
                                                            >
                                                                {dec.decisionId}
                                                            </span>
                                                            <span
                                                                style={{
                                                                    fontSize: 10.5,
                                                                    fontWeight: 600,
                                                                    padding: "1px 6px",
                                                                    borderRadius: 4,
                                                                    background: st.bg,
                                                                    color: st.fg,
                                                                    border: `1px solid ${st.border}`,
                                                                }}
                                                            >
                                                                {t(st.ko, st.en)}
                                                            </span>
                                                            <strong style={{fontSize: 13, color: "var(--ds-text)"}}>
                                                                {dec.title}
                                                            </strong>
                                                        </div>
                                                        {dec.context && (
                                                            <div style={{fontSize: 12, color: "var(--ds-text-secondary)"}}>
                                                                <strong style={{color: "var(--ds-text)"}}>{t("배경: ", "Context: ")}</strong>
                                                                {dec.context}
                                                            </div>
                                                        )}
                                                        {dec.decision && (
                                                            <div style={{fontSize: 12, color: "var(--ds-text)"}}>
                                                                <strong style={{color: "var(--ds-text)"}}>{t("결정: ", "Decision: ")}</strong>
                                                                {dec.decision}
                                                            </div>
                                                        )}
                                                        {dec.consequences && (
                                                            <div style={{fontSize: 12, color: "var(--ds-text-secondary)"}}>
                                                                <strong style={{color: "var(--ds-text)"}}>{t("영향: ", "Consequences: ")}</strong>
                                                                {dec.consequences}
                                                            </div>
                                                        )}
                                                    </div>
                                                );
                                            })}
                                        </div>
                                    )}
                                </section>
                            );
                        })}
                    </div>

                    {/* Interactive Sign-off Panel inside Review Mode */}
                    <section
                        data-testid="spec-review-signoff-panel"
                        style={{
                            padding: 18,
                            borderRadius: 10,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-canvas)",
                            display: "flex",
                            flexDirection: "column",
                            gap: 12,
                        }}
                    >
                        <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8}}>
                            <div style={{display: "flex", alignItems: "center", gap: 7}}>
                                <ShieldCheck size={15} color="var(--ds-text)" />
                                <span style={{fontSize: 14, fontWeight: 680, color: "var(--ds-text)"}}>
                                    {t("이해관계자 승인 (Sign-off)", "Stakeholder Sign-off")}
                                </span>
                            </div>
                            <span
                                style={{
                                    fontFamily: MONO_FONT,
                                    fontSize: 11.5,
                                    fontWeight: 650,
                                    padding: "2px 8px",
                                    borderRadius: 999,
                                    background: "var(--ds-bg-surface)",
                                    border: "1px solid var(--ds-border)",
                                    color: "var(--ds-text)",
                                    fontVariantNumeric: "tabular-nums",
                                }}
                            >
                                {approvedRequired} / {totalRequired} {t("필수 승인", "Required")}
                            </span>
                        </div>

                        {isPersonalTier && !enforceSpecSignoff && (
                            <div
                                data-testid="spec-review-signoff-personal-hint"
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    gap: 7,
                                    padding: "7px 10px",
                                    borderRadius: 7,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-surface)",
                                    fontSize: 11.5,
                                    color: "var(--ds-text-muted)",
                                }}
                            >
                                <Badge tone="neutral">{t("개인 기획 모드", "Personal Planning Mode")}</Badge>
                                <span>
                                    {t(
                                        "개인 워크스페이스에서는 승인이 차단 게이트가 아닌 선택 체크리스트로 동작합니다.",
                                        "In Personal workspaces, sign-offs are optional rather than blocking.",
                                    )}
                                </span>
                            </div>
                        )}

                        <div style={{display: "flex", flexDirection: "column", gap: 9}}>
                            {spec.signoffs.map(s => {
                                const st = SIGNOFF_STATUS_META[s.status];
                                const isStale = staleSignoffSet.has(s.signoffId);
                                const commentVal = commentDrafts[s.signoffId] ?? s.comment;
                                const reviewerVal = reviewerDrafts[s.signoffId] ?? s.reviewer;
                                return (
                                    <div
                                        key={s.signoffId}
                                        data-testid={`spec-review-signoff-${s.role.toLowerCase()}`}
                                        style={{
                                            padding: "11px 13px",
                                            borderRadius: 8,
                                            border: `1px solid ${isStale ? "var(--ds-warn-border)" : "var(--ds-border)"}`,
                                            background: "var(--ds-bg-surface)",
                                            display: "flex",
                                            flexDirection: "column",
                                            gap: 8,
                                        }}
                                    >
                                        <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap"}}>
                                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                <span
                                                    style={{
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 11,
                                                        fontWeight: 700,
                                                        padding: "2px 7px",
                                                        borderRadius: 5,
                                                        background: "var(--ds-bg-subtle)",
                                                        border: "1px solid var(--ds-border)",
                                                        color: "var(--ds-text)",
                                                    }}
                                                >
                                                    {s.role}
                                                </span>
                                                <span
                                                    style={{
                                                        fontSize: 10,
                                                        fontWeight: 600,
                                                        padding: "1px 6px",
                                                        borderRadius: 999,
                                                        background: s.required ? "var(--ds-primary)" : "var(--ds-bg-subtle)",
                                                        color: s.required ? "var(--ds-primary-fg)" : "var(--ds-text-muted)",
                                                    }}
                                                >
                                                    {s.required ? t("필수", "Required") : t("선택", "Optional")}
                                                </span>
                                                <span
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 4,
                                                        fontSize: 11,
                                                        fontWeight: 600,
                                                        padding: "2px 7px",
                                                        borderRadius: 5,
                                                        background: st.bg,
                                                        color: st.fg,
                                                        border: `1px solid ${st.border}`,
                                                    }}
                                                >
                                                    <span style={{width: 5, height: 5, borderRadius: 999, background: st.dot}} />
                                                    {t(st.ko, st.en)}
                                                </span>
                                                {isStale && (
                                                    <span style={{fontSize: 10.5, fontWeight: 600, color: "var(--ds-warn)"}}>
                                                        {t("· 변경 후 재승인 필요", "· Re-approval needed")}
                                                    </span>
                                                )}
                                            </div>
                                            {s.signedRevision > 0 && (
                                                <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "var(--ds-text-faint)"}}>
                                                    r{s.signedRevision}
                                                </span>
                                            )}
                                        </div>

                                        <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                            <input
                                                type="text"
                                                value={reviewerVal}
                                                onChange={e =>
                                                    setReviewerDrafts(prev => ({...prev, [s.signoffId]: e.target.value}))
                                                }
                                                placeholder={t("검토자 이름", "Reviewer name")}
                                                style={{
                                                    width: 130,
                                                    height: 28,
                                                    padding: "0 8px",
                                                    borderRadius: 6,
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-canvas)",
                                                    fontSize: 11.5,
                                                    color: "var(--ds-text)",
                                                    outline: "none",
                                                }}
                                            />
                                            <input
                                                type="text"
                                                value={commentVal}
                                                onChange={e =>
                                                    setCommentDrafts(prev => ({...prev, [s.signoffId]: e.target.value}))
                                                }
                                                placeholder={t("승인 또는 수정 요청 코멘트 (선택)", "Optional review comment...")}
                                                style={{
                                                    flex: 1,
                                                    minWidth: 160,
                                                    height: 28,
                                                    padding: "0 9px",
                                                    borderRadius: 6,
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-surface)",
                                                    fontSize: 11.5,
                                                    color: "var(--ds-text)",
                                                    outline: "none",
                                                }}
                                            />
                                            <button
                                                type="button"
                                                className="spec-btn-primary"
                                                onClick={() => onUpdateSignoff(s, "approved", commentVal, reviewerVal)}
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    height: 28,
                                                    padding: "0 11px",
                                                    borderRadius: 6,
                                                    border: "1px solid var(--ds-primary)",
                                                    background: "var(--ds-primary)",
                                                    color: "var(--ds-primary-fg)",
                                                    fontSize: 11.5,
                                                    fontWeight: 600,
                                                    cursor: "pointer",
                                                }}
                                            >
                                                <Check size={12} />
                                                <span>{t("승인", "Approve")}</span>
                                            </button>
                                            <button
                                                type="button"
                                                className="spec-btn"
                                                onClick={() =>
                                                    onUpdateSignoff(s, "changes_requested", commentVal, reviewerVal)
                                                }
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    gap: 4,
                                                    height: 28,
                                                    padding: "0 10px",
                                                    borderRadius: 6,
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-surface)",
                                                    color: "var(--ds-text)",
                                                    fontSize: 11.5,
                                                    fontWeight: 550,
                                                    cursor: "pointer",
                                                }}
                                            >
                                                <span>{t("수정 요청", "Request Changes")}</span>
                                            </button>
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    </section>
                </article>
            </div>
        </div>
    );
}

/* ──────────────────────────── Clarification Queue Panel (v1.8.0) ──────────────────────────── */

function ClarificationQueuePanel({
    questions,
    onAnswer,
    t,
}: {
    questions: SpecClarificationQuestion[];
    onAnswer: (question: SpecClarificationQuestion, answer: string) => void;
    t: (ko: string, en: string) => string;
}) {
    const [drafts, setDrafts] = useState<Record<string, string>>({});

    const submitQuestion = (q: SpecClarificationQuestion) => {
        const answer = (drafts[q.id] ?? "").trim();
        if (!answer) return;
        onAnswer(q, answer);
        setDrafts(prev => {
            const next = {...prev};
            delete next[q.id];
            return next;
        });
    };

    if (questions.length === 0) {
        return (
            <div
                data-testid="spec-clarify-panel"
                style={{
                    padding: "14px 12px",
                    borderRadius: 8,
                    border: "1px solid var(--ds-border)",
                    background: "var(--ds-bg-surface)",
                    color: "var(--ds-text)",
                    display: "flex",
                    alignItems: "flex-start",
                    gap: 8,
                    fontSize: 12,
                    fontWeight: 550,
                    lineHeight: 1.45,
                }}
            >
                <CheckCircle2 size={15} color="var(--ds-text)" style={{flexShrink: 0, marginTop: 1}} />
                <span>
                    {t(
                        "✓ 모호한 표현 없음 · 모든 필수 항목 명확화 완료",
                        "✓ No ambiguous terms · All required items clarified",
                    )}
                </span>
            </div>
        );
    }

    const totalImpact = questions.reduce((sum, q) => sum + q.impactPoints, 0);

    return (
        <div data-testid="spec-clarify-panel" style={{display: "flex", flexDirection: "column", gap: 9}}>
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    fontSize: 10.5,
                    fontWeight: 650,
                    letterSpacing: "0.04em",
                    color: "var(--ds-text-muted)",
                    textTransform: "uppercase",
                }}
            >
                <span>
                    {t(`모호성 해소 큐 (${questions.length})`, `Clarification Queue (${questions.length})`)}
                </span>
                <span style={{fontFamily: MONO_FONT, color: "var(--ds-text)"}}>+{totalImpact}pt</span>
            </div>

            {questions.map(q => {
                const draft = drafts[q.id] ?? "";
                const sevStyle =
                    q.severity === "error"
                        ? {bg: "var(--ds-primary)", fg: "var(--ds-primary-fg)", border: "var(--ds-primary)", label: "ERROR"}
                        : q.severity === "warning"
                          ? {bg: "var(--ds-bg-subtle)", fg: "var(--ds-text)", border: "var(--ds-border-strong)", label: "WARN"}
                          : {bg: "var(--ds-bg-canvas)", fg: "var(--ds-text-muted)", border: "var(--ds-border)", label: "INFO"};

                return (
                    <div
                        key={q.id}
                        data-testid="spec-clarify-card"
                        style={{
                            padding: "10px 10px",
                            borderRadius: 8,
                            border: "1px solid var(--ds-border)",
                            background: "var(--ds-bg-surface)",
                            display: "flex",
                            flexDirection: "column",
                            gap: 7,
                        }}
                    >
                        <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 5, flexWrap: "wrap"}}>
                            <div style={{display: "flex", alignItems: "center", gap: 4, flexWrap: "wrap"}}>
                                <span
                                    style={{
                                        fontFamily: MONO_FONT,
                                        fontSize: 9.5,
                                        fontWeight: 700,
                                        padding: "1px 5px",
                                        borderRadius: 4,
                                        background: sevStyle.bg,
                                        color: sevStyle.fg,
                                        border: `1px solid ${sevStyle.border}`,
                                    }}
                                >
                                    {sevStyle.label}
                                </span>
                                <span
                                    style={{
                                        fontFamily: MONO_FONT,
                                        fontSize: 9.5,
                                        fontWeight: 650,
                                        padding: "1px 5px",
                                        borderRadius: 4,
                                        background: "var(--ds-bg-canvas)",
                                        color: "var(--ds-text)",
                                        border: "1px solid var(--ds-border)",
                                    }}
                                >
                                    +{q.impactPoints}pt
                                </span>
                                {q.term && (
                                    <span
                                        style={{
                                            fontFamily: MONO_FONT,
                                            fontSize: 10,
                                            fontWeight: 600,
                                            padding: "1px 5px",
                                            borderRadius: 4,
                                            background: "var(--ds-bg-subtle)",
                                            color: "var(--ds-text)",
                                            border: "1px solid var(--ds-border)",
                                        }}
                                    >
                                        &ldquo;{q.term}&rdquo;
                                    </span>
                                )}
                            </div>
                        </div>

                        {q.targetTitle && (
                            <div
                                style={{
                                    fontSize: 10.5,
                                    fontWeight: 600,
                                    color: "var(--ds-text-muted)",
                                    overflow: "hidden",
                                    textOverflow: "ellipsis",
                                    whiteSpace: "nowrap",
                                }}
                            >
                                {q.targetTitle}
                            </div>
                        )}

                        <div style={{fontSize: 11.5, lineHeight: 1.48, color: "var(--ds-text)"}}>
                            {q.question}
                        </div>

                        <div style={{display: "flex", alignItems: "center", gap: 5}}>
                            <input
                                type="text"
                                value={draft}
                                onChange={e => setDrafts(prev => ({...prev, [q.id]: e.target.value}))}
                                onKeyDown={e => {
                                    if (e.key === "Enter") {
                                        e.preventDefault();
                                        submitQuestion(q);
                                    }
                                }}
                                placeholder={q.suggestedFormat}
                                style={{
                                    flex: 1,
                                    minWidth: 0,
                                    height: 26,
                                    padding: "0 8px",
                                    borderRadius: 5,
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-canvas)",
                                    fontSize: 11,
                                    color: "var(--ds-text)",
                                    outline: "none",
                                }}
                            />
                            <button
                                type="button"
                                className="spec-btn-primary"
                                disabled={!draft.trim()}
                                onClick={() => submitQuestion(q)}
                                style={{
                                    height: 26,
                                    padding: "0 9px",
                                    borderRadius: 5,
                                    border: "1px solid var(--ds-primary)",
                                    background: draft.trim() ? "var(--ds-primary)" : "var(--ds-text-faint)",
                                    color: "var(--ds-primary-fg)",
                                    fontSize: 11,
                                    fontWeight: 600,
                                    cursor: draft.trim() ? "pointer" : "not-allowed",
                                    flexShrink: 0,
                                }}
                            >
                                {t("반영", "Apply")}
                            </button>
                        </div>
                    </div>
                );
            })}
        </div>
    );
}

/* ──────────────────────────── Main Component: SpecStage ──────────────────────────── */

export default function SpecStage({workspace, unit, serverConnected = false, onOpenUnit, onMutated}: SpecStageProps) {
    const {locale, t} = useLocale();
    const [rev, setRev] = useState(0);
    const [leftOpen, setLeftOpen] = useState<boolean>(() =>
        typeof window === "undefined"
            ? true
            : serverConnected
              ? window.innerWidth >= 1440
              : window.innerWidth >= 900,
    );
    const [rightOpen, setRightOpen] = useState<boolean>(() =>
        typeof window === "undefined" ? true : window.innerWidth >= 1120,
    );
    const [inspectorTab, setInspectorTab] = useState<InspectorTab>("readiness");
    const [showProjectOverview, setShowProjectOverview] = useState(false);
    const [reviewMode, setReviewMode] = useState<boolean>(() => readReviewModeFromUrl());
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
        setShowProjectOverview(false);
    }, [unit]);

    useEffect(() => {
        if (typeof window === "undefined") return;
        const onPopState = () => {
            setReviewMode(readReviewModeFromUrl());
        };
        window.addEventListener("popstate", onPopState);
        return () => window.removeEventListener("popstate", onPopState);
    }, []);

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
    const clarifications = useMemo(() => facade.getClarificationQuestions(), [facade, rev, unitRev]);
    const projects = useMemo(() => workspace.listProjects(), [workspace, rev, unitRev]);
    const allUnits = useMemo(() => workspace.listUnits(), [workspace, rev, unitRev]);
    const traceGraph = useMemo(
        () => (serverConnected ? {edges: [], backlinksByUnitId: {}} : buildTraceabilityGraph(workspace)),
        [workspace, serverConnected, rev, unitRev],
    );
    const wsProfile = workspace.getWorkspaceProfile();
    const isPersonalTier = wsProfile?.tier === "personal";
    const enforceSpecSignoff = wsProfile?.policy.enforceSpecSignoff ?? false;

    const activeProject: ProjectRecord | null = useMemo(
        () => (spec.header.projectId ? projects.find(p => p.id === spec.header.projectId) ?? null : null),
        [projects, spec.header.projectId],
    );

    const overviewProjectId = useMemo(() => {
        if (projectFilter !== "__all__") return projectFilter;
        return activeProject?.id ?? projects[0]?.id ?? "";
    }, [projectFilter, activeProject, projects]);

    const overviewProject = useMemo(
        () => (overviewProjectId ? projects.find(p => p.id === overviewProjectId) ?? null : null),
        [overviewProjectId, projects],
    );

    const specUnits = useMemo(() => {
        const list = allUnits
            .filter(u => u.kind === "spec")
            .map(u => ({meta: u, info: readSpecMetaQuick(workspace, u, serverConnected, unit.id)}));
        if (projectFilter === "__all__") return list;
        return list.filter(item => item.info.projectId === projectFilter);
    }, [allUnits, workspace, serverConnected, unit.id, projectFilter]);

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

    const toggleReviewMode = useCallback((next?: boolean) => {
        setReviewMode(prev => {
            const resolved = typeof next === "boolean" ? next : !prev;
            if (typeof window !== "undefined" && window.history && typeof window.history.replaceState === "function") {
                try {
                    const url = new URL(window.location.href);
                    if (resolved) {
                        url.searchParams.set("mode", "review");
                    } else {
                        url.searchParams.delete("mode");
                    }
                    window.history.replaceState(window.history.state, "", url.toString());
                } catch {
                    // Ignore history API restrictions
                }
            }
            return resolved;
        });
    }, []);

    const handleCopyReviewLink = useCallback(() => {
        const url = buildReviewUrl();
        void copyTextToClipboard(url);
        showToast({
            ok: true,
            text: t("리뷰 링크 복사됨", "Review link copied"),
        });
    }, [showToast, t]);

    const handleGenerateFlowBoard = () => {
        try {
            const res = facade.generateFlowBoard();
            refresh();
            showToast({
                ok: true,
                text: t(
                    `플로우 보드(${res.nodeCount}노드 · ${res.edgeCount}연결) 생성 및 임베드 완료`,
                    `Generated & embedded Flow Board (${res.nodeCount} nodes · ${res.edgeCount} edges)`,
                ),
                openKind: "board",
                openUnitId: res.boardUnitId,
                openLabel: t("보드로 열기", "Open Board"),
            });
        } catch (err) {
            showToast({ok: false, text: err instanceof Error ? err.message : String(err)});
        }
    };

    const handleCopyAgentBundle = () => {
        try {
            const bundle = facade.buildAgentPromptBundle({includeMcpInstructions: true});
            void copyTextToClipboard(bundle.markdown);
            showToast({
                ok: true,
                text: t("SDD 프롬프트 복사됨 ✓", "SDD prompt copied ✓"),
            });
        } catch (err) {
            showToast({ok: false, text: err instanceof Error ? err.message : String(err)});
        }
    };

    const handleAnswerClarification = (q: SpecClarificationQuestion, answer: string) => {
        try {
            const res = facade.answerClarification({
                questionId: q.id,
                answer,
                targetId: q.targetId,
                term: q.term,
            });
            refresh();
            const delta = res.readinessAfter - res.readinessBefore;
            const sign = delta >= 0 ? `+${delta}` : `${delta}`;
            showToast({
                ok: res.ok,
                text: `Readiness ${res.readinessBefore} → ${res.readinessAfter} (${sign}pt)`,
            });
        } catch (err) {
            showToast({ok: false, text: err instanceof Error ? err.message : String(err)});
        }
    };

    const handleQuickCreateSpecForProject = (template: SpecStandardTemplateKind, targetProjectId: string) => {
        const blueprint = SPEC_TEMPLATES[template];
        const title = locale === "en" ? blueprint.nameEn : blueprint.nameKo;
        const created = workspace.createUnit({kind: "spec", title});
        if (created instanceof DocUnit) {
            const newFacade = new SpecFacade(workspace, created);
            const nextNum = allUnits.filter(u => u.kind === "spec").length + 1;
            newFacade.applyTemplate(template, {
                projectId: targetProjectId,
                specKey: `${blueprint.defaultSpecKeyPrefix}-${String(nextNum).padStart(2, "0")}`,
                title,
                owner: spec.header.owner,
                targetRelease: spec.header.targetRelease,
            });
            setShowProjectOverview(false);
            refresh();
            showToast({
                ok: true,
                text: t(
                    `새 기획서(${formatTemplateBadge(template)})를 생성했습니다`,
                    `Created new ${formatTemplateBadge(template)} spec`,
                ),
            });
            onOpenUnit?.("spec", created.id);
        }
    };

    const handleReviewUpdateSignoff = (
        signoff: SpecSignoff,
        nextStatus: SpecSignoffStatus,
        comment: string,
        reviewer: string,
    ) => {
        facade.setSignoff({
            signoffId: signoff.signoffId,
            role: signoff.role,
            reviewer: reviewer.trim() || signoff.reviewer,
            status: nextStatus,
            required: signoff.required,
            comment,
        });
        refresh();
        const label = nextStatus === "approved" ? t("승인 완료", "Approved") : t("수정 요청됨", "Changes requested");
        showToast({
            ok: true,
            text: `${signoff.role} · ${label}`,
        });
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

    const readinessBadgeTone: BadgeTone =
        lint.readinessScore >= 80 ? "success" : lint.readinessScore >= 60 ? "warn" : "danger";
    const statusMeta = SPEC_STATUS_META[spec.header.status];
    const staleSignoffSet = useMemo(() => new Set(lint.staleSignoffIds), [lint.staleSignoffIds]);
    const availableNewRoles = ALL_SIGNOFF_ROLES.filter(r => !spec.signoffs.some(s => s.role === r));
    const approvedRequiredCount = spec.signoffs.filter(
        s => s.required && ((s.status === "approved" && !staleSignoffSet.has(s.signoffId)) || s.status === "waived"),
    ).length;
    const totalRequiredSignoffs = spec.signoffs.filter(s => s.required).length;
    const pendingSignoffs = spec.signoffs.filter(
        s => s.required && (s.status === "pending" || s.status === "changes_requested" || staleSignoffSet.has(s.signoffId)),
    ).length;

    const domainBars: Array<{key: keyof typeof lint.breakdown; ko: string; en: string; max: number}> = [
        {key: "structure", ko: "구조", en: "Structure", max: 25},
        {key: "metrics", ko: "지표", en: "Metrics", max: 20},
        {key: "requirements", ko: "요구사항", en: "Requirements", max: 25},
        {key: "traceability", ko: "추적성", en: "Traceability", max: 15},
        {key: "governance", ko: "거버넌스", en: "Governance", max: 15},
    ];

    const sharedStyles = (
        <style>{`
            .spec-btn { transition: background-color 120ms ease, border-color 120ms ease, color 120ms ease; }
            .spec-btn:hover { background: var(--ds-bg-hover) !important; border-color: var(--ds-border-strong) !important; }
            .spec-btn-primary { transition: background-color 120ms ease; }
            .spec-btn-primary:hover { background: var(--ds-primary-hover) !important; }
            .spec-icon-btn { transition: background-color 120ms ease, color 120ms ease; }
            .spec-icon-btn:hover { background: var(--ds-bg-hover) !important; color: var(--ds-text) !important; }
            .spec-rail-item { transition: background-color 120ms ease, border-color 120ms ease; }
            .spec-rail-item:hover { background: var(--ds-bg-hover) !important; }
            .spec-card { transition: border-color 140ms ease; }
            .spec-card:hover { border-color: var(--ds-border-strong) !important; }
            .spec-textarea:focus { border-color: var(--ds-border-strong) !important; background: var(--ds-bg-surface) !important; }
            .spec-prop-input {
                border: none;
                outline: none;
                background: transparent;
                border-radius: 6px;
                height: 26px;
                padding: 0 6px;
                font-size: 12px;
                font-weight: 500;
                color: var(--ds-text);
                transition: background-color 110ms ease, box-shadow 110ms ease;
            }
            .spec-prop-input:hover { background: var(--ds-bg-hover); color: var(--ds-text); }
            .spec-prop-input:focus { background: var(--ds-bg-hover); color: var(--ds-text); box-shadow: inset 0 0 0 1px var(--ds-border-strong); }
            .spec-prop-input::placeholder { color: var(--ds-text-faint); font-weight: 400; }
        `}</style>
    );

    if (reviewMode) {
        return (
            <div
                className="spec-stage-root"
                style={{
                    flex: 1,
                    minHeight: 0,
                    display: "flex",
                    flexDirection: "column",
                    background: "var(--ds-bg-canvas)",
                    color: "var(--ds-text)",
                    overflow: "hidden",
                }}
            >
                {sharedStyles}
                <SpecReviewView
                    workspace={workspace}
                    spec={spec}
                    lint={lint}
                    activeProject={activeProject}
                    sectionChildren={sectionChildren}
                    staleSignoffSet={staleSignoffSet}
                    onExitReview={() => toggleReviewMode(false)}
                    onCopyReviewLink={handleCopyReviewLink}
                    onOpenUnit={onOpenUnit}
                    onRerunNotebook={handleRerunNotebook}
                    onUpdateSignoff={handleReviewUpdateSignoff}
                    toast={toast}
                    t={t}
                />
            </div>
        );
    }

    return (
        <div
            className="spec-stage-root"
            style={{
                flex: 1,
                minHeight: 0,
                display: "flex",
                flexDirection: "column",
                background: "var(--ds-bg-surface)",
                color: "var(--ds-text)",
                overflow: "hidden",
                position: "relative",
            }}
        >
            {sharedStyles}

            {/* ──────────── 1. Calm 42px Sub-Toolbar (5 Hierarchical Groups) ──────────── */}
            <Toolbar
                left={
                    <>
                        <Button
                            variant="ghost"
                            size="sm"
                            active={leftOpen}
                            icon={<PanelLeft size={14} />}
                            onClick={() => setLeftOpen(o => !o)}
                            title={
                                leftOpen
                                    ? t("좌측 패널 숨기기", "Hide left rail")
                                    : t("좌측 패널 열기", "Show left rail")
                            }
                        >
                            {t("탐색", "Explorer")}
                        </Button>

                        <ToolbarDivider />

                        <button
                            type="button"
                            onClick={() => {
                                setRightOpen(true);
                                setInspectorTab("readiness");
                            }}
                            title={t("준비도 인스펙터 열기", "Open readiness inspector")}
                            style={{
                                background: "none",
                                border: "none",
                                padding: 0,
                                cursor: "pointer",
                                display: "inline-flex",
                                alignItems: "center",
                            }}
                        >
                            <Badge tone={readinessBadgeTone} dot mono>
                                {lint.readinessScore}% Ready
                            </Badge>
                        </button>

                        <Badge mono>{formatTemplateBadge(spec.header.templateKind)}</Badge>
                    </>
                }
                right={
                    <>
                        <DropdownMenu
                            align="right"
                            width={292}
                            trigger={({open, toggle}) => (
                                <Button
                                    variant="secondary"
                                    size="sm"
                                    active={open}
                                    icon={<Sparkles size={13} />}
                                    rightIcon={<ChevronDown size={12} />}
                                    data-testid="spec-actions-menu"
                                    onClick={toggle}
                                >
                                    {t("생성 · 동기화", "Actions")}
                                </Button>
                            )}
                            items={[
                                {
                                    id: "sync-bindings",
                                    label: t("바인딩·임베드 동기화", "Sync live bindings & embeds"),
                                    icon: <RefreshCw size={13} />,
                                    onSelect: handleSyncBindings,
                                },
                                {
                                    id: "sync-db",
                                    label: t("REQ → Database 동기화", "Sync REQ → Database"),
                                    icon: <Database size={13} />,
                                    onSelect: handleSyncToDb,
                                },
                                {type: "separator"},
                                {
                                    id: "generate-deck",
                                    label: t(
                                        "임원 슬라이드 덱 생성 (Spec → Deck)",
                                        "Generate Executive Deck (Spec → Deck)",
                                    ),
                                    icon: <Presentation size={13} />,
                                    onSelect: handleGenerateDeck,
                                },
                                {
                                    id: "generate-flow-board",
                                    label: t(
                                        "유저 플로우 → 보드 생성 (Flow → Board)",
                                        "Generate Flow Board (Flow → Board)",
                                    ),
                                    icon: <GitBranch size={13} />,
                                    testId: "spec-flow-board-btn",
                                    onSelect: handleGenerateFlowBoard,
                                },
                            ]}
                        />

                        <Button
                            variant="primary"
                            size="sm"
                            icon={<Copy size={13} />}
                            data-testid="spec-copy-agent-bundle-btn"
                            onClick={handleCopyAgentBundle}
                            title={t("AI 코딩 에이전트용 SDD 프롬프트 번들 복사", "Copy SDD Agent Prompt Bundle")}
                        >
                            Agent SDD
                        </Button>

                        <Button
                            variant="secondary"
                            size="sm"
                            icon={<Eye size={13} />}
                            data-testid="spec-review-mode-toggle"
                            onClick={() => toggleReviewMode(true)}
                            title={t("리뷰 및 이해관계자 승인 모드로 전환", "Switch to Review & Sign-off mode")}
                        >
                            {t("리뷰 모드", "Review")}
                        </Button>

                        <DropdownMenu
                            align="right"
                            width={220}
                            trigger={({open, toggle}) => (
                                <IconButton
                                    bordered
                                    active={open}
                                    aria-label={t("더보기", "More actions")}
                                    title={t("더보기", "More actions")}
                                    data-testid="spec-more-menu"
                                    onClick={toggle}
                                >
                                    <MoreHorizontal size={14} />
                                </IconButton>
                            )}
                            items={[
                                {
                                    id: "copy-review-link",
                                    label: t("리뷰 링크 복사", "Copy review link"),
                                    icon: <Link2 size={13} />,
                                    testId: "spec-copy-review-link-btn",
                                    onSelect: handleCopyReviewLink,
                                },
                                {
                                    id: "export-markdown",
                                    label: t("Markdown (.md) 내보내기", "Export Markdown (.md)"),
                                    icon: <Download size={13} />,
                                    onSelect: handleExportMarkdown,
                                },
                            ]}
                        />

                        <ToolbarDivider />

                        <IconButton
                            active={rightOpen}
                            dot={pendingSignoffs > 0 || clarifications.length > 0 ? "warn" : false}
                            aria-label={t("인스펙터", "Inspector")}
                            title={t("인스펙터 토글", "Toggle inspector")}
                            onClick={() => setRightOpen(o => !o)}
                        >
                            <PanelRight size={15} />
                        </IconButton>
                    </>
                }
            />

            {/* Floating Transient Status Toast (never crowds 42px toolbar) */}
            {toast && (
                <div
                    role="status"
                    style={{
                        position: "absolute",
                        top: 48,
                        left: "50%",
                        transform: "translateX(-50%)",
                        zIndex: 45,
                        display: "inline-flex",
                        alignItems: "center",
                        gap: 8,
                        height: 30,
                        padding: "0 12px",
                        borderRadius: 8,
                        border: `1px solid ${toast.ok ? "var(--ds-border)" : "var(--ds-danger-border)"}`,
                        background: toast.ok ? "var(--ds-primary)" : "var(--ds-danger-bg)",
                        color: toast.ok ? "var(--ds-primary-fg)" : "var(--ds-danger)",
                        fontSize: 11.5,
                        fontWeight: 550,
                        maxWidth: 520,
                        boxShadow: "var(--ds-shadow-popover)",
                    }}
                >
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
                                gap: 3,
                                border: "none",
                                background: "transparent",
                                color: toast.ok ? "var(--ds-primary-fg)" : "var(--ds-danger)",
                                fontWeight: 650,
                                fontSize: 11,
                                cursor: "pointer",
                                padding: "0 2px",
                                textDecoration: "underline",
                                flexShrink: 0,
                            }}
                        >
                            <span>{toast.openLabel ?? t("열기", "Open")}</span>
                            <ArrowUpRight size={10} />
                        </button>
                    )}
                </div>
            )}

            {/* ──────────── 3-Pane Workspace Body ──────────── */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden"}}>
                {/* ──────────── 2. Left Rail (256px) ──────────── */}
                {leftOpen && (
                    <aside
                        style={{
                            width: 256,
                            flexShrink: 0,
                            background: "var(--ds-bg-canvas)",
                            borderRight: "1px solid var(--ds-border)",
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
                                        color: "var(--ds-text-muted)",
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
                                        border: "1px solid var(--ds-border)",
                                        background: newProjOpen ? "var(--ds-bg-subtle)" : "var(--ds-bg-surface)",
                                        color: "var(--ds-text)",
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
                                bg="var(--ds-bg-surface)"
                                fg="var(--ds-text)"
                                border="var(--ds-border)"
                                height={30}
                                fontSize={12}
                                fullWidth
                            />

                            {/* Project Hub Overview Toggle */}
                            <button
                                type="button"
                                className={showProjectOverview ? "spec-btn-primary" : "spec-btn"}
                                data-testid="spec-project-overview-btn"
                                onClick={() => setShowProjectOverview(v => !v)}
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                    gap: 6,
                                    height: 30,
                                    padding: "0 9px",
                                    borderRadius: 6,
                                    border: `1px solid ${showProjectOverview ? "var(--ds-primary)" : "var(--ds-border)"}`,
                                    background: showProjectOverview ? "var(--ds-primary)" : "var(--ds-bg-surface)",
                                    color: showProjectOverview ? "var(--ds-primary-fg)" : "var(--ds-text)",
                                    fontSize: 12,
                                    fontWeight: 600,
                                    cursor: "pointer",
                                }}
                            >
                                <span style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                    <Home size={12} />
                                    <span>{t("프로젝트 홈", "Project Overview")}</span>
                                </span>
                                {overviewProject && (
                                    <span
                                        style={{
                                            fontFamily: MONO_FONT,
                                            fontSize: 10,
                                            fontWeight: 650,
                                            padding: "1px 5px",
                                            borderRadius: 4,
                                            background: showProjectOverview ? "var(--ds-primary-hover)" : "var(--ds-bg-subtle)",
                                            color: showProjectOverview ? "var(--ds-primary-fg)" : "var(--ds-text-secondary)",
                                        }}
                                    >
                                        {overviewProject.key}
                                    </span>
                                )}
                            </button>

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
                                        border: "1px dashed var(--ds-border-strong)",
                                        background: "var(--ds-bg-surface)",
                                        color: "var(--ds-text-secondary)",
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
                                        background: "var(--ds-bg-surface)",
                                        border: "1px solid var(--ds-border)",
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
                                            border: "1px solid var(--ds-border)",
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
                                                border: "1px solid var(--ds-border)",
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
                                                border: "1px solid var(--ds-border)",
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
                                            border: "1px solid var(--ds-border)",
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
                                                border: "1px solid var(--ds-border)",
                                                background: "var(--ds-bg-surface)",
                                                color: "var(--ds-text-secondary)",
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
                                                border: "1px solid var(--ds-primary)",
                                                background: newProjName.trim() ? "var(--ds-primary)" : "var(--ds-text-faint)",
                                                color: "var(--ds-primary-fg)",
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
                                        color: "var(--ds-text-muted)",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    {t("기획서 목록", "Specs")}
                                    <span style={{fontFamily: MONO_FONT, color: "var(--ds-text-faint)"}}>{specUnits.length}</span>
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
                                        border: "1px solid var(--ds-border)",
                                        background: newSpecOpen ? "var(--ds-bg-subtle)" : "var(--ds-bg-surface)",
                                        color: "var(--ds-text)",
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
                                        background: "var(--ds-bg-surface)",
                                        border: "1px solid var(--ds-border)",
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
                                                        border: `1px solid ${selected ? "var(--ds-primary)" : "var(--ds-border)"}`,
                                                        background: selected ? "var(--ds-primary)" : "var(--ds-bg-canvas)",
                                                        color: selected ? "var(--ds-primary-fg)" : "var(--ds-text)",
                                                        fontFamily: MONO_FONT,
                                                        fontSize: 10.5,
                                                        fontWeight: 650,
                                                        cursor: "pointer",
                                                        textAlign: "left",
                                                    }}
                                                >
                                                    {formatTemplateBadge(tk)}
                                                </button>
                                            );
                                        })}
                                    </div>
                                    <div style={{fontSize: 11, color: "var(--ds-text-muted)", lineHeight: 1.45}}>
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
                                            border: "1px solid var(--ds-border)",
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
                                                border: "1px solid var(--ds-border)",
                                                background: "var(--ds-bg-surface)",
                                                color: "var(--ds-text-secondary)",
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
                                                border: "1px solid var(--ds-primary)",
                                                background: "var(--ds-primary)",
                                                color: "var(--ds-primary-fg)",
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
                                    const active = !showProjectOverview && meta.id === unit.id;
                                    const st = SPEC_STATUS_META[info.status];
                                    return (
                                        <button
                                            key={meta.id}
                                            type="button"
                                            className="spec-rail-item"
                                            onClick={() => {
                                                setShowProjectOverview(false);
                                                onOpenUnit?.("spec", meta.id);
                                            }}
                                            style={{
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 3,
                                                padding: "7px 9px",
                                                borderRadius: 7,
                                                border: `1px solid ${active ? "var(--ds-border)" : "transparent"}`,
                                                background: active ? "var(--ds-bg-surface)" : "transparent",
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
                                                        color: active ? "var(--ds-text)" : "var(--ds-text-muted)",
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
                                                    color: active ? "var(--ds-text)" : "var(--ds-text-secondary)",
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
                                    <div style={{fontSize: 11.5, color: "var(--ds-text-faint)", padding: "6px 4px"}}>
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
                                        color: "var(--ds-text-muted)",
                                        textTransform: "uppercase",
                                    }}
                                >
                                    {t("워크스페이스 자산 (6앱)", "Workspace Artifacts")}
                                </span>
                                <span style={{fontFamily: MONO_FONT, fontSize: 10.5, color: "var(--ds-text-faint)"}}>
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
                                                            color: "var(--ds-text)",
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
                                                            color: "var(--ds-text-faint)",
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
                                                    border: `1px solid ${alreadyEmbedded ? "var(--ds-border-strong)" : "var(--ds-border)"}`,
                                                    background: "var(--ds-bg-surface)",
                                                    color: alreadyEmbedded ? "var(--ds-text-muted)" : "var(--ds-text)",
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
                                    <div style={{fontSize: 11.5, color: "var(--ds-text-faint)", padding: "4px"}}>
                                        {t("연결 가능한 시트/DB/노트북/슬라이드/보드/폼이 없습니다.", "No companion units in workspace.")}
                                    </div>
                                )}
                            </div>
                        </section>
                    </aside>
                )}

                {/* ──────────── 3. Center Editorial Spec Canvas / Project Overview ──────────── */}
                <main
                    style={{
                        flex: 1,
                        minWidth: 0,
                        overflowY: "auto",
                        background: "var(--ds-bg-surface)",
                    }}
                >
                    {showProjectOverview ? (
                        <ProjectOverviewPanel
                            workspace={workspace}
                            projectId={overviewProjectId}
                            currentUnitId={unit.id}
                            onSelectSpec={specUnitId => {
                                setShowProjectOverview(false);
                                if (specUnitId !== unit.id) {
                                    onOpenUnit?.("spec", specUnitId);
                                }
                            }}
                            onQuickCreateSpec={handleQuickCreateSpecForProject}
                            onOpenUnit={onOpenUnit}
                            onMutateProject={refresh}
                            onBackToEditor={() => setShowProjectOverview(false)}
                            onShowToast={showToast}
                            t={t}
                        />
                    ) : (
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
                        {/* Borderless Linear/Notion Editorial Metadata Header */}
                        <header style={{display: "flex", flexDirection: "column", gap: 10}}>
                            {/* Minimal Eyebrow Row */}
                            <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                                <Badge mono>{spec.header.specKey}</Badge>
                                {activeProject && (
                                    <Badge mono>
                                        <FolderKanban size={10} />
                                        {activeProject.key}
                                    </Badge>
                                )}
                                <span
                                    style={{
                                        fontSize: 11.5,
                                        fontWeight: 500,
                                        color: "var(--ds-text-muted)",
                                    }}
                                >
                                    {spec.header.templateKind in SPEC_TEMPLATES
                                        ? t(
                                              SPEC_TEMPLATES[spec.header.templateKind as SpecStandardTemplateKind]
                                                  .nameKo,
                                              SPEC_TEMPLATES[spec.header.templateKind as SpecStandardTemplateKind]
                                                  .nameEn,
                                          )
                                        : formatTemplateBadge(spec.header.templateKind)}
                                </span>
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
                                    color: "var(--ds-text)",
                                    padding: "4px 0 2px",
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
                                    fontSize: 14,
                                    lineHeight: 1.6,
                                    color: "var(--ds-text-secondary)",
                                    padding: 0,
                                }}
                            />

                            {/* Inline Document Properties Strip */}
                            <div
                                style={{
                                    marginTop: 6,
                                    borderTop: "1px solid var(--ds-border-subtle)",
                                    borderBottom: "1px solid var(--ds-border)",
                                    padding: "8px 0",
                                    display: "flex",
                                    flexWrap: "wrap",
                                    alignItems: "center",
                                    gap: 16,
                                }}
                            >
                                {/* Status */}
                                <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                    <span style={{fontSize: 11.5, color: "var(--ds-text-muted)", fontWeight: 500}}>
                                        {t("상태", "Status")}
                                    </span>
                                    <span style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                        <span
                                            aria-hidden="true"
                                            style={{
                                                width: 7,
                                                height: 7,
                                                borderRadius: 9999,
                                                background: statusMeta.dot,
                                                flexShrink: 0,
                                            }}
                                        />
                                        <Select<SpecStatus>
                                            ghost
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
                                        />
                                    </span>
                                </div>

                                {/* Priority */}
                                <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                    <span style={{fontSize: 11.5, color: "var(--ds-text-muted)", fontWeight: 500}}>
                                        {t("우선순위", "Priority")}
                                    </span>
                                    <Select<SpecPriority>
                                        ghost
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
                                    />
                                </div>

                                {/* Owner */}
                                <div style={{display: "inline-flex", alignItems: "center", gap: 5}}>
                                    <User size={12} color="var(--ds-text-muted)" />
                                    <span style={{fontSize: 11.5, color: "var(--ds-text-muted)", fontWeight: 500}}>
                                        {t("담당자", "Owner")}
                                    </span>
                                    <input
                                        type="text"
                                        className="spec-prop-input"
                                        aria-label={t("담당자", "Owner")}
                                        value={spec.header.owner}
                                        onChange={e => {
                                            facade.setHeader({owner: e.target.value});
                                            refresh();
                                        }}
                                        placeholder={t("미지정", "Unassigned")}
                                        style={{width: 110}}
                                    />
                                </div>

                                {/* Target Release */}
                                <div style={{display: "inline-flex", alignItems: "center", gap: 5}}>
                                    <Calendar size={12} color="var(--ds-text-muted)" />
                                    <span style={{fontSize: 11.5, color: "var(--ds-text-muted)", fontWeight: 500}}>
                                        {t("목표 릴리즈", "Target")}
                                    </span>
                                    <input
                                        type="text"
                                        className="spec-prop-input"
                                        aria-label={t("목표 릴리즈", "Target Release")}
                                        value={spec.header.targetRelease}
                                        onChange={e => {
                                            facade.setHeader({targetRelease: e.target.value});
                                            refresh();
                                        }}
                                        placeholder={t("미지정", "TBD")}
                                        style={{width: 110, fontFamily: MONO_FONT, fontSize: 11.5}}
                                    />
                                </div>
                            </div>
                        </header>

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
                                            borderBottom: "1px solid var(--ds-bg-subtle)",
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
                                                        color: "var(--ds-text-muted)",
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
                                                        color: isSelected ? "var(--ds-text)" : "var(--ds-text-muted)",
                                                        background: "var(--ds-bg-subtle)",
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
                                                        minWidth: 0,
                                                        overflow: "hidden",
                                                        textOverflow: "ellipsis",
                                                        border: "none",
                                                        outline: "none",
                                                        background: "transparent",
                                                        fontSize: 15.5,
                                                        fontWeight: 650,
                                                        letterSpacing: "-0.015em",
                                                        color: "var(--ds-text)",
                                                        padding: "2px 0",
                                                    }}
                                                />

                                                {sec.required ? (
                                                    <Badge tone={isFilled ? "success" : "warn"} dot>
                                                        {isFilled
                                                            ? t("필수 · 완료", "Required · Done")
                                                            : t("필수 · 작성 필요", "Required · Empty")}
                                                    </Badge>
                                                ) : (
                                                    <Badge>{t("선택", "Optional")}</Badge>
                                                )}
                                            </div>

                                            {/* Quick Add Buttons */}
                                            <div style={{display: "flex", alignItems: "center", gap: 2, flexShrink: 0}}>
                                                <Button
                                                    variant="ghost"
                                                    size="xs"
                                                    icon={<Plus size={12} />}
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
                                                >
                                                    REQ
                                                </Button>
                                                <Button
                                                    variant="ghost"
                                                    size="xs"
                                                    icon={<Plus size={12} />}
                                                    onClick={e => {
                                                        e.stopPropagation();
                                                        openEmbedPickerFor(sec.sectionId);
                                                    }}
                                                >
                                                    {t("임베드", "Embed")}
                                                </Button>
                                                <Button
                                                    variant="ghost"
                                                    size="xs"
                                                    icon={<Plus size={12} />}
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
                                                >
                                                    {t("의사결정", "Decision")}
                                                </Button>
                                                {!sec.required && spec.sections.length > 1 && (
                                                    <IconButton
                                                        size="xs"
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            facade.removeSection(sec.sectionId);
                                                            refresh();
                                                        }}
                                                        title={t("섹션 삭제", "Delete section")}
                                                        aria-label={t("섹션 삭제", "Delete section")}
                                                    >
                                                        <Trash2 size={12} />
                                                    </IconButton>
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
                                                        background: isFilled ? "transparent" : "var(--ds-bg-canvas)",
                                                        padding: isFilled ? "4px 6px" : "10px 12px",
                                                        fontSize: 13.5,
                                                        lineHeight: 1.68,
                                                        color: "var(--ds-text)",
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
                                                                                ? "var(--ds-danger-border)"
                                                                                : isStale
                                                                                  ? "var(--ds-warn-border)"
                                                                                  : "var(--ds-success-border)"
                                                                        }`,
                                                                        background: resolved.error
                                                                            ? "var(--ds-danger-bg)"
                                                                            : isStale
                                                                              ? "var(--ds-warn-bg)"
                                                                              : "var(--ds-success-bg)",
                                                                        color: "var(--ds-text)",
                                                                        fontFamily: MONO_FONT,
                                                                        fontSize: 11,
                                                                        cursor: srcMeta && onOpenUnit ? "pointer" : "default",
                                                                    }}
                                                                >
                                                                    <Sparkles
                                                                        size={10}
                                                                        color={
                                                                            resolved.error
                                                                                ? "var(--ds-danger)"
                                                                                : isStale
                                                                                  ? "var(--ds-warn)"
                                                                                  : "var(--ds-success)"
                                                                        }
                                                                    />
                                                                    <span style={{color: "var(--ds-text-secondary)"}}>
                                                                        {b.unitId}!{b.ref}
                                                                    </span>
                                                                    <span style={{color: "var(--ds-text-faint)"}}>→</span>
                                                                    <strong
                                                                        style={{
                                                                            fontWeight: 650,
                                                                            color: resolved.error ? "var(--ds-danger)" : "var(--ds-success)",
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
                                    border: "1px dashed var(--ds-border-strong)",
                                    background: "var(--ds-bg-surface)",
                                    color: "var(--ds-text-secondary)",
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
                    )}
                </main>

                {/* ──────────── 4. Right Rail (332px, 4 Tabs) ──────────── */}
                {rightOpen && (
                    <aside
                        style={{
                            width: 332,
                            flexShrink: 0,
                            background: "var(--ds-bg-canvas)",
                            borderLeft: "1px solid var(--ds-border)",
                            display: "flex",
                            flexDirection: "column",
                            minHeight: 0,
                        }}
                    >
                        {/* 4-Tab Switcher */}
                        <div
                            style={{
                                background: "var(--ds-bg-surface)",
                                borderBottom: "1px solid var(--ds-border)",
                                padding: "8px 10px",
                                flexShrink: 0,
                            }}
                        >
                            <SegmentedControl<InspectorTab>
                                fullWidth
                                ariaLabel={t("인스펙터 탭", "Inspector tabs")}
                                value={inspectorTab}
                                onChange={setInspectorTab}
                                options={[
                                    {value: "readiness", label: t("완성도", "Ready")},
                                    {
                                        value: "clarify",
                                        label: t("모호성", "Clarify"),
                                        badge: clarifications.length > 0 ? clarifications.length : undefined,
                                    },
                                    {value: "trace", label: t("추적성", "Trace")},
                                    {
                                        value: "signoff",
                                        label: t("승인", "Sign-off"),
                                        dot:
                                            lint.staleSignoffIds.length > 0 ||
                                            (enforceSpecSignoff && pendingSignoffs > 0)
                                                ? "warn"
                                                : false,
                                    },
                                ]}
                            />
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
                                            background: "var(--ds-bg-surface)",
                                            border: "1px solid var(--ds-border)",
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
                                                        color: "var(--ds-text)",
                                                        lineHeight: 1,
                                                    }}
                                                >
                                                    {lint.readinessScore}%
                                                </span>
                                                <span style={{fontSize: 11.5, fontWeight: 550, color: "var(--ds-text-muted)"}}>
                                                    {t("Readiness", "Readiness")}
                                                </span>
                                            </div>
                                            <div style={{display: "flex", alignItems: "center", gap: 6, fontFamily: MONO_FONT, fontSize: 10.5}}>
                                                {lint.errorCount > 0 && (
                                                    <span style={{color: "var(--ds-danger)", fontWeight: 600}}>
                                                        {lint.errorCount} ERR
                                                    </span>
                                                )}
                                                {lint.warningCount > 0 && (
                                                    <span style={{color: "var(--ds-warn)", fontWeight: 600}}>
                                                        {lint.warningCount} WARN
                                                    </span>
                                                )}
                                                {lint.errorCount === 0 && lint.warningCount === 0 && (
                                                    <span style={{color: "var(--ds-success)", fontWeight: 600}}>OK</span>
                                                )}
                                            </div>
                                        </div>

                                        {/* Main Primary Progress Bar */}
                                        <div style={{height: 6, borderRadius: 999, background: "var(--ds-bg-subtle)", overflow: "hidden"}}>
                                            <div
                                                style={{
                                                    width: `${lint.readinessScore}%`,
                                                    height: "100%",
                                                    background: "var(--ds-primary)",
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
                                                            <span style={{color: "var(--ds-text-secondary)", fontWeight: 500}}>
                                                                {t(d.ko, d.en)}
                                                            </span>
                                                            <span
                                                                style={{
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 10.5,
                                                                    color: "var(--ds-text-muted)",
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
                                                                background: "var(--ds-bg-subtle)",
                                                                overflow: "hidden",
                                                            }}
                                                        >
                                                            <div
                                                                style={{
                                                                    width: `${pct}%`,
                                                                    height: "100%",
                                                                    background: pct === 100 ? "var(--ds-success-dot)" : "var(--ds-primary)",
                                                                }}
                                                            />
                                                        </div>
                                                    </div>
                                                );
                                            })}
                                        </div>
                                    </div>

                                    {/* Clarification Queue Quick Jump */}
                                    <button
                                        type="button"
                                        className="spec-btn"
                                        onClick={() => setInspectorTab("clarify")}
                                        style={{
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            gap: 8,
                                            padding: "9px 11px",
                                            borderRadius: 8,
                                            border: "1px solid var(--ds-border)",
                                            background: "var(--ds-bg-surface)",
                                            color: "var(--ds-text)",
                                            fontSize: 11.5,
                                            fontWeight: 550,
                                            cursor: "pointer",
                                            textAlign: "left",
                                        }}
                                    >
                                        <span style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                            <HelpCircle size={13} color="var(--ds-text)" />
                                            <span>
                                                {clarifications.length > 0
                                                    ? t(
                                                          `모호성 해소 (${clarifications.length}건 대기)`,
                                                          `Clarify (${clarifications.length} pending)`,
                                                      )
                                                    : t("모호성 해소 완료", "All clarified")}
                                            </span>
                                        </span>
                                        <ChevronRight size={13} color="var(--ds-text-muted)" />
                                    </button>

                                    {/* Quick 1-Click Auto-Fix Bar */}
                                    <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                        <div
                                            style={{
                                                fontSize: 10.5,
                                                fontWeight: 650,
                                                letterSpacing: "0.06em",
                                                color: "var(--ds-text-muted)",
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
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-surface)",
                                                    color: "var(--ds-text)",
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
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-surface)",
                                                    color: "var(--ds-text)",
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
                                                    border: "1px solid var(--ds-border)",
                                                    background: "var(--ds-bg-surface)",
                                                    color: "var(--ds-text)",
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
                                                color: "var(--ds-text-muted)",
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
                                                    border: "1px solid var(--ds-success-border)",
                                                    background: "var(--ds-success-bg)",
                                                    color: "var(--ds-success)",
                                                    display: "flex",
                                                    alignItems: "center",
                                                    gap: 8,
                                                    fontSize: 12,
                                                    fontWeight: 550,
                                                }}
                                            >
                                                <CheckCircle2 size={15} color="var(--ds-success-dot)" />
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
                                                            background: "var(--ds-bg-surface)",
                                                            border: "1px solid var(--ds-border)",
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
                                                                    background: isErr ? "var(--ds-danger-bg)" : "var(--ds-warn-bg)",
                                                                    color: isErr ? "var(--ds-danger)" : "var(--ds-warn)",
                                                                    border: `1px solid ${isErr ? "var(--ds-danger-border)" : "var(--ds-warn-border)"}`,
                                                                }}
                                                            >
                                                                {isErr ? "ERR" : "WARN"}
                                                            </span>
                                                            <span
                                                                style={{
                                                                    fontFamily: MONO_FONT,
                                                                    fontSize: 9.5,
                                                                    color: "var(--ds-text-faint)",
                                                                    overflow: "hidden",
                                                                    textOverflow: "ellipsis",
                                                                    whiteSpace: "nowrap",
                                                                }}
                                                            >
                                                                {issue.code}
                                                            </span>
                                                        </div>
                                                        <div style={{fontSize: 11.5, lineHeight: 1.48, color: "var(--ds-text)"}}>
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
                                                                        border: "1px solid var(--ds-border)",
                                                                        background: "var(--ds-bg-canvas)",
                                                                        color: "var(--ds-text)",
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

                            {/* ─── TAB 2: Interactive Clarification Queue (v1.8.0) ─── */}
                            {inspectorTab === "clarify" && (
                                <ClarificationQueuePanel
                                    questions={clarifications}
                                    onAnswer={handleAnswerClarification}
                                    t={t}
                                />
                            )}

                            {/* ─── TAB 3: Traceability ─── */}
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
                                                color: "var(--ds-text-muted)",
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
                                                    background: "var(--ds-bg-surface)",
                                                    border: "1px solid var(--ds-border)",
                                                    fontSize: 12,
                                                    color: "var(--ds-text-muted)",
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
                                                            background: "var(--ds-bg-surface)",
                                                            border: "1px solid var(--ds-border)",
                                                        }}
                                                    >
                                                        <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                                                            <KindIcon kind={cu.kind} size={14} color={km.dot} />
                                                            <div style={{minWidth: 0}}>
                                                                <div
                                                                    style={{
                                                                        fontSize: 12,
                                                                        fontWeight: 600,
                                                                        color: "var(--ds-text)",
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
                                                                        color: "var(--ds-text-muted)",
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
                                                                    border: "1px solid var(--ds-border)",
                                                                    background: "var(--ds-bg-surface)",
                                                                    color: "var(--ds-text)",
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
                                                color: "var(--ds-text-muted)",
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
                                                        background: "var(--ds-bg-surface)",
                                                        border: "1px solid var(--ds-border)",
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
                                                                background: "var(--ds-bg-subtle)",
                                                                color: "var(--ds-text-secondary)",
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
                                                                    color: "var(--ds-info)",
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
                                                    <div style={{fontSize: 11.5, color: "var(--ds-text-secondary)"}}>{edge.label}</div>
                                                </div>
                                            );
                                        })}
                                    </div>
                                </>
                            )}

                            {/* ─── TAB 3: Sign-off ─── */}
                            {inspectorTab === "signoff" && (
                                <>
                                    {enforceSpecSignoff && (
                                        <div
                                            data-testid="spec-signoff-policy-banner"
                                            style={{
                                                padding: "8px 10px",
                                                borderRadius: 8,
                                                background: "var(--ds-warn-bg)",
                                                border: "1px solid var(--ds-warn-border)",
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 5,
                                            }}
                                        >
                                            <div>
                                                <Badge tone="warn" dot>
                                                    {t("승인 게이트 필수 (Company Policy)", "Sign-off Gate Required (Company Policy)")}
                                                </Badge>
                                            </div>
                                            <span style={{fontSize: 11, color: "var(--ds-warn)", lineHeight: 1.45}}>
                                                {t(
                                                    "전사 거버넌스 정책에 따라 배포 전 필수 역할 승인이 요구됩니다.",
                                                    "Company governance policy requires all required role sign-offs before shipping.",
                                                )}
                                            </span>
                                        </div>
                                    )}

                                    {isPersonalTier && !enforceSpecSignoff && (
                                        <div
                                            data-testid="spec-signoff-personal-hint"
                                            style={{
                                                padding: "8px 10px",
                                                borderRadius: 8,
                                                background: "var(--ds-bg-canvas)",
                                                border: "1px solid var(--ds-border)",
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 4,
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                <Badge tone="neutral">{t("개인 기획 모드", "Personal Planning Mode")}</Badge>
                                            </div>
                                            <span style={{fontSize: 11, color: "var(--ds-text-muted)", lineHeight: 1.45}}>
                                                {t(
                                                    "개인 워크스페이스에서는 승인(Sign-off)이 차단 게이트가 아닌 선택적 체크리스트로 동작합니다.",
                                                    "In Personal workspaces, sign-offs are optional checklists rather than blocking gates.",
                                                )}
                                            </span>
                                        </div>
                                    )}

                                    <div
                                        style={{
                                            padding: "10px 12px",
                                            borderRadius: 8,
                                            background: "var(--ds-bg-surface)",
                                            border: "1px solid var(--ds-border)",
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            fontSize: 12,
                                        }}
                                    >
                                        <span style={{display: "inline-flex", alignItems: "center", gap: 6, fontWeight: 600}}>
                                            <ShieldCheck size={14} color="var(--ds-text)" />
                                            {t("필수 승인 현황", "Required Sign-offs")}
                                        </span>
                                        <span style={{fontFamily: MONO_FONT, fontWeight: 650, color: "var(--ds-text)"}}>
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
                                                    background: "var(--ds-bg-surface)",
                                                    border: `1px solid ${isStale ? "var(--ds-warn-border)" : "var(--ds-border)"}`,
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
                                                                color: "var(--ds-text)",
                                                                background: "var(--ds-bg-subtle)",
                                                                border: "1px solid var(--ds-border)",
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
                                                                border: "1px solid var(--ds-border)",
                                                                background: s.required ? "var(--ds-primary)" : "var(--ds-bg-canvas)",
                                                                color: s.required ? "var(--ds-primary-fg)" : "var(--ds-text-muted)",
                                                                fontSize: 9.5,
                                                                fontWeight: 600,
                                                                cursor: "pointer",
                                                            }}
                                                        >
                                                            {s.required ? t("필수", "Req") : t("선택", "Opt")}
                                                        </button>
                                                    </div>
                                                    {s.signedRevision > 0 && (
                                                        <span style={{fontFamily: MONO_FONT, fontSize: 10, color: "var(--ds-text-faint)"}}>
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
                                                            background: "var(--ds-warn-bg)",
                                                            border: "1px solid var(--ds-warn-border)",
                                                            color: "var(--ds-warn)",
                                                            fontSize: 11,
                                                            fontWeight: 550,
                                                        }}
                                                    >
                                                        <span style={{display: "inline-flex", alignItems: "center", gap: 5}}>
                                                            <AlertTriangle size={12} color="var(--ds-warn)" />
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
                                                                border: "1px solid var(--ds-warn-border)",
                                                                background: "var(--ds-bg-surface)",
                                                                color: "var(--ds-warn)",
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
                                                        border: "1px solid var(--ds-border)",
                                                        background: "var(--ds-bg-canvas)",
                                                        fontSize: 11.5,
                                                        color: "var(--ds-text)",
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
                                                                    border: `1px solid ${active ? meta.border : "var(--ds-border)"}`,
                                                                    background: active ? meta.bg : "var(--ds-bg-surface)",
                                                                    color: active ? meta.fg : "var(--ds-text-muted)",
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
                                                                        background: active ? meta.dot : "var(--ds-border-strong)",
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
                                                        border: "1px solid var(--ds-bg-subtle)",
                                                        background: "var(--ds-bg-surface)",
                                                        fontSize: 11,
                                                        color: "var(--ds-text-secondary)",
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
                                                        border: "1px dashed var(--ds-border-strong)",
                                                        background: "var(--ds-bg-surface)",
                                                        color: "var(--ds-text-secondary)",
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
                                                        background: "var(--ds-bg-surface)",
                                                        border: "1px solid var(--ds-border)",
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
                                                            border: "1px solid var(--ds-primary)",
                                                            background: "var(--ds-primary)",
                                                            color: "var(--ds-primary-fg)",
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
                                                            color: "var(--ds-text-muted)",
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
                            background: "var(--ds-bg-surface)",
                            border: "1px solid var(--ds-border)",
                            boxShadow: "var(--ds-shadow-modal)",
                            overflow: "hidden",
                            display: "flex",
                            flexDirection: "column",
                        }}
                    >
                        <div
                            style={{
                                padding: "12px 16px",
                                borderBottom: "1px solid var(--ds-border)",
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "space-between",
                            }}
                        >
                            <div style={{display: "flex", alignItems: "center", gap: 7}}>
                                <Table2 size={14} color="var(--ds-text)" />
                                <span style={{fontSize: 13.5, fontWeight: 650, color: "var(--ds-text)"}}>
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
                                    color: "var(--ds-text-muted)",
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
                                                border: `1px solid ${active ? "var(--ds-primary)" : "var(--ds-border)"}`,
                                                background: active ? "var(--ds-primary)" : "var(--ds-bg-canvas)",
                                                color: active ? "var(--ds-primary-fg)" : "var(--ds-text-secondary)",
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
                                    border: "1px solid var(--ds-border)",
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
                                                border: `1px solid ${selected ? "var(--ds-primary)" : "transparent"}`,
                                                background: selected ? "var(--ds-bg-subtle)" : "transparent",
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
                                                        color: "var(--ds-text)",
                                                        overflow: "hidden",
                                                        textOverflow: "ellipsis",
                                                        whiteSpace: "nowrap",
                                                    }}
                                                >
                                                    {u.title}
                                                </span>
                                            </div>
                                            <span style={{fontFamily: MONO_FONT, fontSize: 10, color: "var(--ds-text-muted)", flexShrink: 0}}>
                                                {u.id}
                                            </span>
                                        </button>
                                    );
                                })}
                                {embeddableUnits.length === 0 && (
                                    <div style={{padding: 14, textAlign: "center", fontSize: 12, color: "var(--ds-text-faint)"}}>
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
                                            <span style={{fontSize: 11, fontWeight: 550, color: "var(--ds-text-secondary)"}}>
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
                                                <span style={{fontSize: 11, fontWeight: 550, color: "var(--ds-text-secondary)"}}>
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
                                                        border: "1px solid var(--ds-border)",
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
                                borderTop: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-canvas)",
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
                                    border: "1px solid var(--ds-border)",
                                    background: "var(--ds-bg-surface)",
                                    color: "var(--ds-text)",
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
                                    border: "1px solid var(--ds-primary)",
                                    background: embedSelectedUnitId ? "var(--ds-primary)" : "var(--ds-text-faint)",
                                    color: "var(--ds-primary-fg)",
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
