import {Suspense, lazy, useEffect, useMemo, useRef, useState} from "react";
import {
    AlertTriangle,
    BarChart3,
    Bot,
    Building2,
    CalendarRange,
    Check,
    CheckCircle2,
    ChevronDown,
    ClipboardCheck,
    ClipboardList,
    Code2,
    Command,
    Database,
    Download,
    ExternalLink,
    Eye,
    FileText,
    Film,
    Flag,
    FolderOpen,
    Network,
    GitBranch,
    GitPullRequest,
    Globe,
    Home,
    KanbanSquare,
    Layers,
    LayoutGrid,
    LayoutPanelTop,
    Link2,
    Lock,
    LogOut,
    Moon,
    MoreHorizontal,
    PanelLeft,
    Plus,
    Presentation,
    RefreshCw,
    Save,
    Search,
    Settings,
    Sheet,
    ShieldAlert,
    Sparkles,
    Sun,
    User,
    Users,
    Wand2,
    Workflow,
    X,
} from "lucide-react";
import {AIWorkspaceHarness} from "@barocss/office-ai-harness";
import type {EditProposal} from "@barocss/office-ai-harness";
import {buildTraceabilityGraph, createOffice} from "@barocss/office-sdk";
import type {CollabSnapshot, TraceabilityRelation, UnitLintReport, UnitVisualPreview, WorktreeDiffReport} from "@barocss/office-sdk";
import {appendSlide, addChart, addTable, connectSlideObjects, createShapeNode, createTextBoxNode, extractSlideDeck} from "@barocss/office-slide";
import {defaultPolicyForTier} from "@barocss/office-schemas";
import type {
    OfficeUnitMeta,
    TeamspaceRecord,
    UnitClassification,
    WorkspaceAuditAction,
    WorkspaceAuditEntry,
    WorkspaceMember,
    WorkspaceProfile,
    WorkspaceTier,
} from "@barocss/office-schemas";
import {
    DocUnit,
    HttpHubProvider,
    InMemoryHubRegistry,
    SheetUnit,
    Workspace,
} from "@barocss/office-core";
import type {StorageAdapter} from "@barocss/office-core";
import type {AuthUser, AuthWorkspaceItem} from "./components/AuthModal.tsx";
import type {TemplateId} from "./components/ShowcasePage.tsx";
import type {WorkspaceAppKind} from "./components/WorkspaceFilesModal.tsx";
import {WorkspaceSidebar} from "./components/WorkspaceSidebar.tsx";
import {LiveDomainEmbedTray} from "./components/LiveDomainEmbedTray.tsx";
import {useUnitPresence} from "./lib/presence.ts";
import {useLocale} from "./lib/i18n.ts";
import {seedNonDocStarter} from "./lib/non-doc-seed.ts";
import {searchWorkspaceAllDomains} from "./lib/workspace-search.ts";
import {
    claimGuestSnapshotToWorkspace,
    createGuestStorageAdapter,
    extractClaimableGuestSnapshot,
} from "./lib/guest-claim.ts";
import type {PendingGuestClaim} from "./lib/guest-claim.ts";
import {
    KNOWN_WORKSPACE_UNITS,
    WS_ACTIVE_STORAGE_KEY,
    createDefaultWorkspaceProfiles,
    loadWorkspaceProfiles,
    normalizeServerWorkspaceProfile,
    saveWorkspaceProfiles,
} from "./lib/workspace-profiles.ts";
import {Badge, Button, DropdownMenu, IconButton} from "./ui/index.tsx";
import type {DropdownMenuEntry} from "./ui/index.tsx";

const WorkspaceHomeView = lazy(() =>
    import("./components/WorkspaceHomeView.tsx").then(m => ({default: m.WorkspaceHomeView})),
);
const AuthModal = lazy(() => import("./components/AuthModal.tsx"));
const DocStage = lazy(() => import("./components/DocStage.tsx"));
const SheetStage = lazy(() => import("./components/SheetStage.tsx"));
const SlideStage = lazy(() => import("./components/SlideStage.tsx"));
const BoardStage = lazy(() => import("./components/BoardStage.tsx"));
const FormStage = lazy(() => import("./components/FormStage.tsx"));
const DatabaseStage = lazy(() => import("./components/DatabaseStage.tsx"));
const NotebookStage = lazy(() => import("./components/NotebookStage.tsx"));
const SpecStage = lazy(() => import("./components/SpecStage.tsx"));
const WorkflowStage = lazy(() => import("./components/WorkflowStage.tsx"));
const FlagsStage = lazy(() => import("./components/FlagsStage.tsx"));
const ApiSpecStage = lazy(() => import("./components/ApiSpecStage.tsx"));
const TimelineStage = lazy(() => import("./components/TimelineStage.tsx"));
const DiagramStage = lazy(() => import("./components/DiagramStage.tsx"));
const DashboardStage = lazy(() => import("./components/DashboardStage.tsx"));
const DesignStage = lazy(() => import("./components/DesignStage.tsx"));
const IssueTrackerStage = lazy(() => import("./components/IssueTrackerStage.tsx"));
const ScheduleStage = lazy(() => import("./components/ScheduleStage.tsx"));
const WorkspaceFilesModal = lazy(() => import("./components/WorkspaceFilesModal.tsx"));
const WorkspaceCreateModal = lazy(() => import("./components/WorkspaceCreateModal.tsx"));
const WorkspaceSettingsModal = lazy(() => import("./components/WorkspaceSettingsModal.tsx"));
const WorktreeReviewModal = lazy(() => import("./components/WorktreeReviewModal.tsx"));
const MultiAgentPopover = lazy(() => import("./components/MultiAgentPopover.tsx"));
const LandingSite = lazy(() => import("./components/LandingSite.tsx"));
const DocsSite = lazy(() => import("./components/DocsSite.tsx"));
const ShowcasePage = lazy(() => import("./components/ShowcasePage.tsx"));
const ChangelogPage = lazy(() => import("./components/ChangelogPage.tsx"));
const PlaygroundPage = lazy(() => import("./components/PlaygroundPage.tsx"));

const BASE_PATH = (
    ((import.meta as unknown as {env?: {BASE_URL?: string}}).env?.BASE_URL ?? "/")
).replace(/\/+$/, "");

function stripBase(pathname: string): string {
    if (BASE_PATH && pathname.startsWith(BASE_PATH)) {
        const rest = pathname.slice(BASE_PATH.length);
        return rest.startsWith("/") ? rest : `/${rest}`;
    }
    return pathname || "/";
}

function withBase(path: string): string {
    const clean = path.startsWith("/") ? path : `/${path}`;
    return BASE_PATH ? `${BASE_PATH}${clean}` : clean;
}

function isLandingPath(pathname: string): boolean {
    const p = stripBase(pathname);
    return p === "/" || p === "" || p === "/index.html";
}

function parseDocsSlug(pathname: string): string | null {
    const p = stripBase(pathname);
    if (p === "/docs" || p === "/docs/") return "getting-started";
    if (p.startsWith("/docs/")) {
        const slug = p.slice("/docs/".length).replace(/\/+$/, "");
        return slug || "getting-started";
    }
    return null;
}

const IS_APP_BUILD =
    (import.meta as unknown as {env?: {VITE_APP_MODE?: string}}).env?.VITE_APP_MODE === "app";

type SitePageMode = "landing" | "docs" | "showcase" | "changelog" | "playground" | "editor";

function parseSitePageMode(pathname: string): {mode: SitePageMode; docsSlug: string} {
    const p = stripBase(pathname);
    if (IS_APP_BUILD) {
        // Self-hosted app build: root `/` opens the authenticated workspace app directly (never marketing landing)
        const ds = parseDocsSlug(pathname);
        if (ds !== null) return {mode: "docs", docsSlug: ds};
        return {mode: "editor", docsSlug: "getting-started"};
    }
    if (p === "/" || p === "" || p === "/index.html") return {mode: "landing", docsSlug: "getting-started"};
    const ds = parseDocsSlug(pathname);
    if (ds !== null) return {mode: "docs", docsSlug: ds};
    if (p === "/showcase" || p === "/showcase/") return {mode: "showcase", docsSlug: "getting-started"};
    if (p === "/changelog" || p === "/changelog/") return {mode: "changelog", docsSlug: "getting-started"};
    if (p === "/playground" || p === "/playground/") return {mode: "playground", docsSlug: "getting-started"};
    return {mode: "editor", docsSlug: "getting-started"};
}

type AppKind = WorkspaceAppKind;
type SessionMode = "sync" | "local";
export type OfficeLook = "space" | "classic";
export type OfficeTheme = "light" | "dark";

function parseInitialLook(): OfficeLook {
    const param = new URLSearchParams(window.location.search).get("look");
    if (param === "space" || param === "classic") return param;
    const saved = window.localStorage.getItem("doc-office-look");
    if (saved === "space" || saved === "classic") return saved;
    return "space";
}

function parseInitialTheme(): OfficeTheme {
    try {
        const saved = window.localStorage.getItem("doc-office-theme");
        if (saved === "light" || saved === "dark") return saved;
    } catch {
        // Ignore storage errors
    }
    return "light";
}

interface RouteState {
    kind: AppKind;
    unitId: string;
}

interface OfficeRuntime {
    mode: SessionMode;
    serverConnected: boolean;
    ownerWs: Workspace;
    harness: AIWorkspaceHarness;
    storage: StorageAdapter;
}

const DEFAULT_ROUTES: Record<AppKind, {unitId: string; label: string; fileName: string; color: string}> = {
    doc: {unitId: "doc-q4-plan", label: "Docs", fileName: "Q4 제품 전략 보고서", color: "#2563eb"},
    sheet: {unitId: "sheet-q4-rev", label: "Sheets", fileName: "Q4 매출 지표", color: "#059669"},
    slide: {unitId: "slide-exec", label: "Slides", fileName: "임원 보고 덱", color: "#d97706"},
    board: {unitId: "board-strategy", label: "Boards", fileName: "Q4 전략 마인드맵", color: "#7c3aed"},
    form: {unitId: "form-q4-feedback", label: "Forms", fileName: "고객 피드백 · 리드 접수", color: "#09090b"},
    database: {unitId: "db-roadmap", label: "Database", fileName: "제품 로드맵 & CRM", color: "#0284c7"},
    notebook: {unitId: "nb-q4-analysis", label: "Notebook", fileName: "Q4 매출 분석 노트북", color: "#0f766e"},
    spec: {unitId: "spec-q4-search-prd", label: "Specs", fileName: "Q4 AI 검색 기획서 (PRD)", color: "#18181b"},
    workflow: {unitId: "wf-ci-pipeline", label: "Workflow", fileName: "CI/CD 배포 파이프라인", color: "#4f46e5"},
    flags: {unitId: "flags-release", label: "Flags", fileName: "릴리즈 Feature Flags", color: "#059669"},
    api: {unitId: "api-gateway", label: "API Spec", fileName: "Core API 스펙 (OpenAPI 3.1)", color: "#0369a1"},
    timeline: {unitId: "tl-product-launch", label: "Timeline", fileName: "제품 런칭 영상 타임라인", color: "#be185d"},
    diagram: {unitId: "diag-system-arch", label: "Diagram", fileName: "시스템 아키텍처 다이어그램", color: "#6d28d9"},
    dashboard: {unitId: "dash-exec-kpi", label: "Dashboard", fileName: "실시간 KPI 대시보드", color: "#0f766e"},
    design: {unitId: "design-ui-kit", label: "Design", fileName: "UI 디자인 시스템 캔버스", color: "#db2777"},
    issue: {unitId: "issue-sprint-q4", label: "Issues", fileName: "Q4 스프린트 이슈 트래커", color: "#dc2626"},
    schedule: {unitId: "schedule-release", label: "Schedule", fileName: "릴리즈 마스터 일정표", color: "#0284c7"},
};

function unitKindForApp(kind: AppKind): "doc" | "sheet" | "slide" | "form" | "database" | "notebook" | "spec" | "workflow" | "flags" | "api" | "timeline" | "diagram" | "dashboard" | "design" | "issue" | "schedule" {
    if (kind === "board") return "slide";
    return kind;
}

function classifyUnitKind(meta: OfficeUnitMeta): AppKind {
    if (meta.kind === "sheet") return "sheet";
    if (meta.kind === "form") return "form";
    if (meta.kind === "database") return "database";
    if (meta.kind === "notebook") return "notebook";
    if (meta.kind === "spec") return "spec";
    if (meta.kind === "workflow") return "workflow";
    if (meta.kind === "flags") return "flags";
    if (meta.kind === "api") return "api";
    if (meta.kind === "timeline") return "timeline";
    if (meta.kind === "diagram") return "diagram";
    if (meta.kind === "dashboard") return "dashboard";
    if (meta.kind === "design") return "design";
    if (meta.kind === "issue") return "issue";
    if (meta.kind === "schedule") return "schedule";
    if (meta.kind === "slide") return meta.id.startsWith("board-") ? "board" : "slide";
    return meta.id.startsWith("form-") ? "form" : "doc";
}

function parseRoute(pathname: string): RouteState {
    const clean = stripBase(pathname.split(/[?#]/)[0]);
    const m = /^\/(doc|sheet|slide|board|form|database|db|notebook|nb|spec|specs|workflow|wf|flags|api|timeline|tl|diagram|diag|dashboard|dash|design|des|issue|iss|schedule|sch)(?:\/([^/]+))?/.exec(clean);
    if (m) {
        const rawKind = m[1];
        const kind: AppKind =
            rawKind === "db"
                ? "database"
                : rawKind === "nb"
                  ? "notebook"
                  : rawKind === "specs"
                    ? "spec"
                    : rawKind === "wf"
                      ? "workflow"
                      : rawKind === "tl"
                        ? "timeline"
                        : rawKind === "diag"
                          ? "diagram"
                          : rawKind === "dash"
                            ? "dashboard"
                            : rawKind === "des"
                              ? "design"
                              : rawKind === "iss"
                                ? "issue"
                                : rawKind === "sch"
                                  ? "schedule"
                                  : (rawKind as AppKind);
        return {kind, unitId: m[2] ? decodeURIComponent(m[2]) : DEFAULT_ROUTES[kind].unitId};
    }
    return {kind: "doc", unitId: DEFAULT_ROUTES.doc.unitId};
}

function parseExplicitUnitId(pathname: string): string | null {
    const clean = stripBase(pathname.split(/[?#]/)[0]);
    const m = /^\/(doc|sheet|slide|board|form|database|db|notebook|nb|spec|specs|workflow|wf|flags|api|timeline|tl|diagram|diag|dashboard|dash|design|des|issue|iss|schedule|sch)\/([^/]+)/.exec(clean);
    return m && m[2] ? decodeURIComponent(m[2]) : null;
}

const SIDEBAR_STORAGE_KEY = "barocss-office-sidebar-open";

function isWorkspaceHomePath(pathname: string): boolean {
    const clean = stripBase(pathname.split(/[?#]/)[0]).replace(/\/+$/, "");
    return clean === "/workspace" || clean.endsWith("/workspace");
}

function resolveInitialWorkspaceId(profiles: WorkspaceProfile[], pathname: string, search: string): string {
    const validIds = new Set(profiles.map(p => p.id));
    const fallback = validIds.has("ws-team") ? "ws-team" : profiles[0].id;
    const explicitUnitId = parseExplicitUnitId(pathname);
    if (explicitUnitId) {
        const mapped = KNOWN_WORKSPACE_UNITS[explicitUnitId];
        if (mapped && validIds.has(mapped)) return mapped;
    }
    const params = new URLSearchParams(search);
    const wsParam = params.get("ws");
    if (wsParam && validIds.has(wsParam)) return wsParam;

    const viteAppMode = (import.meta as unknown as {env?: {VITE_APP_MODE?: string}}).env?.VITE_APP_MODE;
    const fullMode = viteAppMode === "app" || params.get("appMode") === "full";
    if (!fullMode) return fallback;

    const siteMode = parseSitePageMode(pathname).mode;
    try {
        const saved = window.localStorage.getItem(WS_ACTIVE_STORAGE_KEY);
        if (saved && validIds.has(saved)) {
            if (siteMode !== "editor" || !explicitUnitId) {
                return saved;
            }
        }
    } catch {
        // Ignore storage errors
    }
    return fallback;
}

function isDocEmpty(doc: DocUnit): boolean {
    const children = doc.readModel().children ?? [];
    if (children.length === 0) return true;
    if (children.length > 1) return false;
    const only = children[0];
    return only.type === "paragraph" && (!only.runs || only.runs.length === 0);
}

function seedDocContent(doc: DocUnit): void {
    const h1 = "Q4 제품 전략 보고서";
    const intro =
        "doc-sync CRDT 엔진 위에 ProseMirror 없이 직접 구현한 네이티브 DOM 워드프로세서입니다. 좌측 문서 개요(목차), 상단 리본의 색상·형광펜·표 편집·콜아웃·찾기/바꾸기(⌘F)·DOCX/MD/HTML/인쇄 내보내기를 바로 사용해 보세요.";
    const h2a = "1. 핵심 아키텍처 마일스톤";
    const task1 = "ProseMirror-free 네이티브 DOM 워드 엔진 + A4 페이지네이션 완료";
    const task2 = "외부 AI 채팅(MCP)을 통한 실시간 공동 저작 및 인라인 Diff 승인";
    const h2b = "2. 분기별 KPI 요약 표";
    doc.edit([
        {op: "update", at: [0], attrs: {type: "heading1"}},
        {op: "insert", at: [0, 0], content: h1},
        {op: "split", at: [0, h1.length]},
        {op: "update", at: [1], attrs: {type: "paragraph"}},
        {op: "insert", at: [1, 0], content: intro},
        {op: "split", at: [1, intro.length]},
        {op: "update", at: [2], attrs: {type: "heading2"}},
        {op: "insert", at: [2, 0], content: h2a},
        {op: "split", at: [2, h2a.length]},
        {op: "update", at: [3], attrs: {type: "task", checked: true}},
        {op: "insert", at: [3, 0], content: task1},
        {op: "split", at: [3, task1.length]},
        {op: "update", at: [4], attrs: {type: "task", checked: false}},
        {op: "insert", at: [4, 0], content: task2},
        {op: "split", at: [4, task2.length]},
        {op: "update", at: [5], attrs: {type: "heading2"}},
        {op: "insert", at: [5, 0], content: h2b},
        {
            op: "insert",
            at: [6],
            content: [
                {
                    type: "callout",
                    attrs: {tone: "info", icon: "sparkle"},
                    children: [
                        {
                            type: "paragraph",
                            runs: [{text: "안내: 아래 표의 셀을 클릭하면 상단에 표 전용 편집 바가 열리며 Tab 키로 셀 간 이동할 수 있습니다.", marks: {}}],
                        },
                    ],
                },
                {
                    type: "table",
                    attrs: {header: true},
                    children: [
                        {
                            type: "row",
                            children: [
                                {type: "cell", children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "제품 영역", marks: {bold: true}}]}]}]},
                                {type: "cell", children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "렌더링 엔진", marks: {bold: true}}]}]}]},
                                {type: "cell", children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "상태", marks: {bold: true}}]}]}]},
                            ],
                        },
                        {
                            type: "row",
                            children: [
                                {type: "cell", children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "Docs", marks: {}}]}]}]},
                                {type: "cell", children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "Native DOM + A4 Pagination", marks: {}}]}]}]},
                                {type: "cell", attrs: {backgroundColor: "#ecfdf5"}, children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "고도화 완료", marks: {color: "#059669", bold: true}}]}]}]},
                            ],
                        },
                        {
                            type: "row",
                            children: [
                                {type: "cell", children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "Sheets", marks: {}}]}]}]},
                                {type: "cell", children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "Canvas 2D + Safe AST Formula", marks: {}}]}]}]},
                                {type: "cell", attrs: {backgroundColor: "#eff6ff"}, children: [{type: "cell-body", children: [{type: "paragraph", runs: [{text: "운영 가능", marks: {color: "#2563eb", bold: true}}]}]}]},
                            ],
                        },
                    ],
                },
            ],
        },
    ]);
}

function seedSheetContent(sheet: SheetUnit): void {
    sheet.setCell(0, 0, {value: "제품군", bold: true, fill: "#f1f5f9"});
    sheet.setCell(0, 1, {value: "Q4 매출 (원)", bold: true, fill: "#f1f5f9", align: "right"});
    sheet.setCell(0, 2, {value: "매출 비중", bold: true, fill: "#f1f5f9", align: "right"});
    sheet.setCell(0, 3, {value: "목표 대비", bold: true, fill: "#f1f5f9", align: "center"});

    sheet.setCell(1, 0, {value: "Docs Word Engine"});
    sheet.setCell(1, 1, {value: 48000000, numberFormat: "currency", condFormat: "databar"});
    sheet.setCell(1, 2, {formula: "=B2/$B$5", numberFormat: "percent"});
    sheet.setCell(1, 3, {formula: '=IF(B2 >= 40000000, "초과 달성", "진행 중")', align: "center", textColor: "#059669", bold: true, validation: "list:초과 달성|진행 중|미달"});

    sheet.setCell(2, 0, {value: "Sheets Canvas"});
    sheet.setCell(2, 1, {value: 35000000, numberFormat: "currency", condFormat: "databar"});
    sheet.setCell(2, 2, {formula: "=B3/$B$5", numberFormat: "percent"});
    sheet.setCell(2, 3, {formula: '=IF(B3 >= 40000000, "초과 달성", "진행 중")', align: "center", textColor: "#d97706", validation: "list:초과 달성|진행 중|미달"});

    sheet.setCell(3, 0, {value: "Enterprise Sync"});
    sheet.setCell(3, 1, {value: 62000000, numberFormat: "currency", condFormat: "databar"});
    sheet.setCell(3, 2, {formula: "=B4/$B$5", numberFormat: "percent"});
    sheet.setCell(3, 3, {formula: '=IF(B4 >= 40000000, "초과 달성", "진행 중")', align: "center", textColor: "#059669", bold: true, validation: "list:초과 달성|진행 중|미달"});

    sheet.setCell(4, 0, {value: "합계 (SUM)", bold: true, fill: "#eff6ff"});
    sheet.setCell(4, 1, {formula: "=SUM(B2:B4)", bold: true, fill: "#eff6ff", numberFormat: "currency", note: "안전 AST 수식 엔진 실시간 계산"});
    sheet.setCell(4, 2, {formula: "=SUM(C2:C4)", bold: true, fill: "#eff6ff", numberFormat: "percent"});
    sheet.setCell(4, 3, {formula: '=IF(B5 >= 120000000, "목표 달성", "미달")', bold: true, fill: "#eff6ff", align: "center", textColor: "#2563eb"});

    sheet.setCell(5, 0, {value: "평균 (AVG)", bold: true, fill: "#f8fafc"});
    sheet.setCell(5, 1, {formula: "=ROUND(AVERAGE(B2:B4), 0)", bold: true, fill: "#f8fafc", numberFormat: "currency"});
    sheet.setCell(5, 2, {formula: '=COUNTIF(B2:B4, ">=40000000") & "개 초과"', fill: "#f8fafc", align: "right", textColor: "#475569"});
    sheet.setCell(5, 3, {formula: '=IFERROR(VLOOKUP("Docs Word Engine", A2:D4, 4), "-")', fill: "#f8fafc", align: "center"});
}

function seedSlideContent(slide: DocUnit): void {
    const createStyledTextBox = (cfg: {
        text: string;
        frame: {x: number; y: number; width: number; height: number; z?: number};
        fontSize: number;
        textColor?: string;
        textAlign?: "left" | "center" | "right";
        bold?: boolean;
    }) => {
        const node = createTextBoxNode({
            text: cfg.text,
            frame: cfg.frame,
            bold: cfg.bold,
        });
        node.attrs = {
            ...(node.attrs ?? {}),
            fontSize: cfg.fontSize,
            textAlign: cfg.textAlign ?? "left",
            textColor: cfg.textColor ?? "#18181b",
        };
        return node;
    };

    // Slide 1: Executive Cover (Swiss-Minimal Design System v1)
    appendSlide(slide, {
        title: "2026 Q4 사업 실적 및 전략",
        background: "#ffffff",
        notes: "2026 Q4 BaroCSS Office 임원 보고 표지 — 하단 총 매출 KPI는 sheet-q4-rev!B5와 실시간 연동됩니다.",
        objects: [
            createShapeNode({
                kind: "rectangle",
                frame: {x: 0, y: 0, width: 1280, height: 6, z: 1},
                fill: "#18181b",
                stroke: "#18181b",
                strokeWidth: 0,
                radius: 0,
                label: "",
            }),
            createStyledTextBox({
                text: "2026 Q4 · EXECUTIVE BRIEF",
                frame: {x: 80, y: 96, width: 640, height: 34, z: 10},
                fontSize: 13,
                textColor: "#71717a",
                bold: true,
            }),
            createStyledTextBox({
                text: "BaroCSS Office Q4 사업 실적 및 전략",
                frame: {x: 80, y: 150, width: 1120, height: 112, z: 11},
                fontSize: 44,
                textColor: "#09090b",
                bold: true,
            }),
            createStyledTextBox({
                text: "단일 doc-sync CRDT 코어 위에 8개 도메인 앱과 AI Harness를 결합한 협업 워크스페이스 분기 실적 요약",
                frame: {x: 80, y: 280, width: 960, height: 84, z: 12},
                fontSize: 19,
                textColor: "#52525b",
            }),
            createShapeNode({
                kind: "rectangle",
                frame: {x: 80, y: 492, width: 1120, height: 140, z: 4},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
                label: "",
            }),
            createStyledTextBox({
                text: "총 매출 (Live Sheet)",
                frame: {x: 108, y: 516, width: 340, height: 30, z: 13},
                fontSize: 13,
                textColor: "#71717a",
            }),
            createStyledTextBox({
                text: "{{sheet-q4-rev!B5:currency}}",
                frame: {x: 108, y: 550, width: 340, height: 68, z: 14},
                fontSize: 22,
                textColor: "#09090b",
                bold: true,
            }),
            createStyledTextBox({
                text: "전년 대비 성장",
                frame: {x: 476, y: 516, width: 340, height: 30, z: 15},
                fontSize: 13,
                textColor: "#71717a",
            }),
            createStyledTextBox({
                text: "+42%",
                frame: {x: 476, y: 550, width: 340, height: 68, z: 16},
                fontSize: 28,
                textColor: "#16a34a",
                bold: true,
            }),
            createStyledTextBox({
                text: "Spec Readiness",
                frame: {x: 844, y: 516, width: 340, height: 30, z: 17},
                fontSize: 13,
                textColor: "#71717a",
            }),
            createStyledTextBox({
                text: "82%",
                frame: {x: 844, y: 550, width: 340, height: 68, z: 18},
                fontSize: 28,
                textColor: "#18181b",
                bold: true,
            }),
        ],
    });

    // Slide 2: Revenue & Live KPI Dashboard
    const s2 = appendSlide(slide, {
        title: "핵심 제품별 매출 현황",
        background: "#ffffff",
        notes: "좌측 차트는 sheet-q4-rev!A2:B4 범위와 실시간 연동되며, 우측 인사이트 카드의 수치도 시트 수정 시 즉시 반영됩니다.",
        objects: [
            createStyledTextBox({
                text: "핵심 제품별 매출 현황",
                frame: {x: 80, y: 52, width: 1120, height: 56, z: 10},
                fontSize: 28,
                textColor: "#09090b",
                bold: true,
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 80, y: 118, width: 1120, height: 4, z: 2},
                fill: "#e4e4e7",
                stroke: "#e4e4e7",
                strokeWidth: 2,
                label: "",
            }),
            createShapeNode({
                kind: "rectangle",
                frame: {x: 736, y: 152, width: 464, height: 484, z: 2},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
                label: "",
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 736, y: 152, width: 464, height: 6, z: 5},
                fill: "#18181b",
                stroke: "#18181b",
                strokeWidth: 4,
                label: "",
            }),
            createStyledTextBox({
                text: "EXECUTIVE INSIGHTS",
                frame: {x: 764, y: 176, width: 408, height: 28, z: 11},
                fontSize: 12,
                textColor: "#71717a",
                bold: true,
            }),
            createStyledTextBox({
                text: "Q4 매출 핵심 요약",
                frame: {x: 764, y: 208, width: 408, height: 42, z: 12},
                fontSize: 20,
                textColor: "#18181b",
                bold: true,
            }),
            createStyledTextBox({
                text: "• Q4 누적 총 매출 {{sheet-q4-rev!B5:currency}} 달성\n\n• Enterprise Sync가 ₩62M(43%)으로 성장 견인\n\n• Docs Word Engine ₩48M 목표 초과 달성\n\n• 제품군 평균 매출 {{sheet-q4-rev!B6:currency}} 기록",
                frame: {x: 764, y: 264, width: 408, height: 344, z: 13},
                fontSize: 15,
                textColor: "#3f3f46",
            }),
        ],
    });
    addChart(slide, s2, {
        kind: "bar",
        title: "Q4 제품군별 매출 (백만원)",
        data: [
            {label: "Docs", value: 48},
            {label: "Sheets", value: 35},
            {label: "Enterprise", value: 62},
        ],
        accentColor: "#18181b",
        sourceUnitId: "sheet-q4-rev",
        sourceRange: "A2:B4",
        frame: {x: 80, y: 152, width: 624, height: 484, z: 4},
    });

    // Slide 3: Q4 Strategic Roadmap (3 Monochrome Zinc Pillars)
    const pillars: Array<{eyebrow: string; heading: string; body: string; stripe: string}> = [
        {
            eyebrow: "01 · CORE ENGINE",
            heading: "통합 CRDT & 라이브 바인딩",
            body: "단일 doc-sync SSOT 위에서 Docs·Sheets·Slides·Specs가 수치를 실시간 공유합니다.\n\n• 지연 없는 오프라인-퍼스트 동기화\n• 크로스 유닛 KPI 자동 갱신\n• 1,000×52 Canvas 가상 스크롤",
            stripe: "#18181b",
        },
        {
            eyebrow: "02 · AI HARNESS",
            heading: "멀티 에이전트 & MCP 표준화",
            body: "Claude·Codex 에이전트가 Worktree 격리 브랜치에서 안전하게 공동 저작합니다.\n\n• 33개 MCP 도구 + 리소스 제공\n• 영역 Lease 잠금 및 선택적 롤백\n• Headless SVG & Lint 자동 검증",
            stripe: "#2563eb",
        },
        {
            eyebrow: "03 · ENTERPRISE",
            heading: "Spec-Driven 기획 허브 확산",
            body: "기획서(PRD)에서 로드맵 DB·실행 보드·임원 덱까지 원클릭으로 추적합니다.\n\n• Readiness Score & 승인 게이트\n• 양방향 백링크 및 프로젝트 헌장\n• 엔터프라이즈 Docker 자가 호스팅",
            stripe: "#16a34a",
        },
    ];
    const roadmapObjects = [
        createStyledTextBox({
            text: "Q4 핵심 전략 이니셔티브",
            frame: {x: 80, y: 52, width: 1120, height: 56, z: 10},
            fontSize: 28,
            textColor: "#09090b",
            bold: true,
        }),
        createShapeNode({
            kind: "line",
            frame: {x: 80, y: 118, width: 1120, height: 4, z: 2},
            fill: "#e4e4e7",
            stroke: "#e4e4e7",
            strokeWidth: 2,
            label: "",
        }),
    ];
    pillars.forEach((p, idx) => {
        const cardW = 357;
        const cardX = 80 + idx * (cardW + 24);
        roadmapObjects.push(
            createShapeNode({
                kind: "rectangle",
                frame: {x: cardX, y: 152, width: cardW, height: 484, z: 2 + idx},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
                label: "",
            }),
            createShapeNode({
                kind: "line",
                frame: {x: cardX, y: 152, width: cardW, height: 6, z: 6 + idx},
                fill: p.stripe,
                stroke: p.stripe,
                strokeWidth: 4,
                label: "",
            }),
            createStyledTextBox({
                text: p.eyebrow,
                frame: {x: cardX + 24, y: 180, width: cardW - 48, height: 28, z: 12 + idx * 3},
                fontSize: 12,
                textColor: "#71717a",
                bold: true,
            }),
            createStyledTextBox({
                text: p.heading,
                frame: {x: cardX + 24, y: 214, width: cardW - 48, height: 70, z: 13 + idx * 3},
                fontSize: 20,
                textColor: "#18181b",
                bold: true,
            }),
            createStyledTextBox({
                text: p.body,
                frame: {x: cardX + 24, y: 298, width: cardW - 48, height: 314, z: 14 + idx * 3},
                fontSize: 15,
                textColor: "#3f3f46",
            }),
        );
    });
    appendSlide(slide, {
        title: "Q4 핵심 전략 이니셔티브",
        background: "#ffffff",
        notes: "Q4 3대 핵심 전략 이니셔티브 — CRDT 협업, AI Harness, Spec-Driven 기획 허브 확산 로드맵",
        objects: roadmapObjects,
    });
}

function seedBoardContent(board: DocUnit): void {
    appendSlide(board, {
        title: "Q4 전략 마인드맵",
        background: "#fafafa",
        notes: "CRDT 무한 화이트보드 및 마인드맵",
        objects: [
            createShapeNode({
                kind: "rectangle",
                label: "BaroCSS Office 2026\nAI-Native CRDT Suite",
                frame: {x: 80, y: 230, width: 250, height: 96, z: 10},
                fill: "#ffffff",
                stroke: "#18181b",
                strokeWidth: 2,
                radius: 24,
                shadow: true,
            }),
            createShapeNode({
                kind: "rectangle",
                label: "Docs · Native DOM\nA4 & Track Changes",
                frame: {x: 450, y: 60, width: 230, height: 78, z: 11},
                fill: "#ffffff",
                stroke: "#93c5fd",
                strokeWidth: 1,
                radius: 24,
                shadow: true,
            }),
            createShapeNode({
                kind: "rectangle",
                label: "Sheets · Canvas & Bases\n수식 · 검증 · 칸반 뷰",
                frame: {x: 450, y: 185, width: 230, height: 78, z: 12},
                fill: "#ffffff",
                stroke: "#86efac",
                strokeWidth: 1,
                radius: 24,
                shadow: true,
            }),
            createShapeNode({
                kind: "rectangle",
                label: "Slides · Design Canvas\n표 · SVG 차트 · PPTX",
                frame: {x: 450, y: 310, width: 230, height: 78, z: 13},
                fill: "#ffffff",
                stroke: "#cbd5e1",
                strokeWidth: 1,
                radius: 24,
                shadow: true,
            }),
            createShapeNode({
                kind: "rectangle",
                label: "AI Harness & Plugins\n23 MCP Tools · office.use()",
                frame: {x: 450, y: 435, width: 230, height: 78, z: 14},
                fill: "#fafafa",
                stroke: "#a1a1aa",
                strokeWidth: 1,
                radius: 24,
                shadow: true,
            }),
            createShapeNode({
                kind: "rectangle",
                label: "💡 Q4 목표\nGitHub Pages 공식 라이브\n+ Univer 1.0 패리티 달성",
                frame: {x: 80, y: 420, width: 250, height: 120, z: 15},
                fill: "#f4f4f5",
                stroke: "#d4d4d8",
                strokeWidth: 1,
                radius: 10,
                shadow: true,
            }),
            createShapeNode({
                kind: "rectangle",
                label: "🎯 핵심 강점\n단일 doc-sync CRDT SSOT\n+ 크로스 유닛 라이브 바인딩",
                frame: {x: 80, y: 46, width: 250, height: 120, z: 16},
                fill: "#fafafa",
                stroke: "#cbd5e1",
                strokeWidth: 1,
                radius: 10,
                shadow: true,
            }),
        ],
    });
    const deck = extractSlideDeck(board);
    const slide = deck[0];
    if (slide && slide.objects.length >= 5) {
        const rootObj = slide.objects[0];
        const colors = ["#3b82f6", "#16a34a", "#71717a", "#52525b"];
        for (let i = 1; i <= 4; i++) {
            connectSlideObjects(board, slide.rootIndex, rootObj, slide.objects[i], colors[i - 1]);
        }
    }
}

function launchOrSeedTemplate(ws: Workspace, templateId: TemplateId): {kind: AppKind; unitId: string} {
    const office = createOffice(ws);
    if (templateId === "tpl-saas-pnl") {
        const id = "sheet-saas-pnl";
        if (!ws.getUnitMeta(id)) {
            const s = ws.createUnit({id, kind: "sheet", title: "SaaS 월간 손익·마진 시트"}) as SheetUnit;
            s.setCell(0, 0, {value: "플랜", bold: true, fill: "#f4f4f5"});
            s.setCell(0, 1, {value: "월 단가", bold: true, fill: "#f4f4f5", align: "right"});
            s.setCell(0, 2, {value: "고객 수", bold: true, fill: "#f4f4f5", align: "right"});
            s.setCell(0, 3, {value: "월 매출", bold: true, fill: "#f4f4f5", align: "right"});
            s.setCell(0, 4, {value: "상태", bold: true, fill: "#f4f4f5", align: "center"});

            s.setCell(1, 0, {value: "Starter"});
            s.setCell(1, 1, {value: 29000, numberFormat: "currency"});
            s.setCell(1, 2, {value: 420});
            s.setCell(1, 3, {formula: "=B2*C2", numberFormat: "currency", condFormat: "databar"});
            s.setCell(1, 4, {value: "정상", align: "center", validation: "list:초과 달성|정상|주의"});

            s.setCell(2, 0, {value: "Team Pro"});
            s.setCell(2, 1, {value: 120000, numberFormat: "currency"});
            s.setCell(2, 2, {value: 185});
            s.setCell(2, 3, {formula: "=B3*C3", numberFormat: "currency", condFormat: "databar"});
            s.setCell(2, 4, {value: "초과 달성", align: "center", validation: "list:초과 달성|정상|주의"});

            s.setCell(3, 0, {value: "Enterprise"});
            s.setCell(3, 1, {value: 850000, numberFormat: "currency"});
            s.setCell(3, 2, {value: 42});
            s.setCell(3, 3, {formula: "=B4*C4", numberFormat: "currency", condFormat: "databar"});
            s.setCell(3, 4, {value: "초과 달성", align: "center", validation: "list:초과 달성|정상|주의"});

            s.setCell(4, 0, {value: "총 MRR (SUMPRODUCT)", bold: true, fill: "#fafafa"});
            s.setCell(4, 1, {value: "", fill: "#fafafa"});
            s.setCell(4, 2, {formula: "=SUM(C2:C4)", bold: true, fill: "#fafafa"});
            s.setCell(4, 3, {formula: "=SUMPRODUCT(B2:B4, C2:C4)", bold: true, fill: "#fafafa", numberFormat: "currency"});
            s.setCell(4, 4, {formula: '=SPARKLINE(D2:D4, "bar")', fill: "#fafafa"});
        }
        return {kind: "sheet", unitId: id};
    }

    if (templateId === "tpl-sprint-kanban") {
        const id = "sheet-sprint-kanban";
        if (!ws.getUnitMeta(id)) {
            const s = ws.createUnit({id, kind: "sheet", title: "제품 스프린트 이슈 트래커"}) as SheetUnit;
            s.setCell(0, 0, {value: "작업 항목", bold: true, fill: "#f4f4f5"});
            s.setCell(0, 1, {value: "담당자", bold: true, fill: "#f4f4f5"});
            s.setCell(0, 2, {value: "예상 시간", bold: true, fill: "#f4f4f5", align: "right"});
            s.setCell(0, 3, {value: "진행 상태", bold: true, fill: "#f4f4f5", align: "center"});
            s.setCell(0, 4, {value: "시작일", bold: true, fill: "#f4f4f5", align: "center"});
            s.setCell(0, 5, {value: "마감일", bold: true, fill: "#f4f4f5", align: "center"});
            const rows: Array<[string, string, number, string, string, string]> = [
                ["Docs 슬래시 명령 메뉴 구현", "민수", 6, "완료", "2026-12-01", "2026-12-03"],
                ["Sheets XLOOKUP & SUMPRODUCT", "지연", 8, "완료", "2026-12-02", "2026-12-05"],
                ["MCP Claude/Codex Resources", "현우", 5, "진행 중", "2026-12-04", "2026-12-08"],
                ["Bases 타임라인(간트) 뷰", "서연", 6, "리뷰", "2026-12-06", "2026-12-10"],
                ["Office Wiki 백링크 & 트리", "준호", 6, "대기", "2026-12-09", "2026-12-13"],
            ];
            rows.forEach((r, idx) => {
                s.setCell(idx + 1, 0, {value: r[0]});
                s.setCell(idx + 1, 1, {value: r[1]});
                s.setCell(idx + 1, 2, {value: r[2]});
                s.setCell(idx + 1, 3, {value: r[3], align: "center", validation: "list:대기|진행 중|리뷰|완료"});
                s.setCell(idx + 1, 4, {value: r[4], align: "center"});
                s.setCell(idx + 1, 5, {value: r[5], align: "center"});
            });
        }
        return {kind: "sheet", unitId: id};
    }

    if (templateId === "tpl-prd-spec") {
        const id = "doc-prd-spec";
        if (!ws.getUnitMeta(id)) {
            ws.createUnit({id, kind: "doc", title: "제품 기능 기획서 (PRD)"});
            office.doc(id).appendSection({
                heading: "실시간 시트-문서 자동 연동 PRD",
                level: 1,
                body: "보고서와 발표 자료 작성 시 매주 반복되는 수치 복사/붙여넣기 오류를 없애기 위한 크로스 문서 바인딩 기능 기획서입니다.",
                callout: {tone: "info", text: "목표 KPI: 주간 경영 보고서 작성 시간 60% 단축 및 수치 불일치 0건 달성"},
            });
            office.doc(id).appendSection({
                heading: "핵심 요구사항",
                level: 2,
                bullets: [
                    "문서 내 {{sheet-id!Cell:format}} 구문을 클릭 가능한 칩으로 렌더링",
                    "시트 셀 값 변경 시 상단 동기화 배지로 즉시 반영",
                    "AI Worktree 병합 전 모든 바인딩 무결성 자동 검사",
                ],
            });
            office.doc(id).insertTableFromData(
                ["우선순위", "기능 항목", "목표 일정"],
                [
                    ["P0", "시트 셀 참조 파서 및 포맷터", "1주차"],
                    ["P0", "Docs 인라인 클릭 인스펙터 팝오버", "2주차"],
                    ["P1", "Slides KPI 카드 자동 갱신", "3주차"],
                ],
            );
        }
        return {kind: "doc", unitId: id};
    }

    if (templateId === "tpl-meeting-notes") {
        const id = "doc-meeting-notes";
        if (!ws.getUnitMeta(id)) {
            ws.createUnit({id, kind: "doc", title: "주간 임원 회의록"});
            office.doc(id).appendSection({
                heading: "주간 임원 회의록 — 2026 Q4",
                level: 1,
                body: "이번 주 기준 Q4 총 매출은 {{sheet-q4-rev!B5:currency}}이며, 제품군 평균 매출은 {{sheet-q4-rev!B6:currency}}로 집계되었습니다.",
                bullets: [
                    "Enterprise Sync 비중 확대에 따른 Q1 엔터프라이즈 지원 강화",
                    "외부 개발자용 MCP 28개 도구 문서 및 샘플 템플릿 공개",
                    "다음 주 금요일까지 Q1 예산 시트 확정 및 보고서 연동",
                ],
            });
            office.syncBindings(id);
        }
        return {kind: "doc", unitId: id};
    }

    if (templateId === "tpl-pitch-deck") {
        const id = "slide-pitch-deck";
        if (!ws.getUnitMeta(id)) {
            const deck = ws.createUnit({id, kind: "slide", title: "분기 실적 & 제품 피치 덱"}) as DocUnit;
            const s1 = appendSlide(deck, {
                title: "BaroCSS Office 2026",
                background: "#ffffff",
                notes: "핵심 제품 가치와 분기 실적을 간결하게 소개합니다.",
                objects: [
                    createTextBoxNode({text: "BaroCSS Office · Q4 실적 보고", frame: {x: 84, y: 120, width: 920, height: 90, z: 10}, bold: true}),
                    createTextBoxNode({text: "문서 · 시트 · 슬라이드 · 화이트보드를 하나의 워크스페이스에서 AI와 함께 편집", frame: {x: 84, y: 230, width: 900, height: 70, z: 11}}),
                ],
            });
            addTable(deck, s1, {
                rows: [
                    ["제품군", "Q4 매출", "달성 여부"],
                    ["Docs", "₩48,000,000", "초과 달성"],
                    ["Sheets", "₩35,000,000", "진행 중"],
                    ["Enterprise Sync", "₩62,000,000", "초과 달성"],
                ],
                frame: {x: 84, y: 340, width: 540, height: 240, z: 12},
            });
            addChart(deck, s1, {
                kind: "bar",
                title: "제품군별 매출 (백만원)",
                data: [
                    {label: "Docs", value: 48},
                    {label: "Sheets", value: 35},
                    {label: "Enterprise", value: 62},
                ],
                accentColor: "#09090b",
                frame: {x: 660, y: 330, width: 520, height: 260, z: 13},
            });
        }
        return {kind: "slide", unitId: id};
    }

    const nonDocTemplates: Partial<Record<TemplateId, {kind: AppKind; unitId: string; title: string}>> = {
        "tpl-cicd-workflow": {kind: "workflow", unitId: "wf-ci-pipeline", title: "CI/CD 카나리 배포 파이프라인"},
        "tpl-feature-flags": {kind: "flags", unitId: "flags-release", title: "릴리즈 Feature Flags"},
        "tpl-openapi-gateway": {kind: "api", unitId: "api-gateway", title: "Core API 스펙 (OpenAPI 3.1)"},
        "tpl-live-dashboard": {kind: "dashboard", unitId: "dash-exec-kpi", title: "실시간 KPI 대시보드"},
        "tpl-system-diagram": {kind: "diagram", unitId: "diag-system-arch", title: "시스템 아키텍처 다이어그램"},
        "tpl-sprint-issues": {kind: "issue", unitId: "issue-sprint-q4", title: "Q4 스프린트 이슈 트래커"},
    };
    const nonDocTpl = nonDocTemplates[templateId];
    if (nonDocTpl) {
        if (!ws.getUnitMeta(nonDocTpl.unitId)) {
            ws.createUnit({id: nonDocTpl.unitId, kind: unitKindForApp(nonDocTpl.kind), title: nonDocTpl.title});
            seedNonDocStarter(ws, nonDocTpl.kind, nonDocTpl.unitId, nonDocTpl.title);
        }
        return {kind: nonDocTpl.kind, unitId: nonDocTpl.unitId};
    }

    // tpl-product-roadmap
    const id = "board-roadmap";
    if (!ws.getUnitMeta(id)) {
        const b = ws.createUnit({id, kind: "slide", title: "2026 제품 로드맵 마인드맵"}) as DocUnit;
        appendSlide(b, {
            title: "2026 제품 로드맵",
            background: "#f8fafc",
            notes: "분기별 핵심 마일스톤 마인드맵",
            objects: [
                createShapeNode({kind: "rectangle", label: "2026 Product Roadmap", frame: {x: 80, y: 210, width: 240, height: 88, z: 10}, fill: "#f4f4f5", stroke: "#18181b", radius: 24, shadow: true}),
                createShapeNode({kind: "rectangle", label: "Q1 · Docs & Sheets Pro\n수식 64종 · 슬래시 메뉴", frame: {x: 440, y: 60, width: 240, height: 78, z: 11}, fill: "#eff6ff", stroke: "#2563eb", radius: 24, shadow: true}),
                createShapeNode({kind: "rectangle", label: "Q2 · Bases & Boards\n칸반 뷰 · 무한 화이트보드", frame: {x: 440, y: 185, width: 240, height: 78, z: 12}, fill: "#ecfdf5", stroke: "#059669", radius: 24, shadow: true}),
                createShapeNode({kind: "rectangle", label: "Q3 · AI Harness & MCP\n28 도구 · Worktree PR", frame: {x: 440, y: 310, width: 240, height: 78, z: 13}, fill: "#fffbeb", stroke: "#d97706", radius: 24, shadow: true}),
                createShapeNode({kind: "rectangle", label: "Q4 · Plugin Ecosystem\noffice.use() · 공식 사이트", frame: {x: 440, y: 435, width: 240, height: 78, z: 14}, fill: "#f5f3ff", stroke: "#7c3aed", radius: 24, shadow: true}),
            ],
        });
        const slide = extractSlideDeck(b)[0];
        if (slide && slide.objects.length >= 5) {
            const colors = ["#2563eb", "#059669", "#d97706", "#7c3aed"];
            for (let i = 1; i <= 4; i++) {
                connectSlideObjects(b, slide.rootIndex, slide.objects[0], slide.objects[i], colors[i - 1]);
            }
        }
    }
    return {kind: "board", unitId: id};
}

function seedWikiPages(ws: Workspace): void {
    const office = createOffice(ws);
    if (!ws.getUnitMeta("doc-wiki-home")) {
        ws.createUnit({id: "doc-wiki-home", kind: "doc", title: "팀 지식베이스 (Wiki)"});
        office.doc("doc-wiki-home").appendSection({
            heading: "팀 지식베이스 (Wiki)",
            level: 1,
            body: "이 공간은 BaroCSS Office 문서들이 [[위키링크]]로 서로 연결되는 팀 위키 홈입니다. 주요 문서는 [[Q4 제품 전략 보고서]]와 [[API & MCP 운영 가이드]]에서 바로 이동할 수 있습니다.",
            bullets: [
                "제품 전략 및 분기 목표: [[Q4 제품 전략 보고서]]",
                "Claude · Codex · Cursor 연동 가이드: [[API & MCP 운영 가이드]]",
            ],
        });
    }
    if (!ws.getUnitMeta("doc-wiki-ops")) {
        ws.createUnit({id: "doc-wiki-ops", kind: "doc", title: "API & MCP 운영 가이드"});
        office.doc("doc-wiki-ops").appendSection({
            heading: "API & MCP 운영 가이드",
            level: 1,
            body: "상위: [[팀 지식베이스 (Wiki)]]\nClaude Code, Codex, Cursor에서 BaroCSS Office MCP(33 Tools + Resources + Prompts)를 연결하는 팀 표준 절차입니다.",
            bullets: [
                "원클릭 설정: npx @barocss/office-sdk setup --client claude --write",
                "Codex CLI 연결: npx @barocss/office-sdk setup --client codex --write",
                "AI 초안은 반드시 Worktree(worktree_create)에서 작업 후 검토·병합합니다.",
            ],
        });
    }
}

function seedDefaultForm(ws: Workspace): void {
    const office = createOffice(ws);
    if (!ws.getUnitMeta("form-q4-feedback")) {
        ws.createUnit({id: "form-q4-feedback", kind: "form", title: "고객 피드백 · 리드 접수"});
        const form = office.form("form-q4-feedback");
        form.setSpec({
            title: "고객 피드백 · 리드 접수",
            description: "제출된 응답은 연결된 시트(sheet-q4-feedback)에 실시간으로 기록되며 문서/슬라이드 수치와 자동 연동됩니다.",
            targetSheetId: "sheet-q4-feedback",
            submitLabel: "응답 제출",
            fields: [
                {id: "f-name", label: "담당자 / 회사", type: "text", required: true, placeholder: "김민지 (Acme Corp)"},
                {id: "f-type", label: "문의 유형", type: "select", required: true, options: ["제품 피드백", "엔터프라이즈 도입", "기술 지원"]},
                {id: "f-rating", label: "만족도 (1-5)", type: "rating", required: true},
                {id: "f-seats", label: "예상 사용 인원", type: "number", placeholder: "50"},
                {id: "f-notes", label: "상세 내용", type: "textarea", placeholder: "요청 사항이나 피드백을 입력하세요."},
            ],
        });
        form.submitResponse(
            {"f-name": "김민지 (Acme)", "f-type": "엔터프라이즈 도입", "f-rating": 5, "f-seats": 120, "f-notes": "Claude MCP 연동과 Docker 자가 호스팅 검증 완료"},
            {timestamp: "2026-12-01 09:15"},
        );
        form.submitResponse(
            {"f-name": "Alex (Orbit Labs)", "f-type": "제품 피드백", "f-rating": 4, "f-seats": 45, "f-notes": "Sheets 1,000행 가상 스크롤과 Bases 간트 뷰가 매우 빠릅니다"},
            {timestamp: "2026-12-01 11:30"},
        );
        form.submitResponse(
            {"f-name": "박소라 (Nova AI)", "f-type": "엔터프라이즈 도입", "f-rating": 5, "f-seats": 80, "f-notes": "PPTX 양방향 가져오기와 Worktree PR 승인 흐름 도입 희망"},
            {timestamp: "2026-12-01 14:20"},
        );
    }
}

function seedDefaultDatabaseAndNotebook(ws: Workspace): void {
    const office = createOffice(ws);
    if (!ws.getUnitMeta("db-roadmap")) {
        ws.createUnit({id: "db-roadmap", kind: "database", title: "제품 로드맵 & CRM"});
        office.db("db-roadmap").seedSampleRecords();
    }
    if (!ws.getUnitMeta("nb-q4-analysis")) {
        ws.createUnit({id: "nb-q4-analysis", kind: "notebook", title: "Q4 매출 분석 노트북"});
        try {
            office.notebook("nb-q4-analysis").runAll();
        } catch {
            // Non-fatal during initial seed
        }
    }
    if (!ws.getProject("proj-q4-ai-search")) {
        ws.createProject({
            id: "proj-q4-ai-search",
            key: "PRJ-01",
            name: "Q4 AI 검색 및 멀티앱 기획 허브",
            description: "Sheets KPI · Database 로드맵 · Notebook 분석 · Slides 덱 · Boards 플로우를 하나로 연결하는 대표 프로젝트",
            status: "in_progress",
            owner: "김서연 (PM)",
            targetRelease: "2026-Q4",
            primarySpecId: "spec-q4-search-prd",
            defaultDbUnitId: "db-roadmap",
            defaultSheetUnitId: "sheet-q4-rev",
            defaultSlideUnitId: "slide-exec",
            defaultBoardUnitId: "board-strategy",
            linkedUnitIds: ["sheet-q4-rev", "db-roadmap", "nb-q4-analysis", "slide-exec", "board-strategy", "form-q4-feedback"],
            constitution: [
                "모든 하이브리드 검색 응답은 P95 400ms 이내를 보장해야 한다.",
                "권한이 없는 워크스페이스 문서는 검색 결과 및 요약에 절대 노출 금지.",
                "기존 키워드 검색 대비 NDCG@10 정확도 +15% 이상 개선을 지표로 검증한다.",
            ],
            nonGoals: [
                "외부 공개 웹 크롤링 및 인터넷 검색 연동은 v1 범위에서 제외.",
                "모바일 오프라인 로컬 벡터 인덱싱은 v2 로드맵으로 이월.",
            ],
        });
    }
    if (!ws.getUnitMeta("spec-q4-search-prd")) {
        ws.createUnit({id: "spec-q4-search-prd", kind: "spec", title: "Q4 AI 검색 기획서 (PRD)", folderId: "proj-q4-ai-search"});
        try {
            office.spec("spec-q4-search-prd").seedSamplePrd("proj-q4-ai-search");
            office.syncBindings("spec-q4-search-prd");
        } catch {
            // Non-fatal during initial seed
        }
    }
}

function seedOfficeSuite(ws: Workspace): void {
    const doc = ws.createUnit({id: "doc-q4-plan", kind: "doc", title: "Q4 제품 전략 보고서"}) as DocUnit;
    seedDocContent(doc);
    seedWikiPages(ws);
    const sheet = ws.createUnit({id: "sheet-q4-rev", kind: "sheet", title: "Q4 매출 지표"}) as SheetUnit;
    seedSheetContent(sheet);
    const slide = ws.createUnit({id: "slide-exec", kind: "slide", title: "임원 보고 덱"}) as DocUnit;
    seedSlideContent(slide);
    try {
        createOffice(ws).syncBindings("slide-exec");
    } catch {
        // Non-fatal during initial seed
    }
    const board = ws.createUnit({id: "board-strategy", kind: "slide", title: "Q4 전략 마인드맵"}) as DocUnit;
    seedBoardContent(board);
    seedDefaultForm(ws);
    seedDefaultDatabaseAndNotebook(ws);
}

function seedPersonalWorkspace(ws: Workspace): void {
    const office = createOffice(ws);
    if (!ws.getUnitMeta("doc-personal-notes")) {
        ws.createUnit({id: "doc-personal-notes", kind: "doc", title: "개인 메모 & 데일리 노트"});
        office.doc("doc-personal-notes").appendSection({
            heading: "개인 메모 & 데일리 노트",
            level: 1,
            body: "군더더기 없는 로컬 퍼스트 개인 워크스페이스입니다. 오늘의 집중 과제, 독서 메모, 사이드 프로젝트 아이디어를 자유롭게 기록하세요.",
            bullets: [
                "오늘의 핵심 목표 3가지를 정리하고 완료 체크하기",
                "사이드 프로젝트 아이디어는 Specs에서 가볍게 PRD로 정리",
                "주간 예산과 목표 달성률은 2026 개인 목표 & 예산 시트에서 추적",
            ],
        });
    }
    if (!ws.getUnitMeta("db-personal-tasks")) {
        ws.createUnit({id: "db-personal-tasks", kind: "database", title: "개인 할 일 & 습관 트래커"});
        const db = office.db("db-personal-tasks");
        db.setHeader({
            title: "개인 할 일 & 습관 트래커",
            description: "매일의 집중 과제와 습관을 Table · Kanban · Calendar 뷰로 가볍게 관리합니다.",
        });
        db.addRecord({"c-title": "아침 30분 기술 서적 독서", "c-status": "완료", "c-owner": "나", "c-start": "2026-12-01", "c-due": "2026-12-02", "c-priority": 4});
        db.addRecord({"c-title": "사이드 프로젝트 MVP 와이어프레임 정리", "c-status": "진행 중", "c-owner": "나", "c-start": "2026-12-01", "c-due": "2026-12-06", "c-priority": 5});
        db.addRecord({"c-title": "주간 지출 내역 시트 업데이트", "c-status": "대기", "c-owner": "나", "c-start": "2026-12-03", "c-due": "2026-12-07", "c-priority": 3});
        db.addRecord({"c-title": "주 3회 5km 러닝 기록", "c-status": "진행 중", "c-owner": "나", "c-start": "2026-12-01", "c-due": "2026-12-08", "c-priority": 4});
    }
    if (!ws.getUnitMeta("sheet-personal-budget")) {
        const s = ws.createUnit({id: "sheet-personal-budget", kind: "sheet", title: "2026 개인 목표 & 예산"}) as SheetUnit;
        s.setCell(0, 0, {value: "카테고리", bold: true, fill: "#f4f4f5"});
        s.setCell(0, 1, {value: "월 예산 (원)", bold: true, fill: "#f4f4f5", align: "right"});
        s.setCell(0, 2, {value: "실제 지출 (원)", bold: true, fill: "#f4f4f5", align: "right"});
        s.setCell(0, 3, {value: "잔여 예산", bold: true, fill: "#f4f4f5", align: "right"});

        s.setCell(1, 0, {value: "주거 · 생활"});
        s.setCell(1, 1, {value: 1200000, numberFormat: "currency"});
        s.setCell(1, 2, {value: 1120000, numberFormat: "currency"});
        s.setCell(1, 3, {formula: "=B2-C2", numberFormat: "currency"});

        s.setCell(2, 0, {value: "식비 · 카페"});
        s.setCell(2, 1, {value: 600000, numberFormat: "currency"});
        s.setCell(2, 2, {value: 485000, numberFormat: "currency"});
        s.setCell(2, 3, {formula: "=B3-C3", numberFormat: "currency"});

        s.setCell(3, 0, {value: "자기계발 · 도서"});
        s.setCell(3, 1, {value: 250000, numberFormat: "currency"});
        s.setCell(3, 2, {value: 180000, numberFormat: "currency"});
        s.setCell(3, 3, {formula: "=B4-C4", numberFormat: "currency"});

        s.setCell(4, 0, {value: "저축 · 투자"});
        s.setCell(4, 1, {value: 1500000, numberFormat: "currency"});
        s.setCell(4, 2, {value: 1500000, numberFormat: "currency"});
        s.setCell(4, 3, {formula: "=B5-C5", numberFormat: "currency"});

        s.setCell(5, 0, {value: "합계 (SUM)", bold: true, fill: "#fafafa"});
        s.setCell(5, 1, {formula: "=SUM(B2:B5)", bold: true, fill: "#fafafa", numberFormat: "currency"});
        s.setCell(5, 2, {formula: "=SUM(C2:C5)", bold: true, fill: "#fafafa", numberFormat: "currency"});
        s.setCell(5, 3, {formula: "=SUM(D2:D5)", bold: true, fill: "#fafafa", numberFormat: "currency"});
    }
    if (!ws.getUnitMeta("spec-personal-idea")) {
        ws.createUnit({id: "spec-personal-idea", kind: "spec", title: "사이드 프로젝트 아이디어 기획"});
        try {
            const spec = office.spec("spec-personal-idea");
            spec.applyTemplate("prd", {
                specKey: "IDEA-001",
                title: "사이드 프로젝트 아이디어 기획",
                owner: "나",
                targetRelease: "2026-Q4",
            });
            spec.setHeader({
                summary: "오프라인 퍼스트 로컬 마크다운 노트와 개인 재무 트래커를 하나로 결합한 마이크로 SaaS 아이디어 기획서입니다.",
                status: "draft",
                priority: "P1",
                linkedDbUnitId: "db-personal-tasks",
                linkedSheetUnitId: "sheet-personal-budget",
            });
            spec.upsertRequirement({
                title: "오프라인 즉시 저장 및 JSON 백업",
                userStory: "개인 사용자로서 네트워크 없이도 즉시 메모를 저장하고 원클릭으로 백업할 수 있어야 한다.",
                priority: "P0",
                status: "ready",
                owner: "나",
                acceptanceCriteria: [
                    {id: "ac-1", text: "입력 후 50ms 이내 로컬 스토리지 반영", done: false},
                    {id: "ac-2", text: "단일 JSON 스냅샷 내보내기 및 복원 지원", done: false},
                ],
            });
        } catch {
            // Non-fatal during initial seed
        }
    }
}

function seedCompanyWorkspace(ws: Workspace, profile: WorkspaceProfile): void {
    const office = createOffice(ws);
    if (!ws.getProject("proj-corp-platform")) {
        ws.createProject({
            id: "proj-corp-platform",
            key: "CORP-01",
            name: "전사 멀티테넌트 플랫폼 아키텍처",
            description: "부서별 격리(Teamspace), 기밀 등급 정책, Worktree PR 감사 체계를 전사 표준으로 통합하는 플랫폼 이니셔티브",
            status: "in_progress",
            owner: "박도윤 (Staff Eng)",
            targetRelease: "2026-Q4",
            primarySpecId: "spec-company-rfc",
            defaultDbUnitId: "db-company-okr",
            defaultSheetUnitId: "sheet-company-fin",
            linkedUnitIds: [
                "doc-company-handbook",
                "db-company-okr",
                "sheet-company-fin",
                "doc-company-security",
                "spec-company-rfc",
            ],
            constitution: [
                "테넌트 간 데이터 경계는 스토리지 키 및 CRDT 허브 레벨에서 강제 격리한다.",
                "모든 권한 변경 및 기밀 등급 변경은 불변 감사 로그(Audit Log)에 기록한다.",
            ],
            nonGoals: [
                "외부 게스트 익명 쓰기 권한은 전사 보안 정책상 지원하지 않는다.",
            ],
        });
    }
    if (!ws.getUnitMeta("doc-company-handbook")) {
        ws.createUnit({
            id: "doc-company-handbook",
            kind: "doc",
            title: "전사 핸드북 & 온보딩",
            teamspaceId: "ts-exec",
            classification: "internal",
        });
        office.doc("doc-company-handbook").appendSection({
            heading: "BaroCSS 전사 핸드북 & 온보딩",
            level: 1,
            body: "BaroCSS 전사 오피스는 경영·전략(EXEC), 제품·디자인(PROD), 엔지니어링(ENG) 부서별 격리와 전사 보안 거버넌스 정책을 기반으로 운영됩니다.",
            callout: {
                tone: "info",
                text: "전사 보안 정책 활성화됨: AI 직접 쓰기 차단(Worktree PR 강제) · 외부 공유 차단 · Restricted 기밀 문서 AI 접근 금지",
            },
            bullets: [
                "경영·전략(EXEC): 전사 핸드북, OKR 트래커, 분기 재무 실적(Confidential)",
                "제품·디자인(PROD): 로드맵 기획, 디자인 시스템, Spec Sign-off 리뷰",
                "엔지니어링(ENG): 멀티테넌트 아키텍처 RFC, 보안·인프라 접근 통제 정책(Restricted)",
            ],
        });
    }
    if (!ws.getUnitMeta("db-company-okr")) {
        ws.createUnit({
            id: "db-company-okr",
            kind: "database",
            title: "2026 전사 OKR 트래커",
            teamspaceId: "ts-exec",
            classification: "internal",
        });
        const db = office.db("db-company-okr");
        db.setHeader({
            title: "2026 전사 OKR 트래커",
            description: "경영·전략(EXEC), 제품·디자인(PROD), 엔지니어링(ENG) 분기 핵심 목표 달성 현황",
        });
        db.addRecord({"c-title": "[EXEC] 엔터프라이즈 ARR ₩24억 달성", "c-status": "진행 중", "c-owner": "한승우 (CEO)", "c-start": "2026-10-01", "c-due": "2026-12-31", "c-priority": 5, "c-budget": 2400000000});
        db.addRecord({"c-title": "[PROD] 전사 Spec Sign-off 준수율 100% 달성", "c-status": "검토", "c-owner": "김지훈 (VP Product)", "c-start": "2026-10-15", "c-due": "2026-12-20", "c-priority": 5, "c-budget": 180000000});
        db.addRecord({"c-title": "[ENG] 멀티테넌트 격리 & 감사 로그 ISO-27001 대응", "c-status": "진행 중", "c-owner": "정하윤 (CISO)", "c-start": "2026-10-10", "c-due": "2026-12-28", "c-priority": 5, "c-budget": 320000000});
        db.addRecord({"c-title": "[ENG] AI Worktree PR 자동 검증 파이프라인 가동", "c-status": "완료", "c-owner": "박도윤 (Staff Eng)", "c-start": "2026-10-01", "c-due": "2026-11-30", "c-priority": 4, "c-budget": 140000000});
    }
    if (!ws.getUnitMeta("sheet-company-fin")) {
        const s = ws.createUnit({
            id: "sheet-company-fin",
            kind: "sheet",
            title: "전사 분기 재무 실적",
            teamspaceId: "ts-exec",
            classification: "confidential",
        }) as SheetUnit;
        s.setCell(0, 0, {value: "분기", bold: true, fill: "#f4f4f5"});
        s.setCell(0, 1, {value: "매출 (원)", bold: true, fill: "#f4f4f5", align: "right"});
        s.setCell(0, 2, {value: "영업비용 (원)", bold: true, fill: "#f4f4f5", align: "right"});
        s.setCell(0, 3, {value: "영업이익 (원)", bold: true, fill: "#f4f4f5", align: "right"});

        s.setCell(1, 0, {value: "2026 Q1"});
        s.setCell(1, 1, {value: 420000000, numberFormat: "currency"});
        s.setCell(1, 2, {value: 310000000, numberFormat: "currency"});
        s.setCell(1, 3, {formula: "=B2-C2", numberFormat: "currency"});

        s.setCell(2, 0, {value: "2026 Q2"});
        s.setCell(2, 1, {value: 540000000, numberFormat: "currency"});
        s.setCell(2, 2, {value: 360000000, numberFormat: "currency"});
        s.setCell(2, 3, {formula: "=B3-C3", numberFormat: "currency"});

        s.setCell(3, 0, {value: "2026 Q3"});
        s.setCell(3, 1, {value: 680000000, numberFormat: "currency"});
        s.setCell(3, 2, {value: 410000000, numberFormat: "currency"});
        s.setCell(3, 3, {formula: "=B4-C4", numberFormat: "currency"});

        s.setCell(4, 0, {value: "2026 Q4 (추정)"});
        s.setCell(4, 1, {value: 820000000, numberFormat: "currency"});
        s.setCell(4, 2, {value: 460000000, numberFormat: "currency"});
        s.setCell(4, 3, {formula: "=B5-C5", numberFormat: "currency"});

        s.setCell(5, 0, {value: "연간 합계 (SUM)", bold: true, fill: "#fafafa"});
        s.setCell(5, 1, {formula: "=SUM(B2:B5)", bold: true, fill: "#fafafa", numberFormat: "currency"});
        s.setCell(5, 2, {formula: "=SUM(C2:C5)", bold: true, fill: "#fafafa", numberFormat: "currency"});
        s.setCell(5, 3, {formula: "=SUM(D2:D5)", bold: true, fill: "#fafafa", numberFormat: "currency"});
    }
    if (!ws.getUnitMeta("doc-company-security")) {
        ws.createUnit({
            id: "doc-company-security",
            kind: "doc",
            title: "보안 · 인프라 접근 통제 정책",
            teamspaceId: "ts-eng",
            classification: "restricted",
        });
        office.doc("doc-company-security").appendSection({
            heading: "보안 · 인프라 접근 통제 정책 (RESTRICTED)",
            level: 1,
            body: "본 문서는 Restricted 극비 등급으로 분류되어 외부 공유 링크 발급 및 비인가 AI 에이전트(MCP) 접근이 정책 엔진에 의해 자동 차단됩니다.",
            callout: {
                tone: "warning",
                text: "RESTRICTED 정책: 외부 링크 공유 금지(allowExternalShare=false) · AI 에이전트 접근 차단(allowAgentAccessRestricted=false)",
            },
            bullets: [
                "모든 AI 에이전트 변경 요청은 Worktree PR 격리 브랜치에서만 제출 가능",
                "프로덕션 인프라 키·인증서 관련 문서는 ENG 부서 Admin 이상만 열람",
                "정책 위반 및 차단 이벤트는 실시간 Audit Log에 기록되어 CSV 감사 증적으로 보관",
            ],
        });
    }
    if (!ws.getUnitMeta("spec-company-rfc")) {
        ws.createUnit({
            id: "spec-company-rfc",
            kind: "spec",
            title: "전사 멀티테넌트 아키텍처 RFC",
            folderId: "proj-corp-platform",
            teamspaceId: "ts-eng",
            classification: "internal",
        });
        try {
            const spec = office.spec("spec-company-rfc");
            spec.applyTemplate("rfc", {
                projectId: "proj-corp-platform",
                specKey: "RFC-001",
                title: "전사 멀티테넌트 아키텍처 RFC",
                owner: "박도윤 (Staff Eng)",
                targetRelease: "2026-Q4",
            });
            spec.setHeader({
                summary: "Personal · Team · Company 3-Tier 격리 런타임, Teamspace 부서 권한, Worktree PR 정책 게이트 및 전사 Constitution 상속 구조를 정의하는 아키텍처 RFC입니다.",
                status: "in_review",
                priority: "P0",
                linkedDbUnitId: "db-company-okr",
                linkedSheetUnitId: "sheet-company-fin",
            });
            spec.upsertRequirement({
                title: "워크스페이스별 CRDT 런타임 & 스토리지 네임스페이스 완전 격리",
                userStory: "보안 관리자로서 개인·팀·전사 워크스페이스 데이터가 서로 교차 노출되지 않도록 보장받아야 한다.",
                priority: "P0",
                status: "implemented",
                owner: "박도윤 (Staff Eng)",
                acceptanceCriteria: [
                    {id: "ac-1", text: "워크스페이스별 독립 Workspace 인스턴스 및 스토리지 프리픽스 분리", done: true},
                    {id: "ac-2", text: "Company 티어에서 Restricted 문서 AI 접근 차단 및 감사 로그 기록", done: true},
                ],
            });
            spec.upsertRequirement({
                title: "전사 Org Constitution 자동 상속 및 Spec Sign-off 강제",
                userStory: "CISO로서 모든 전사 프로젝트 Spec에 전사 보안 헌장이 자동 상속되고 필수 승인을 거쳐야 한다.",
                priority: "P0",
                status: "in_progress",
                owner: "정하윤 (CISO)",
                acceptanceCriteria: [
                    {id: "ac-1", text: "SpecStage에 WorkspaceProfile.policy.orgConstitution 읽기 전용 표시", done: true},
                    {id: "ac-2", text: "enforceSpecSignoff 활성화 시 필수 승인 완료 전 배포 차단", done: false},
                ],
            });
        } catch {
            // Non-fatal during initial seed
        }
    }
    if (ws.listAuditLogs(1).length === 0) {
        ws.recordAudit({
            workspaceId: profile.id,
            actor: "한승우 (CEO)",
            actorKind: "human",
            action: "workspace.created",
            detail: "BaroCSS 전사 워크스페이스 생성 (tier: company, 부서 3개)",
            outcome: "allowed",
        });
        ws.recordAudit({
            workspaceId: profile.id,
            actor: "정하윤 (CISO)",
            actorKind: "human",
            action: "policy.updated",
            detail: "전사 거버넌스 정책 적용: Worktree PR 강제 · 외부 공유 차단 · Restricted AI 차단",
            outcome: "allowed",
        });
        ws.recordAudit({
            workspaceId: profile.id,
            actor: "corp-doc-bot",
            actorKind: "agent",
            action: "mcp.blocked_by_policy",
            targetId: "doc-company-security",
            detail: "AI 직접 쓰기 차단 (POLICY_WORKTREE_REQUIRED)",
            outcome: "blocked",
        });
    }
}

function seedCustomWorkspace(ws: Workspace, profile: WorkspaceProfile): void {
    const office = createOffice(ws);
    const defaultTsId = profile.teamspaces[0]?.id ?? null;
    const defaultCls = profile.policy.defaultClassification;
    const prefix = profile.id.replace(/[^a-z0-9]/gi, "").slice(-6) || "ws";

    if (profile.tier === "personal") {
        const docId = `doc-${prefix}-notes`;
        const dbId = `db-${prefix}-tasks`;
        const sheetId = `sheet-${prefix}-goals`;
        ws.createUnit({id: docId, kind: "doc", title: "메모", classification: defaultCls});
        office.doc(docId).appendSection({
            heading: "메모",
            level: 1,
            body: profile.description || "",
        });
        ws.createUnit({id: dbId, kind: "database", title: "할 일", classification: defaultCls});
        const db = office.db(dbId);
        db.setHeader({title: "할 일", description: ""});
        db.addRecord({"c-title": "첫 번째 작업 추가하기", "c-status": "진행 중", "c-owner": "나", "c-priority": 4});
        const s = ws.createUnit({id: sheetId, kind: "sheet", title: "시트", classification: defaultCls}) as SheetUnit;
        s.setCell(0, 0, {value: "항목", bold: true, fill: "#f4f4f5"});
        s.setCell(0, 1, {value: "목표", bold: true, fill: "#f4f4f5", align: "right"});
        s.setCell(1, 0, {value: "기본 항목"});
        s.setCell(1, 1, {value: 100000, numberFormat: "currency"});
        s.setCell(2, 0, {value: "합계", bold: true, fill: "#fafafa"});
        s.setCell(2, 1, {formula: "=SUM(B2:B2)", bold: true, fill: "#fafafa", numberFormat: "currency"});
        return;
    }

    if (profile.tier === "company") {
        const execTs = profile.teamspaces[0]?.id ?? defaultTsId;
        const engTs = profile.teamspaces[profile.teamspaces.length - 1]?.id ?? defaultTsId;
        const docId = `doc-${prefix}-handbook`;
        const secId = `doc-${prefix}-security`;
        const specId = `spec-${prefix}-rfc`;
        ws.createUnit({
            id: docId,
            kind: "doc",
            title: `${profile.name} 핸드북`,
            teamspaceId: execTs,
            classification: "internal",
        });
        office.doc(docId).appendSection({
            heading: `${profile.name} 전사 핸드북`,
            level: 1,
            body: profile.description || "전사 거버넌스 정책(Worktree PR 강제, 외부 공유 차단, 감사 로그)이 기본 적용된 워크스페이스입니다.",
        });
        ws.createUnit({
            id: secId,
            kind: "doc",
            title: "보안 · 접근 통제 정책",
            teamspaceId: engTs,
            classification: "restricted",
        });
        office.doc(secId).appendSection({
            heading: "보안 · 접근 통제 정책 (RESTRICTED)",
            level: 1,
            body: "Restricted 기밀 문서로 외부 공유 및 비인가 AI 접근이 차단됩니다.",
        });
        ws.createUnit({
            id: specId,
            kind: "spec",
            title: "전사 표준 아키텍처 RFC",
            teamspaceId: engTs,
            classification: "internal",
        });
        try {
            office.spec(specId).applyTemplate("rfc", {title: "전사 표준 아키텍처 RFC"});
        } catch {
            // Non-fatal
        }
        return;
    }

    // team tier
    const docId = `doc-${prefix}-home`;
    const dbId = `db-${prefix}-roadmap`;
    const specId = `spec-${prefix}-prd`;
    ws.createUnit({id: docId, kind: "doc", title: `${profile.name} 팀 홈`, classification: defaultCls});
    office.doc(docId).appendSection({
        heading: `${profile.name}`,
        level: 1,
        body: profile.description || "팀 협업과 실시간 문서·로드맵·기획서(PRD) 리뷰를 시작하세요.",
    });
    ws.createUnit({id: dbId, kind: "database", title: "팀 로드맵 DB", classification: defaultCls});
    office.db(dbId).setHeader({title: "팀 로드맵 DB", description: "팀 스프린트 및 마일스톤 추적"});
    ws.createUnit({id: specId, kind: "spec", title: "신규 기능 기획서 (PRD)", classification: defaultCls});
    try {
        office.spec(specId).applyTemplate("prd", {title: "신규 기능 기획서 (PRD)"});
    } catch {
        // Non-fatal
    }
}

function createWorkspaceRuntime(profile: WorkspaceProfile, mode: SessionMode): OfficeRuntime {
    const storage = createGuestStorageAdapter(profile.id);
    const ownerWs =
        mode === "local"
            ? new Workspace({actor: "solo-owner", storage})
            : new Workspace({actor: "owner-user", hubProvider: new InMemoryHubRegistry()});
    ownerWs.setWorkspaceProfile(profile);
    if (profile.id === "ws-team") {
        seedOfficeSuite(ownerWs);
    } else if (profile.id === "ws-personal") {
        seedPersonalWorkspace(ownerWs);
    } else if (profile.id === "ws-company") {
        seedCompanyWorkspace(ownerWs, profile);
    } else {
        seedCustomWorkspace(ownerWs, profile);
    }
    const harness = new AIWorkspaceHarness({workspace: ownerWs, autonomy: "proposal"});
    return {mode, serverConnected: false, ownerWs, harness, storage};
}

function firstRouteForWorkspace(ws: Workspace, preferredKind?: AppKind): RouteState {
    const units = ws.listUnits();
    if (preferredKind) {
        const match = units.find(u => classifyUnitKind(u) === preferredKind);
        if (match) return {kind: classifyUnitKind(match), unitId: match.id};
    }
    const first = units[0];
    if (first) return {kind: classifyUnitKind(first), unitId: first.id};
    return {kind: "doc", unitId: DEFAULT_ROUTES.doc.unitId};
}

function tierIconFor(tier: WorkspaceTier) {
    if (tier === "company") return Building2;
    if (tier === "team") return Users;
    return User;
}

const liveConnectPromises = new Map<string, Promise<OfficeRuntime | null>>();

async function connectLiveWorkspaceRuntime(
    profile: WorkspaceProfile,
    useTenantPath: boolean,
): Promise<OfficeRuntime | null> {
    const cacheKey = useTenantPath ? `tenant:${profile.id}` : "default";
    const inflight = liveConnectPromises.get(cacheKey);
    if (inflight) return inflight;

    const promise = (async (): Promise<OfficeRuntime | null> => {
        try {
            const res = await fetch("/api/health", {
                credentials: "include",
                signal: AbortSignal.timeout(4000),
            });
            if (!res.ok) {
                liveConnectPromises.delete(cacheKey);
                return null;
            }
            const origin = useTenantPath ? `/api/w/${encodeURIComponent(profile.id)}` : "";
            const storage = createGuestStorageAdapter(profile.id);
            const actor = `web_owner_${Math.random().toString(36).slice(2, 6)}`;
            const ownerWs = new Workspace({actor, hubProvider: new HttpHubProvider(origin)});
            await ownerWs.waitUntilMetaReady(4000);
            ownerWs.setWorkspaceProfile(profile);

            // Seed starter units ONLY when this workspace has zero units persisted on the server
            if (ownerWs.listUnits().length === 0) {
                if (!useTenantPath || profile.id === "ws-team") {
                    seedOfficeSuite(ownerWs);
                } else if (profile.id === "ws-personal") {
                    seedPersonalWorkspace(ownerWs);
                } else if (profile.id === "ws-company") {
                    seedCompanyWorkspace(ownerWs, profile);
                } else {
                    seedCustomWorkspace(ownerWs, profile);
                }
                // Wait briefly for initial seeded envelopes to flush, then release background unit SSE streams
                // so HTTP/1.1 never exhausts the browser's 6-connection-per-origin pool
                await new Promise(r => setTimeout(r, 350));
                ownerWs.closeOtherUnits(null);
            }

            const harness = new AIWorkspaceHarness({workspace: ownerWs, autonomy: "proposal"});
            return {mode: "sync", serverConnected: true, ownerWs, harness, storage};
        } catch {
            liveConnectPromises.delete(cacheKey);
            return null;
        }
    })();
    liveConnectPromises.set(cacheKey, promise);
    return promise;
}

interface ServerAuthState {
    checked: boolean;
    available: boolean;
    accountsActive: boolean;
    setupRequired: boolean;
    allowSignup: boolean;
    authenticated: boolean;
    user: AuthUser | null;
}

interface AuthMeApiResponse {
    authMode?: string;
    accountsActive?: boolean;
    setupRequired?: boolean;
    allowSignup?: boolean;
    authenticated?: boolean;
    user?: AuthUser | null;
    workspaces?: Array<{
        id: string;
        name: string;
        tier: WorkspaceTier;
        profile?: Partial<WorkspaceProfile>;
        role?: string;
        createdAt?: string;
    }>;
}


function clearInviteParamFromUrl(): void {
    try {
        const url = new URL(window.location.href);
        if (!url.searchParams.has("invite")) return;
        url.searchParams.delete("invite");
        window.history.replaceState(null, "", `${url.pathname}${url.search}${url.hash}`);
    } catch {
        // Ignore URL manipulation errors
    }
}

function createEmptyPlaceholderRuntime(profile: WorkspaceProfile): OfficeRuntime {
    const storage = createGuestStorageAdapter(profile.id);
    const ownerWs = new Workspace({actor: "pending-auth", hubProvider: new InMemoryHubRegistry()});
    ownerWs.setWorkspaceProfile(profile);
    const harness = new AIWorkspaceHarness({workspace: ownerWs, autonomy: "proposal"});
    return {mode: "sync", serverConnected: false, ownerWs, harness, storage};
}

export function App() {
    const initialSite = useMemo(() => parseSitePageMode(window.location.pathname), []);
    const [siteMode, setSiteMode] = useState<SitePageMode>(initialSite.mode);
    const [docsSlug, setDocsSlug] = useState<string>(initialSite.docsSlug);
    const [profiles, setProfiles] = useState<WorkspaceProfile[]>(() => loadWorkspaceProfiles());
    const [activeWorkspaceId, setActiveWorkspaceId] = useState<string>(() =>
        resolveInitialWorkspaceId(loadWorkspaceProfiles(), window.location.pathname, window.location.search),
    );
    const runtimeCacheRef = useRef<Map<string, OfficeRuntime>>(new Map());
    const [mode, setMode] = useState<SessionMode>("sync");
    const [runtime, setRuntime] = useState<OfficeRuntime>(() => {
        const initProfiles = loadWorkspaceProfiles();
        const initWsId = resolveInitialWorkspaceId(initProfiles, window.location.pathname, window.location.search);
        const initProfile = initProfiles.find(p => p.id === initWsId) ?? initProfiles[0];
        // In self-hosted app build, never seed public demo documents ("Q4 제품 전략 보고서") before auth
        if (IS_APP_BUILD) {
            return createEmptyPlaceholderRuntime(initProfile);
        }
        const rt = createWorkspaceRuntime(initProfile, "sync");
        runtimeCacheRef.current.set(initProfile.id, rt);
        return rt;
    });
    const [route, setRoute] = useState<RouteState>(() => {
        const parsed = parseRoute(window.location.pathname);
        const explicitId = parseExplicitUnitId(window.location.pathname);
        if (explicitId) return parsed;
        const initProfiles = loadWorkspaceProfiles();
        const initWsId = resolveInitialWorkspaceId(initProfiles, window.location.pathname, window.location.search);
        const cached = runtimeCacheRef.current.get(initWsId);
        if (cached && initWsId !== "ws-team") {
            return firstRouteForWorkspace(cached.ownerWs, parsed.kind);
        }
        return parsed;
    });
    const [look, setLook] = useState<OfficeLook>(() => parseInitialLook());
    const [theme, setTheme] = useState<OfficeTheme>(() => parseInitialTheme());
    const [viewportWidth, setViewportWidth] = useState<number>(() =>
        typeof window !== "undefined" ? window.innerWidth : 1280,
    );
    const isSidebarOverlay = viewportWidth < 960;
    const [sidebarOpen, setSidebarOpen] = useState<boolean>(() => {
        try {
            const saved = window.localStorage.getItem(SIDEBAR_STORAGE_KEY);
            if (saved === "1") return true;
            if (saved === "0") return false;
        } catch {
            // Ignore storage errors
        }
        return false;
    });
    const [workspaceHomeOpen, setWorkspaceHomeOpen] = useState<boolean>(() =>
        typeof window !== "undefined"
            ? isWorkspaceHomePath(window.location.pathname) ||
              (IS_APP_BUILD && isLandingPath(window.location.pathname))
            : false,
    );
    const [launcherOpen, setLauncherOpen] = useState(false);
    const [wsMenuOpen, setWsMenuOpen] = useState(false);
    const wsMenuRef = useRef<HTMLDivElement | null>(null);
    const [wsCreateOpen, setWsCreateOpen] = useState(false);
    const [wsSettingsOpen, setWsSettingsOpen] = useState(false);
    const [serverAuthState, setServerAuthState] = useState<ServerAuthState>({
        checked: false,
        available: false,
        accountsActive: false,
        setupRequired: false,
        allowSignup: false,
        authenticated: false,
        user: null,
    });
    const [authModalOpen, setAuthModalOpen] = useState(false);
    const [pendingInviteToken, setPendingInviteToken] = useState<string | null>(() => {
        if (typeof window === "undefined") return null;
        return new URLSearchParams(window.location.search).get("invite")?.trim() || null;
    });
    const [pendingGuestClaim, setPendingGuestClaim] = useState<PendingGuestClaim | null>(null);
    const [guestClaimBusy, setGuestClaimBusy] = useState(false);
    const [serverAuditLogs, setServerAuditLogs] = useState<WorkspaceAuditEntry[] | null>(null);
    const [filesOpen, setFilesOpen] = useState(false);
    const [reviewOpen, setReviewOpen] = useState(false);
    const [agentsOpen, setAgentsOpen] = useState(false);
    const [simRunning, setSimRunning] = useState(false);
    const [lintOpen, setLintOpen] = useState(false);
    const [previewOpen, setPreviewOpen] = useState(false);
    const [previewLintOverlay, setPreviewLintOverlay] = useState(true);
    const [previewSlideIdx, setPreviewSlideIdx] = useState(0);
    const [cmdkOpen, setCmdkOpen] = useState(false);
    const [cmdkQuery, setCmdkQuery] = useState("");
    const [cmdkIdx, setCmdkIdx] = useState(0);
    const cmdkInputRef = useRef<HTMLInputElement | null>(null);
    const [worktrees, setWorktrees] = useState<WorktreeDiffReport[]>([]);
    const [tick, setTick] = useState(0);
    const [notice, setNotice] = useState("");
    useEffect(() => {
        if (!notice) return;
        const timer = window.setTimeout(() => setNotice(""), 2400);
        return () => window.clearTimeout(timer);
    }, [notice]);
    const [shareOpen, setShareOpen] = useState(false);
    const [backlinksOpen, setBacklinksOpen] = useState(false);
    const backlinksRef = useRef<HTMLDivElement | null>(null);
    const [nameDraft, setNameDraft] = useState("");
    const useTenantApiPath = serverAuthState.accountsActive || activeWorkspaceId !== "ws-team";
    const apiPrefix = useTenantApiPath ? `/api/w/${encodeURIComponent(activeWorkspaceId)}` : "/api";
    const {self: localPeer, peers: unitPeers, setDisplayName} = useUnitPresence(
        route.unitId,
        runtime.serverConnected,
        useTenantApiPath ? activeWorkspaceId : undefined,
    );
    const {locale, toggleLocale, t} = useLocale();

    const activeProfile: WorkspaceProfile = useMemo(
        () => profiles.find(p => p.id === activeWorkspaceId) ?? profiles[0] ?? createDefaultWorkspaceProfiles()[1],
        [profiles, activeWorkspaceId],
    );
    const fullAppModeRequested = useMemo(() => {
        const viteAppMode = (import.meta as unknown as {env?: {VITE_APP_MODE?: string}}).env?.VITE_APP_MODE;
        if (viteAppMode === "app") return true;
        if (typeof window === "undefined") return false;
        const params = new URLSearchParams(window.location.search);
        return params.get("appMode") === "full" || params.has("ws");
    }, [siteMode, route.unitId, tick]);
    const multiWorkspaceEnabled = runtime.serverConnected || serverAuthState.available || fullAppModeRequested;
    const liveBackendConnected = runtime.serverConnected || serverAuthState.available;

    const getOrCreateCachedRuntime = (profile: WorkspaceProfile, targetMode: SessionMode = mode): OfficeRuntime => {
        const cached = runtimeCacheRef.current.get(profile.id);
        if (cached && cached.mode === targetMode) {
            cached.ownerWs.setWorkspaceProfile(profile);
            return cached;
        }
        const created = createWorkspaceRuntime(profile, targetMode);
        runtimeCacheRef.current.set(profile.id, created);
        return created;
    };

    const hydrateServerWorkspaces = (
        rawWorkspaces: Array<{
            id: string;
            name: string;
            tier: WorkspaceTier;
            profile?: Partial<WorkspaceProfile>;
            createdAt?: string;
        }>,
        preferredWsId?: string,
    ): WorkspaceProfile | null => {
        if (!Array.isArray(rawWorkspaces) || rawWorkspaces.length === 0) return null;
        const hydrated = rawWorkspaces.map(normalizeServerWorkspaceProfile);
        setProfiles(hydrated);
        saveWorkspaceProfiles(hydrated);

        const targetProfile =
            (preferredWsId ? hydrated.find(p => p.id === preferredWsId) : undefined) ??
            hydrated.find(p => p.id === activeWorkspaceId) ??
            hydrated.find(p => p.id === "ws-team") ??
            hydrated[0];

        if (targetProfile) {
            if (targetProfile.id === activeWorkspaceId) {
                runtime.ownerWs.setWorkspaceProfile(targetProfile);
            } else {
                const nextRt = getOrCreateCachedRuntime(targetProfile);
                setActiveWorkspaceId(targetProfile.id);
                setRuntime(nextRt);
                try {
                    window.localStorage.setItem(WS_ACTIVE_STORAGE_KEY, targetProfile.id);
                } catch {
                    // Ignore storage errors
                }
            }
            setTick(t => t + 1);
        }
        return targetProfile ?? null;
    };

    // Probe live backend authentication status (/api/auth/me) without breaking static Public Demo
    useEffect(() => {
        let cancelled = false;
        const probeAuth = async () => {
            try {
                const res = await fetch("/api/auth/me", {
                    credentials: "include",
                    signal: AbortSignal.timeout(4000),
                });
                if (!res.ok) {
                    if (!cancelled) {
                        setServerAuthState(prev => ({...prev, checked: true, available: false}));
                    }
                    return;
                }
                const data = (await res.json()) as AuthMeApiResponse;
                if (cancelled) return;

                let resolvedUser = data.user ?? null;
                let resolvedWorkspaces = Array.isArray(data.workspaces) ? data.workspaces : [];
                let isAuthenticated = Boolean(data.authenticated && resolvedUser);

                // If user already has an active session and visited ?invite=<token>, accept automatically
                const initialInvite = new URLSearchParams(window.location.search).get("invite")?.trim() || null;
                let joinedWsId: string | undefined;
                if (isAuthenticated && initialInvite) {
                    try {
                        const acceptRes = await fetch(
                            `/api/invitations/${encodeURIComponent(initialInvite)}/accept`,
                            {
                                method: "POST",
                                credentials: "include",
                            },
                        );
                        if (acceptRes.ok) {
                            const acceptData = (await acceptRes.json().catch(() => null)) as {
                                workspace?: {id?: string};
                            } | null;
                            joinedWsId = acceptData?.workspace?.id;
                            const refreshRes = await fetch("/api/auth/me", {credentials: "include"});
                            if (refreshRes.ok) {
                                const refreshData = (await refreshRes.json()) as AuthMeApiResponse;
                                if (refreshData.user) resolvedUser = refreshData.user;
                                if (Array.isArray(refreshData.workspaces)) {
                                    resolvedWorkspaces = refreshData.workspaces;
                                }
                                isAuthenticated = Boolean(refreshData.authenticated && resolvedUser);
                            }
                        }
                    } catch {
                        // Non-fatal
                    }
                    if (!cancelled) {
                        setPendingInviteToken(null);
                        clearInviteParamFromUrl();
                    }
                }

                if (cancelled) return;
                setServerAuthState({
                    checked: true,
                    available: true,
                    accountsActive: Boolean(data.accountsActive),
                    setupRequired: Boolean(data.setupRequired),
                    allowSignup: Boolean(data.allowSignup),
                    authenticated: isAuthenticated,
                    user: resolvedUser,
                });

                if (isAuthenticated && resolvedUser) {
                    setDisplayName(resolvedUser.name);
                    if (data.accountsActive && isLandingPath(window.location.pathname)) {
                        setSiteMode("editor");
                        setWorkspaceHomeOpen(true);
                    }
                    if (resolvedWorkspaces.length > 0) {
                        hydrateServerWorkspaces(resolvedWorkspaces, joinedWsId);
                    }
                }
            } catch {
                // Public Demo / static site: no backend available, keep zero errors & zero modal
                if (!cancelled) {
                    setServerAuthState(prev => ({...prev, checked: true, available: false}));
                }
            }
        };
        void probeAuth();
        return () => {
            cancelled = true;
        };
    }, []);

    // Fetch live server audit logs when WorkspaceSettingsModal is opened
    const fetchServerAuditLogs = async (wsId: string) => {
        if (!liveBackendConnected) return;
        try {
            const res = await fetch(`/api/w/${encodeURIComponent(wsId)}/audit?limit=200`, {
                credentials: "include",
            });
            if (!res.ok) return;
            const data = (await res.json()) as {entries?: WorkspaceAuditEntry[]};
            if (Array.isArray(data.entries)) {
                setServerAuditLogs(data.entries);
            }
        } catch {
            // Fall back smoothly to local audit logs
        }
    };

    useEffect(() => {
        if (!wsSettingsOpen || !liveBackendConnected) {
            setServerAuditLogs(null);
            return;
        }
        void fetchServerAuditLogs(activeProfile.id);
    }, [wsSettingsOpen, activeProfile.id, liveBackendConnected, serverAuthState.authenticated]);

    const handleAuthenticated = (payload: {user: AuthUser; workspaces: AuthWorkspaceItem[]}) => {
        if (!runtime.serverConnected && runtime.ownerWs.actor !== "pending-auth") {
            const claim = extractClaimableGuestSnapshot(runtime.ownerWs, activeWorkspaceId);
            if (claim) {
                setPendingGuestClaim(claim);
            }
        }
        setServerAuthState(prev => ({
            ...prev,
            checked: true,
            available: true,
            setupRequired: false,
            authenticated: true,
            user: payload.user,
        }));
        setAuthModalOpen(false);
        setDisplayName(payload.user.name);
        const hadInvite = Boolean(pendingInviteToken);
        if (pendingInviteToken) {
            setPendingInviteToken(null);
            clearInviteParamFromUrl();
        }
        const target = hydrateServerWorkspaces(payload.workspaces);
        const landingOrHome =
            hadInvite ||
            siteMode === "landing" ||
            workspaceHomeOpen ||
            isLandingPath(window.location.pathname) ||
            !parseExplicitUnitId(window.location.pathname);
        if (landingOrHome) {
            const targetWsId = target?.id ?? activeWorkspaceId;
            const params = new URLSearchParams();
            params.set("look", look);
            if (targetWsId !== "ws-team" || IS_APP_BUILD) {
                params.set("ws", targetWsId);
            }
            window.history.pushState(null, "", `${withBase("/workspace")}?${params.toString()}`);
            setSiteMode("editor");
            setWorkspaceHomeOpen(true);
        }
        setNotice(
            t(
                `${payload.user.name}님으로 로그인했습니다.`,
                `Signed in as ${payload.user.name}.`,
            ),
        );
    };

    const handleLogout = async () => {
        try {
            await fetch("/api/auth/logout", {
                method: "POST",
                credentials: "include",
            });
        } catch {
            // Clear client auth state even if network request fails
        }
        liveConnectPromises.clear();
        for (const cachedRt of runtimeCacheRef.current.values()) {
            try {
                cachedRt.ownerWs.dispose({discardHistory: true});
            } catch {
                // Ignore disposal errors
            }
        }
        runtimeCacheRef.current.clear();
        setRuntime(createEmptyPlaceholderRuntime(activeProfile));
        setWorkspaceHomeOpen(IS_APP_BUILD);
        if (IS_APP_BUILD || serverAuthState.accountsActive) {
            window.history.replaceState(null, "", withBase("/"));
        }
        setServerAuthState(prev => ({
            ...prev,
            authenticated: false,
            user: null,
        }));
        setServerAuditLogs(null);
        setNotice(t("로그아웃되었습니다.", "Signed out."));
    };

    const toggleSidebar = () => {
        setSidebarOpen(prev => {
            const next = !prev;
            try {
                window.localStorage.setItem(SIDEBAR_STORAGE_KEY, next ? "1" : "0");
            } catch {
                // Ignore storage errors
            }
            return next;
        });
    };

    useEffect(() => {
        const onResize = () => setViewportWidth(window.innerWidth);
        window.addEventListener("resize", onResize);
        return () => window.removeEventListener("resize", onResize);
    }, []);

    const prevAuthRef = useRef(serverAuthState.authenticated);
    useEffect(() => {
        const wasAuth = prevAuthRef.current;
        prevAuthRef.current = serverAuthState.authenticated;
        if (!wasAuth && serverAuthState.authenticated && viewportWidth >= 1180) {
            try {
                if (window.localStorage.getItem(SIDEBAR_STORAGE_KEY) === null) {
                    setSidebarOpen(true);
                }
            } catch {
                setSidebarOpen(true);
            }
        }
    }, [serverAuthState.authenticated, viewportWidth]);

    useEffect(() => {
        const onKey = (e: KeyboardEvent) => {
            if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
                e.preventDefault();
                setCmdkOpen(o => {
                    const next = !o;
                    if (next) {
                        setCmdkQuery("");
                        setCmdkIdx(0);
                        setTimeout(() => cmdkInputRef.current?.focus(), 0);
                    }
                    return next;
                });
            } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "o") {
                e.preventDefault();
                setFilesOpen(o => !o);
            } else if ((e.metaKey || e.ctrlKey) && (e.key === "\\" || e.code === "Backslash")) {
                e.preventDefault();
                toggleSidebar();
            } else if (e.key === "Escape") {
                if (cmdkOpen) setCmdkOpen(false);
                if (filesOpen) setFilesOpen(false);
                if (backlinksOpen) setBacklinksOpen(false);
                if (wsMenuOpen) setWsMenuOpen(false);
            }
        };
        window.addEventListener("keydown", onKey);
        return () => window.removeEventListener("keydown", onKey);
    }, [cmdkOpen, filesOpen, backlinksOpen, wsMenuOpen]);

    useEffect(() => {
        if (!backlinksOpen) return;
        const onMouseDown = (e: MouseEvent) => {
            if (backlinksRef.current && !backlinksRef.current.contains(e.target as Node)) {
                setBacklinksOpen(false);
            }
        };
        document.addEventListener("mousedown", onMouseDown);
        return () => document.removeEventListener("mousedown", onMouseDown);
    }, [backlinksOpen]);

    useEffect(() => {
        if (!wsMenuOpen) return;
        const onMouseDown = (e: MouseEvent) => {
            if (wsMenuRef.current && !wsMenuRef.current.contains(e.target as Node)) {
                setWsMenuOpen(false);
            }
        };
        document.addEventListener("mousedown", onMouseDown);
        return () => document.removeEventListener("mousedown", onMouseDown);
    }, [wsMenuOpen]);

    useEffect(() => {
        setBacklinksOpen(false);
    }, [route.kind, route.unitId]);

    const switchLook = (next: OfficeLook) => {
        setLook(next);
        try {
            window.localStorage.setItem("doc-office-look", next);
        } catch {
            // Ignore storage errors
        }
        const url = new URL(window.location.href);
        url.searchParams.set("look", next);
        window.history.replaceState(null, "", `${url.pathname}${url.search}`);
    };

    useEffect(() => {
        document.documentElement.dataset.theme = theme;
        try {
            window.localStorage.setItem("doc-office-theme", theme);
        } catch {
            // Ignore storage errors
        }
    }, [theme]);

    const toggleTheme = () => {
        setTheme(prev => (prev === "dark" ? "light" : "dark"));
    };

    const bump = () => setTick(t => t + 1);

    // Subscribe to live __workspace_meta__ updates so Sidebar & Home Dashboard stay synced across tabs & reloads
    useEffect(() => {
        return runtime.ownerWs.subscribeMeta(() => {
            setTick(t => t + 1);
        });
    }, [runtime]);

    // Upgrade automatically to live HTTP/SSE + SQLite sync server for EVERY workspace when apps/server is running
    useEffect(() => {
        if (mode !== "sync" || runtime.serverConnected) return;
        if (!serverAuthState.checked || !serverAuthState.available) return;
        if (serverAuthState.accountsActive && !serverAuthState.authenticated) return;
        let cancelled = false;
        const targetProfile = profiles.find(p => p.id === activeWorkspaceId) ?? activeProfile;
        const tenantScoped = serverAuthState.accountsActive || targetProfile.id !== "ws-team";
        void connectLiveWorkspaceRuntime(targetProfile, tenantScoped).then(live => {
            if (!live || cancelled) return;
            live.ownerWs.setWorkspaceProfile(targetProfile);
            const oldRt = runtimeCacheRef.current.get(targetProfile.id);
            runtimeCacheRef.current.set(targetProfile.id, live);
            setRuntime(live);
            if (!workspaceHomeOpen && !live.ownerWs.getUnitMeta(route.unitId)) {
                if (IS_APP_BUILD || serverAuthState.accountsActive) {
                    // Stale/demo URL (e.g. /doc/doc-q4-plan) that doesn't exist in this user's workspace -> redirect cleanly to Workspace Home
                    setWorkspaceHomeOpen(true);
                } else {
                    const nextRoute = firstRouteForWorkspace(live.ownerWs, route.kind);
                    setRoute(nextRoute);
                }
            }
            setTick(t => t + 1);
            // Defer disposal until after React unmounts editors bound to oldWs
            if (oldRt && oldRt.ownerWs !== live.ownerWs) {
                const oldWs = oldRt.ownerWs;
                setTimeout(() => {
                    try {
                        oldWs.dispose({discardHistory: true});
                    } catch {
                        // Ignore if doc-sync has pending local state during handoff
                    }
                }, 50);
            }
        });
        return () => {
            cancelled = true;
        };
    }, [
        mode,
        activeWorkspaceId,
        runtime.serverConnected,
        serverAuthState.checked,
        serverAuthState.available,
        serverAuthState.accountsActive,
        serverAuthState.authenticated,
    ]);

    // Poll pending AI Worktrees from apps/server for Human PR Review & 1-click Merge
    useEffect(() => {
        if (!runtime.serverConnected) {
            setWorktrees([]);
            return;
        }
        let active = true;
        const fetchWorktrees = async () => {
            try {
                const res = await fetch(`${apiPrefix}/worktrees`, {credentials: "include"});
                if (!res.ok || !active) return;
                const data = (await res.json()) as {worktrees?: WorktreeDiffReport[]};
                if (active && Array.isArray(data.worktrees)) setWorktrees(data.worktrees);
            } catch {
                // Ignore transient poll errors
            }
        };
        void fetchWorktrees();
        const timer = setInterval(() => void fetchWorktrees(), 2000);
        return () => {
            active = false;
            clearInterval(timer);
        };
    }, [runtime.serverConnected, apiPrefix]);

    // Keep at most 1 live unit SSE stream + 1 active workspace meta SSE stream open per tab (max 2 SSE sockets total),
    // even under rapid file switching (never debounce-starve cleanup of older units!)
    const prevLiveUnitRef = useRef<{ws: Workspace; unitId: string | null} | null>(null);
    useEffect(() => {
        if (!runtime.serverConnected) return;
        const keepId = workspaceHomeOpen ? null : route.unitId;
        const prev = prevLiveUnitRef.current;
        prevLiveUnitRef.current = {ws: runtime.ownerWs, unitId: keepId};

        // Immediately close all older cached units except current + just-left unit so rapid navigation never piles up sockets
        if (prev && prev.ws === runtime.ownerWs && prev.unitId && prev.unitId !== keepId) {
            for (const meta of runtime.ownerWs.listUnits()) {
                if (meta.id !== keepId && meta.id !== prev.unitId) {
                    runtime.ownerWs.closeUnit(meta.id);
                }
            }
            const leavingWs = prev.ws;
            const leavingId = prev.unitId;
            window.setTimeout(() => {
                if (prevLiveUnitRef.current?.ws === leavingWs && prevLiveUnitRef.current?.unitId === leavingId) return;
                leavingWs.closeUnit(leavingId);
            }, 250);
        } else {
            runtime.ownerWs.closeOtherUnits(keepId);
        }

        // Dispose any other inactive server-connected workspaces so their __workspace_meta__ streams don't accumulate
        for (const [wsId, cachedRt] of [...runtimeCacheRef.current.entries()]) {
            if (cachedRt === runtime || !cachedRt.serverConnected) continue;
            runtimeCacheRef.current.delete(wsId);
            liveConnectPromises.delete(`tenant:${wsId}`);
            window.setTimeout(() => {
                try {
                    cachedRt.ownerWs.dispose({discardHistory: true});
                } catch {
                    // Ignore disposal errors
                }
            }, 250);
        }
    }, [runtime, route.unitId, workspaceHomeOpen]);

    // Poll Multi-Agent Coordination state (/collab/state) when server is connected (zero persistent SSE sockets)
    useEffect(() => {
        if (!runtime.serverConnected) return;
        let active = true;
        const pollCollab = async () => {
            try {
                const res = await fetch(`${apiPrefix}/collab/state`, {credentials: "include"});
                if (!res.ok || !active) return;
                const snapshot = (await res.json()) as CollabSnapshot;
                if (active && snapshot) {
                    createOffice(runtime.ownerWs).collab.importSnapshot(snapshot);
                    setTick(t => t + 1);
                }
            } catch {
                // Ignore transient poll errors
            }
        };
        void pollCollab();
        const timer = window.setInterval(() => void pollCollab(), 4000);
        return () => {
            active = false;
            window.clearInterval(timer);
        };
    }, [runtime, apiPrefix]);

    const handleMergeWorktree = async (worktreeId: string, force = false) => {
        const res = await fetch(`${apiPrefix}/worktrees/${encodeURIComponent(worktreeId)}/merge`, {
            method: "POST",
            credentials: "include",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({force}),
        });
        if (res.ok) {
            setWorktrees(prev => prev.filter(w => w.worktreeId !== worktreeId));
            setNotice(force ? "AI Worktree 강제 머지 완료" : "AI Worktree 머지 완료 (SSE 실시간 반영)");
            bump();
        }
    };

    const handleDiscardWorktree = async (worktreeId: string) => {
        const res = await fetch(`${apiPrefix}/worktrees/${encodeURIComponent(worktreeId)}/discard`, {
            method: "POST",
            credentials: "include",
        });
        if (res.ok) {
            setWorktrees(prev => prev.filter(w => w.worktreeId !== worktreeId));
            setNotice("AI Worktree 초안을 거절했습니다.");
        }
    };

    const activeLint: UnitLintReport | null = useMemo(() => {
        if (
            workspaceHomeOpen ||
            route.kind === "board" ||
            route.kind === "form" ||
            route.kind === "database" ||
            route.kind === "notebook" ||
            route.kind === "spec"
        ) {
            return null;
        }
        try {
            return createOffice(runtime.ownerWs).lintUnit(route.unitId);
        } catch {
            return null;
        }
    }, [runtime, route.kind, route.unitId, workspaceHomeOpen, tick]);

    const bindingStatus = useMemo(() => {
        // In live HTTP/SSE mode, avoid scanning every closed unit in the workspace (which would open SSE streams per unit)
        if (runtime.serverConnected) {
            return {totalBindings: 0, updatedCount: 0, staleCount: 0, errorCount: 0, bindings: []};
        }
        try {
            return createOffice(runtime.ownerWs).listBindings();
        } catch {
            return {totalBindings: 0, updatedCount: 0, staleCount: 0, errorCount: 0, bindings: []};
        }
    }, [runtime, tick]);

    const wikiGraph = useMemo(() => {
        if (runtime.serverConnected) {
            // Build lightweight metadata-only wiki page tree without opening background DocUnits over SSE
            const docUnits = runtime.ownerWs.listUnits().filter(u => u.kind === "doc");
            const pages = docUnits.map(u => ({
                unitId: u.id,
                title: u.title,
                parentId: null as string | null,
                excerpt: "",
                wordCount: 0,
                outgoingLinks: [] as Array<{raw: string; targetUnitId: string | null; targetTitle: string}>,
                backlinks: [] as Array<{fromUnitId: string; fromTitle: string; snippet: string}>,
            }));
            return {
                totalPages: pages.length,
                totalLinks: 0,
                brokenLinks: [] as Array<{fromUnitId: string; targetRaw: string}>,
                pages,
            };
        }
        try {
            return createOffice(runtime.ownerWs).wikiGraph();
        } catch {
            return null;
        }
    }, [runtime, tick]);

    const linkedSpecs = useMemo(() => {
        if (
            workspaceHomeOpen ||
            runtime.serverConnected ||
            (route.kind !== "sheet" &&
                route.kind !== "database" &&
                route.kind !== "notebook" &&
                route.kind !== "slide" &&
                route.kind !== "board" &&
                route.kind !== "form" &&
                route.kind !== "doc")
        ) {
            return [];
        }
        try {
            const edges = buildTraceabilityGraph(runtime.ownerWs).backlinksByUnitId[route.unitId] ?? [];
            const bySpec = new Map<string, {relations: Set<TraceabilityRelation>; hints: string[]}>();
            for (const edge of edges) {
                if (edge.fromKind !== "spec") continue;
                let bucket = bySpec.get(edge.fromUnitId);
                if (!bucket) {
                    bucket = {relations: new Set<TraceabilityRelation>(), hints: []};
                    bySpec.set(edge.fromUnitId, bucket);
                }
                bucket.relations.add(edge.relation);
                if (edge.label && !bucket.hints.includes(edge.label)) {
                    bucket.hints.push(edge.label);
                }
            }
            const results: Array<{
                specUnitId: string;
                specKey: string;
                title: string;
                relations: TraceabilityRelation[];
                hints: string[];
            }> = [];
            for (const [specUnitId, info] of bySpec) {
                const meta = runtime.ownerWs.getUnitMeta(specUnitId);
                let specKey = "SPEC";
                let title = meta?.title ?? specUnitId;
                try {
                    const specUnit = runtime.ownerWs.openUnit(specUnitId);
                    if (specUnit instanceof DocUnit) {
                        const headerNode = (specUnit.readModel().children ?? []).find(c => c.type === "spec-header");
                        const attrs = (headerNode?.attrs ?? {}) as Record<string, unknown>;
                        if (typeof attrs.specKey === "string" && attrs.specKey.trim()) {
                            specKey = attrs.specKey.trim();
                        }
                        if (typeof attrs.title === "string" && attrs.title.trim() && attrs.title.trim() !== "새 기획서") {
                            title = attrs.title.trim();
                        }
                    }
                } catch {
                    // Fallback to unit meta title
                }
                results.push({
                    specUnitId,
                    specKey,
                    title,
                    relations: Array.from(info.relations),
                    hints: info.hints,
                });
            }
            return results;
        } catch {
            return [];
        }
    }, [runtime, route.kind, route.unitId, tick]);

    const formatBacklinkRelation = (rel: TraceabilityRelation): string => {
        switch (rel) {
            case "spec_embed":
                return t("임베드", "Embed");
            case "live_binding":
                return t("라이브 바인딩", "Live Binding");
            case "req_db_record":
                return t("요구사항 연동", "REQ Link");
            case "linked_sheet":
                return t("KPI 시트", "KPI Sheet");
            case "linked_db":
                return t("실행 DB", "Execution DB");
            case "linked_deck":
                return t("요약 덱", "Summary Deck");
            case "project_member":
                return t("프로젝트 허브", "Project Hub");
        }
    };

    useEffect(() => {
        if (siteMode !== "editor" || route.kind !== "doc") return;
        let docUnit: DocUnit | null = null;
        try {
            if (runtime.ownerWs.getUnitMeta(route.unitId)?.kind === "doc") {
                docUnit = createOffice(runtime.ownerWs).doc(route.unitId).unit;
            }
        } catch {
            docUnit = null;
        }
        if (!docUnit) return;
        let timer: ReturnType<typeof setTimeout> | null = null;
        const unsub = docUnit.client.subscribe({
            update: () => {
                if (timer) clearTimeout(timer);
                timer = setTimeout(() => setTick(t => t + 1), 220);
            },
        });
        return () => {
            if (timer) clearTimeout(timer);
            unsub();
        };
    }, [runtime, siteMode, route.kind, route.unitId]);

    const handleCreateWikiPage = (pageTitle: string, parentTitle?: string) => {
        const cleanTitle = pageTitle.trim();
        if (!cleanTitle) return;
        const slug = cleanTitle
            .toLowerCase()
            .replace(/[^a-z0-9가-힣]+/g, "-")
            .replace(/^-+|-+$/g, "")
            .slice(0, 28);
        const id = `doc-wiki-${slug || Date.now()}`;
        if (!runtime.ownerWs.getUnitMeta(id)) {
            runtime.ownerWs.createUnit({id, kind: "doc", title: cleanTitle});
            const office = createOffice(runtime.ownerWs);
            office.doc(id).appendSection({
                heading: cleanTitle,
                level: 1,
                body: parentTitle ? `상위: [[${parentTitle}]]\n새 위키 페이지 내용을 작성하세요.` : "새 위키 페이지 내용을 작성하세요.",
            });
        }
        bump();
        navigateTo("doc", id);
    };

    const handleSyncBindings = () => {
        try {
            const report = createOffice(runtime.ownerWs).syncBindings();
            setNotice(
                report.updatedCount > 0
                    ? `시트 바인딩 ${report.updatedCount}건 실시간 동기화 완료`
                    : report.totalBindings > 0
                      ? "모든 시트 바인딩이 최신 상태입니다."
                      : "동기화할 {{sheet!Cell}} 바인딩이 없습니다.",
            );
            bump();
        } catch {
            // Ignore
        }
    };

    const handleInspectBinding = (sheetId: string, cellRef: string): {formula: string; value: string; error?: string} => {
        try {
            const sheet = createOffice(runtime.ownerWs).sheet(sheetId);
            const grid = sheet.readRangeEvaluated(cellRef);
            const cell = grid[0]?.[0];
            return {formula: cell?.formula ?? "", value: cell?.formatted ?? ""};
        } catch (err) {
            return {formula: "", value: "#REF!", error: err instanceof Error ? err.message : String(err)};
        }
    };

    const handleGenerateDeckFromDoc = () => {
        try {
            const res = createOffice(runtime.ownerWs).generateDeckFromDoc({
                docUnitId: "doc-q4-plan",
                slideUnitId: "slide-exec",
                replace: false,
                theme: "clean-paper",
            });
            navigateTo("slide", "slide-exec");
            setNotice(`문서에서 슬라이드 ${res.slidesGenerated}장 자동 생성 완료 (총 ${res.totalSlides}장)`);
            bump();
        } catch {
            // Ignore
        }
    };

    const activePreview: UnitVisualPreview | null = useMemo(() => {
        if (!previewOpen) return null;
        try {
            return createOffice(runtime.ownerWs).renderPreview(route.unitId, {
                slideIndex: previewSlideIdx,
                showLintOverlay: previewLintOverlay,
            });
        } catch {
            return null;
        }
    }, [previewOpen, runtime, route.unitId, previewSlideIdx, previewLintOverlay, tick]);

    const handleDownloadPreviewSvg = () => {
        if (!activePreview) return;
        const blob = new Blob([activePreview.svg], {type: "image/svg+xml;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${route.unitId}-preview.svg`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
    };

    const handleAutoFixLint = () => {
        if (route.kind !== "slide") return;
        try {
            const fixed = createOffice(runtime.ownerWs).slide(route.unitId).autoFixLayout();
            setNotice(fixed > 0 ? `슬라이드 레이아웃 ${fixed}건 자동 수정 완료` : "수정할 레이아웃 이슈가 없습니다.");
            setLintOpen(false);
            bump();
        } catch {
            // Ignore
        }
    };

    // Keep browser URL in sync with current independent file route or /workspace home (preserving ?look= & ?ws=)
    useEffect(() => {
        if (siteMode !== "editor") return;
        const waitingOrGated =
            (IS_APP_BUILD && !serverAuthState.checked) ||
            (serverAuthState.available &&
                (serverAuthState.setupRequired || (serverAuthState.accountsActive && !serverAuthState.authenticated)));
        if (waitingOrGated) return;
        const expectedPath = workspaceHomeOpen
            ? withBase("/workspace")
            : withBase(`/${route.kind}/${encodeURIComponent(route.unitId)}`);
        const qs = window.location.search;
        if (window.location.pathname !== expectedPath) {
            window.history.replaceState(null, "", `${expectedPath}${qs}`);
        }
    }, [
        route,
        siteMode,
        workspaceHomeOpen,
        serverAuthState.checked,
        serverAuthState.available,
        serverAuthState.setupRequired,
        serverAuthState.accountsActive,
        serverAuthState.authenticated,
    ]);

    useEffect(() => {
        const onPop = () => {
            const parsed = parseSitePageMode(window.location.pathname);
            setSiteMode(parsed.mode);
            setDocsSlug(parsed.docsSlug);
            const targetWsId = resolveInitialWorkspaceId(profiles, window.location.pathname, window.location.search);
            const targetProfile = profiles.find(p => p.id === targetWsId);
            if (targetProfile && targetProfile.id !== activeWorkspaceId) {
                const nextRt = getOrCreateCachedRuntime(targetProfile);
                setActiveWorkspaceId(targetProfile.id);
                setRuntime(nextRt);
            }
            if (parsed.mode === "editor") {
                setRoute(parseRoute(window.location.pathname));
                setWorkspaceHomeOpen(isWorkspaceHomePath(window.location.pathname));
            }
            setTick(t => t + 1);
        };
        window.addEventListener("popstate", onPop);
        return () => window.removeEventListener("popstate", onPop);
    }, [profiles, activeWorkspaceId, mode]);

    const buildUnitHref = (kind: AppKind, unitId: string, wsIdOverride?: string): string => {
        const params = new URLSearchParams();
        params.set("look", look);
        const targetWs = wsIdOverride ?? activeWorkspaceId;
        const hasWsInUrl = new URLSearchParams(window.location.search).has("ws");
        if (wsIdOverride !== undefined || targetWs !== "ws-team" || hasWsInUrl) {
            params.set("ws", targetWs);
        }
        return `${withBase(`/${kind}/${encodeURIComponent(unitId)}`)}?${params.toString()}`;
    };

    const navigateTo = (kind: AppKind, unitId = DEFAULT_ROUTES[kind].unitId, wsIdOverride?: string) => {
        const target = buildUnitHref(kind, unitId, wsIdOverride);
        window.history.pushState(null, "", target);
        setSiteMode("editor");
        setWorkspaceHomeOpen(false);
        setRoute({kind, unitId});
        setPreviewSlideIdx(0);
        setLauncherOpen(false);
        setBacklinksOpen(false);
        setWsMenuOpen(false);
    };

    const switchWorkspace = (nextWsId: string) => {
        const targetProfile = profiles.find(p => p.id === nextWsId);
        if (!targetProfile) return;
        const nextRt = getOrCreateCachedRuntime(targetProfile);
        setActiveWorkspaceId(targetProfile.id);
        setRuntime(nextRt);
        try {
            window.localStorage.setItem(WS_ACTIVE_STORAGE_KEY, targetProfile.id);
        } catch {
            // Ignore storage errors
        }
        const firstRoute = firstRouteForWorkspace(nextRt.ownerWs);
        setWsMenuOpen(false);
        setShareOpen(false);
        setAgentsOpen(false);
        setLintOpen(false);
        navigateTo(firstRoute.kind, firstRoute.unitId, targetProfile.id);
        bump();
    };

    const handleCreateWorkspace = async (input: {
        name: string;
        tier: WorkspaceTier;
        description: string;
        starterDomains?: Array<"workflow" | "flags" | "api" | "timeline" | "diagram" | "dashboard" | "design" | "issue" | "schedule">;
    }) => {
        const now = new Date().toISOString();
        const ownerName = serverAuthState.user?.name || localPeer.name || "나";

        let serverProfile: WorkspaceProfile | null = null;
        if (liveBackendConnected) {
            try {
                const res = await fetch("/api/workspaces", {
                    method: "POST",
                    credentials: "include",
                    headers: {"content-type": "application/json"},
                    body: JSON.stringify({
                        name: input.name,
                        tier: input.tier,
                        description: input.description,
                    }),
                });
                if (res.ok) {
                    const data = (await res.json()) as {
                        workspace?: {
                            id: string;
                            name: string;
                            tier: WorkspaceTier;
                            profile?: Partial<WorkspaceProfile>;
                            createdAt?: string;
                        };
                    };
                    if (data.workspace?.id) {
                        serverProfile = normalizeServerWorkspaceProfile(data.workspace);
                    }
                }
            } catch {
                // Fall back smoothly to local workspace creation
            }
        }

        const id = serverProfile?.id ?? `ws-${input.tier}-${Date.now().toString(36)}`;
        const icon: WorkspaceProfile["icon"] =
            input.tier === "company" ? "building" : input.tier === "team" ? "users" : "user";
        const teamspaces: TeamspaceRecord[] =
            serverProfile && serverProfile.teamspaces.length > 0
                ? serverProfile.teamspaces
                : input.tier === "company"
                  ? [
                        {
                            id: `ts-exec-${Date.now().toString(36)}`,
                            key: "EXEC",
                            name: "경영·전략",
                            description: "전사 핸드북, OKR 및 주요 의사결정",
                            defaultRole: "viewer",
                            memberIds: ["usr-owner"],
                            createdAt: now,
                        },
                        {
                            id: `ts-prod-${(Date.now() + 1).toString(36)}`,
                            key: "PROD",
                            name: "제품·디자인",
                            description: "제품 기획 및 디자인 시스템",
                            defaultRole: "editor",
                            memberIds: ["usr-owner"],
                            createdAt: now,
                        },
                        {
                            id: `ts-eng-${(Date.now() + 2).toString(36)}`,
                            key: "ENG",
                            name: "엔지니어링",
                            description: "아키텍처 RFC 및 보안 정책",
                            defaultRole: "editor",
                            memberIds: ["usr-owner"],
                            createdAt: now,
                        },
                    ]
                  : [];
        const members: WorkspaceMember[] =
            serverProfile && serverProfile.members.length > 0
                ? serverProfile.members
                : input.tier === "personal"
                  ? [{id: "usr-owner", name: ownerName, role: "owner", kind: "human", teamspaceIds: [], addedAt: now}]
                  : [
                        {
                            id: "usr-owner",
                            name: ownerName,
                            email: serverAuthState.user?.email,
                            role: "owner",
                            kind: "human",
                            teamspaceIds: teamspaces.map(ts => ts.id),
                            addedAt: now,
                        },
                        {
                            id: `agent-assistant-${Date.now().toString(36)}`,
                            name: input.tier === "company" ? "corp-doc-bot" : "team-spec-agent",
                            role: "editor",
                            kind: "agent",
                            teamspaceIds: teamspaces.slice(1).map(ts => ts.id),
                            agentToolset: "compact",
                            addedAt: now,
                        },
                    ];
        const newProfile: WorkspaceProfile = serverProfile
            ? {
                  ...serverProfile,
                  teamspaces,
                  members,
              }
            : {
                  id,
                  name: input.name,
                  tier: input.tier,
                  description: input.description,
                  icon,
                  teamspaces,
                  members,
                  policy: defaultPolicyForTier(input.tier),
                  createdAt: now,
                  updatedAt: now,
              };
        const nextProfiles = [...profiles.filter(p => p.id !== newProfile.id), newProfile];
        setProfiles(nextProfiles);
        saveWorkspaceProfiles(nextProfiles);

        const liveRt =
            liveBackendConnected && (!serverAuthState.accountsActive || serverAuthState.authenticated)
                ? await connectLiveWorkspaceRuntime(newProfile, true)
                : null;
        const nextRt = liveRt ?? createWorkspaceRuntime(newProfile, mode);
        const selectedStarters = input.starterDomains ?? [];
        for (const domainKind of selectedStarters) {
            const def = DEFAULT_ROUTES[domainKind];
            if (!nextRt.ownerWs.listUnits().some(u => u.id === def.unitId)) {
                nextRt.ownerWs.createUnit({
                    id: def.unitId,
                    kind: unitKindForApp(domainKind),
                    title: def.label,
                    teamspaceId: newProfile.teamspaces[0]?.id ?? null,
                    classification: newProfile.policy.defaultClassification,
                });
                seedNonDocStarter(nextRt.ownerWs, domainKind, def.unitId, def.label);
            }
        }
        nextRt.ownerWs.recordAudit({
            workspaceId: newProfile.id,
            actor: ownerName,
            actorKind: "human",
            action: "workspace.created",
            detail: `새 ${input.tier} 워크스페이스 생성: ${input.name}${selectedStarters.length > 0 ? ` (+${selectedStarters.join(",")})` : ""}`,
            outcome: "allowed",
        });
        runtimeCacheRef.current.set(newProfile.id, nextRt);
        setActiveWorkspaceId(newProfile.id);
        setRuntime(nextRt);
        try {
            window.localStorage.setItem(WS_ACTIVE_STORAGE_KEY, newProfile.id);
        } catch {
            // Ignore storage errors
        }
        setWsCreateOpen(false);
        const firstStarter = selectedStarters[0];
        const firstRoute = firstStarter
            ? {kind: firstStarter, unitId: DEFAULT_ROUTES[firstStarter].unitId}
            : firstRouteForWorkspace(nextRt.ownerWs);
        navigateTo(firstRoute.kind, firstRoute.unitId, newProfile.id);
        setNotice(t(`'${input.name}' 워크스페이스를 생성했습니다.`, `Created workspace '${input.name}'.`));
        bump();
    };

    const handleUpdateWorkspaceProfile = (
        next: WorkspaceProfile,
        auditAction?: string,
        auditDetail?: string,
    ) => {
        const synced = runtime.ownerWs.setWorkspaceProfile(next);
        const nextProfiles = profiles.map(p => (p.id === synced.id ? synced : p));
        setProfiles(nextProfiles);
        saveWorkspaceProfiles(nextProfiles);
        const action: WorkspaceAuditAction =
            auditAction === "workspace.created" ||
            auditAction === "policy.updated" ||
            auditAction === "member.updated" ||
            auditAction === "teamspace.updated" ||
            auditAction === "unit.created" ||
            auditAction === "unit.classification_changed" ||
            auditAction === "mcp.tool_called" ||
            auditAction === "mcp.blocked_by_policy" ||
            auditAction === "worktree.merged"
                ? auditAction
                : "policy.updated";
        runtime.ownerWs.recordAudit({
            workspaceId: synced.id,
            actor: serverAuthState.user?.name || localPeer.name || "Owner",
            actorKind: "human",
            action,
            detail: auditDetail || `워크스페이스 설정 업데이트: ${synced.name}`,
            outcome: "allowed",
        });
        if (liveBackendConnected) {
            void fetch(`/api/workspaces/${encodeURIComponent(synced.id)}`, {
                method: "PATCH",
                credentials: "include",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({
                    name: synced.name,
                    tier: synced.tier,
                    description: synced.description,
                    teamspaces: synced.teamspaces,
                    members: synced.members,
                    policy: synced.policy,
                }),
            })
                .then(res => {
                    if (res.ok && wsSettingsOpen) {
                        void fetchServerAuditLogs(synced.id);
                    }
                })
                .catch(() => {
                    // Keep optimistic local state if offline
                });
        }
        if (auditDetail) {
            setNotice(auditDetail);
        }
        bump();
    };

    const handleDeleteWorkspace = () => {
        if (profiles.length <= 1) return;
        const deletingId = activeProfile.id;
        const deletingName = activeProfile.name;
        const remaining = profiles.filter(p => p.id !== deletingId);
        setProfiles(remaining);
        saveWorkspaceProfiles(remaining);

        const oldRt = runtimeCacheRef.current.get(deletingId);
        runtimeCacheRef.current.delete(deletingId);

        const fallbackProfile = remaining.find(p => p.id === "ws-team") ?? remaining[0];
        const nextRt = getOrCreateCachedRuntime(fallbackProfile);
        setActiveWorkspaceId(fallbackProfile.id);
        setRuntime(nextRt);
        try {
            window.localStorage.setItem(WS_ACTIVE_STORAGE_KEY, fallbackProfile.id);
        } catch {
            // Ignore storage errors
        }
        setWsSettingsOpen(false);
        const firstRoute = firstRouteForWorkspace(nextRt.ownerWs);
        navigateTo(firstRoute.kind, firstRoute.unitId, fallbackProfile.id);
        setNotice(t(`'${deletingName}' 워크스페이스를 삭제했습니다.`, `Deleted workspace '${deletingName}'.`));
        bump();

        if (oldRt) {
            setTimeout(() => {
                try {
                    oldRt.ownerWs.dispose({discardHistory: true});
                } catch {
                    // Ignore
                }
            }, 50);
        }
    };

    const handleChangeUnitTeamspace = (unitId: string, teamspaceId: string | null) => {
        try {
            runtime.ownerWs.setUnitTeamspace(unitId, teamspaceId);
            const ts = activeProfile.teamspaces.find(item => item.id === teamspaceId);
            runtime.ownerWs.recordAudit({
                workspaceId: activeProfile.id,
                actor: localPeer.name || "Owner",
                actorKind: "human",
                action: "teamspace.updated",
                targetId: unitId,
                detail: `유닛 부서 지정: ${unitId} → ${ts ? `${ts.key} · ${ts.name}` : "미지정"}`,
                outcome: "allowed",
            });
            bump();
        } catch {
            // Ignore
        }
    };

    const handleChangeUnitClassification = (unitId: string, classification: UnitClassification) => {
        try {
            runtime.ownerWs.setUnitClassification(unitId, classification);
            runtime.ownerWs.recordAudit({
                workspaceId: activeProfile.id,
                actor: localPeer.name || "Owner",
                actorKind: "human",
                action: "unit.classification_changed",
                targetId: unitId,
                detail: `기밀 등급 변경: ${unitId} → ${classification.toUpperCase()}`,
                outcome: "allowed",
            });
            setNotice(
                t(
                    `기밀 등급을 ${classification.toUpperCase()}로 변경했습니다.`,
                    `Updated classification to ${classification.toUpperCase()}.`,
                ),
            );
            bump();
        } catch {
            // Ignore
        }
    };

    const navigateToDocs = (slug = "getting-started") => {
        const clean = slug.replace(/^\/+|\/+$/g, "") || "getting-started";
        window.history.pushState(null, "", withBase(`/docs/${clean}`));
        setSiteMode("docs");
        setDocsSlug(clean);
        setLauncherOpen(false);
    };

    const navigateToShowcase = () => {
        window.history.pushState(null, "", withBase("/showcase"));
        setSiteMode("showcase");
        setLauncherOpen(false);
    };

    const navigateToChangelog = () => {
        window.history.pushState(null, "", withBase("/changelog"));
        setSiteMode("changelog");
        setLauncherOpen(false);
    };

    const navigateToPlayground = () => {
        window.history.pushState(null, "", withBase("/playground"));
        setSiteMode("playground");
        setLauncherOpen(false);
    };

    const navigateToHome = () => {
        window.history.pushState(null, "", withBase("/"));
        setSiteMode("landing");
        setLauncherOpen(false);
    };

    const handleLaunchTemplate = (templateId: TemplateId) => {
        if (templateId === "tpl-customer-form") {
            seedDefaultForm(runtime.ownerWs);
            bump();
            navigateTo("form", "form-q4-feedback");
            return;
        }
        const {kind, unitId} = launchOrSeedTemplate(runtime.ownerWs, templateId);
        bump();
        navigateTo(kind, unitId);
    };

    const handleCreateWorkspaceFile = (
        kind: AppKind,
        title: string,
        options?: {openAfter?: boolean},
    ) => {
        const slug = title
            .toLowerCase()
            .replace(/[^a-z0-9가-힣]+/g, "-")
            .replace(/^-+|-+$/g, "")
            .slice(0, 24);
        const prefix =
            kind === "board"
                ? "board"
                : kind === "form"
                  ? "form"
                  : kind === "database"
                    ? "db"
                    : kind === "notebook"
                      ? "nb"
                      : kind === "spec"
                        ? "spec"
                        : kind === "workflow"
                          ? "wf"
                          : kind;
        const unitId = `${prefix}-${slug || "untitled"}-${Date.now().toString(36).slice(-4)}`;
        const created = runtime.ownerWs.createUnit({
            id: unitId,
            kind: unitKindForApp(kind),
            title,
            teamspaceId: activeProfile.teamspaces[0]?.id ?? null,
            classification: activeProfile.policy.defaultClassification,
        });
        runtime.ownerWs.recordAudit({
            workspaceId: activeProfile.id,
            actor: localPeer.name || "Owner",
            actorKind: "human",
            action: "unit.created",
            targetId: unitId,
            detail: `새 파일 생성: ${title} (${kind}, ${activeProfile.policy.defaultClassification})`,
            outcome: "allowed",
        });
        if (kind === "doc" && created instanceof DocUnit) {
            createOffice(runtime.ownerWs).doc(unitId).appendSection({heading: title, level: 1, body: "새 문서를 작성하세요."});
        } else if (kind === "sheet" && created instanceof SheetUnit) {
            created.setCell(0, 0, {value: "항목", bold: true, fill: "#f1f5f9"});
            created.setCell(0, 1, {value: "값", bold: true, fill: "#f1f5f9", align: "right"});
            created.setCell(0, 2, {value: "상태", bold: true, fill: "#f1f5f9", align: "center"});
        } else if (kind === "slide" && created instanceof DocUnit) {
            appendSlide(created, {
                title,
                background: "#ffffff",
                objects: [
                    createTextBoxNode({text: title, frame: {x: 80, y: 120, width: 760, height: 80, z: 10}, bold: true}),
                    createTextBoxNode({text: "부제를 입력하세요", frame: {x: 80, y: 220, width: 640, height: 48, z: 11}}),
                ],
            });
        } else if (kind === "board" && created instanceof DocUnit) {
            createOffice(runtime.ownerWs).board(unitId).addMindmapNode({label: title});
        } else if (kind === "form" && created instanceof DocUnit) {
            createOffice(runtime.ownerWs).form(unitId).setSpec({title});
            createOffice(runtime.ownerWs).form(unitId).ensureTargetSheet();
        } else if (kind === "database" && created instanceof DocUnit) {
            createOffice(runtime.ownerWs).db(unitId).setHeader({title});
        } else if (kind === "notebook" && created instanceof DocUnit) {
            const nb = createOffice(runtime.ownerWs).notebook(unitId);
            nb.setHeader({title, description: ""});
            const dataSource = runtime.ownerWs
                .listUnits()
                .find(u => u.kind === "sheet" || u.kind === "database");
            const nbCells = nb.getSpec().cells;
            const sqlCell = nbCells.find(c => c.type === "sql");
            if (sqlCell && dataSource) {
                nb.updateCell(sqlCell.id, {
                    source: `SELECT * FROM ${dataSource.id} LIMIT 10`,
                });
            }
        } else if (kind === "spec" && created instanceof DocUnit) {
            createOffice(runtime.ownerWs).spec(unitId).applyTemplate("prd", {title});
        } else if (kind === "workflow" && created instanceof DocUnit) {
            const wf = createOffice(runtime.ownerWs).workflow(unitId);
            wf.setHeader({title, triggerMode: "webhook"});
            const t1 = wf.addNode({id: "trigger-1", type: "trigger", label: "Git Push", x: 60, y: 120});
            const a1 = wf.addNode({id: "build-1", type: "action", label: "Build & Test", x: 320, y: 120});
            wf.connect({fromNodeId: t1.id, toNodeId: a1.id});
        } else if (kind === "flags" && created instanceof DocUnit) {
            const fl = createOffice(runtime.ownerWs).flags(unitId);
            fl.upsertFlag({key: "ai.assistant.beta", description: "AI 어시스턴트 점진적 롤아웃", enabled: true, rolloutPct: 25, owner: "@platform"});
        } else if (kind === "api" && created instanceof DocUnit) {
            const api = createOffice(runtime.ownerWs).api(unitId);
            api.setHeader({title, version: "1.0.0", baseUrl: "https://api.example.com"});
            api.upsertEndpoint({method: "GET", path: "/v1/health", summary: "서비스 헬스 체크", auth: "none"});
        } else if (kind === "timeline" && created instanceof DocUnit) {
            const tl = createOffice(runtime.ownerWs).timeline(unitId);
            tl.setHeader({title, fps: 30, resolution: "1920x1080"});
            const v1 = tl.addTrack({id: "track-v1", kind: "video", name: "Video 1", order: 0});
            const s1 = tl.addTrack({id: "track-s1", kind: "subtitle", name: "Subtitles", order: 1});
            tl.addClip({trackId: v1.id, label: "Opening Scene", startMs: 0, durationMs: 5000, color: "#2563eb"});
            tl.addClip({trackId: s1.id, label: "Intro Caption", startMs: 500, durationMs: 3500, text: "Welcome to BaroCSS Office", color: "#d97706"});
        } else if (kind === "diagram" && created instanceof DocUnit) {
            const diag = createOffice(runtime.ownerWs).diagram(unitId);
            diag.setHeader({title, diagramType: "architecture", direction: "LR"});
            const gw = diag.addNode({id: "gw", label: "API Gateway", shape: "service", x: 60, y: 120});
            const db = diag.addNode({id: "db", label: "CRDT Store", shape: "cylinder", x: 340, y: 120});
            diag.connect({fromNodeId: gw.id, toNodeId: db.id, label: "sync"});
        } else if (kind === "dashboard" && created instanceof DocUnit) {
            const dash = createOffice(runtime.ownerWs).dashboard(unitId);
            dash.setHeader({title});
            dash.upsertWidget({kind: "kpi", title: "Q4 총 매출", colSpan: 4, value: "₩145,000,000", delta: "+42% YoY", sourceUnitId: "sheet-q4-rev", sourceRef: "B5"});
            dash.upsertWidget({kind: "status", title: "CRDT Sync", colSpan: 4, value: "Healthy", statusTone: "ok"});
            dash.upsertWidget({kind: "bar_chart", title: "분기별 성장", colSpan: 6, data: [{label: "Q1", value: 42}, {label: "Q2", value: 58}, {label: "Q3", value: 71}, {label: "Q4", value: 94}]});
        } else if (kind === "design" && created instanceof DocUnit) {
            const ds = createOffice(runtime.ownerWs).design(unitId);
            ds.setHeader({title});
            const f = ds.addFrame({id: "frame-1", name: "Hero Screen", x: 40, y: 40, width: 390, height: 300, background: "#ffffff"});
            ds.addLayer({frameId: f.id, kind: "text", name: "Heading", x: 24, y: 28, width: 300, height: 36, text: title});
            ds.addLayer({frameId: f.id, kind: "button", name: "Primary CTA", x: 24, y: 92, width: 148, height: 40, fill: "#18181b", text: "시작하기", radius: 8});
            ds.upsertToken({name: "color-primary", category: "color", value: "#18181b"});
        } else if (kind === "issue" && created instanceof DocUnit) {
            const iss = createOffice(runtime.ownerWs).issue(unitId);
            iss.setHeader({title, projectKey: "OFF"});
            const sp = iss.upsertSprint({id: "sprint-1", name: "Sprint 1", goal: "핵심 기능 배포", status: "active"});
            iss.upsertIssue({title: "CRDT 실시간 협업 성능 벤치마크", status: "in_progress", priority: "high", assignee: "@eng", sprintId: sp.id, points: 5});
            iss.upsertIssue({title: "MCP Progressive Disclosure 문서화", status: "todo", priority: "medium", assignee: "@pm", sprintId: sp.id, points: 3});
        } else if (kind === "schedule" && created instanceof DocUnit) {
            const sch = createOffice(runtime.ownerWs).schedule(unitId);
            sch.setHeader({title, timezone: "Asia/Seoul"});
            const t1 = sch.upsertItem({id: "sch-1", title: "설계 및 프로토타입", kind: "task", startDate: "2026-12-01", endDate: "2026-12-05", owner: "@design", track: "Design", color: "#2563eb", progress: 80});
            sch.upsertItem({id: "sch-2", title: "프로덕션 릴리즈", kind: "milestone", startDate: "2026-12-10", endDate: "2026-12-10", owner: "@eng", track: "Release", color: "#059669", dependsOn: t1.id});
        }
        setNotice(t(`'${title}' 파일을 생성했습니다.`, `Created '${title}'.`));
        setFilesOpen(false);
        bump();
        if (options?.openAfter !== false) {
            navigateTo(kind, unitId);
        }
    };

    const createDefaultUnitByKind = (kind: AppKind) => {
        const labels: Record<AppKind, string> = {
            doc: "새 문서",
            sheet: "새 시트",
            slide: "새 슬라이드",
            board: "새 보드",
            form: "새 폼",
            database: "새 데이터베이스",
            notebook: "새 노트북",
            spec: "새 기획서",
            workflow: "새 워크플로우",
            flags: "새 Feature Flags",
            api: "새 API 스펙",
            timeline: "새 영상 타임라인",
            diagram: "새 다이어그램",
            dashboard: "새 대시보드",
            design: "새 디자인 캔버스",
            issue: "새 이슈 트래커",
            schedule: "새 일정표",
        };
        setWorkspaceHomeOpen(false);
        handleCreateWorkspaceFile(kind, labels[kind] ?? "새 파일");
        if (isSidebarOverlay) setSidebarOpen(false);
    };

    const handleRenameWorkspaceFile = (unitId: string, nextTitle: string) => {
        try {
            runtime.ownerWs.renameUnit(unitId, nextTitle);
            setNotice(t(`파일 이름을 '${nextTitle}'으로 변경했습니다.`, `Renamed to '${nextTitle}'.`));
            bump();
        } catch {
            // Ignore
        }
    };

    const handleDuplicateWorkspaceFile = (kind: AppKind, unitId: string, openAfter = true) => {
        const meta = runtime.ownerWs.getUnitMeta(unitId);
        if (!meta) return;
        const copyTitle = `${meta.title} (${t("사본", "Copy")})`;
        handleCreateWorkspaceFile(kind, copyTitle, {openAfter});
    };

    const handleDeleteWorkspaceFile = (unitId: string) => {
        const all = runtime.ownerWs.listUnits();
        if (all.length <= 1) return;
        runtime.ownerWs.deleteUnit(unitId);
        if (route.unitId === unitId) {
            const fallback = runtime.ownerWs.listUnits()[0];
            if (fallback) {
                navigateTo(classifyUnitKind(fallback), fallback.id);
            }
        }
        setNotice(t("파일을 삭제했습니다.", "Deleted file."));
        bump();
    };

    const handleRunMultiAgentDemo = () => {
        if (simRunning) return;
        setSimRunning(true);
        const office = createOffice(runtime.ownerWs);

        // Phase 1: Finance Analyst claims range:B2:B5 on sheet-q4-rev & updates Q4 revenue
        const l1 = office.collab.claimLease({
            unitId: "sheet-q4-rev",
            scope: "range:B2:B5",
            actor: "finance-analyst",
            color: "#059669",
            intent: "Q4 실적 최종 확정치 반영",
            ttlMs: 12_000,
        });
        setNotice(t("🤖 finance-analyst가 sheet-q4-rev (B2:B5) 영역 잠금 후 편집 중...", "🤖 finance-analyst editing sheet-q4-rev (B2:B5)..."));
        bump();

        window.setTimeout(() => {
            try {
                if (l1.ok) office.collab.releaseLease(l1.lease.leaseId);
                office.collab.runAsAgent(
                    {
                        unitId: "sheet-q4-rev",
                        actor: "finance-analyst",
                        color: "#059669",
                        scope: "range:B2:B5",
                        intent: "Docs 제품군 Q4 매출 상향 반영",
                    },
                    () => {
                        office.sheet("sheet-q4-rev").setCell("B2", 56_000_000, {numberFormat: "currency"});
                    },
                );
                const cmt = office.collab.addComment({
                    unitId: "doc-q4-plan",
                    target: "section:2",
                    author: "finance-analyst",
                    body: "@writer-agent sheet-q4-rev!B2를 ₩56,000,000으로 반영했습니다. 보고서 바인딩 동기화 및 요약 추가 부탁드립니다.",
                });

                // Phase 2: Writer Agent claims section:2 on doc-q4-plan
                const l2 = office.collab.claimLease({
                    unitId: "doc-q4-plan",
                    scope: "section:2",
                    actor: "writer-agent",
                    color: "#2563eb",
                    intent: "Q4 실적 요약 섹션 작성 및 바인딩 동기화",
                    ttlMs: 12_000,
                });
                setNotice(t("🤖 writer-agent가 doc-q4-plan (section:2) 편집 및 @reviewer-agent 핸드오프 중...", "🤖 writer-agent drafting doc-q4-plan (section:2)..."));
                bump();

                window.setTimeout(() => {
                    try {
                        if (l2.ok) office.collab.releaseLease(l2.lease.leaseId);
                        office.collab.runAsAgent(
                            {
                                unitId: "doc-q4-plan",
                                actor: "writer-agent",
                                color: "#2563eb",
                                scope: "section:2",
                                intent: "멀티 에이전트 Q4 실적 업데이트 반영",
                            },
                            () => {
                                office.doc("doc-q4-plan").appendSection({
                                    heading: "멀티 에이전트 실시간 업데이트",
                                    level: 2,
                                    body: "Finance Analyst 확정치 기준 Q4 총 매출은 {{sheet-q4-rev!B5:currency}}로 집계되었습니다.",
                                });
                            },
                        );
                        office.syncBindings();
                        office.collab.replyComment(cmt.id, {
                            author: "writer-agent",
                            body: "@reviewer-agent 바인딩 동기화 및 요약 섹션 추가 완료했습니다. 최종 Lint 검토 부탁드립니다.",
                        });
                        bump();

                        // Phase 3: Reviewer Agent verifies lint & resolves handoff thread
                        window.setTimeout(() => {
                            try {
                                const lint = office.lintAll();
                                office.collab.replyComment(cmt.id, {
                                    author: "reviewer-agent",
                                    body: lint.ok
                                        ? "✓ 전체 워크스페이스 수식·레이아웃 Lint 오류 0건 확인 완료. 승인합니다."
                                        : `⚠ Lint 이슈 ${lint.totalErrors}건 확인 필요`,
                                });
                                if (lint.ok) office.collab.resolveComment(cmt.id, "reviewer-agent");
                                setNotice(
                                    t(
                                        "✓ 3-에이전트 협업 완료 (충돌 0건 · 에이전트별 개별 롤백 가능)",
                                        "✓ 3-agent collaboration finished (0 conflicts · per-agent rollback ready)",
                                    ),
                                );
                            } finally {
                                setSimRunning(false);
                                bump();
                            }
                        }, 900);
                    } catch {
                        setSimRunning(false);
                    }
                }, 900);
            } catch {
                setSimRunning(false);
            }
        }, 900);
    };

    const activeMeta = useMemo(
        () => runtime.ownerWs.getUnitMeta(route.unitId),
        [runtime, route.unitId, tick],
    );

    const isSelfHostedApp = IS_APP_BUILD || (serverAuthState.available && serverAuthState.accountsActive);
    const authGateEnforced =
        serverAuthState.available &&
        (serverAuthState.setupRequired || (serverAuthState.accountsActive && !serverAuthState.authenticated));
    const showAuthModal =
        authGateEnforced ||
        (serverAuthState.available && !serverAuthState.authenticated && (authModalOpen || Boolean(pendingInviteToken)));

    useEffect(() => {
        if (IS_APP_BUILD && !serverAuthState.checked) {
            document.title = "BaroCSS Office";
        } else if (authGateEnforced) {
            document.title = serverAuthState.setupRequired
                ? "초기 설정 — BaroCSS Office"
                : "로그인 — BaroCSS Office";
        } else if (siteMode === "landing") {
            document.title = "BaroCSS Office — Collaborative Docs, Sheets, Slides & Boards";
        } else if (siteMode === "docs") {
            document.title = "Docs — BaroCSS Office";
        } else if (siteMode === "showcase") {
            document.title = "Templates — BaroCSS Office";
        } else if (siteMode === "playground") {
            document.title = "Live SDK Playground — BaroCSS Office";
        } else if (siteMode === "changelog") {
            document.title = "Changelog — BaroCSS Office";
        } else if (workspaceHomeOpen) {
            document.title = `${activeProfile.name} — BaroCSS Office`;
        } else {
            const title = activeMeta?.title ?? DEFAULT_ROUTES[route.kind].fileName;
            document.title = `${title} — BaroCSS Office`;
        }
    }, [
        siteMode,
        route.kind,
        activeMeta?.title,
        workspaceHomeOpen,
        activeProfile.name,
        authGateEnforced,
        serverAuthState.checked,
        serverAuthState.setupRequired,
    ]);
    const activeUnit = useMemo(() => {
        if (workspaceHomeOpen) return null;
        if (isSelfHostedApp && !runtime.serverConnected) return null;
        if (!runtime.ownerWs.getUnitMeta(route.unitId)) {
            if (isSelfHostedApp) return null;
            const created = runtime.ownerWs.createUnit({
                id: route.unitId,
                kind: unitKindForApp(route.kind),
                title: DEFAULT_ROUTES[route.kind].fileName,
            });
            if (route.kind === "board" && created instanceof DocUnit) {
                seedBoardContent(created);
            } else if (created instanceof DocUnit && route.unitId === DEFAULT_ROUTES[route.kind].unitId) {
                seedNonDocStarter(runtime.ownerWs, route.kind, route.unitId, DEFAULT_ROUTES[route.kind].fileName);
            }
            return created;
        }
        return runtime.ownerWs.openUnit(route.unitId);
    }, [runtime, route.unitId, route.kind, workspaceHomeOpen, isSelfHostedApp, tick]);

    const pendingProposals: EditProposal[] = useMemo(
        () => runtime.harness.proposals.list({unitId: route.unitId, status: "pending"}),
        [runtime, route.unitId, tick],
    );

    const toggleMode = () => {
        const next: SessionMode = mode === "sync" ? "local" : "sync";
        const oldWs = runtime.ownerWs;
        liveConnectPromises.clear();
        const nextRt = createWorkspaceRuntime(activeProfile, next);
        runtimeCacheRef.current.set(activeProfile.id, nextRt);
        setRuntime(nextRt);
        setMode(next);
        setNotice("");
        bump();
        setTimeout(() => {
            try {
                oldWs.dispose({discardHistory: true});
            } catch {
                // Ignore if pending sync ops exist on old workspace
            }
        }, 50);
    };

    const handleSaveLocal = async () => {
        const {savedUnits} = await runtime.ownerWs.saveLocal();
        setNotice(`저장됨 (${savedUnits.length}개 파일)`);
    };

    const handleApprove = (proposalId: string) => {
        runtime.harness.proposals.accept(proposalId, runtime.ownerWs, {decidedBy: runtime.ownerWs.actor});
        bump();
    };

    const handleReject = (proposalId: string) => {
        runtime.harness.proposals.reject(proposalId, {decidedBy: runtime.ownerWs.actor});
        bump();
    };

    const appColor = DEFAULT_ROUTES[route.kind].color;
    const AppIcon =
        route.kind === "doc"
            ? FileText
            : route.kind === "sheet"
              ? Sheet
              : route.kind === "board" || route.kind === "workflow"
                ? Workflow
                : route.kind === "form"
                  ? ClipboardList
                  : route.kind === "database"
                    ? Database
                    : route.kind === "notebook"
                      ? Code2
                      : route.kind === "spec"
                        ? ClipboardCheck
                        : route.kind === "flags"
                          ? Flag
                          : route.kind === "api"
                            ? Globe
                            : route.kind === "timeline"
                              ? Film
                              : route.kind === "diagram"
                                ? Network
                                : route.kind === "dashboard"
                                  ? BarChart3
                                  : route.kind === "design"
                                    ? Layers
                                    : route.kind === "issue"
                                      ? KanbanSquare
                                      : route.kind === "schedule"
                                        ? CalendarRange
                                        : Presentation;

    const paletteActions = useMemo(() => {
        const liveUnitItems = runtime.ownerWs.listUnits().map(u => {
            const k = classifyUnitKind(u);
            return {
                id: `open-unit-${u.id}`,
                label: u.title,
                hint: `.${k}`,
                keywords: `${u.title} ${u.id} ${k} ${DEFAULT_ROUTES[k].label}`,
                run: () => navigateTo(k, u.id),
            };
        });
        const items: Array<{id: string; label: string; hint: string; keywords: string; run: () => void}> = [
            ...liveUnitItems,
            {
                id: "open-workspace-home",
                label: t("홈 대시보드 열기", "Open Workspace Home"),
                hint: activeProfile.name,
                keywords: "home dashboard files 홈 대시보드 파일 목록",
                run: () => {
                    const params = new URLSearchParams();
                    params.set("look", look);
                    if (activeWorkspaceId !== "ws-team" || new URLSearchParams(window.location.search).has("ws")) {
                        params.set("ws", activeWorkspaceId);
                    }
                    window.history.pushState(null, "", `${withBase("/workspace")}?${params.toString()}`);
                    setWorkspaceHomeOpen(true);
                },
            },
            // Context-Aware AI Quick Workflows (non-intrusive, deterministic CRDT SDK)
            ...(route.kind === "doc"
                ? [
                      {
                          id: "ai-doc-summary",
                          label: "AI: 현재 문서 핵심 요약 콜아웃 자동 삽입",
                          hint: "AI Action · Docs",
                          keywords: "ai 요약 summary callout 정리 자동",
                          run: () => {
                              try {
                                  const office = createOffice(runtime.ownerWs);
                                  const doc = office.doc(route.unitId);
                                  const outline = doc.readOutline();
                                  const text = doc.readText();
                                  const words = text.trim() ? text.trim().split(/\s+/).length : 0;
                                  const headings = outline.slice(0, 4).map(o => o.text).filter(Boolean).join(" · ");
                                  doc.appendSection({
                                      callout: {
                                          tone: "ai",
                                          text: `AI 요약 (${words}단어 · 목차 ${outline.length}개): ${headings || "본문 구조 분석 완료"} — 시트 연동 ${bindingStatus.totalBindings}건 확인됨`,
                                      },
                                  });
                                  setNotice("AI 문서 핵심 요약 콜아웃을 삽입했습니다.");
                                  bump();
                              } catch {
                                  // Ignore
                              }
                          },
                      },
                  ]
                : []),
            ...(route.kind === "sheet"
                ? [
                      {
                          id: "ai-sheet-databar",
                          label: t("AI: 시트 숫자 열 데이터 막대 서식 자동 적용", "AI: Apply Data Bars to Numeric Column"),
                          hint: "AI Action · Sheets",
                          keywords: "ai databar 시각화 서식 시트 자동",
                          run: () => {
                              try {
                                  const office = createOffice(runtime.ownerWs);
                                  const sheet = office.sheet(route.unitId);
                                  sheet.range("B2:B4").setConditionalFormat("databar");
                                  setNotice(t("AI가 B2:B4 범위에 데이터 막대 서식을 적용했습니다.", "Applied data bars to B2:B4."));
                                  bump();
                              } catch {
                                  // Ignore
                              }
                          },
                      },
                      {
                          id: "ai-sheet-500-rows",
                          label: t(
                              "AI: 500행 대용량 샘플 데이터 채우기 (가상 스크롤 테스트)",
                              "AI: Populate 500-Row Demo Dataset (Virtual Scroll Test)",
                          ),
                          hint: "1,000×52 Grid",
                          keywords: "ai 500 rows virtual scroll 대용량 샘플 가상 스크롤 테스트",
                          run: () => {
                              try {
                                  const sheetUnit = createOffice(runtime.ownerWs).sheet(route.unitId).unit;
                                  const regions = ["Seoul", "Tokyo", "San Francisco", "London", "Berlin", "Singapore"];
                                  const statuses = ["초과 달성", "진행 중", "검토 필요"];
                                  const owners = ["Minji", "Joon", "Alex", "Sora", "Devon"];
                                  sheetUnit.setCell(0, 0, {value: "항목 / SKU", bold: true, fill: "#f1f5f9"});
                                  sheetUnit.setCell(0, 1, {value: "매출 (원)", bold: true, fill: "#f1f5f9", align: "right"});
                                  sheetUnit.setCell(0, 2, {value: "지역", bold: true, fill: "#f1f5f9"});
                                  sheetUnit.setCell(0, 3, {value: "상태", bold: true, fill: "#f1f5f9", align: "center"});
                                  sheetUnit.setCell(0, 4, {value: "담당자", bold: true, fill: "#f1f5f9"});
                                  sheetUnit.setCell(0, 25, {value: "Col Z 비고", bold: true, fill: "#f1f5f9"});
                                  sheetUnit.setCell(0, 26, {value: "Col AA 체크", bold: true, fill: "#f1f5f9"});
                                  for (let i = 1; i <= 500; i++) {
                                      const rev = 12_000_000 + ((i * 3_750_000) % 68_000_000);
                                      const status = statuses[i % statuses.length];
                                      sheetUnit.setCell(i, 0, {value: `SKU-${String(i).padStart(4, "0")}`});
                                      sheetUnit.setCell(i, 1, {value: rev, numberFormat: "currency"});
                                      sheetUnit.setCell(i, 2, {value: regions[i % regions.length]});
                                      sheetUnit.setCell(i, 3, {
                                          value: status,
                                          align: "center",
                                          textColor: status === "초과 달성" ? "#059669" : status === "검토 필요" ? "#dc2626" : "#d97706",
                                      });
                                      sheetUnit.setCell(i, 4, {value: owners[i % owners.length]});
                                  }
                                  sheetUnit.setCell(501, 0, {value: "500행 총합 (SUM)", bold: true, fill: "#eff6ff"});
                                  sheetUnit.setCell(501, 1, {formula: "=SUM(B2:B501)", bold: true, fill: "#eff6ff", numberFormat: "currency"});
                                  sheetUnit.setCell(1, 25, {value: "Z2 OK"});
                                  sheetUnit.setCell(499, 26, {value: "AA500 OK", bold: true, textColor: "#2563eb"});
                                  setNotice(
                                      t(
                                          "500행 샘플 데이터(A2:E501 + B502 SUM + Col Z/AA)를 채웠습니다.",
                                          "Populated 500 demo rows (A2:E501 + B502 SUM + Col Z/AA).",
                                      ),
                                  );
                                  bump();
                              } catch {
                                  // Ignore
                              }
                          },
                      },
                  ]
                : []),
            ...(route.kind === "slide"
                ? [
                      {
                          id: "autofix-slide",
                          label: "AI: 슬라이드 레이아웃 겹침 자동 보정 (Auto-Fix)",
                          hint: "AI Action · Slides",
                          keywords: "ai autofix 자동 수정 겹침 정렬",
                          run: handleAutoFixLint,
                      },
                      {
                          id: "ai-slide-navy",
                          label: "AI: Executive Navy 디자인 테마 전체 적용",
                          hint: "AI Action · Theme",
                          keywords: "ai theme 테마 다크 네이비 디자인",
                          run: () => {
                              try {
                                  const n = createOffice(runtime.ownerWs).slide(route.unitId).applyTheme("executive-navy");
                                  setNotice(`Executive Navy 테마를 ${n}장 슬라이드에 적용했습니다.`);
                                  bump();
                              } catch {
                                  // Ignore
                              }
                          },
                      },
                      {
                          id: "ai-slide-paper",
                          label: "AI: Clean Paper 디자인 테마 전체 적용",
                          hint: "AI Action · Theme",
                          keywords: "ai theme 테마 화이트 클린 디자인",
                          run: () => {
                              try {
                                  const n = createOffice(runtime.ownerWs).slide(route.unitId).applyTheme("clean-paper");
                                  setNotice(`Clean Paper 테마를 ${n}장 슬라이드에 적용했습니다.`);
                                  bump();
                              } catch {
                                  // Ignore
                              }
                          },
                      },
                  ]
                : []),
            ...(route.kind === "board"
                ? [
                      {
                          id: "ai-board-layout",
                          label: "AI: 마인드맵 트리 자동 정렬 (Auto-Layout)",
                          hint: "AI Action · Boards",
                          keywords: "ai board auto layout 정렬 마인드맵",
                          run: () => {
                              try {
                                  const moved = createOffice(runtime.ownerWs).board(route.unitId).autoLayout();
                                  setNotice(`AI 마인드맵 자동 정렬 완료 (${moved}개 노드 정돈)`);
                                  bump();
                              } catch {
                                  // Ignore
                              }
                          },
                      },
                      {
                          id: "ai-board-frames",
                          label: "AI: 브레인스토밍 3개 섹션 프레임 자동 배치",
                          hint: "AI Action · Boards",
                          keywords: "ai board frame 섹션 브레인스토밍 템플릿",
                          run: () => {
                              try {
                                  const board = createOffice(runtime.ownerWs).board(route.unitId);
                                  const existing = board.listCards();
                                  const maxBottom = existing.reduce((acc, c) => Math.max(acc, c.y + c.height), 420);
                                  const baseY = maxBottom + 48;
                                  board.addFrame({label: "1. 문제 정의", x: 60, y: baseY, width: 320, height: 220, fill: "#eff6ff", stroke: "#93c5fd"});
                                  board.addFrame({label: "2. 핵심 아이디어", x: 410, y: baseY, width: 320, height: 220, fill: "#ecfdf5", stroke: "#6ee7b7"});
                                  board.addFrame({label: "3. 실행 액션", x: 760, y: baseY, width: 320, height: 220, fill: "#fffbeb", stroke: "#fcd34d"});
                                  setNotice("3개 브레인스토밍 섹션 프레임을 배치했습니다.");
                                  bump();
                              } catch {
                                  // Ignore
                              }
                          },
                      },
                  ]
                : []),
            {id: "sync-bindings", label: "AI: 시트 데이터 바인딩 전체 동기화 (Sheets → Docs/Slides)", hint: `${bindingStatus.totalBindings}개 연동`, keywords: "ai binding sync 시트 연동 동기화 kpi", run: handleSyncBindings},
            {id: "doc-to-deck", label: "AI: 문서에서 슬라이드 덱 자동 생성 (Docs → Slides)", hint: "AI Harness", keywords: "ai deck slide generate 문서 슬라이드 생성 자동", run: handleGenerateDeckFromDoc},
            {
                id: "ai-copy-context",
                label: "AI: 전체 워크스페이스 Context Pack (JSON) 복사",
                hint: "Claude · Codex",
                keywords: "ai context pack json claude codex 복사",
                run: () => {
                    try {
                        const pack = createOffice(runtime.ownerWs).contextPack();
                        void navigator.clipboard?.writeText(JSON.stringify(pack, null, 2));
                        setNotice("워크스페이스 Context Pack JSON을 클립보드에 복사했습니다.");
                    } catch {
                        // Ignore
                    }
                },
            },
            {
                id: "ai-copy-claude",
                label: "Claude Code MCP 1줄 연결 명령 복사",
                hint: "setup --client claude",
                keywords: "claude mcp cli setup 연결",
                run: () => {
                    void navigator.clipboard?.writeText("npx @barocss/office-sdk setup --client claude --write");
                    setNotice("Claude Code MCP 설정 명령을 복사했습니다.");
                },
            },
            {
                id: "ai-copy-codex",
                label: "OpenAI Codex MCP 1줄 연결 명령 복사",
                hint: "setup --client codex",
                keywords: "codex openai mcp cli setup 연결",
                run: () => {
                    void navigator.clipboard?.writeText("npx @barocss/office-sdk setup --client codex --write");
                    setNotice("OpenAI Codex MCP 설정 명령을 복사했습니다.");
                },
            },
            {
                id: "open-workspace-home",
                label: t("워크스페이스 홈 대시보드 열기", "Open Workspace Home Dashboard"),
                hint: activeProfile.name,
                keywords: "home dashboard workspace 홈 대시보드 워크스페이스 파일 목록",
                run: () => setWorkspaceHomeOpen(true),
            },
            {
                id: "toggle-sidebar",
                label: t("사이드바 열기 / 접기 (⌘\\)", "Toggle Workspace Sidebar (⌘\\)"),
                hint: "⌘\\",
                keywords: "sidebar toggle navigation panel 사이드바 열기 접기 토글 탐색",
                run: toggleSidebar,
            },
            {id: "open-files", label: t("워크스페이스 파일 매니저 열기 (생성 · 이름변경 · 삭제)", "Open Workspace File Manager (Create · Rename · Delete)"), hint: "⌘O", keywords: "files file manager 파일 생성 삭제 이름변경", run: () => setFilesOpen(true)},
            {
                id: "open-workspace-settings",
                label: t("워크스페이스 설정 열기", "Open Workspace Settings"),
                hint: activeProfile.name,
                keywords: "workspace settings 워크스페이스 설정 등급 부서 거버넌스 정책 감사",
                run: () => setWsSettingsOpen(true),
            },
            {
                id: "create-workspace",
                label: t("새 워크스페이스 만들기", "Create New Workspace"),
                hint: "Personal · Team · Company",
                keywords: "new create workspace 새 워크스페이스 만들기 생성 개인 팀 회사",
                run: () => setWsCreateOpen(true),
            },
            {id: "open-pr-inbox", label: t(`AI Worktree PR 리뷰 인박스 열기 (${worktrees.length}건 대기)`, `Open AI Worktree PR Review Inbox (${worktrees.length} pending)`), hint: "PR Diff", keywords: "worktree pr review diff merge 인박스 리뷰 병합", run: () => setReviewOpen(true)},
            {
                id: "run-multi-agent-demo",
                label: t("AI: 3-에이전트 동시 편집 시뮬레이션 (Writer · Analyst · Reviewer)", "AI: Run 3-Agent Collaborative Editing Demo (Leases · Handoff · Rollback)"),
                hint: "Multi-Agent",
                keywords: "ai multi agent lease handoff rollback 멀티 에이전트 동시 편집",
                run: () => {
                    setAgentsOpen(true);
                    handleRunMultiAgentDemo();
                },
            },
            {id: "nav-doc", label: "Docs 열기 — Q4 제품 전략 보고서", hint: "/doc/doc-q4-plan", keywords: "docs 문서 워드 word", run: () => navigateTo("doc", "doc-q4-plan")},
            {id: "nav-wiki", label: "Wiki 열기 — 팀 지식베이스 (페이지 트리 · 백링크)", hint: "/doc/doc-wiki-home", keywords: "wiki 위키 지식베이스 backlink", run: () => navigateTo("doc", "doc-wiki-home")},
            {id: "nav-sheet", label: "Sheets 열기 — Q4 매출 지표", hint: "/sheet/sheet-q4-rev", keywords: "sheets 시트 엑셀 excel bases kanban timeline", run: () => navigateTo("sheet", "sheet-q4-rev")},
            {id: "nav-slide", label: "Slides 열기 — 임원 보고 덱", hint: "/slide/slide-exec", keywords: "slides 슬라이드 발표 ppt", run: () => navigateTo("slide", "slide-exec")},
            {id: "nav-board", label: "Boards 열기 — Q4 전략 마인드맵", hint: "/board/board-strategy", keywords: "boards 보드 화이트보드 마인드맵 whiteboard mindmap", run: () => navigateTo("board", "board-strategy")},
            {id: "nav-form", label: "Forms 열기 — 고객 피드백 · 리드 접수", hint: "/form/form-q4-feedback", keywords: "forms 폼 설문 survey response sheet", run: () => navigateTo("form", "form-q4-feedback")},
            {id: "nav-db", label: "Database 열기 — 제품 로드맵 & CRM (Table · Kanban · Timeline · Calendar)", hint: "/database/db-roadmap", keywords: "database bases db 데이터베이스 칸반 타임라인 캘린더 crm", run: () => navigateTo("database", "db-roadmap")},
            {id: "nav-nb", label: "Notebook 열기 — Q4 매출 분석 노트북 (SQL · JS Data App)", hint: "/notebook/nb-q4-analysis", keywords: "notebook sql js 노트북 데이터 분석 차트", run: () => navigateTo("notebook", "nb-q4-analysis")},
            {id: "nav-spec", label: "Specs 열기 — Q4 AI 검색 기획서 (PRD · 프로젝트 허브)", hint: "/spec/spec-q4-search-prd", keywords: "spec prd rfc 기획서 프로젝트 요구사항 승인", run: () => navigateTo("spec", "spec-q4-search-prd")},
            {id: "nav-workflow", label: "Workflow 열기 — CI/CD 배포 파이프라인 (DAG · YAML)", hint: "/workflow/wf-ci-pipeline", keywords: "workflow dag pipeline ci cd 워크플로우 파이프라인", run: () => navigateTo("workflow", "wf-ci-pipeline")},
            {id: "nav-flags", label: "Feature Flags 열기 — 릴리즈 플래그 · 롤아웃", hint: "/flags/flags-release", keywords: "flags feature rollout env 플래그 롤아웃", run: () => navigateTo("flags", "flags-release")},
            {id: "nav-api", label: "API Spec 열기 — Core API 스펙 (OpenAPI 3.1)", hint: "/api/api-gateway", keywords: "api openapi swagger rest 엔드포인트 스펙", run: () => navigateTo("api", "api-gateway")},
            {id: "nav-timeline", label: "Timeline 열기 — 제품 런칭 영상 타임라인 (SRT)", hint: "/timeline/tl-product-launch", keywords: "timeline video audio srt 영상 타임라인 자막", run: () => navigateTo("timeline", "tl-product-launch")},
            {id: "nav-diagram", label: "Diagram 열기 — 시스템 아키텍처 다이어그램 (Mermaid)", hint: "/diagram/diag-system-arch", keywords: "diagram mermaid architecture flowchart 다이어그램", run: () => navigateTo("diagram", "diag-system-arch")},
            {id: "nav-dashboard", label: "Dashboard 열기 — 실시간 KPI 대시보드 (Live Sheet)", hint: "/dashboard/dash-exec-kpi", keywords: "dashboard kpi chart analytics 대시보드 지표", run: () => navigateTo("dashboard", "dash-exec-kpi")},
            {id: "nav-design", label: "Design 열기 — UI 디자인 시스템 캔버스 (CSS Tokens)", hint: "/design/design-ui-kit", keywords: "design ui frame token figma 디자인 캔버스 토큰", run: () => navigateTo("design", "design-ui-kit")},
            {id: "nav-issue", label: "Issues 열기 — Q4 스프린트 이슈 트래커 (Kanban)", hint: "/issue/issue-sprint-q4", keywords: "issue kanban sprint linear jira 이슈 트래커 칸반", run: () => navigateTo("issue", "issue-sprint-q4")},
            {id: "nav-schedule", label: "Schedule 열기 — 릴리즈 마스터 일정표 (Gantt · .ics)", hint: "/schedule/schedule-release", keywords: "schedule gantt calendar ics 일정표 간트 마일스톤", run: () => navigateTo("schedule", "schedule-release")},
            {id: "look-space", label: "AI Space 룩으로 전환", hint: "?look=space", keywords: "space 미니멀 ai claude", run: () => switchLook("space")},
            {id: "look-classic", label: "Classic Office 룩으로 전환", hint: "?look=classic", keywords: "classic 전통 리본 office", run: () => switchLook("classic")},
            {
                id: "toggle-theme",
                label:
                    theme === "dark"
                        ? t("테마 전환 — 라이트 모드로 전환", "Switch Theme — Light Mode")
                        : t("테마 전환 — 다크 모드로 전환", "Switch Theme — Dark Mode"),
                hint: theme === "dark" ? "Dark" : "Light",
                keywords: "theme dark light mode 테마 다크 라이트 모드 전환",
                run: toggleTheme,
            },
            {id: "open-svg", label: "AI Visual Feedback — SVG 프리뷰 열기", hint: "Headless SVG", keywords: "svg preview 미리보기 visual", run: () => setPreviewOpen(true)},
            {id: "open-lint", label: "Office Harness Lint 진단 보기", hint: activeLint?.ok ? "Lint OK" : `${activeLint?.issues.length ?? 0}건`, keywords: "lint 진단 검사 오류", run: () => setLintOpen(true)},
            {id: "toggle-mode", label: mode === "sync" ? "단독 Local 모드로 전환" : "Live Sync 모드로 전환", hint: mode, keywords: "sync local 오프라인 서버", run: toggleMode},
        ];
        const q = cmdkQuery.trim().toLowerCase();
        if (!q) return items;
        const matchedCommands = items.filter(it => `${it.label} ${it.hint} ${it.keywords}`.toLowerCase().includes(q));
        try {
            const hits = searchWorkspaceAllDomains(runtime.ownerWs, q, 10);
            const searchItems = hits.map((hit, idx) => ({
                id: `search-${hit.unitId}-${idx}`,
                label: `[${hit.badge}] ${hit.snippet}`,
                hint: `${hit.unitId} · ${hit.location}`,
                keywords: "",
                run: () => navigateTo(hit.appKind as AppKind, hit.unitId),
            }));
            return [...matchedCommands, ...searchItems];
        } catch {
            return matchedCommands;
        }
    }, [cmdkQuery, bindingStatus.totalBindings, activeLint, route.kind, mode, look, theme, runtime, tick, t, activeProfile.name]);

    // 1. Self-hosted app bootstrap: never flash marketing landing or demo docs before auth check resolves
    if (IS_APP_BUILD && !serverAuthState.checked) {
        return (
            <div
                data-testid="app-boot-loading"
                style={{
                    height: "100vh",
                    width: "100vw",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    background: "var(--ds-bg-canvas)",
                    color: "var(--ds-text-muted)",
                    fontFamily: "var(--ds-font-sans)",
                    fontSize: 13,
                }}
            >
                BaroCSS Office 연결 중...
            </div>
        );
    }

    // 2. Enforced self-hosted Auth Gate: dedicated full-screen login / setup page with ZERO demo or landing leakage
    if (authGateEnforced) {
        return (
            <Suspense
                fallback={
                    <div
                        style={{
                            height: "100vh",
                            width: "100vw",
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "center",
                            background: "var(--ds-bg-canvas)",
                            color: "var(--ds-text-muted)",
                            fontSize: 13,
                        }}
                    >
                        인증 화면 불러오는 중...
                    </div>
                }
            >
                <AuthModal
                    fullScreen
                    setupRequired={serverAuthState.setupRequired}
                    allowSignup={serverAuthState.allowSignup}
                    inviteToken={pendingInviteToken}
                    canDismiss={false}
                    onAuthenticated={handleAuthenticated}
                />
            </Suspense>
        );
    }

    // 3. Authenticated self-hosted app waiting for live SQLite workspace hydration: never flash placeholder demo
    if (isSelfHostedApp && serverAuthState.authenticated && !runtime.serverConnected) {
        return (
            <div
                data-testid="workspace-connecting-loading"
                style={{
                    height: "100vh",
                    width: "100vw",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    background: "var(--ds-bg-canvas)",
                    color: "var(--ds-text-muted)",
                    fontFamily: "var(--ds-font-sans)",
                    fontSize: 13,
                }}
            >
                워크스페이스 동기화 중...
            </div>
        );
    }

    if (siteMode === "landing" && !isSelfHostedApp) {
        return (
            <>
                <Suspense fallback={<div className="stage-loading">BaroCSS Office 로딩 중...</div>}>
                    <LandingSite
                        onLaunchEditor={kind => navigateTo(kind, DEFAULT_ROUTES[kind].unitId)}
                        onOpenDocs={navigateToDocs}
                        onOpenShowcase={navigateToShowcase}
                        onOpenPlayground={navigateToPlayground}
                        onOpenChangelog={navigateToChangelog}
                    />
                </Suspense>
                {showAuthModal && (
                    <Suspense fallback={null}>
                        <AuthModal
                            setupRequired={serverAuthState.setupRequired}
                            allowSignup={serverAuthState.allowSignup}
                            inviteToken={pendingInviteToken}
                            canDismiss={!authGateEnforced}
                            onAuthenticated={handleAuthenticated}
                            onClose={() => {
                                setAuthModalOpen(false);
                                if (pendingInviteToken) {
                                    setPendingInviteToken(null);
                                    clearInviteParamFromUrl();
                                }
                            }}
                        />
                    </Suspense>
                )}
            </>
        );
    }

    if (siteMode === "docs") {
        return (
            <Suspense fallback={<div className="stage-loading">문서를 불러오는 중...</div>}>
                <DocsSite
                    slug={docsSlug}
                    onSelectSlug={navigateToDocs}
                    onOpenShowcase={navigateToShowcase}
                    onOpenPlayground={navigateToPlayground}
                    onOpenChangelog={navigateToChangelog}
                    onLaunchEditor={kind => navigateTo(kind, DEFAULT_ROUTES[kind].unitId)}
                    onNavigateHome={navigateToHome}
                />
            </Suspense>
        );
    }

    if (siteMode === "showcase") {
        return (
            <Suspense fallback={<div className="stage-loading">템플릿을 불러오는 중...</div>}>
                <ShowcasePage
                    onLaunchTemplate={handleLaunchTemplate}
                    onOpenDocs={navigateToDocs}
                    onOpenPlayground={navigateToPlayground}
                    onOpenChangelog={navigateToChangelog}
                    onNavigateHome={navigateToHome}
                    onLaunchEditor={kind => navigateTo(kind, DEFAULT_ROUTES[kind].unitId)}
                />
            </Suspense>
        );
    }

    if (siteMode === "playground") {
        return (
            <Suspense fallback={<div className="stage-loading">플레이그라운드를 불러오는 중...</div>}>
                <PlaygroundPage
                    onOpenDocs={navigateToDocs}
                    onOpenShowcase={navigateToShowcase}
                    onOpenChangelog={navigateToChangelog}
                    onNavigateHome={navigateToHome}
                    onLaunchEditor={kind => navigateTo(kind, DEFAULT_ROUTES[kind].unitId)}
                />
            </Suspense>
        );
    }

    if (siteMode === "changelog") {
        return (
            <Suspense fallback={<div className="stage-loading">변경 이력을 불러오는 중...</div>}>
                <ChangelogPage
                    onOpenDocs={navigateToDocs}
                    onOpenShowcase={navigateToShowcase}
                    onOpenPlayground={navigateToPlayground}
                    onNavigateHome={navigateToHome}
                    onLaunchEditor={kind => navigateTo(kind, DEFAULT_ROUTES[kind].unitId)}
                />
            </Suspense>
        );
    }

    const collabCount = (() => {
        try {
            const c = createOffice(runtime.ownerWs).collab;
            return c.listLeases().length + c.listComments({status: "open"}).length;
        } catch {
            return 0;
        }
    })();

    const moreMenuItems: DropdownMenuEntry[] = [
        ...(serverAuthState.available && serverAuthState.user
            ? [
                  {type: "label", label: t("계정", "Account")} satisfies DropdownMenuEntry,
                  {
                      id: "account-user",
                      label: serverAuthState.user.name,
                      hint: serverAuthState.user.email,
                      icon: (
                          <span
                              style={{
                                  width: 16,
                                  height: 16,
                                  borderRadius: "var(--ds-radius-pill)",
                                  background: serverAuthState.user.avatarColor || "var(--ds-primary)",
                                  color: "#ffffff",
                                  fontSize: 9.5,
                                  fontWeight: 700,
                                  display: "inline-flex",
                                  alignItems: "center",
                                  justifyContent: "center",
                                  flexShrink: 0,
                              }}
                          >
                              {(serverAuthState.user.name || serverAuthState.user.email || "U").slice(0, 1).toUpperCase()}
                          </span>
                      ),
                      disabled: true,
                      testId: "account-user-badge",
                      onSelect: () => {},
                  } satisfies DropdownMenuEntry,
                  {
                      id: "account-logout",
                      label: t("로그아웃", "Sign Out"),
                      icon: <LogOut size={13} />,
                      danger: true,
                      testId: "account-logout-btn",
                      onSelect: () => void handleLogout(),
                  } satisfies DropdownMenuEntry,
                  {type: "separator"} satisfies DropdownMenuEntry,
              ]
            : serverAuthState.available && !serverAuthState.authenticated
              ? [
                    {type: "label", label: t("계정", "Account")} satisfies DropdownMenuEntry,
                    {
                        id: "account-login",
                        label: t("로그인 / 회원가입", "Sign In / Sign Up"),
                        icon: <Lock size={13} />,
                        testId: "account-login-btn",
                        onSelect: () => setAuthModalOpen(true),
                    } satisfies DropdownMenuEntry,
                    {type: "separator"} satisfies DropdownMenuEntry,
                ]
              : []),
        ...(multiWorkspaceEnabled
            ? [
                  {type: "label", label: t("워크스페이스", "Workspace")} satisfies DropdownMenuEntry,
                  {
                      id: "open-ws-settings",
                      label: t("워크스페이스 설정", "Workspace Settings"),
                      icon: <Settings size={13} />,
                      hint: activeProfile.tier.toUpperCase(),
                      onSelect: () => setWsSettingsOpen(true),
                  } satisfies DropdownMenuEntry,
                  {
                      id: "open-ws-create",
                      label: t("새 워크스페이스 만들기", "New Workspace"),
                      icon: <Plus size={13} />,
                      onSelect: () => setWsCreateOpen(true),
                  } satisfies DropdownMenuEntry,
                  {type: "separator"} satisfies DropdownMenuEntry,
              ]
            : [
                  {type: "label", label: t("공개 체험 모드", "Public Demo")} satisfies DropdownMenuEntry,
                  {
                      id: "open-selfhost-docs",
                      label: t("셀프호스팅 · 팀 서버 가이드", "Self-Hosting & Server Guide"),
                      icon: <Building2 size={13} />,
                      hint: "Docs",
                      onSelect: () => navigateToDocs("getting-started"),
                  } satisfies DropdownMenuEntry,
                  {type: "separator"} satisfies DropdownMenuEntry,
              ]),
        {type: "label", label: t("화면 · 언어", "View & Language")},
        {
            id: "look-space",
            label: t("AI Space 룩", "AI Space Look"),
            icon: <Sparkles size={13} />,
            checked: look === "space",
            active: look === "space",
            onSelect: () => switchLook("space"),
        },
        {
            id: "look-classic",
            label: t("Classic Office 룩", "Classic Office Look"),
            icon: <LayoutPanelTop size={13} />,
            checked: look === "classic",
            active: look === "classic",
            onSelect: () => switchLook("classic"),
        },
        {
            id: "toggle-theme",
            label:
                theme === "dark"
                    ? t("테마 전환 (라이트 모드)", "Switch Theme (Light Mode)")
                    : t("테마 전환 (다크 모드)", "Switch Theme (Dark Mode)"),
            icon: theme === "dark" ? <Sun size={13} /> : <Moon size={13} />,
            hint: theme === "dark" ? "Dark" : "Light",
            testId: "topbar-theme-toggle",
            onSelect: toggleTheme,
        },
        {
            id: "toggle-locale",
            label:
                locale === "ko"
                    ? "언어 전환 (English로 전환)"
                    : "Switch Language (한국어로 전환)",
            icon: <Globe size={13} />,
            hint: locale === "ko" ? "EN" : "KO",
            onSelect: toggleLocale,
        },
        {type: "separator"},
        {type: "label", label: t("AI 하네스 · 진단", "AI Harness & Diagnostics")},
        ...(activeLint
            ? [
                  {
                      id: "toggle-lint",
                      label: t("Lint 진단", "Lint Diagnostics"),
                      icon:
                          activeLint.errorCount === 0 && activeLint.warningCount === 0 ? (
                              <CheckCircle2 size={13} />
                          ) : (
                              <AlertTriangle size={13} />
                          ),
                      hint:
                          activeLint.errorCount === 0 && activeLint.warningCount === 0
                              ? "OK"
                              : `${activeLint.issues.length}건`,
                      active: lintOpen,
                      onSelect: () => setLintOpen(o => !o),
                  } satisfies DropdownMenuEntry,
              ]
            : []),
        {
            id: "toggle-svg-preview",
            label: t("SVG 비주얼 프리뷰", "SVG Visual Preview"),
            icon: <Eye size={13} />,
            active: previewOpen,
            onSelect: () => setPreviewOpen(o => !o),
        },
        {
            id: "open-pr-review",
            label: t("Worktree PR 리뷰 인박스", "Worktree PR Review Inbox"),
            icon: <GitPullRequest size={13} />,
            hint: `${worktrees.length}건`,
            onSelect: () => setReviewOpen(true),
        },
        {type: "separator"},
        {type: "label", label: t("동기화 상태", "Sync Mode")},
        {
            id: "toggle-sync",
            label: runtime.serverConnected
                ? t("Live SSE 서버 연결됨", "Live SSE Server")
                : mode === "sync"
                  ? t("로컬 Sync (오프라인)", "Local Sync (Offline)")
                  : t("단독 Local 모드", "Standalone Local"),
            hint: mode === "sync" ? "Sync" : "Local",
            onSelect: toggleMode,
        },
        ...(mode === "local"
            ? [
                  {
                      id: "save-local-snapshot",
                      label: t("스냅샷 저장", "Save Snapshot"),
                      icon: <Save size={13} />,
                      onSelect: handleSaveLocal,
                  } satisfies DropdownMenuEntry,
              ]
            : []),
    ];

    const activeFileTitle = activeMeta?.title ?? DEFAULT_ROUTES[route.kind].fileName;
    const ActiveTierIcon = tierIconFor(activeProfile.tier);
    const activeUnitClassification: UnitClassification =
        activeMeta?.classification ?? activeProfile.policy.defaultClassification ?? "internal";
    const showClassificationBadge =
        multiWorkspaceEnabled &&
        activeProfile.tier === "company" &&
        (activeUnitClassification === "confidential" || activeUnitClassification === "restricted");
    const workspaceUnits = runtime.ownerWs.listUnits();

    return (
        <div
            className={`office-shell look-${look}`}
            data-look={look}
            style={{display: "flex", flexDirection: "row", height: "100vh", width: "100vw", overflow: "hidden"}}
        >
            <WorkspaceSidebar
                open={sidebarOpen}
                isOverlay={isSidebarOverlay}
                multiWorkspaceEnabled={multiWorkspaceEnabled}
                profiles={profiles}
                activeProfile={activeProfile}
                units={workspaceUnits}
                projects={runtime.ownerWs.listProjects()}
                activeUnitId={route.unitId}
                homeActive={workspaceHomeOpen}
                classifyUnit={classifyUnitKind}
                currentUser={serverAuthState.user}
                onClose={() => {
                    setSidebarOpen(false);
                    try {
                        window.localStorage.setItem(SIDEBAR_STORAGE_KEY, "0");
                    } catch {
                        // Ignore storage errors
                    }
                }}
                onOpenHome={() => {
                    const params = new URLSearchParams();
                    params.set("look", look);
                    if (activeWorkspaceId !== "ws-team" || new URLSearchParams(window.location.search).has("ws")) {
                        params.set("ws", activeWorkspaceId);
                    }
                    window.history.pushState(null, "", `${withBase("/workspace")}?${params.toString()}`);
                    setWorkspaceHomeOpen(true);
                    if (isSidebarOverlay) setSidebarOpen(false);
                }}
                onOpenSearch={() => {
                    setCmdkOpen(true);
                    setCmdkQuery("");
                    setCmdkIdx(0);
                    setTimeout(() => cmdkInputRef.current?.focus(), 0);
                }}
                onOpenUnit={(k, id) => {
                    setWorkspaceHomeOpen(false);
                    navigateTo(k, id);
                    if (isSidebarOverlay) setSidebarOpen(false);
                }}
                onCreateUnit={createDefaultUnitByKind}
                onSwitchWorkspace={id => switchWorkspace(id)}
                onOpenCreateWorkspace={() => setWsCreateOpen(true)}
                onOpenSettings={() => setWsSettingsOpen(true)}
                onLogout={serverAuthState.authenticated ? () => void handleLogout() : undefined}
            />
            <div style={{flex: 1, minWidth: 0, display: "flex", flexDirection: "column", height: "100%", overflow: "hidden"}}>
            <header className="office-topbar" style={{whiteSpace: "nowrap"}}>
                <div
                    className="topbar-left"
                    style={{position: "relative", flex: 1, minWidth: 0, display: "flex", alignItems: "center", gap: 6, flexWrap: "nowrap"}}
                >
                    <IconButton
                        data-testid="sidebar-toggle-btn"
                        active={sidebarOpen}
                        aria-label="사이드바 토글"
                        title="워크스페이스 사이드바 토글 (⌘\)"
                        onClick={toggleSidebar}
                    >
                        <PanelLeft size={15} />
                    </IconButton>

                    {(!sidebarOpen || isSidebarOverlay) && (
                        <IconButton
                            aria-label="오피스 앱 전환기"
                            title="다른 오피스 앱 / 파일 열기"
                            active={launcherOpen}
                            onClick={() => {
                                setLauncherOpen(o => !o);
                                setWsMenuOpen(false);
                            }}
                        >
                            <LayoutGrid size={15} />
                        </IconButton>
                    )}

                    {multiWorkspaceEnabled && (!sidebarOpen || isSidebarOverlay) && (
                    <div ref={wsMenuRef} className="ds-menu-wrap">
                        <Button
                            variant="subtle"
                            size="sm"
                            active={wsMenuOpen}
                            data-testid="workspace-switcher-btn"
                            aria-expanded={wsMenuOpen}
                            aria-haspopup="menu"
                            onClick={() => {
                                setWsMenuOpen(o => !o);
                                setLauncherOpen(false);
                            }}
                            icon={<ActiveTierIcon size={13} />}
                            rightIcon={<ChevronDown size={11} />}
                            style={{maxWidth: 148, flexShrink: 0}}
                            title={`${activeProfile.name} (${activeProfile.tier})`}
                        >
                            <span
                                style={{
                                    overflow: "hidden",
                                    textOverflow: "ellipsis",
                                    whiteSpace: "nowrap",
                                    display: "block",
                                    minWidth: 0,
                                }}
                            >
                                {activeProfile.name}
                            </span>
                        </Button>
                        {wsMenuOpen && (
                            <div
                                data-testid="workspace-switcher-popover"
                                role="menu"
                                className="ds-popover no-print"
                                style={{left: 0, width: 288, padding: 0, overflow: "hidden"}}
                            >
                                <div
                                    style={{
                                        maxHeight: 320,
                                        overflowY: "auto",
                                        padding: 6,
                                        display: "flex",
                                        flexDirection: "column",
                                        gap: 6,
                                    }}
                                >
                                    {(
                                        [
                                            {tier: "personal" as WorkspaceTier, label: "개인 · Personal"},
                                            {tier: "team" as WorkspaceTier, label: "팀 · Team"},
                                            {tier: "company" as WorkspaceTier, label: "회사 · Company"},
                                        ]
                                    ).map(group => {
                                        const items = profiles.filter(p => p.tier === group.tier);
                                        if (items.length === 0) return null;
                                        const GroupIcon = tierIconFor(group.tier);
                                        return (
                                            <div key={group.tier} style={{display: "flex", flexDirection: "column", gap: 2}}>
                                                <div
                                                    style={{
                                                        padding: "4px 8px 2px",
                                                        fontSize: 10.5,
                                                        fontWeight: 600,
                                                        color: "var(--ds-text-muted)",
                                                        letterSpacing: "0.01em",
                                                    }}
                                                >
                                                    {group.label}
                                                </div>
                                                {items.map(wsItem => {
                                                    const isSelected = wsItem.id === activeProfile.id;
                                                    const subtitle =
                                                        wsItem.tier === "personal"
                                                            ? t("로컬", "Local")
                                                            : wsItem.tier === "team"
                                                              ? t(`멤버 ${wsItem.members.length}`, `${wsItem.members.length} members`)
                                                              : t(
                                                                    `부서 ${wsItem.teamspaces.length} · 보안 정책`,
                                                                    `${wsItem.teamspaces.length} teamspaces · Policy`,
                                                                );
                                                    return (
                                                        <button
                                                            key={wsItem.id}
                                                            type="button"
                                                            role="menuitemradio"
                                                            aria-checked={isSelected}
                                                            data-testid={`ws-switcher-item-${wsItem.id}`}
                                                            onClick={() => switchWorkspace(wsItem.id)}
                                                            style={{
                                                                width: "100%",
                                                                display: "flex",
                                                                alignItems: "center",
                                                                gap: 8,
                                                                padding: "6px 8px",
                                                                borderRadius: "var(--ds-radius-sm)",
                                                                border: "none",
                                                                background: isSelected ? "var(--ds-bg-subtle)" : "transparent",
                                                                color: "var(--ds-text)",
                                                                cursor: "pointer",
                                                                textAlign: "left",
                                                                fontFamily: "var(--ds-font-sans)",
                                                            }}
                                                        >
                                                            <span
                                                                style={{
                                                                    width: 24,
                                                                    height: 24,
                                                                    borderRadius: "var(--ds-radius-xs)",
                                                                    background: isSelected ? "var(--ds-primary)" : "var(--ds-bg-subtle)",
                                                                    color: isSelected ? "var(--ds-primary-fg)" : "var(--ds-text-secondary)",
                                                                    border: "1px solid var(--ds-border)",
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    justifyContent: "center",
                                                                    flexShrink: 0,
                                                                }}
                                                            >
                                                                <GroupIcon size={13} />
                                                            </span>
                                                            <div style={{minWidth: 0, flex: 1}}>
                                                                <div
                                                                    style={{
                                                                        fontSize: 12.5,
                                                                        fontWeight: isSelected ? 600 : 500,
                                                                        color: "var(--ds-text)",
                                                                        overflow: "hidden",
                                                                        textOverflow: "ellipsis",
                                                                        whiteSpace: "nowrap",
                                                                    }}
                                                                >
                                                                    {wsItem.name}
                                                                </div>
                                                                <div
                                                                    style={{
                                                                        fontSize: 10.5,
                                                                        color: "var(--ds-text-muted)",
                                                                        overflow: "hidden",
                                                                        textOverflow: "ellipsis",
                                                                        whiteSpace: "nowrap",
                                                                    }}
                                                                >
                                                                    {subtitle}
                                                                </div>
                                                            </div>
                                                            {isSelected && (
                                                                <Check size={13} style={{color: "var(--ds-text)", flexShrink: 0}} />
                                                            )}
                                                        </button>
                                                    );
                                                })}
                                            </div>
                                        );
                                    })}
                                </div>
                                <div
                                    style={{
                                        borderTop: "1px solid var(--ds-border)",
                                        padding: 6,
                                        background: "var(--ds-bg-canvas)",
                                        display: "flex",
                                        flexDirection: "column",
                                        gap: 2,
                                    }}
                                >
                                    <button
                                        type="button"
                                        role="menuitem"
                                        data-testid="ws-switcher-create-btn"
                                        onClick={() => {
                                            setWsMenuOpen(false);
                                            setWsCreateOpen(true);
                                        }}
                                        style={{
                                            width: "100%",
                                            display: "flex",
                                            alignItems: "center",
                                            gap: 8,
                                            padding: "6px 8px",
                                            borderRadius: "var(--ds-radius-sm)",
                                            border: "none",
                                            background: "transparent",
                                            color: "var(--ds-text)",
                                            fontSize: 12,
                                            fontWeight: 500,
                                            cursor: "pointer",
                                            textAlign: "left",
                                            fontFamily: "var(--ds-font-sans)",
                                        }}
                                    >
                                        <Plus size={13} style={{color: "var(--ds-text-secondary)", flexShrink: 0}} />
                                        <span>{t("새 워크스페이스 만들기", "New Workspace")}</span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        data-testid="ws-switcher-settings-btn"
                                        onClick={() => {
                                            setWsMenuOpen(false);
                                            setWsSettingsOpen(true);
                                        }}
                                        style={{
                                            width: "100%",
                                            display: "flex",
                                            alignItems: "center",
                                            gap: 8,
                                            padding: "6px 8px",
                                            borderRadius: "var(--ds-radius-sm)",
                                            border: "none",
                                            background: "transparent",
                                            color: "var(--ds-text)",
                                            fontSize: 12,
                                            fontWeight: 500,
                                            cursor: "pointer",
                                            textAlign: "left",
                                            fontFamily: "var(--ds-font-sans)",
                                        }}
                                    >
                                        <Settings size={13} style={{color: "var(--ds-text-secondary)", flexShrink: 0}} />
                                        <span>{t("워크스페이스 설정", "Workspace Settings")}</span>
                                    </button>
                                </div>
                            </div>
                        )}
                    </div>
                    )}

                    <div className="app-file-identity" style={{minWidth: 0, whiteSpace: "nowrap", flexWrap: "nowrap"}}>
                        {workspaceHomeOpen ? (
                            <>
                                <span
                                    className="app-badge"
                                    style={{
                                        background: "var(--ds-bg-subtle)",
                                        border: "1px solid var(--ds-border)",
                                        color: "var(--ds-text)",
                                    }}
                                >
                                    <Home size={13} strokeWidth={2.2} />
                                </span>
                                <span
                                    className="app-file-title"
                                    title={`홈 · ${activeProfile.name}`}
                                    style={{
                                        overflow: "hidden",
                                        textOverflow: "ellipsis",
                                        whiteSpace: "nowrap",
                                        maxWidth: 240,
                                        minWidth: 0,
                                    }}
                                >
                                    홈 · {activeProfile.name}
                                </span>
                            </>
                        ) : (
                            <>
                                <span className="app-badge" style={{background: appColor}}>
                                    <AppIcon size={13} strokeWidth={2.2} />
                                </span>
                                <span
                                    className="app-file-title"
                                    title={activeFileTitle}
                                    style={{
                                        overflow: "hidden",
                                        textOverflow: "ellipsis",
                                        whiteSpace: "nowrap",
                                        maxWidth: 210,
                                        minWidth: 0,
                                    }}
                                >
                                    {activeFileTitle}
                                </span>
                                <span className="app-ext-chip" style={{flexShrink: 0}}>.{route.kind}</span>
                                {showClassificationBadge && (
                                    <span
                                        data-testid="unit-classification-badge"
                                        style={{display: "inline-flex", alignItems: "center", flexShrink: 0}}
                                    >
                                        <Badge
                                            tone={activeUnitClassification === "restricted" ? "danger" : "warn"}
                                            mono
                                        >
                                            {activeUnitClassification.toUpperCase()}
                                        </Badge>
                                    </span>
                                )}
                            </>
                        )}
                        {(!sidebarOpen || isSidebarOverlay) && (
                            <Button
                                variant="subtle"
                                size="sm"
                                icon={<FolderOpen size={13} />}
                                onClick={() => setFilesOpen(true)}
                                style={{flexShrink: 0}}
                                title={t("워크스페이스 파일 관리 (⌘O)", "Workspace Files (⌘O)")}
                            >
                                {t("파일", "Files")} ({workspaceUnits.length})
                            </Button>
                        )}
                        {!workspaceHomeOpen && linkedSpecs.length > 0 && (
                            <div
                                ref={backlinksRef}
                                style={{position: "relative", display: "inline-flex", alignItems: "center", flexShrink: 0}}
                            >
                                <Button
                                    variant="secondary"
                                    size="sm"
                                    active={backlinksOpen}
                                    data-testid="unit-backlinks-pill"
                                    aria-expanded={backlinksOpen}
                                    aria-haspopup="menu"
                                    icon={<Link2 size={13} />}
                                    onClick={() => setBacklinksOpen(o => !o)}
                                    title={t("이 문서를 참조하는 기획서 보기", "View specs referencing this unit")}
                                >
                                    {t(`기획서 (${linkedSpecs.length})`, `Specs (${linkedSpecs.length})`)}
                                </Button>
                                {backlinksOpen && (
                                    <div
                                        data-testid="unit-backlinks-popover"
                                        role="menu"
                                        className="ds-popover"
                                        style={{left: 0, width: 284, padding: 6}}
                                    >
                                        <div
                                            style={{
                                                padding: "4px 8px 6px",
                                                marginBottom: 4,
                                                borderBottom: "1px solid #f4f4f5",
                                                fontSize: 10.5,
                                                fontWeight: 600,
                                                color: "#71717a",
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                            }}
                                        >
                                            <span>{t("연결된 기획서", "Linked Specs")}</span>
                                            <span>{linkedSpecs.length}</span>
                                        </div>
                                        <div style={{display: "flex", flexDirection: "column", gap: 2, maxHeight: 260, overflowY: "auto"}}>
                                            {linkedSpecs.map(item => (
                                                <button
                                                    key={item.specUnitId}
                                                    type="button"
                                                    role="menuitem"
                                                    onClick={() => {
                                                        setBacklinksOpen(false);
                                                        navigateTo("spec", item.specUnitId);
                                                    }}
                                                    style={{
                                                        width: "100%",
                                                        textAlign: "left",
                                                        background: "transparent",
                                                        border: "1px solid transparent",
                                                        borderRadius: 6,
                                                        padding: "7px 8px",
                                                        cursor: "pointer",
                                                        display: "flex",
                                                        flexDirection: "column",
                                                        gap: 3,
                                                        color: "#18181b",
                                                    }}
                                                    onMouseEnter={e => {
                                                        e.currentTarget.style.background = "#fafafa";
                                                        e.currentTarget.style.borderColor = "#e4e4e7";
                                                    }}
                                                    onMouseLeave={e => {
                                                        e.currentTarget.style.background = "transparent";
                                                        e.currentTarget.style.borderColor = "transparent";
                                                    }}
                                                >
                                                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6}}>
                                                        <span
                                                            style={{
                                                                fontSize: 10,
                                                                fontWeight: 700,
                                                                fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace",
                                                                background: "#f4f4f5",
                                                                border: "1px solid #e4e4e7",
                                                                color: "#18181b",
                                                                borderRadius: 4,
                                                                padding: "1px 5px",
                                                                flexShrink: 0,
                                                            }}
                                                        >
                                                            {item.specKey}
                                                        </span>
                                                        <span
                                                            style={{
                                                                fontSize: 10.5,
                                                                color: "#71717a",
                                                                overflow: "hidden",
                                                                textOverflow: "ellipsis",
                                                                whiteSpace: "nowrap",
                                                            }}
                                                        >
                                                            {item.relations.slice(0, 2).map(formatBacklinkRelation).join(" · ")}
                                                        </span>
                                                    </div>
                                                    <div
                                                        style={{
                                                            fontSize: 12.5,
                                                            fontWeight: 600,
                                                            color: "#18181b",
                                                            overflow: "hidden",
                                                            textOverflow: "ellipsis",
                                                            whiteSpace: "nowrap",
                                                        }}
                                                    >
                                                        {item.title}
                                                    </div>
                                                    {item.hints.length > 0 && (
                                                        <div
                                                            style={{
                                                                fontSize: 11,
                                                                color: "#71717a",
                                                                overflow: "hidden",
                                                                textOverflow: "ellipsis",
                                                                whiteSpace: "nowrap",
                                                            }}
                                                        >
                                                            {item.hints[0]}
                                                        </div>
                                                    )}
                                                </button>
                                            ))}
                                        </div>
                                    </div>
                                )}
                            </div>
                        )}
                    </div>

                    {launcherOpen && (
                        <>
                            <div className="launcher-backdrop" onClick={() => setLauncherOpen(false)} />
                            <div className="launcher-popover" role="menu">
                                <div className="launcher-heading">{t("오피스 & 개발 협업 앱", "Office & Dev Apps")}</div>
                                {(
                                    ["doc", "sheet", "slide", "board", "form", "database", "notebook", "spec", "workflow", "flags", "api", "timeline", "diagram", "dashboard", "design", "issue", "schedule"] as AppKind[]
                                ).map(k => {
                                    const item = DEFAULT_ROUTES[k];
                                    const matchedUnit = workspaceUnits.find(u => classifyUnitKind(u) === k);
                                    const targetUnitId = matchedUnit?.id ?? item.unitId;
                                    const targetFileName = matchedUnit?.title ?? item.fileName;
                                    const Icon =
                                        k === "doc"
                                            ? FileText
                                            : k === "sheet"
                                              ? Sheet
                                              : k === "board" || k === "workflow"
                                                ? Workflow
                                                : k === "form"
                                                  ? ClipboardList
                                                  : k === "database"
                                                    ? Database
                                                    : k === "notebook"
                                                      ? Code2
                                                      : k === "spec"
                                                        ? ClipboardCheck
                                                        : k === "flags"
                                                          ? Flag
                                                          : k === "api"
                                                            ? Globe
                                                            : k === "timeline"
                                                              ? Film
                                                              : k === "diagram"
                                                                ? Network
                                                                : k === "dashboard"
                                                                  ? BarChart3
                                                                  : k === "design"
                                                                    ? Layers
                                                                    : k === "issue"
                                                                      ? KanbanSquare
                                                                      : k === "schedule"
                                                                        ? CalendarRange
                                                                        : Presentation;
                                    const href = buildUnitHref(k, targetUnitId);
                                    return (
                                        <div key={k} className={`launcher-row ${route.kind === k ? "active" : ""}`}>
                                            <button
                                                type="button"
                                                className="launcher-item-main"
                                                onClick={() => navigateTo(k, targetUnitId)}
                                            >
                                                <span className="app-badge" style={{background: item.color}}>
                                                    <Icon size={13} />
                                                </span>
                                                <div style={{textAlign: "left"}}>
                                                    <div style={{fontWeight: 700, fontSize: 12}}>{item.label}</div>
                                                    <div style={{fontSize: 11, color: "#64748b"}}>{targetFileName}.{k}</div>
                                                </div>
                                            </button>
                                            <a
                                                href={href}
                                                target="_blank"
                                                rel="noreferrer"
                                                className="launcher-newtab"
                                                title={t("새 브라우저 탭에서 열기", "Open in new tab")}
                                                onClick={() => setLauncherOpen(false)}
                                            >
                                                <ExternalLink size={13} />
                                            </a>
                                        </div>
                                    );
                                })}
                                <div style={{borderTop: "1px solid #e2e8f0", margin: "6px 0"}} />
                                <button
                                    type="button"
                                    className="launcher-item-main"
                                    style={{width: "100%", padding: "6px 8px", borderRadius: 8}}
                                    onClick={() => {
                                        setLauncherOpen(false);
                                        setFilesOpen(true);
                                    }}
                                >
                                    <span className="app-badge" style={{background: "#27272a"}}>
                                        <FolderOpen size={12} />
                                    </span>
                                    <div style={{textAlign: "left"}}>
                                        <div style={{fontWeight: 700, fontSize: 12}}>{t("모든 파일 관리 (⌘O)", "Manage All Files (⌘O)")}</div>
                                        <div style={{fontSize: 11, color: "#64748b"}}>{t("새 파일 생성 · 이름 변경 · 삭제", "Create · Rename · Delete")}</div>
                                    </div>
                                </button>
                                {!isSelfHostedApp && (
                                    <button
                                        type="button"
                                        className="launcher-item-main"
                                        style={{width: "100%", padding: "6px 8px", borderRadius: 8}}
                                        onClick={navigateToHome}
                                    >
                                        <span className="app-badge" style={{background: "#0f172a"}}>
                                            <Sparkles size={12} />
                                        </span>
                                        <div style={{textAlign: "left"}}>
                                            <div style={{fontWeight: 700, fontSize: 12}}>BaroCSS Office {t("홈", "Home")}</div>
                                            <div style={{fontSize: 11, color: "#64748b"}}>{t("제품 소개 · SDK · MCP 가이드", "Overview · SDK · MCP Docs")}</div>
                                        </div>
                                    </button>
                                )}
                            </div>
                        </>
                    )}
                </div>

                <div className="topbar-right" style={{position: "relative", flexShrink: 0, flexWrap: "nowrap", whiteSpace: "nowrap"}}>
                    {bindingStatus.staleCount > 0 && (
                        <Button
                            variant="primary"
                            size="sm"
                            icon={<RefreshCw size={12} />}
                            onClick={handleSyncBindings}
                            title={t(
                                "Sheets 값이 변경되었습니다. 클릭해 Docs/Slides 바인딩을 즉시 동기화합니다.",
                                "Sheet values changed. Click to sync Docs/Slides bindings.",
                            )}
                        >
                            {t(`동기화 (${bindingStatus.staleCount})`, `Sync (${bindingStatus.staleCount})`)}
                        </Button>
                    )}
                    {worktrees.length > 0 && (
                        <Button
                            variant="secondary"
                            size="sm"
                            icon={<GitPullRequest size={12} />}
                            onClick={() => setReviewOpen(true)}
                            title={t("AI Worktree PR 리뷰 인박스 열기", "Open AI Worktree PR Review Inbox")}
                        >
                            PR ({worktrees.length})
                        </Button>
                    )}
                    {activeProfile.tier !== "personal" && (
                        <Button
                            variant="ghost"
                            size="sm"
                            active={agentsOpen}
                            icon={<Bot size={13} />}
                            onClick={() => setAgentsOpen(o => !o)}
                            title={t("멀티 에이전트 영역 잠금 · 핸드오프 · 선택적 롤백", "Multi-Agent Leases, Handoffs & Rollback")}
                        >
                            {t("에이전트", "Agents")}
                            {collabCount > 0 ? ` (${collabCount})` : ""}
                        </Button>
                    )}
                    {agentsOpen && (
                        <Suspense fallback={null}>
                            <MultiAgentPopover
                                workspace={runtime.ownerWs}
                                unitId={route.unitId}
                                onRunSimulation={handleRunMultiAgentDemo}
                                simRunning={simRunning}
                                onMutated={bump}
                                onClose={() => setAgentsOpen(false)}
                            />
                        </Suspense>
                    )}
                    {activeProfile.tier !== "personal" && (
                    <div style={{position: "relative", display: "inline-flex", alignItems: "center", flexShrink: 0}}>
                        <Button
                            variant="secondary"
                            size="sm"
                            active={shareOpen}
                            data-testid="topbar-share-btn"
                            onClick={() => {
                                setNameDraft(localPeer.name);
                                setShareOpen(o => !o);
                            }}
                            title={`협업자 ${unitPeers.length + 1}명 · 클릭하여 이름 설정 및 링크 공유`}
                        >
                            <span className="presence-dot" style={{background: localPeer.color, color: "#ffffff"}}>
                                {localPeer.name.slice(0, 1)}
                            </span>
                            {unitPeers.slice(0, 2).map(p => (
                                <span
                                    key={p.peerId}
                                    className="presence-dot"
                                    style={{background: p.color, color: "#ffffff", marginLeft: -4}}
                                    title={`${p.name} 접속 중`}
                                >
                                    {p.name.slice(0, 1)}
                                </span>
                            ))}
                            <span>
                                {unitPeers.length > 0
                                    ? t(`${unitPeers.length + 1}명`, `${unitPeers.length + 1} online`)
                                    : t("공유", "Share")}
                            </span>
                        </Button>
                        {shareOpen && (
                            <div
                                className="ds-popover no-print"
                                style={{right: 0, width: 288, padding: 12, whiteSpace: "normal"}}
                            >
                                <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8}}>
                                    <strong style={{fontSize: 12.5, color: "var(--ds-text)"}}>{t("실시간 협업 · 공유", "Real-Time Share")}</strong>
                                    <span style={{fontSize: 11, color: runtime.serverConnected ? "#059669" : "var(--ds-text-muted)", fontWeight: 600}}>
                                        {runtime.serverConnected ? t("SSE 서버 연동", "Live SSE Server") : t("로컬 멀티탭", "Local Multi-Tab")}
                                    </span>
                                </div>
                                {!activeProfile.policy.allowExternalShare && (
                                    <div
                                        data-testid="share-blocked-banner"
                                        style={{
                                            display: "flex",
                                            alignItems: "flex-start",
                                            gap: 6,
                                            padding: "7px 9px",
                                            marginBottom: 8,
                                            borderRadius: "var(--ds-radius-sm)",
                                            border: "1px solid var(--ds-danger-border)",
                                            background: "var(--ds-danger-bg)",
                                            color: "var(--ds-danger)",
                                            fontSize: 11.5,
                                            lineHeight: 1.4,
                                        }}
                                    >
                                        <ShieldAlert size={13} style={{flexShrink: 0, marginTop: 1}} />
                                        <span>
                                            {t(
                                                "전사 보안 정책으로 외부 공유 링크가 차단되었습니다.",
                                                "External share links are blocked by organization security policy.",
                                            )}
                                        </span>
                                    </div>
                                )}
                                <form
                                    style={{display: "flex", gap: 6, marginBottom: 10}}
                                    onSubmit={e => {
                                        e.preventDefault();
                                        if (nameDraft.trim()) {
                                            setDisplayName(nameDraft);
                                            setNotice(
                                                t(
                                                    `협업자 표시 이름을 '${nameDraft.trim()}'으로 변경했습니다.`,
                                                    `Updated display name to '${nameDraft.trim()}'.`,
                                                ),
                                            );
                                        }
                                    }}
                                >
                                    <input
                                        className="ds-input"
                                        style={{height: 28, fontSize: 12, padding: "0 8px", flex: 1, minWidth: 0}}
                                        value={nameDraft}
                                        onChange={e => setNameDraft(e.target.value)}
                                        placeholder={t("내 표시 이름...", "Your display name...")}
                                    />
                                    <Button type="submit" variant="primary" size="sm">
                                        {t("저장", "Save")}
                                    </Button>
                                </form>
                                <div style={{display: "flex", flexDirection: "column", gap: 5, marginBottom: 10}}>
                                    <div style={{fontSize: 11, fontWeight: 600, color: "var(--ds-text-muted)"}}>
                                        {t(`현재 접속 (${unitPeers.length + 1}명)`, `Active now (${unitPeers.length + 1})`)}
                                    </div>
                                    <div style={{display: "flex", alignItems: "center", gap: 7, fontSize: 12, color: "var(--ds-text)"}}>
                                        <span className="presence-dot" style={{background: localPeer.color, color: "#ffffff", width: 20, height: 20, fontSize: 10}}>
                                            {localPeer.name.slice(0, 1)}
                                        </span>
                                        <span style={{fontWeight: 600}}>{localPeer.name} ({t("나", "You")})</span>
                                    </div>
                                    {unitPeers.map(p => (
                                        <div key={p.peerId} style={{display: "flex", alignItems: "center", gap: 7, fontSize: 12, color: "var(--ds-text)"}}>
                                            <span className="presence-dot" style={{background: p.color, color: "#ffffff", width: 20, height: 20, fontSize: 10}}>
                                                {p.name.slice(0, 1)}
                                            </span>
                                            <span>{p.name}</span>
                                            {p.cell?.ref && (
                                                <span style={{marginLeft: "auto", fontSize: 10.5, color: "var(--ds-text-muted)", fontFamily: "monospace"}}>
                                                    {p.cell.ref}
                                                </span>
                                            )}
                                        </div>
                                    ))}
                                </div>
                                <div style={{display: "flex", gap: 6, borderTop: "1px solid var(--ds-border-subtle)", paddingTop: 8}}>
                                    <Button
                                        variant="secondary"
                                        size="xs"
                                        style={{flex: 1}}
                                        disabled={!activeProfile.policy.allowExternalShare}
                                        data-testid="share-copy-link-btn"
                                        onClick={() => {
                                            if (!activeProfile.policy.allowExternalShare) return;
                                            void navigator.clipboard?.writeText(window.location.href);
                                            setNotice(t("현재 문서 공유 링크를 복사했습니다.", "Copied shareable link."));
                                            setShareOpen(false);
                                        }}
                                    >
                                        {t("링크 복사", "Copy Link")}
                                    </Button>
                                    <Button
                                        variant="primary"
                                        size="xs"
                                        style={{flex: 1}}
                                        onClick={() => {
                                            window.open(window.location.href, "_blank", "noopener");
                                            setShareOpen(false);
                                        }}
                                    >
                                        {t("새 탭 동시 편집", "Open Side Tab")}
                                    </Button>
                                </div>
                            </div>
                        )}
                    </div>
                    )}
                    <Button
                        variant="secondary"
                        size="sm"
                        icon={<Command size={12} />}
                        onClick={() => {
                            setCmdkOpen(true);
                            setCmdkQuery("");
                            setCmdkIdx(0);
                            setTimeout(() => cmdkInputRef.current?.focus(), 0);
                        }}
                        title="빠른 명령 팔레트 열기 (⌘K)"
                    >
                        K
                    </Button>
                    <DropdownMenu
                        align="right"
                        width={248}
                        menuTestId="topbar-more-popover"
                        trigger={({open, toggle}) => (
                            <IconButton
                                bordered
                                active={open}
                                dot={
                                    activeLint && activeLint.errorCount > 0
                                        ? "danger"
                                        : activeLint && activeLint.warningCount > 0
                                          ? "warn"
                                          : false
                                }
                                aria-label={t("워크스페이스 메뉴", "Workspace menu")}
                                title={t("워크스페이스 메뉴", "Workspace menu")}
                                data-testid="topbar-more-menu"
                                onClick={toggle}
                            >
                                <MoreHorizontal size={15} />
                            </IconButton>
                        )}
                        items={moreMenuItems}
                    />
                    {activeLint && lintOpen && (
                        <div className="ds-popover no-print" style={{right: 0, width: 320, padding: 12}}>
                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8}}>
                                <span className="popover-label" style={{marginBottom: 0}}>Office Harness Lint 진단</span>
                                <IconButton size="xs" aria-label={t("닫기", "Close")} onClick={() => setLintOpen(false)}>
                                    <X size={13} />
                                </IconButton>
                            </div>
                            {activeLint.issues.length === 0 ? (
                                <div style={{fontSize: 12, color: "#059669", padding: "8px 0"}}>
                                    ✓ 구조·수식·레이아웃 오류가 없습니다.
                                </div>
                            ) : (
                                <div style={{display: "flex", flexDirection: "column", gap: 6, maxHeight: 220, overflowY: "auto"}}>
                                    {activeLint.issues.map((iss, i) => (
                                        <div key={i} className={`lint-issue-row ${iss.severity}`}>
                                            <div style={{fontWeight: 700, fontSize: 11}}>{iss.code} · {iss.location}</div>
                                            <div style={{fontSize: 11, color: "#334155"}}>{iss.message}</div>
                                        </div>
                                    ))}
                                </div>
                            )}
                            {route.kind === "slide" && activeLint.issues.some(i => i.autoFixable) && (
                                <Button
                                    variant="primary"
                                    size="sm"
                                    icon={<Wand2 size={12} />}
                                    style={{width: "100%", marginTop: 8}}
                                    onClick={handleAutoFixLint}
                                >
                                    레이아웃 자동 수정 (Auto-Fix)
                                </Button>
                            )}
                        </div>
                    )}
                </div>
            </header>

            {/* Guest -> Cloud Claim & Migrate Banner (appears after signing in from a local/guest session) */}
            {pendingGuestClaim && serverAuthState.authenticated && (
                <div
                    data-testid="guest-claim-banner"
                    className="no-print"
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 12,
                        padding: "8px 16px",
                        background: "var(--ds-bg-subtle)",
                        borderBottom: "1px solid var(--ds-border)",
                        fontSize: 12.5,
                        color: "var(--ds-text)",
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 8, minWidth: 0}}>
                        <Sparkles size={14} style={{flexShrink: 0}} />
                        <span>
                            {t(
                                `로컬 게스트 작업물 ${pendingGuestClaim.unitCount}개를 '${activeProfile.name}' 클라우드 워크스페이스로 가져올까요?`,
                                `Import ${pendingGuestClaim.unitCount} local guest item(s) into '${activeProfile.name}'?`,
                            )}
                        </span>
                    </div>
                    <div style={{display: "flex", alignItems: "center", gap: 6, flexShrink: 0}}>
                        <Button
                            variant="primary"
                            size="xs"
                            disabled={guestClaimBusy}
                            data-testid="guest-claim-import-btn"
                            onClick={async () => {
                                if (!pendingGuestClaim || guestClaimBusy) return;
                                setGuestClaimBusy(true);
                                try {
                                    const result = await claimGuestSnapshotToWorkspace(activeProfile.id, pendingGuestClaim, "rename");
                                    if (result.ok) {
                                        setPendingGuestClaim(null);
                                        setNotice(
                                            t(
                                                `게스트 작업물 ${result.importedCount}건을 클라우드 워크스페이스로 가져왔습니다.`,
                                                `Imported ${result.importedCount} guest item(s) into your cloud workspace.`,
                                            ),
                                        );
                                        bump();
                                    } else {
                                        setNotice(
                                            t(
                                                `가져오기 실패: ${result.error || "알 수 없는 오류"}`,
                                                `Import failed: ${result.error || "Unknown error"}`,
                                            ),
                                        );
                                    }
                                } finally {
                                    setGuestClaimBusy(false);
                                }
                            }}
                        >
                            {guestClaimBusy
                                ? t("가져오는 중...", "Importing...")
                                : t("내 워크스페이스로 가져오기", "Import to Workspace")}
                        </Button>
                        <Button
                            variant="ghost"
                            size="xs"
                            disabled={guestClaimBusy}
                            data-testid="guest-claim-dismiss-btn"
                            onClick={() => setPendingGuestClaim(null)}
                        >
                            {t("나중에", "Dismiss")}
                        </Button>
                    </div>
                </div>
            )}

            {/* AI Worktree PR Review Banner (appears automatically when an AI/MCP agent submits an isolated draft) */}
            {worktrees.length > 0 && (
                <div className="worktree-pr-stack no-print">
                    {worktrees.map(wt => (
                        <div key={wt.worktreeId} className="worktree-pr-banner">
                            <div className="worktree-pr-head">
                                <div className="worktree-pr-title">
                                    <GitBranch size={15} color="#4f46e5" />
                                    <Sparkles size={14} color="#7c3aed" />
                                    <strong>AI Worktree 초안: {wt.title}</strong>
                                    <span className="wt-meta-chip">{wt.author}</span>
                                    <span className={`wt-lint-chip ${wt.lint.ok ? "ok" : "err"}`}>
                                        {wt.lint.ok ? "✓ Lint 통과" : `⚠ Lint 오류 ${wt.lint.totalErrors}건`}
                                    </span>
                                </div>
                                <div className="worktree-pr-actions">
                                    <button
                                        type="button"
                                        className="btn-xs"
                                        style={{display: "inline-flex", alignItems: "center", gap: 4}}
                                        onClick={() => setReviewOpen(true)}
                                    >
                                        <GitBranch size={12} /> 상세 Diff
                                    </button>
                                    <button
                                        type="button"
                                        className="btn-xs btn-reject"
                                        style={{display: "inline-flex", alignItems: "center", gap: 4}}
                                        onClick={() => void handleDiscardWorktree(wt.worktreeId)}
                                    >
                                        <X size={12} /> 거절
                                    </button>
                                    <button
                                        type="button"
                                        className="btn-xs btn-accept"
                                        style={{display: "inline-flex", alignItems: "center", gap: 4}}
                                        onClick={() => void handleMergeWorktree(wt.worktreeId)}
                                    >
                                        <Check size={12} /> 머지 및 반영
                                    </button>
                                </div>
                            </div>
                            {wt.unitDiffs.length > 0 && (
                                <div className="worktree-pr-diffs">
                                    {wt.unitDiffs.map(ud => (
                                        <div key={ud.unitId} className="wt-diff-group">
                                            <span className="wt-diff-unit">{ud.unitId} ({ud.summary})</span>
                                            <span className="wt-diff-preview">{ud.details.slice(0, 2).join("  |  ")}</span>
                                        </div>
                                    ))}
                                </div>
                            )}
                        </div>
                    ))}
                </div>
            )}

            {typeof window !== "undefined" && new URLSearchParams(window.location.search).get("access") === "view" && (
                <div
                    className="no-print"
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        padding: "6px 16px",
                        background: "#fafafa",
                        borderBottom: "1px solid #e4e4e7",
                        fontSize: 12,
                        color: "#3f3f46",
                    }}
                >
                    <span>
                        🔒 읽기 전용 공유 모드 (<code>?access=view</code>) — 보기·복사만 가능합니다.
                    </span>
                    <button
                        type="button"
                        className="btn-xs"
                        onClick={() => {
                            const next = new URL(window.location.href);
                            next.searchParams.delete("access");
                            window.history.replaceState({}, "", next.toString());
                            bump();
                        }}
                    >
                        편집 모드로 전환
                    </button>
                </div>
            )}

            <div
                className="office-stage"
                style={
                    typeof window !== "undefined" && new URLSearchParams(window.location.search).get("access") === "view"
                        ? {flex: 1, minHeight: 0, display: "flex", flexDirection: "column", pointerEvents: "none", userSelect: "text"}
                        : {flex: 1, minHeight: 0, display: "flex", flexDirection: "column"}
                }
            >
            <Suspense fallback={<div className="stage-loading">에디터 모듈을 불러오는 중...</div>}>
            {workspaceHomeOpen ? (
                <WorkspaceHomeView
                    profile={activeProfile}
                    multiWorkspaceEnabled={multiWorkspaceEnabled}
                    units={workspaceUnits}
                    projects={runtime.ownerWs.listProjects()}
                    classifyUnit={classifyUnitKind}
                    onOpenUnit={(k, id) => {
                        setWorkspaceHomeOpen(false);
                        navigateTo(k, id);
                    }}
                    onCreateUnit={createDefaultUnitByKind}
                    onRenameUnit={handleRenameWorkspaceFile}
                    onDuplicateUnit={unitId => {
                        const meta = runtime.ownerWs.getUnitMeta(unitId);
                        if (meta) handleDuplicateWorkspaceFile(classifyUnitKind(meta), unitId, false);
                    }}
                    onDeleteUnit={handleDeleteWorkspaceFile}
                    onOpenSettings={multiWorkspaceEnabled ? () => setWsSettingsOpen(true) : undefined}
                />
            ) : route.kind === "workflow" && activeUnit instanceof DocUnit ? (
                <WorkflowStage
                    key={`${activeWorkspaceId}-workflow-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "flags" && activeUnit instanceof DocUnit ? (
                <FlagsStage
                    key={`${activeWorkspaceId}-flags-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "api" && activeUnit instanceof DocUnit ? (
                <ApiSpecStage
                    key={`${activeWorkspaceId}-api-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "timeline" && activeUnit instanceof DocUnit ? (
                <TimelineStage
                    key={`${activeWorkspaceId}-timeline-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "diagram" && activeUnit instanceof DocUnit ? (
                <DiagramStage
                    key={`${activeWorkspaceId}-diagram-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "dashboard" && activeUnit instanceof DocUnit ? (
                <DashboardStage
                    key={`${activeWorkspaceId}-dashboard-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "design" && activeUnit instanceof DocUnit ? (
                <DesignStage
                    key={`${activeWorkspaceId}-design-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "issue" && activeUnit instanceof DocUnit ? (
                <IssueTrackerStage
                    key={`${activeWorkspaceId}-issue-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "schedule" && activeUnit instanceof DocUnit ? (
                <ScheduleStage
                    key={`${activeWorkspaceId}-schedule-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "spec" && activeUnit instanceof DocUnit ? (
                <SpecStage
                    key={`${activeWorkspaceId}-spec-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    serverConnected={runtime.serverConnected}
                    onOpenUnit={(k, id) => navigateTo(k, id)}
                    onMutated={bump}
                />
            ) : route.kind === "database" && activeUnit instanceof DocUnit ? (
                <DatabaseStage
                    key={`${activeWorkspaceId}-db-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "notebook" && activeUnit instanceof DocUnit ? (
                <NotebookStage
                    key={`${activeWorkspaceId}-nb-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onMutated={bump}
                />
            ) : route.kind === "form" && activeUnit instanceof DocUnit ? (
                <FormStage
                    key={`${activeWorkspaceId}-form-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    workspace={runtime.ownerWs}
                    unit={activeUnit}
                    onOpenSheet={sheetId => navigateTo("sheet", sheetId)}
                    onOpenDatabase={dbId => navigateTo("database", dbId)}
                    onMutated={bump}
                />
            ) : route.kind === "board" && activeUnit instanceof DocUnit ? (
                <BoardStage
                    key={`${activeWorkspaceId}-board-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    unit={activeUnit}
                    look={look}
                    onBoardMutated={bump}
                />
            ) : route.kind === "slide" && activeUnit instanceof DocUnit ? (
                <div style={{flex: 1, minHeight: 0, display: "flex", flexDirection: "column"}}>
                    <LiveDomainEmbedTray
                        workspace={runtime.ownerWs}
                        hostUnitId={route.unitId}
                        hostKind="slide"
                        onOpenUnit={(k, id) => navigateTo(k as AppKind, id)}
                        onMutated={bump}
                    />
                    <SlideStage
                        key={`${activeWorkspaceId}-slide-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                        unit={activeUnit}
                        workspace={runtime.ownerWs}
                        look={look}
                        onSyncBindings={handleSyncBindings}
                        onGenerateFromDoc={handleGenerateDeckFromDoc}
                    />
                </div>
            ) : route.kind === "sheet" && activeUnit instanceof SheetUnit ? (
                <SheetStage
                    key={`${activeWorkspaceId}-sheet-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                    unit={activeUnit}
                    workspace={runtime.ownerWs}
                    onSelectSheet={sheetId => navigateTo("sheet", sheetId)}
                    look={look}
                    serverConnected={runtime.serverConnected}
                    workspaceId={useTenantApiPath ? activeWorkspaceId : undefined}
                    activeLeases={createOffice(runtime.ownerWs).collab.listLeases(route.unitId)}
                    pendingProposals={pendingProposals}
                    version={tick}
                    onApproveProposal={handleApprove}
                    onRejectProposal={handleReject}
                    onSheetMutated={bump}
                />
            ) : activeUnit instanceof DocUnit ? (
                <div style={{flex: 1, minHeight: 0, display: "flex", flexDirection: "column"}}>
                    <LiveDomainEmbedTray
                        workspace={runtime.ownerWs}
                        hostUnitId={route.unitId}
                        hostKind="doc"
                        onOpenUnit={(k, id) => navigateTo(k as AppKind, id)}
                        onMutated={bump}
                    />
                    <DocStage
                        key={`${activeWorkspaceId}-doc-${route.unitId}-${runtime.serverConnected ? "live" : "mem"}`}
                        unit={activeUnit}
                        workspace={runtime.ownerWs}
                        look={look}
                        title={activeMeta?.title ?? DEFAULT_ROUTES.doc.fileName}
                        pendingProposals={pendingProposals}
                        staleBindingCount={bindingStatus.staleCount}
                        wikiGraph={wikiGraph}
                        initialLeftTab={route.unitId.startsWith("doc-wiki") ? "wiki" : "outline"}
                        onCreateWikiPage={handleCreateWikiPage}
                        onSyncBindings={handleSyncBindings}
                        onInspectBinding={handleInspectBinding}
                        onJumpToUnit={navigateTo}
                        onApproveProposal={handleApprove}
                        onRejectProposal={handleReject}
                    />
                </div>
            ) : null}
            </Suspense>
            </div>
            </div>

            {/* Universal ⌘K Command Palette */}
            {cmdkOpen && (
                <div className="cmdk-backdrop no-print" onClick={() => setCmdkOpen(false)}>
                    <div
                        className="cmdk-modal"
                        role="dialog"
                        aria-label="빠른 명령 팔레트"
                        onClick={e => e.stopPropagation()}
                        style={{
                            background: "var(--ds-bg-surface)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: "var(--ds-radius-lg)",
                            boxShadow: "var(--ds-shadow-modal)",
                            color: "var(--ds-text)",
                        }}
                    >
                        <div
                            className="cmdk-input-row"
                            style={{
                                borderBottom: "1px solid var(--ds-border)",
                                background: "var(--ds-bg-surface)",
                            }}
                        >
                            <Search size={15} style={{color: "var(--ds-text-muted)", flexShrink: 0}} />
                            <input
                                ref={cmdkInputRef}
                                className="cmdk-input"
                                style={{color: "var(--ds-text)", background: "transparent"}}
                                value={cmdkQuery}
                                onChange={e => {
                                    setCmdkQuery(e.target.value);
                                    setCmdkIdx(0);
                                }}
                                onKeyDown={e => {
                                    if (e.key === "ArrowDown" && paletteActions.length > 0) {
                                        e.preventDefault();
                                        setCmdkIdx(i => (i + 1) % paletteActions.length);
                                    } else if (e.key === "ArrowUp" && paletteActions.length > 0) {
                                        e.preventDefault();
                                        setCmdkIdx(i => (i - 1 + paletteActions.length) % paletteActions.length);
                                    } else if (e.key === "Enter" && paletteActions.length > 0) {
                                        e.preventDefault();
                                        const chosen = paletteActions[cmdkIdx % paletteActions.length];
                                        setCmdkOpen(false);
                                        chosen.run();
                                    } else if (e.key === "Escape") {
                                        setCmdkOpen(false);
                                    }
                                }}
                                placeholder="파일 전환, 테마·룩 변경, 시트 바인딩 동기화, Lint, SVG 프리뷰..."
                            />
                            <kbd
                                className="cmdk-kbd"
                                style={{
                                    color: "var(--ds-text-muted)",
                                    background: "var(--ds-bg-subtle)",
                                    border: "1px solid var(--ds-border)",
                                    borderRadius: "var(--ds-radius-xs)",
                                }}
                            >
                                ESC
                            </kbd>
                        </div>
                        <div className="cmdk-list" role="listbox" style={{background: "var(--ds-bg-surface)"}}>
                            {paletteActions.length === 0 ? (
                                <div className="cmdk-empty" style={{color: "var(--ds-text-muted)"}}>
                                    일치하는 명령이 없습니다.
                                </div>
                            ) : (
                                paletteActions.map((item, idx) => {
                                    const isActive = idx === cmdkIdx % paletteActions.length;
                                    return (
                                        <button
                                            key={item.id}
                                            type="button"
                                            role="option"
                                            aria-selected={isActive}
                                            className={`cmdk-item ${isActive ? "active" : ""}`}
                                            style={{
                                                background: isActive ? "var(--ds-bg-subtle)" : "transparent",
                                                color: "var(--ds-text)",
                                                borderRadius: "var(--ds-radius-sm)",
                                            }}
                                            onMouseEnter={() => setCmdkIdx(idx)}
                                            onClick={() => {
                                                setCmdkOpen(false);
                                                item.run();
                                            }}
                                        >
                                            <span className="cmdk-item-label" style={{color: "var(--ds-text)"}}>
                                                {item.label}
                                            </span>
                                            <span className="cmdk-item-hint" style={{color: "var(--ds-text-muted)"}}>
                                                {item.hint}
                                            </span>
                                        </button>
                                    );
                                })
                            )}
                        </div>
                    </div>
                </div>
            )}

            {/* Headless Visual Feedback SVG Preview Modal (Same SVG produced by MCP/CLI office_render_preview) */}
            {previewOpen && activePreview && (
                <div className="svg-preview-backdrop" onClick={() => setPreviewOpen(false)}>
                    <div className="svg-preview-modal" onClick={e => e.stopPropagation()}>
                        <div className="svg-preview-header">
                            <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                <Eye size={16} color="#4f46e5" />
                                <strong>AI Visual Feedback — Headless SVG 스냅샷</strong>
                                <span className="wt-meta-chip">{activePreview.width}×{activePreview.height}</span>
                                <span className={`wt-lint-chip ${activePreview.lint.ok ? "ok" : "err"}`}>
                                    {activePreview.lint.ok ? "✓ Lint OK" : `⚠ ${activePreview.lint.issues.length}건`}
                                </span>
                            </div>
                            <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                {route.kind === "slide" && Number(activePreview.metadata.slideCount ?? 0) > 1 && (
                                    <select
                                        className="ribbon-select"
                                        value={previewSlideIdx}
                                        onChange={e => setPreviewSlideIdx(Number(e.target.value))}
                                    >
                                        {Array.from({length: Number(activePreview.metadata.slideCount ?? 1)}, (_, i) => (
                                            <option key={i} value={i}>슬라이드 {i + 1}</option>
                                        ))}
                                    </select>
                                )}
                                <label style={{display: "inline-flex", alignItems: "center", gap: 4, fontSize: 12, cursor: "pointer"}}>
                                    <input
                                        type="checkbox"
                                        checked={previewLintOverlay}
                                        onChange={e => setPreviewLintOverlay(e.target.checked)}
                                    />
                                    <span>Lint 오버레이</span>
                                </label>
                                <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={handleDownloadPreviewSvg}>
                                    <Download size={12} /> SVG 저장
                                </button>
                                <button type="button" className="tool-btn" onClick={() => setPreviewOpen(false)}>
                                    <X size={15} />
                                </button>
                            </div>
                        </div>
                        <div className="svg-preview-canvas">
                            <img
                                src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(activePreview.svg)}`}
                                alt={`${route.unitId} headless visual preview`}
                            />
                        </div>
                        <div className="svg-preview-footer">
                            <span>MCP Tool: <code>office_render_preview</code></span>
                            <span>CLI: <code>cli.js preview {route.unitId} --lint-overlay --out preview.svg</code></span>
                            {runtime.serverConnected && (
                                <a
                                    href={`${apiPrefix}/preview/${encodeURIComponent(route.unitId)}.svg?lintOverlay=${previewLintOverlay ? "1" : "0"}${route.kind === "slide" ? `&slideIndex=${previewSlideIdx}` : ""}`}
                                    target="_blank"
                                    rel="noreferrer"
                                    style={{color: "#4f46e5", fontWeight: 600, textDecoration: "none"}}
                                >
                                    {apiPrefix}/preview/{route.unitId}.svg ↗
                                </a>
                            )}
                        </div>
                    </div>
                </div>
            )}
            {reviewOpen && (
                <Suspense fallback={null}>
                    <WorktreeReviewModal
                        worktrees={worktrees}
                        onMerge={(wtId, force) => void handleMergeWorktree(wtId, force)}
                        onDiscard={wtId => void handleDiscardWorktree(wtId)}
                        onRefresh={() => {
                            if (!runtime.serverConnected) return;
                            fetch(`${apiPrefix}/worktrees`, {credentials: "include"})
                                .then(r => (r.ok ? r.json() : null))
                                .then(d => {
                                    if (d && Array.isArray(d.worktrees)) setWorktrees(d.worktrees);
                                })
                                .catch(() => {});
                        }}
                        onClose={() => setReviewOpen(false)}
                    />
                </Suspense>
            )}
            {filesOpen && (
                <Suspense fallback={null}>
                    <WorkspaceFilesModal
                        workspace={runtime.ownerWs}
                        units={workspaceUnits}
                        activeUnitId={route.unitId}
                        classifyUnit={classifyUnitKind}
                        hrefForUnit={(k, id) => buildUnitHref(k, id)}
                        onOpenUnit={(k, id) => navigateTo(k, id)}
                        onCreateUnit={handleCreateWorkspaceFile}
                        onRenameUnit={handleRenameWorkspaceFile}
                        onDuplicateUnit={handleDuplicateWorkspaceFile}
                        onDeleteUnit={handleDeleteWorkspaceFile}
                        onWorkspaceRestored={msg => {
                            bump();
                            setNotice(msg);
                        }}
                        profile={multiWorkspaceEnabled ? activeProfile : null}
                        onChangeUnitTeamspace={multiWorkspaceEnabled ? handleChangeUnitTeamspace : undefined}
                        onChangeUnitClassification={multiWorkspaceEnabled ? handleChangeUnitClassification : undefined}
                        onClose={() => setFilesOpen(false)}
                    />
                </Suspense>
            )}
            {wsCreateOpen && (
                <Suspense fallback={null}>
                    <WorkspaceCreateModal
                        onCreate={handleCreateWorkspace}
                        onClose={() => setWsCreateOpen(false)}
                    />
                </Suspense>
            )}
            {wsSettingsOpen && (
                <Suspense fallback={null}>
                    <WorkspaceSettingsModal
                        profile={activeProfile}
                        unitCount={workspaceUnits.length}
                        auditLogs={serverAuditLogs ?? runtime.ownerWs.listAuditLogs(200)}
                        serverConnected={liveBackendConnected}
                        onUpdateProfile={handleUpdateWorkspaceProfile}
                        onDeleteWorkspace={handleDeleteWorkspace}
                        canDelete={profiles.length > 1}
                        onClose={() => setWsSettingsOpen(false)}
                    />
                </Suspense>
            )}
            {showAuthModal && (
                <Suspense fallback={null}>
                    <AuthModal
                        setupRequired={serverAuthState.setupRequired}
                        allowSignup={serverAuthState.allowSignup}
                        inviteToken={pendingInviteToken}
                        canDismiss={!authGateEnforced}
                        onAuthenticated={handleAuthenticated}
                        onClose={() => {
                            setAuthModalOpen(false);
                            if (pendingInviteToken) {
                                setPendingInviteToken(null);
                                clearInviteParamFromUrl();
                            }
                        }}
                    />
                </Suspense>
            )}
            {(() => {
                const activeUnitLeases = createOffice(runtime.ownerWs).collab.listLeases(route.unitId);
                if (activeUnitLeases.length === 0) return null;
                return (
                    <div className="ma-live-lease-bar no-print" role="status">
                        {activeUnitLeases.map(l => (
                            <span key={l.leaseId} className="ma-live-lease-pill">
                                <span className="ma-actor-dot" style={{background: l.color}} />
                                <strong>{l.actor}</strong>
                                <code>{l.scope}</code>
                                <span>{l.intent}</span>
                            </span>
                        ))}
                    </div>
                );
            })()}
            {notice && (
                <div
                    role="status"
                    aria-live="polite"
                    className="no-print"
                    style={{
                        position: "fixed",
                        bottom: 44,
                        right: 16,
                        zIndex: 9400,
                        maxWidth: 360,
                        padding: "8px 12px",
                        borderRadius: "var(--ds-radius-md)",
                        background: "var(--ds-primary)",
                        color: "var(--ds-primary-fg)",
                        fontSize: 12,
                        fontWeight: 500,
                        boxShadow: "var(--ds-shadow-popover)",
                        whiteSpace: "nowrap",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        pointerEvents: "none",
                    }}
                >
                    {notice}
                </div>
            )}
        </div>
    );
}
