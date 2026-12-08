import type {OfficeUnitMeta} from "@barocss/office-schemas";

export type AppKind =
    | "doc"
    | "sheet"
    | "slide"
    | "board"
    | "form"
    | "database"
    | "notebook"
    | "spec"
    | "workflow"
    | "flags"
    | "api"
    | "timeline"
    | "diagram"
    | "dashboard"
    | "design"
    | "issue"
    | "schedule";

export type SitePageMode = "landing" | "docs" | "showcase" | "changelog" | "playground" | "share" | "editor";
export type OfficeLook = "space" | "classic";
export type OfficeTheme = "light" | "dark";

export interface RouteState {
    kind: AppKind;
    unitId: string;
}

export const BASE_PATH = (
    ((import.meta as unknown as {env?: {BASE_URL?: string}}).env?.BASE_URL ?? "/")
).replace(/\/+$/, "");

export function stripBase(pathname: string): string {
    if (BASE_PATH && pathname.startsWith(BASE_PATH)) {
        const rest = pathname.slice(BASE_PATH.length);
        return rest.startsWith("/") ? rest : `/${rest}`;
    }
    return pathname || "/";
}

export function withBase(path: string): string {
    const clean = path.startsWith("/") ? path : `/${path}`;
    return BASE_PATH ? `${BASE_PATH}${clean}` : clean;
}

export function isLandingPath(pathname: string): boolean {
    const p = stripBase(pathname);
    return p === "/" || p === "" || p === "/index.html";
}

export function parseDocsSlug(pathname: string): string | null {
    const p = stripBase(pathname);
    if (p === "/docs" || p === "/docs/") return "getting-started";
    if (p.startsWith("/docs/")) {
        const slug = p.slice("/docs/".length).replace(/\/+$/, "");
        return slug || "getting-started";
    }
    return null;
}

export function parseShareToken(pathname: string): string | null {
    const p = stripBase(pathname);
    const match = /^\/share\/([^/]+)\/?$/.exec(p);
    if (!match || !match[1]) return null;
    try {
        return decodeURIComponent(match[1]);
    } catch {
        return match[1];
    }
}

export const IS_APP_BUILD =
    (import.meta as unknown as {env?: {VITE_APP_MODE?: string}}).env?.VITE_APP_MODE === "app";

export function parseSitePageMode(pathname: string): {mode: SitePageMode; docsSlug: string; shareToken: string | null} {
    const p = stripBase(pathname);
    const shareToken = parseShareToken(pathname);
    if (shareToken) {
        return {mode: "share", docsSlug: "getting-started", shareToken};
    }
    if (IS_APP_BUILD) {
        const ds = parseDocsSlug(pathname);
        if (ds !== null) return {mode: "docs", docsSlug: ds, shareToken: null};
        return {mode: "editor", docsSlug: "getting-started", shareToken: null};
    }
    if (p === "/" || p === "" || p === "/index.html") return {mode: "landing", docsSlug: "getting-started", shareToken: null};
    const ds = parseDocsSlug(pathname);
    if (ds !== null) return {mode: "docs", docsSlug: ds, shareToken: null};
    if (p === "/showcase" || p === "/showcase/") return {mode: "showcase", docsSlug: "getting-started", shareToken: null};
    if (p === "/changelog" || p === "/changelog/") return {mode: "changelog", docsSlug: "getting-started", shareToken: null};
    if (p === "/playground" || p === "/playground/") return {mode: "playground", docsSlug: "getting-started", shareToken: null};
    return {mode: "editor", docsSlug: "getting-started", shareToken: null};
}

export function parseInitialLook(): OfficeLook {
    const param = new URLSearchParams(window.location.search).get("look");
    if (param === "space" || param === "classic") return param;
    const saved = window.localStorage.getItem("doc-office-look");
    if (saved === "space" || saved === "classic") return saved;
    return "space";
}

export function parseInitialTheme(): OfficeTheme {
    try {
        const saved = window.localStorage.getItem("doc-office-theme");
        if (saved === "light" || saved === "dark") return saved;
    } catch {
        // Ignore storage errors
    }
    return "light";
}

export const DEFAULT_ROUTES: Record<AppKind, {unitId: string; label: string; fileName: string; color: string}> = {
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

export function unitKindForApp(
    kind: AppKind,
):
    | "doc"
    | "sheet"
    | "slide"
    | "form"
    | "database"
    | "notebook"
    | "spec"
    | "workflow"
    | "flags"
    | "api"
    | "timeline"
    | "diagram"
    | "dashboard"
    | "design"
    | "issue"
    | "schedule" {
    if (kind === "board") return "slide";
    return kind;
}

export function classifyUnitKind(meta: OfficeUnitMeta): AppKind {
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

export function parseRoute(pathname: string): RouteState {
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

export function parseExplicitUnitId(pathname: string): string | null {
    const clean = stripBase(pathname.split(/[?#]/)[0]);
    const m = /^\/(doc|sheet|slide|board|form|database|db|notebook|nb|spec|specs|workflow|wf|flags|api|timeline|tl|diagram|diag|dashboard|dash|design|des|issue|iss|schedule|sch)\/([^/]+)/.exec(clean);
    return m && m[2] ? decodeURIComponent(m[2]) : null;
}

export const SIDEBAR_STORAGE_KEY = "barocss-office-sidebar-open";

export function isWorkspaceHomePath(pathname: string): boolean {
    const clean = stripBase(pathname.split(/[?#]/)[0]).replace(/\/+$/, "");
    return clean === "/workspace" || clean.endsWith("/workspace");
}
