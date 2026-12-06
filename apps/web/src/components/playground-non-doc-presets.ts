import {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";
import type {WorkspaceLintReport} from "@barocss/office-sdk";

export type NonDocPresetId =
    | "non-doc-workflow"
    | "non-doc-flags"
    | "non-doc-api"
    | "non-doc-timeline"
    | "non-doc-diagram"
    | "non-doc-dashboard"
    | "non-doc-design"
    | "non-doc-issue"
    | "non-doc-schedule";

export type NonDocEditorKind =
    | "workflow"
    | "flags"
    | "api"
    | "timeline"
    | "diagram"
    | "dashboard"
    | "design"
    | "issue"
    | "schedule";

export interface NonDocPresetDef {
    id: NonDocPresetId;
    labelKo: string;
    labelEn: string;
    editorKind: NonDocEditorKind;
    exportFormat: string;
    paramLabelKo: string;
    paramLabelEn: string;
    paramMin: number;
    paramMax: number;
    paramStep: number;
    paramDefault: number;
    formatParam: (v: number) => string;
    code: (param: number) => string;
}

export const NON_DOC_PRESETS: NonDocPresetDef[] = [
    {
        id: "non-doc-workflow",
        labelKo: "Workflow DAG & YAML",
        labelEn: "Workflow DAG & YAML",
        editorKind: "workflow",
        exportFormat: "YAML",
        paramLabelKo: "카나리 비율 (%)",
        paramLabelEn: "Canary Rollout (%)",
        paramMin: 10,
        paramMax: 100,
        paramStep: 10,
        paramDefault: 20,
        formatParam: v => `${v}%`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "wf-demo", kind: "workflow", title: "Canary Deploy Pipeline" });
const office = createOffice(ws);
const wf = office.workflow("wf-demo");

wf.setHeader({ title: "Production Canary Deploy", triggerMode: "webhook" });
const t1 = wf.addNode({ id: "push", type: "trigger", label: "Git Push (main)", x: 40, y: 100 });
const a1 = wf.addNode({ id: "test", type: "action", label: "Vitest + Playwright E2E", x: 260, y: 100 });
const c1 = wf.addNode({ id: "gate", type: "condition", label: "Error Rate < 0.5%", x: 480, y: 100 });
const d1 = wf.addNode({ id: "rollout", type: "deploy", label: "Canary ${v}% Rollout", x: 700, y: 100 });
wf.connect({ fromNodeId: t1.id, toNodeId: a1.id });
wf.connect({ fromNodeId: a1.id, toNodeId: c1.id });
wf.connect({ fromNodeId: c1.id, toNodeId: d1.id, conditionLabel: "on_pass" });

const yaml = wf.exportPipelineYaml();
office.renderPreview("wf-demo");`,
    },
    {
        id: "non-doc-flags",
        labelKo: "Feature Flags 평가",
        labelEn: "Feature Flags Eval",
        editorKind: "flags",
        exportFormat: "JSON",
        paramLabelKo: "롤아웃 비율 (%)",
        paramLabelEn: "Rollout (%)",
        paramMin: 0,
        paramMax: 100,
        paramStep: 10,
        paramDefault: 40,
        formatParam: v => `${v}%`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "flags-demo", kind: "flags", title: "Release Feature Flags" });
const office = createOffice(ws);
const fl = office.flags("flags-demo");

fl.upsertFlag({ key: "ai.search.v2", description: "Hybrid AI Search v2", enabled: true, rolloutPct: ${v}, owner: "@search" });
fl.upsertFlag({ key: "sync.crdt.edge", description: "Edge CRDT Replication", enabled: true, rolloutPct: 100, owner: "@platform" });
fl.upsertFlag({ key: "billing.alerts", description: "Usage Threshold Alerts", enabled: false, rolloutPct: 0, owner: "@growth" });

const evals = ["usr-1", "usr-2", "usr-3", "usr-4", "usr-5"].map(userId => ({
  userId,
  ...fl.evaluate("ai.search.v2", { userId }),
}));
office.renderPreview("flags-demo");`,
    },
    {
        id: "non-doc-api",
        labelKo: "API Spec (OpenAPI 3.1)",
        labelEn: "API Spec (OpenAPI 3.1)",
        editorKind: "api",
        exportFormat: "OpenAPI 3.1",
        paramLabelKo: "엔드포인트 수",
        paramLabelEn: "Endpoints",
        paramMin: 2,
        paramMax: 5,
        paramStep: 1,
        paramDefault: 3,
        formatParam: v => `${v}개`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "api-demo", kind: "api", title: "Core Gateway API" });
const office = createOffice(ws);
const api = office.api("api-demo");

api.setHeader({ title: "BaroCSS Gateway API", version: "2.2.0", baseUrl: "https://api.barocss.dev" });
const routes = [
  { method: "GET", path: "/v1/health", summary: "Service health probe", auth: "none" },
  { method: "GET", path: "/v1/workspaces", summary: "List workspaces", auth: "bearer" },
  { method: "POST", path: "/v1/mcp/tools/call", summary: "Execute MCP tool", auth: "bearer" },
  { method: "POST", path: "/v1/worktrees/merge", summary: "Merge AI draft", auth: "bearer" },
  { method: "GET", path: "/v1/preview/{unitId}.svg", summary: "Headless SVG render", auth: "bearer" },
].slice(0, ${v});
routes.forEach(r => api.upsertEndpoint(r));

const openApi = api.exportOpenApi();
office.renderPreview("api-demo");`,
    },
    {
        id: "non-doc-timeline",
        labelKo: "Timeline & SRT 자막",
        labelEn: "Timeline & SRT",
        editorKind: "timeline",
        exportFormat: "SRT",
        paramLabelKo: "인트로 길이 (ms)",
        paramLabelEn: "Intro Duration (ms)",
        paramMin: 2000,
        paramMax: 8000,
        paramStep: 1000,
        paramDefault: 4000,
        formatParam: v => `${(v / 1000).toFixed(1)}s`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "tl-demo", kind: "timeline", title: "v2.2 Launch Video" });
const office = createOffice(ws);
const tl = office.timeline("tl-demo");

tl.setHeader({ title: "BaroCSS Office v2.2 Demo", fps: 30, resolution: "1920x1080" });
const v1 = tl.addTrack({ id: "tr-video", kind: "video", name: "Video 1", order: 0 });
const s1 = tl.addTrack({ id: "tr-sub", kind: "subtitle", name: "Subtitles", order: 1 });
tl.addClip({ trackId: v1.id, label: "Product Intro", startMs: 0, durationMs: ${v}, color: "#2563eb" });
tl.addClip({ trackId: v1.id, label: "CRDT Live Demo", startMs: ${v}, durationMs: 6000, color: "#4f46e5" });
tl.addClip({ trackId: s1.id, label: "Caption 1", startMs: 500, durationMs: ${Math.max(1500, v - 500)}, text: "Welcome to BaroCSS Office v2.2", color: "#d97706" });
tl.addMarker({ timeMs: ${v}, label: "Demo Transition" });

const srt = tl.exportSrt();
office.renderPreview("tl-demo");`,
    },
    {
        id: "non-doc-diagram",
        labelKo: "Diagram & Mermaid",
        labelEn: "Diagram & Mermaid",
        editorKind: "diagram",
        exportFormat: "Mermaid",
        paramLabelKo: "서비스 노드 수",
        paramLabelEn: "Service Nodes",
        paramMin: 2,
        paramMax: 5,
        paramStep: 1,
        paramDefault: 3,
        formatParam: v => `${v} nodes`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "diag-demo", kind: "diagram", title: "System Architecture" });
const office = createOffice(ws);
const diag = office.diagram("diag-demo");

diag.setHeader({ title: "CRDT Sync Topology", diagramType: "architecture", direction: "LR" });
const nodes = [
  { id: "web", label: "Web SPA", shape: "rounded", x: 40, y: 110 },
  { id: "hub", label: "CRDT Sync Hub", shape: "service", x: 260, y: 110 },
  { id: "db", label: "SQLite WAL", shape: "cylinder", x: 480, y: 110 },
  { id: "mcp", label: "MCP Agent Bridge", shape: "service", x: 260, y: 230 },
  { id: "s3", label: "Blob Storage", shape: "cylinder", x: 480, y: 230 },
].slice(0, ${v});
nodes.forEach(n => diag.addNode(n));
if (nodes.length >= 2) diag.connect({ fromNodeId: "web", toNodeId: "hub", label: "HTTP / SSE" });
if (nodes.length >= 3) diag.connect({ fromNodeId: "hub", toNodeId: "db", label: "Durable Ops" });
if (nodes.length >= 4) diag.connect({ fromNodeId: "mcp", toNodeId: "hub", label: "JSON-RPC" });
if (nodes.length >= 5) diag.connect({ fromNodeId: "hub", toNodeId: "s3", label: "Snapshots" });

const mermaid = diag.exportMermaid();
office.renderPreview("diag-demo");`,
    },
    {
        id: "non-doc-dashboard",
        labelKo: "Dashboard 라이브 시트 연동",
        labelEn: "Live KPI Dashboard",
        editorKind: "dashboard",
        exportFormat: "JSON",
        paramLabelKo: "Q4 매출 (₩)",
        paramLabelEn: "Q4 Revenue (₩)",
        paramMin: 100_000_000,
        paramMax: 250_000_000,
        paramStep: 15_000_000,
        paramDefault: 145_000_000,
        formatParam: v => `₩${v.toLocaleString("ko-KR")}`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "sheet-kpi", kind: "sheet", title: "Q4 Revenue" });
ws.createUnit({ id: "dash-demo", kind: "dashboard", title: "Executive KPI Dashboard" });
const office = createOffice(ws);

office.sheet("sheet-kpi").setCell("B2", ${v}, { numberFormat: "currency" });
const dash = office.dashboard("dash-demo");
dash.setHeader({ title: "Executive KPI Overview" });
dash.upsertWidget({ kind: "kpi", title: "Q4 Total Revenue (Live)", colSpan: 4, value: "₩${v.toLocaleString("ko-KR")}", delta: "+42% YoY", sourceUnitId: "sheet-kpi", sourceRef: "B2" });
dash.upsertWidget({ kind: "status", title: "CRDT Sync Cluster", colSpan: 4, value: "Operational", statusTone: "ok" });
dash.upsertWidget({ kind: "bar_chart", title: "Quarterly Growth", colSpan: 6, data: [{ label: "Q1", value: 42 }, { label: "Q2", value: 58 }, { label: "Q3", value: 71 }, { label: "Q4", value: ${Math.round(v / 1_500_000)} }] });

const resolved = dash.resolveWidgets();
office.renderPreview("dash-demo");`,
    },
    {
        id: "non-doc-design",
        labelKo: "Design UI & CSS Tokens",
        labelEn: "Design UI & CSS Tokens",
        editorKind: "design",
        exportFormat: "CSS Tokens",
        paramLabelKo: "버튼 Radius (px)",
        paramLabelEn: "Button Radius (px)",
        paramMin: 0,
        paramMax: 24,
        paramStep: 2,
        paramDefault: 8,
        formatParam: v => `${v}px`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "design-demo", kind: "design", title: "BaroCSS UI Kit" });
const office = createOffice(ws);
const ds = office.design("design-demo");

ds.setHeader({ title: "BaroCSS Design System" });
ds.upsertToken({ name: "--color-primary", category: "color", value: "#09090b" });
ds.upsertToken({ name: "--radius-cta", category: "radius", value: "${v}px" });
const frame = ds.addFrame({ id: "fr-hero", name: "Hero Screen", x: 32, y: 32, width: 390, height: 280, background: "#ffffff" });
ds.addLayer({ frameId: frame.id, kind: "text", name: "Headline", x: 24, y: 28, width: 320, height: 36, text: "AI-Native Collaborative Office" });
ds.addLayer({ frameId: frame.id, kind: "button", name: "Primary CTA", x: 24, y: 96, width: 164, height: 42, fill: "#09090b", text: "Get Started", radius: ${v} });

const cssTokens = ds.exportCssTokens();
office.renderPreview("design-demo");`,
    },
    {
        id: "non-doc-issue",
        labelKo: "Issue Tracker & Markdown",
        labelEn: "Issue Tracker & MD",
        editorKind: "issue",
        exportFormat: "Markdown",
        paramLabelKo: "완료 이슈 수",
        paramLabelEn: "Done Issues",
        paramMin: 1,
        paramMax: 4,
        paramStep: 1,
        paramDefault: 2,
        formatParam: v => `${v} / 4 Done`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "issue-demo", kind: "issue", title: "Q4 Release Sprint" });
const office = createOffice(ws);
const iss = office.issue("issue-demo");

iss.setHeader({ title: "v2.3 Release Board", projectKey: "OFF" });
const sp = iss.upsertSprint({ id: "sp-23", name: "Sprint 2.3", goal: "Best AI-Native Office", status: "active" });
const items = [
  { title: "Workspace Starter Packs", priority: "high", points: 3 },
  { title: "Playground 9-Domain Sandbox", priority: "high", points: 5 },
  { title: "Kanban Drag & Drop", priority: "medium", points: 5 },
  { title: "Live Doc/Slide SVG Embeds", priority: "medium", points: 8 },
];
items.forEach((it, idx) => {
  iss.upsertIssue({ ...it, status: idx < ${v} ? "done" : idx === ${v} ? "in_progress" : "todo", assignee: "@eng", sprintId: sp.id });
});

const markdown = iss.exportMarkdown();
office.renderPreview("issue-demo");`,
    },
    {
        id: "non-doc-schedule",
        labelKo: "Schedule Gantt & ICS",
        labelEn: "Schedule Gantt & ICS",
        editorKind: "schedule",
        exportFormat: "ICS",
        paramLabelKo: "개발 기간 (일)",
        paramLabelEn: "Build Days",
        paramMin: 3,
        paramMax: 10,
        paramStep: 1,
        paramDefault: 5,
        formatParam: v => `${v} days`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "sched-demo", kind: "schedule", title: "v2.3 Release Roadmap" });
const office = createOffice(ws);
const sch = office.schedule("sched-demo");

sch.setHeader({ title: "v2.3 Release Roadmap", timezone: "Asia/Seoul" });
const t1 = sch.upsertItem({ id: "ms-1", title: "Architecture & Design", kind: "task", startDate: "2026-12-01", endDate: "2026-12-03", owner: "@design", track: "Design", color: "#2563eb", progress: 100 });
const t2 = sch.upsertItem({ id: "ms-2", title: "Core SDK & Web Implementation", kind: "task", startDate: "2026-12-04", endDate: "2026-12-${String(4 + v).padStart(2, "0")}", owner: "@eng", track: "Engineering", color: "#4f46e5", progress: 75, dependsOn: t1.id });
sch.upsertItem({ id: "ms-3", title: "Production GA Launch", kind: "milestone", startDate: "2026-12-${String(5 + v).padStart(2, "0")}", endDate: "2026-12-${String(5 + v).padStart(2, "0")}", owner: "@release", track: "Release", color: "#059669", dependsOn: t2.id });

const ics = sch.exportIcs();
office.renderPreview("sched-demo");`,
    },
];

export function runNonDocPresetLive(
    presetId: NonDocPresetId,
    param: number,
): {
    durationMs: number;
    output: Record<string, unknown>;
    lint: WorkspaceLintReport;
    svg: string;
    exportFormat: string;
    exportBody: string;
} {
    const t0 = performance.now();
    const ws = new Workspace({actor: "playground"});
    const office = createOffice(ws);

    if (presetId === "non-doc-workflow") {
        ws.createUnit({id: "wf-demo", kind: "workflow", title: "Canary Deploy Pipeline"});
        const wf = office.workflow("wf-demo");
        wf.setHeader({title: "Production Canary Deploy", triggerMode: "webhook"});
        const t1 = wf.addNode({id: "push", type: "trigger", label: "Git Push (main)", x: 40, y: 100});
        const a1 = wf.addNode({id: "test", type: "action", label: "Vitest + Playwright E2E", x: 260, y: 100});
        const c1 = wf.addNode({id: "gate", type: "condition", label: "Error Rate < 0.5%", x: 480, y: 100});
        const d1 = wf.addNode({id: "rollout", type: "deploy", label: `Canary ${param}% Rollout`, x: 700, y: 100});
        wf.connect({fromNodeId: t1.id, toNodeId: a1.id});
        wf.connect({fromNodeId: a1.id, toNodeId: c1.id});
        wf.connect({fromNodeId: c1.id, toNodeId: d1.id, conditionLabel: "on_pass"});
        const yaml = wf.exportPipelineYaml();
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {topologicalOrder: wf.topologicalOrder(), lint: wf.lint(), nodes: wf.getSpec().nodes.length},
            lint: office.lintAll(),
            svg: office.renderPreview("wf-demo", {showLintOverlay: false}).svg,
            exportFormat: "YAML",
            exportBody: yaml,
        };
    }

    if (presetId === "non-doc-flags") {
        ws.createUnit({id: "flags-demo", kind: "flags", title: "Release Feature Flags"});
        const fl = office.flags("flags-demo");
        fl.upsertFlag({key: "ai.search.v2", description: "Hybrid AI Search v2", enabled: true, rolloutPct: param, owner: "@search"});
        fl.upsertFlag({key: "sync.crdt.edge", description: "Edge CRDT Replication", enabled: true, rolloutPct: 100, owner: "@platform"});
        fl.upsertFlag({key: "billing.alerts", description: "Usage Threshold Alerts", enabled: false, rolloutPct: 0, owner: "@growth"});
        const evals = ["usr-1", "usr-2", "usr-3", "usr-4", "usr-5"].map(userId => ({
            userId,
            ...fl.evaluate("ai.search.v2", {userId}),
        }));
        const specJson = JSON.stringify(fl.getSpec(), null, 2);
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {rolloutPct: param, evaluations: evals, lint: fl.lint()},
            lint: office.lintAll(),
            svg: office.renderPreview("flags-demo", {showLintOverlay: false}).svg,
            exportFormat: "JSON",
            exportBody: specJson,
        };
    }

    if (presetId === "non-doc-api") {
        ws.createUnit({id: "api-demo", kind: "api", title: "Core Gateway API"});
        const api = office.api("api-demo");
        api.setHeader({title: "BaroCSS Gateway API", version: "2.2.0", baseUrl: "https://api.barocss.dev"});
        const routes: Array<{method: "GET" | "POST"; path: string; summary: string; auth: "none" | "bearer"}> = [
            {method: "GET", path: "/v1/health", summary: "Service health probe", auth: "none"},
            {method: "GET", path: "/v1/workspaces", summary: "List workspaces", auth: "bearer"},
            {method: "POST", path: "/v1/mcp/tools/call", summary: "Execute MCP tool", auth: "bearer"},
            {method: "POST", path: "/v1/worktrees/merge", summary: "Merge AI draft", auth: "bearer"},
            {method: "GET", path: "/v1/preview/{unitId}.svg", summary: "Headless SVG render", auth: "bearer"},
        ];
        routes.slice(0, param).forEach(r => api.upsertEndpoint(r));
        const openApi = api.exportOpenApi();
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {endpointCount: api.getSpec().endpoints.length, lint: api.lint()},
            lint: office.lintAll(),
            svg: office.renderPreview("api-demo", {showLintOverlay: false}).svg,
            exportFormat: "OpenAPI 3.1",
            exportBody: JSON.stringify(openApi, null, 2),
        };
    }

    if (presetId === "non-doc-timeline") {
        ws.createUnit({id: "tl-demo", kind: "timeline", title: "v2.2 Launch Video"});
        const tl = office.timeline("tl-demo");
        tl.setHeader({title: "BaroCSS Office v2.2 Demo", fps: 30, resolution: "1920x1080"});
        const v1 = tl.addTrack({id: "tr-video", kind: "video", name: "Video 1", order: 0});
        const s1 = tl.addTrack({id: "tr-sub", kind: "subtitle", name: "Subtitles", order: 1});
        tl.addClip({trackId: v1.id, label: "Product Intro", startMs: 0, durationMs: param, color: "#2563eb"});
        tl.addClip({trackId: v1.id, label: "CRDT Live Demo", startMs: param, durationMs: 6000, color: "#4f46e5"});
        tl.addClip({trackId: s1.id, label: "Caption 1", startMs: 500, durationMs: Math.max(1500, param - 500), text: "Welcome to BaroCSS Office v2.2", color: "#d97706"});
        tl.addMarker({timeMs: param, label: "Demo Transition"});
        const srt = tl.exportSrt();
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {cutlist: tl.exportCutlist(), lint: tl.lint()},
            lint: office.lintAll(),
            svg: office.renderPreview("tl-demo", {showLintOverlay: false}).svg,
            exportFormat: "SRT",
            exportBody: srt,
        };
    }

    if (presetId === "non-doc-diagram") {
        ws.createUnit({id: "diag-demo", kind: "diagram", title: "System Architecture"});
        const diag = office.diagram("diag-demo");
        diag.setHeader({title: "CRDT Sync Topology", diagramType: "architecture", direction: "LR"});
        const nodes: Array<{id: string; label: string; shape: "rounded" | "service" | "cylinder"; x: number; y: number}> = [
            {id: "web", label: "Web SPA", shape: "rounded", x: 40, y: 110},
            {id: "hub", label: "CRDT Sync Hub", shape: "service", x: 260, y: 110},
            {id: "db", label: "SQLite WAL", shape: "cylinder", x: 480, y: 110},
            {id: "mcp", label: "MCP Agent Bridge", shape: "service", x: 260, y: 230},
            {id: "s3", label: "Blob Storage", shape: "cylinder", x: 480, y: 230},
        ];
        nodes.slice(0, param).forEach(n => diag.addNode(n));
        if (param >= 2) diag.connect({fromNodeId: "web", toNodeId: "hub", label: "HTTP / SSE"});
        if (param >= 3) diag.connect({fromNodeId: "hub", toNodeId: "db", label: "Durable Ops"});
        if (param >= 4) diag.connect({fromNodeId: "mcp", toNodeId: "hub", label: "JSON-RPC"});
        if (param >= 5) diag.connect({fromNodeId: "hub", toNodeId: "s3", label: "Snapshots"});
        const mermaid = diag.exportMermaid();
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {nodeCount: diag.getSpec().nodes.length, edgeCount: diag.getSpec().edges.length, lint: diag.lint()},
            lint: office.lintAll(),
            svg: office.renderPreview("diag-demo", {showLintOverlay: false}).svg,
            exportFormat: "Mermaid",
            exportBody: mermaid,
        };
    }

    if (presetId === "non-doc-dashboard") {
        ws.createUnit({id: "sheet-kpi", kind: "sheet", title: "Q4 Revenue"});
        ws.createUnit({id: "dash-demo", kind: "dashboard", title: "Executive KPI Dashboard"});
        office.sheet("sheet-kpi").setCell("B2", param, {numberFormat: "currency"});
        const dash = office.dashboard("dash-demo");
        dash.setHeader({title: "Executive KPI Overview"});
        dash.upsertWidget({kind: "kpi", title: "Q4 Total Revenue (Live)", colSpan: 4, value: `₩${param.toLocaleString("ko-KR")}`, delta: "+42% YoY", sourceUnitId: "sheet-kpi", sourceRef: "B2"});
        dash.upsertWidget({kind: "status", title: "CRDT Sync Cluster", colSpan: 4, value: "Operational", statusTone: "ok"});
        dash.upsertWidget({
            kind: "bar_chart",
            title: "Quarterly Growth",
            colSpan: 6,
            data: [
                {label: "Q1", value: 42},
                {label: "Q2", value: 58},
                {label: "Q3", value: 71},
                {label: "Q4", value: Math.round(param / 1_500_000)},
            ],
        });
        const resolved = dash.resolveWidgets();
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {resolvedWidgets: resolved, lint: dash.lint()},
            lint: office.lintAll(),
            svg: office.renderPreview("dash-demo", {showLintOverlay: false}).svg,
            exportFormat: "JSON",
            exportBody: JSON.stringify(resolved, null, 2),
        };
    }

    if (presetId === "non-doc-design") {
        ws.createUnit({id: "design-demo", kind: "design", title: "BaroCSS UI Kit"});
        const ds = office.design("design-demo");
        ds.setHeader({title: "BaroCSS Design System"});
        ds.upsertToken({name: "--color-primary", category: "color", value: "#09090b"});
        ds.upsertToken({name: "--radius-cta", category: "radius", value: `${param}px`});
        const frame = ds.addFrame({id: "fr-hero", name: "Hero Screen", x: 32, y: 32, width: 390, height: 280, background: "#ffffff"});
        ds.addLayer({frameId: frame.id, kind: "text", name: "Headline", x: 24, y: 28, width: 320, height: 36, text: "AI-Native Collaborative Office"});
        ds.addLayer({frameId: frame.id, kind: "button", name: "Primary CTA", x: 24, y: 96, width: 164, height: 42, fill: "#09090b", text: "Get Started", radius: param});
        const cssTokens = ds.exportCssTokens();
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {tokens: ds.getSpec().tokens, frames: ds.getSpec().frames.length, lint: ds.lint()},
            lint: office.lintAll(),
            svg: office.renderPreview("design-demo", {showLintOverlay: false}).svg,
            exportFormat: "CSS Tokens",
            exportBody: cssTokens,
        };
    }

    if (presetId === "non-doc-issue") {
        ws.createUnit({id: "issue-demo", kind: "issue", title: "Q4 Release Sprint"});
        const iss = office.issue("issue-demo");
        iss.setHeader({title: "v2.3 Release Board", projectKey: "OFF"});
        const sp = iss.upsertSprint({id: "sp-23", name: "Sprint 2.3", goal: "Best AI-Native Office", status: "active"});
        const items: Array<{title: string; priority: "high" | "medium"; points: number}> = [
            {title: "Workspace Starter Packs", priority: "high", points: 3},
            {title: "Playground 9-Domain Sandbox", priority: "high", points: 5},
            {title: "Kanban Drag & Drop", priority: "medium", points: 5},
            {title: "Live Doc/Slide SVG Embeds", priority: "medium", points: 8},
        ];
        items.forEach((it, idx) => {
            iss.upsertIssue({
                ...it,
                status: idx < param ? "done" : idx === param ? "in_progress" : "todo",
                assignee: "@eng",
                sprintId: sp.id,
            });
        });
        const md = iss.exportMarkdown();
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {doneCount: param, totalCount: items.length, lint: iss.lint()},
            lint: office.lintAll(),
            svg: office.renderPreview("issue-demo", {showLintOverlay: false}).svg,
            exportFormat: "Markdown",
            exportBody: md,
        };
    }

    ws.createUnit({id: "sched-demo", kind: "schedule", title: "v2.3 Release Roadmap"});
    const sch = office.schedule("sched-demo");
    sch.setHeader({title: "v2.3 Release Roadmap", timezone: "Asia/Seoul"});
    const t1 = sch.upsertItem({id: "ms-1", title: "Architecture & Design", kind: "task", startDate: "2026-12-01", endDate: "2026-12-03", owner: "@design", track: "Design", color: "#2563eb", progress: 100});
    const endDay = String(4 + param).padStart(2, "0");
    const launchDay = String(5 + param).padStart(2, "0");
    const t2 = sch.upsertItem({id: "ms-2", title: "Core SDK & Web Implementation", kind: "task", startDate: "2026-12-04", endDate: `2026-12-${endDay}`, owner: "@eng", track: "Engineering", color: "#4f46e5", progress: 75, dependsOn: t1.id});
    sch.upsertItem({id: "ms-3", title: "Production GA Launch", kind: "milestone", startDate: `2026-12-${launchDay}`, endDate: `2026-12-${launchDay}`, owner: "@release", track: "Release", color: "#059669", dependsOn: t2.id});
    const ics = sch.exportIcs();
    return {
        durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
        output: {itemCount: sch.getSpec().items.length, lint: sch.lint()},
        lint: office.lintAll(),
        svg: office.renderPreview("sched-demo", {showLintOverlay: false}).svg,
        exportFormat: "ICS",
        exportBody: ics,
    };
}
