import type {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";

export function seedNonDocStarter(
    ws: Workspace,
    kind: string,
    unitId: string,
    title: string,
): void {
    const office = createOffice(ws);
    if (kind === "workflow") {
        const wf = office.workflow(unitId);
        wf.setHeader({title, triggerMode: "webhook"});
        const t1 = wf.addNode({id: "trigger-1", type: "trigger", label: "Git Push (main)", x: 60, y: 120});
        const a1 = wf.addNode({id: "build-1", type: "action", label: "Build & Unit Test", x: 300, y: 120});
        const c1 = wf.addNode({id: "canary-1", type: "condition", label: "Canary Error < 0.5%", x: 540, y: 120});
        const d1 = wf.addNode({id: "deploy-1", type: "deploy", label: "Production Rollout", x: 780, y: 120});
        wf.connect({fromNodeId: t1.id, toNodeId: a1.id});
        wf.connect({fromNodeId: a1.id, toNodeId: c1.id});
        wf.connect({fromNodeId: c1.id, toNodeId: d1.id, conditionLabel: "on_pass"});
    } else if (kind === "flags") {
        const fl = office.flags(unitId);
        fl.upsertFlag({key: "ai.search.v2", description: "하이브리드 AI 검색 엔진 v2 점진 롤아웃", enabled: true, rolloutPct: 25, owner: "@search-team"});
        fl.upsertFlag({key: "sync.crdt.edge", description: "엣지 CRDT 리플리케이션 활성화", enabled: true, rolloutPct: 100, owner: "@platform"});
        fl.upsertFlag({key: "billing.usage.alerts", description: "사용량 임계치 자동 알림", enabled: false, rolloutPct: 0, owner: "@growth"});
    } else if (kind === "api") {
        const api = office.api(unitId);
        api.setHeader({title, version: "2.2.0", baseUrl: "https://api.example.com"});
        api.upsertEndpoint({method: "GET", path: "/v1/health", summary: "서비스 헬스 체크", auth: "none"});
        api.upsertEndpoint({method: "GET", path: "/v1/workspaces", summary: "인증된 워크스페이스 목록 조회", auth: "bearer"});
        api.upsertEndpoint({method: "POST", path: "/v1/mcp/tools/call", summary: "MCP JSON-RPC 도구 호출", auth: "bearer"});
    } else if (kind === "timeline") {
        const tl = office.timeline(unitId);
        tl.setHeader({title, fps: 30, resolution: "1920x1080"});
        const v1 = tl.addTrack({id: "track-v1", kind: "video", name: "Video 1", order: 0});
        const s1 = tl.addTrack({id: "track-s1", kind: "subtitle", name: "Subtitles", order: 1});
        tl.addClip({trackId: v1.id, label: "Product Intro", startMs: 0, durationMs: 5000, color: "#2563eb"});
        tl.addClip({trackId: v1.id, label: "Live CRDT Demo", startMs: 5000, durationMs: 7000, color: "#4f46e5"});
        tl.addClip({trackId: s1.id, label: "Intro Caption", startMs: 500, durationMs: 4000, text: "Welcome to BaroCSS Office v2.2", color: "#d97706"});
    } else if (kind === "diagram") {
        const diag = office.diagram(unitId);
        diag.setHeader({title, diagramType: "architecture", direction: "LR"});
        const web = diag.addNode({id: "web", label: "Web SPA", shape: "rounded", x: 40, y: 120});
        const hub = diag.addNode({id: "hub", label: "CRDT Sync Hub", shape: "service", x: 280, y: 120});
        const db = diag.addNode({id: "db", label: "SQLite WAL Store", shape: "cylinder", x: 540, y: 120});
        diag.connect({fromNodeId: web.id, toNodeId: hub.id, label: "HTTP / SSE"});
        diag.connect({fromNodeId: hub.id, toNodeId: db.id, label: "Durable Ops"});
    } else if (kind === "dashboard") {
        const dash = office.dashboard(unitId);
        dash.setHeader({title});
        dash.upsertWidget({kind: "kpi", title: "Q4 총 매출 (Live)", colSpan: 4, value: "₩145,000,000", delta: "+42% YoY", sourceUnitId: "sheet-q4-rev", sourceRef: "B5"});
        dash.upsertWidget({kind: "status", title: "CRDT Sync Cluster", colSpan: 4, value: "Operational", statusTone: "ok"});
        dash.upsertWidget({kind: "kpi", title: "제품군 평균 매출", colSpan: 4, value: "₩48,333,333", delta: "Live Sheet", sourceUnitId: "sheet-q4-rev", sourceRef: "B6"});
        dash.upsertWidget({kind: "bar_chart", title: "분기별 성장 추이", colSpan: 6, data: [{label: "Q1", value: 42}, {label: "Q2", value: 58}, {label: "Q3", value: 71}, {label: "Q4", value: 94}]});
    } else if (kind === "design") {
        const ds = office.design(unitId);
        ds.setHeader({title});
        const f = ds.addFrame({id: "frame-1", name: "Hero Screen", x: 40, y: 40, width: 390, height: 300, background: "#ffffff"});
        ds.addLayer({frameId: f.id, kind: "text", name: "Heading", x: 24, y: 28, width: 300, height: 36, text: "BaroCSS Design System"});
        ds.addLayer({frameId: f.id, kind: "button", name: "Primary CTA", x: 24, y: 92, width: 148, height: 40, fill: "#18181b", text: "시작하기", radius: 8});
        ds.upsertToken({name: "--color-primary", category: "color", value: "#18181b"});
    } else if (kind === "issue") {
        const iss = office.issue(unitId);
        iss.setHeader({title, projectKey: "OFF"});
        const sp = iss.upsertSprint({id: "sprint-1", name: "Sprint 2.2", goal: "9개 비문서 협업 도메인 GA", status: "active"});
        iss.upsertIssue({title: "CRDT 실시간 협업 성능 벤치마크", status: "in_progress", priority: "high", assignee: "@eng", sprintId: sp.id, points: 5});
        iss.upsertIssue({title: "MCP Progressive Disclosure 문서화", status: "todo", priority: "medium", assignee: "@pm", sprintId: sp.id, points: 3});
        iss.upsertIssue({title: "Playwright E2E 9개 도메인 CI 검증", status: "done", priority: "high", assignee: "@qa", sprintId: sp.id, points: 5});
    } else if (kind === "schedule") {
        const sch = office.schedule(unitId);
        sch.setHeader({title, timezone: "Asia/Seoul"});
        const t1 = sch.upsertItem({id: "sch-1", title: "설계 및 프로토타입", kind: "task", startDate: "2026-12-01", endDate: "2026-12-05", owner: "@design", track: "Design", color: "#2563eb", progress: 100});
        const t2 = sch.upsertItem({id: "sch-2", title: "SDK · MCP · Web 통합", kind: "task", startDate: "2026-12-04", endDate: "2026-12-08", owner: "@eng", track: "Engineering", color: "#4f46e5", progress: 85, dependsOn: t1.id});
        sch.upsertItem({id: "sch-3", title: "v2.2 GA 프로덕션 릴리즈", kind: "milestone", startDate: "2026-12-10", endDate: "2026-12-10", owner: "@release", track: "Release", color: "#059669", dependsOn: t2.id});
    }
}
