import test from "node:test";
import assert from "node:assert/strict";
import {Workspace} from "@barocss/office-core";
import {createOffice, createOfficeWorktree} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

test("v2.2 Non-Doc Domains (workflow, flags, api): Facades, Linters, Exporters & Topological Sort", () => {
    const ws = new Workspace({actor: "tester"});
    const office = createOffice(ws);

    // 1. Workflow
    ws.createUnit({id: "wf-ci", kind: "workflow", title: "CI Pipeline"});
    const wf = office.workflow("wf-ci");
    wf.setHeader({title: "CI Pipeline", triggerMode: "webhook"});
    const t1 = wf.addNode({id: "n-trig", type: "trigger", label: "Git Push", x: 40, y: 100});
    const a1 = wf.addNode({id: "n-build", type: "action", label: "Build & Test", x: 260, y: 100});
    const a2 = wf.addNode({id: "n-deploy", type: "action", label: "Deploy Prod", x: 480, y: 100});
    wf.connect({fromNodeId: t1.id, toNodeId: a1.id});
    wf.connect({fromNodeId: a1.id, toNodeId: a2.id});

    const topo = wf.topologicalOrder();
    assert.equal(topo.hasCycle, false);
    assert.deepEqual(topo.orderedNodeIds, ["n-trig", "n-build", "n-deploy"]);
    assert.equal(office.lintUnit("wf-ci").errorCount, 0);
    const yaml = wf.exportPipelineYaml();
    assert.ok(yaml.includes("CI Pipeline"));
    assert.ok(yaml.includes("Deploy Prod"));

    // Introduce cycle -> lint must detect error
    wf.connect({fromNodeId: a2.id, toNodeId: a1.id});
    assert.equal(wf.topologicalOrder().hasCycle, true);
    assert.ok(office.lintUnit("wf-ci").errorCount > 0);

    // 2. Feature Flags
    ws.createUnit({id: "flags-prod", kind: "flags", title: "Release Flags"});
    const fl = office.flags("flags-prod");
    fl.upsertFlag({
        key: "ai.copilot.v2",
        description: "Copilot v2 rollout",
        enabled: true,
        rolloutPct: 100,
        owner: "@platform",
    });
    fl.upsertFlag({
        key: "billing.legacy",
        description: "Legacy billing",
        enabled: false,
        rolloutPct: 0,
        owner: "@billing",
    });
    assert.equal(fl.evaluate("ai.copilot.v2", {userId: "u-1"}).enabled, true);
    assert.equal(fl.evaluate("billing.legacy", {userId: "u-1"}).enabled, false);
    assert.equal(office.lintUnit("flags-prod").errorCount, 0);

    // 3. API Spec (OpenAPI 3.1)
    ws.createUnit({id: "api-core", kind: "api", title: "Core Gateway API"});
    const api = office.api("api-core");
    api.setHeader({title: "Core Gateway API", version: "1.2.0", baseUrl: "/api"});
    api.upsertEndpoint({method: "GET", path: "/v1/health", summary: "Health Check", auth: "none"});
    api.upsertEndpoint({method: "POST", path: "/v1/units", summary: "Create Unit", auth: "bearer"});
    api.upsertSchema({
        name: "Unit",
        fields: [
            {name: "id", type: "string", required: true},
            {name: "title", type: "string", required: true},
        ],
    });
    assert.equal(office.lintUnit("api-core").errorCount, 0);
    const openapi = api.exportOpenApi();
    assert.equal(openapi.openapi, "3.1.0");
    const paths = openapi.paths as Record<string, Record<string, unknown>>;
    assert.ok(paths["/v1/health"]?.get);
    assert.ok(paths["/v1/units"]?.post);
});

test("v2.2 Non-Doc Domains (timeline, diagram, dashboard): Facades, Live Sheet Binding, Linters & Exporters", () => {
    const ws = new Workspace({actor: "tester"});
    const office = createOffice(ws);

    // Seed a Sheet for live Dashboard KPI binding
    ws.createUnit({id: "sheet-kpi", kind: "sheet", title: "KPI Sheet"});
    office.sheet("sheet-kpi").setCell("B2", 145_000_000, {numberFormat: "currency"});

    // 4. Timeline
    ws.createUnit({id: "tl-launch", kind: "timeline", title: "Launch Video"});
    const tl = office.timeline("tl-launch");
    tl.setHeader({title: "Launch Video", fps: 30, resolution: "1920x1080"});
    const v1 = tl.addTrack({id: "t-v1", kind: "video", name: "Video 1", order: 0});
    const s1 = tl.addTrack({id: "t-s1", kind: "subtitle", name: "Subtitles", order: 1});
    tl.addClip({trackId: v1.id, label: "Intro", startMs: 0, durationMs: 4000, color: "#2563eb"});
    tl.addClip({trackId: s1.id, label: "Caption 1", startMs: 500, durationMs: 2500, text: "Welcome to BaroCSS Office"});
    assert.equal(office.lintUnit("tl-launch").errorCount, 0);
    const srt = tl.exportSrt();
    assert.ok(srt.includes("Welcome to BaroCSS Office"));
    assert.ok(srt.includes("00:00:00,500 --> 00:00:03,000"));

    // Overlapping clips on same track -> lint warning
    tl.addClip({trackId: v1.id, label: "Overlap", startMs: 2000, durationMs: 3000});
    assert.ok(office.lintUnit("tl-launch").warningCount > 0);

    // 5. Diagram
    ws.createUnit({id: "diag-arch", kind: "diagram", title: "System Architecture"});
    const diag = office.diagram("diag-arch");
    diag.setHeader({title: "System Architecture", diagramType: "architecture", direction: "LR"});
    const n1 = diag.addNode({id: "web", label: "Web Client", shape: "service", x: 40, y: 80});
    const n2 = diag.addNode({id: "hub", label: "CRDT Hub", shape: "cylinder", x: 300, y: 80});
    diag.connect({fromNodeId: n1.id, toNodeId: n2.id, label: "SSE/HTTP"});
    assert.equal(office.lintUnit("diag-arch").errorCount, 0);
    const mermaid = diag.exportMermaid();
    assert.ok(mermaid.includes("flowchart LR"));
    assert.ok(mermaid.includes("SSE/HTTP"));

    // 6. Dashboard with live Sheet binding resolution
    ws.createUnit({id: "dash-exec", kind: "dashboard", title: "Exec KPI Dashboard"});
    const dash = office.dashboard("dash-exec");
    dash.setHeader({title: "Exec KPI Dashboard"});
    dash.upsertWidget({
        id: "w-rev",
        kind: "kpi",
        title: "Q4 Revenue",
        colSpan: 4,
        value: "0",
        sourceUnitId: "sheet-kpi",
        sourceRef: "B2",
    });
    dash.upsertWidget({
        id: "w-status",
        kind: "status",
        title: "Sync Health",
        colSpan: 4,
        value: "Healthy",
        statusTone: "ok",
    });
    const resolved = dash.resolveWidgets();
    const revWidget = resolved.find(w => w.id === "w-rev");
    assert.ok(revWidget);
    assert.ok(
        revWidget.resolvedValue.includes("145"),
        `Expected live Sheet value resolved into widget, got: ${revWidget.resolvedValue}`,
    );
    assert.equal(office.lintUnit("dash-exec").errorCount, 0);
});

test("v2.2 Non-Doc Domains (design, issue, schedule): Facades, Linters & Exporters (CSS/SVG, Markdown, ICS)", () => {
    const ws = new Workspace({actor: "tester"});
    const office = createOffice(ws);

    // 7. Design
    ws.createUnit({id: "des-ui", kind: "design", title: "Design System"});
    const ds = office.design("des-ui");
    ds.setHeader({title: "Design System"});
    const f1 = ds.addFrame({id: "f-hero", name: "Hero Frame", x: 20, y: 20, width: 400, height: 300, background: "#ffffff"});
    ds.addLayer({frameId: f1.id, kind: "text", name: "Title", x: 20, y: 20, width: 200, height: 32, text: "BaroCSS"});
    ds.addLayer({frameId: f1.id, kind: "button", name: "CTA", x: 20, y: 72, width: 120, height: 40, fill: "#18181b", text: "Start"});
    ds.upsertToken({name: "brand-primary", category: "color", value: "#18181b"});
    assert.equal(office.lintUnit("des-ui").errorCount, 0);
    assert.ok(ds.exportCssTokens().includes("--brand-primary: #18181b;"));
    const svg = ds.exportSvg();
    assert.ok(svg.startsWith("<svg"));
    assert.ok(svg.includes("Hero Frame"));

    // Orphan layer -> lint error
    ds.addLayer({frameId: "missing-frame", kind: "rect", name: "Orphan", x: 0, y: 0, width: 50, height: 50});
    assert.ok(office.lintUnit("des-ui").errorCount > 0);

    // 8. Issue Tracker
    ws.createUnit({id: "iss-q4", kind: "issue", title: "Q4 Sprint Board"});
    const iss = office.issue("iss-q4");
    iss.setHeader({title: "Q4 Sprint Board", projectKey: "OFF"});
    const sp = iss.upsertSprint({id: "sp-1", name: "Sprint 1", goal: "Ship v2.2", status: "active"});
    const i1 = iss.upsertIssue({
        id: "iss-1",
        title: "Build CRDT Design Stage",
        status: "todo",
        priority: "high",
        assignee: "@eng",
        sprintId: sp.id,
        points: 5,
    });
    iss.moveStatus(i1.id, "in_progress");
    assert.equal(iss.getSpec().issues.find(x => x.id === i1.id)?.status, "in_progress");
    assert.equal(office.lintUnit("iss-q4").errorCount, 0);
    const md = iss.exportMarkdown();
    assert.ok(md.includes("Q4 Sprint Board"));
    assert.ok(md.includes("Build CRDT Design Stage"));

    // Blocked issue in_progress -> lint warning; missing blocker -> lint error
    iss.upsertIssue({
        id: "iss-2",
        title: "Blocked Task",
        status: "in_progress",
        priority: "medium",
        assignee: "@eng",
        blockedBy: i1.id,
    });
    assert.ok(office.lintUnit("iss-q4").warningCount > 0);
    iss.upsertIssue({
        id: "iss-3",
        title: "Broken Blocker",
        status: "todo",
        priority: "low",
        blockedBy: "missing-iss",
    });
    assert.ok(office.lintUnit("iss-q4").errorCount > 0);

    // 9. Schedule
    ws.createUnit({id: "sch-rel", kind: "schedule", title: "Release Master Schedule"});
    const sch = office.schedule("sch-rel");
    sch.setHeader({title: "Release Master Schedule", timezone: "Asia/Seoul"});
    const sItem1 = sch.upsertItem({
        id: "sch-1",
        title: "Feature Freeze",
        kind: "task",
        startDate: "2026-12-01",
        endDate: "2026-12-05",
        owner: "@eng",
        progress: 100,
    });
    sch.upsertItem({
        id: "sch-2",
        title: "GA Launch",
        kind: "milestone",
        startDate: "2026-12-10",
        endDate: "2026-12-10",
        owner: "@pm",
        dependsOn: sItem1.id,
    });
    assert.equal(office.lintUnit("sch-rel").errorCount, 0);
    const ics = sch.exportIcs();
    assert.ok(ics.includes("BEGIN:VCALENDAR"));
    assert.ok(ics.includes("SUMMARY:Feature Freeze"));
    assert.ok(ics.includes("SUMMARY:GA Launch"));

    // Invalid date range -> lint error
    sch.upsertItem({
        id: "sch-bad",
        title: "Inverted Dates",
        kind: "task",
        startDate: "2026-12-20",
        endDate: "2026-12-10",
    });
    assert.ok(office.lintUnit("sch-rel").errorCount > 0);
});

test("v2.2 Stdio MCP & Progressive Disclosure: Korean/English discovery, unit_create, all 9 domain tools & resources/read", async () => {
    const ws = new Workspace({actor: "mcp-agent"});
    const mcp = new OfficeStdioMcpHandler({workspace: ws, toolset: "compact"});

    const callTool = async (name: string, args: Record<string, unknown>) => {
        const res = await mcp.handle({
            jsonrpc: "2.0",
            id: Math.floor(Math.random() * 100000),
            method: "tools/call",
            params: {name, arguments: args},
        });
        assert.equal(res?.error, undefined, `MCP error on ${name}: ${JSON.stringify(res?.error)}`);
        assert.equal(
            (res?.result as {isError?: boolean})?.isError,
            undefined,
            `Tool error on ${name}: ${JSON.stringify(res?.result)}`,
        );
        return (res?.result as {structuredContent?: Record<string, unknown>})?.structuredContent ?? {};
    };

    // 1. Korean synonym discovery across new non-doc domains
    for (const [query, expectedTool] of [
        ["워크플로우", "workflow_get"],
        ["플래그", "flags_get"],
        ["타임라인", "timeline_get"],
        ["다이어그램", "diagram_get"],
        ["대시보드", "dashboard_get"],
        ["디자인", "design_get"],
        ["이슈", "issue_get"],
        ["일정표", "schedule_get"],
    ] as const) {
        const discovered = await callTool("office_discover_tools", {query});
        const names = ((discovered.tools as Array<{name: string}>) ?? []).map(t => t.name);
        assert.ok(names.includes(expectedTool), `Expected query "${query}" to discover ${expectedTool}, got: ${names.join(", ")}`);
    }

    // 2. Create and mutate all 9 non-doc units via office_invoke
    const kinds = ["workflow", "flags", "api", "timeline", "diagram", "dashboard", "design", "issue", "schedule"] as const;
    for (const kind of kinds) {
        await callTool("office_invoke", {
            tool: "unit_create",
            arguments: {id: `${kind}-mcp-1`, kind, title: `MCP ${kind}`},
        });
    }

    await callTool("office_invoke", {tool: "workflow_add_node", arguments: {unitId: "workflow-mcp-1", id: "n1", type: "trigger", label: "Start"}});
    await callTool("office_invoke", {tool: "flags_upsert", arguments: {unitId: "flags-mcp-1", key: "dark.mode", enabled: true, rolloutPct: 50}});
    await callTool("office_invoke", {tool: "api_upsert_endpoint", arguments: {unitId: "api-mcp-1", method: "GET", path: "/ping", summary: "Ping"}});
    await callTool("office_invoke", {tool: "timeline_add_clip", arguments: {unitId: "timeline-mcp-1", trackId: "track-video", label: "Clip 1", startMs: 0, durationMs: 2000}});
    await callTool("office_invoke", {tool: "timeline_add_marker", arguments: {unitId: "timeline-mcp-1", timeMs: 1000, label: "Cut Point"}});
    await callTool("office_invoke", {tool: "diagram_add_node", arguments: {unitId: "diagram-mcp-1", id: "svc1", label: "Auth Service", shape: "service"}});
    await callTool("office_invoke", {tool: "dashboard_upsert_widget", arguments: {unitId: "dashboard-mcp-1", kind: "kpi", title: "DAU", value: "12,400"}});
    await callTool("office_invoke", {tool: "design_add_frame", arguments: {unitId: "design-mcp-1", id: "f1", name: "Mobile", width: 390, height: 844}});
    await callTool("office_invoke", {tool: "design_add_layer", arguments: {unitId: "design-mcp-1", frameId: "f1", kind: "button", name: "Login", text: "Sign In"}});
    await callTool("office_invoke", {tool: "issue_upsert", arguments: {unitId: "issue-mcp-1", id: "i1", title: "Ship v2.2", status: "todo", priority: "high"}});
    await callTool("office_invoke", {tool: "issue_move_status", arguments: {unitId: "issue-mcp-1", issueId: "i1", status: "done"}});
    await callTool("office_invoke", {tool: "schedule_upsert_item", arguments: {unitId: "schedule-mcp-1", id: "s1", title: "Release Day", kind: "milestone", startDate: "2026-12-15"}});

    // 3. Verify resources/read works cleanly for every single non-doc domain
    for (const kind of kinds) {
        const res = await mcp.handle({
            jsonrpc: "2.0",
            id: 900,
            method: "resources/read",
            params: {uri: `office://unit/${kind}-mcp-1`},
        });
        assert.equal(res?.error, undefined, `resources/read failed for ${kind}`);
        const contents = (res?.result as {contents: Array<{text: string}>}).contents;
        assert.ok(contents[0]?.text.length > 10, `Expected non-empty resource content for ${kind}`);
    }

    // 4. Verify Headless SVG visual preview renders cleanly for all 9 non-doc domains
    const office = createOffice(ws);
    for (const kind of kinds) {
        const preview = office.renderPreview(`${kind}-mcp-1`, {showLintOverlay: true});
        assert.equal(preview.kind, kind);
        assert.ok(preview.svg.includes("<svg "), `Expected valid SVG for ${kind}`);
        assert.ok(preview.svg.includes("</svg>"), `Expected closing </svg> for ${kind}`);
        assert.ok(preview.width >= 900 && preview.height >= 340, `Expected non-trivial SVG dimensions for ${kind}`);
    }
});

test("v2.4 Worktree semantic diff, Before/After SVG previews, and mergeInto for non-doc domains", () => {
    const ws = new Workspace({actor: "human"});
    const office = createOffice(ws);

    ws.createUnit({id: "wf-1", kind: "workflow", title: "Deploy Flow"});
    office.workflow("wf-1").addNode({id: "n1", type: "trigger", label: "Git Push"});

    ws.createUnit({id: "flags-1", kind: "flags", title: "Release Flags"});
    office.flags("flags-1").upsertFlag({key: "ai.v2", description: "AI v2", enabled: true, rolloutPct: 10});

    ws.createUnit({id: "issue-1", kind: "issue", title: "Sprint Board"});
    const iss = office.issue("issue-1").upsertIssue({id: "i1", title: "Ship Worktree SVG Diff", status: "todo", priority: "high"});

    const wt = createOfficeWorktree(ws, {title: "AI Release Prep", author: "release-agent"});
    wt.sdk.workflow("wf-1").addNode({id: "n2", type: "deploy", label: "Canary 50%"});
    wt.sdk.workflow("wf-1").connect({fromNodeId: "n1", toNodeId: "n2"});
    wt.sdk.flags("flags-1").upsertFlag({key: "ai.v2", description: "AI v2", enabled: true, rolloutPct: 50});
    wt.sdk.issue("issue-1").moveStatus(iss.id, "done");

    const diff = wt.diff();
    assert.equal(diff.unitDiffs.length, 3);

    const wfDiff = diff.unitDiffs.find(d => d.unitId === "wf-1");
    assert.ok(wfDiff && wfDiff.details.some(l => l.includes("Canary 50%")));
    assert.ok(wfDiff.beforeSvg?.includes("<svg ") && wfDiff.afterSvg?.includes("<svg "));

    const flDiff = diff.unitDiffs.find(d => d.unitId === "flags-1");
    assert.ok(flDiff && flDiff.details.some(l => l.includes("10%") && l.includes("50%")));
    assert.ok(flDiff.beforeSvg?.includes("<svg ") && flDiff.afterSvg?.includes("<svg "));

    const issDiff = diff.unitDiffs.find(d => d.unitId === "issue-1");
    assert.ok(issDiff && issDiff.details.some(l => l.includes("todo") && l.includes("done")));

    const merged = wt.mergeInto(ws);
    assert.equal(merged.mergedUnits.length, 3);
    assert.equal(office.flags("flags-1").getSpec().flags[0]?.rolloutPct, 50);
    assert.equal(office.issue("issue-1").getSpec().issues[0]?.status, "done");
});
