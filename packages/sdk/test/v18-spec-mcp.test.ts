import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {createOffice} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

async function callTool<T = Record<string, unknown>>(
    mcp: OfficeStdioMcpHandler,
    id: number,
    name: string,
    args: Record<string, unknown>,
): Promise<T> {
    const res = await mcp.handle({
        jsonrpc: "2.0",
        id,
        method: "tools/call",
        params: {name, arguments: args},
    });
    assert.ok(res, `Expected JSON-RPC response for ${name}`);
    assert.equal(res.error, undefined, `Unexpected JSON-RPC error for ${name}: ${JSON.stringify(res.error)}`);
    const result = res.result as {isError?: boolean; content?: Array<{text?: string}>; structuredContent?: T};
    assert.notEqual(
        result.isError,
        true,
        `Tool ${name} returned error: ${result.content?.[0]?.text ?? "unknown"}`,
    );
    return result.structuredContent as T;
}

test("v1.8.0 Spec Studio Pro MCP: serverInfo v1.8.0, tool schemas, project constitution/nonGoals, ux_spec template", async () => {
    const ws = new Workspace({actor: "v18-mcp-tester"});
    const mcp = new OfficeStdioMcpHandler({workspace: ws, toolset: "full"});

    // 1. initialize reports version 1.8.0
    const init = await mcp.handle({jsonrpc: "2.0", id: 1, method: "initialize"});
    const initResult = init?.result as {serverInfo: {name: string; version: string}; capabilities: Record<string, unknown>};
    assert.equal(initResult.serverInfo.version, "1.8.0");
    assert.ok(initResult.capabilities.tools && initResult.capabilities.resources);

    // 2. tools/list exposes new v1.8 tools and updated schemas
    const listRes = await mcp.handle({jsonrpc: "2.0", id: 2, method: "tools/list"});
    const tools = (listRes?.result as {
        tools: Array<{name: string; inputSchema: {properties?: Record<string, {enum?: string[]}>}}>;
    }).tools;
    const byName = new Map(tools.map(t => [t.name, t]));

    for (const expected of ["spec_clarify", "spec_generate_flow_board", "spec_agent_bundle"]) {
        assert.ok(byName.has(expected), `Expected tool ${expected} in tools/list`);
    }

    const projectCreateSchema = byName.get("project_create")?.inputSchema.properties ?? {};
    assert.ok(projectCreateSchema.constitution, "project_create should accept constitution");
    assert.ok(projectCreateSchema.nonGoals, "project_create should accept nonGoals");

    const templateKindEnum = byName.get("spec_create_from_template")?.inputSchema.properties?.templateKind?.enum ?? [];
    assert.ok(templateKindEnum.includes("ux_spec"), "spec_create_from_template should allow ux_spec");
    for (const kind of ["prd", "ux_spec", "rfc", "proposal", "gtm"]) {
        assert.ok(templateKindEnum.includes(kind), `Missing templateKind ${kind}`);
    }

    // 3. project_create with constitution & nonGoals
    const projRes = await callTool<{
        project: {id: string; key: string; name: string; constitution?: string[]; nonGoals?: string[]};
    }>(mcp, 3, "project_create", {
        id: "proj-v18-checkout",
        key: "CHK",
        name: "Checkout UX Revamp",
        owner: "이서연 (Design)",
        targetRelease: "2026-Q4 (v1.8)",
        constitution: [
            "결제 API 응답 P95 < 300ms 엄수",
            "WCAG AA 4.5:1 명도 대비 및 키보드 네비게이션 필수",
        ],
        nonGoals: ["암호화폐 결제 수단은 이번 릴리즈 제외"],
    });
    assert.equal(projRes.project.id, "proj-v18-checkout");
    assert.equal(projRes.project.key, "CHK");
    assert.deepEqual(projRes.project.constitution, [
        "결제 API 응답 P95 < 300ms 엄수",
        "WCAG AA 4.5:1 명도 대비 및 키보드 네비게이션 필수",
    ]);
    assert.deepEqual(projRes.project.nonGoals, ["암호화폐 결제 수단은 이번 릴리즈 제외"]);

    const listProj = await callTool<{count: number; projects: Array<{id: string; constitution?: string[]}>}>(
        mcp,
        4,
        "project_list",
        {},
    );
    assert.equal(listProj.count, 1);
    assert.equal(listProj.projects[0].constitution?.length, 2);

    // 4. spec_create_from_template with templateKind: "ux_spec"
    const specRes = await callTool<{
        unitId: string;
        spec: {
            header: {templateKind: string; specKey: string; projectId: string; title: string};
            sections: Array<{sectionId: string; sectionKey: string}>;
        };
        lint: {readinessScore: number; constitutionCount?: number};
    }>(mcp, 5, "spec_create_from_template", {
        unitId: "spec-checkout-ux",
        projectId: "proj-v18-checkout",
        templateKind: "ux_spec",
        title: "체크아웃 원클릭 결제 UX Spec",
        owner: "이서연 (Design)",
        targetRelease: "2026-Q4 (v1.8)",
    });
    assert.equal(specRes.unitId, "spec-checkout-ux");
    assert.equal(specRes.spec.header.templateKind, "ux_spec");
    assert.equal(specRes.spec.header.specKey, "UX-001");
    assert.equal(specRes.spec.header.projectId, "proj-v18-checkout");
    assert.deepEqual(
        specRes.spec.sections.map(s => s.sectionKey),
        ["ia", "user_flows", "screen_states", "interactions", "accessibility", "signoff"],
    );
    assert.equal(specRes.lint.constitutionCount, 2);

    mcp.dispose();
});

test("v1.8.0 Spec Studio Pro MCP: spec_clarify, spec_generate_flow_board, spec_agent_bundle, and project bundle resource", async () => {
    const ws = new Workspace({actor: "v18-mcp-e2e"});
    const office = createOffice(ws);
    const mcp = new OfficeStdioMcpHandler({workspace: ws, toolset: "full"});

    // Create project + UX spec + requirement with ambiguity & missing AC
    await callTool(mcp, 1, "project_create", {
        id: "proj-search-pro",
        key: "SRCH",
        name: "AI Search Pro",
        description: "v1.8 Spec Studio Pro end-to-end project",
        owner: "김지훈",
        targetRelease: "v1.8",
        constitution: ["모든 검색 요청은 P95 < 250ms 이내 응답", "데이터 유실 0건 보장"],
        nonGoals: ["오프라인 데스크톱 전용 동기화 제외"],
    });

    await callTool(mcp, 2, "spec_create_from_template", {
        unitId: "spec-search-ux",
        projectId: "proj-search-pro",
        templateKind: "ux_spec",
        title: "AI 검색 플로우 UX Spec",
        owner: "이서연",
        targetRelease: "v1.8",
    });

    // Populate user_flows with step-by-step flow and add a requirement without AC + ambiguous language
    office.spec("spec-search-ux").upsertSection({
        sectionKey: "user_flows",
        body: [
            "1. 사용자가 글로벌 검색창(Cmd+K)을 열고 키워드를 입력한다",
            "2. 시스템이 빠르게 실시간 추천 결과를 표시한다",
            "3. 사용자가 항목을 선택하면 해당 워크스페이스 유닛으로 이동한다",
        ].join("\n"),
    });
    await callTool(mcp, 3, "spec_upsert_requirement", {
        unitId: "spec-search-ux",
        reqId: "REQ-001",
        title: "키보드 단축키 기반 즉시 검색",
        userStory: "사용자로서 Cmd+K로 빠르게 검색 결과를 찾고 싶다.",
        priority: "P0",
        status: "ready",
        owner: "박도윤",
        acceptanceCriteria: [],
    });

    // 1. spec_clarify (list questions)
    const clarifyList = await callTool<{
        unitId: string;
        readinessScore: number;
        questions: Array<{id: string; category: string; targetId?: string; term?: string; question: string}>;
    }>(mcp, 4, "spec_clarify", {unitId: "spec-search-ux"});
    assert.equal(clarifyList.unitId, "spec-search-ux");
    assert.ok(clarifyList.questions.length >= 4, `Expected >= 4 clarification questions, got ${clarifyList.questions.length}`);
    assert.ok(clarifyList.questions.some(q => q.category === "missing_section"));
    assert.ok(clarifyList.questions.some(q => q.category === "missing_ac" && q.targetId === "REQ-001"));
    assert.ok(clarifyList.questions.some(q => q.category === "ambiguity" && q.term === "빠르게"));

    // 2. spec_clarify (answer missing AC + missing section + ambiguity and verify Readiness Score increases!)
    const acQuestion = clarifyList.questions.find(q => q.category === "missing_ac" && q.targetId === "REQ-001")!;
    const acAnswerRes = await callTool<{
        ok: boolean;
        updatedTarget: string;
        readinessBefore: number;
        readinessAfter: number;
        lint: {readinessScore: number};
    }>(mcp, 5, "spec_clarify", {
        unitId: "spec-search-ux",
        questionId: acQuestion.id,
        answer: "Given 검색창이 열렸을 때 / When 키워드 입력 후 150ms 이내 / Then 상위 10개 결과가 노출된다",
    });
    assert.equal(acAnswerRes.ok, true);
    assert.equal(acAnswerRes.updatedTarget, "REQ-001");
    assert.ok(
        acAnswerRes.readinessAfter > acAnswerRes.readinessBefore,
        `Expected readinessScore to increase (${acAnswerRes.readinessBefore} -> ${acAnswerRes.readinessAfter})`,
    );

    const secQuestion = clarifyList.questions.find(q => q.category === "missing_section")!;
    const secAnswerRes = await callTool<{
        ok: boolean;
        updatedTarget: string;
        readinessBefore: number;
        readinessAfter: number;
    }>(mcp, 6, "spec_clarify", {
        unitId: "spec-search-ux",
        questionId: secQuestion.id,
        answer: "IA 구조: 글로벌 헤더 검색바 → 결과 드롭다운(Docs/Sheets/Specs 탭) → 상세 이동",
    });
    assert.equal(secAnswerRes.ok, true);
    assert.ok(secAnswerRes.readinessAfter > secAnswerRes.readinessBefore);

    // 3. spec_generate_flow_board
    const flowRes = await callTool<{
        unitId: string;
        boardUnitId: string;
        nodeCount: number;
        edgeCount: number;
        embedId: string;
        svgLength: number;
    }>(mcp, 7, "spec_generate_flow_board", {
        unitId: "spec-search-ux",
        boardUnitId: "board-search-flow",
        title: "AI 검색 유저 플로우 보드",
    });
    assert.equal(flowRes.boardUnitId, "board-search-flow");
    assert.equal(flowRes.nodeCount, 4); // Start node + 3 flow steps
    assert.equal(flowRes.edgeCount, 3);
    assert.ok(flowRes.embedId.length > 0);
    assert.ok(flowRes.svgLength > 200);
    assert.ok(ws.getUnitMeta("board-search-flow"), "Flow board unit should exist in workspace");

    // 4. spec_agent_bundle (spec mode with & without MCP instructions)
    const specBundle = await callTool<{
        kind: string;
        unitId: string;
        markdown: string;
        json: {
            project: {id: string; constitution: string[]; nonGoals: string[]} | null;
            spec: {unitId: string; templateKind: string};
            requirements: Array<{reqId: string}>;
            mcpVerificationLoop?: string[];
        };
    }>(mcp, 8, "spec_agent_bundle", {
        unitId: "spec-search-ux",
        includeMcpInstructions: true,
    });
    assert.equal(specBundle.kind, "spec");
    assert.equal(specBundle.unitId, "spec-search-ux");
    assert.ok(specBundle.markdown.includes("Project Constitution"));
    assert.ok(specBundle.markdown.includes("모든 검색 요청은 P95 < 250ms 이내 응답"));
    assert.ok(specBundle.markdown.includes("Non-Goals"));
    assert.ok(specBundle.markdown.includes("REQ-001"));
    assert.ok(specBundle.markdown.includes("MCP Verification Loop"));
    assert.equal(specBundle.json.project?.id, "proj-search-pro");
    assert.ok((specBundle.json.mcpVerificationLoop?.length ?? 0) >= 3);

    const specBundleNoMcp = await callTool<{
        kind: string;
        markdown: string;
        json: {mcpVerificationLoop?: string[]};
    }>(mcp, 9, "spec_agent_bundle", {
        unitId: "spec-search-ux",
        includeMcpInstructions: false,
    });
    assert.ok(!specBundleNoMcp.markdown.includes("## MCP Verification Loop"));
    assert.equal(specBundleNoMcp.json.mcpVerificationLoop, undefined);

    // 5. spec_agent_bundle (project mode)
    const projBundle = await callTool<{
        kind: string;
        project: {id: string; key: string} | null;
        specs: Array<{unitId: string; templateKind: string}>;
        linkedAssets: Array<{unitId: string; kind: string}>;
        aggregateReqCompletion: number;
        markdown: string;
    }>(mcp, 10, "spec_agent_bundle", {
        projectId: "proj-search-pro",
    });
    assert.equal(projBundle.kind, "project");
    assert.equal(projBundle.project?.id, "proj-search-pro");
    assert.equal(projBundle.specs.length, 1);
    assert.equal(projBundle.specs[0].unitId, "spec-search-ux");
    assert.ok(projBundle.linkedAssets.some(a => a.unitId === "board-search-flow"));
    assert.ok(projBundle.markdown.includes("# Project Context Bundle: AI Search Pro (`SRCH`)"));
    assert.ok(projBundle.markdown.includes("모든 검색 요청은 P95 < 250ms 이내 응답"));
    assert.ok(projBundle.markdown.includes("board-search-flow"));

    // 6. spec_agent_bundle without unitId or projectId returns clear error
    const errBundle = await mcp.handle({
        jsonrpc: "2.0",
        id: 11,
        method: "tools/call",
        params: {name: "spec_agent_bundle", arguments: {}},
    });
    const errResult = errBundle?.result as {isError?: boolean; content?: Array<{text?: string}>};
    assert.equal(errResult.isError, true);
    assert.ok(errResult.content?.[0]?.text?.includes("unitId"));
    assert.ok(errResult.content?.[0]?.text?.includes("projectId"));

    // 7. resources/list & resources/read for office://project/<projectId>/bundle
    const resList = await mcp.handle({jsonrpc: "2.0", id: 12, method: "resources/list"});
    const resources = (resList?.result as {
        resources: Array<{uri: string; name: string; mimeType: string}>;
    }).resources;
    const bundleResource = resources.find(r => r.uri === "office://project/proj-search-pro/bundle");
    assert.ok(bundleResource, "Expected office://project/proj-search-pro/bundle in resources/list");
    assert.equal(bundleResource.mimeType, "text/markdown");
    assert.equal(bundleResource.name, "Project Bundle: SRCH · AI Search Pro");

    const resRead = await mcp.handle({
        jsonrpc: "2.0",
        id: 13,
        method: "resources/read",
        params: {uri: "office://project/proj-search-pro/bundle"},
    });
    const contents = (resRead?.result as {
        contents: Array<{uri: string; mimeType: string; text: string}>;
    }).contents;
    assert.equal(contents.length, 1);
    assert.equal(contents[0].uri, "office://project/proj-search-pro/bundle");
    assert.equal(contents[0].mimeType, "text/markdown");
    assert.ok(contents[0].text.includes("# Project Context Bundle: AI Search Pro (`SRCH`)"));
    assert.ok(contents[0].text.includes("Project Constitution"));
    assert.ok(contents[0].text.includes("Non-Goals"));
    assert.ok(contents[0].text.includes("UX-001"));
    assert.ok(contents[0].text.includes("board-search-flow"));

    // Unknown project resource returns JSON-RPC -32602 error
    const resReadMissing = await mcp.handle({
        jsonrpc: "2.0",
        id: 14,
        method: "resources/read",
        params: {uri: "office://project/proj-does-not-exist/bundle"},
    });
    assert.equal(resReadMissing?.error?.code, -32602);

    // 8. Progressive Discovery in compact mode discovers all 3 new Spec Pro tools
    const compactMcp = new OfficeStdioMcpHandler({workspace: ws, toolset: "compact"});
    const discovered = await callTool<{tools: Array<{name: string}>}>(compactMcp, 15, "office_discover_tools", {
        category: "spec",
        limit: 20,
    });
    const discoveredNames = new Set(discovered.tools.map(t => t.name));
    assert.ok(discoveredNames.has("spec_clarify"));
    assert.ok(discoveredNames.has("spec_generate_flow_board"));
    assert.ok(discoveredNames.has("spec_agent_bundle"));

    mcp.dispose();
});
