import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {
    AMBIGUOUS_TERMS_EN,
    AMBIGUOUS_TERMS_KO,
    SPEC_TEMPLATES,
    buildProjectContextBundle,
    createOffice,
} from "../dist/index.js";
import type {
    ProjectContextBundle,
    SpecAgentPromptBundle,
    SpecClarificationQuestion,
    SpecFlowBoardResult,
} from "../dist/index.js";

test("v1.8.0 Spec Pro: 5th official template ux_spec (sections, required flags, signoffs & lint)", () => {
    const ws = new Workspace({actor: "v18-ux-tester"});
    const office = createOffice(ws);

    const tpl = SPEC_TEMPLATES.ux_spec;
    assert.ok(tpl, "SPEC_TEMPLATES.ux_spec should exist");
    assert.equal(tpl.kind, "ux_spec");
    assert.deepEqual(
        tpl.sections.map(s => ({key: s.sectionKey, required: s.required})),
        [
            {key: "ia", required: true},
            {key: "user_flows", required: true},
            {key: "screen_states", required: true},
            {key: "interactions", required: true},
            {key: "accessibility", required: false},
            {key: "signoff", required: false},
        ],
    );
    assert.deepEqual(
        tpl.defaultSignoffRoles.map(s => s.role),
        ["PM", "Design", "Eng", "QA"],
    );

    const spec = office.spec("spec-checkout-ux");
    const doc = spec.applyTemplate("ux_spec", {
        title: "체크아웃 리뉴얼 UX Spec",
        owner: "이서연 (Design)",
        targetRelease: "2026-Q4",
    });

    assert.equal(doc.header.templateKind, "ux_spec");
    assert.equal(doc.header.specKey, "UX-001");
    assert.equal(doc.sections.length, 6);
    assert.equal(doc.signoffs.length, 4);

    // Removing a required ux_spec section triggers SPEC_MISSING_REQUIRED_SECTION and auto-fixes cleanly
    assert.equal(spec.removeSection("sec-screen_states"), true);
    const lintMissing = spec.lint();
    assert.ok(lintMissing.issues.some(i => i.code === "SPEC_MISSING_REQUIRED_SECTION" && i.location === "section:screen_states"));
    assert.equal(spec.autoFixMissingSections(), 1);
    assert.ok(!spec.lint().issues.some(i => i.code === "SPEC_MISSING_REQUIRED_SECTION"));

    ws.dispose({discardHistory: true});
});

test("v1.8.0 Spec Pro: Ambiguity Linter (KO/EN + word boundaries) & Interactive Clarification Queue", () => {
    const ws = new Workspace({actor: "v18-clarity-tester"});
    const office = createOffice(ws);

    assert.ok(AMBIGUOUS_TERMS_KO.includes("빠르게"));
    assert.ok(AMBIGUOUS_TERMS_EN.includes("[NEEDS CLARIFICATION]"));

    const proj = office.createProject({
        id: "proj-clarity",
        key: "CLR",
        name: "Clarity Project",
        constitution: ["모든 API는 P95 < 300ms 준수", "CRDT 편집은 데이터 유실 0건"],
        nonGoals: ["오프라인 데스크톱 앱은 이번 범위 제외"],
    });

    const spec = office.spec("spec-clarity");
    spec.applyTemplate("prd", {
        projectId: proj.id,
        title: "AI 검색 명확화 테스트 PRD",
        owner: "김지훈",
        targetRelease: "v1.8",
    });
    spec.setHeader({
        summary: "검색 결과를 빠르게 노출하고 추후 개인화를 확장합니다.",
    });

    // Put vague Korean + English terms across sections and a requirement; also verify non-vague word "breakfast" doesn't match "fast"
    spec.upsertSection({
        sectionKey: "overview",
        body: "사용자가 breakfast 메뉴를 검색할 때 적절히 결과를 정렬하고 깔끔하게 표시합니다.",
    });
    spec.upsertSection({
        sectionKey: "goals_kpis",
        body: "목표 전환율 +18%, 응답 시간은 TBD 상태이며 fast 응답을 지향합니다.",
    });
    spec.upsertSection({
        sectionKey: "user_scenarios",
        body: "1. 검색창 입력 후 Enter 키로 검색 실행.",
    });
    spec.upsertSection({
        sectionKey: "requirements",
        body: "핵심 검색 기능 요구사항을 관리합니다.",
    });
    // Leave rollout_risks empty on purpose to test missing_section clarification

    spec.upsertRequirement({
        reqId: "REQ-001",
        title: "검색 자동완성 응답 규격",
        userStory: "사용자로서 자동완성이 [NEEDS CLARIFICATION] 조건으로 동작하길 원한다.",
        priority: "P0",
        status: "ready",
        owner: "박도윤",
        acceptanceCriteria: [],
    });

    const initialLint = spec.lint();
    assert.equal(initialLint.constitutionCount, 2);

    const ambIssues = initialLint.issues.filter(i => i.code === "SPEC_AMBIGUOUS_LANGUAGE");
    const ambTerms = ambIssues.map(i => i.term?.toLowerCase());
    assert.ok(ambTerms.includes("빠르게"), "Should detect Korean vague term '빠르게' in summary");
    assert.ok(ambTerms.includes("추후"), "Should detect Korean vague term '추후' in summary");
    assert.ok(ambTerms.includes("적절히"), "Should detect '적절히' in overview");
    assert.ok(ambTerms.includes("깔끔하게"), "Should detect '깔끔하게' in overview");
    assert.ok(ambTerms.includes("tbd"), "Should detect 'TBD' in goals_kpis");
    assert.ok(ambTerms.includes("fast"), "Should detect standalone 'fast' in goals_kpis");
    assert.ok(ambTerms.includes("[needs clarification]"), "Should detect '[NEEDS CLARIFICATION]' in REQ-001");
    // Word boundary check: "breakfast" in overview must NOT trigger "fast" for sec-overview
    assert.ok(
        !ambIssues.some(i => i.targetId === "sec-overview" && i.term?.toLowerCase() === "fast"),
        "Word boundary must prevent 'breakfast' from matching 'fast'",
    );
    for (const iss of ambIssues) {
        assert.equal(iss.severity, "warning");
        assert.ok(iss.targetId && iss.targetId.length > 0);
        assert.ok(iss.suggestion && iss.suggestion.length > 0);
    }

    // Clarification Queue ordering: errors first, then warnings, then info
    const queue: SpecClarificationQuestion[] = spec.getClarificationQuestions();
    assert.ok(queue.length >= 9);
    const sevOrder = {error: 0, warning: 1, info: 2} as const;
    for (let i = 1; i < queue.length; i++) {
        assert.ok(
            sevOrder[queue[i - 1].severity] <= sevOrder[queue[i].severity],
            `Expected severity ordering at index ${i}: ${queue[i - 1].severity} vs ${queue[i].severity}`,
        );
    }
    assert.ok(queue.some(q => q.category === "missing_section" && q.targetId === "sec-rollout_risks"));
    assert.ok(queue.some(q => q.category === "missing_ac" && q.targetId === "REQ-001"));
    assert.ok(queue.some(q => q.category === "missing_kpi"));
    assert.ok(queue.some(q => q.category === "ambiguity" && q.targetId === "REQ-001"));

    // 1. Answer missing AC for REQ-001 -> readiness improves
    const acQ = queue.find(q => q.category === "missing_ac" && q.targetId === "REQ-001")!;
    const acRes = spec.answerClarification({
        questionId: acQ.id,
        answer: "Given 2글자 이상 입력 / When 150ms 경과 / Then 상위 5개 추천어가 노출된다",
    });
    assert.equal(acRes.ok, true);
    assert.equal(acRes.updatedTarget, "REQ-001");
    assert.ok(acRes.readinessAfter > acRes.readinessBefore, "Adding AC must raise readinessScore");
    assert.equal(spec.getSpec().requirements[0].acceptanceCriteria.length, 1);

    // 2. Answer empty required section rollout_risks -> readiness improves
    const emptySecQ = queue.find(q => q.category === "missing_section" && q.targetId === "sec-rollout_risks")!;
    const secRes = spec.answerClarification({
        questionId: emptySecQ.id,
        answer: "1주차 10% 카나리 배포 후 오류율 0.1% 미만 확인 시 100% GA 출시",
    });
    assert.equal(secRes.ok, true);
    assert.equal(secRes.updatedTarget, "sec-rollout_risks");
    assert.ok(secRes.readinessAfter > secRes.readinessBefore);

    // 3. Answer ALL ambiguity questions -> clears all SPEC_AMBIGUOUS_LANGUAGE issues and raises readinessScore!
    const scoreBeforeClearingAmb = spec.lint().readinessScore;
    const ambQuestions = spec.getClarificationQuestions().filter(q => q.category === "ambiguity");
    assert.ok(ambQuestions.length >= 6);
    for (const q of ambQuestions) {
        const res = spec.answerClarification({
            questionId: q.id,
            answer: "P95 180ms 이내 및 최대 3회 재시도",
        });
        assert.equal(res.ok, true, `Expected clarification ${q.id} to resolve cleanly`);
    }

    const finalLint = spec.lint();
    assert.equal(
        finalLint.issues.filter(i => i.code === "SPEC_AMBIGUOUS_LANGUAGE").length,
        0,
        "All ambiguous terms should be cleared after answering clarifications",
    );
    assert.ok(
        finalLint.readinessScore > scoreBeforeClearingAmb,
        `Clearing ambiguities should raise readiness (${scoreBeforeClearingAmb} -> ${finalLint.readinessScore})`,
    );

    ws.dispose({discardHistory: true});
});

test("v1.8.0 Spec Pro: 1-Click Flow -> Board synthesis, SVG snapshot embed & fallback extraction", () => {
    const ws = new Workspace({actor: "v18-flow-tester"});
    const office = createOffice(ws);
    const proj = office.createProject({id: "proj-ux-flow", key: "UXF", name: "Checkout UX"});

    // 1. Primary extraction from ux_spec `user_flows` bullet/numbered steps (capped at 8)
    const uxSpec = office.spec("spec-flow-ux");
    uxSpec.applyTemplate("ux_spec", {
        projectId: proj.id,
        specKey: "UX-101",
        title: "원클릭 결제 플로우",
        owner: "이서연",
        targetRelease: "v1.8",
    });
    uxSpec.upsertSection({
        sectionKey: "user_flows",
        body: [
            "1. 장바구니에서 결제하기 버튼 클릭",
            "2. 배송지 및 기본 결제수단 자동 조회",
            "3. 쿠폰·포인트 할인 금액 실시간 계산",
            "4. 생체인증(FaceID/Passkey) 승인 요청",
            "5. PG 승인 및 주문 완료 화면 이동",
        ].join("\n"),
    });

    const flowRes: SpecFlowBoardResult = uxSpec.generateFlowBoard();
    assert.equal(flowRes.boardUnitId, "board-flow-flow-ux");
    assert.equal(flowRes.nodeCount, 6); // 1 Start/Title card + 5 flow steps
    assert.equal(flowRes.edgeCount, 5); // 5 connectors linking consecutive nodes
    assert.ok(flowRes.embedId.length > 0);
    assert.ok(flowRes.svg.startsWith("<svg"), "Generated SVG must start with <svg");
    assert.ok(flowRes.svg.includes("장바구니에서 결제하기"));
    assert.ok(flowRes.svg.includes("PG 승인 및 주문 완료"));

    // Board unit is usable via office.board() and linked to the project
    assert.equal(office.board(flowRes.boardUnitId).listCards().length, 6);
    assert.ok(ws.getProject(proj.id)?.linkedUnitIds.includes(flowRes.boardUnitId));

    // Embed exists in spec with populated cached SVG snapshot
    const embedsAfterFirst = uxSpec.getSpec().embeds;
    assert.equal(embedsAfterFirst.length, 1);
    assert.equal(embedsAfterFirst[0].targetKind, "board");
    assert.equal(embedsAfterFirst[0].viewMode, "svg");
    assert.equal(embedsAfterFirst[0].sectionId, "sec-user_flows");
    const snap = embedsAfterFirst[0].cachedSnapshot as {kind: string; cardCount: number; svg: string};
    assert.equal(snap?.kind, "board");
    assert.equal(snap?.cardCount, 6);
    assert.ok(snap?.svg.includes("<svg"));

    // Re-running generateFlowBoard reuses board unit & updates existing embed without duplicating
    const flowRes2 = uxSpec.generateFlowBoard({boardUnitId: flowRes.boardUnitId});
    assert.equal(flowRes2.embedId, flowRes.embedId);
    assert.equal(uxSpec.getSpec().embeds.length, 1);
    assert.equal(office.board(flowRes.boardUnitId).listCards().length, 6);

    // 2. Fallback extraction: when no flow section is filled, uses Requirements (capped at 8)
    const prdSpec = office.spec("spec-flow-req");
    prdSpec.applyTemplate("prd", {title: "요구사항 기반 플로우"});
    for (let i = 1; i <= 10; i++) {
        prdSpec.upsertRequirement({title: `단계 기능 ${i}`, priority: "P1", status: "ready"});
    }
    const reqFlow = prdSpec.generateFlowBoard();
    assert.equal(reqFlow.nodeCount, 9); // 1 start + max 8 requirements
    assert.equal(reqFlow.edgeCount, 8);
    assert.ok(reqFlow.svg.includes("REQ-001"));
    assert.ok(!reqFlow.svg.includes("REQ-009"));

    ws.dispose({discardHistory: true});
});

test("v1.8.0 Spec Pro: buildAgentPromptBundle() & buildProjectContextBundle()", () => {
    const ws = new Workspace({actor: "v18-bundle-tester"});
    const office = createOffice(ws);

    const proj = office.createProject({
        id: "proj-sdd-hub",
        key: "SDD",
        name: "Spec-Driven Dev Hub v1.8",
        description: "Multi-spec project with constitution guardrails and 6-app live assets",
        status: "in_progress",
        owner: "김지훈",
        targetRelease: "2026-Q4",
        constitution: [
            "Never break CRDT non-empty root container invariant",
            "All public SDK mutations must have deterministic unit tests",
        ],
        nonGoals: ["Third-party Jira webhook sync is deferred to v1.9"],
    });

    // Companion assets
    ws.createUnit({id: "sheet-sdd-kpi", kind: "sheet", title: "SDD KPI Model"});
    office.sheet("sheet-sdd-kpi").setCell("A1", "Readiness Target", {bold: true});
    office.sheet("sheet-sdd-kpi").setCell("B1", 95);
    office.db("db-sdd-tasks").ensureInitialized();

    // Spec 1: PRD with 2 active REQs (1 verified, 1 ready)
    const prd = office.spec("spec-sdd-prd");
    prd.applyTemplate("prd", {
        projectId: proj.id,
        specKey: "PRD-01",
        title: "Spec Pro Core Engine",
        owner: "김지훈",
        targetRelease: "v1.8",
    });
    prd.setHeader({summary: "SDD 워크플로우와 에이전트 번들 생성 엔진", priority: "P0", status: "in_review"});
    prd.upsertSection({sectionKey: "overview", body: "기획서에서 바로 코딩 에이전트로 넘길 수 있는 SDD 번들을 제공합니다."});
    prd.upsertSection({sectionKey: "goals_kpis", body: "목표 Readiness 95% 달성 ({{sheet-sdd-kpi!B1}})"});
    prd.upsertRequirement({
        reqId: "REQ-001",
        title: "Ambiguity Linter 구현",
        userStory: "PM으로서 모호한 표현을 자동 감지하고 싶다.",
        priority: "P0",
        status: "verified",
        owner: "박도윤",
        acceptanceCriteria: [{id: "ac-1", text: "Given 모호한 용어 입력 / When lint 실행 / Then SPEC_AMBIGUOUS_LANGUAGE 반환", done: true}],
    });
    prd.upsertRequirement({
        reqId: "REQ-002",
        title: "Flow -> Board 원클릭 합성",
        userStory: "디자이너로서 유저 플로우를 보드로 자동 생성하고 싶다.",
        priority: "P1",
        status: "ready",
        owner: "이서연",
        acceptanceCriteria: [{id: "ac-1", text: "Given user_flows 작성 / When generateFlowBoard 호출 / Then SVG 보드 임베드 생성", done: false}],
    });
    prd.upsertDecision({
        title: "Slide Schema 기반 Board 통합",
        decision: "BoardFacade가 OFFICE_SLIDE_SCHEMA를 재사용한다.",
        status: "accepted",
    });
    prd.addEmbed({
        sectionId: "sec-goals_kpis",
        targetKind: "sheet",
        targetUnitId: "sheet-sdd-kpi",
        viewMode: "kpi_card",
        title: "SDD KPI Model",
        config: {range: "A1:B2"},
    });
    prd.syncToDatabase("db-sdd-tasks");
    prd.refreshEmbeds();

    // Spec 2: UX Spec in same project with 2 active REQs (1 verified, 1 in_progress)
    const ux = office.spec("spec-sdd-ux");
    ux.applyTemplate("ux_spec", {
        projectId: proj.id,
        specKey: "UX-01",
        title: "Clarification Queue UI",
        owner: "이서연",
        targetRelease: "v1.8",
    });
    ux.upsertSection({sectionKey: "user_flows", body: "1. 질문 선택\n2. 답변 입력\n3. Readiness 갱신"});
    ux.upsertRequirement({
        reqId: "REQ-001",
        title: "질문 카드 정렬",
        priority: "P0",
        status: "verified",
        acceptanceCriteria: [{id: "ac-1", text: "에러 우선 정렬", done: true}],
    });
    ux.upsertRequirement({
        reqId: "REQ-002",
        title: "인라인 답변 반영",
        priority: "P1",
        status: "in_progress",
        acceptanceCriteria: [{id: "ac-1", text: "답변 시 즉시 CRDT 저장", done: false}],
    });
    const flowBoard = ux.generateFlowBoard();

    // Test buildAgentPromptBundle (with MCP instructions)
    const bundleWithMcp: SpecAgentPromptBundle = prd.buildAgentPromptBundle({includeMcpInstructions: true});
    assert.ok(bundleWithMcp.markdown.includes("Project Constitution (Non-Negotiable Guardrails)"));
    assert.ok(bundleWithMcp.markdown.includes("Never break CRDT non-empty root container invariant"));
    assert.ok(bundleWithMcp.markdown.includes("Third-party Jira webhook sync is deferred to v1.9"));
    assert.ok(bundleWithMcp.markdown.includes("PRD-01"));
    assert.ok(bundleWithMcp.markdown.includes("REQ-001"));
    assert.ok(bundleWithMcp.markdown.includes("Given 모호한 용어 입력"));
    assert.ok(bundleWithMcp.markdown.includes("DEC-01"));
    assert.ok(bundleWithMcp.markdown.includes("sheet-sdd-kpi"));
    assert.ok(bundleWithMcp.markdown.includes("office_connect"));
    assert.ok(bundleWithMcp.markdown.includes("spec_req_sync_db"));
    assert.ok(bundleWithMcp.markdown.includes("worktree_propose"));
    assert.equal((bundleWithMcp.json.spec as Record<string, unknown>).specKey, "PRD-01");
    assert.ok(Array.isArray(bundleWithMcp.json.mcpVerificationLoop));

    // Test buildAgentPromptBundle without MCP instructions
    const bundleNoMcp = prd.buildAgentPromptBundle({includeMcpInstructions: false});
    assert.ok(!bundleNoMcp.markdown.includes("MCP Verification Loop"));
    assert.equal(bundleNoMcp.json.mcpVerificationLoop, undefined);

    // Test buildProjectContextBundle across both specs (2 verified / 4 total = 50%)
    const projBundle: ProjectContextBundle = buildProjectContextBundle(ws, proj.id);
    assert.equal(projBundle.project?.id, proj.id);
    assert.equal(projBundle.specs.length, 2);
    assert.equal(projBundle.aggregateReqCompletion, 50);
    assert.ok(projBundle.specs.some(s => s.specKey === "PRD-01" && s.reqTotal === 2 && s.reqVerified === 1));
    assert.ok(projBundle.specs.some(s => s.specKey === "UX-01" && s.templateKind === "ux_spec" && s.reqVerified === 1));
    assert.ok(projBundle.linkedAssets.some(a => a.unitId === "sheet-sdd-kpi" && a.kind === "sheet"));
    assert.ok(projBundle.linkedAssets.some(a => a.unitId === "db-sdd-tasks" && a.kind === "database"));
    assert.ok(projBundle.linkedAssets.some(a => a.unitId === flowBoard.boardUnitId && a.kind === "board"));
    assert.ok(projBundle.markdown.includes("Never break CRDT non-empty root container invariant"));
    assert.ok(projBundle.markdown.includes("50%"));

    // Unknown project returns safe empty bundle
    const missing = buildProjectContextBundle(ws, "proj-does-not-exist");
    assert.equal(missing.project, null);
    assert.equal(missing.specs.length, 0);
    assert.equal(missing.aggregateReqCompletion, 0);

    ws.dispose({discardHistory: true});
});
