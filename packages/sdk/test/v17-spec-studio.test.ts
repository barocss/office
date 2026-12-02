import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {
    FORM_TEMPLATES,
    SPEC_TEMPLATES,
    SpecFacade,
    buildTraceabilityGraph,
    createOffice,
    createOfficeWorktree,
    exportWorkspaceSnapshot,
    importWorkspaceSnapshot,
} from "../dist/index.js";
import type {NotebookParam} from "../dist/index.js";

test("v1.7.0 Spec Studio: Workspace CRDT project CRUD and linking", () => {
    const ws = new Workspace({actor: "spec-proj-tester"});
    const office = createOffice(ws);

    const proj = office.createProject({
        id: "proj-alpha",
        key: "ALP",
        name: "Alpha Launch",
        description: "Core Q4 release hub",
        status: "planning",
        owner: "Kim PM",
        targetRelease: "2026-Q4",
        color: "#2563eb",
    });
    assert.equal(proj.id, "proj-alpha");
    assert.equal(proj.key, "ALP");
    assert.equal(proj.status, "planning");
    assert.equal(office.listProjects().length, 1);
    assert.equal(office.listProjects("planning").length, 1);
    assert.equal(office.listProjects("launched").length, 0);

    ws.linkUnitToProject("proj-alpha", "sheet-kpi");
    ws.linkUnitToProject("proj-alpha", "db-tasks");
    ws.linkUnitToProject("proj-alpha", "sheet-kpi"); // idempotent
    const fetched = ws.getProject("proj-alpha");
    assert.deepEqual(fetched?.linkedUnitIds, ["sheet-kpi", "db-tasks"]);

    ws.updateProject("proj-alpha", {status: "in_progress", primarySpecId: "spec-alpha"});
    assert.equal(ws.getProject("proj-alpha")?.status, "in_progress");
    assert.equal(ws.getProject("proj-alpha")?.primarySpecId, "spec-alpha");

    ws.unlinkUnitFromProject("proj-alpha", "sheet-kpi");
    assert.deepEqual(ws.getProject("proj-alpha")?.linkedUnitIds, ["db-tasks"]);

    assert.equal(ws.deleteProject("proj-alpha"), true);
    assert.equal(ws.getProject("proj-alpha"), null);
    assert.equal(office.listProjects().length, 0);
});

test("v1.7.0 Spec Studio: 4 standardized templates (prd/rfc/proposal/gtm) and full entity CRUD", () => {
    const ws = new Workspace({actor: "spec-crud-tester"});
    const office = createOffice(ws);

    // Verify re-exports from Wave 1A & 2B + Spec templates
    assert.equal(Object.keys(SPEC_TEMPLATES).sort().join(","), "gtm,prd,proposal,rfc,ux_spec");
    assert.ok(Array.isArray(FORM_TEMPLATES) && FORM_TEMPLATES.length >= 4);
    const paramCheck: NotebookParam = {id: "p1", name: "region", label: "Region", kind: "text", value: "KR"};
    assert.equal(paramCheck.name, "region");

    const proj = office.createProject({id: "proj-core", name: "Core Platform"});
    ws.createUnit({id: "sheet-metrics", kind: "sheet", title: "KPI Sheet"});

    const spec = office.spec("spec-core");
    assert.ok(spec instanceof SpecFacade);
    assert.equal(spec.isNativeSpecSchema, true);
    assert.equal(ws.getUnitMeta("spec-core")?.kind, "spec");

    // Auto-initializes default PRD on first getSpec()
    const autoInit = spec.getSpec();
    assert.equal(autoInit.header.templateKind, "prd");
    assert.equal(autoInit.sections.length, SPEC_TEMPLATES.prd.sections.length);
    assert.equal(autoInit.signoffs.length, SPEC_TEMPLATES.prd.defaultSignoffRoles.length);

    // Apply each template cleanly
    for (const kind of ["rfc", "proposal", "gtm", "prd"] as const) {
        const applied = spec.applyTemplate(kind, {
            projectId: proj.id,
            title: `Test ${kind.toUpperCase()}`,
            owner: "Alex",
            targetRelease: "v1.7",
        });
        assert.equal(applied.header.templateKind, kind);
        assert.equal(applied.header.title, `Test ${kind.toUpperCase()}`);
        assert.equal(applied.sections.length, SPEC_TEMPLATES[kind].sections.length);
        assert.equal(applied.signoffs.length, SPEC_TEMPLATES[kind].defaultSignoffRoles.length);
    }

    // Header update
    const updatedHeader = spec.setHeader({
        summary: "Unified CRDT planning spec",
        priority: "P0",
        status: "in_review",
        tags: ["core", "v1.7"],
    });
    assert.equal(updatedHeader.priority, "P0");
    assert.equal(updatedHeader.status, "in_review");
    assert.deepEqual(updatedHeader.tags, ["core", "v1.7"]);

    // Section upsert & remove
    const customSec = spec.upsertSection({title: "부록 (Appendix)", body: "참고 자료 목록", required: false});
    assert.ok(customSec.sectionId.startsWith("sec-"));
    const updatedOverview = spec.upsertSection({sectionKey: "overview", body: "고객 문제 정의 본문"});
    assert.equal(updatedOverview.body, "고객 문제 정의 본문");
    assert.equal(spec.removeSection(customSec.sectionId), true);
    assert.equal(spec.removeSection("non-existent"), false);

    // Requirement CRUD with auto REQ-001, REQ-002 assignment
    const r1 = spec.upsertRequirement({
        title: "CRDT 실시간 동시 편집",
        priority: "P0",
        status: "ready",
        owner: "Dev A",
        userStory: "사용자로서 충돌 없이 기획서를 동시 편집하고 싶다.",
        acceptanceCriteria: [{id: "ac-1", text: "동시 편집 후 데이터 유실 0건", done: true}],
    });
    const r2 = spec.upsertRequirement({
        title: "모바일 뷰어 지원",
        priority: "P2",
        status: "draft",
    });
    assert.equal(r1.reqId, "REQ-001");
    assert.equal(r2.reqId, "REQ-002");
    const r1Updated = spec.upsertRequirement({reqId: "REQ-001", status: "in_progress"});
    assert.equal(r1Updated.status, "in_progress");
    assert.equal(spec.removeRequirement("REQ-002"), true);
    const r3 = spec.upsertRequirement({title: "감사 로그 내보내기"});
    assert.equal(r3.reqId, "REQ-002"); // max existing is REQ-001 -> next is REQ-002

    // Embed CRUD + auto-link to project
    const emb = spec.addEmbed({
        sectionId: "sec-goals_kpis",
        targetKind: "sheet",
        targetUnitId: "sheet-metrics",
        viewMode: "kpi_card",
        title: "핵심 KPI",
        caption: "실시간 매출",
        config: {range: "A1:B4"},
    });
    assert.ok(ws.getProject(proj.id)?.linkedUnitIds.includes("sheet-metrics"));
    const embUpdated = spec.updateEmbed(emb.embedId, {caption: "업데이트된 설명"});
    assert.equal(embUpdated?.caption, "업데이트된 설명");
    assert.equal(spec.removeEmbed(emb.embedId), true);
    assert.equal(spec.updateEmbed(emb.embedId, {caption: "x"}), null);

    // Decision CRUD with auto DEC-01, DEC-02 assignment
    const d1 = spec.upsertDecision({
        title: "Flat 1D 스키마 채택",
        context: "인덱스 충돌 방지",
        decision: "엔티티 ID 기반 Flat 노드 사용",
        alternatives: ["중첩 트리"],
        status: "accepted",
    });
    const d2 = spec.upsertDecision({title: "승인 게이트 정책", status: "proposed"});
    assert.equal(d1.decisionId, "DEC-01");
    assert.ok(d1.decidedAt.length > 0);
    assert.equal(d2.decisionId, "DEC-02");
    assert.equal(spec.removeDecision("DEC-02"), true);

    // Markdown export contains header, sections, requirements, decisions, signoffs
    const md = spec.exportMarkdown();
    assert.ok(md.includes("# Test PRD"));
    assert.ok(md.includes("REQ-001"));
    assert.ok(md.includes("DEC-01"));
    assert.ok(md.includes("## 승인 현황 (Sign-offs)"));
});

test("v1.7.0 Spec Studio: CRDT revision stale-signoff detection across sequential approvals & post-approval edits", () => {
    const ws = new Workspace({actor: "signoff-tester"});
    const office = createOffice(ws);
    const spec = office.spec("spec-gov");

    spec.applyTemplate("prd", {title: "Governance Test", owner: "PM", targetRelease: "v1.7"});
    spec.upsertSection({sectionKey: "overview", body: "Initial problem statement"});

    // Sequential approvals by PM and Design without content edits in between must NOT mark PM stale
    const pmSignoff = spec.setSignoff({role: "PM", reviewer: "Alice", status: "approved", comment: "LGTM"});
    assert.ok(pmSignoff.signedRevision > 0);
    assert.equal(spec.lint().staleSignoffIds.length, 0);

    const designSignoff = spec.setSignoff({role: "Design", reviewer: "Bob", status: "approved"});
    assert.ok(designSignoff.signedRevision >= pmSignoff.signedRevision);
    assert.equal(spec.lint().staleSignoffIds.length, 0);

    // Now edit a section AFTER approvals -> both PM and Design become STALE!
    spec.upsertSection({sectionKey: "overview", body: "Scope changed significantly after approval!"});
    const lintAfterEdit = spec.lint();
    assert.ok(lintAfterEdit.staleSignoffIds.includes(pmSignoff.signoffId));
    assert.ok(lintAfterEdit.staleSignoffIds.includes(designSignoff.signoffId));
    assert.ok(lintAfterEdit.issues.some(i => i.code === "SPEC_STALE_SIGNOFF"));
    assert.equal(lintAfterEdit.ok, false);

    // Eng approves AFTER the scope change -> Eng is fresh, while PM & Design remain stale!
    const engSignoff = spec.setSignoff({role: "Eng", reviewer: "Charlie", status: "approved"});
    const lintAfterEng = spec.lint();
    assert.ok(!lintAfterEng.staleSignoffIds.includes(engSignoff.signoffId));
    assert.ok(lintAfterEng.staleSignoffIds.includes(pmSignoff.signoffId));
    assert.ok(lintAfterEng.staleSignoffIds.includes(designSignoff.signoffId));

    // Re-approving PM & Design clears all stale signoffs
    spec.setSignoff({role: "PM", reviewer: "Alice", status: "approved", comment: "Re-approved"});
    spec.setSignoff({role: "Design", reviewer: "Bob", status: "approved"});
    assert.equal(spec.lint().staleSignoffIds.length, 0);
});

test("v1.7.0 Spec Studio: lint() 5-domain readiness score (0..100), all lint codes, and autoFixMissingSections()", () => {
    const ws = new Workspace({actor: "lint-tester"});
    const office = createOffice(ws);

    ws.createUnit({id: "sheet-kpi", kind: "sheet", title: "KPI Sheet"});
    office.sheet("sheet-kpi").setCell("B2", 145000000, {numberFormat: "currency"});
    ws.createUnit({id: "board-arch", kind: "board", title: "Architecture Board"});

    const spec = office.spec("spec-lint");
    spec.applyTemplate("prd", {title: "Readiness Spec"});

    // Remove a required section to trigger SPEC_MISSING_REQUIRED_SECTION
    assert.equal(spec.removeSection("sec-rollout_risks"), true);
    // Add broken embed + req without AC + unresolved decision
    spec.addEmbed({targetKind: "sheet", targetUnitId: "missing-unit", viewMode: "kpi_card", title: "Broken"});
    spec.upsertRequirement({title: "Unlinked req without AC"});
    spec.upsertDecision({title: "Open decision", status: "proposed"});

    const initial = spec.lint();
    const codes = new Set(initial.issues.map(i => i.code));
    assert.ok(codes.has("SPEC_MISSING_META"));
    assert.ok(codes.has("SPEC_MISSING_REQUIRED_SECTION"));
    assert.ok(codes.has("SPEC_EMPTY_SECTION"));
    assert.ok(codes.has("SPEC_EMPTY_KPI_TARGET"));
    assert.ok(codes.has("SPEC_REQ_NO_AC"));
    assert.ok(codes.has("SPEC_REQ_UNLINKED_TASK"));
    assert.ok(codes.has("SPEC_BROKEN_EMBED"));
    assert.ok(codes.has("SPEC_UNRESOLVED_DECISION"));
    assert.ok(codes.has("SPEC_PENDING_SIGNOFF"));
    assert.equal(initial.ok, false);
    assert.ok(initial.readinessScore < 50);

    // Auto-fix missing required sections
    const fixedCount = spec.autoFixMissingSections();
    assert.equal(fixedCount, 1);
    assert.equal(spec.autoFixMissingSections(), 0); // idempotent

    // Fix every domain to achieve 100/100 readiness!
    spec.setHeader({
        summary: "완벽한 준비 상태의 기획서",
        owner: "김PM",
        targetRelease: "2026-Q4",
    });
    for (const sec of spec.getSpec().sections) {
        if (sec.sectionKey === "goals_kpis") {
            spec.upsertSection({sectionId: sec.sectionId, body: "목표 매출 {{sheet-kpi!B2}} 달성 및 전환율 +20%"});
        } else {
            spec.upsertSection({sectionId: sec.sectionId, body: `${sec.title} 상세 작성 완료.`});
        }
    }

    // Before syncing bindings -> SPEC_STALE_BINDING appears
    assert.ok(spec.lint().issues.some(i => i.code === "SPEC_STALE_BINDING"));
    office.syncBindings("spec-lint");
    assert.ok(!spec.lint().issues.some(i => i.code === "SPEC_STALE_BINDING"));

    // Remove broken embed and add 2 valid embeds
    const brokenEmb = spec.getSpec().embeds[0];
    spec.removeEmbed(brokenEmb.embedId);
    spec.addEmbed({targetKind: "sheet", targetUnitId: "sheet-kpi", viewMode: "kpi_card", title: "KPI"});
    spec.addEmbed({targetKind: "board", targetUnitId: "board-arch", viewMode: "svg", title: "Arch"});

    // Add AC + userStory to REQ-001 and sync to Database
    spec.upsertRequirement({
        reqId: "REQ-001",
        owner: "박엔지니어",
        userStory: "사용자로서 100% 검증된 기획을 원한다.",
        acceptanceCriteria: [{id: "ac-1", text: "모든 테스트 통과", done: true}],
    });
    spec.syncToDatabase("db-lint-tasks");

    // Resolve decision and approve all required signoffs
    spec.upsertDecision({decisionId: "DEC-01", status: "accepted", decision: "승인됨"});
    spec.setSignoff({role: "PM", reviewer: "김PM", status: "approved"});
    spec.setSignoff({role: "Design", reviewer: "이디자이너", status: "approved"});
    spec.setSignoff({role: "Eng", reviewer: "박엔지니어", status: "approved"});
    spec.setSignoff({role: "QA", reviewer: "최QA", status: "approved"});

    const perfect = spec.lint();
    assert.equal(perfect.ok, true);
    assert.equal(perfect.errorCount, 0);
    assert.equal(perfect.warningCount, 0);
    assert.equal(perfect.breakdown.structure, 25);
    assert.equal(perfect.breakdown.metrics, 20);
    assert.equal(perfect.breakdown.requirements, 25);
    assert.equal(perfect.breakdown.traceability, 15);
    assert.equal(perfect.breakdown.governance, 15);
    assert.equal(perfect.readinessScore, 100);
});

test("v1.7.0 Spec Studio: syncToDatabase() bidirectional REQ↔Database sync", () => {
    const ws = new Workspace({actor: "db-sync-tester"});
    const office = createOffice(ws);
    const proj = office.createProject({id: "proj-sync", name: "Sync Project"});

    const spec = office.spec("spec-sync");
    spec.applyTemplate("prd", {projectId: proj.id, title: "DB Sync PRD"});
    spec.upsertRequirement({
        title: "검색 인덱스 구축",
        priority: "P0",
        status: "ready",
        owner: "박도윤",
    });
    spec.upsertRequirement({
        title: "실시간 랭킹 튜닝",
        priority: "P1",
        status: "in_progress",
        owner: "이서연",
    });
    spec.upsertRequirement({
        title: "제외된 기능 (Cut)",
        priority: "P2",
        status: "cut",
    });

    // 1. Initial sync creates 2 DB records (skipping cut requirement) and links them back
    const res1 = spec.syncToDatabase("db-roadmap");
    assert.equal(res1.dbUnitId, "db-roadmap");
    assert.equal(res1.createdCount, 2);
    assert.equal(res1.updatedCount, 0);
    assert.deepEqual(res1.syncedReqIds, ["REQ-001", "REQ-002"]);

    const dbSpec = office.db("db-roadmap").getSpec();
    assert.equal(dbSpec.records.length, 2);
    assert.ok(dbSpec.columns.some(c => c.id === "c-spec-id"));
    assert.ok(dbSpec.columns.some(c => c.id === "c-req-id"));
    assert.ok(dbSpec.columns.some(c => c.id === "c-project-id"));

    const afterSync1 = spec.getSpec();
    const req1 = afterSync1.requirements.find(r => r.reqId === "REQ-001")!;
    assert.equal(req1.linkedDbUnitId, "db-roadmap");
    assert.ok(req1.linkedDbRecordId.length > 0);
    assert.equal(afterSync1.header.linkedDbUnitId, "db-roadmap");
    assert.ok(ws.getProject(proj.id)?.linkedUnitIds.includes("db-roadmap"));

    // 2. Bidirectional pull: move REQ-001 record to "완료" inside Database -> sync pulls "verified" back to Spec!
    office.db("db-roadmap").updateRecord(req1.linkedDbRecordId, {"c-status": "완료"});
    const res2 = spec.syncToDatabase("db-roadmap");
    assert.equal(res2.createdCount, 0);
    assert.equal(res2.updatedCount, 2);
    assert.equal(spec.getSpec().requirements.find(r => r.reqId === "REQ-001")?.status, "verified");

    // 3. Bidirectional push: update REQ-002 status in Spec to "implemented" -> sync pushes "검토" to DB!
    spec.upsertRequirement({reqId: "REQ-002", status: "implemented"});
    spec.syncToDatabase("db-roadmap");
    const req2 = spec.getSpec().requirements.find(r => r.reqId === "REQ-002")!;
    const dbRec2 = office.db("db-roadmap").getSpec().records.find(r => r.id === req2.linkedDbRecordId);
    assert.equal(dbRec2?.values["c-status"], "검토");
});

test("v1.7.0 Spec Studio: generateDeck() synthesizes 4-slide executive deck & resolves live bindings", () => {
    const ws = new Workspace({actor: "deck-gen-tester"});
    const office = createOffice(ws);

    ws.createUnit({id: "sheet-q4-rev", kind: "sheet", title: "Q4 매출 시트"});
    office.sheet("sheet-q4-rev").setCell("B5", 250000000, {numberFormat: "currency"});

    const spec = office.spec("spec-deck");
    spec.applyTemplate("prd", {title: "경영진 보고용 PRD", owner: "김PM", targetRelease: "2026-Q4"});
    spec.setHeader({summary: "핵심 제품 전략 요약", priority: "P0"});
    spec.upsertSection({sectionKey: "overview", body: "기존 수작업 보고서 프로세스의 비효율 제거"});
    spec.upsertSection({sectionKey: "goals_kpis", body: "목표 매출 {{sheet-q4-rev!B5}} 달성"});
    spec.upsertRequirement({
        title: "원클릭 경영진 덱 합성",
        priority: "P0",
        status: "implemented",
        owner: "이서연",
        acceptanceCriteria: [{id: "ac-1", text: "4장 슬라이드 자동 생성", done: true}],
    });
    spec.upsertDecision({title: "슬라이드 표준 레이아웃", decision: "4장 구조 표준화", status: "accepted"});

    const gen1 = spec.generateDeck("slide-exec-out", {replace: true});
    assert.equal(gen1.slideUnitId, "slide-exec-out");
    assert.equal(gen1.slideCount, 4);
    assert.equal(spec.getSpec().header.linkedDeckUnitId, "slide-exec-out");

    const slides = office.slide("slide-exec-out").listSlides();
    assert.equal(slides.length, 4);
    assert.equal(slides[0].title, "경영진 보고용 PRD");
    assert.equal(slides[1].title, "문제 정의 및 핵심 KPI");
    assert.equal(slides[2].title, "핵심 요구사항");
    assert.equal(slides[3].title, "의사결정 및 승인 현황");

    // Verify live {{sheet-q4-rev!B5}} binding was resolved on Slide 2!
    const kpiCard = slides[1].objects.find(o => (o.label ?? "").includes("sheet-q4-rev!B5"));
    assert.ok(kpiCard?.label?.includes("=> ₩250,000,000"));

    // Replacing existing deck keeps slide count at 4
    const gen2 = spec.generateDeck("slide-exec-out", {replace: true});
    assert.equal(gen2.slideCount, 4);
});

test("v1.7.0 Spec Studio: seedSamplePrd(), live bindings (sheet + notebook) inside spec-section, and 6-app TraceabilityGraph", () => {
    const ws = new Workspace({actor: "trace-tester"});
    const office = createOffice(ws);

    // Create all 6 companion workspace units
    ws.createUnit({id: "sheet-q4-rev", kind: "sheet", title: "Q4 매출 모델"});
    office.sheet("sheet-q4-rev").setCell("B5", 145000000, {numberFormat: "currency"});
    office.db("db-roadmap").ensureInitialized();
    const nb = office.notebook("nb-q4-analysis");
    nb.getSpec();
    nb.updateCell("cell-q4-sql", {
        name: "q4_products",
        type: "js",
        source: "return 42;",
    });
    nb.runCell("cell-q4-sql");
    ws.createUnit({id: "board-strategy", kind: "board", title: "전략 보드"});
    ws.createUnit({id: "slide-exec", kind: "slide", title: "경영진 덱"});
    office.form("form-q4-feedback").setSpec({title: "Q4 피드백 설문", targetSheetId: "sheet-q4-rev"});

    // Seed rich Korean sample PRD linked to all 6 units
    const spec = office.spec("spec-q4-hub");
    const seeded = spec.seedSamplePrd();
    assert.equal(seeded.header.title, "Q4 AI 검색 및 멀티앱 기획 허브 고도화");
    assert.equal(seeded.requirements.length, 4);
    assert.equal(seeded.embeds.length, 6);
    assert.equal(seeded.decisions.length, 2);

    // Sync bindings inside spec-section -> resolves BOTH {{sheet-q4-rev!B5}} AND {{nb-q4-analysis!q4_products}}!
    const bindingReport = office.syncBindings("spec-q4-hub");
    assert.equal(bindingReport.totalBindings, 2);
    assert.equal(bindingReport.updatedCount, 2);
    assert.equal(bindingReport.errorCount, 0);
    const kpiSec = spec.getSpec().sections.find(s => s.sectionKey === "goals_kpis")!;
    assert.ok(kpiSec.body.includes("{{sheet-q4-rev!B5 => ₩145,000,000}}"));
    assert.ok(kpiSec.body.includes("{{nb-q4-analysis!q4_products => 42}}"));

    // Sync requirements to db-roadmap so REQ↔DB edges appear too
    spec.syncToDatabase("db-roadmap");

    // Build bidirectional traceability graph across all 6 companion apps!
    const graph = office.traceabilityGraph();
    const graphDirect = buildTraceabilityGraph(ws);
    assert.equal(graph.edges.length, graphDirect.edges.length);

    const expectedCompanionIds = [
        "sheet-q4-rev",
        "db-roadmap",
        "nb-q4-analysis",
        "board-strategy",
        "slide-exec",
        "form-q4-feedback",
    ];
    for (const targetId of expectedCompanionIds) {
        const backlinks = graph.backlinksByUnitId[targetId] ?? [];
        assert.ok(
            backlinks.some(e => e.fromUnitId === "spec-q4-hub"),
            `Expected backlink from spec-q4-hub to ${targetId}`,
        );
    }
    assert.ok(graph.edges.some(e => e.relation === "spec_embed" && e.toUnitId === "board-strategy"));
    assert.ok(graph.edges.some(e => e.relation === "req_db_record" && e.toUnitId === "db-roadmap"));
    assert.ok(graph.edges.some(e => e.relation === "live_binding" && e.toUnitId === "sheet-q4-rev"));
    assert.ok(graph.edges.some(e => e.relation === "live_binding" && e.toUnitId === "nb-q4-analysis"));
});

test("v1.7.0 Spec Studio: OfficeWorktree clone/diff/merge & snapshot round-trip for kind='spec'", () => {
    const ws = new Workspace({actor: "wt-spec-tester"});
    const office = createOffice(ws);
    const spec = office.spec("spec-wt");
    spec.applyTemplate("rfc", {title: "CRDT Sync RFC", owner: "Park", targetRelease: "v1.7"});
    spec.upsertRequirement({title: "Base Req", priority: "P0"});

    // Branch worktree, edit spec in shadow workspace, inspect diff, and merge back
    const wt = createOfficeWorktree(ws, {title: "AI RFC Refinement", author: "ai-architect"});
    wt.sdk.spec("spec-wt").upsertSection({sectionKey: "architecture", body: "Shadow architecture design"});
    wt.sdk.spec("spec-wt").upsertRequirement({title: "Shadow Added Req", priority: "P1"});

    const diff = wt.diff();
    const specDiff = diff.unitDiffs.find(d => d.unitId === "spec-wt");
    assert.ok(specDiff, "Expected worktree diff for spec-wt");
    assert.equal(specDiff.kind, "spec");
    assert.ok(specDiff.summary.includes("+1"));

    // Live workspace is untouched before merge
    assert.equal(office.spec("spec-wt").getSpec().requirements.length, 1);

    const merged = wt.mergeInto(ws);
    assert.deepEqual(merged.mergedUnits, ["spec-wt"]);
    assert.equal(office.spec("spec-wt").getSpec().requirements.length, 2);
    assert.equal(
        office.spec("spec-wt").getSpec().sections.find(s => s.sectionKey === "architecture")?.body,
        "Shadow architecture design",
    );

    // Snapshot round-trip preserves spec nodes cleanly
    const snap = exportWorkspaceSnapshot(ws);
    const ws2 = new Workspace({actor: "restored-tester"});
    importWorkspaceSnapshot(ws2, snap);
    const restoredSpec = createOffice(ws2).spec("spec-wt").getSpec();
    assert.equal(restoredSpec.header.templateKind, "rfc");
    assert.equal(restoredSpec.requirements.length, 2);
});
