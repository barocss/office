import test from "node:test";
import assert from "node:assert/strict";
import {DocUnit, Workspace} from "@barocss/office-core";
import {DatabaseFacade, FormFacade} from "../dist/index.js";

test("v1.6.0: Saved Views CRUD (addView / updateView / deleteView) persisted on CRDT db-view nodes", () => {
    const ws = new Workspace({actor: "owner"});
    const unit = ws.createUnit({id: "db-views-test", kind: "database", title: "스프린트 보드"}) as DocUnit;
    const db = new DatabaseFacade(ws, unit);

    db.ensureInitialized();
    const initialViews = db.getSpec().views;
    assert.equal(initialViews.length, 4);

    // Add custom filtered + sorted view
    const created = db.addView({
        id: "view-active-high",
        name: "진행 중 고우선순위",
        type: "table",
        filters: [
            {colId: "c-status", op: "equals", value: "진행 중"},
            {colId: "c-priority", op: "gt", value: 3},
        ],
        sorts: [{colId: "c-budget", dir: "desc"}],
    });
    assert.equal(created.id, "view-active-high");
    assert.equal(created.name, "진행 중 고우선순위");
    assert.equal(created.filters?.length, 2);
    assert.equal(created.sorts?.[0]?.dir, "desc");

    // Verify persisted on native CRDT db-view nodes via a fresh facade instance
    const freshDb = new DatabaseFacade(ws, unit);
    const reloaded = freshDb.getSpec().views.find(v => v.id === "view-active-high");
    assert.ok(reloaded);
    assert.equal(reloaded.name, "진행 중 고우선순위");
    assert.deepEqual(reloaded.filters, [
        {colId: "c-status", op: "equals", value: "진행 중"},
        {colId: "c-priority", op: "gt", value: 3},
    ]);
    assert.deepEqual(reloaded.sorts, [{colId: "c-budget", dir: "desc"}]);

    // Update view
    const afterUpdate = db.updateView("view-active-high", {
        name: "핵심 스프린트 칸반",
        type: "kanban",
        groupByColId: "c-status",
        filters: [{colId: "c-status", op: "contains", value: "진행"}],
    });
    const updatedView = afterUpdate.views.find(v => v.id === "view-active-high");
    assert.equal(updatedView?.name, "핵심 스프린트 칸반");
    assert.equal(updatedView?.type, "kanban");
    assert.equal(updatedView?.groupByColId, "c-status");
    assert.equal(updatedView?.filters?.length, 1);

    // Delete view
    const afterDelete = db.deleteView("view-active-high");
    assert.equal(afterDelete.views.some(v => v.id === "view-active-high"), false);
    assert.equal(afterDelete.views.length, 4);
    assert.equal(unit.readModel().children?.filter(n => n.type === "db-view").length, 4);
});

test("v1.6.0: computeColumnSummaries computes count, nonEmpty, sum, avg, checkedPct, donePct", () => {
    const ws = new Workspace({actor: "owner"});
    const unit = ws.createUnit({id: "db-summary", kind: "database", title: "예산 요약"}) as DocUnit;
    const db = new DatabaseFacade(ws, unit);

    db.addColumn({id: "c-approved", name: "승인", type: "checkbox"});

    db.addRecord(
        {"c-title": "항목 A", "c-status": "완료", "c-priority": 5, "c-budget": 10000, "c-approved": true},
        {id: "rec-a"},
    );
    db.addRecord(
        {"c-title": "항목 B", "c-status": "진행 중", "c-priority": 3, "c-budget": 20000, "c-approved": true},
        {id: "rec-b"},
    );
    db.addRecord(
        {"c-title": "항목 C", "c-status": "완료", "c-priority": 4, "c-budget": 15000, "c-approved": false},
        {id: "rec-c"},
    );
    db.addRecord(
        {"c-title": "", "c-status": "대기", "c-priority": 4, "c-budget": null, "c-approved": false},
        {id: "rec-d"},
    );

    const summaries = db.computeColumnSummaries();
    assert.equal(summaries["c-title"].count, 4);
    assert.equal(summaries["c-title"].nonEmpty, 3);
    assert.equal(summaries["c-title"].sum, null);

    assert.equal(summaries["c-budget"].count, 4);
    assert.equal(summaries["c-budget"].nonEmpty, 3);
    assert.equal(summaries["c-budget"].sum, 45000);
    assert.equal(summaries["c-budget"].avg, 15000);

    assert.equal(summaries["c-priority"].sum, 16);
    assert.equal(summaries["c-priority"].avg, 4);

    assert.equal(summaries["c-status"].donePct, 50); // 2 of 4 are "완료"
    assert.equal(summaries["c-approved"].checkedPct, 50); // 2 of 4 are true
    assert.equal(summaries["c-approved"].donePct, 50);

    // Filtered subset summary
    const doneOnly = db.queryRecords({where: [{colId: "c-status", op: "equals", value: "완료"}]});
    const doneSummary = db.computeColumnSummaries(doneOnly);
    assert.equal(doneSummary["c-budget"].sum, 25000);
    assert.equal(doneSummary["c-budget"].avg, 12500);
    assert.equal(doneSummary["c-status"].donePct, 100);
});

test("v1.6.0: Cross-database Relation & Rollup (count, sum, avg) without breaking OFFICE_DATABASE_SCHEMA", () => {
    const ws = new Workspace({actor: "owner"});
    const tasksUnit = ws.createUnit({id: "db-tasks", kind: "database", title: "세부 태스크"}) as DocUnit;
    const projectsUnit = ws.createUnit({id: "db-projects", kind: "database", title: "프로젝트 포트폴리오"}) as DocUnit;

    const tasksDb = new DatabaseFacade(ws, tasksUnit);
    const projectsDb = new DatabaseFacade(ws, projectsUnit);

    // Seed tasks DB
    tasksDb.addRecord({"c-title": "UI 설계", "c-status": "완료", "c-budget": 4000, "c-priority": 5}, {id: "t-1"});
    tasksDb.addRecord({"c-title": "CRDT 동기화", "c-status": "진행 중", "c-budget": 11000, "c-priority": 4}, {id: "t-2"});
    tasksDb.addRecord({"c-title": "성능 감사", "c-status": "대기", "c-budget": 6000, "c-priority": 3}, {id: "t-3"});

    // Add relation + 3 rollups (count, sum, avg) to projects DB
    const relCol = projectsDb.addColumn({
        id: "c-tasks",
        name: "연결 태스크",
        type: "relation",
        relationUnitId: "db-tasks",
    });
    assert.equal(relCol.type, "relation");
    assert.equal(relCol.relationUnitId, "db-tasks");

    const countCol = projectsDb.addColumn({
        id: "c-task-count",
        name: "태스크 수",
        type: "rollup",
        rollupRelationColId: "c-tasks",
        rollupTargetColId: "c-budget",
        rollupAgg: "count",
    });
    const sumCol = projectsDb.addColumn({
        id: "c-task-budget-sum",
        name: "총 예산",
        type: "rollup",
        rollupRelationColId: "c-tasks",
        rollupTargetColId: "c-budget",
        rollupAgg: "sum",
    });
    const avgCol = projectsDb.addColumn({
        id: "c-task-priority-avg",
        name: "평균 우선순위",
        type: "rollup",
        rollupRelationColId: "c-tasks",
        rollupTargetColId: "c-priority",
        rollupAgg: "avg",
    });

    // Reload via fresh facade to ensure CRDT persistence parsed relation/rollup cleanly
    const reloadedProjects = new DatabaseFacade(ws, projectsUnit);
    const reloadedSpec = reloadedProjects.getSpec();
    const parsedRel = reloadedSpec.columns.find(c => c.id === "c-tasks");
    const parsedSum = reloadedSpec.columns.find(c => c.id === "c-task-budget-sum");
    assert.equal(parsedRel?.type, "relation");
    assert.equal(parsedRel?.relationUnitId, "db-tasks");
    assert.equal(parsedSum?.type, "rollup");
    assert.equal(parsedSum?.rollupRelationColId, "c-tasks");
    assert.equal(parsedSum?.rollupTargetColId, "c-budget");
    assert.equal(parsedSum?.rollupAgg, "sum");

    // Verify resolveRelationTargets
    const targets = reloadedProjects.resolveRelationTargets(parsedRel!);
    assert.deepEqual(targets, [
        {id: "t-1", label: "UI 설계"},
        {id: "t-2", label: "CRDT 동기화"},
        {id: "t-3", label: "성능 감사"},
    ]);

    // Link records in projects DB
    const p1 = reloadedProjects.addRecord(
        {"c-title": "BaroCSS v1.6 출시", "c-status": "진행 중", "c-tasks": ["t-1", "t-2"]},
        {id: "p-1"},
    );
    const p2 = reloadedProjects.addRecord(
        {"c-title": "보안 점검", "c-status": "대기", "c-tasks": "t-3"},
        {id: "p-2"},
    );
    const p3 = reloadedProjects.addRecord(
        {"c-title": "미연결 아이디어", "c-status": "대기", "c-tasks": []},
        {id: "p-3"},
    );

    assert.equal(reloadedProjects.resolveRollupValue(p1, countCol), 2);
    assert.equal(reloadedProjects.resolveRollupValue(p1, sumCol), 15000);
    assert.equal(reloadedProjects.resolveRollupValue(p1, avgCol), 4.5);

    assert.equal(reloadedProjects.resolveRollupValue(p2, countCol), 1);
    assert.equal(reloadedProjects.resolveRollupValue(p2, sumCol), 6000);
    assert.equal(reloadedProjects.resolveRollupValue(p2, avgCol), 3);

    assert.equal(reloadedProjects.resolveRollupValue(p3, countCol), 0);
    assert.equal(reloadedProjects.resolveRollupValue(p3, sumCol), 0);
    assert.equal(reloadedProjects.resolveRollupValue(p3, avgCol), null);

    // Sorting & summary on rollup column
    const sortedByBudget = reloadedProjects.queryRecords({sortBy: {colId: "c-task-budget-sum", dir: "desc"}});
    assert.deepEqual(
        sortedByBudget.map(r => r.id),
        ["p-1", "p-2", "p-3"],
    );

    const rollupSummaries = reloadedProjects.computeColumnSummaries();
    assert.equal(rollupSummaries["c-task-budget-sum"].sum, 21000);
    assert.equal(rollupSummaries["c-task-count"].sum, 3);
});

test("v1.6.0: FormFacade submits directly into a Database unit and supports listResponses & getSummary", () => {
    const ws = new Workspace({actor: "owner"});
    const dbUnit = ws.createUnit({id: "db-leads", kind: "database", title: "고객 리드 CRM"}) as DocUnit;
    const formUnit = ws.createUnit({id: "form-leads", kind: "form", title: "도입 문의 접수"}) as DocUnit;

    const db = new DatabaseFacade(ws, dbUnit);
    db.ensureInitialized();

    const form = new FormFacade(ws, formUnit);
    form.setSpec({
        title: "도입 문의 접수",
        targetDatabaseId: "db-leads",
        fields: [
            {id: "f-company", label: "제목", type: "text", required: true},
            {id: "f-owner", label: "담당자", type: "text"},
            {id: "f-budget", label: "예산", type: "number"},
            {id: "f-score", label: "만족도", type: "rating", required: true},
            {id: "f-channel", label: "유입 경로", type: "select", options: ["웹사이트", "소개", "컨퍼런스"]},
        ],
    });

    const spec = form.getSpec();
    assert.equal(spec.targetDatabaseId, "db-leads");
    assert.equal(spec.targetSheetId, "db-leads");
    assert.equal(form.getTargetKind(), "database");

    // Submit 2 responses directly into db-leads
    const res1 = form.submitResponse({
        "f-company": "Acme Corp 엔터프라이즈 도입",
        "f-owner": "김서연",
        "f-budget": 42000,
        "f-score": 5,
        "f-channel": "웹사이트",
    });
    assert.equal(res1.targetDatabaseId, "db-leads");
    assert.equal(res1.rowIndex, 1);
    assert.ok(res1.recordId);

    const res2 = form.submitResponse({
        "f-company": "Global Tech 파일럿 요청",
        "f-owner": "이준호",
        "f-budget": 18000,
        "f-score": 4,
        "f-channel": "소개",
    });
    assert.equal(res2.rowIndex, 2);

    // Inspect DB records directly
    const dbSpec = db.getSpec();
    assert.equal(dbSpec.records.length, 2);
    // Matched existing DB columns ("제목", "담당자", "예산") & auto-created missing columns ("만족도", "유입 경로") once
    assert.equal(dbSpec.columns.filter(c => c.name === "유입 경로").length, 1);
    assert.equal(dbSpec.records[0].values["c-title"], "Acme Corp 엔터프라이즈 도입");
    assert.equal(dbSpec.records[0].values["c-owner"], "김서연");
    assert.equal(dbSpec.records[0].values["c-budget"], 42000);
    assert.equal(dbSpec.records[0].values["c-status"], "대기"); // Default Kanban stage

    // listResponses & getSummary seamlessly read back from the Database unit
    const responses = form.listResponses();
    assert.equal(responses.length, 2);
    assert.equal(responses[0].answers["f-company"], "Acme Corp 엔터프라이즈 도입");
    assert.equal(responses[1].answers["f-budget"], 18000);

    const summary = form.getSummary();
    assert.equal(summary.totalResponses, 2);
    const budgetStat = summary.fieldStats.find(s => s.fieldId === "f-budget");
    const scoreStat = summary.fieldStats.find(s => s.fieldId === "f-score");
    assert.equal(budgetStat?.sum, 60000);
    assert.equal(budgetStat?.average, 30000);
    assert.equal(scoreStat?.average, 4.5);
});
