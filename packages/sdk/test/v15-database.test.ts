import test from "node:test";
import assert from "node:assert/strict";
import {DocUnit, Workspace} from "@barocss/office-core";
import {DatabaseFacade} from "../dist/index.js";

test("v1.5.0: Relational Database (Bases v2) — default spec, native CRDT columns/records, queries, CSV & sample seeding", () => {
    const ws = new Workspace({actor: "owner"});
    const unit = ws.createUnit({id: "db-roadmap", kind: "database", title: "Q4 제품 로드맵"}) as DocUnit;
    const db = new DatabaseFacade(ws, unit);

    assert.equal(db.id, "db-roadmap");
    assert.equal(db.isNativeDatabaseSchema, true);

    // 1. Default spec before first mutation
    const initial = db.getSpec();
    assert.equal(initial.title, "Q4 제품 로드맵");
    assert.equal(initial.columns.length, 7);
    assert.deepEqual(
        initial.columns.map(c => c.name),
        ["제목", "상태", "담당자", "시작일", "마감일", "우선순위", "예산"],
    );
    assert.deepEqual(
        initial.views.map(v => v.type),
        ["table", "kanban", "timeline", "calendar"],
    );
    assert.equal(initial.records.length, 0);

    // 2. Header update initializes CRDT nodes and updates workspace meta title
    const afterHeader = db.setHeader({
        title: "2026 Product Roadmap & CRM",
        description: "실시간 CRDT 기반 제품 일정 및 예산 관리",
    });
    assert.equal(afterHeader.title, "2026 Product Roadmap & CRM");
    assert.equal(afterHeader.description, "실시간 CRDT 기반 제품 일정 및 예산 관리");
    assert.equal(ws.getUnitMeta("db-roadmap")?.title, "2026 Product Roadmap & CRM");

    const nodesAfterInit = unit.readModel().children ?? [];
    assert.ok(nodesAfterInit.some(n => n.type === "db-header"));
    assert.equal(nodesAfterInit.filter(n => n.type === "db-column").length, 7);
    assert.equal(nodesAfterInit.filter(n => n.type === "db-view").length, 4);

    // 3. Column CRUD (addColumn / updateColumn / removeColumn)
    const tagCol = db.addColumn({
        id: "c-tags",
        name: "태그",
        type: "multi_select",
        options: ["코어", "AI", "UI"],
        width: 900, // clamped to 600
    });
    assert.equal(tagCol.id, "c-tags");
    assert.equal(tagCol.width, 600);

    const checkCol = db.addColumn({
        id: "c-verified",
        name: "검증 완료",
        type: "checkbox",
        width: 20, // clamped to 60
    });
    assert.equal(checkCol.width, 60);

    const updatedColSpec = db.updateColumn("c-tags", {
        name: "라벨",
        options: ["코어", "AI", "UI", "보안"],
        width: 180,
    });
    const foundTagCol = updatedColSpec.columns.find(c => c.id === "c-tags");
    assert.equal(foundTagCol?.name, "라벨");
    assert.equal(foundTagCol?.width, 180);
    assert.deepEqual(foundTagCol?.options, ["코어", "AI", "UI", "보안"]);

    // 4. Record CRUD (addRecord / updateRecord / upsertRecord / deleteRecord)
    const r1 = db.addRecord(
        {
            "c-title": "Bases v2 엔진, \"CRDT\" 스키마",
            "c-status": "진행 중",
            "c-owner": "김서연",
            "c-start": "2026-12-01",
            "c-due": "2026-12-10",
            "c-priority": 5,
            "c-budget": 25000,
            "c-tags": ["코어", "AI"],
            "c-verified": true,
        },
        {id: "rec-1", updatedBy: "agent-alpha"},
    );
    assert.equal(r1.id, "rec-1");
    assert.equal(r1.updatedBy, "agent-alpha");

    const r2 = db.addRecord(
        {
            "c-title": "엔터프라이즈 권한 대시보드",
            "c-status": "대기",
            "c-owner": "이준호",
            "c-start": "2026-12-05",
            "c-due": "2026-12-20",
            "c-priority": 3,
            "c-budget": 11000,
            "c-tags": ["보안"],
            "c-verified": false,
        },
        {id: "rec-2"},
    );
    assert.equal(r2.id, "rec-2");

    // In-place update on rec-1 does not disturb rec-2
    const r1Updated = db.updateRecord("rec-1", {"c-status": "검토", "c-budget": 30000}, "reviewer-bot");
    assert.equal(r1Updated.values["c-status"], "검토");
    assert.equal(r1Updated.values["c-budget"], 30000);
    assert.equal(r1Updated.values["c-owner"], "김서연");
    assert.equal(r1Updated.updatedBy, "reviewer-bot");
    assert.equal(unit.readModel().children?.filter(n => n.type === "db-record").length, 2);

    // Upsert updates existing and inserts new
    const upsertedExisting = db.upsertRecord({
        id: "rec-2",
        values: {"c-status": "진행 중", "c-priority": 4},
        updatedBy: "pm-agent",
    });
    assert.equal(upsertedExisting.id, "rec-2");
    assert.equal(upsertedExisting.values["c-status"], "진행 중");
    assert.equal(upsertedExisting.values["c-priority"], 4);

    const upsertedNew = db.upsertRecord({
        id: "rec-3",
        values: {
            "c-title": "CSV 내보내기 감사",
            "c-status": "완료",
            "c-owner": "박민지",
            "c-start": "2026-11-25",
            "c-due": "2026-12-02",
            "c-priority": 2,
            "c-budget": 4500,
            "c-verified": true,
        },
    });
    assert.equal(upsertedNew.id, "rec-3");
    assert.equal(db.getSpec().records.length, 3);

    // 5. queryRecords (search, where: equals/contains/gt/lt, sortBy, limit)
    assert.equal(db.queryRecords({search: "엔터프라이즈"}).length, 1);
    assert.equal(db.queryRecords({where: [{colId: "c-status", op: "equals", value: "검토"}]}).length, 1);
    assert.equal(db.queryRecords({where: [{colId: "c-verified", op: "equals", value: true}]}).length, 2);
    assert.equal(db.queryRecords({where: [{colId: "c-tags", op: "contains", value: "ai"}]}).length, 1);
    assert.equal(db.queryRecords({where: [{colId: "c-budget", op: "gt", value: 10000}]}).length, 2);
    assert.equal(db.queryRecords({where: [{colId: "c-budget", op: "lt", value: 10000}]}).length, 1);
    assert.equal(db.queryRecords({where: [{colId: "c-due", op: "gt", value: "2026-12-12"}]}).length, 1);

    const sortedDesc = db.queryRecords({sortBy: {colId: "c-budget", dir: "desc"}, limit: 2});
    assert.deepEqual(
        sortedDesc.map(r => r.id),
        ["rec-1", "rec-2"],
    );

    const sortedAsc = db.queryRecords({sortBy: {colId: "c-priority", dir: "asc"}});
    assert.deepEqual(
        sortedAsc.map(r => r.id),
        ["rec-3", "rec-2", "rec-1"],
    );

    // 6. RFC-4180 CSV export with header labels & proper quoting
    const csv = db.exportCsv();
    const lines = csv.split("\n");
    assert.equal(lines.length, 4);
    assert.ok(lines[0].startsWith("제목,상태,담당자,시작일,마감일,우선순위,예산,라벨,검증 완료"));
    assert.ok(lines[1].includes('"Bases v2 엔진, ""CRDT"" 스키마"'));
    assert.ok(lines[1].includes("코어; AI"));

    // 7. Remove column & delete records
    const afterRemoveCol = db.removeColumn("c-verified");
    assert.equal(afterRemoveCol.columns.some(c => c.id === "c-verified"), false);

    assert.equal(db.deleteRecord("rec-missing"), false);
    assert.equal(db.deleteRecord("rec-1"), true);
    assert.equal(db.deleteRecord("rec-2"), true);
    assert.equal(db.deleteRecord("rec-3"), true);
    assert.equal(db.getSpec().records.length, 0);
    assert.ok((unit.readModel().children?.length ?? 0) >= 1);

    // 8. seedSampleRecords populates 6 records when empty & is idempotent
    db.seedSampleRecords();
    assert.equal(db.getSpec().records.length, 6);
    db.seedSampleRecords();
    assert.equal(db.getSpec().records.length, 6);
});
