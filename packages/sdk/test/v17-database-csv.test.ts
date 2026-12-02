import test from "node:test";
import assert from "node:assert/strict";
import {DocUnit, Workspace} from "@barocss/office-core";
import {DatabaseFacade} from "../dist/index.js";

test("v1.7.0: importCsv parses RFC-4180 (BOM, quoted commas, escaped quotes, embedded newlines) & infers column types", () => {
    const ws = new Workspace({actor: "importer"});
    const unit = ws.createUnit({id: "db-csv-infer", kind: "database", title: "CSV 가져오기 테스트"}) as DocUnit;
    const db = new DatabaseFacade(ws, unit);

    // Pre-add a custom English column so we can test case-insensitive matching too
    db.addColumn({id: "c-owner-en", name: "Owner", type: "person"});

    const csv = [
        "\uFEFF제목,owner,예산,Launch Date,Active,Region,Notes",
        '"Acme, ""Enterprise"" Rollout",김서연,"$12,500",2026-12-01,true,APAC,"Line 1\nLine 2, quoted"',
        '"Global Tech, Pilot",이준호,"₩45,000",2026-12-10,yes,EMEA,Unique memo alpha',
        '"Core SDK Upgrade",박민지,"8,250.50",2026-12-15,0,APAC,Unique memo beta',
        '"Zero-Downtime Sync",최현우,"-1,200",2026-12-20,false,NA,Unique memo gamma',
        '"Mobile Gesture Polish",정수빈,"3000",2026-12-28,no,EMEA,Unique memo delta',
        '"Audit Dashboard",한도윤,"9,900",2026-12-30,1,APAC,Unique memo epsilon',
        '"Final Launch Checklist",김서연,"15,000",2027-01-05,yes,NA,Unique memo zeta',
    ].join("\r\n");

    const result = db.importCsv(csv);

    // Matched existing columns: 제목 (c-title), owner (c-owner-en case-insensitive), 예산 (c-budget)
    // Auto-created 4 new columns: Launch Date (date), Active (checkbox), Region (select), Notes (text)
    assert.equal(result.addedColumns, 4);
    assert.equal(result.importedRecords, 7);

    // Ensure existing columns were NOT duplicated
    assert.equal(result.columns.filter(c => c.name === "제목").length, 1);
    assert.equal(result.columns.filter(c => c.name.toLowerCase() === "owner").length, 1);
    assert.equal(result.columns.filter(c => c.name === "예산").length, 1);

    // Verify inferred column types
    const launchCol = result.columns.find(c => c.name === "Launch Date");
    const activeCol = result.columns.find(c => c.name === "Active");
    const regionCol = result.columns.find(c => c.name === "Region");
    const notesCol = result.columns.find(c => c.name === "Notes");

    assert.equal(launchCol?.type, "date");
    assert.equal(activeCol?.type, "checkbox");
    assert.equal(regionCol?.type, "select");
    assert.deepEqual(regionCol?.options, ["APAC", "EMEA", "NA"]);
    assert.equal(notesCol?.type, "text");

    // Verify CRDT persistence via a fresh DatabaseFacade instance
    const freshDb = new DatabaseFacade(ws, unit);
    const spec = freshDb.getSpec();
    assert.equal(spec.records.length, 7);

    const dbRecordNodes = (unit.readModel().children ?? []).filter(n => n.type === "db-record");
    assert.equal(dbRecordNodes.length, 7);

    const first = spec.records[0];
    assert.equal(first.values["c-title"], 'Acme, "Enterprise" Rollout');
    assert.equal(first.values["c-owner-en"], "김서연");
    assert.equal(first.values["c-budget"], 12500);
    assert.equal(first.values[launchCol!.id], "2026-12-01");
    assert.equal(first.values[activeCol!.id], true);
    assert.equal(first.values[regionCol!.id], "APAC");
    assert.equal(first.values[notesCol!.id], "Line 1\nLine 2, quoted");

    const second = spec.records[1];
    assert.equal(second.values["c-budget"], 45000);
    assert.equal(second.values[activeCol!.id], true);

    const third = spec.records[2];
    assert.equal(third.values["c-budget"], 8250.5);
    assert.equal(third.values[activeCol!.id], false);

    const fourth = spec.records[3];
    assert.equal(fourth.values["c-budget"], -1200);
    assert.equal(fourth.values[activeCol!.id], false);

    const sixth = spec.records[5];
    assert.equal(sixth.values[activeCol!.id], true);
});

test("v1.7.0: importCsv supports replace mode and preserves existing schema without duplicating columns", () => {
    const ws = new Workspace({actor: "owner"});
    const unit = ws.createUnit({id: "db-csv-replace", kind: "database", title: "교체 테스트"}) as DocUnit;
    const db = new DatabaseFacade(ws, unit);

    db.seedSampleRecords();
    assert.equal(db.getSpec().records.length, 6);

    const replacementCsv = [
        "제목,상태,예산,신규 점수",
        "신규 항목 1,진행 중,1000,98",
        "신규 항목 2,보류,2500,87",
    ].join("\n");

    const res = db.importCsv(replacementCsv, {replace: true});
    assert.equal(res.addedColumns, 1);
    assert.equal(res.importedRecords, 2);

    const spec = db.getSpec();
    assert.equal(spec.records.length, 2);
    assert.equal(spec.records[0].values["c-title"], "신규 항목 1");
    assert.equal(spec.records[1].values["c-status"], "보류");

    // Existing select column should include the newly imported option "보류"
    const statusCol = spec.columns.find(c => c.id === "c-status");
    assert.ok(statusCol?.options?.includes("보류"));

    // New numeric column inferred cleanly even with 2 rows
    const scoreCol = spec.columns.find(c => c.name === "신규 점수");
    assert.equal(scoreCol?.type, "number");
    assert.equal(spec.records[0].values[scoreCol!.id], 98);
    assert.equal(spec.records[1].values[scoreCol!.id], 87);

    // Re-importing the exported CSV appends cleanly with 0 newly added columns
    const exported = db.exportCsv();
    const roundtrip = db.importCsv(exported);
    assert.equal(roundtrip.addedColumns, 0);
    assert.equal(roundtrip.importedRecords, 2);
    assert.equal(db.getSpec().records.length, 4);
});
