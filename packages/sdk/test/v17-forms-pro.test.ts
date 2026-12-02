import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {DatabaseFacade, FormFacade, createOffice, exportWorkspaceSnapshot, importWorkspaceSnapshot} from "../dist/index.js";

test("v1.7.0 Forms Pro v2: page_break CRDT round-trip passes OFFICE_FORM_SCHEMA and is ignored in submissions", () => {
    const ws = new Workspace({actor: "v17-forms-tester"});
    const office = createOffice(ws);
    const form = office.form("form-onboarding");

    assert.equal(form.isNativeFormSchema, true);
    assert.equal(ws.getUnitMeta("form-onboarding")?.kind, "form");

    // 1. Persist a multi-page form containing page_break dividers via OFFICE_FORM_SCHEMA
    form.setSpec({
        title: "Multi-Page Onboarding",
        targetSheetId: "sheet-onboarding",
        fields: [
            {id: "f-name", label: "Name", type: "text", required: true},
            {id: "pb-step2", label: "Workspace Details", type: "page_break", placeholder: "Tell us about your team"},
            {id: "f-size", label: "Team Size", type: "number", required: true},
            {id: "f-plan", label: "Plan", type: "select", required: true, options: ["Starter", "Enterprise"]},
        ],
    });

    // Verify decoded spec preserves page_break type and subtitle
    const spec = form.getSpec();
    assert.equal(spec.fields.length, 4);
    assert.equal(spec.fields[1].id, "pb-step2");
    assert.equal(spec.fields[1].type, "page_break");
    assert.equal(spec.fields[1].label, "Workspace Details");
    assert.equal(spec.fields[1].placeholder, "Tell us about your team");
    assert.equal(spec.fields[1].required, false);

    // Verify underlying CRDT form-field node uses schema-valid fieldType ("text")
    const rawChildren = form.unit.readModel().children ?? [];
    const rawBreakNode = rawChildren.find(c => c.type === "form-field" && c.attrs?.fieldId === "pb-step2");
    assert.ok(rawBreakNode, "Expected underlying CRDT node for page_break");
    assert.equal(rawBreakNode.attrs?.fieldType, "text");
    assert.ok(String(rawBreakNode.attrs?.placeholder).startsWith("__BAROCSS_PAGE_BREAK__"));

    // Verify addField + updateField + moveField with page_break also pass CRDT schema cleanly
    const addedBreak = form.addField({
        id: "pb-step3",
        label: "Confirmation",
        type: "page_break",
        required: true, // should be forced to false for page_break
        placeholder: "Final review",
    });
    assert.equal(addedBreak.type, "page_break");
    assert.equal(addedBreak.required, false);

    form.updateField("pb-step3", {label: "Final Confirmation", placeholder: "Review and submit"});
    const updatedBreak = form.getSpec().fields.find(f => f.id === "pb-step3");
    assert.equal(updatedBreak?.type, "page_break");
    assert.equal(updatedBreak?.label, "Final Confirmation");
    assert.equal(updatedBreak?.placeholder, "Review and submit");

    // Verify full snapshot export -> import CRDT round-trip preserves page_break fields
    const snapshot = exportWorkspaceSnapshot(ws);
    const restoredWs = new Workspace({actor: "v17-forms-restore"});
    importWorkspaceSnapshot(restoredWs, snapshot, {replace: true});
    const restoredForm = createOffice(restoredWs).form("form-onboarding");
    const restoredSpec = restoredForm.getSpec();
    assert.equal(restoredSpec.fields.length, 5);
    assert.equal(restoredSpec.fields[1].type, "page_break");
    assert.equal(restoredSpec.fields[1].placeholder, "Tell us about your team");
    assert.equal(restoredSpec.fields[4].type, "page_break");
    assert.equal(restoredSpec.fields[4].label, "Final Confirmation");

    // 2. Submit response -> page_break dividers must NOT trigger validation or create Sheet columns
    const res = form.submitResponse(
        {"f-name": "Alice", "f-size": 24, "f-plan": "Enterprise"},
        {timestamp: "2026-12-02 09:00"},
    );
    assert.equal(res.rowIndex, 1);

    const sheet = office.sheet("sheet-onboarding").unit;
    // Header row: Col 0 = 제출 시각, Col 1 = Name, Col 2 = Team Size, Col 3 = Plan, Col 4 = empty
    assert.equal(sheet.getCell(0, 0).value, "제출 시각");
    assert.equal(sheet.getCell(0, 1).value, "Name");
    assert.equal(sheet.getCell(0, 2).value, "Team Size");
    assert.equal(sheet.getCell(0, 3).value, "Plan");
    assert.equal(sheet.getCell(0, 4).value ?? "", "");

    // Data row: aligned strictly with the 3 non-page_break fields
    assert.equal(sheet.getCell(1, 0).value, "2026-12-02 09:00");
    assert.equal(sheet.getCell(1, 1).value, "Alice");
    assert.equal(sheet.getCell(1, 2).value, 24);
    assert.equal(sheet.getCell(1, 3).value, "Enterprise");
    assert.equal(sheet.getCell(1, 4).value ?? "", "");

    // listResponses, exportResponsesCsv, and getSummary all exclude page_break
    const responses = form.listResponses();
    assert.equal(responses.length, 1);
    assert.deepEqual(Object.keys(responses[0].answers), ["f-name", "f-size", "f-plan"]);

    const csv = form.exportResponsesCsv();
    const csvHeader = csv.split("\n")[0];
    assert.equal(csvHeader, "제출 시각,Name,Team Size,Plan");
    assert.ok(!csv.includes("Workspace Details"));
    assert.ok(!csv.includes("Final Confirmation"));

    const summary = form.getSummary();
    assert.equal(summary.totalResponses, 1);
    assert.deepEqual(
        summary.fieldStats.map(s => s.fieldId),
        ["f-name", "f-size", "f-plan"],
    );

    // 3. Database target also ignores page_break when auto-provisioning columns and adding records
    form.setSpec({targetDatabaseId: "db-onboarding", targetSheetId: "db-onboarding"});
    const dbSubmit = form.submitResponse({"f-name": "Bob", "f-size": 12, "f-plan": "Starter"});
    assert.equal(dbSubmit.targetDatabaseId, "db-onboarding");
    const dbSpec = new DatabaseFacade(ws, ws.requireDocUnit("db-onboarding")).getSpec();
    assert.ok(!dbSpec.columns.some(c => c.id.includes("pb-step2") || c.name === "Workspace Details"));
    assert.equal(form.listResponses().length, 1);
});

test("v1.7.0 Forms Pro v2: 4 one-click templates and applyTemplate('nps') / applyTemplate('bug')", () => {
    const ws = new Workspace({actor: "v17-template-tester"});
    const office = createOffice(ws);
    const form = office.form("form-tpl");

    // 4 production-ready templates registered on FormFacade
    assert.equal(FormFacade.templates.length, 4);
    assert.deepEqual(
        FormFacade.templates.map(t => t.id),
        ["nps", "bug", "hiring", "rsvp"],
    );

    // Apply NPS template (2-page with page_break + conditional follow-up)
    const npsSpec = form.applyTemplate("nps");
    assert.equal(npsSpec.title, "NPS 고객 만족도 조사");
    assert.ok(npsSpec.fields.some(f => f.type === "page_break"), "NPS template must include a page_break for 2 pages");
    const npsFromCrdt = form.getSpec();
    assert.equal(npsFromCrdt.title, "NPS 고객 만족도 조사");
    assert.equal(npsFromCrdt.fields.filter(f => f.type === "page_break").length, 1);

    // Submit against NPS template -> succeeds without answering page_break
    const npsRes = form.submitResponse(
        {
            "f-nps-org": "BaroCSS Labs",
            "f-nps-plan": "엔터프라이즈",
            "f-nps-score": 5,
            "f-nps-best": "Real-time CRDT Forms",
            "f-nps-interview": true,
        },
        {timestamp: "2026-12-02 10:00"},
    );
    assert.equal(npsRes.rowIndex, 1);
    assert.equal(form.listResponses().length, 1);

    // Apply Bug Report template
    const bugSpec = form.applyTemplate("bug");
    assert.equal(bugSpec.title, "버그 리포트 / 이슈 접수");
    assert.ok(bugSpec.fields.some(f => f.id === "f-bug-severity" && f.type === "select"));
    assert.ok(bugSpec.fields.some(f => f.id === "f-bug-steps" && f.type === "textarea"));
    assert.equal(ws.getUnitMeta("form-tpl")?.title, "버그 리포트 / 이슈 접수");

    // Verify hiring template also has 2 pages with page_break
    const hiringSpec = form.applyTemplate("hiring");
    assert.equal(hiringSpec.fields.filter(f => f.type === "page_break").length, 1);

    // Verify rsvp template applies cleanly
    const rsvpSpec = form.applyTemplate("rsvp");
    assert.ok(rsvpSpec.fields.length >= 5);

    // Unknown template throws clearly
    assert.throws(() => form.applyTemplate("nonexistent"), /Unknown form template/);
});
