import test from "node:test";
import assert from "node:assert/strict";
import {mkdtempSync, rmSync, writeFileSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {DocUnit, Workspace} from "@barocss/office-core";
import {LEGACY_FORM_SPEC_PREFIX} from "@barocss/office-schemas";
import {createOffice, exportWorkspaceSnapshot, importWorkspaceSnapshot, isFieldVisible, resolveSheetChartData} from "../dist/index.js";
import {loadWorkspaceFromFile, saveWorkspaceToFile} from "../dist/mcp-stdio.js";

test("v1.4.0: Native CRDT Form schema (conditional logic, regex, rating distribution, CSV), Live Slide Charts, Doc embeds/columns & Sheet AI provenance", () => {
    const ws = new Workspace({actor: "owner"});
    ws.createUnit({id: "sheet-q4", kind: "sheet", title: "Q4 Revenue"});
    ws.createUnit({id: "slide-exec", kind: "slide", title: "Exec Deck"});
    ws.createUnit({id: "doc-q4", kind: "doc", title: "Q4 Report"});

    const office = createOffice(ws);

    // 1. Seed Sheet & test extended styles + automatic AI provenance via runAsAgent
    office.sheet("sheet-q4").setTable("A1", ["Product", "Revenue"], [
        ["Docs", 48],
        ["Sheets", 35],
        ["Slides", 29],
    ]);
    office.sheet("sheet-q4").range("A2:A4").setStyle({
        underline: true,
        strike: false,
        valign: "top",
        fontFamily: "Inter",
        hyperlink: "https://barocss.github.io/office/",
    });
    const styledCell = office.sheet("sheet-q4").unit.getCell(1, 0);
    assert.equal(styledCell.underline, true);
    assert.equal(styledCell.valign, "top");
    assert.equal(styledCell.hyperlink, "https://barocss.github.io/office/");

    const {record} = office.collab.runAsAgent(
        {unitId: "sheet-q4", actor: "finance-agent", scope: "range:B2:B2", intent: "Apply verified Q4 Docs actuals"},
        () => office.sheet("sheet-q4").setCell("B2", 64),
    );
    const updatedCell = office.sheet("sheet-q4").unit.getCell(1, 1);
    assert.equal(updatedCell.updatedBy, "finance-agent");
    assert.equal(updatedCell.provenance, "Apply verified Q4 Docs actuals");

    // 2. Live Sheet-bound Slide Chart (`sourceUnitId` + `sourceRange`)
    const slide = office.slide("slide-exec");
    slide.addKpiSlide({title: "Q4 Metrics", cards: [{label: "Docs", metric: "64M"}]});
    slide.addChart(0, {
        kind: "bar",
        title: "Product Revenue",
        sourceUnitId: "sheet-q4",
        sourceRange: "A2:B4",
    });
    const chartBefore = slide.listSlides()[0].objects.find(o => o.type === "chart");
    assert.equal(chartBefore?.chartSourceUnitId, "sheet-q4");
    assert.equal(chartBefore?.chartSourceRange, "A2:B4");
    assert.equal(chartBefore?.chartData?.[0]?.value, 64);

    // Mutate Sheet and run syncBindings() -> Slide chart data auto-updates!
    office.sheet("sheet-q4").setCell("B2", 82);
    const syncReport = office.syncBindings();
    assert.ok(syncReport.updatedCount >= 1);
    const chartAfter = slide.listSlides()[0].objects.find(o => o.type === "chart");
    assert.equal(chartAfter?.chartData?.[0]?.value, 82);
    assert.equal(resolveSheetChartData(ws, "sheet-q4", "A2:B4").data[0].value, 82);

    // 3. Doc native inline `binding` CRDT node, `embed` (sheet), and `columns`
    const doc = office.doc("doc-q4");
    doc.appendSheetEmbed("sheet-q4", "A1:B4", "Live Q4 Table");
    doc.appendColumns([["Left column summary"], ["Right column KPI"]]);
    const docUnit = ws.openUnit("doc-q4") as DocUnit;
    docUnit.edit([
        {
            op: "insert",
            at: [docUnit.readModel().children?.length ?? 0],
            content: [
                {
                    type: "paragraph",
                    runs: [
                        {text: "Total: ", marks: {}},
                        {type: "binding", attrs: {unitId: "sheet-q4", ref: "B2", format: "", cachedValue: ""}},
                    ],
                },
            ],
        },
    ]);
    const nativeBindSync = office.syncBindings("doc-q4");
    assert.equal(nativeBindSync.updatedCount, 1);
    const docChildren = docUnit.readModel().children ?? [];
    assert.ok(docChildren.some(n => n.type === "embed" && n.attrs?.kind === "sheet"));
    assert.ok(docChildren.some(n => n.type === "columns" && n.attrs?.count === 2));

    // 4. Native CRDT Form (`OFFICE_FORM_SCHEMA`, kind: "form") + Conditional Logic + Regex + CSV
    const form = office.form("form-csat");
    assert.equal(form.isNativeFormSchema, true);
    assert.equal(ws.getUnitMeta("form-csat")?.kind, "form");

    form.setSpec({
        title: "Customer CSAT",
        targetSheetId: "sheet-csat",
        fields: [
            {id: "email", label: "Email", type: "text", required: true, pattern: "^[^@]+@[^@]+$"},
            {id: "score", label: "Score", type: "rating", required: true},
            {
                id: "reason",
                label: "Why low?",
                type: "textarea",
                required: true,
                conditionFieldId: "score",
                conditionOp: "lte",
                conditionValue: "2",
            },
        ],
    });

    assert.equal(isFieldVisible(form.getSpec().fields[2], {score: 5}), false);
    assert.equal(isFieldVisible(form.getSpec().fields[2], {score: 2}), true);

    // Invalid regex pattern should fail
    assert.throws(() => form.submitResponse({email: "not-an-email", score: 5}), /형식이 올바르지 않습니다/);

    // High rating skips hidden conditional required field cleanly
    const r1 = form.submitResponse({email: "alice@barocss.dev", score: 5});
    assert.equal(r1.rowIndex, 1);

    // Low rating enforces conditional required field
    assert.throws(() => form.submitResponse({email: "bob@barocss.dev", score: 2}), /필수 입력 항목이 비어 있습니다/);
    form.submitResponse({email: "bob@barocss.dev", score: 2, reason: "Need faster export"});

    const summary = form.getSummary();
    assert.equal(summary.totalResponses, 2);
    const scoreStat = summary.fieldStats.find(s => s.fieldId === "score");
    assert.equal(scoreStat?.ratingDistribution?.["5"], 1);
    assert.equal(scoreStat?.ratingDistribution?.["2"], 1);

    const csv = form.exportResponsesCsv();
    assert.ok(csv.includes("alice@barocss.dev"));
    assert.ok(csv.includes("Need faster export"));

    // Provenance stamped on response sheet
    const respCell = office.sheet("sheet-csat").unit.getCell(1, 1);
    assert.equal(respCell.updatedBy, "form:form-csat");

    // 5. Selective rollback restores AI provenance cleanly
    const rolled = office.collab.rollbackEdit(record.id);
    assert.equal(rolled.ok, true);
    assert.equal(office.sheet("sheet-q4").unit.getCell(1, 1).updatedBy, "");

    // 6. Legacy workspace JSON file auto-migrates BAROCSS_FORM_V1 doc -> native form on load
    const dir = mkdtempSync(join(tmpdir(), "barocss-v14-"));
    try {
        const legacyPath = join(dir, "legacy.json");
        writeFileSync(
            legacyPath,
            JSON.stringify({
                version: 1,
                units: [
                    {
                        id: "form-legacy",
                        kind: "doc",
                        title: "Legacy Form",
                        children: [
                            {
                                type: "paragraph",
                                runs: [
                                    {
                                        text: `${LEGACY_FORM_SPEC_PREFIX}${JSON.stringify({
                                            version: 1,
                                            title: "Legacy Form",
                                            targetSheetId: "sheet-legacy",
                                            fields: [{id: "f1", label: "Name", type: "text", required: true}],
                                        })}`,
                                        marks: {},
                                    },
                                ],
                            },
                        ],
                    },
                ],
            }),
            "utf8",
        );
        const migratedWs = loadWorkspaceFromFile(legacyPath);
        assert.equal(migratedWs.getUnitMeta("form-legacy")?.kind, "form");
        const migratedForm = createOffice(migratedWs).form("form-legacy");
        assert.equal(migratedForm.isNativeFormSchema, true);
        assert.equal(migratedForm.getSpec().fields[0].label, "Name");

        // Round-trip save & reload native v2 form
        const v2Path = join(dir, "v2.json");
        saveWorkspaceToFile(ws, v2Path);
        const reloadedWs = loadWorkspaceFromFile(v2Path);
        assert.equal(reloadedWs.getUnitMeta("form-csat")?.kind, "form");
        assert.equal(createOffice(reloadedWs).form("form-csat").getSpec().fields.length, 3);

        // Isomorphic exportWorkspaceSnapshot / importWorkspaceSnapshot (Browser <-> CLI round-trip)
        const exported = exportWorkspaceSnapshot(ws);
        const targetWs = new Workspace({actor: "browser-restore"});
        const imported = importWorkspaceSnapshot(targetWs, exported, {replace: true});
        assert.equal(imported.importedUnits, exported.units.length);
        assert.equal(createOffice(targetWs).form("form-csat").getSpec().title, "Customer CSAT");
        assert.equal(createOffice(targetWs).sheet("sheet-q4").evaluateCell("A2"), "Docs");
    } finally {
        rmSync(dir, {recursive: true, force: true});
    }
});
