import assert from "node:assert/strict";
import test from "node:test";
import {SheetUnit, Workspace} from "@barocss/office-core";
import {LEGACY_FORM_SPEC_PREFIX, migrateWorkspaceSnapshot} from "@barocss/office-schemas";
import {sheetsToXlsxBytes, xlsxBytesToCellPatches} from "@barocss/office-sheet";
import {
    createOffice,
    exportWorkspaceSnapshot,
    importWorkspaceSnapshot,
} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

test("Track Z-1: .docx round-trip preserves live CRDT link spans and marks.link across paragraphs, headings, and tables", async () => {
    const ws = new Workspace({actor: "docx_link_tester"});
    ws.createUnit({id: "doc-links", kind: "doc", title: "DOCX Hyperlinks"});
    const office = createOffice(ws);
    const doc = office.doc("doc-links");

    const portalUrl = "https://barocss.dev/docs/architecture?tab=crdt&v=2";
    const repoUrl = "https://github.com/barocss/office";

    doc.unit.edit([
        {
            op: "insert",
            at: [0],
            content: [
                {
                    type: "heading1",
                    runs: [{text: "BaroCSS Architecture Spec", marks: {bold: true, link: repoUrl}}],
                },
                {
                    type: "paragraph",
                    runs: [
                        {text: "Read the ", marks: {}},
                        {text: "CRDT Live Portal", marks: {bold: true, link: portalUrl}},
                        {text: " for sync invariants.", marks: {}},
                    ],
                },
                {
                    type: "table",
                    attrs: {header: true},
                    children: [
                        {
                            type: "row",
                            children: [
                                {
                                    type: "cell",
                                    children: [
                                        {
                                            type: "cell-body",
                                            children: [
                                                {
                                                    type: "paragraph",
                                                    runs: [{text: "GitHub Repo", marks: {link: repoUrl}}],
                                                },
                                            ],
                                        },
                                    ],
                                },
                            ],
                        },
                    ],
                },
            ],
        },
        {op: "delete", at: [3], count: 1},
    ]);

    // Verify live CRDT paragraph created a native {type: "link"} span before exporting
    const liveParagraph = doc.unit.readModel().children?.[1];
    assert.ok(
        liveParagraph?.runs?.some(r => !("text" in r) && r.type === "link"),
        "Paragraph stores hyperlink as live CRDT link span node",
    );

    const bytes = doc.exportDocxBytes();
    ws.createUnit({id: "doc-links-restored", kind: "doc", title: "Restored"});
    const restored = office.doc("doc-links-restored");
    await restored.importDocxBytes(bytes, {replace: true});

    const md = restored.exportMarkdown();
    assert.ok(md.includes(portalUrl), `Portal URL preserved with query parameters (&amp; unescaped), got:\n${md}`);
    assert.ok(md.includes(repoUrl), `Heading & table hyperlink URL preserved, got:\n${md}`);

    const html = restored.exportHtml();
    assert.ok(html.includes('href="https://barocss.dev/docs/architecture?tab=crdt&amp;v=2"'), "HTML export retains restored CRDT hyperlink");
});

test("Track Z-2: .xlsx export and round-trip succeed on compact SheetUnit (< 200x52) with formulas and merges", async () => {
    const compact = new SheetUnit({
        id: "sheet-compact",
        actor: "xlsx_compact_tester",
        rows: 24,
        columns: 12,
    });
    compact.setCell(0, 0, {value: "Q4 KPI", mergeRows: 1, mergeCols: 2, mergedBy: ""});
    compact.setCell(0, 1, {value: null, mergedBy: "0:0"});
    compact.setCell(1, 0, {value: 125});
    compact.setCell(2, 0, {value: 75});
    compact.setCell(3, 0, {formula: "=SUM(A2:A3)", value: 200});

    const bytes = sheetsToXlsxBytes([{name: "CompactKPI", unit: compact}]);
    assert.ok(bytes.byteLength > 200);

    const patches = await xlsxBytesToCellPatches(bytes, 0);
    const restored = new SheetUnit({
        id: "sheet-compact-restored",
        actor: "xlsx_compact_tester",
        rows: 24,
        columns: 12,
    });
    for (const p of patches) {
        restored.setCell(p.row, p.col, p.patch);
    }
    assert.equal(restored.getCell(0, 0).mergeCols, 2);
    assert.equal(restored.getCell(3, 0).formula, "=SUM(A2:A3)");
    assert.equal(restored.getCell(3, 0).value, 200);
});

test("Track Z-3: .pptx round-trip preserves native Slide chart objects (kind, chartData, accentColor, live sheet binding)", async () => {
    const ws = new Workspace({actor: "pptx_chart_tester"});
    ws.createUnit({id: "sheet-rev", kind: "sheet", title: "Revenue"});
    ws.createUnit({id: "deck-chart", kind: "slide", title: "Chart Deck"});
    const office = createOffice(ws);

    const sheet = office.sheet("sheet-rev");
    sheet.range("A1:B2").setValues([
        ["Enterprise", 420],
        ["Team", 180],
    ]);

    const deck = office.slide("deck-chart");
    deck.addSlideFromTemplate("blank");
    deck.addChart(0, {
        kind: "line",
        title: "ARR Mix ($K)",
        data: [
            {label: "Enterprise", value: 420},
            {label: "Team", value: 180},
        ],
        accentColor: "#059669",
        sourceUnitId: "sheet-rev",
        sourceRange: "A1:B2",
        x: 160,
        y: 180,
        width: 520,
        height: 300,
    });

    const pptxBytes = deck.exportPptxBytes();

    ws.createUnit({id: "deck-chart-restored", kind: "slide", title: "Restored Chart Deck"});
    const restoredDeck = office.slide("deck-chart-restored");
    await restoredDeck.importPptxBytes(pptxBytes, {replace: true});

    const slides = restoredDeck.listSlides();
    assert.equal(slides.length, 1);
    const chartObj = slides[0].objects.find(o => o.type === "chart");
    assert.ok(chartObj, "Expected native chart object after PPTX import (not degraded to shape)");
    assert.equal(chartObj.chartKind, "line");
    assert.equal(chartObj.chartTitle, "ARR Mix ($K)");
    assert.equal(chartObj.accentColor, "#059669");
    assert.equal(chartObj.chartSourceUnitId, "sheet-rev");
    assert.equal(chartObj.chartSourceRange, "A1:B2");
    assert.deepEqual(chartObj.chartData, [
        {label: "Enterprise", value: 420},
        {label: "Team", value: 180},
    ]);

    // Update linked sheet and confirm live binding sync still updates the restored chart!
    sheet.setCell("B1", 510);
    office.syncBindings("deck-chart-restored");
    const syncedChart = restoredDeck.listSlides()[0].objects.find(o => o.type === "chart");
    assert.equal(syncedChart?.chartData?.[0]?.value, 510);
});

test("Track Z-4: Snapshot & schema migration preserve compact sheets, merge resets, projects, namedRanges, and Form page_break/targetDatabaseId", () => {
    const srcWs = new Workspace({actor: "snapshot_tester"});
    const srcOffice = createOffice(srcWs);

    // 1. Register project, named range, and restricted unit
    const proj = srcOffice.createProject({
        id: "proj-core",
        key: "CORE-1",
        name: "Core Hardening",
        status: "in_progress",
        owner: "jinho",
        constitution: ["Zero data loss across snapshots"],
    });
    srcWs.createUnit({id: "sheet-fin", kind: "sheet", title: "Finance", classification: "restricted"});
    srcWs.linkUnitToProject(proj.id, "sheet-fin");
    const finSheet = srcOffice.sheet("sheet-fin");
    finSheet.setCell("A1", 100);
    finSheet.setCell("A2", 250);
    finSheet.unit.setCell(0, 2, {value: "MergedHeader", mergeRows: 1, mergeCols: 2, mergedBy: ""});
    finSheet.unit.setCell(0, 3, {value: null, mergedBy: "0:2"});
    finSheet.defineNamedRange("TOTAL_INPUTS", "A1:A2");
    finSheet.setCell("B1", "=SUM(TOTAL_INPUTS)");
    assert.equal(finSheet.evaluateCell("B1"), 350);

    const snapshot = exportWorkspaceSnapshot(srcWs);
    assert.equal(snapshot.projects?.length, 1);
    assert.equal(snapshot.namedRanges?.TOTAL_INPUTS, "A1:A2");

    // 2. Migrate legacy v1 BAROCSS_FORM_V1 doc with page_break + targetDatabaseId
    const legacyFormJson = JSON.stringify({
        title: "2-Step Intake",
        description: "Multi-page form",
        targetDatabaseId: "db-intake",
        submitLabel: "Submit Intake",
        fields: [
            {id: "f-name", label: "Name", type: "text", required: true},
            {id: "pb-step2", label: "Step 2 Details", type: "page_break", placeholder: "Tell us about your team"},
            {id: "f-size", label: "Team Size", type: "number"},
        ],
    });
    const migrationReport = migrateWorkspaceSnapshot({
        version: 1,
        projects: snapshot.projects,
        namedRanges: snapshot.namedRanges,
        units: [
            ...snapshot.units,
            {
                id: "form-legacy",
                kind: "doc",
                title: "Legacy Form",
                children: [{type: "paragraph", runs: [{text: `${LEGACY_FORM_SPEC_PREFIX}${legacyFormJson}`, marks: {}}]}],
            },
        ],
    });
    assert.equal(migrationReport.migrated, true);

    // 3. Import into a target workspace that already has a sheet with a stale merge at E1:F1
    const dstWs = new Workspace({actor: "snapshot_dst"});
    const dstOffice = createOffice(dstWs);
    dstWs.createUnit({id: "db-intake", kind: "database", title: "Intake DB"});
    dstWs.createUnit({id: "sheet-fin", kind: "sheet", title: "Old Finance"});
    const preSheet = dstOffice.sheet("sheet-fin");
    preSheet.unit.setCell(0, 4, {value: "StaleMerge", mergeRows: 1, mergeCols: 2, mergedBy: ""});
    preSheet.unit.setCell(0, 5, {value: null, mergedBy: "0:4"});

    // Verify compact SheetUnit in a workspace exports & imports cleanly without throwing
    const compactWs = new Workspace({actor: "compact_ws"});
    importWorkspaceSnapshot(compactWs, {
        version: 2,
        units: [{id: "s-small", kind: "sheet", title: "Small", cells: [{row: 15, col: 7, cell: {value: "BottomRight"}}]}],
    });
    assert.equal((compactWs.openUnit("s-small") as SheetUnit).getCell(15, 7).value, "BottomRight");

    const imported = importWorkspaceSnapshot(dstWs, migrationReport.snapshot, {replace: false});
    assert.equal(imported.importedUnits, 2);

    // Stale E1:F1 merge was cleared while C1:D1 merge, namedRanges, classification, and project survived
    const restoredSheet = dstOffice.sheet("sheet-fin");
    assert.equal(restoredSheet.unit.getCell(0, 4).mergeCols ?? 1, 1, "Stale mergeCols reset to 1");
    assert.equal(restoredSheet.unit.getCell(0, 5).mergedBy ?? "", "", "Stale mergedBy cleared");
    assert.equal(restoredSheet.unit.getCell(0, 2).mergeCols, 2, "Snapshot mergeCols restored");
    assert.equal(restoredSheet.evaluateCell("B1"), 350, "Named range TOTAL_INPUTS preserved across snapshot");
    assert.equal(dstWs.getUnitMeta("sheet-fin")?.classification, "restricted");
    assert.equal(dstWs.getProject("proj-core")?.name, "Core Hardening");

    // Migrated legacy form kept page_break + subtitle + targetDatabaseId!
    const restoredFormSpec = dstOffice.form("form-legacy").getSpec();
    assert.equal(restoredFormSpec.targetDatabaseId, "db-intake");
    assert.equal(restoredFormSpec.fields.length, 3);
    assert.equal(restoredFormSpec.fields[1].type, "page_break");
    assert.equal(restoredFormSpec.fields[1].placeholder, "Tell us about your team");
});

test("Track Z-5: Stdio MCP domain-scoped toolset enforces tool boundaries on direct calls and office_invoke", async () => {
    const ws = new Workspace({actor: "stdio_scoped"});
    ws.createUnit({id: "sheet-1", kind: "sheet", title: "Scoped Sheet"});
    ws.createUnit({id: "doc-1", kind: "doc", title: "Out of Scope Doc"});

    const scopedMcp = new OfficeStdioMcpHandler({workspace: ws, toolset: "sheets,collab"});

    // Allowed: sheet_set_range
    const okRes = await scopedMcp.handle({
        jsonrpc: "2.0",
        id: 1,
        method: "tools/call",
        params: {name: "sheet_set_range", arguments: {unitId: "sheet-1", cells: {A1: 42}}},
    });
    assert.ok(!okRes?.result || !(okRes.result as {isError?: boolean}).isError);

    // Blocked: direct doc_replace_text
    const directBlocked = await scopedMcp.handle({
        jsonrpc: "2.0",
        id: 2,
        method: "tools/call",
        params: {name: "doc_replace_text", arguments: {unitId: "doc-1", find: "a", replace: "b"}},
    });
    assert.equal((directBlocked?.result as {isError?: boolean})?.isError, true);
    assert.match(JSON.stringify(directBlocked?.result), /POLICY_TOOLSET_FORBIDDEN/);

    // Blocked: office_invoke wrapping doc_replace_text
    const invokeBlocked = await scopedMcp.handle({
        jsonrpc: "2.0",
        id: 3,
        method: "tools/call",
        params: {
            name: "office_invoke",
            arguments: {tool: "doc_replace_text", arguments: {unitId: "doc-1", find: "a", replace: "b"}},
        },
    });
    assert.equal((invokeBlocked?.result as {isError?: boolean})?.isError, true);
    assert.match(JSON.stringify(invokeBlocked?.result), /POLICY_TOOLSET_FORBIDDEN/);
});
