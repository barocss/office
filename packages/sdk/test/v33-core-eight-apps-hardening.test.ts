import assert from "node:assert/strict";
import test from "node:test";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {
    buildConvertBlockTypeEdits,
    buildDeleteBlockEdits,
    extractNodeText,
    findContiguousLinkSpan,
    htmlToDocumentNodes,
} from "@barocss/office-doc";
import {connectSlideObjects, extractSlideDeck} from "@barocss/office-slide";
import {createOffice, createOfficeWorktree} from "@barocss/office-sdk";

test("Track X-1: Core 8 semantic linters (Form, Database, Notebook, Spec, Sheet cross-ref, Slide smart connectors) without false DOC_NO_HEADINGS", () => {
    const ws = new Workspace({actor: "lint-tester"});
    try {
        const office = createOffice(ws);

        // 1. Cross-sheet + custom formula SheetFacade.lint()
        office.use({
            name: "rev-plugin",
            formulas: {
                NET_ARR: ([gross, churn]) => Number(gross ?? 0) - Number(churn ?? 0),
            },
        });
        const raw = ws.createUnit({id: "sheet-raw", kind: "sheet", title: "RawData"}) as SheetUnit;
        raw.setCell(0, 0, {value: "Metric"});
        raw.setCell(1, 0, {value: 500});

        ws.createUnit({id: "sheet-sum", kind: "sheet", title: "Summary"});
        const sumFacade = office.sheet("sheet-sum");
        sumFacade.setCell("A1", "Net ARR");
        sumFacade.defineNamedRange("CHURN_VAL", "B2");
        sumFacade.setCell("B1", "Churn");
        sumFacade.setCell("B2", 50);
        sumFacade.setCell("A2", "=NET_ARR(RawData!A2, CHURN_VAL)");
        assert.equal(sumFacade.evaluateCell("A2"), 450);
        const sheetLint = sumFacade.lint();
        assert.equal(sheetLint.ok, true, `Expected SheetFacade.lint() ok, got: ${JSON.stringify(sheetLint.issues)}`);
        assert.equal(sheetLint.errorCount, 0);

        // 2. Slide smart arrow connector between two shapes should NOT trigger false SLIDE_OBJECT_OVERLAP
        const slideUnit = ws.createUnit({id: "slide-flow", kind: "slide", title: "Flow Deck"}) as DocUnit;
        const slideFacade = office.slide("slide-flow");
        slideFacade.addSlideFromTemplate("blank");
        slideFacade.addShapeWithLabel(0, {
            kind: "rectangle",
            label: "Ingest",
            x: 120,
            y: 240,
            width: 240,
            height: 110,
        });
        slideFacade.addShapeWithLabel(0, {
            kind: "rectangle",
            label: "Analyze",
            x: 520,
            y: 240,
            width: 240,
            height: 110,
        });
        const deck = extractSlideDeck(slideUnit);
        connectSlideObjects(slideUnit, deck[0].rootIndex, deck[0].objects[0], deck[0].objects[1], "#2563eb");
        const slideLint = office.lintUnit("slide-flow");
        assert.equal(slideLint.kind, "slide");
        assert.equal(
            slideLint.issues.some(i => i.code === "SLIDE_OBJECT_OVERLAP"),
            false,
            `Smart arrow connector must not trigger SLIDE_OBJECT_OVERLAP: ${JSON.stringify(slideLint.issues)}`,
        );

        // 3. Form semantic linter (catches empty select options, invalid regex & broken condition ref without DOC_NO_HEADINGS)
        const form = office.form("form-survey");
        form.applyTemplate("nps");
        assert.equal(office.lintUnit("form-survey").kind, "form");
        assert.equal(
            office.lintUnit("form-survey").issues.some(i => i.code === "DOC_NO_HEADINGS"),
            false,
        );
        const badSelect = form.addField({label: "Broken Tier", type: "select"});
        form.updateField(badSelect.id, {options: []});
        const badRegex = form.addField({
            label: "Broken Code",
            type: "text",
            pattern: "[unclosed",
            conditionFieldId: "f-nonexistent",
        });
        const formLintBad = office.lintUnit("form-survey");
        assert.equal(formLintBad.ok, false);
        assert.ok(formLintBad.issues.some(i => i.code === "FORM_EMPTY_SELECT_OPTIONS"));
        assert.ok(formLintBad.issues.some(i => i.code === "FORM_INVALID_PATTERN"));
        assert.ok(formLintBad.issues.some(i => i.code === "FORM_BROKEN_CONDITION_REF"));
        form.removeField(badSelect.id);
        form.removeField(badRegex.id);
        assert.equal(office.lintUnit("form-survey").ok, true);

        // 4. Database semantic linter (catches broken relation target without DOC_NO_HEADINGS)
        const db = office.db("db-customers");
        db.ensureInitialized();
        db.seedSampleRecords();
        const dbLintGood = office.lintUnit("db-customers");
        assert.equal(dbLintGood.kind, "database");
        assert.equal(dbLintGood.ok, true);
        assert.equal(dbLintGood.issues.some(i => i.code === "DOC_NO_HEADINGS"), false);

        const brokenRel = db.addColumn({name: "Missing Org", type: "relation", relationUnitId: "db-nonexistent"});
        const dbLintBad = office.lintUnit("db-customers");
        assert.equal(dbLintBad.ok, false);
        assert.ok(dbLintBad.issues.some(i => i.code === "DB_RELATION_BROKEN_TARGET"));
        db.removeColumn(brokenRel.id);
        assert.equal(office.lintUnit("db-customers").ok, true);

        // 5. Notebook semantic linter (catches duplicate cell names & runtime error output)
        const nb = office.notebook("nb-metrics");
        const firstId = nb.getSpec().cells[0]?.id;
        if (firstId) {
            nb.updateCell(firstId, {name: "kpi_query", type: "sql", source: "SELECT Metric FROM `sheet-raw`"});
        }
        const dupCell = nb.addCell({name: "kpi_query", type: "js", source: "throw new Error('boom')"});
        nb.runCell(dupCell.id);
        const nbLintBad = office.lintUnit("nb-metrics");
        assert.equal(nbLintBad.kind, "notebook");
        assert.equal(nbLintBad.ok, false);
        assert.ok(nbLintBad.issues.some(i => i.code === "NB_DUPLICATE_CELL_NAME"));
        assert.ok(nbLintBad.issues.some(i => i.code === "NB_CELL_RUNTIME_ERROR"));
        nb.removeCell(dupCell.id);
        assert.equal(office.lintUnit("nb-metrics").ok, true);

        // 6. Spec semantic linter bridge
        const spec = office.spec("spec-v1");
        spec.applyTemplate("prd", {title: "Core 8 PRD", owner: "jinho"});
        const specLint = office.lintUnit("spec-v1");
        assert.equal(specLint.kind, "spec");
        assert.equal(specLint.issues.some(i => i.code === "DOC_NO_HEADINGS"), false);
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track X-2 & X-3: Headless SVG Previews, Worktree visual diffs, Unified 8-App Search, ContextPack & boundary-safe generateDeckFromDoc", () => {
    const ws = new Workspace({actor: "intel-tester"});
    try {
        const office = createOffice(ws);

        // 1. Cross-sheet Sheets preview
        const srcSheet = ws.createUnit({id: "sheet-source", kind: "sheet", title: "SourceKPI"}) as SheetUnit;
        srcSheet.setCell(0, 0, {value: "Quarter"});
        srcSheet.setCell(0, 1, {value: "Revenue"});
        srcSheet.setCell(1, 0, {value: "Q4"});
        srcSheet.setCell(1, 1, {value: 9800});

        const dashSheet = ws.createUnit({id: "sheet-dash", kind: "sheet", title: "DashKPI"}) as SheetUnit;
        dashSheet.setCell(0, 0, {value: "Headline"});
        dashSheet.setCell(0, 1, {formula: "=SourceKPI!B2"});
        const sheetSvg = office.renderPreview("sheet-dash");
        assert.equal(sheetSvg.kind, "sheet");
        assert.equal(sheetSvg.lint.ok, true);
        assert.ok(sheetSvg.svg.includes("9,800") || sheetSvg.svg.includes("9800"));
        assert.equal(sheetSvg.svg.includes("#REF!"), false);

        // 2. Doc with native inline `binding` CRDT node + sections
        const docUnit = ws.createUnit({id: "doc-exec", kind: "doc", title: "Q4 Strategy Memo"}) as DocUnit;
        docUnit.edit([
            {
                op: "insert",
                at: [0],
                content: [
                    {type: "heading1", runs: [{text: "Q4 Executive Strategy", marks: {}}]},
                    {
                        type: "paragraph",
                        runs: [
                            {text: "Verified Q4 revenue reached ", marks: {}},
                            {
                                type: "binding",
                                attrs: {
                                    unitId: "sheet-source",
                                    ref: "B2",
                                    format: "currency",
                                    cachedValue: "₩9,800",
                                    syncedAt: "2026-12-23T00:00:00Z",
                                },
                            },
                        ],
                    },
                    {type: "heading2", runs: [{text: "Enterprise Expansion", marks: {}}]},
                    {type: "paragraph", runs: [{text: " Closed ZephyrCorp global deployment.", marks: {}}]},
                ],
            },
            {op: "delete", at: [4], count: 1},
        ]);

        // 3. Slide with table & chart + boundary-safe generateDeckFromDoc({replace: true})
        ws.createUnit({id: "slide-exec", kind: "slide", title: "Exec Deck"});
        const slideFacade = office.slide("slide-exec");
        slideFacade.addSlideFromTemplate("blank");
        slideFacade.addTable(0, {
            rows: [
                ["Account", "Region"],
                ["HeliosBank", "APAC"],
            ],
        });
        assert.ok(office.search("HeliosBank").hits.some(h => h.unitId === "slide-exec" && h.kind === "slide"));

        const genRes = office.generateDeckFromDoc({
            docUnitId: "doc-exec",
            slideUnitId: "slide-exec",
            replace: true,
            theme: "executive-navy",
        });
        assert.equal(genRes.slidesGenerated, 3); // Cover + 1 Section + 1 Live KPI slide from native inline binding!
        assert.equal(genRes.totalSlides, 3);
        assert.equal(genRes.lintOk, true);

        // 4. Board, Database, Notebook, Form, Spec units -> SVG previews, Search, ContextPack, and Worktree SVGs
        ws.createUnit({id: "board-arch", kind: "slide", title: "Architecture Board"});
        const board = office.board("board-arch");
        const rootNode = board.addMindmapNode({label: "ZeroConflictEngine", x: 100, y: 180});
        board.addMindmapNode({label: "CrdtSyncBridge", parentId: rootNode.id});

        const db = office.db("db-accounts");
        const colAcct = db.addColumn({name: "CustomerName", type: "text"});
        db.addRecord({[colAcct.id]: "QuantumOrbitLabs"});

        const nb = office.notebook("nb-cohort");
        nb.addCell({name: "retention_sql", type: "sql", source: "SELECT Quarter, Revenue FROM `sheet-source` WHERE Quarter = 'Q4'"});
        nb.runAll();

        const form = office.form("form-intake");
        form.setSpec({title: "Enterprise Intake Form", targetDatabaseId: "db-accounts", fields: []});
        const fCompany = form.addField({id: "CustomerName", label: "CustomerName", type: "text", required: true});
        form.submitResponse({[fCompany.id]: "VND-AURORA-77"});

        const spec = office.spec("spec-sync");
        spec.applyTemplate("rfc", {title: "CRDT Sync RFC", specKey: "SPEC-777", owner: "jinho"});
        const firstSectionId = spec.getSpec().sections[0]?.sectionId ?? "";
        spec.upsertRequirement({
            sectionId: firstSectionId,
            reqId: "REQ-SYNC-901",
            title: "Deterministic offline Lamport merge",
            priority: "P0",
            acceptanceCriteria: [{id: "ac-1", text: "Passes 1000 concurrent fuzz ops", done: false}],
        });

        // Verify SVG previews for all structured Core 8 apps
        for (const [id, expectedMarker] of [
            ["board-arch", "Infinite Board"],
            ["db-accounts", "Relational Database"],
            ["nb-cohort", "Data Notebook"],
            ["form-intake", "Form Builder"],
            ["spec-sync", "Spec Studio"],
        ] as const) {
            const prev = office.renderPreview(id);
            assert.ok(prev.svg.startsWith("<?xml") || prev.svg.startsWith("<svg"));
            assert.ok(
                prev.svg.includes(expectedMarker),
                `Preview for ${id} should include "${expectedMarker}"`,
            );
        }

        // Verify Cross-Workspace Search hits across all 8 Core Office Apps
        assert.ok(office.search("₩9,800").hits.some(h => h.unitId === "doc-exec" && h.kind === "doc"));
        assert.ok(office.search("ZeroConflictEngine").hits.some(h => h.unitId === "board-arch" && h.kind === "board"));
        assert.ok(office.search("QuantumOrbitLabs").hits.some(h => h.unitId === "db-accounts" && h.kind === "database"));
        assert.ok(office.search("retention_sql").hits.some(h => h.unitId === "nb-cohort" && h.kind === "notebook"));
        assert.ok(office.search("VND-AURORA-77").hits.some(h => h.unitId === "form-intake" && h.kind === "form"));
        assert.ok(office.search("REQ-SYNC-901").hits.some(h => h.unitId === "spec-sync" && h.kind === "spec"));

        // Verify ContextPack includes all 8 Core Office Apps
        const pack = office.contextPack();
        assert.equal(pack.unitCount, 9);
        assert.equal(pack.docs.length, 1);
        assert.equal(pack.sheets.length, 2);
        assert.equal(pack.slides.length, 1);
        assert.equal(pack.boards?.length, 1);
        assert.equal(pack.databases?.length, 1);
        assert.equal(pack.notebooks?.length, 1);
        assert.equal(pack.forms?.length, 1);
        assert.equal(pack.specs?.length, 1);

        // Verify Worktree captures beforeSvg & afterSvg when mutating Database, Board & Spec
        const wt = createOfficeWorktree(ws, {title: "Core 8 Visual Diff"});
        wt.sdk.board("board-arch").addStickyNote({label: "EdgeCacheNode", x: 140, y: 360});
        wt.sdk.db("db-accounts").addRecord({[colAcct.id]: "NebulaDynamics"});
        wt.sdk.spec("spec-sync").upsertDecision({
            sectionId: firstSectionId,
            title: "Use delta state vectors",
            decision: "Adopt compact Lamport vector clocks",
            status: "accepted",
        });
        const diff = wt.diff();
        const boardDiff = diff.unitDiffs.find(d => d.unitId === "board-arch");
        const dbDiff = diff.unitDiffs.find(d => d.unitId === "db-accounts");
        const specDiff = diff.unitDiffs.find(d => d.unitId === "spec-sync");
        assert.ok(boardDiff?.beforeSvg?.includes("ZeroConflictEngine"));
        assert.ok(boardDiff?.afterSvg?.includes("EdgeCacheNode"));
        assert.ok(dbDiff?.beforeSvg?.includes("QuantumOrbitLabs"));
        assert.ok(dbDiff?.afterSvg?.includes("NebulaDynamics"));
        assert.ok(specDiff?.beforeSvg?.includes("SPEC-777"));
        assert.ok(specDiff?.afterSvg?.includes("SPEC-777"));
        wt.discard();
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track X-4: Pure-JS rich HTML paste (tables, grouped lists, code language, entities) & rich mark preservation across block conversions", () => {
    const html = `
        <h1>Release &amp; Architecture &quot;v2&quot;</h1>
        <p>Check <strong>bold</strong>, <em>italic</em>, and <a href="https://example.com/docs">Live&#39;s Spec</a>.</p>
        <ol>
            <li>First milestone</li>
            <li>Second milestone</li>
        </ol>
        <table>
            <tr><th>Module</th><th>Status</th></tr>
            <tr><td>DocSync</td><td>Ready</td></tr>
            <tr><td>SparseRowOnly</td></tr>
        </table>
        <pre><code class="language-typescript">const x = 1 &lt; 2;\nconsole.log(&quot;ok&quot;);</code></pre>
        <hr/>
    `;
    const nodes = htmlToDocumentNodes(html);
    assert.equal(nodes[0]?.type, "heading1");
    assert.equal(extractNodeText(nodes[0]!), 'Release & Architecture "v2"');

    const olNode = nodes.find(n => n.type === "list");
    assert.ok(olNode);
    assert.equal(olNode.children?.length, 2);
    assert.equal(olNode.children?.[0]?.attrs?.listType, "numbered");

    const tblNode = nodes.find(n => n.type === "table");
    assert.ok(tblNode);
    assert.equal(tblNode.children?.length, 3);
    // Rectangular padding ensures row 2 also has 2 cells for valid OFFICE_DOC_SCHEMA grid!
    assert.equal(tblNode.children?.[2]?.children?.length, 2);

    const codeNode = nodes.find(n => n.type === "code-block");
    assert.ok(codeNode);
    assert.equal(codeNode.attrs?.language, "typescript");
    assert.ok(extractNodeText(codeNode).includes('const x = 1 < 2;\nconsole.log("ok");'));

    assert.ok(nodes.some(n => n.type === "divider"));

    // Verify all parsed nodes insert cleanly into a live OFFICE_DOC_SCHEMA DocUnit!
    const pasteDoc = new DocUnit({id: "doc-paste", kind: "doc", actor: "tester"});
    pasteDoc.edit([
        {op: "delete", at: [0], count: pasteDoc.readModel().children?.length ?? 0},
        {op: "insert", at: [0], content: nodes},
    ]);
    assert.equal(pasteDoc.readModel().children?.length, nodes.length);

    // Verify rich inline mark & link preservation across paragraph -> callout -> toggle -> paragraph -> heading2
    const richDoc = new DocUnit({id: "doc-rich-convert", kind: "doc", actor: "tester"});
    richDoc.edit([
        {op: "delete", at: [0], count: richDoc.readModel().children?.length ?? 0},
        {
            op: "insert",
            at: [0],
            content: [
                {type: "heading1", runs: [{text: "Overview", marks: {}}]},
                {
                    type: "paragraph",
                    runs: [
                        {text: "Important ", marks: {bold: true}},
                        {text: "Portal", marks: {link: "https://example.com/portal"}},
                    ],
                },
            ],
        },
    ]);
    assert.equal(richDoc.readModel().children?.length, 2);

    // Convert block[1] paragraph -> callout -> toggle -> paragraph -> heading2 preserving bold & link spans!
    richDoc.edit(buildConvertBlockTypeEdits(richDoc.readModel(), 1, "callout"));
    assert.equal(richDoc.readModel().children?.length, 2);
    assert.equal(richDoc.readModel().children?.[1]?.type, "callout");
    const calloutPara = richDoc.readModel().children?.[1]?.children?.[0] ?? null;
    assert.equal(extractNodeText(calloutPara!), "Important Portal");
    assert.equal(findContiguousLinkSpan(calloutPara, 12)?.url, "https://example.com/portal");

    richDoc.edit(buildConvertBlockTypeEdits(richDoc.readModel(), 1, "toggle"));
    assert.equal(richDoc.readModel().children?.length, 2);
    assert.equal(richDoc.readModel().children?.[1]?.type, "toggle");

    richDoc.edit(buildConvertBlockTypeEdits(richDoc.readModel(), 1, "paragraph"));
    assert.equal(richDoc.readModel().children?.length, 2);
    assert.equal(richDoc.readModel().children?.[1]?.type, "paragraph");
    assert.equal(findContiguousLinkSpan(richDoc.readModel().children?.[1] ?? null, 12)?.url, "https://example.com/portal");

    // Converting paragraph WITH a link span into heading2 strips the link span safely without doc-sync schema error!
    richDoc.edit(buildConvertBlockTypeEdits(richDoc.readModel(), 1, "heading2"));
    assert.equal(richDoc.readModel().children?.length, 2);
    assert.equal(richDoc.readModel().children?.[1]?.type, "heading2");
    assert.equal(extractNodeText(richDoc.readModel().children![1]), "Important Portal");

    // Delete down to 1 block, then delete the sole block cleanly
    richDoc.edit(buildDeleteBlockEdits(richDoc.readModel(), 1));
    assert.equal(richDoc.readModel().children?.length, 1);
    richDoc.edit(buildDeleteBlockEdits(richDoc.readModel(), 0));
    assert.equal(richDoc.readModel().children?.length, 1);
    assert.equal(richDoc.readModel().children?.[0]?.type, "paragraph");
    assert.equal(extractNodeText(richDoc.readModel().children![0]), "");
});

test("Track X-5: Unbounded sparse computePivotSummary (>100 rows + cross-sheet evaluator) & formula-header extractBaseDataset", () => {
    const ws = new Workspace({actor: "sheet-tester"});
    try {
        const office = createOffice(ws);
        const mult = ws.createUnit({id: "sheet-mult", kind: "sheet", title: "Multipliers"}) as SheetUnit;
        mult.setCell(0, 0, {value: "Factor"});
        mult.setCell(1, 0, {value: 2});
        mult.setCell(0, 1, {value: "상태"});

        const sales = ws.createUnit({id: "sheet-big", kind: "sheet", title: "BigSales"}) as SheetUnit;
        const sf = office.sheet("sheet-big");
        sf.setCell("A1", "Deal");
        sf.setCell("B1", "=Multipliers!B1"); // Formula-backed header -> "상태" (role: "status")
        sf.setCell("C1", "Amount");

        // Populate 160 rows (> old 100-row cap!)
        for (let r = 1; r <= 160; r++) {
            sales.setCell(r, 0, {value: `Deal-${r}`});
            sales.setCell(r, 1, {value: r % 2 === 0 ? "Won" : "Pipeline"});
            sales.setCell(r, 2, {formula: `=10 * Multipliers!A2`}); // 20 per row via cross-sheet ref
        }

        const pivot = sf.pivot(1, 2);
        assert.equal(pivot.groupByLabel, "상태");
        assert.equal(pivot.totalCount, 160);
        assert.equal(pivot.grandTotal, 3200);
        const wonGroup = pivot.groups.find(g => g.groupKey === "Won");
        assert.equal(wonGroup?.count, 80);
        assert.equal(wonGroup?.sum, 1600);

        const base = office.bases("sheet-big");
        const statusCol = base.columns.find(c => c.col === 1);
        assert.equal(statusCol?.header, "상태");
        assert.equal(statusCol?.role, "status");
        assert.equal(base.records.length, 160);
    } finally {
        ws.dispose({discardHistory: true});
    }
});
