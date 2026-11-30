import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {PassThrough} from "node:stream";
import test from "node:test";
import {
    WorktreeConflictError,
    createOffice,
    createOfficeWorktree,
    formatBindingDisplay,
} from "@barocss/office-sdk";
import {OfficeStdioMcpHandler, attachStdioMcpTransport} from "@barocss/office-sdk/stdio";
import {Workspace} from "@barocss/office-core";

test("OfficeSDK Facades + Linter + autoFixLayout + Isolated Worktree cross-unit PR merge", () => {
    const liveWs = new Workspace({actor: "live-owner"});
    liveWs.createUnit({id: "doc-plan", kind: "doc", title: "Plan"});
    liveWs.createUnit({id: "sheet-kpi", kind: "sheet", title: "KPI"});
    liveWs.createUnit({id: "slide-deck", kind: "slide", title: "Deck"});

    const liveOffice = createOffice(liveWs);
    liveOffice.doc("doc-plan").appendSection({heading: "Initial", level: 1, body: "Baseline text"});
    liveOffice.sheet("sheet-kpi").setTable("A1", ["Item", "Amount"], [
        ["Docs", 40000],
        ["Sheets", 30000],
        ["Total", "=SUM(B2:B3)"],
    ]);
    liveOffice.slide("slide-deck").addKpiSlide({
        title: "Baseline KPI",
        cards: [{metric: "70K", label: "Revenue"}],
    });

    // 1. Create an isolated Worktree for an AI agent (live workspace must stay untouched!)
    const wt = createOfficeWorktree(liveWs, {title: "Q4 AI Update", author: "antigravity-agent"});
    wt.sdk.doc("doc-plan").appendSection({
        heading: "AI Analysis",
        level: 2,
        body: "Revenue exceeded target.",
        bullets: ["Docs +25%", "Sheets +18%"],
        callout: {tone: "ai", text: "Auto-verified via Worktree"},
    });
    wt.sdk.doc("doc-plan").insertTableFromData(["Metric", "Value"], [["ARR", "$1.4M"]]);

    // Introduce a formula error in Sheet -> verify Sheet Linter catches it -> fix it
    wt.sdk.sheet("sheet-kpi").setCell("C2", "=B2/0");
    assert.equal(wt.sdk.sheet("sheet-kpi").lint().ok, false);
    assert(wt.sdk.sheet("sheet-kpi").lint().issues.some(i => i.code === "SHEET_FORMULA_ERROR"));
    wt.sdk.sheet("sheet-kpi").setCell("C1", "Share").setCell("C2", "=B2/B4", {numberFormat: "percent"});
    assert.equal(wt.sdk.sheet("sheet-kpi").lint().ok, true);

    // Introduce out-of-bounds + overlapping slide shapes -> verify Slide Linter catches -> autoFixLayout fixes!
    wt.sdk.slide("slide-deck").addShapeWithLabel(0, {label: "Overflow Box", x: 1180, y: 200, width: 240, height: 140});
    wt.sdk.slide("slide-deck").addShapeWithLabel(0, {label: "Colliding Box", x: 1180, y: 200, width: 240, height: 140});
    const beforeFixLint = wt.sdk.slide("slide-deck").lint();
    assert.equal(beforeFixLint.ok, false);
    assert(beforeFixLint.issues.some(i => i.code === "SLIDE_OUT_OF_BOUNDS"));

    const fixedCount = wt.sdk.slide("slide-deck").autoFixLayout(0);
    assert(fixedCount >= 2);
    assert.equal(wt.sdk.slide("slide-deck").lint().ok, true);

    // Verify PPTX export produces a valid PK ZIP archive
    const pptx = wt.sdk.slide("slide-deck").exportPptxBytes();
    assert.equal(pptx[0], 0x50);
    assert.equal(pptx[1], 0x4b);

    // 2. Verify live workspace has NOT been mutated before merge!
    assert(!liveOffice.doc("doc-plan").readText().includes("AI Analysis"));
    assert.equal(liveOffice.sheet("sheet-kpi").evaluateCell("C2"), null);

    // 3. Review cross-unit diff + clean lint, then Merge Worktree into live workspace
    const diff = wt.diff();
    assert.equal(diff.unitDiffs.length, 3);
    assert.equal(diff.lint.ok, true);

    const {mergedUnits} = wt.mergeInto(liveWs);
    assert.equal(mergedUnits.length, 3);

    // 4. Verify live workspace now has all merged Doc, Sheet, and Slide changes!
    assert(liveOffice.doc("doc-plan").readText().includes("AI Analysis"));
    assert.equal(Math.round((liveOffice.sheet("sheet-kpi").evaluateCell("C2") as number) * 100), 57);
    assert(liveOffice.slide("slide-deck").listSlides()[0].objects.length >= 4);

    // 5. Verify Headless SVG Visual Preview Renderer for Docs, Sheets, and Slides (with Lint Overlay)
    const docPrev = liveOffice.renderPreview("doc-plan", {showLintOverlay: true});
    assert.equal(docPrev.kind, "doc");
    assert(docPrev.svg.includes("<svg"));
    assert(docPrev.svg.includes("AI Analysis"));

    const sheetPrev = liveOffice.renderPreview("sheet-kpi", {showLintOverlay: true});
    assert.equal(sheetPrev.kind, "sheet");
    assert(sheetPrev.svg.includes("70,000") || sheetPrev.svg.includes("70000"));
    assert(sheetPrev.svg.includes("57.1%") || sheetPrev.svg.includes("57%"));

    const slidePrev = liveOffice.renderPreview("slide-deck", {slideIndex: 0, showLintOverlay: true});
    assert.equal(slidePrev.kind, "slide");
    assert.equal(slidePrev.width, 1280);
    assert.equal(slidePrev.height, 720);
    assert(slidePrev.svg.includes("Baseline KPI"));
    assert(slidePrev.svg.includes("Lint OK"));

    liveWs.dispose({discardHistory: true});
});

test("Worktree 3-way conflict detection, force merge, and Sheet cell deletion propagation", () => {
    const liveWs = new Workspace({actor: "live_owner"});
    liveWs.createUnit({id: "doc-spec", kind: "doc", title: "Spec"});
    liveWs.createUnit({id: "sheet-fin", kind: "sheet", title: "Finance"});

    const live = createOffice(liveWs);
    live.doc("doc-spec").appendSection({heading: "v1", level: 1, body: "Original paragraph"});
    live.sheet("sheet-fin").setTable("A1", ["Item", "Value"], [
        ["Alpha", 100],
        ["Obsolete", 999],
    ]);

    const wt = createOfficeWorktree(liveWs, {title: "Agent cleanup", author: "agent.v2"});
    wt.sdk.doc("doc-spec").appendSection({heading: "Agent Section", level: 2, body: "Added by agent"});
    // Clear obsolete row in worktree
    wt.sdk.sheet("sheet-fin").setCell("A3", null).setCell("B3", null);

    // Concurrent human edit on live Doc causes 3-way conflict
    live.doc("doc-spec").appendSection({heading: "Human Edit", level: 2, body: "Edited live"});

    const conflicts = wt.detectConflicts(liveWs);
    assert.equal(conflicts.length, 1);
    assert.equal(conflicts[0].unitId, "doc-spec");

    // Non-force merge MUST throw WorktreeConflictError without mutating live Sheet!
    assert.throws(() => wt.mergeInto(liveWs), WorktreeConflictError);
    assert.equal(live.sheet("sheet-fin").evaluateCell("B3"), 999);

    // Force merge applies both Doc & Sheet deletion cleanly
    const result = wt.mergeInto(liveWs, {force: true});
    assert.equal(result.mergedUnits.length, 2);
    assert.equal(live.sheet("sheet-fin").evaluateCell("B3"), null);
    assert(live.doc("doc-spec").readText().includes("Agent Section"));

    liveWs.dispose({discardHistory: true});
});

test("Cross-Unit Live Data Binding syncs Sheet formulas into Docs, Slides, and clean SVG previews", () => {
    const ws = new Workspace({actor: "binding_owner"});
    ws.createUnit({id: "doc-brief", kind: "doc", title: "Exec Brief"});
    ws.createUnit({id: "sheet-rev", kind: "sheet", title: "Q4 Rev"});
    ws.createUnit({id: "slide-kpi", kind: "slide", title: "KPI Deck"});

    const office = createOffice(ws);
    office.sheet("sheet-rev").setTable("A1", ["Product", "Revenue"], [
        ["Docs", 48000000],
        ["Sheets", 62000000],
        ["Total", "=SUM(B2:B3)"],
    ]);
    office.sheet("sheet-rev").setCell("B4", "=SUM(B2:B3)", {numberFormat: "currency"});

    office.doc("doc-brief").appendSection({
        heading: "Q4 Revenue",
        level: 1,
        body: "Live total revenue is {{sheet-rev!B4:currency}}.",
    });
    office.slide("slide-kpi").addKpiSlide({
        title: "Live KPI",
        cards: [{metric: "{{sheet-rev!B4:currency}}", label: "Total Revenue"}],
    });

    const sync1 = office.syncBindings();
    assert.equal(sync1.totalBindings, 2);
    assert.equal(sync1.updatedCount, 2);
    assert.equal(sync1.errorCount, 0);
    assert(office.doc("doc-brief").readText().includes("110,000,000"));
    assert.equal(formatBindingDisplay("Total: {{sheet-rev!B4:currency => ₩110,000,000}}"), "Total: ₩110,000,000");

    // Mutate Sheet -> re-sync updates both Doc and Slide automatically!
    office.sheet("sheet-rev").setCell("B2", 88000000);
    const beforeResync = office.listBindings();
    assert.equal(beforeResync.staleCount, 2);

    const sync2 = office.syncBindings();
    assert.equal(sync2.updatedCount, 2);
    assert(office.doc("doc-brief").readText().includes("150,000,000"));

    // Headless SVG preview displays clean formatted value (no raw mustache brackets)
    const slideSvg = office.renderPreview("slide-kpi").svg;
    assert(slideSvg.includes("150,000,000"));
    assert(!slideSvg.includes("{{sheet-rev!B4"));

    ws.dispose({discardHistory: true});
});

test("Stdio MCP Server handles Content-Length & NDJSON framing and persists standalone JSON workspace", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-office-stdio-"));
    const wsFile = path.join(tmpDir, "workspace.json");
    const handler = new OfficeStdioMcpHandler({filePath: wsFile});
    const input = new PassThrough();
    const output = new PassThrough();
    const received: string[] = [];
    output.on("data", chunk => received.push(chunk.toString("utf8")));

    const transport = attachStdioMcpTransport(handler, input, output);
    try {
        // 1. Send initialize via Content-Length MCP framing
        const initBody = JSON.stringify({jsonrpc: "2.0", id: 1, method: "initialize", params: {}});
        input.write(`Content-Length: ${Buffer.byteLength(initBody, "utf8")}\r\n\r\n${initBody}`);

        // 2. Send office_batch macro via NDJSON line (set sheet -> compute pivot in 1 round-trip!)
        input.write(
            `${JSON.stringify({
                jsonrpc: "2.0",
                id: 2,
                method: "tools/call",
                params: {
                    name: "office_batch",
                    arguments: {
                        steps: [
                            {tool: "sheet_set_range", arguments: {unitId: "sheet-main", cells: {A1: "Group", B1: "Val", A2: "Pro", B2: 12345, A3: "Pro", B3: 655}}},
                            {tool: "office_pivot", arguments: {unitId: "sheet-main", groupByCol: 0, valueCol: 1}},
                        ],
                    },
                },
            })}\n`,
        );

        await new Promise(r => setTimeout(r, 80));
        const allOut = received.join("");
        assert(allOut.includes("barocss-office-stdio-mcp"));
        assert(allOut.includes("Content-Length:"));
        assert(allOut.includes('"executed":2'));
        assert(allOut.includes("13000"));
        assert(fs.existsSync(wsFile));
        assert(fs.readFileSync(wsFile, "utf8").includes("12345"));
    } finally {
        transport.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});

test("SDK Intelligence: unified cross-unit search, AI contextPack, and Doc-to-Deck synthesis with live KPI slide", () => {
    const ws = new Workspace({actor: "intel_owner"});
    ws.createUnit({id: "doc-strategy", kind: "doc", title: "2026 Strategy"});
    ws.createUnit({id: "sheet-metrics", kind: "sheet", title: "Metrics"});
    ws.createUnit({id: "slide-auto", kind: "slide", title: "Auto Deck"});

    const office = createOffice(ws);
    office.sheet("sheet-metrics").setTable("A1", ["Metric", "Value"], [
        ["ARR", 145000000],
        ["Retention", 0.98],
    ]);
    office.sheet("sheet-metrics").setCell("B2", 145000000, {numberFormat: "currency"});

    office.doc("doc-strategy").appendSection({
        heading: "2026 AI Office Strategy",
        level: 1,
        body: "Unified CRDT office suite built for autonomous AI agents.",
    });
    office.doc("doc-strategy").appendSection({
        heading: "Growth Pillars",
        level: 2,
        bullets: ["Native DOM Docs", "Canvas 2D Sheets", "Design Canvas Slides"],
        callout: {tone: "ai", text: "Live ARR target: {{sheet-metrics!B2:currency}}"},
    });

    // 1. Unified cross-unit search finds matches across Doc & Sheet
    const search = office.search("145,000,000");
    assert(search.totalHits >= 1);
    assert(search.hits.some(h => h.unitId === "sheet-metrics" && h.location === "B2"));

    // 2. Token-efficient AI Context Pack
    const pack = office.contextPack();
    assert.equal(pack.unitCount, 3);
    assert.equal(pack.docs[0].outline.length, 2);
    assert.equal(pack.sheets[0].headers[0], "Metric");
    assert.equal(pack.bindings.total, 1);

    // 3. Auto-generate a clean, Lint-passing Slide Deck from the Doc + Live KPI slide
    const gen = office.generateDeckFromDoc({
        docUnitId: "doc-strategy",
        slideUnitId: "slide-auto",
        replace: true,
        theme: "executive-navy",
    });
    assert.equal(gen.slidesGenerated, 3); // Cover + Growth Pillars + Live KPI slide
    assert.equal(gen.lintOk, true);
    const kpiSlideSvg = office.renderPreview("slide-auto", {slideIndex: 2}).svg;
    assert(kpiSlideSvg.includes("145,000,000"));
    assert(!kpiSlideSvg.includes("{{sheet-metrics!B2"));

    ws.dispose({discardHistory: true});
});
