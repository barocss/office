import assert from "node:assert/strict";
import test from "node:test";
import {createOffice, createOfficeWorktree} from "@doc-office/sdk";
import {Workspace} from "@doc-office/workspace-core";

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
