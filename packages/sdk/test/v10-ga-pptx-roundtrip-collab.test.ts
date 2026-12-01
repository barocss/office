import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {pptxBytesToSlideNodes} from "@barocss/office-slide";
import {createOffice} from "../dist/index.js";

test("v1.0.0 GA: Full OpenXML PPTX Export -> Import round-trip (backgrounds, text, shapes, tables & speaker notes)", async () => {
    const wsA = new Workspace({actor: "exporter"});
    wsA.createUnit({id: "slide-src", kind: "slide", title: "Source Deck"});
    const officeA = createOffice(wsA);
    const src = officeA.slide("slide-src");

    src.addKpiSlide({
        title: "BaroCSS Office 1.0 GA",
        cards: [
            {metric: "₩145M", label: "Q4 총 매출"},
            {metric: "33 Tools", label: "Claude/Codex MCP"},
        ],
        notes: "발표 시작: 1.0 정식 릴리즈 핵심 지표를 강조합니다.",
    });
    src.addTable(0, {
        rows: [
            ["영역", "포맷", "상태"],
            ["Docs", "DOCX", "양방향 완료"],
            ["Sheets", "XLSX", "양방향 완료"],
            ["Slides", "PPTX", "양방향 완료"],
        ],
        x: 80,
        y: 380,
        width: 560,
        height: 220,
    });
    src.applyTheme("executive-navy");

    const pptxBytes = src.exportPptxBytes();
    assert.ok(pptxBytes.byteLength > 500, "PPTX archive should be non-empty");

    // Parse directly via pptxBytesToSlideNodes
    const parsedNodes = await pptxBytesToSlideNodes(pptxBytes);
    assert.equal(parsedNodes.length, 1);

    // Import into a brand-new Workspace via SlideFacade.importPptxBytes()
    const wsB = new Workspace({actor: "importer"});
    wsB.createUnit({id: "slide-dst", kind: "slide", title: "Imported Deck"});
    const officeB = createOffice(wsB);
    const dst = officeB.slide("slide-dst");

    const importedCount = await dst.importPptxBytes(pptxBytes, {replace: true});
    assert.equal(importedCount, 1);

    const slides = dst.listSlides();
    assert.equal(slides.length, 1);
    assert.equal(slides[0].canvas.background, "#0f172a");
    assert.ok(slides[0].notes.includes("1.0 정식 릴리즈"), "Speaker notes should round-trip losslessly");

    const importedTable = slides[0].objects.find(o => o.type === "table");
    assert.ok(importedTable, "Native PowerPoint <a:tbl> should import as editable table object");
    assert.equal(importedTable!.tableRows?.length, 4);
    assert.equal(importedTable!.tableRows?.[3]?.[1], "PPTX");

    const hasTitleText = slides[0].objects.some(
        o => (o.text ?? "").includes("BaroCSS Office 1.0 GA") || (o.label ?? "").includes("BaroCSS Office 1.0 GA"),
    );
    assert.equal(hasTitleText, true, "Slide title/text should survive PPTX round-trip");

    wsA.dispose({discardHistory: true});
    wsB.dispose({discardHistory: true});
});
