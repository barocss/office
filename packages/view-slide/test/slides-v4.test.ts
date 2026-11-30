import assert from "node:assert/strict";
import test from "node:test";
import {DocUnit} from "@barocss/office-core";
import {
    addChart,
    addShape,
    addTable,
    appendSlide,
    extractSlideDeck,
    slidesToPptxBytes,
    snapFrameToGuides,
    updateSlideChart,
    updateSlideTable,
} from "@barocss/office-slide";

test("Slides v4: native Table & Chart CRDT objects, equal-spacing smart guides, and PPTX <a:tbl> export", () => {
    const unit = new DocUnit({id: "slide-v4-test", kind: "slide", actor: "human"});
    const slideRoot = appendSlide(unit, {title: "Q4 KPI Deck"});

    // 1. Add native Slide Table & mutate cells
    const tablePath = addTable(unit, slideRoot, {
        rows: [
            ["제품", "Q4"],
            ["Docs", "48M"],
        ],
    });
    updateSlideTable(unit, tablePath, {
        rows: [
            ["제품", "Q4", "상태"],
            ["Docs", "48M", "초과 달성"],
        ],
        headerFill: "#ecfdf5",
    });

    // 2. Add native Slide Chart & mutate kind/data
    const chartPath = addChart(unit, slideRoot, {
        kind: "bar",
        title: "분기 매출",
        data: [
            {label: "Docs", value: 48},
            {label: "Sheets", value: 35},
            {label: "Sync", value: 62},
        ],
    });
    updateSlideChart(unit, chartPath, {kind: "line", accentColor: "#4f46e5"});

    const deck = extractSlideDeck(unit);
    assert.equal(deck.length, 1);
    const tbl = deck[0].objects.find(o => o.type === "table");
    const chart = deck[0].objects.find(o => o.type === "chart");
    assert.ok(tbl);
    assert.equal(tbl.tableRows?.length, 2);
    assert.equal(tbl.tableRows?.[1]?.[2], "초과 달성");
    assert.equal(tbl.headerFill, "#ecfdf5");

    assert.ok(chart);
    assert.equal(chart.chartKind, "line");
    assert.equal(chart.accentColor, "#4f46e5");
    assert.equal(chart.chartData?.length, 3);

    // 3. Equal-spacing smart guides between two sibling shapes
    addShape(unit, slideRoot, {kind: "rectangle", frame: {x: 100, y: 200, width: 120, height: 100}});
    addShape(unit, slideRoot, {kind: "rectangle", frame: {x: 460, y: 200, width: 120, height: 100}});
    const deck2 = extractSlideDeck(unit);
    const siblings = deck2[0].objects.filter(o => o.type === "shape");
    // Gap between 220 and 460 is 240px. Placing a 120px box near x=282 should snap to ideal x=280 (60px gap on both sides!)
    const snap = snapFrameToGuides(
        {x: 282, y: 200, width: 120, height: 100},
        siblings,
        1280,
        720,
    );
    assert.equal(snap.x, 280);
    assert.equal(snap.spacings.length, 2);
    assert.equal(snap.spacings[0].dist, 60);
    assert.equal(snap.spacings[1].dist, 60);

    // 4. PPTX export includes genuine OpenXML <a:tbl> and chart title
    const pptx = slidesToPptxBytes(deck2);
    assert.equal(pptx[0], 0x50); // 'P'
    assert.equal(pptx[1], 0x4b); // 'K'
    const decoded = new TextDecoder().decode(pptx);
    assert.ok(decoded.includes("<a:tbl>"));
    assert.ok(decoded.includes("초과 달성"));
    assert.ok(decoded.includes("분기 매출"));
});
