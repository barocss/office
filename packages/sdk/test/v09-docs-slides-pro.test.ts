import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {matchMarkdownInputRule} from "@barocss/office-doc";
import {createOffice} from "../dist/index.js";

test("v0.9.0: Docs Markdown input rules + SlideFacade.applyTheme() + SVG preview", () => {
    // 1. Markdown instant input rules
    assert.deepEqual(matchMarkdownInputRule("#"), {action: "block", blockType: "heading1", triggerLength: 1});
    assert.deepEqual(matchMarkdownInputRule("##"), {action: "block", blockType: "heading2", triggerLength: 2});
    assert.deepEqual(matchMarkdownInputRule("###"), {action: "block", blockType: "heading3", triggerLength: 3});
    assert.deepEqual(matchMarkdownInputRule("-"), {action: "list", listStyle: "bullet", triggerLength: 1});
    assert.deepEqual(matchMarkdownInputRule("*"), {action: "list", listStyle: "bullet", triggerLength: 1});
    assert.deepEqual(matchMarkdownInputRule("1."), {action: "list", listStyle: "numbered", triggerLength: 2});
    assert.deepEqual(matchMarkdownInputRule("[]"), {action: "block", blockType: "task", triggerLength: 2});
    assert.deepEqual(matchMarkdownInputRule("[ ]"), {action: "block", blockType: "task", triggerLength: 3});
    assert.deepEqual(matchMarkdownInputRule(">"), {action: "block", blockType: "quote", triggerLength: 1});
    assert.deepEqual(matchMarkdownInputRule("```"), {action: "block", blockType: "code-block", triggerLength: 3});
    assert.deepEqual(matchMarkdownInputRule("---"), {action: "divider", triggerLength: 3});
    assert.equal(matchMarkdownInputRule("hello"), null);

    // 2. SlideFacade.applyTheme() across all slides & single slide + SVG preview
    const ws = new Workspace({actor: "v09-tester"});
    ws.createUnit({id: "slide-theme", kind: "slide", title: "Theme Deck"});
    const office = createOffice(ws);
    const slide = office.slide("slide-theme");

    slide.addKpiSlide({
        title: "Q4 실적 요약",
        cards: [
            {metric: "₩145M", label: "총 매출"},
            {metric: "118%", label: "목표 달성률"},
        ],
        notes: "핵심 발표자 노트",
    });

    const updated = slide.applyTheme("executive-navy");
    assert.ok(updated >= 1);
    const deck = slide.listSlides();
    assert.equal(deck[0].canvas.background, "#0f172a");
    assert.ok(deck[0].objects.some(o => o.type === "shape" && o.fill === "#1e293b"));

    slide.applyTheme("warm-editorial", 0);
    const deckWarm = slide.listSlides();
    assert.equal(deckWarm[0].canvas.background, "#fafaf9");

    const preview = slide.renderSvg({slideIndex: 0});
    assert.ok(preview.svg.includes("#fafaf9"), "SVG preview should reflect applied slide theme background");

    ws.dispose({discardHistory: true});
});
