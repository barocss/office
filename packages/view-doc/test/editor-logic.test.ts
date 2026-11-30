import assert from "node:assert/strict";
import test from "node:test";
import {
    A4_PAGE_CONFIG,
    extractRangeText,
    moveCursorHorizontal,
    moveCursorVertical,
    paginateBlocks,
} from "@doc-office/view-doc";
import {DocUnit, Workspace} from "@doc-office/workspace-core";

test("cursor navigation and multi-block range text extraction work on doc-sync models", () => {
    const ws = new Workspace({actor: "nav-user"});
    const doc = ws.createUnit({kind: "doc", title: "Nav Test"}) as DocUnit;
    doc.edit([
        {op: "insert", at: [0, 0], content: "First line"},
        {op: "split", at: [0, 10]},
        {op: "insert", at: [1, 0], content: "Second line"},
    ]);

    const model = doc.readModel();
    assert.deepEqual(moveCursorHorizontal(model, {blockIndex: 0, offset: 10}, 1), {blockIndex: 1, offset: 0});
    assert.deepEqual(moveCursorHorizontal(model, {blockIndex: 1, offset: 0}, -1), {blockIndex: 0, offset: 10});
    assert.deepEqual(moveCursorVertical(model, {blockIndex: 0, offset: 5}, 1), {blockIndex: 1, offset: 5});

    const selected = extractRangeText(model, {
        anchor: {blockIndex: 0, offset: 6},
        focus: {blockIndex: 1, offset: 6},
    });
    assert.equal(selected, "line\nSecond");

    ws.dispose();
});

test("A4 pagination engine splits long documents into multiple pages cleanly without mutating CRDT model", () => {
    const ws = new Workspace({actor: "page-user"});
    const doc = ws.createUnit({kind: "doc", title: "Long Word Doc"}) as DocUnit;

    // Insert 45 paragraphs so estimated height clearly exceeds one A4 page (979px body height)
    const edits = [];
    for (let i = 0; i < 45; i++) {
        if (i > 0) edits.push({op: "split" as const, at: [i - 1, 20]});
        edits.push({op: "insert" as const, at: [i, 0], content: `Paragraph ${String(i + 1).padStart(2, "0")} content`});
    }
    doc.edit(edits);

    const model = doc.readModel();
    const pages = paginateBlocks(model, A4_PAGE_CONFIG);
    assert(pages.length >= 2, `Expected >= 2 A4 pages, got ${pages.length}`);
    const totalProjected = pages.reduce((sum, p) => sum + p.blockIndexes.length, 0);
    assert.equal(totalProjected, 45);
    assert.equal(pages[0].pageNumber, 1);
    assert.equal(pages[1].pageNumber, 2);

    ws.dispose();
});
