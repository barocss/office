import assert from "node:assert/strict";
import test from "node:test";
import {DocUnit} from "@barocss/office-core";
import {
    buildConvertBlockTypeEdits,
    buildDeleteBlockEdits,
    buildDuplicateBlockEdits,
    buildMoveBlockEdits,
    buildResolveSuggestionSpanEdits,
    extractNodeText,
    findContiguousLinkSpan,
    findContiguousSuggestionSpan,
} from "@barocss/office-doc";

test("Docs v7 block ops: move, duplicate, delete, and convert blocks cleanly in CRDT", () => {
    const unit = new DocUnit({id: "doc-block-ops", kind: "doc", actor: "human"});
    unit.edit([
        {op: "delete", at: [0], count: unit.readModel().children?.length ?? 0},
        {
            op: "insert",
            at: [0],
            content: [
                {type: "heading1", runs: [{text: "Alpha", marks: {}}]},
                {type: "paragraph", runs: [{text: "Beta", marks: {}}]},
                {type: "paragraph", runs: [{text: "Gamma", marks: {}}]},
            ],
        },
    ]);

    // 1. Move block 0 ("Alpha") down to index 2
    const moveEdits = buildMoveBlockEdits(unit.readModel(), 0, 2);
    assert.equal(moveEdits.length, 2);
    unit.edit(moveEdits);
    assert.deepEqual(
        (unit.readModel().children ?? []).map(n => extractNodeText(n)),
        ["Beta", "Gamma", "Alpha"],
    );

    // 2. Duplicate block 1 ("Gamma")
    unit.edit(buildDuplicateBlockEdits(unit.readModel(), 1));
    assert.deepEqual(
        (unit.readModel().children ?? []).map(n => extractNodeText(n)),
        ["Beta", "Gamma", "Gamma", "Alpha"],
    );

    // 3. Convert block 1 ("Gamma") -> code-block -> callout -> heading2
    unit.edit(buildConvertBlockTypeEdits(unit.readModel(), 1, "code-block"));
    assert.equal(unit.readModel().children?.[1]?.type, "code-block");
    assert.equal(unit.readModel().children?.[1]?.attrs?.language, "typescript");

    unit.edit(buildConvertBlockTypeEdits(unit.readModel(), 1, "callout"));
    assert.equal(unit.readModel().children?.[1]?.type, "callout");
    assert.equal(extractNodeText(unit.readModel().children![1]), "Gamma");

    unit.edit(buildConvertBlockTypeEdits(unit.readModel(), 1, "heading2"));
    assert.equal(unit.readModel().children?.[1]?.type, "heading2");
    assert.equal(extractNodeText(unit.readModel().children![1]), "Gamma");

    // 4. Delete blocks down to last one; deleting the last block leaves a safe empty paragraph
    unit.edit(buildDeleteBlockEdits(unit.readModel(), 3));
    unit.edit(buildDeleteBlockEdits(unit.readModel(), 2));
    unit.edit(buildDeleteBlockEdits(unit.readModel(), 1));
    assert.equal(unit.readModel().children?.length, 1);
    unit.edit(buildDeleteBlockEdits(unit.readModel(), 0));
    assert.equal(unit.readModel().children?.length, 1);
    assert.equal(unit.readModel().children?.[0]?.type, "paragraph");
    assert.equal(extractNodeText(unit.readModel().children![0]), "");
});

test("Docs v7 per-hunk Track Changes & contiguous link span detection", () => {
    const unit = new DocUnit({id: "doc-sug-link", kind: "doc", actor: "human"});
    unit.edit([
        {op: "delete", at: [0], count: unit.readModel().children?.length ?? 0},
        {
            op: "insert",
            at: [0],
            content: [
                {
                    type: "paragraph",
                    runs: [
                        {text: "Keep ", marks: {}},
                        {text: "added ", marks: {suggestion: "insert"}},
                        {text: "bold-add", marks: {suggestion: "insert", bold: true}},
                        {text: " mid ", marks: {}},
                        {text: "old-text", marks: {suggestion: "delete"}},
                        {text: " end", marks: {}},
                    ],
                },
                {
                    type: "paragraph",
                    runs: [
                        {text: "Visit ", marks: {}},
                        {text: "Baro", marks: {link: "https://barocss.com", bold: true}},
                        {text: "CSS", marks: {link: "https://barocss.com"}},
                        {text: " now", marks: {}},
                    ],
                },
            ],
        },
    ]);

    // Contiguous insert suggestion spans across bold+non-bold runs ("added bold-add")
    const insSpan = findContiguousSuggestionSpan(unit.readModel().children?.[0] ?? null, 7);
    assert.ok(insSpan);
    assert.equal(insSpan.kind, "insert");
    assert.equal(insSpan.text, "added bold-add");

    // Accept ONLY the insert hunk; delete hunk stays untouched
    const acceptIns = buildResolveSuggestionSpanEdits(unit.readModel(), [0], 7, "accept");
    assert.ok(acceptIns);
    unit.edit(acceptIns.edits);
    assert.equal(extractNodeText(unit.readModel().children![0]), "Keep added bold-add mid old-text end");
    assert.equal(findContiguousSuggestionSpan(unit.readModel().children?.[0] ?? null, 7), null);

    // Reject ONLY the delete hunk -> keeps "old-text" and clears suggestion mark
    const delOffset = extractNodeText(unit.readModel().children![0]).indexOf("old-text");
    const rejectDel = buildResolveSuggestionSpanEdits(unit.readModel(), [0], delOffset + 2, "reject");
    assert.ok(rejectDel);
    assert.equal(rejectDel.span.kind, "delete");
    unit.edit(rejectDel.edits);
    assert.equal(extractNodeText(unit.readModel().children![0]), "Keep added bold-add mid old-text end");
    assert.equal(findContiguousSuggestionSpan(unit.readModel().children?.[0] ?? null, delOffset + 2), null);

    // Link span merges adjacent runs with identical URL
    const linkSpan = findContiguousLinkSpan(unit.readModel().children?.[1] ?? null, 8);
    assert.ok(linkSpan);
    assert.equal(linkSpan.url, "https://barocss.com");
    assert.equal(linkSpan.text, "BaroCSS");
    assert.equal(linkSpan.start, 6);
    assert.equal(linkSpan.end, 13);
});
