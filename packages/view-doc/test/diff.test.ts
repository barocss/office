import assert from "node:assert/strict";
import test from "node:test";
import {computeProposalDiff, diffInlineText} from "@doc-office/view-doc";
import {DocUnit, Workspace} from "@doc-office/workspace-core";

test("diffInlineText highlights minimal changed span", () => {
    const segs = diffInlineText("Hello world!", "Hello AI world!");
    assert.deepEqual(segs, [
        {kind: "equal", text: "Hello "},
        {kind: "insert", text: "AI "},
        {kind: "equal", text: "world!"},
    ]);
});

test("computeProposalDiff reports modified and added blocks cleanly", () => {
    const ws = new Workspace({actor: "tester"});
    const doc = ws.createUnit({kind: "doc", title: "Diff Test"}) as DocUnit;
    doc.edit([{op: "insert", at: [0, 0], content: "Quarterly revenue was strong."}]);

    const preview = doc.previewEdits([
        {op: "insert", at: [0, 29], content: " (+18% YoY)"},
    ]);
    const hunks = computeProposalDiff(preview.before, preview.after);
    assert.equal(hunks.length, 1);
    assert.equal(hunks[0].kind, "modified");
    assert.equal(hunks[0].beforeText, "Quarterly revenue was strong.");
    assert.equal(hunks[0].afterText, "Quarterly revenue was strong. (+18% YoY)");
    assert.deepEqual(hunks[0].segments, [
        {kind: "equal", text: "Quarterly revenue was strong."},
        {kind: "insert", text: " (+18% YoY)"},
    ]);

    ws.dispose();
});
