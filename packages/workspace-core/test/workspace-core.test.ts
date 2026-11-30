import assert from "node:assert/strict";
import test from "node:test";
import {
    DocUnit,
    InMemoryHubRegistry,
    MemoryStorageAdapter,
    SheetUnit,
    Workspace,
} from "@doc-office/workspace-core";

const flush = () => new Promise<void>(resolve => setTimeout(resolve, 10));

test("standalone local workspace creates doc/sheet/slide, saves snapshot, and reopens intact", async () => {
    const storage = new MemoryStorageAdapter();
    const ws = new Workspace({actor: "alice", storage});
    assert.equal(ws.mode, "local");

    const doc = ws.createUnit({kind: "doc", title: "Q4 Report"}) as DocUnit;
    doc.edit([{op: "insert", at: [0, 0], content: "Hello AI Workspace"}]);

    const sheet = ws.createUnit({kind: "sheet", title: "Revenue"}) as SheetUnit;
    sheet.setCell(0, 0, {value: "Q4", bold: true});
    sheet.setCell(0, 1, {value: 42000, numberFormat: "$#,##0"});

    const slide = ws.createUnit({kind: "slide", title: "Board Deck"}) as DocUnit;
    assert.equal(slide.kind, "slide");

    const {savedUnits} = await ws.saveLocal();
    assert.equal(savedUnits.length, 3);
    ws.dispose();

    const reopened = await Workspace.openLocal(storage);
    assert.equal(reopened.listUnits().length, 3);

    const reopenedDoc = reopened.requireDocUnit(doc.id);
    const firstRun = reopenedDoc.readModel().children?.[0]?.runs?.[0];
    assert(firstRun && "text" in firstRun);
    assert.equal(firstRun.text, "Hello AI Workspace");

    // Verify bounded slice read works on reopened doc
    const slice = reopenedDoc.readSlice({start: 0, limit: 10});
    assert.equal(slice.total, 1);
    assert.equal(slice.children.length, 1);

    // Verify detached preview does not mutate live doc
    const preview = reopenedDoc.previewEdits([{op: "insert", at: [0, 18], content: "!!"}]);
    const previewRun = preview.after.children?.[0]?.runs?.[0];
    assert(previewRun && "text" in previewRun);
    assert.equal(previewRun.text, "Hello AI Workspace!!");
    const liveRun = reopenedDoc.readModel().children?.[0]?.runs?.[0];
    assert(liveRun && "text" in liveRun);
    assert.equal(liveRun.text, "Hello AI Workspace");

    const reopenedSheet = reopened.requireSheetUnit(sheet.id);
    assert.equal(reopenedSheet.getCell(0, 0).value, "Q4");
    assert.equal(reopenedSheet.getCell(0, 1).value, 42000);

    reopened.dispose();
});

test("sync workspace converges across human and AI agent actors via InMemoryHubRegistry", async () => {
    const hubs = new InMemoryHubRegistry();
    const humanWs = new Workspace({actor: "human-1", hubProvider: hubs});
    const aiWs = new Workspace({actor: "agent-mori", hubProvider: hubs});
    await flush();

    assert.equal(humanWs.mode, "sync");
    assert.equal(aiWs.mode, "sync");

    const humanDoc = humanWs.createUnit({id: "doc-sync-test", kind: "doc", title: "Live Spec"}) as DocUnit;
    await flush();

    assert.equal(aiWs.listUnits().length, 1);
    const aiDoc = aiWs.requireDocUnit("doc-sync-test");
    await flush();

    humanDoc.edit([{op: "insert", at: [0, 0], content: "Human "}]);
    await flush();
    aiDoc.edit([{op: "insert", at: [0, 6], content: "and AI"}]);
    await flush();

    const humanRun = humanDoc.readModel().children?.[0]?.runs?.[0];
    const aiRun = aiDoc.readModel().children?.[0]?.runs?.[0];
    assert(humanRun && "text" in humanRun);
    assert(aiRun && "text" in aiRun);
    assert.equal(humanRun.text, "Human and AI");
    assert.equal(aiRun.text, "Human and AI");

    // Per-actor undo isolation: undoing AI's edit preserves Human's text
    aiDoc.undo();
    await flush();
    const afterAiUndo = humanDoc.readModel().children?.[0]?.runs?.[0];
    assert(afterAiUndo && "text" in afterAiUndo);
    assert.equal(afterAiUndo.text, "Human ");

    humanWs.dispose({discardHistory: true});
    aiWs.dispose({discardHistory: true});
});
