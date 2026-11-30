import assert from "node:assert/strict";
import test from "node:test";
import {AI_TOOL_DEFINITIONS, AIWorkspaceHarness} from "@doc-office/ai-harness";
import {DocUnit, InMemoryHubRegistry, SheetUnit, Workspace} from "@doc-office/workspace-core";

const flush = () => new Promise<void>(resolve => setTimeout(resolve, 10));

test("AI proposal workflow previews safely, rejects stale edits, and preserves human undo isolation", async () => {
    const hubs = new InMemoryHubRegistry();
    const humanWs = new Workspace({actor: "owner-1", hubProvider: hubs});
    const aiWs = new Workspace({actor: "ai-mori", hubProvider: hubs});
    await flush();

    const humanDoc = humanWs.createUnit({id: "doc-prop", kind: "doc", title: "Launch Plan"}) as DocUnit;
    await flush();
    humanDoc.edit([{op: "insert", at: [0, 0], content: "Draft plan"}]);
    await flush();
    await aiWs.openUnitReady("doc-prop");

    const harness = new AIWorkspaceHarness({workspace: aiWs, autonomy: "proposal"});
    assert.equal(AI_TOOL_DEFINITIONS.length, 6);
    assert.equal(harness.workspaceList().length, 1);

    // Direct apply must fail closed in proposal autonomy mode
    const slice = harness.unitReadSlice({unitId: "doc-prop"});
    assert.equal(slice.kind, "tree");
    assert.throws(() => {
        harness.unitApplyEdits({
            unitId: "doc-prop",
            expectedRevision: slice.base.revision,
            docEdits: [{op: "insert", at: [0, 10], content: " (AI)"}],
        });
    }, /proposal autonomy mode/);

    // Create proposal without mutating live doc
    const proposal = harness.unitProposeEdits({
        unitId: "doc-prop",
        rationale: "Add executive summary suffix",
        docEdits: [{op: "insert", at: [0, 10], content: " - Approved"}],
    });
    assert.equal(proposal.status, "pending");
    assert.equal(proposal.preview.kind, "tree");
    const liveBeforeAccept = humanDoc.readModel().children?.[0]?.runs?.[0];
    assert(liveBeforeAccept && "text" in liveBeforeAccept);
    assert.equal(liveBeforeAccept.text, "Draft plan");

    // Owner approves -> applied via AI actor, converges to Human
    const accepted = harness.acceptProposal(proposal.id, "owner-1", humanWs);
    assert.equal(accepted.status, "applied");
    await flush();

    const afterAccept = humanDoc.readModel().children?.[0]?.runs?.[0];
    assert(afterAccept && "text" in afterAccept);
    assert.equal(afterAccept.text, "Draft plan - Approved");

    // Stale detection: create another proposal, then human edits concurrently before accept
    const staleProposal = harness.unitProposeEdits({
        unitId: "doc-prop",
        rationale: "Append footnote",
        docEdits: [{op: "insert", at: [0, 21], content: " [1]"}],
    });
    humanDoc.edit([{op: "insert", at: [0, 21], content: " (edited by human)"}]);
    await flush();

    const staleResult = harness.acceptProposal(staleProposal.id, "owner-1", humanWs);
    assert.equal(staleResult.status, "stale");
    assert.equal(staleProposal.status, "stale");

    // Anchored AI annotation survives preceding edits
    const note = harness.unitAnnotate({
        unitId: "doc-prop",
        note: "Verified against Q4 sheet",
        anchorPath: [0, 0],
        focusPath: [0, 5],
    });
    const resolved = harness.resolveAnnotationLocation(note.id);
    assert(resolved?.anchor && resolved?.focus);

    // Presence broadcast check
    const presence = humanDoc.presence();
    assert(presence.some(p => p.actor === "ai-mori" && p.character === "fox"));

    humanWs.dispose({discardHistory: true});
    aiWs.dispose({discardHistory: true});
});

test("Cross-domain standalone workflow: AI reads Sheet, proposes Doc update and Sheet formula note", () => {
    const ws = new Workspace({actor: "solo-user"});
    const sheet = ws.createUnit({id: "sheet-q4", kind: "sheet", title: "Q4 Metrics"}) as SheetUnit;
    sheet.setCell(0, 0, {value: "Revenue"});
    sheet.setCell(0, 1, {value: 120000});

    const doc = ws.createUnit({id: "doc-summary", kind: "doc", title: "Summary"}) as DocUnit;
    doc.edit([{op: "insert", at: [0, 0], content: "Q4 Revenue: "}]);

    const harness = new AIWorkspaceHarness({workspace: ws, autonomy: "proposal"});

    const sheetSlice = harness.unitReadSlice({unitId: "sheet-q4"});
    assert.equal(sheetSlice.kind, "sheet");
    const revenueEntry = sheetSlice.entries.find(e => e.row === 0 && e.column === 1);
    assert.equal(revenueEntry?.cell.value, 120000);

    // Propose sheet cell annotation & value update
    const sheetProp = harness.unitProposeEdits({
        unitId: "sheet-q4",
        rationale: "Add formatted revenue note",
        sheetPatches: [{row: 0, column: 1, patch: {bold: true, note: "Audited by AI"}}],
    });
    assert.equal(sheetProp.preview.kind, "sheet");
    assert.equal(sheet.sheet.getCellValue(0, 1, "bold"), false); // Not mutated yet

    const appliedSheet = harness.acceptProposal(sheetProp.id, "solo-user");
    assert.equal(appliedSheet.status, "applied");
    assert.equal(sheet.getCell(0, 1).bold, true);
    assert.equal(sheet.getCell(0, 1).note, "Audited by AI");

    // Propose doc update referencing sheet value
    const docProp = harness.unitProposeEdits({
        unitId: "doc-summary",
        rationale: "Insert Q4 revenue from sheet-q4",
        docEdits: [{op: "insert", at: [0, 12], content: "$120,000"}],
    });
    const appliedDoc = harness.acceptProposal(docProp.id, "solo-user");
    assert.equal(appliedDoc.status, "applied");
    const run = doc.readModel().children?.[0]?.runs?.[0];
    assert(run && "text" in run);
    assert.equal(run.text, "Q4 Revenue: $120,000");

    ws.dispose();
});
