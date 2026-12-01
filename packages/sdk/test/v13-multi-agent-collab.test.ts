import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {
    LeaseConflictError,
    WorktreeConflictError,
    createOffice,
    createOfficeWorktree,
    scopesOverlap,
} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

test("v1.3.0: Multi-Agent Collaborative Editing (2D Leases, @Handoff Comments, Selective Rollback, Disjoint Worktree Auto-Merge & 43 MCP Tools)", async () => {
    // 1. Scope overlap predicates
    assert.equal(scopesOverlap("range:B2:D5", "range:C4:E8"), true);
    assert.equal(scopesOverlap("range:B2:B5", "range:D2:D5"), false);
    assert.equal(scopesOverlap("block:1-3", "block:3-5"), true);
    assert.equal(scopesOverlap("block:0-1", "block:4-6"), false);
    assert.equal(scopesOverlap("section:1", "all"), true);

    const ws = new Workspace({actor: "human-owner"});
    ws.createUnit({id: "doc-q4", kind: "doc", title: "Q4 Strategy"});
    ws.createUnit({id: "sheet-q4", kind: "sheet", title: "Q4 Revenue"});
    const office = createOffice(ws);

    office.doc("doc-q4").appendSection({heading: "Baseline", level: 1, body: "Human intro paragraph."});
    office.sheet("sheet-q4").setTable("A1", ["Product", "Rev", "Owner"], [
        ["Docs", 48_000_000, "Alice"],
        ["Sheets", 35_000_000, "Bob"],
    ]);

    // 2. Semantic Region Leases: block overlapping agent, allow disjoint agent
    const l1 = office.collab.claimLease({
        unitId: "sheet-q4",
        scope: "range:B2:B3",
        actor: "finance-agent",
        intent: "Update revenue numbers",
    });
    assert.equal(l1.ok, true);

    const overlapAttempt = office.collab.claimLease({
        unitId: "sheet-q4",
        scope: "range:A2:B2",
        actor: "rogue-agent",
        intent: "Overwrite B2",
    });
    assert.equal(overlapAttempt.ok, false);
    if (!overlapAttempt.ok) assert.equal(overlapAttempt.conflict.actor, "finance-agent");

    assert.throws(
        () =>
            office.collab.runAsAgent(
                {unitId: "sheet-q4", actor: "rogue-agent", scope: "range:B2:B2", intent: "Steal B2"},
                () => office.sheet("sheet-q4").setCell("B2", 0),
            ),
        LeaseConflictError,
    );

    // Disjoint range succeeds concurrently!
    const l2 = office.collab.claimLease({
        unitId: "sheet-q4",
        scope: "range:C2:C3",
        actor: "ops-agent",
        intent: "Reassign owners",
    });
    assert.equal(l2.ok, true);
    assert.equal(office.collab.listLeases("sheet-q4").length, 2);

    if (l1.ok) office.collab.releaseLease(l1.lease.leaseId);
    if (l2.ok) office.collab.releaseLease(l2.lease.leaseId);

    // 3. Per-Agent Attribution & Selective Rollback (Sheet + Doc)
    const editA = office.collab.runAsAgent(
        {unitId: "sheet-q4", actor: "finance-agent", scope: "range:B2:B2", intent: "Raise Docs rev"},
        () => office.sheet("sheet-q4").setCell("B2", 60_000_000),
    );
    office.collab.runAsAgent(
        {unitId: "sheet-q4", actor: "ops-agent", scope: "range:C2:C2", intent: "Assign Minji"},
        () => office.sheet("sheet-q4").setCell("C2", "Minji"),
    );

    // Roll back ONLY finance-agent; ops-agent's C2 edit MUST remain intact!
    const rbSheet = office.collab.rollbackEdit(editA.record.id);
    assert.equal(rbSheet.ok, true);
    assert.equal(office.sheet("sheet-q4").evaluateCell("B2"), 48_000_000);
    assert.equal(office.sheet("sheet-q4").evaluateCell("C2"), "Minji");

    // Doc selective rollback
    const docEditA = office.collab.runAsAgent(
        {unitId: "doc-q4", actor: "writer-a", scope: "section:1", intent: "Add draft A"},
        () => office.doc("doc-q4").appendSection({heading: "Draft A", level: 2, body: "Content from Agent A"}),
    );
    office.collab.runAsAgent(
        {unitId: "doc-q4", actor: "writer-b", scope: "section:2", intent: "Add draft B"},
        () => office.doc("doc-q4").appendSection({heading: "Draft B", level: 2, body: "Content from Agent B"}),
    );
    const rbDoc = office.collab.rollbackEdit(docEditA.record.id);
    assert.equal(rbDoc.ok, true);
    const finalDocText = office.doc("doc-q4").readText();
    assert.equal(finalDocText.includes("Content from Agent A"), false);
    assert.equal(finalDocText.includes("Content from Agent B"), true);
    assert.equal(finalDocText.includes("Human intro paragraph."), true);

    // 4. Disjoint Cell-Level Parallel Sheet Worktree Auto-Merge
    const wtA = createOfficeWorktree(ws, {title: "Agent A B2", author: "agent-a"});
    const wtB = createOfficeWorktree(ws, {title: "Agent B C3", author: "agent-b"});
    const wtC = createOfficeWorktree(ws, {title: "Agent C B2 Conflict", author: "agent-c"});

    wtA.sdk.sheet("sheet-q4").setCell("B2", 55_000_000);
    wtB.sdk.sheet("sheet-q4").setCell("C3", "Sora");
    wtC.sdk.sheet("sheet-q4").setCell("B2", 99_000_000);

    wtA.mergeInto(ws);
    // wtB touched C3 (disjoint from B2) -> MUST auto-merge with zero conflict!
    const mergedB = wtB.mergeInto(ws);
    assert.deepEqual(mergedB.mergedUnits, ["sheet-q4"]);
    assert.equal(office.sheet("sheet-q4").evaluateCell("B2"), 55_000_000);
    assert.equal(office.sheet("sheet-q4").evaluateCell("C3"), "Sora");

    // wtC also touched B2 -> MUST throw WorktreeConflictError!
    assert.throws(() => wtC.mergeInto(ws), WorktreeConflictError);

    // 5. MCP 43 Tools: claim/release leases, @mention handoff comments, resolve, audit log
    const mcp = new OfficeStdioMcpHandler({workspace: ws});
    const listRes = await mcp.handle({jsonrpc: "2.0", id: 1, method: "tools/list"});
    const tools = (listRes?.result as {tools: Array<{name: string}>}).tools;
    assert.ok(tools.length >= 43, `Expected >= 43 MCP tools, got ${tools.length}`);

    const cmtRes = await mcp.handle({
        jsonrpc: "2.0",
        id: 2,
        method: "tools/call",
        params: {
            name: "collab_add_comment",
            arguments: {
                unitId: "doc-q4",
                target: "section:2",
                author: "writer-b",
                body: "@reviewer-agent Please verify Draft B numbers.",
            },
        },
    });
    const commentId = (cmtRes?.result as {structuredContent: {comment: {id: string; mentions: string[]}}}).structuredContent.comment.id;
    assert.deepEqual(
        (cmtRes?.result as {structuredContent: {comment: {mentions: string[]}}}).structuredContent.comment.mentions,
        ["reviewer-agent"],
    );

    const openForReviewer = await mcp.handle({
        jsonrpc: "2.0",
        id: 3,
        method: "tools/call",
        params: {name: "collab_list_comments", arguments: {mention: "reviewer-agent", status: "open"}},
    });
    assert.equal((openForReviewer?.result as {structuredContent: {comments: unknown[]}}).structuredContent.comments.length, 1);

    await mcp.handle({
        jsonrpc: "2.0",
        id: 4,
        method: "tools/call",
        params: {
            name: "collab_resolve_comment",
            arguments: {commentId, resolvedBy: "reviewer-agent", replyBody: "LGTM — verified!"},
        },
    });
    const afterResolve = office.collab.listComments({status: "resolved"});
    assert.equal(afterResolve.length, 1);
    assert.equal(afterResolve[0].replies.length, 1);
});
