import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import {Client, StructuralSheet} from "@barocss/doc-sync";
import {NodeHttpTransport} from "@barocss/doc-sync/node";
import {OFFICE_DOC_SCHEMA, OFFICE_SHEET_SCHEMA} from "@barocss/office-schemas";
import {startOfficeServer} from "../src/server.ts";

const waitFor = async (check: () => boolean, timeoutMs = 2000) => {
    const start = Date.now();
    while (!check()) {
        if (Date.now() - start > timeoutMs) throw new Error("Timed out waiting for condition");
        await new Promise(r => setTimeout(r, 15));
    }
};

test("HTTP/SSE office server syncs two peers, serves MCP JSON-RPC, and persists across restart", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-srv-"));
    const srv1 = await startOfficeServer({port: 0, dataDir});

    try {
        const alice = new Client({
            schema: OFFICE_DOC_SCHEMA,
            actor: "alice",
            transport: new NodeHttpTransport("doc-live", "alice", srv1.url),
        });
        const bob = new Client({
            schema: OFFICE_DOC_SCHEMA,
            actor: "bob",
            transport: new NodeHttpTransport("doc-live", "bob", srv1.url),
        });
        alice.connect();
        bob.connect();

        await waitFor(() => alice.synchronized && bob.synchronized);
        alice.edit([{op: "insert", at: [0, 0], content: "Persisted over SSE"}]);

        await waitFor(() => {
            const run = bob.model().children?.[0]?.runs?.[0];
            return Boolean(run && "text" in run && run.text === "Persisted over SSE");
        });

        // Verify MCP JSON-RPC 2.0 endpoint (tools/list + unit_read_slice)
        const listRes = await fetch(`${srv1.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({jsonrpc: "2.0", id: 1, method: "tools/list"}),
        });
        assert.equal(listRes.status, 200);
        const listJson = (await listRes.json()) as {result: {tools: Array<{name: string}>}};
        assert(listJson.result.tools.length >= 15);
        assert(listJson.result.tools.some(t => t.name === "office_render_preview"));

        // Verify Progressive Disclosure compact toolset (?toolset=compact -> 5 tools + discover/invoke)
        const compactListRes = await fetch(`${srv1.url}/api/mcp?toolset=compact`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({jsonrpc: "2.0", id: 101, method: "tools/list"}),
        });
        assert.equal(compactListRes.status, 200);
        const compactListJson = (await compactListRes.json()) as {result: {tools: Array<{name: string}>}};
        assert.equal(compactListJson.result.tools.length, 5);
        assert.ok(compactListJson.result.tools.some(t => t.name === "office_discover_tools"));
        assert.ok(compactListJson.result.tools.some(t => t.name === "office_invoke"));

        const discoverRes = await fetch(`${srv1.url}/api/mcp?toolset=compact`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 102,
                method: "tools/call",
                params: {name: "office_discover_tools", arguments: {query: "preview"}},
            }),
        });
        const discoverJson = (await discoverRes.json()) as {
            result: {structuredContent: {tools: Array<{name: string}>}};
        };
        assert.ok(discoverJson.result.structuredContent.tools.some(t => t.name === "office_render_preview"));

        const invokeRes = await fetch(`${srv1.url}/api/mcp?toolset=compact`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 103,
                method: "tools/call",
                params: {name: "office_invoke", arguments: {tool: "unit_read_slice", arguments: {unitId: "doc-live"}}},
            }),
        });
        const invokeJson = (await invokeRes.json()) as {result: {structuredContent: {slice: {total: number}}}};
        assert.equal(invokeJson.result.structuredContent.slice.total, 1);

        // Verify headless SVG preview HTTP endpoint + MCP tool
        const svgRes = await fetch(`${srv1.url}/api/preview/doc-live.svg?lintOverlay=1`);
        assert.equal(svgRes.status, 200);
        assert(svgRes.headers.get("content-type")?.includes("image/svg+xml"));
        const svgText = await svgRes.text();
        assert(svgText.includes("<svg"));
        assert(svgText.includes("Persisted over SSE"));

        const readRes = await fetch(`${srv1.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 2,
                method: "tools/call",
                params: {name: "unit_read_slice", arguments: {unitId: "doc-live"}},
            }),
        });
        const readJson = (await readRes.json()) as {result: {structuredContent: {slice: {total: number}}}};
        assert.equal(readJson.result.structuredContent.slice.total, 1);

        // Verify MCP unit_propose_edits pushes live CRDT update to connected SSE peers
        const mcpEditRes = await fetch(`${srv1.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 3,
                method: "tools/call",
                params: {
                    name: "unit_propose_edits",
                    arguments: {
                        unitId: "doc-live",
                        actor: "antigravity-mcp",
                        docEdits: [{op: "insert", at: [1], content: [{type: "paragraph", runs: [{text: "Edited by MCP", marks: {}}]}]}],
                    },
                },
            }),
        });
        assert.equal(mcpEditRes.status, 200);
        await waitFor(() => {
            const p2 = bob.model().children?.[1]?.runs?.[0];
            return Boolean(p2 && "text" in p2 && p2.text === "Edited by MCP");
        });

        // Verify StructuralSheet sync endpoint persistence
        const sheetA = new StructuralSheet({
            actor: "alice",
            sheetId: "sheet-q4",
            rows: 1000,
            columns: 52,
            schema: OFFICE_SHEET_SCHEMA,
        });
        const ops = [
            ...sheetA.setCell(0, 0, {value: "Revenue", bold: true}),
            ...sheetA.setCell(0, 1, {value: 99000, formula: "=SUM(B2:B4)"}),
        ];
        const postSheet = await fetch(`${srv1.url}/api/sheets/sheet-q4/ops`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({ops}),
        });
        assert.equal(postSheet.status, 200);

        // Verify cross-device real-time Presence endpoint (/api/presence/:unitId)
        const presPost = await fetch(`${srv1.url}/api/presence/doc-live`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({peerId: "peer-alice", name: "Alice", color: "#2563eb", cursor: {x: 120, y: 80}}),
        });
        assert.equal(presPost.status, 200);
        const presGet = (await (await fetch(`${srv1.url}/api/presence/doc-live`)).json()) as {
            peers: Array<{peerId: string; name: string}>;
        };
        assert.equal(presGet.peers.length, 1);
        assert.equal(presGet.peers[0].name, "Alice");
        await fetch(`${srv1.url}/api/presence/doc-live`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({peerId: "peer-alice", leave: true}),
        });
        const presAfterLeave = (await (await fetch(`${srv1.url}/api/presence/doc-live`)).json()) as {peers: unknown[]};
        assert.equal(presAfterLeave.peers.length, 0);

        // Verify Multi-Agent Coordination endpoints (/api/collab/*) with overlap 409 conflict & @mention handoff
        const claimA = await fetch(`${srv1.url}/api/collab/leases/claim`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({unitId: "sheet-q4", scope: "range:B2:B5", actor: "finance-agent", intent: "Update Q4"}),
        });
        assert.equal(claimA.status, 200);
        const claimB = await fetch(`${srv1.url}/api/collab/leases/claim`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({unitId: "sheet-q4", scope: "range:B3:C4", actor: "rogue-bot", intent: "Overwrite"}),
        });
        assert.equal(claimB.status, 409);
        const cmtRes = await fetch(`${srv1.url}/api/collab/comments`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({unitId: "doc-live", target: "section:1", author: "finance-agent", body: "@writer-agent please review"}),
        });
        assert.equal(cmtRes.status, 200);
        const cmtJson = (await cmtRes.json()) as {comment: {id: string; mentions: string[]}};
        assert.deepEqual(cmtJson.comment.mentions, ["writer-agent"]);
        const resCmt = await fetch(`${srv1.url}/api/collab/comments/${encodeURIComponent(cmtJson.comment.id)}/resolve`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({resolvedBy: "writer-agent"}),
        });
        assert.equal(resCmt.status, 200);
        const collabState = (await (await fetch(`${srv1.url}/api/collab/state`)).json()) as {
            leases: unknown[];
            comments: Array<{status: string}>;
        };
        assert.equal(collabState.leases.length, 1);
        assert.equal(collabState.comments[0].status, "resolved");

        alice.clearHistory();
        bob.clearHistory();
        alice.dispose();
        bob.dispose();
    } finally {
        await srv1.close();
    }

    // Restart server on the same JSONL dataDir and verify both Doc & Sheet replay!
    const srv2 = await startOfficeServer({port: 0, dataDir});
    try {
        const carol = new Client({
            schema: OFFICE_DOC_SCHEMA,
            actor: "carol",
            transport: new NodeHttpTransport("doc-live", "carol", srv2.url),
        });
        carol.connect();
        await waitFor(() => carol.synchronized);
        const run = carol.model().children?.[0]?.runs?.[0];
        assert(run && "text" in run);
        assert.equal(run.text, "Persisted over SSE");

        const restoredSheetRoom = srv2.sheets.getOrCreate("sheet-q4");
        assert.equal(restoredSheetRoom.sheet.getCell(0, 0).value, "Revenue");
        assert.equal(restoredSheetRoom.sheet.getCell(0, 1).formula, "=SUM(B2:B4)");

        carol.clearHistory();
        carol.dispose();
    } finally {
        await srv2.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});

test("startOfficeServer serves static SPA files and index.html fallback when staticDir is configured", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-spa-data-"));
    const staticDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-spa-dist-"));
    fs.mkdirSync(path.join(staticDir, "assets"), {recursive: true});
    fs.writeFileSync(path.join(staticDir, "index.html"), "<!doctype html><html><body>BaroCSS SPA</body></html>", "utf8");
    fs.writeFileSync(path.join(staticDir, "assets", "app.js"), "console.log('barocss');", "utf8");

    const srv = await startOfficeServer({port: 0, dataDir, staticDir});
    try {
        // Root serves index.html
        const rootRes = await fetch(`${srv.url}/`);
        assert.equal(rootRes.status, 200);
        assert(rootRes.headers.get("content-type")?.includes("text/html"));
        assert((await rootRes.text()).includes("BaroCSS SPA"));

        // Static asset serves with JS MIME type
        const jsRes = await fetch(`${srv.url}/assets/app.js`);
        assert.equal(jsRes.status, 200);
        assert(jsRes.headers.get("content-type")?.includes("javascript"));
        assert.equal(await jsRes.text(), "console.log('barocss');");

        // Deep client route falls back to index.html
        const deepRes = await fetch(`${srv.url}/sheet/sheet-q4-rev?look=space`);
        assert.equal(deepRes.status, 200);
        assert((await deepRes.text()).includes("BaroCSS SPA"));

        // API route still returns JSON
        const healthRes = await fetch(`${srv.url}/api/health`);
        assert.equal(healthRes.status, 200);
        const health = (await healthRes.json()) as {ok: boolean};
        assert.equal(health.ok, true);
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
        fs.rmSync(staticDir, {recursive: true, force: true});
    }
});

test("startOfficeServer enforces Bearer API key, viewer read-only access, and scoped agent MCP toolsets", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-auth-"));
    const srv = await startOfficeServer({
        port: 0,
        dataDir,
        apiKey: "admin-secret",
        agentTokens: [
            {token: "viewer-tok", actor: "auditor", role: "viewer", toolset: "compact"},
            {token: "finance-tok", actor: "finance-agent", role: "editor", toolset: "sheets,collab"},
        ],
    });
    try {
        // /api/health remains open and reports authEnabled: true
        const healthRes = await fetch(`${srv.url}/api/health`);
        assert.equal(healthRes.status, 200);
        assert.equal(((await healthRes.json()) as {authEnabled: boolean}).authEnabled, true);

        // Missing token -> 401
        const unauthRes = await fetch(`${srv.url}/api/collab/state`);
        assert.equal(unauthRes.status, 401);

        // Viewer token -> GET allowed (200), POST collab blocked (403)
        const viewerGet = await fetch(`${srv.url}/api/collab/state`, {
            headers: {authorization: "Bearer viewer-tok"},
        });
        assert.equal(viewerGet.status, 200);

        const viewerPost = await fetch(`${srv.url}/api/collab/leases/claim`, {
            method: "POST",
            headers: {"content-type": "application/json", authorization: "Bearer viewer-tok"},
            body: JSON.stringify({unitId: "sheet-1", actor: "auditor", scope: "range:A1:A1"}),
        });
        assert.equal(viewerPost.status, 403);

        // Viewer token -> MCP read-only allowed, MCP mutating tool blocked (403)
        const viewerMcpList = await fetch(`${srv.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", authorization: "Bearer viewer-tok"},
            body: JSON.stringify({jsonrpc: "2.0", id: 1, method: "tools/list"}),
        });
        assert.equal(viewerMcpList.status, 200);
        const viewerTools = ((await viewerMcpList.json()) as {result: {tools: Array<{name: string}>}}).result.tools;
        assert.equal(viewerTools.length, 5, "Viewer token pinned to compact toolset");

        const viewerMcpMutate = await fetch(`${srv.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", authorization: "Bearer viewer-tok"},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 2,
                method: "tools/call",
                params: {name: "sheet_set_range", arguments: {unitId: "sheet-1", cells: {A1: 1}}},
            }),
        });
        assert.equal(viewerMcpMutate.status, 403);

        // Scoped finance editor token -> MCP tools/list scoped to sheets + collab + meta
        const finList = await fetch(`${srv.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", "x-api-key": "finance-tok"},
            body: JSON.stringify({jsonrpc: "2.0", id: 3, method: "tools/list"}),
        });
        assert.equal(finList.status, 200);
        const finNames = ((await finList.json()) as {result: {tools: Array<{name: string}>}}).result.tools.map(t => t.name);
        assert.ok(finNames.includes("sheet_set_range"));
        assert.ok(!finNames.includes("board_add_sticky"));

        // Admin API key -> full POST access
        const adminClaim = await fetch(`${srv.url}/api/collab/leases/claim`, {
            method: "POST",
            headers: {"content-type": "application/json", authorization: "Bearer admin-secret"},
            body: JSON.stringify({unitId: "sheet-1", actor: "admin", scope: "range:A1:A5"}),
        });
        assert.equal(adminClaim.status, 200);
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});

test("HTTP /api/mcp supports collab_* tools, form_configure, live sheet_set_validation, and atomic POST /api/forms/:id/submit", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-phase0-"));
    const srv = await startOfficeServer({port: 0, dataDir});

    const callMcp = async <T = unknown>(id: number, name: string, args: Record<string, unknown>): Promise<T> => {
        const res = await fetch(`${srv.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({jsonrpc: "2.0", id, method: "tools/call", params: {name, arguments: args}}),
        });
        assert.equal(res.status, 200);
        const json = (await res.json()) as {result: {isError?: boolean; structuredContent?: T; content?: Array<{text?: string}>}};
        assert.ok(!json.result.isError, `MCP tool ${name} failed: ${json.result.content?.[0]?.text ?? ""}`);
        return json.result.structuredContent as T;
    };

    try {
        // 1. MCP collab_claim_lease + collab_list_leases backed by shared DurableCollabStore
        const claim = await callMcp<{ok: boolean; lease: {leaseId: string; unitId: string; actor: string; scope: string}}>(
            1,
            "collab_claim_lease",
            {unitId: "sheet-budget", scope: "range:A1:C5", actor: "agent-alpha", intent: "Budget update"},
        );
        assert.equal(claim.ok, true);
        assert.equal(claim.lease.actor, "agent-alpha");

        const listed = await callMcp<{leases: Array<{leaseId: string; unitId: string; actor: string}>}>(
            2,
            "collab_list_leases",
            {unitId: "sheet-budget"},
        );
        assert.equal(listed.leases.length, 1);
        assert.equal(listed.leases[0].leaseId, claim.lease.leaseId);

        // Verify HTTP /api/collab/state sees the exact same lease claimed via MCP
        const stateRes = await fetch(`${srv.url}/api/collab/state`);
        assert.equal(stateRes.status, 200);
        const stateJson = (await stateRes.json()) as {leases: Array<{leaseId: string}>};
        assert.ok(stateJson.leases.some(l => l.leaseId === claim.lease.leaseId));

        // Comments + audit + release via MCP
        const addedCmt = await callMcp<{comment: {id: string; mentions: string[]}}>(3, "collab_add_comment", {
            unitId: "sheet-budget",
            target: "range:A1:C5",
            author: "agent-alpha",
            body: "@agent-beta please verify Q4 numbers",
        });
        assert.deepEqual(addedCmt.comment.mentions, ["agent-beta"]);

        const resolvedCmt = await callMcp<{comment: {status: string; replies: unknown[]}}>(4, "collab_resolve_comment", {
            commentId: addedCmt.comment.id,
            resolvedBy: "agent-beta",
            replyBody: "Verified!",
        });
        assert.equal(resolvedCmt.comment.status, "resolved");
        assert.equal(resolvedCmt.comment.replies.length, 1);

        const auditRes = await callMcp<{audit: unknown[]}>(5, "collab_audit_log", {});
        assert.ok(Array.isArray(auditRes.audit));

        const rel = await callMcp<{released: number}>(6, "collab_release_lease", {leaseId: claim.lease.leaseId});
        assert.equal(rel.released, 1);

        // 2. MCP form_configure -> persists OFFICE_FORM_SCHEMA hub + linked target sheet headers
        const configured = await callMcp<{applied: boolean; spec: {title: string; targetSheetId: string; fields: unknown[]}}>(
            7,
            "form_configure",
            {
                unitId: "form-nps",
                title: "고객 만족도 설문",
                targetSheetId: "sheet-nps-responses",
                fields: [
                    {id: "f-name", label: "이름", type: "text", required: true},
                    {id: "f-score", label: "점수", type: "rating", required: true},
                    {id: "f-note", label: "메모", type: "textarea"},
                ],
            },
        );
        assert.equal(configured.applied, true);
        assert.equal(configured.spec.targetSheetId, "sheet-nps-responses");
        assert.equal(configured.spec.fields.length, 3);

        // 3. Atomic POST /api/forms/:id/submit — rejects missing required fields with 400
        const badSubmit = await fetch(`${srv.url}/api/forms/form-nps/submit`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({answers: {"f-score": 5}}),
        });
        assert.equal(badSubmit.status, 400);

        // 4. Atomic POST /api/forms/:id/submit — writes row 1 and row 2 sequentially into DurableSheetStore
        const submit1Res = await fetch(`${srv.url}/api/forms/form-nps/submit`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({answers: {"f-name": "Alice", "f-score": 5, "f-note": "Great"}}),
        });
        assert.equal(submit1Res.status, 200);
        const submit1 = (await submit1Res.json()) as {ok: boolean; rowIndex: number; targetSheetId: string};
        assert.equal(submit1.ok, true);
        assert.equal(submit1.rowIndex, 1);
        assert.equal(submit1.targetSheetId, "sheet-nps-responses");

        const submit2Res = await fetch(`${srv.url}/api/forms/form-nps/submit`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({answers: {"f-name": "Bob", "f-score": 4, "f-note": "Solid"}}),
        });
        assert.equal(submit2Res.status, 200);
        const submit2 = (await submit2Res.json()) as {ok: boolean; rowIndex: number};
        assert.equal(submit2.rowIndex, 2);

        // Verify DurableSheetStore persisted both rows atomically
        const sheetRoom = srv.sheets.getOrCreate("sheet-nps-responses");
        assert.equal(sheetRoom.sheet.getCell(0, 1).value, "이름");
        assert.equal(sheetRoom.sheet.getCell(1, 1).value, "Alice");
        assert.equal(sheetRoom.sheet.getCell(1, 2).value, 5);
        assert.equal(sheetRoom.sheet.getCell(2, 1).value, "Bob");
        assert.equal(sheetRoom.sheet.getCell(2, 2).value, 4);

        // Verify MCP form_get reflects both responses
        const formGet = await callMcp<{summary: {totalResponses: number}; responses: Array<{rowIndex: number}>}>(
            8,
            "form_get",
            {unitId: "form-nps"},
        );
        assert.equal(formGet.summary.totalResponses, 2);
        assert.equal(formGet.responses.length, 2);

        // 5. Verify live-mode sheet_set_validation persists validation ops to DurableSheetStore
        const valRes = await callMcp<{applied: boolean}>(9, "sheet_set_validation", {
            unitId: "sheet-nps-responses",
            range: "C2:C3",
            type: "number",
            min: 1,
            max: 5,
        });
        assert.equal(valRes.applied, true);
        const persistedVal = srv.sheets.getOrCreate("sheet-nps-responses").sheet.getCell(1, 2).validation;
        assert.ok(typeof persistedVal === "string" && persistedVal.length > 0, "Validation rule should persist in DurableSheetStore");
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});
