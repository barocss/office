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
