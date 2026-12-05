import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import {Client, StructuralSheet} from "@barocss/doc-sync";
import {NodeHttpTransport} from "@barocss/doc-sync/node";
import {OFFICE_DOC_SCHEMA, OFFICE_SHEET_SCHEMA} from "@barocss/office-schemas";
import {startOfficeServer} from "../src/server.ts";
import {parseServerCliArgs} from "../src/cli.ts";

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

test("SQLite storage persists multi-workspace tenants (/api/workspaces & /api/w/:id/*) with strict isolation across restart", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-sqlite-"));

    // Verify CLI flag & BAROCSS_STORAGE env parsing
    assert.equal(parseServerCliArgs(["--storage", "sqlite", "--port", "6100"], {}).storage, "sqlite");
    assert.equal(parseServerCliArgs(["--storage=sqlite"], {}).storage, "sqlite");
    assert.equal(parseServerCliArgs([], {BAROCSS_STORAGE: "sqlite"}).storage, "sqlite");
    assert.equal(parseServerCliArgs([], {}).storage, "json");

    const callMcp = async <T = unknown>(
        baseUrl: string,
        endpoint: string,
        id: number,
        name: string,
        args: Record<string, unknown>,
        headers: Record<string, string> = {},
    ): Promise<T> => {
        const res = await fetch(`${baseUrl}${endpoint}`, {
            method: "POST",
            headers: {"content-type": "application/json", ...headers},
            body: JSON.stringify({jsonrpc: "2.0", id, method: "tools/call", params: {name, arguments: args}}),
        });
        assert.equal(res.status, 200);
        const json = (await res.json()) as {
            result: {isError?: boolean; structuredContent?: T; content?: Array<{text?: string}>};
        };
        assert.ok(!json.result.isError, `MCP tool ${name} failed: ${json.result.content?.[0]?.text ?? ""}`);
        return json.result.structuredContent as T;
    };

    const adminHeaders = {authorization: "Bearer sqlite-admin"};
    const viewerHeaders = {authorization: "Bearer sqlite-viewer"};

    const srv1 = await startOfficeServer({
        port: 0,
        storage: "sqlite",
        dataDir: tmpDir,
        apiKey: "sqlite-admin",
        agentTokens: [{token: "sqlite-viewer", actor: "auditor", role: "viewer"}],
    });

    try {
        // 1. Verify /api/health reports storage: "sqlite" and office.sqlite exists (no JSONL files)
        const healthRes = await fetch(`${srv1.url}/api/health`);
        assert.equal(healthRes.status, 200);
        const health = (await healthRes.json()) as {ok: boolean; storage: string};
        assert.equal(health.ok, true);
        assert.equal(health.storage, "sqlite");
        assert.equal(fs.existsSync(path.join(tmpDir, "office.sqlite")), true);

        // 2. Create doc, sheet, and collab lease in "default" workspace
        await callMcp(
            srv1.url,
            "/api/mcp",
            1,
            "wiki_create_page",
            {unitId: "doc-default-plan", title: "Default Q4 Plan", body: "Persisted in SQLite default tenant"},
            adminHeaders,
        );
        const defSheetClient = new StructuralSheet({
            actor: "default-user",
            sheetId: "sheet-default-rev",
            rows: 1000,
            columns: 52,
            schema: OFFICE_SHEET_SCHEMA,
        });
        const defSheetPost = await fetch(`${srv1.url}/api/sheets/sheet-default-rev/ops`, {
            method: "POST",
            headers: {"content-type": "application/json", ...adminHeaders},
            body: JSON.stringify({
                ops: [
                    ...defSheetClient.setCell(0, 0, {value: "Default Revenue"}),
                    ...defSheetClient.setCell(0, 1, {value: 120000}),
                ],
            }),
        });
        assert.equal(defSheetPost.status, 200);
        const defaultLeaseRes = await fetch(`${srv1.url}/api/collab/leases/claim`, {
            method: "POST",
            headers: {"content-type": "application/json", ...adminHeaders},
            body: JSON.stringify({unitId: "doc-default-plan", scope: "section:1", actor: "default-agent"}),
        });
        assert.equal(defaultLeaseRes.status, 200);

        // 3. Enforce Bearer auth on /api/workspaces & create tenant workspace "acme"
        const unauthWs = await fetch(`${srv1.url}/api/workspaces`);
        assert.equal(unauthWs.status, 401);

        const viewerCreateWs = await fetch(`${srv1.url}/api/workspaces`, {
            method: "POST",
            headers: {"content-type": "application/json", ...viewerHeaders},
            body: JSON.stringify({id: "blocked-ws", name: "Blocked"}),
        });
        assert.equal(viewerCreateWs.status, 403);

        const createAcme = await fetch(`${srv1.url}/api/workspaces`, {
            method: "POST",
            headers: {"content-type": "application/json", ...adminHeaders},
            body: JSON.stringify({id: "acme", name: "Acme Corp"}),
        });
        assert.equal(createAcme.status, 201);
        const acmeJson = (await createAcme.json()) as {id: string; name: string};
        assert.equal(acmeJson.id, "acme");
        assert.equal(acmeJson.name, "Acme Corp");

        // 4. Write isolated doc, sheet, and collab lease into "acme" via /api/w/acme/*
        await callMcp(
            srv1.url,
            "/api/w/acme/mcp",
            3,
            "wiki_create_page",
            {unitId: "doc-acme-secret", title: "Acme Confidential Roadmap", body: "Isolated tenant CRDT content"},
            adminHeaders,
        );
        const acmeSheetClient = new StructuralSheet({
            actor: "acme-user",
            sheetId: "sheet-acme-q4",
            rows: 1000,
            columns: 52,
            schema: OFFICE_SHEET_SCHEMA,
        });
        const acmeSheetPost = await fetch(`${srv1.url}/api/w/acme/sheets/sheet-acme-q4/ops`, {
            method: "POST",
            headers: {"content-type": "application/json", ...adminHeaders},
            body: JSON.stringify({
                ops: [...acmeSheetClient.setCell(0, 0, {value: "Acme ARR"})],
            }),
        });
        assert.equal(acmeSheetPost.status, 200);
        await callMcp(
            srv1.url,
            "/api/w/acme/mcp",
            4,
            "sheet_set_range",
            {unitId: "sheet-acme-q4", cells: {B1: 550000}},
            adminHeaders,
        );
        const acmeLeaseRes = await fetch(`${srv1.url}/api/w/acme/collab/leases/claim`, {
            method: "POST",
            headers: {"content-type": "application/json", ...adminHeaders},
            body: JSON.stringify({unitId: "doc-acme-secret", scope: "all", actor: "acme-agent"}),
        });
        assert.equal(acmeLeaseRes.status, 200);

        // Enforce viewer read-only on /api/w/acme/mcp (read allowed, mutate blocked 403)
        const viewerAcmeRead = await fetch(`${srv1.url}/api/w/acme/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", ...viewerHeaders},
            body: JSON.stringify({jsonrpc: "2.0", id: 5, method: "tools/call", params: {name: "workspace_list", arguments: {}}}),
        });
        assert.equal(viewerAcmeRead.status, 200);

        const viewerAcmeMutate = await fetch(`${srv1.url}/api/w/acme/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", ...viewerHeaders},
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 6,
                method: "tools/call",
                params: {name: "sheet_set_range", arguments: {unitId: "sheet-acme-q4", cells: {A2: "Hacked"}}},
            }),
        });
        assert.equal(viewerAcmeMutate.status, 403);

        // 5. Verify strict tenant isolation between "default" and "acme"
        const defaultUnits = (await (await fetch(`${srv1.url}/api/units`, {headers: adminHeaders})).json()) as {
            workspaceId: string;
            docs: string[];
            sheets: string[];
        };
        assert.equal(defaultUnits.workspaceId, "default");
        assert.ok(defaultUnits.docs.includes("doc-default-plan"));
        assert.ok(defaultUnits.sheets.includes("sheet-default-rev"));
        assert.ok(!defaultUnits.docs.includes("doc-acme-secret"));
        assert.ok(!defaultUnits.sheets.includes("sheet-acme-q4"));

        const acmeUnits = (await (await fetch(`${srv1.url}/api/w/acme/units`, {headers: adminHeaders})).json()) as {
            workspaceId: string;
            docs: string[];
            sheets: string[];
        };
        assert.equal(acmeUnits.workspaceId, "acme");
        assert.ok(acmeUnits.docs.includes("doc-acme-secret"));
        assert.ok(acmeUnits.sheets.includes("sheet-acme-q4"));
        assert.ok(!acmeUnits.docs.includes("doc-default-plan"));
        assert.ok(!acmeUnits.sheets.includes("sheet-default-rev"));

        const defaultCollab = (await (await fetch(`${srv1.url}/api/collab/state`, {headers: adminHeaders})).json()) as {
            leases: Array<{actor: string}>;
        };
        assert.deepEqual(defaultCollab.leases.map(l => l.actor), ["default-agent"]);

        const acmeCollab = (await (await fetch(`${srv1.url}/api/w/acme/collab/state`, {headers: adminHeaders})).json()) as {
            leases: Array<{actor: string}>;
        };
        assert.deepEqual(acmeCollab.leases.map(l => l.actor), ["acme-agent"]);

        // 6. Verify workspace deletion (forbid deleting "default", allow deleting non-default)
        const delDefault = await fetch(`${srv1.url}/api/workspaces/default`, {
            method: "DELETE",
            headers: adminHeaders,
        });
        assert.equal(delDefault.status, 400);

        const createTemp = await fetch(`${srv1.url}/api/workspaces`, {
            method: "POST",
            headers: {"content-type": "application/json", ...adminHeaders},
            body: JSON.stringify({id: "temp-ws", name: "Temporary"}),
        });
        assert.equal(createTemp.status, 201);
        const delTemp = await fetch(`${srv1.url}/api/workspaces/temp-ws`, {
            method: "DELETE",
            headers: adminHeaders,
        });
        assert.equal(delTemp.status, 200);
        const ghostRes = await fetch(`${srv1.url}/api/w/temp-ws/units`, {headers: adminHeaders});
        assert.equal(ghostRes.status, 404);

        // Verify no scattered .jsonl or collab-state.json files were written in sqlite mode
        const files = fs.readdirSync(tmpDir);
        assert.ok(!files.some(f => f.endsWith(".jsonl")), `Unexpected JSONL files in sqlite mode: ${files.join(", ")}`);
        assert.ok(!files.includes("collab-state.json"));
    } finally {
        await srv1.close();
    }

    // 7. Restart server against the SAME office.sqlite file and verify BOTH workspaces & CRDT contents survive intact!
    const srv2 = await startOfficeServer({port: 0, storage: "sqlite", dataDir: tmpDir});
    try {
        const wsListRes = await fetch(`${srv2.url}/api/workspaces`);
        assert.equal(wsListRes.status, 200);
        const wsList = (await wsListRes.json()) as {
            storage: string;
            workspaces: Array<{id: string; name: string; createdAt: string; unitCount: number}>;
        };
        assert.equal(wsList.storage, "sqlite");
        assert.deepEqual(wsList.workspaces.map(w => w.id), ["default", "acme"]);
        assert.equal(wsList.workspaces.find(w => w.id === "default")?.unitCount, 2);
        assert.equal(wsList.workspaces.find(w => w.id === "acme")?.unitCount, 2);

        // Verify "default" workspace CRDT doc, sheet, and collab survived restart
        const defDoc = await callMcp<{slice: {nodes: unknown[]}}>(srv2.url, "/api/mcp", 10, "unit_read_slice", {
            unitId: "doc-default-plan",
        });
        const defDocText = JSON.stringify(defDoc);
        assert.ok(defDocText.includes("Default Q4 Plan"));
        assert.ok(defDocText.includes("Persisted in SQLite default tenant"));

        const defSheet = await callMcp<{entries: Array<{row: number; column: number; cell: {value?: unknown}}>}>(
            srv2.url,
            "/api/mcp",
            11,
            "unit_read_slice",
            {unitId: "sheet-default-rev"},
        );
        assert.equal(defSheet.entries.find(e => e.row === 0 && e.column === 0)?.cell.value, "Default Revenue");
        assert.equal(defSheet.entries.find(e => e.row === 0 && e.column === 1)?.cell.value, 120000);

        const defCollabAfter = (await (await fetch(`${srv2.url}/api/collab/state`)).json()) as {
            leases: Array<{actor: string}>;
        };
        assert.deepEqual(defCollabAfter.leases.map(l => l.actor), ["default-agent"]);

        // Verify "acme" workspace CRDT doc, sheet, and collab survived restart with isolation intact
        const acmeDoc = await callMcp<{slice: {nodes: unknown[]}}>(srv2.url, "/api/w/acme/mcp", 12, "unit_read_slice", {
            unitId: "doc-acme-secret",
        });
        const acmeDocText = JSON.stringify(acmeDoc);
        assert.ok(acmeDocText.includes("Acme Confidential Roadmap"));
        assert.ok(acmeDocText.includes("Isolated tenant CRDT content"));

        const acmeSheet = await callMcp<{entries: Array<{row: number; column: number; cell: {value?: unknown}}>}>(
            srv2.url,
            "/api/w/acme/mcp",
            13,
            "unit_read_slice",
            {unitId: "sheet-acme-q4"},
        );
        assert.equal(acmeSheet.entries.find(e => e.row === 0 && e.column === 0)?.cell.value, "Acme ARR");
        assert.equal(acmeSheet.entries.find(e => e.row === 0 && e.column === 1)?.cell.value, 550000);

        const acmeCollabAfter = (await (await fetch(`${srv2.url}/api/w/acme/collab/state`)).json()) as {
            leases: Array<{actor: string}>;
        };
        assert.deepEqual(acmeCollabAfter.leases.map(l => l.actor), ["acme-agent"]);

        // Verify tenant isolation still holds after restart
        const defUnitsAfter = (await (await fetch(`${srv2.url}/api/units`)).json()) as {docs: string[]; sheets: string[]};
        assert.deepEqual(defUnitsAfter.docs, ["doc-default-plan"]);
        assert.deepEqual(defUnitsAfter.sheets, ["sheet-default-rev"]);

        const acmeUnitsAfter = (await (await fetch(`${srv2.url}/api/w/acme/units`)).json()) as {docs: string[]; sheets: string[]};
        assert.deepEqual(acmeUnitsAfter.docs, ["doc-acme-secret"]);
        assert.deepEqual(acmeUnitsAfter.sheets, ["sheet-acme-q4"]);
    } finally {
        await srv2.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});

test("mergeWorktree clears deleted sheet cells and preserves disjoint live edits", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-wt-sheet-"));
    const srv = await startOfficeServer({port: 0, dataDir});

    const callMcp = async <T = unknown>(id: number, name: string, args: Record<string, unknown>): Promise<T> => {
        const res = await fetch(`${srv.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({jsonrpc: "2.0", id, method: "tools/call", params: {name, arguments: args}}),
        });
        assert.equal(res.status, 200);
        const json = (await res.json()) as {
            result: {isError?: boolean; structuredContent?: T; content?: Array<{text?: string}>};
        };
        assert.ok(!json.result.isError, `MCP tool ${name} failed: ${json.result.content?.[0]?.text ?? ""}`);
        return json.result.structuredContent as T;
    };

    try {
        // 1. Seed live sheet with three cells
        const seedSheet = new StructuralSheet({
            actor: "seed-user",
            sheetId: "sheet-wt-del",
            rows: 1000,
            columns: 52,
            schema: OFFICE_SHEET_SCHEMA,
        });
        const seedRes = await fetch(`${srv.url}/api/sheets/sheet-wt-del/ops`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({
                ops: [
                    ...seedSheet.setCell(0, 0, {value: "Keep"}),
                    ...seedSheet.setCell(0, 1, {value: "DeleteMe"}),
                    ...seedSheet.setCell(0, 2, {value: "LiveOld"}),
                ],
            }),
        });
        assert.equal(seedRes.status, 200);

        // 2. Branch a Worktree
        const wt = await callMcp<{worktreeId: string; reviewUrl?: string}>(1, "worktree_create", {
            title: "Delete B1 in worktree",
            author: "agent-wt",
        });
        assert.ok(wt.worktreeId);
        assert.equal(wt.reviewUrl, `/?worktree=${encodeURIComponent(wt.worktreeId)}`);

        const listedWt = await callMcp<{worktrees: Array<{worktreeId: string; reviewUrl?: string}>}>(
            10,
            "worktree_list",
            {},
        );
        assert.equal(listedWt.worktrees[0]?.reviewUrl, wt.reviewUrl);

        // 3. Concurrently edit disjoint cell C1 on the live sheet
        await callMcp(2, "sheet_set_range", {
            unitId: "sheet-wt-del",
            cells: {C1: "LiveNew"},
        });

        // 4. Delete B1 inside the Worktree
        await callMcp(3, "sheet_set_range", {
            unitId: "sheet-wt-del",
            worktreeId: wt.worktreeId,
            cells: {B1: null},
        });

        // 5. Merge Worktree into live store
        const merged = await callMcp<{mergedUnits: string[]}>(4, "worktree_merge", {
            worktreeId: wt.worktreeId,
        });
        assert.deepEqual(merged.mergedUnits, ["sheet-wt-del"]);

        // 6. Verify: A1 preserved, B1 cleared, disjoint live C1 edit preserved
        const room = srv.sheets.getOrCreate("sheet-wt-del");
        assert.equal(room.sheet.getCell(0, 0).value, "Keep");
        assert.equal(room.sheet.getCell(0, 1).value ?? null, null);
        assert.equal(room.sheet.getCell(0, 1).formula ?? "", "");
        assert.equal(room.sheet.getCell(0, 2).value, "LiveNew");
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});

test("ServerAuthGuard blocks viewer rollback/write bypasses and allows aligned read-only MCP calls", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-auth-ro-"));
    const srv = await startOfficeServer({
        port: 0,
        dataDir,
        apiKey: "admin-key",
        agentTokens: [{token: "viewer-key", actor: "auditor", role: "viewer"}],
    });

    const postMcp = (token: string, id: number, name: string, args: Record<string, unknown>) =>
        fetch(`${srv.url}/api/mcp`, {
            method: "POST",
            headers: {"content-type": "application/json", authorization: `Bearer ${token}`},
            body: JSON.stringify({jsonrpc: "2.0", id, method: "tools/call", params: {name, arguments: args}}),
        });

    try {
        // Viewer: read-only collab_audit_log allowed, rollbackEditId write blocked (403)
        assert.equal((await postMcp("viewer-key", 1, "collab_audit_log", {})).status, 200);
        assert.equal((await postMcp("viewer-key", 2, "collab_audit_log", {rollbackEditId: "edit-123"})).status, 403);

        // Viewer: office_invoke wrapping collab_audit_log rollback blocked (403)
        assert.equal(
            (
                await postMcp("viewer-key", 3, "office_invoke", {
                    tool: "collab_audit_log",
                    arguments: {rollbackEditId: "edit-123"},
                })
            ).status,
            403,
        );

        // Viewer: office_batch with only read-only steps allowed (200), mixed write step blocked (403)
        assert.equal(
            (
                await postMcp("viewer-key", 4, "office_batch", {
                    steps: [
                        {tool: "workspace_list", arguments: {}},
                        {tool: "collab_audit_log", arguments: {}},
                    ],
                })
            ).status,
            200,
        );
        assert.equal(
            (
                await postMcp("viewer-key", 5, "office_batch", {
                    steps: [
                        {tool: "workspace_list", arguments: {}},
                        {tool: "collab_audit_log", arguments: {rollbackEditId: "edit-123"}},
                    ],
                })
            ).status,
            403,
        );

        // Viewer: aligned read-only tools (db_get, notebook_get, office_sync_bindings dryRun) allowed
        assert.equal((await postMcp("viewer-key", 6, "db_get", {unitId: "db-check"})).status, 200);
        assert.equal((await postMcp("viewer-key", 7, "notebook_get", {unitId: "nb-check"})).status, 200);
        assert.equal((await postMcp("viewer-key", 8, "office_sync_bindings", {dryRun: true})).status, 200);
        assert.equal((await postMcp("viewer-key", 9, "office_sync_bindings", {dryRun: false})).status, 403);

        // Viewer: spec_clarify read allowed, answer mutation blocked (403)
        assert.equal((await postMcp("viewer-key", 10, "spec_clarify", {unitId: "spec-check"})).status, 200);
        assert.equal(
            (await postMcp("viewer-key", 11, "spec_clarify", {unitId: "spec-check", questionId: "q1", answer: "400ms"})).status,
            403,
        );
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});

test("POST /api/w/:wsId/import-snapshot claims guest snapshots with rename, idempotency, and RBAC enforcement", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-import-snap-"));
    const srv = await startOfficeServer({
        port: 0,
        storage: "sqlite",
        dataDir,
        apiKey: "admin-key",
        agentTokens: [{token: "viewer-key", actor: "auditor", role: "viewer"}],
    });

    const adminHeaders = {"content-type": "application/json", authorization: "Bearer admin-key"};
    const viewerHeaders = {"content-type": "application/json", authorization: "Bearer viewer-key"};

    try {
        // Create tenant workspace "personal-1"
        const createWs = await fetch(`${srv.url}/api/workspaces`, {
            method: "POST",
            headers: adminHeaders,
            body: JSON.stringify({id: "personal-1", name: "Alice Personal", tier: "personal"}),
        });
        assert.equal(createWs.status, 201);

        // Seed an existing doc with id "doc-main" to test rename conflict handling
        const seedDoc = await fetch(`${srv.url}/api/w/personal-1/mcp`, {
            method: "POST",
            headers: adminHeaders,
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 1,
                method: "tools/call",
                params: {
                    name: "wiki_create_page",
                    arguments: {unitId: "doc-main", title: "Existing Cloud Doc", body: "Already in cloud"},
                },
            }),
        });
        assert.equal(seedDoc.status, 200);

        const guestSnapshot = {
            version: 2,
            units: [
                {
                    id: "doc-main",
                    kind: "doc",
                    title: "Guest Draft",
                    children: [{type: "paragraph", runs: [{text: "Migrated from Guest IndexedDB", marks: {}}]}],
                },
                {
                    id: "sheet-guest",
                    kind: "sheet",
                    title: "Guest Budget",
                    cells: [
                        {row: 0, col: 0, cell: {value: "Item", bold: true}},
                        {row: 0, col: 1, cell: {value: 99000}},
                    ],
                },
            ],
        };

        // Viewer cannot import snapshot (403)
        const viewerRes = await fetch(`${srv.url}/api/w/personal-1/import-snapshot`, {
            method: "POST",
            headers: viewerHeaders,
            body: JSON.stringify({idempotencyKey: "claim-1", snapshot: guestSnapshot}),
        });
        assert.equal(viewerRes.status, 403);

        // First import succeeds: doc-main renamed to doc-main-2, sheet-guest imported as-is
        const importRes1 = await fetch(`${srv.url}/api/w/personal-1/import-snapshot`, {
            method: "POST",
            headers: adminHeaders,
            body: JSON.stringify({
                idempotencyKey: "claim-1",
                conflictStrategy: "rename",
                snapshot: guestSnapshot,
            }),
        });
        assert.equal(importRes1.status, 200);
        const body1 = (await importRes1.json()) as {
            ok: boolean;
            workspaceId: string;
            deduplicated: boolean;
            importedCount: number;
            importedUnits: Array<{oldId: string; newId: string; status: string}>;
        };
        assert.equal(body1.ok, true);
        assert.equal(body1.workspaceId, "personal-1");
        assert.equal(body1.deduplicated, false);
        assert.equal(body1.importedCount, 2);
        assert.deepEqual(
            body1.importedUnits.map(u => ({oldId: u.oldId, newId: u.newId, status: u.status})),
            [
                {oldId: "doc-main", newId: "doc-main-2", status: "renamed"},
                {oldId: "sheet-guest", newId: "sheet-guest", status: "imported"},
            ],
        );

        // Retry with same idempotencyKey returns cached result without creating doc-main-3
        const importRes2 = await fetch(`${srv.url}/api/w/personal-1/import-snapshot`, {
            method: "POST",
            headers: adminHeaders,
            body: JSON.stringify({
                idempotencyKey: "claim-1",
                conflictStrategy: "rename",
                snapshot: guestSnapshot,
            }),
        });
        assert.equal(importRes2.status, 200);
        const body2 = (await importRes2.json()) as {deduplicated: boolean; importedUnits: Array<{newId: string}>};
        assert.equal(body2.deduplicated, true);
        assert.deepEqual(body2.importedUnits.map(u => u.newId), ["doc-main-2", "sheet-guest"]);

        // Verify units exist and contents persisted in personal-1
        const unitsRes = await fetch(`${srv.url}/api/w/personal-1/units`, {headers: adminHeaders});
        const unitsJson = (await unitsRes.json()) as {docs: string[]; sheets: string[]};
        assert.ok(unitsJson.docs.includes("doc-main"));
        assert.ok(unitsJson.docs.includes("doc-main-2"));
        assert.ok(!unitsJson.docs.includes("doc-main-3"));
        assert.ok(unitsJson.sheets.includes("sheet-guest"));

        const readDoc = await fetch(`${srv.url}/api/w/personal-1/mcp`, {
            method: "POST",
            headers: adminHeaders,
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 2,
                method: "tools/call",
                params: {name: "unit_read_slice", arguments: {unitId: "doc-main-2"}},
            }),
        });
        const readDocText = await readDoc.text();
        assert.ok(readDocText.includes("Migrated from Guest IndexedDB"));

        const readSheet = await fetch(`${srv.url}/api/w/personal-1/mcp`, {
            method: "POST",
            headers: adminHeaders,
            body: JSON.stringify({
                jsonrpc: "2.0",
                id: 3,
                method: "tools/call",
                params: {name: "unit_read_slice", arguments: {unitId: "sheet-guest"}},
            }),
        });
        const readSheetText = await readSheet.text();
        assert.ok(readSheetText.includes("99000"));
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});
