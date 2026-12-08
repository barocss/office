import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {computeMcpCatalogParity} from "@barocss/office-sdk";
import {LOCAL_MCP_TOOL_NAMES} from "@barocss/office-sdk/stdio";
import {HTTP_MCP_TOOL_NAMES} from "../src/mcp.ts";
import {startOfficeServer} from "../src/server.ts";

test("Stdio MCP and HTTP Server MCP maintain 100% semantic tool catalog parity (including automation_*)", () => {
    const parity = computeMcpCatalogParity(LOCAL_MCP_TOOL_NAMES, HTTP_MCP_TOOL_NAMES);
    assert.deepEqual(parity.missingInHttp, []);
    assert.equal(parity.inSync, true);
    assert.ok(HTTP_MCP_TOOL_NAMES.includes("automation_list"));
    assert.ok(HTTP_MCP_TOOL_NAMES.includes("automation_create"));
    assert.ok(HTTP_MCP_TOOL_NAMES.includes("automation_run"));
});

test("HTTP MCP executes automation_create -> automation_list -> automation_run and enforces viewer RBAC", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-mcp-auto-6-"));
    const srv = await startOfficeServer({
        dataDir: tmpDir,
        storage: "sqlite",
        authMode: "none",
        apiKey: "admin-secret",
        agentTokens: [
            {token: "viewer-tok", actor: "readonly-agent", role: "viewer"},
            {token: "editor-tok", actor: "builder-agent", role: "editor"},
        ],
        port: 0,
    });
    try {
        const callMcp = (token: string, tool: string, args: Record<string, unknown>) =>
            fetch(`${srv.url}/api/mcp`, {
                method: "POST",
                headers: {
                    "content-type": "application/json",
                    authorization: `Bearer ${token}`,
                },
                body: JSON.stringify({
                    jsonrpc: "2.0",
                    id: 1,
                    method: "tools/call",
                    params: {name: "office_invoke", arguments: {tool, arguments: args}},
                }),
            });

        // Viewer cannot create automations
        assert.equal(
            (
                await callMcp("viewer-tok", "automation_create", {
                    name: "Blocked",
                    trigger: {kind: "manual"},
                    actions: [],
                })
            ).status,
            403,
        );

        // Editor creates an automation rule that adds a comment and runs a dry-run webhook
        const createRes = await callMcp("editor-tok", "automation_create", {
            name: "Notify on Launch Lead",
            trigger: {
                kind: "form.submitted",
                conditions: [{field: "plan", op: "equals", value: "enterprise"}],
            },
            actions: [
                {
                    type: "collab.add_comment",
                    unitId: "doc-q4-plan",
                    author: "automation-bot",
                    body: "New enterprise lead: {{payload.company}}",
                },
                {
                    type: "webhook.post",
                    url: "https://hooks.example.com/leads",
                    dryRun: true,
                },
            ],
        });
        assert.equal(createRes.status, 200);
        const createdPayload = JSON.parse(
            ((await createRes.json()) as {result: {content: Array<{text: string}>}}).result.content[0]!.text,
        ) as {rule: {id: string; name: string}};
        assert.equal(createdPayload.rule.name, "Notify on Launch Lead");

        // Viewer CAN list automations (read-only)
        const listRes = await callMcp("viewer-tok", "automation_list", {});
        assert.equal(listRes.status, 200);
        const listPayload = JSON.parse(
            ((await listRes.json()) as {result: {content: Array<{text: string}>}}).result.content[0]!.text,
        ) as {rules: Array<{id: string}>};
        assert.equal(listPayload.rules.length, 1);

        // Editor executes automation via trigger event
        const runRes = await callMcp("editor-tok", "automation_run", {
            triggerKind: "form.submitted",
            payload: {plan: "enterprise", company: "Acme Corp"},
        });
        assert.equal(runRes.status, 200);
        const runPayload = JSON.parse(
            ((await runRes.json()) as {result: {content: Array<{text: string}>}}).result.content[0]!.text,
        ) as {logs: Array<{ok: boolean; actionResults: Array<{ok: boolean; detail: string}>}>};
        assert.equal(runPayload.logs.length, 1);
        assert.equal(runPayload.logs[0]!.ok, true);
        assert.equal(runPayload.logs[0]!.actionResults.length, 2);
    } finally {
        await srv.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});

test("Lazy unit-scoped snapshotServerWorkspace avoids O(N) full workspace clones on single-unit MCP calls", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-mcp-lazy-6-"));
    const srv = await startOfficeServer({
        dataDir: tmpDir,
        storage: "sqlite",
        authMode: "none",
        port: 0,
    });
    try {
        // Seed 20 unrelated docs and 5 unrelated sheets
        for (let i = 0; i < 20; i++) {
            srv.store.getOrCreate(`doc-noise-${i}`);
        }
        for (let i = 0; i < 5; i++) {
            const room = srv.sheets.getOrCreate(`sheet-noise-${i}`);
            room.sheet.setCell(0, 0, {value: `Noise ${i}`});
        }

        const before = srv.mcp.getSnapshotMetrics();
        const invoke = (tool: string, args: Record<string, unknown>) =>
            srv.mcp.handle({
                jsonrpc: "2.0",
                id: 1,
                method: "tools/call",
                params: {name: "office_invoke", arguments: {tool, arguments: args}},
            });

        // Perform 3 single-unit calls (diagram edit, diagram get, renderPreview)
        invoke("diagram_add_node", {unitId: "diag-target", label: "API Gateway", x: 40, y: 40, w: 180, h: 60});
        invoke("diagram_get", {unitId: "diag-target"});
        srv.mcp.renderPreview("diag-target");

        const after = srv.mcp.getSnapshotMetrics();
        // Zero full workspace snapshots triggered!
        assert.equal(after.fullSnapshots - before.fullSnapshots, 0);
        // All 3 calls used lazy unit-scoped snapshotting
        assert.equal(after.scopedSnapshots - before.scopedSnapshots, 3);
        // Only <= 1 unit cloned per call, skipping 25+ unrelated units each time (75+ total skipped!)
        assert.ok(after.unitsCloned - before.unitsCloned <= 3);
        assert.ok(after.unitsSkipped - before.unitsSkipped >= 70);
    } finally {
        await srv.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
