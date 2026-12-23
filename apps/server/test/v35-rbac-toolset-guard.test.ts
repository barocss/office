import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import {startOfficeServer} from "../src/server.ts";

test("Track Z-6: HTTP /api/mcp enforces domain-scoped agent toolsets across tools/call, office_invoke, office_batch, and discovery + strict viewer dryRun", async () => {
    const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), "office-track-z-rbac-"));
    const srv = await startOfficeServer({
        port: 0,
        dataDir,
        apiKey: "admin-root-key",
        agentTokens: [
            {token: "fin-scoped-tok", actor: "finance-bot", role: "editor", toolset: "sheets,collab"},
            {token: "compact-ed-tok", actor: "general-bot", role: "editor", toolset: "compact"},
            {token: "viewer-strict-tok", actor: "auditor-bot", role: "viewer", toolset: "full"},
        ],
    });

    const callMcp = async (token: string, id: number, name: string, args: unknown) => {
        const res = await fetch(`${srv.url}/api/mcp`, {
            method: "POST",
            headers: {
                "content-type": "application/json",
                authorization: `Bearer ${token}`,
            },
            body: JSON.stringify({
                jsonrpc: "2.0",
                id,
                method: "tools/call",
                params: {name, arguments: args},
            }),
        });
        const json = (await res.json()) as {
            result?: {isError?: boolean; structuredContent?: unknown; content?: Array<{text: string}>};
            error?: {code: number; message: string};
        };
        return {status: res.status, json};
    };

    try {
        // Seed a doc and sheet with compact editor token (compact allows full catalog via office_invoke)
        const createDoc = await callMcp("compact-ed-tok", 1, "office_invoke", {
            tool: "unit_create",
            arguments: {id: "doc-exec", kind: "doc", title: "Exec Summary"},
        });
        assert.equal(createDoc.status, 200);
        assert.equal(createDoc.json.error, undefined);

        // 1. Domain-scoped token ("sheets,collab") can execute sheet_set_range and collab_claim_lease
        const finWriteSheet = await callMcp("fin-scoped-tok", 2, "sheet_set_range", {
            unitId: "sheet-budget",
            cells: {A1: "ARR", B1: 1200},
        });
        assert.equal(finWriteSheet.status, 200);
        assert.equal(finWriteSheet.json.error, undefined);

        const finInvokeSheet = await callMcp("fin-scoped-tok", 3, "office_invoke", {
            tool: "sheet_read_range",
            arguments: {unitId: "sheet-budget"},
        });
        assert.equal(finInvokeSheet.status, 200);
        assert.equal(finInvokeSheet.json.error, undefined);

        // 2. Domain-scoped discovery only returns tools permitted by "sheets,collab"
        const finDiscover = await callMcp("fin-scoped-tok", 4, "office_discover_tools", {
            limit: 60,
            includeSchema: false,
        });
        assert.equal(finDiscover.status, 200);
        const discoveredTools = (
            finDiscover.json.result?.structuredContent as {tools: Array<{name: string; category: string}>}
        ).tools;
        assert.ok(discoveredTools.length > 0);
        for (const t of discoveredTools) {
            assert.ok(
                t.category === "sheets" || t.category === "collab" || t.name === "workspace_list" || t.name === "office_batch",
                `Unexpected out-of-scope tool discovered: ${t.name} (${t.category})`,
            );
        }

        // 3. Domain-scoped token BLOCKED from direct out-of-scope tools/call
        const finDirectDoc = await callMcp("fin-scoped-tok", 5, "doc_replace_text", {
            unitId: "doc-exec",
            find: "Exec",
            replace: "Hacked",
        });
        assert.equal(finDirectDoc.json.error?.code, -32003);
        assert.match(finDirectDoc.json.error?.message ?? "", /POLICY_TOOLSET_FORBIDDEN/);

        // 4. Domain-scoped token BLOCKED from office_invoke bypass
        const finInvokeBoard = await callMcp("fin-scoped-tok", 6, "office_invoke", {
            tool: "board_add_sticky",
            arguments: {unitId: "board-1", text: "Bypass"},
        });
        assert.equal(finInvokeBoard.json.error?.code, -32003);
        assert.match(finInvokeBoard.json.error?.message ?? "", /POLICY_TOOLSET_FORBIDDEN/);

        // 5. Domain-scoped token BLOCKED from office_batch bypass
        const finBatchBypass = await callMcp("fin-scoped-tok", 7, "office_batch", {
            steps: [
                {tool: "sheet_read_range", arguments: {unitId: "sheet-budget"}},
                {tool: "db_upsert_record", arguments: {unitId: "db-1", values: {Name: "Bypass"}}},
            ],
        });
        assert.equal(finBatchBypass.json.error?.code, -32003);
        assert.match(finBatchBypass.json.error?.message ?? "", /POLICY_TOOLSET_FORBIDDEN/);

        // 6. Strict viewer RBAC: dryRun: "false", dryRun: 1, and array arguments are rejected with 403
        const viewerStringFalse = await callMcp("viewer-strict-tok", 8, "office_sync_bindings", {
            dryRun: "false",
        });
        assert.equal(viewerStringFalse.status, 403);

        const viewerNumTruthy = await callMcp("viewer-strict-tok", 9, "office_sync_bindings", {
            dryRun: 1,
        });
        assert.equal(viewerNumTruthy.status, 403);

        const viewerMalformedInvoke = await callMcp("viewer-strict-tok", 10, "office_invoke", {
            tool: "collab_audit_log",
            arguments: ["not-an-object"],
        });
        assert.equal(viewerMalformedInvoke.status, 403);

        const viewerTrueDryRun = await callMcp("viewer-strict-tok", 11, "office_sync_bindings", {
            dryRun: true,
        });
        assert.equal(viewerTrueDryRun.status, 200);
        assert.equal(viewerTrueDryRun.json.error, undefined);
    } finally {
        await srv.close();
        fs.rmSync(dataDir, {recursive: true, force: true});
    }
});
