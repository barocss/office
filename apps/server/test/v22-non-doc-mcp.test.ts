import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import {startOfficeServer} from "../src/server.ts";

interface McpRpcResponse<T = unknown> {
    jsonrpc: string;
    id: number | string | null;
    result?: {
        isError?: boolean;
        structuredContent?: T;
        contents?: Array<{uri: string; mimeType: string; text: string}>;
    };
    error?: {code: number; message: string};
}

async function postMcp<T = unknown>(
    baseUrl: string,
    mcpPath: string,
    id: number,
    method: string,
    params: Record<string, unknown>,
): Promise<McpRpcResponse<T>> {
    const res = await fetch(`${baseUrl}${mcpPath}`, {
        method: "POST",
        headers: {"content-type": "application/json"},
        body: JSON.stringify({jsonrpc: "2.0", id, method, params}),
    });
    assert.equal(res.status, 200);
    return (await res.json()) as McpRpcResponse<T>;
}

test("v2.2 HTTP Server MCP: end-to-end CRUD, resources/read & Company Worktree policy for non-doc domains", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "doc-office-v22-nondoc-"));
    const srv = await startOfficeServer({port: 0, storage: "sqlite", dataDir: tmpDir});

    try {
        // 1. Create a personal workspace for direct writes across new domains
        const createPersonal = await fetch(`${srv.url}/api/workspaces`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({id: "ws-nondoc", name: "Non-Doc Lab", tier: "personal"}),
        });
        assert.equal(createPersonal.status, 201);

        const mcpPath = "/api/w/ws-nondoc/mcp";
        let reqId = 1;

        // Design domain over HTTP MCP
        const addFrame = await postMcp(srv.url, mcpPath, reqId++, "tools/call", {
            name: "design_add_frame",
            arguments: {unitId: "design-web", id: "f-1", name: "Landing Hero", width: 1280, height: 720},
        });
        assert.equal(addFrame.error, undefined);
        assert.equal(addFrame.result?.isError, undefined, `addFrame failed: ${JSON.stringify(addFrame.result)}`);

        const addLayer = await postMcp(srv.url, mcpPath, reqId++, "tools/call", {
            name: "design_add_layer",
            arguments: {unitId: "design-web", frameId: "f-1", kind: "button", name: "CTA", text: "Get Started"},
        });
        assert.equal(addLayer.error, undefined);

        const designGet = await postMcp<{spec: {frames: unknown[]; layers: unknown[]}}>(
            srv.url,
            mcpPath,
            reqId++,
            "tools/call",
            {name: "design_get", arguments: {unitId: "design-web"}},
        );
        assert.equal(designGet.result?.structuredContent?.spec.frames.length, 1);
        assert.equal(designGet.result?.structuredContent?.spec.layers.length, 1);

        // Issue Tracker domain over HTTP MCP
        const issueUpsert = await postMcp(srv.url, mcpPath, reqId++, "tools/call", {
            name: "issue_upsert",
            arguments: {unitId: "issue-sprint", id: "i-1", title: "Verify HTTP MCP", status: "todo", priority: "high"},
        });
        assert.equal(issueUpsert.error, undefined);

        const issueMove = await postMcp(srv.url, mcpPath, reqId++, "tools/call", {
            name: "issue_move_status",
            arguments: {unitId: "issue-sprint", issueId: "i-1", status: "done"},
        });
        assert.equal(issueMove.error, undefined);

        const issueGet = await postMcp<{spec: {issues: Array<{id: string; status: string}>}}>(
            srv.url,
            mcpPath,
            reqId++,
            "tools/call",
            {name: "issue_get", arguments: {unitId: "issue-sprint"}},
        );
        assert.equal(issueGet.result?.structuredContent?.spec.issues[0]?.status, "done");

        // Schedule domain over HTTP MCP
        const schUpsert = await postMcp(srv.url, mcpPath, reqId++, "tools/call", {
            name: "schedule_upsert_item",
            arguments: {unitId: "schedule-q4", id: "s-1", title: "Release v2.2", kind: "milestone", startDate: "2026-12-20"},
        });
        assert.equal(schUpsert.error, undefined);

        const schGet = await postMcp<{ics: string; spec: {items: unknown[]}}>(
            srv.url,
            mcpPath,
            reqId++,
            "tools/call",
            {name: "schedule_get", arguments: {unitId: "schedule-q4"}},
        );
        assert.equal(schGet.result?.structuredContent?.spec.items.length, 1);
        assert.ok(schGet.result?.structuredContent?.ics.includes("SUMMARY:Release v2.2"));

        // Verify resources/read on HTTP MCP returns structured JSON for design/issue/schedule
        for (const unitId of ["design-web", "issue-sprint", "schedule-q4"]) {
            const res = await postMcp(srv.url, mcpPath, reqId++, "resources/read", {
                uri: `office://unit/${unitId}`,
            });
            assert.equal(res.error, undefined);
            assert.ok((res.result?.contents?.[0]?.text.length ?? 0) > 10);
        }

        // 2. Company workspace policy: direct non-doc writes MUST be blocked, Worktree writes MUST succeed
        const createCompany = await fetch(`${srv.url}/api/workspaces`, {
            method: "POST",
            headers: {"content-type": "application/json"},
            body: JSON.stringify({id: "corp-nondoc", name: "Corp Non-Doc", tier: "company"}),
        });
        assert.equal(createCompany.status, 201);

        const corpMcp = "/api/w/corp-nondoc/mcp";
        const blocked = await postMcp(srv.url, corpMcp, reqId++, "tools/call", {
            name: "issue_upsert",
            arguments: {unitId: "issue-corp", title: "Direct write should block"},
        });
        assert.equal(blocked.error?.code, -32004);
        assert.ok(blocked.error?.message.includes("POLICY_WORKTREE_REQUIRED"));

        const wt = await postMcp<{worktreeId: string}>(srv.url, corpMcp, reqId++, "tools/call", {
            name: "worktree_create",
            arguments: {title: "Add Corp Sprint Issue", author: "agent"},
        });
        const worktreeId = wt.result?.structuredContent?.worktreeId;
        assert.ok(worktreeId);

        const wtWrite = await postMcp(srv.url, corpMcp, reqId++, "tools/call", {
            name: "issue_upsert",
            arguments: {unitId: "issue-corp", worktreeId, title: "Worktree Issue", status: "todo"},
        });
        assert.equal(wtWrite.error, undefined);
        assert.equal(wtWrite.result?.isError, undefined);
    } finally {
        await srv.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
