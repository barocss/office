import test from "node:test";
import assert from "node:assert/strict";
import {execFileSync} from "node:child_process";
import {dirname, resolve} from "node:path";
import {fileURLToPath} from "node:url";
import {Workspace} from "@barocss/office-core";
import {createOffice} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

test("Progressive Disclosure MCP: compact 5-tool mode (~85%+ smaller), Korean/English discovery, office_invoke & domain toolsets", async () => {
    const ws = new Workspace({actor: "agent"});
    ws.createUnit({id: "sheet-rev", kind: "sheet", title: "Q4 Revenue"});
    ws.createUnit({id: "doc-plan", kind: "doc", title: "Q4 Plan"});

    // Register a custom plugin tool so we verify plugin discovery + invocation too
    createOffice(ws).use({
        name: "acme-audit",
        version: "1.0.0",
        tools: [
            {
                name: "acme_margin_check",
                description: "Verify Q4 profit margin threshold for a sheet cell",
                inputSchema: {
                    type: "object",
                    required: ["threshold"],
                    properties: {threshold: {type: "number"}},
                },
                execute: args => ({ok: true, threshold: Number(args.threshold ?? 30)}),
            },
        ],
    });

    const compactMcp = new OfficeStdioMcpHandler({workspace: ws, toolset: "compact"});
    const fullMcp = new OfficeStdioMcpHandler({workspace: ws, toolset: "full"});

    // 1. Compact mode exposes exactly 5 core/meta tools with huge schema byte reduction
    const compactList = await compactMcp.handle({jsonrpc: "2.0", id: 1, method: "tools/list"});
    const fullList = await fullMcp.handle({jsonrpc: "2.0", id: 2, method: "tools/list"});
    const compactTools = (compactList?.result as {tools: Array<{name: string}>}).tools;
    const fullTools = (fullList?.result as {tools: Array<{name: string}>}).tools;

    assert.equal(compactTools.length, 5);
    assert.deepEqual(
        compactTools.map(t => t.name),
        ["office_discover_tools", "office_invoke", "office_batch", "workspace_list", "office_context_pack"],
    );
    assert.ok(fullTools.length >= 45, `Expected full mode >= 45 tools, got ${fullTools.length}`);

    const compactBytes = JSON.stringify(compactTools).length;
    const fullBytes = JSON.stringify(fullTools).length;
    assert.ok(compactBytes < fullBytes * 0.25, `Expected >=75% schema reduction, got ${compactBytes} vs ${fullBytes}`);

    // 2. Discover tools by English query, Korean synonym, category, and custom plugin
    const leaseSearch = await compactMcp.handle({
        jsonrpc: "2.0",
        id: 3,
        method: "tools/call",
        params: {name: "office_discover_tools", arguments: {query: "잠금"}},
    });
    const leasePayload = (leaseSearch?.result as {structuredContent: {tools: Array<{name: string; inputSchema?: unknown}>}}).structuredContent;
    assert.ok(leasePayload.tools.some(t => t.name === "collab_claim_lease"));
    assert.ok(leasePayload.tools[0].inputSchema, "Expected JSON inputSchema included by default");

    const formSearch = await compactMcp.handle({
        jsonrpc: "2.0",
        id: 4,
        method: "tools/call",
        params: {name: "office_discover_tools", arguments: {category: "forms", includeSchema: false}},
    });
    const formPayload = (formSearch?.result as {structuredContent: {matchedCount: number; tools: Array<{name: string; inputSchema?: unknown}>}})
        .structuredContent;
    assert.equal(formPayload.matchedCount, 3);
    assert.equal(formPayload.tools[0].inputSchema, undefined);

    const pluginSearch = await compactMcp.handle({
        jsonrpc: "2.0",
        id: 5,
        method: "tools/call",
        params: {name: "office_discover_tools", arguments: {query: "margin"}},
    });
    const pluginPayload = (pluginSearch?.result as {structuredContent: {tools: Array<{name: string}>}}).structuredContent;
    assert.ok(pluginPayload.tools.some(t => t.name === "acme_margin_check"));

    // 3. Execute discovered built-in & plugin tools via office_invoke in compact mode
    const setRes = await compactMcp.handle({
        jsonrpc: "2.0",
        id: 6,
        method: "tools/call",
        params: {
            name: "office_invoke",
            arguments: {
                tool: "sheet_set_range",
                arguments: {unitId: "sheet-rev", cells: {A1: "Docs", B1: 52_000_000}},
            },
        },
    });
    assert.equal((setRes?.result as {isError?: boolean}).isError, undefined);
    assert.equal(createOffice(ws).sheet("sheet-rev").evaluateCell("B1"), 52_000_000);

    const pluginRes = await compactMcp.handle({
        jsonrpc: "2.0",
        id: 7,
        method: "tools/call",
        params: {
            name: "office_invoke",
            arguments: {tool: "acme_margin_check", arguments: {threshold: 35}},
        },
    });
    assert.deepEqual((pluginRes?.result as {structuredContent: unknown}).structuredContent, {ok: true, threshold: 35});

    // Reject recursive office_invoke
    const badRes = await compactMcp.handle({
        jsonrpc: "2.0",
        id: 8,
        method: "tools/call",
        params: {name: "office_invoke", arguments: {tool: "office_invoke", arguments: {}}},
    });
    assert.equal((badRes?.result as {isError?: boolean}).isError, true);

    // 4. Domain-scoped toolset ("sheets,collab") exposes only selected categories + core meta tools
    const scopedMcp = new OfficeStdioMcpHandler({workspace: ws, toolset: "sheets,collab"});
    const scopedList = await scopedMcp.handle({jsonrpc: "2.0", id: 9, method: "tools/list"});
    const scopedNames = (scopedList?.result as {tools: Array<{name: string}>}).tools.map(t => t.name);
    assert.ok(scopedNames.includes("office_discover_tools"));
    assert.ok(scopedNames.includes("office_invoke"));
    assert.ok(scopedNames.includes("sheet_set_range"));
    assert.ok(scopedNames.includes("collab_claim_lease"));
    assert.ok(!scopedNames.includes("board_add_sticky"), "Unselected board domain should be excluded");
    assert.ok(!scopedNames.includes("slide_add_chart"), "Unselected slide domain should be excluded");

    // 5. CLI `setup --client claude --toolset sheets,collab` writes explicit toolset flag
    const cliPath = resolve(dirname(fileURLToPath(import.meta.url)), "../dist/cli.js");
    const setupOut = JSON.parse(
        execFileSync(process.execPath, [cliPath, "setup", "--client", "claude", "--toolset", "sheets,collab"], {
            encoding: "utf8",
        }),
    );
    assert.equal(setupOut.toolset, "sheets,collab");
    assert.ok(JSON.stringify(setupOut.config).includes("--toolset"));
    assert.ok(JSON.stringify(setupOut.config).includes("sheets,collab"));
});
