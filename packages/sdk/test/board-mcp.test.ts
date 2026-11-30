import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {createOffice} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

test("BoardFacade & 28-Tool Stdio MCP: sticky notes, mindmap branching, connectors, validation & plugins", async () => {
    const ws = new Workspace({actor: "board-tester"});
    ws.createUnit({id: "sheet-1", kind: "sheet", title: "Sheet 1"});
    ws.createUnit({id: "board-1", kind: "slide", title: "Board 1"});

    // 1. BoardFacade direct API
    const office = createOffice(ws);
    const root = office.board("board-1").addMindmapNode({label: "Root Strategy", x: 100, y: 200});
    const child = office.board("board-1").addMindmapNode({label: "Growth Branch", parentId: root.id});
    const note = office.board("board-1").addStickyNote({label: "Key Metric Idea", x: 100, y: 380});
    office.board("board-1").connectNodes(root.id, note.id);

    assert.ok(child.connectorPath, "Expected automatic connector when parentId is provided");
    const cards = office.board("board-1").listCards();
    assert.equal(cards.length, 3);

    // 2. Stdio MCP tools/list & new tools #24-#28
    const mcp = new OfficeStdioMcpHandler({workspace: ws});
    const listRes = await mcp.handle({jsonrpc: "2.0", id: 1, method: "tools/list"});
    const tools = (listRes?.result as {tools: Array<{name: string}>}).tools;
    assert.ok(tools.length >= 28, `Expected at least 28 MCP tools, got ${tools.length}`);
    for (const expected of [
        "sheet_set_validation",
        "board_add_sticky",
        "board_add_mindmap_node",
        "board_connect",
        "office_list_plugins",
    ]) {
        assert.ok(tools.some(t => t.name === expected), `Missing MCP tool ${expected}`);
    }

    const valRes = await mcp.handle({
        jsonrpc: "2.0",
        id: 2,
        method: "tools/call",
        params: {
            name: "sheet_set_validation",
            arguments: {unitId: "sheet-1", range: "B2:B4", type: "list", options: ["완료", "진행 중"]},
        },
    });
    assert.equal(valRes?.error, undefined);

    const stickyRes = await mcp.handle({
        jsonrpc: "2.0",
        id: 3,
        method: "tools/call",
        params: {
            name: "board_add_sticky",
            arguments: {unitId: "board-1", label: "MCP Sticky Note", x: 500, y: 120},
        },
    });
    assert.equal(stickyRes?.error, undefined);
    assert.equal(office.board("board-1").listCards().length, 4);

    const pluginRes = await mcp.handle({
        jsonrpc: "2.0",
        id: 4,
        method: "tools/call",
        params: {name: "office_list_plugins", arguments: {}},
    });
    assert.equal(pluginRes?.error, undefined);
});
