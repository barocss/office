import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {createOffice} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

test("v0.6.0: BoardFacade.autoLayout() tidy tree, exportSvg() & board_auto_layout MCP tool (#29)", async () => {
    const ws = new Workspace({actor: "v06-tester"});
    ws.createUnit({id: "board-tree", kind: "slide", title: "Tidy Tree"});

    const office = createOffice(ws);
    const board = office.board("board-tree");
    const root = board.addMindmapNode({label: "Root", x: 500, y: 500});
    const c1 = board.addMindmapNode({label: "Branch A", parentId: root.id, x: 500, y: 500});
    const c2 = board.addMindmapNode({label: "Branch B", parentId: root.id, x: 500, y: 500});
    board.addMindmapNode({label: "Leaf A1", parentId: c1.id, x: 500, y: 500});
    board.addStickyNote({label: "Standalone Sticky", x: 500, y: 500});

    const moved = board.autoLayout();
    assert.ok(moved >= 4, `Expected cards to be repositioned cleanly, moved=${moved}`);

    const cards = board.listCards();
    const byLabel = new Map(cards.map(c => [c.label, c]));
    const r = byLabel.get("Root")!;
    const a = byLabel.get("Branch A")!;
    const b = byLabel.get("Branch B")!;
    const a1 = byLabel.get("Leaf A1")!;
    assert.ok(a.x > r.x + r.width, "Branch A must sit to the right of Root");
    assert.ok(a1.x > a.x + a.width, "Leaf A1 must sit to the right of Branch A");
    assert.ok(b.y >= a.y + a.height, "Branch B must sit cleanly below Branch A without overlap");

    const svg = board.exportSvg();
    assert.ok(svg.startsWith("<svg "));
    assert.ok(svg.includes("Root") && svg.includes("Leaf A1") && svg.includes("<path d="));

    // Verify MCP tool #29 (board_auto_layout)
    const mcp = new OfficeStdioMcpHandler({workspace: ws});
    const list = await mcp.handle({jsonrpc: "2.0", id: 1, method: "tools/list"});
    const tools = (list?.result as {tools: Array<{name: string}>}).tools;
    assert.ok(tools.length >= 29, `Expected >= 29 MCP tools, got ${tools.length}`);
    assert.ok(tools.some(t => t.name === "board_auto_layout"));

    const call = await mcp.handle({
        jsonrpc: "2.0",
        id: 2,
        method: "tools/call",
        params: {name: "board_auto_layout", arguments: {unitId: "board-tree"}},
    });
    assert.equal(call?.error, undefined);
});
