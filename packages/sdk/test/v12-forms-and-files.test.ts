import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {createOffice} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

test("v1.2.0: Forms app (FormFacade -> Sheet auto-append -> Docs live binding sync) + 36 MCP tools + Workspace file ops", async () => {
    const ws = new Workspace({actor: "v12-tester"});
    ws.createUnit({id: "doc-summary", kind: "doc", title: "CSAT Summary"});

    const office = createOffice(ws);
    const form = office.form("form-csat");
    form.setSpec({
        title: "Customer Feedback",
        targetSheetId: "sheet-csat",
        fields: [
            {id: "company", label: "Company", type: "text", required: true},
            {id: "category", label: "Category", type: "select", required: true, options: ["Product", "Sales"]},
            {id: "rating", label: "Rating", type: "rating", required: true},
        ],
    });
    form.ensureTargetSheet();

    // Required field validation
    assert.throws(() => form.submitResponse({company: "Acme"}), /필수 입력/);

    // Submit two responses -> rows 1 & 2 in sheet-csat
    const r1 = form.submitResponse({company: "Acme", category: "Product", rating: 5}, {timestamp: "2026-12-01 10:00"});
    const r2 = form.submitResponse({company: "Orbit", category: "Sales", rating: 3}, {timestamp: "2026-12-01 11:00"});
    assert.equal(r1.rowIndex, 1);
    assert.equal(r2.rowIndex, 2);

    // Add formula cell in target sheet and bind into Docs
    const sheet = office.sheet("sheet-csat");
    sheet.setCell("E1", "Avg Rating", {bold: true});
    sheet.setCell("E2", "=AVERAGE(D2:D3)");
    assert.equal(sheet.evaluateCell("E2"), 4);

    office.doc("doc-summary").appendSection({
        heading: "Live CSAT",
        body: "Current average rating: {{sheet-csat!E2}}",
    });
    office.syncBindings();
    assert.ok(office.doc("doc-summary").readText().includes("4"));

    // Submit 3rd response via FormFacade -> updates sheet row 3 & summary
    form.submitResponse({company: "Nova", category: "Product", rating: 4}, {timestamp: "2026-12-01 12:00"});
    const summary = form.getSummary();
    assert.equal(summary.totalResponses, 3);
    const ratingStat = summary.fieldStats.find(s => s.fieldId === "rating");
    assert.equal(ratingStat?.average, 4);
    const catStat = summary.fieldStats.find(s => s.fieldId === "category");
    assert.equal(catStat?.optionCounts?.Product, 2);
    assert.equal(catStat?.optionCounts?.Sales, 1);

    // MCP 36 tools including form_get, form_configure, form_submit_response
    const mcp = new OfficeStdioMcpHandler({workspace: ws});
    const listRes = await mcp.handle({jsonrpc: "2.0", id: 1, method: "tools/list"});
    const tools = (listRes?.result as {tools: Array<{name: string}>}).tools;
    assert.ok(tools.length >= 36, `Expected >= 36 MCP tools, got ${tools.length}`);
    assert.ok(tools.some(t => t.name === "form_get"));
    assert.ok(tools.some(t => t.name === "form_configure"));
    assert.ok(tools.some(t => t.name === "form_submit_response"));

    const mcpSubmit = await mcp.handle({
        jsonrpc: "2.0",
        id: 2,
        method: "tools/call",
        params: {
            name: "form_submit_response",
            arguments: {
                unitId: "form-csat",
                answers: {company: "Claude Co", category: "Product", rating: 5},
            },
        },
    });
    const structured = (mcpSubmit?.result as {structuredContent: {rowIndex: number}}).structuredContent;
    assert.equal(structured.rowIndex, 4);
    assert.equal(form.listResponses().length, 4);

    // Workspace file operations: renameUnit & deleteUnit
    ws.renameUnit("form-csat", "Q4 Customer CSAT");
    assert.equal(ws.getUnitMeta("form-csat")?.title, "Q4 Customer CSAT");
    ws.deleteUnit("doc-summary");
    assert.equal(ws.getUnitMeta("doc-summary"), null);
});
