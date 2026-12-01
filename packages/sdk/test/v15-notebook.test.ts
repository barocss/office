import test from "node:test";
import assert from "node:assert/strict";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {NotebookFacade} from "../dist/index.js";
import type {NotebookChartOutput, NotebookTableOutput} from "../dist/index.js";

function seedSampleSheet(ws: Workspace): SheetUnit {
    const sheet = ws.createUnit({id: "sheet-q4-rev", kind: "sheet", title: "Q4 매출 지표"}) as SheetUnit;
    sheet.setCell(0, 0, {value: "제품군"});
    sheet.setCell(0, 1, {value: "카테고리"});
    sheet.setCell(0, 2, {value: "Q4 매출 (원)"});
    sheet.setCell(0, 3, {value: "목표 대비"});

    sheet.setCell(1, 0, {value: "Docs Word Engine"});
    sheet.setCell(1, 1, {value: "Core"});
    sheet.setCell(1, 2, {value: 48000000});
    sheet.setCell(1, 3, {value: "초과 달성"});

    sheet.setCell(2, 0, {value: "Sheets Canvas"});
    sheet.setCell(2, 1, {value: "Core"});
    sheet.setCell(2, 2, {value: "35,000,000"}); // numeric string coercion test
    sheet.setCell(2, 3, {value: "진행 중"});

    sheet.setCell(3, 0, {value: "Enterprise Sync"});
    sheet.setCell(3, 1, {value: "Enterprise"});
    sheet.setCell(3, 2, {formula: "=C2+14000000"}); // live formula -> 62,000,000
    sheet.setCell(3, 3, {value: "초과 달성"});

    sheet.setCell(4, 0, {value: "AI Copilot"});
    sheet.setCell(4, 1, {value: "Enterprise"});
    sheet.setCell(4, 2, {value: 25000000});
    sheet.setCell(4, 3, {value: "진행 중"});

    return sheet;
}

function seedSampleDatabase(ws: Workspace): DocUnit {
    const db = ws.createUnit({id: "db-deals", kind: "database", title: "CRM Deals"}) as DocUnit;
    const nodes = [
        {
            type: "db-header",
            attrs: {title: "CRM Deals", description: "Q4 Pipeline", icon: "database"},
            runs: [{text: "CRM Deals", marks: {}}],
        },
        {
            type: "db-column",
            attrs: {colId: "c-deal", name: "deal", colType: "text", optionsJson: "[]", width: 180, required: true},
        },
        {
            type: "db-column",
            attrs: {colId: "c-region", name: "region", colType: "select", optionsJson: '["APAC","EMEA","NA"]', width: 120, required: false},
        },
        {
            type: "db-column",
            attrs: {colId: "c-amount", name: "amount", colType: "number", optionsJson: "[]", width: 120, required: false},
        },
        {
            type: "db-column",
            attrs: {colId: "c-won", name: "won", colType: "checkbox", optionsJson: "[]", width: 90, required: false},
        },
        {
            type: "db-record",
            attrs: {
                recordId: "r-1",
                valuesJson: JSON.stringify({"c-deal": "Acme Enterprise", "c-region": "APAC", "c-amount": 120, "c-won": true}),
                createdAt: "2026-10-01",
                updatedAt: "2026-10-02",
                updatedBy: "sales",
            },
        },
        {
            type: "db-record",
            attrs: {
                recordId: "r-2",
                valuesJson: JSON.stringify({"c-deal": "K-Cloud Core", "c-region": "APAC", "c-amount": 80, "c-won": true}),
                createdAt: "2026-10-03",
                updatedAt: "2026-10-04",
                updatedBy: "sales",
            },
        },
        {
            type: "db-record",
            attrs: {
                recordId: "r-3",
                valuesJson: JSON.stringify({"c-deal": "Nordic Enterprise", "c-region": "EMEA", "c-amount": 150, "c-won": true}),
                createdAt: "2026-10-05",
                updatedAt: "2026-10-06",
                updatedBy: "sales",
            },
        },
        {
            type: "db-record",
            attrs: {
                recordId: "r-4",
                valuesJson: JSON.stringify({"c-deal": "Beta Starter", "c-region": "NA", "c-amount": 30, "c-won": false}),
                createdAt: "2026-10-07",
                updatedAt: "2026-10-08",
                updatedBy: "sales",
            },
        },
    ];
    const currentLen = db.readModel().children?.length ?? 0;
    db.client.edit([
        {op: "insert", at: [0], content: nodes},
        ...(currentLen > 0 ? [{op: "delete", at: [nodes.length], count: currentLen}] : []),
    ] as never);
    return db;
}

test("v1.5.0 NotebookFacade: Default Q4 notebook, CRUD, CRDT persistence, and live Sheet SQL", () => {
    const ws = new Workspace({actor: "analyst"});
    seedSampleSheet(ws);
    const nbUnit = ws.createUnit({id: "nb-q4", kind: "notebook", title: "Q4 분석 노트북"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    // Default Q4 notebook has 3 cells (Markdown, SQL, JS)
    const initial = nb.getSpec();
    assert.equal(initial.cells.length, 3);
    assert.equal(initial.cells[0].type, "markdown");
    assert.equal(initial.cells[1].type, "sql");
    assert.equal(initial.cells[2].type, "js");

    // Run default notebook end-to-end against live sheet-q4-rev
    const defaultRuns = nb.runAll();
    assert.equal(defaultRuns.length, 3);
    assert.equal(defaultRuns[0].outputKind, "none");
    assert.equal(defaultRuns[1].outputKind, "table");
    const sqlTbl = defaultRuns[1].output as NotebookTableOutput;
    assert.equal(sqlTbl.rows.length, 4);
    assert.equal(sqlTbl.rows[0]["제품군"], "Enterprise Sync");
    assert.equal(sqlTbl.rows[0]["매출"], 62000000);

    assert.equal(defaultRuns[2].outputKind, "chart");
    const defaultChart = defaultRuns[2].output as NotebookChartOutput;
    assert.equal(defaultChart.kind, "bar");
    assert.equal(defaultChart.data.length, 4);
    assert.equal(defaultChart.data[0].label, "Enterprise Sync");
    assert.equal(defaultChart.data[0].value, 62);

    // Header update & cell CRUD (add, update, move, remove)
    nb.setHeader({title: "Q4 임원 매출 노트북", description: "실시간 SQL + JS 파이프라인"});
    assert.equal(nb.getSpec().title, "Q4 임원 매출 노트북");
    assert.equal(ws.getUnitMeta("nb-q4")?.title, "Q4 임원 매출 노트북");

    const added = nb.addCell({
        id: "cell-total",
        name: "total_rev",
        type: "sql",
        source: "SELECT SUM(`Q4 매출 (원)`) AS total FROM sheet-q4-rev",
    });
    assert.equal(added.id, "cell-total");
    assert.equal(nb.getSpec().cells.length, 4);

    // Single 1x1 aggregate classifies as scalar
    const totalRun = nb.runCell("cell-total");
    assert.equal(totalRun.outputKind, "scalar");
    assert.equal(totalRun.output, 170000000);

    // Verify output is persisted directly into nb-cell CRDT node
    const rawNodes = nbUnit.readModel().children ?? [];
    const totalNode = rawNodes.find(n => n.type === "nb-cell" && n.attrs?.cellId === "cell-total");
    assert.ok(totalNode);
    assert.equal(totalNode.attrs?.outputKind, "scalar");
    assert.equal(totalNode.attrs?.outputJson, "170000000");
    assert.ok(typeof totalNode.attrs?.lastRunAt === "string" && (totalNode.attrs.lastRunAt as string).length > 0);

    // Move & update & remove
    nb.moveCell(3, 1);
    assert.equal(nb.getSpec().cells[1].id, "cell-total");
    nb.updateCell("cell-total", {name: "q4_total_rev"});
    assert.equal(nb.getSpec().cells[1].name, "q4_total_rev");
    nb.removeCell("cell-intro");
    assert.equal(nb.getSpec().cells.length, 3);
});

test("v1.5.0 NotebookFacade: SQL WHERE/GROUP BY/SUM/AVG/COUNT/MIN/MAX/ORDER BY/LIMIT over Sheet & Database", () => {
    const ws = new Workspace({actor: "analyst"});
    seedSampleSheet(ws);
    seedSampleDatabase(ws);
    const nbUnit = ws.createUnit({id: "nb-sql", kind: "notebook", title: "SQL Engine Test"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    // 1. GROUP BY + aggregates + ORDER BY + LIMIT over SheetUnit
    const sheetAggCell = nb.addCell({
        id: "c-sheet-agg",
        name: "by_category",
        type: "sql",
        source: [
            "SELECT 카테고리, SUM(`Q4 매출 (원)`) AS total, AVG(`Q4 매출 (원)`) AS avg_val, COUNT(*) AS cnt, MIN(`Q4 매출 (원)`) AS min_v, MAX(`Q4 매출 (원)`) AS max_v",
            "FROM sheet-q4-rev",
            "WHERE `Q4 매출 (원)` >= 25000000",
            "GROUP BY 카테고리",
            "ORDER BY total DESC",
            "LIMIT 2",
        ].join("\n"),
    });
    const sheetAgg = nb.runCell(sheetAggCell.id);
    assert.equal(sheetAgg.outputKind, "table");
    const sheetTbl = sheetAgg.output as NotebookTableOutput;
    assert.equal(sheetTbl.rows.length, 2);
    assert.equal(sheetTbl.rows[0]["카테고리"], "Enterprise");
    assert.equal(sheetTbl.rows[0]["total"], 87000000);
    assert.equal(sheetTbl.rows[0]["avg_val"], 43500000);
    assert.equal(sheetTbl.rows[0]["cnt"], 2);
    assert.equal(sheetTbl.rows[0]["min_v"], 25000000);
    assert.equal(sheetTbl.rows[0]["max_v"], 62000000);
    assert.equal(sheetTbl.rows[1]["카테고리"], "Core");
    assert.equal(sheetTbl.rows[1]["total"], 83000000);

    // 2. DatabaseUnit SQL: WHERE CONTAINS + AND + GROUP BY + SUM + ORDER BY + LIMIT
    const dbCell = nb.addCell({
        id: "c-db-sql",
        name: "won_by_region",
        type: "sql",
        source: [
            "SELECT region, SUM(amount) AS total, COUNT(*) AS deals",
            "FROM db-deals",
            "WHERE won = true AND amount > 50",
            "GROUP BY region",
            "ORDER BY total DESC",
            "LIMIT 1",
        ].join("\n"),
    });
    const dbRes = nb.runCell(dbCell.id);
    assert.equal(dbRes.outputKind, "table");
    const dbTbl = dbRes.output as NotebookTableOutput;
    assert.equal(dbTbl.rows.length, 1);
    assert.equal(dbTbl.rows[0]["region"], "APAC");
    assert.equal(dbTbl.rows[0]["total"], 200);
    assert.equal(dbTbl.rows[0]["deals"], 2);

    // 3. WHERE CONTAINS (case-insensitive) over DatabaseUnit
    const containsCell = nb.addCell({
        id: "c-db-contains",
        name: "enterprise_sum",
        type: "sql",
        source: "SELECT SUM(amount) AS ent_total FROM db-deals WHERE deal CONTAINS 'enterprise'",
    });
    const containsRes = nb.runCell(containsCell.id);
    assert.equal(containsRes.outputKind, "scalar");
    assert.equal(containsRes.output, 270);
});

test("v1.5.0 NotebookFacade: Sandboxed JS compute cells, readCellBindingValue(), and error handling", () => {
    const ws = new Workspace({actor: "analyst"});
    seedSampleSheet(ws);
    seedSampleDatabase(ws);
    const nbUnit = ws.createUnit({id: "nb-js", kind: "notebook", title: "JS & Bindings"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    // SQL cell feeding downstream JS cells
    const cSql = nb.addCell({
        id: "c-deals",
        name: "apac_deals",
        type: "sql",
        source: "SELECT deal, amount FROM db-deals WHERE region = 'APAC' ORDER BY amount DESC",
    });

    // JS scalar cell using tables, cells, sum, avg, round
    const cScalar = nb.addCell({
        id: "c-margin",
        name: "avg_apac",
        type: "js",
        source: [
            "const rows = cells.apac_deals.rows;",
            "const sheetCount = tables['sheet-q4-rev'].length;",
            "return round(avg(rows.map(r => r.amount)) + sheetCount, 1);",
        ].join("\n"),
    });

    // JS chart cell returning line chart
    const cChart = nb.addCell({
        id: "c-chart",
        name: "deal_chart",
        type: "js",
        source: [
            "return {",
            "  kind: 'line',",
            "  title: 'APAC Deals',",
            "  data: cells.apac_deals.rows.map(r => ({label: r.deal, value: r.amount})),",
            "};",
        ].join("\n"),
    });

    // JS array-of-objects cell -> table
    const cTable = nb.addCell({
        id: "c-table",
        name: "single_metric_tbl",
        type: "js",
        source: "return [{kpi: sum(tables['db-deals'], 'amount')}];",
    });

    // Error cells: unknown SQL table & JS throw
    const cSqlErr = nb.addCell({
        id: "c-sql-err",
        name: "bad_sql",
        type: "sql",
        source: "SELECT * FROM sheet-does-not-exist",
    });
    const cJsErr = nb.addCell({
        id: "c-js-err",
        name: "bad_js",
        type: "js",
        source: "throw new Error('Division by zero simulated');",
    });
    const cMutateErr = nb.addCell({
        id: "c-mutate-err",
        name: "mutate_attempt",
        type: "js",
        source: "tables['db-deals'].push({deal: 'hack'}); return 1;",
    });

    const results = nb.runAll();
    const byId = new Map(results.map(r => [r.cellId, r]));

    assert.equal(byId.get(cSql.id)?.outputKind, "table");
    assert.equal(byId.get(cScalar.id)?.outputKind, "scalar");
    // avg([120, 80]) = 100, sheetCount = 4 -> 104
    assert.equal(byId.get(cScalar.id)?.output, 104);

    assert.equal(byId.get(cChart.id)?.outputKind, "chart");
    assert.equal((byId.get(cChart.id)?.output as NotebookChartOutput).kind, "line");
    assert.equal((byId.get(cChart.id)?.output as NotebookChartOutput).data.length, 2);

    assert.equal(byId.get(cTable.id)?.outputKind, "table");
    assert.equal((byId.get(cTable.id)?.output as NotebookTableOutput).rows[0]["kpi"], 380);

    // Errors never crash and are captured cleanly as outputKind: "error"
    assert.equal(byId.get(cSqlErr.id)?.outputKind, "error");
    assert.match(String(byId.get(cSqlErr.id)?.error), /Table not found/);

    assert.equal(byId.get(cJsErr.id)?.outputKind, "error");
    assert.match(String(byId.get(cJsErr.id)?.error), /Division by zero simulated/);

    // Read-only snapshot enforcement in strict mode
    assert.equal(byId.get(cMutateErr.id)?.outputKind, "error");

    // readCellBindingValue() tests
    assert.equal(nb.readCellBindingValue("avg_apac").value, "104");
    assert.equal(nb.readCellBindingValue("single_metric_tbl").value, "380"); // 1x1 table formats as scalar
    assert.equal(nb.readCellBindingValue("apac_deals").value, "2 rows"); // multi-row table formats as row count
    assert.match(nb.readCellBindingValue("deal_chart").value, /APAC Deals/);

    const missingBind = nb.readCellBindingValue("nonexistent_cell");
    assert.equal(missingBind.value, "#REF!");
    assert.ok(missingBind.error);

    const errBind = nb.readCellBindingValue("bad_js");
    assert.equal(errBind.value, "#ERROR!");
    assert.match(String(errBind.error), /Division by zero simulated/);
});
