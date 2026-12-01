import test from "node:test";
import assert from "node:assert/strict";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {appendSlide, extractSlideDeck} from "@barocss/office-slide";
import {NotebookFacade} from "../dist/index.js";
import type {NotebookChartOutput, NotebookTableOutput} from "../dist/index.js";

function seedProductsSheet(ws: Workspace): SheetUnit {
    const sheet = ws.createUnit({id: "sheet-products", kind: "sheet", title: "제품 마스터"}) as SheetUnit;
    sheet.setCell(0, 0, {value: "sku"});
    sheet.setCell(0, 1, {value: "product_name"});
    sheet.setCell(0, 2, {value: "category"});
    sheet.setCell(0, 3, {value: "unit_price"});

    sheet.setCell(1, 0, {value: "SKU-100"});
    sheet.setCell(1, 1, {value: "Docs Engine"});
    sheet.setCell(1, 2, {value: "Core"});
    sheet.setCell(1, 3, {value: 1200});

    sheet.setCell(2, 0, {value: "SKU-200"});
    sheet.setCell(2, 1, {value: "Sheets Pro"});
    sheet.setCell(2, 2, {value: "Core"});
    sheet.setCell(2, 3, {value: 900});

    sheet.setCell(3, 0, {value: "SKU-300"});
    sheet.setCell(3, 1, {value: "Enterprise Sync"});
    sheet.setCell(3, 2, {value: "Enterprise"});
    sheet.setCell(3, 3, {value: 2500});

    sheet.setCell(4, 0, {value: "SKU-400"});
    sheet.setCell(4, 1, {value: "Legacy Addon"});
    sheet.setCell(4, 2, {value: "Enterprise"});
    sheet.setCell(4, 3, {value: 400});

    return sheet;
}

function seedOrdersDatabase(ws: Workspace): DocUnit {
    const db = ws.createUnit({id: "db-orders", kind: "database", title: "고객 주문 DB"}) as DocUnit;
    const nodes = [
        {
            type: "db-header",
            attrs: {title: "고객 주문 DB", description: "Q4 Orders", icon: "database"},
            runs: [{text: "고객 주문 DB", marks: {}}],
        },
        {
            type: "db-column",
            attrs: {colId: "c-oid", name: "order_id", colType: "text", optionsJson: "[]", width: 120, required: true},
        },
        {
            type: "db-column",
            attrs: {colId: "c-sku", name: "sku", colType: "text", optionsJson: "[]", width: 120, required: true},
        },
        {
            type: "db-column",
            attrs: {colId: "c-region", name: "region", colType: "select", optionsJson: '["APAC","EMEA","NA"]', width: 100, required: false},
        },
        {
            type: "db-column",
            attrs: {colId: "c-revenue", name: "revenue", colType: "number", optionsJson: "[]", width: 120, required: false},
        },
        {
            type: "db-record",
            attrs: {
                recordId: "o-1",
                valuesJson: JSON.stringify({"c-oid": "ORD-01", "c-sku": "SKU-100", "c-region": "APAC", "c-revenue": 12000}),
                createdAt: "2026-10-01",
                updatedAt: "2026-10-01",
                updatedBy: "sales",
            },
        },
        {
            type: "db-record",
            attrs: {
                recordId: "o-2",
                valuesJson: JSON.stringify({"c-oid": "ORD-02", "c-sku": "SKU-100", "c-region": "EMEA", "c-revenue": 8000}),
                createdAt: "2026-10-02",
                updatedAt: "2026-10-02",
                updatedBy: "sales",
            },
        },
        {
            type: "db-record",
            attrs: {
                recordId: "o-3",
                valuesJson: JSON.stringify({"c-oid": "ORD-03", "c-sku": "SKU-200", "c-region": "APAC", "c-revenue": 9000}),
                createdAt: "2026-10-03",
                updatedAt: "2026-10-03",
                updatedBy: "sales",
            },
        },
        {
            type: "db-record",
            attrs: {
                recordId: "o-4",
                valuesJson: JSON.stringify({"c-oid": "ORD-04", "c-sku": "SKU-300", "c-region": "NA", "c-revenue": 25000}),
                createdAt: "2026-10-04",
                updatedAt: "2026-10-04",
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

test("v1.6.0 Notebook Pro: SQL INNER JOIN & LEFT JOIN across SheetUnit and Database unit", () => {
    const ws = new Workspace({actor: "analyst"});
    seedProductsSheet(ws);
    seedOrdersDatabase(ws);
    const nbUnit = ws.createUnit({id: "nb-join", kind: "notebook", title: "SQL JOIN Pro"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    // 1. INNER JOIN with AS aliases, WHERE, GROUP BY, SUM, COUNT, ORDER BY, LIMIT
    const innerCell = nb.addCell({
        id: "c-inner-join",
        name: "category_sales",
        type: "sql",
        source: [
            "SELECT a.category, SUM(b.revenue) AS total_rev, COUNT(b.order_id) AS order_cnt",
            "FROM sheet-products AS a",
            "INNER JOIN db-orders AS b ON a.sku = b.sku",
            "WHERE b.revenue >= 8000",
            "GROUP BY a.category",
            "ORDER BY total_rev DESC",
            "LIMIT 2",
        ].join("\n"),
    });
    const innerRes = nb.runCell(innerCell.id);
    assert.equal(innerRes.outputKind, "table");
    const innerTbl = innerRes.output as NotebookTableOutput;
    assert.deepEqual(innerTbl.columns, ["category", "total_rev", "order_cnt"]);
    assert.equal(innerTbl.rows.length, 2);
    // Core: 12000 + 8000 + 9000 = 29000 (3 orders)
    assert.equal(innerTbl.rows[0]["category"], "Core");
    assert.equal(innerTbl.rows[0]["total_rev"], 29000);
    assert.equal(innerTbl.rows[0]["order_cnt"], 3);
    // Enterprise: 25000 (1 order)
    assert.equal(innerTbl.rows[1]["category"], "Enterprise");
    assert.equal(innerTbl.rows[1]["total_rev"], 25000);
    assert.equal(innerTbl.rows[1]["order_cnt"], 1);

    // 2. Direct table-qualified JOIN without aliases + unambiguous unqualified columns
    const directJoinCell = nb.addCell({
        id: "c-direct-join",
        name: "direct_join",
        type: "sql",
        source: [
            "SELECT product_name, region, revenue",
            "FROM sheet-products",
            "INNER JOIN db-orders ON sheet-products.sku = db-orders.sku",
            "WHERE region = 'APAC'",
            "ORDER BY revenue DESC",
        ].join("\n"),
    });
    const directRes = nb.runCell(directJoinCell.id);
    assert.equal(directRes.outputKind, "table");
    const directTbl = directRes.output as NotebookTableOutput;
    assert.equal(directTbl.rows.length, 2);
    assert.equal(directTbl.rows[0]["product_name"], "Docs Engine");
    assert.equal(directTbl.rows[0]["revenue"], 12000);
    assert.equal(directTbl.rows[1]["product_name"], "Sheets Pro");
    assert.equal(directTbl.rows[1]["revenue"], 9000);

    // 3. LEFT JOIN without AS keyword — preserves unmatched SKU-400 with null right-side columns
    const leftCell = nb.addCell({
        id: "c-left-join",
        name: "all_products_orders",
        type: "sql",
        source: [
            "SELECT a.sku, a.product_name, b.order_id, b.revenue",
            "FROM sheet-products a",
            "LEFT JOIN db-orders b ON a.sku = b.sku",
            "ORDER BY a.sku ASC, b.order_id ASC",
        ].join("\n"),
    });
    const leftRes = nb.runCell(leftCell.id);
    assert.equal(leftRes.outputKind, "table");
    const leftTbl = leftRes.output as NotebookTableOutput;
    // 2 orders for SKU-100 + 1 for SKU-200 + 1 for SKU-300 + 1 unmatched for SKU-400 = 5 rows
    assert.equal(leftTbl.rows.length, 5);
    const unmatched = leftTbl.rows.find(r => r["sku"] === "SKU-400");
    assert.ok(unmatched);
    assert.equal(unmatched["product_name"], "Legacy Addon");
    assert.equal(unmatched["order_id"], null);
    assert.equal(unmatched["revenue"], null);

    // 4. LEFT JOIN + WHERE IS NULL to isolate products with zero orders
    const orphanCell = nb.addCell({
        id: "c-left-unmatched",
        name: "unmatched_products",
        type: "sql",
        source: [
            "SELECT a.sku, a.product_name",
            "FROM sheet-products a",
            "LEFT JOIN db-orders b ON a.sku = b.sku",
            "WHERE b.order_id IS NULL",
        ].join("\n"),
    });
    const orphanRes = nb.runCell(orphanCell.id);
    assert.equal(orphanRes.outputKind, "table");
    const orphanTbl = orphanRes.output as NotebookTableOutput;
    assert.equal(orphanTbl.rows.length, 1);
    assert.equal(orphanTbl.rows[0]["sku"], "SKU-400");
    assert.equal(orphanTbl.rows[0]["product_name"], "Legacy Addon");
});

test("v1.6.0 Notebook Pro: Pie/Donut chart output from JS cell", () => {
    const ws = new Workspace({actor: "analyst"});
    seedProductsSheet(ws);
    seedOrdersDatabase(ws);
    const nbUnit = ws.createUnit({id: "nb-pie", kind: "notebook", title: "Pie Chart Notebook"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    const pieCell = nb.addCell({
        id: "c-pie",
        name: "region_share",
        type: "js",
        source: [
            "const rows = tables['db-orders'] ?? [];",
            "const byRegion = {};",
            "for (const r of rows) {",
            "  byRegion[r.region] = (byRegion[r.region] || 0) + Number(r.revenue || 0);",
            "}",
            "return {",
            "  kind: 'pie',",
            "  title: '지역별 주문 비중',",
            "  data: Object.entries(byRegion).map(([label, value]) => ({label, value})),",
            "};",
        ].join("\n"),
    });

    const res = nb.runCell(pieCell.id);
    assert.equal(res.outputKind, "chart");
    const chart = res.output as NotebookChartOutput;
    assert.equal(chart.kind, "pie");
    assert.equal(chart.title, "지역별 주문 비중");
    assert.equal(chart.data.length, 3);
    const apac = chart.data.find(d => d.label === "APAC");
    const na = chart.data.find(d => d.label === "NA");
    const emea = chart.data.find(d => d.label === "EMEA");
    assert.equal(apac?.value, 21000);
    assert.equal(na?.value, 25000);
    assert.equal(emea?.value, 8000);
});

test("v1.6.0 Notebook Pro: exportTableToSheet() and insertChartToSlide()", () => {
    const ws = new Workspace({actor: "analyst"});
    seedProductsSheet(ws);
    seedOrdersDatabase(ws);

    const slideUnit = ws.createUnit({id: "slide-exec", kind: "slide", title: "임원 보고 덱"}) as DocUnit;
    appendSlide(slideUnit, {title: "Q4 실적 요약", background: "#ffffff"});

    const nbUnit = ws.createUnit({id: "nb-export", kind: "notebook", title: "Export Test Notebook"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    nb.addCell({
        id: "c-summary-sql",
        name: "summary_tbl",
        type: "sql",
        source: [
            "SELECT a.product_name, SUM(b.revenue) AS total_rev",
            "FROM sheet-products a",
            "INNER JOIN db-orders b ON a.sku = b.sku",
            "GROUP BY a.product_name",
            "ORDER BY total_rev DESC",
        ].join("\n"),
    });

    nb.addCell({
        id: "c-pie-chart",
        name: "summary_pie",
        type: "js",
        source: [
            "const rows = cells.summary_tbl?.rows ?? [];",
            "return {",
            "  kind: 'pie',",
            "  title: '제품별 주문 매출 비중',",
            "  data: rows.map(r => ({label: String(r.product_name), value: Number(r.total_rev)})),",
            "};",
        ].join("\n"),
    });

    // 1. exportTableToSheet() auto-runs un-evaluated SQL cell and writes styled headers + typed values
    const exported = nb.exportTableToSheet("summary_tbl", "sheet-exported-summary", "제품별 주문 요약");
    assert.equal(exported.sheetId, "sheet-exported-summary");
    assert.equal(exported.rowCount, 3);
    assert.equal(exported.colCount, 2);

    const sheetMeta = ws.getUnitMeta("sheet-exported-summary");
    assert.equal(sheetMeta?.kind, "sheet");
    assert.equal(sheetMeta?.title, "제품별 주문 요약");

    const sheetUnit = ws.openUnit("sheet-exported-summary") as SheetUnit;
    assert.equal(sheetUnit.getCell(0, 0).value, "product_name");
    assert.equal(sheetUnit.getCell(0, 0).bold, true);
    assert.equal(sheetUnit.getCell(0, 1).value, "total_rev");
    assert.equal(sheetUnit.getCell(0, 1).bold, true);

    assert.equal(sheetUnit.getCell(1, 0).value, "Enterprise Sync");
    assert.equal(sheetUnit.getCell(1, 1).value, 25000);
    assert.equal(sheetUnit.getCell(2, 0).value, "Docs Engine");
    assert.equal(sheetUnit.getCell(2, 1).value, 20000);
    assert.equal(sheetUnit.getCell(3, 0).value, "Sheets Pro");
    assert.equal(sheetUnit.getCell(3, 1).value, 9000);

    // 2. insertChartToSlide() auto-runs JS chart cell and adds native chart object onto slide
    const inserted = nb.insertChartToSlide("summary_pie", "slide-exec", 0);
    assert.equal(inserted.slideUnitId, "slide-exec");
    assert.equal(inserted.slideIndex, 0);
    assert.equal(inserted.chartPoints, 3);

    const deck = extractSlideDeck(slideUnit);
    assert.equal(deck.length, 1);
    const chartObj = deck[0].objects.find(o => o.type === "chart");
    assert.ok(chartObj, "Expected native chart object to be inserted on slide 0");
    assert.equal(chartObj.chartKind, "pie");
    assert.equal(chartObj.chartTitle, "제품별 주문 매출 비중");
    assert.equal(chartObj.chartData?.length, 3);
    assert.equal(chartObj.chartData?.[0].label, "Enterprise Sync");
    assert.equal(chartObj.chartData?.[0].value, 25000);
    assert.equal(chartObj.chartSourceUnitId, "nb-export");
    assert.equal(chartObj.chartSourceRange, "summary_pie");
});
