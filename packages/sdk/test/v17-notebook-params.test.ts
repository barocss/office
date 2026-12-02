import test from "node:test";
import assert from "node:assert/strict";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {
    NotebookFacade,
    exportWorkspaceSnapshot,
    importWorkspaceSnapshot,
} from "../dist/index.js";
import type {NotebookChartOutput, NotebookTableOutput} from "../dist/index.js";

function seedRevenueSheet(ws: Workspace): SheetUnit {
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
    sheet.setCell(2, 2, {value: 35000000});
    sheet.setCell(2, 3, {value: "진행 중"});

    sheet.setCell(3, 0, {value: "Enterprise Sync"});
    sheet.setCell(3, 1, {value: "Enterprise"});
    sheet.setCell(3, 2, {value: 62000000});
    sheet.setCell(3, 3, {value: "초과 달성"});

    sheet.setCell(4, 0, {value: "O'Brien AI Copilot"});
    sheet.setCell(4, 1, {value: "Enterprise"});
    sheet.setCell(4, 2, {value: 25000000});
    sheet.setCell(4, 3, {value: "진행 중"});

    return sheet;
}

test("v1.7.0 Notebook Pro v2: Parameter CRUD, hidden CRDT persistence across reload, and removeParam", () => {
    const ws = new Workspace({actor: "analyst"});
    seedRevenueSheet(ws);
    const nbUnit = ws.createUnit({id: "nb-params", kind: "notebook", title: "Interactive Q4"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    assert.equal(nb.getSpec().cells.length, 3);
    assert.deepEqual(nb.getParams(), []);

    // Upsert slider, select, and text parameters
    const pSlider = nb.upsertParam({
        name: "min_revenue",
        label: "최소 매출 (원)",
        kind: "slider",
        value: 30000000,
        min: 0,
        max: 60000000,
        step: 5000000,
    });
    const pSelect = nb.upsertParam({
        name: "category",
        label: "카테고리",
        kind: "select",
        value: "Enterprise",
        options: ["Core", "Enterprise"],
    });
    const pText = nb.upsertParam({
        name: "keyword",
        label: "검색어",
        kind: "text",
        value: "Sync",
    });

    assert.equal(pSlider.kind, "slider");
    assert.equal(pSlider.value, 30000000);
    assert.equal(pSelect.kind, "select");
    assert.deepEqual(pSelect.options, ["Core", "Enterprise"]);
    assert.equal(pText.kind, "text");

    // Hidden metadata nb-cell node MUST NOT appear in spec.cells
    assert.equal(nb.getSpec().cells.length, 3);
    assert.equal(nb.getSpec().params?.length, 3);
    const rawChildren = nbUnit.readModel().children ?? [];
    const metaNode = rawChildren.find(c => c.type === "nb-cell" && c.attrs?.cellId === "__nb_params__");
    assert.ok(metaNode, "Expected hidden __nb_params__ nb-cell node in CRDT tree");
    assert.equal(metaNode.attrs?.cellType, "markdown");
    assert.equal(metaNode.attrs?.name, "__params__");

    // Upsert existing parameter by name updates in place without duplicating
    nb.upsertParam({
        name: "min_revenue",
        label: "최소 Q4 매출",
        kind: "slider",
        value: 40000000,
        min: 0,
        max: 70000000,
        step: 5000000,
    });
    assert.equal(nb.getParams().length, 3);
    assert.equal(nb.getParams()[0].value, 40000000);
    assert.equal(nb.getParams()[0].label, "최소 Q4 매출");

    // Header update & cell move preserve parameters
    nb.setHeader({title: "Interactive Q4 Renamed"});
    nb.moveCell(2, 1);
    assert.equal(nb.getParams().length, 3);
    assert.equal(nb.getParams()[0].name, "min_revenue");

    // setParamValue without autoRunAll updates persisted value and returns []
    const noRun = nb.setParamValue("min_revenue", 45000000, false);
    assert.deepEqual(noRun, []);
    assert.equal(nb.getParams().find(p => p.name === "min_revenue")?.value, 45000000);

    // Reload persistence via full Workspace snapshot export/import
    const snapshot = exportWorkspaceSnapshot(ws);
    const reloadedWs = new Workspace({actor: "viewer"});
    importWorkspaceSnapshot(reloadedWs, snapshot);
    const reloadedUnit = reloadedWs.openUnit("nb-params") as DocUnit;
    const reloadedNb = new NotebookFacade(reloadedWs, reloadedUnit);

    assert.equal(reloadedNb.getSpec().cells.length, 3);
    const reloadedParams = reloadedNb.getParams();
    assert.equal(reloadedParams.length, 3);
    assert.equal(reloadedParams.find(p => p.name === "min_revenue")?.value, 45000000);
    assert.equal(reloadedParams.find(p => p.name === "category")?.value, "Enterprise");
    assert.equal(reloadedParams.find(p => p.name === "keyword")?.value, "Sync");

    // removeParam cleans up individually and deletes metadata node when empty
    const afterOne = reloadedNb.removeParam("keyword");
    assert.equal(afterOne.length, 2);
    reloadedNb.removeParam(pSlider.id);
    const afterAll = reloadedNb.removeParam("category");
    assert.deepEqual(afterAll, []);
    const remainingMeta = (reloadedUnit.readModel().children ?? []).find(
        c => c.type === "nb-cell" && c.attrs?.cellId === "__nb_params__",
    );
    assert.equal(remainingMeta, undefined);
});

test("v1.7.0 Notebook Pro v2: SQL {{param}} live interpolation & JS params.<name> + min/max helpers", () => {
    const ws = new Workspace({actor: "analyst"});
    seedRevenueSheet(ws);
    const nbUnit = ws.createUnit({id: "nb-sql-js-params", kind: "notebook", title: "Live Params Execution"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    nb.upsertParam({
        name: "min_revenue",
        label: "Min Revenue",
        kind: "slider",
        value: 30000000,
        min: 0,
        max: 65000000,
        step: 5000000,
    });
    nb.upsertParam({
        name: "category",
        label: "Category",
        kind: "select",
        value: "Enterprise",
        options: ["Core", "Enterprise"],
    });
    nb.upsertParam({
        name: "search_term",
        label: "Search Term",
        kind: "text",
        value: "O'Brien",
    });
    nb.upsertParam({
        name: "margin_rate",
        label: "Margin Rate",
        kind: "slider",
        value: 0.25,
        min: 0.05,
        max: 0.8,
        step: 0.05,
    });

    const cSqlNum = nb.addCell({
        id: "c-sql-num",
        name: "filtered_rev",
        type: "sql",
        source: [
            "SELECT 제품군, `Q4 매출 (원)` AS 매출",
            "FROM sheet-q4-rev",
            "WHERE `Q4 매출 (원)` >= {{min_revenue}}",
            "ORDER BY 매출 DESC",
        ].join("\n"),
    });

    const cSqlCat = nb.addCell({
        id: "c-sql-cat",
        name: "by_category",
        type: "sql",
        source: "SELECT 제품군, `Q4 매출 (원)` AS 매출 FROM sheet-q4-rev WHERE 카테고리 = {{category}} ORDER BY 매출 DESC",
    });

    const cSqlQuote = nb.addCell({
        id: "c-sql-quote",
        name: "quote_safe",
        type: "sql",
        source: "SELECT 제품군 FROM sheet-q4-rev WHERE 제품군 CONTAINS {{search_term}}",
    });

    const cSqlInsideQuotes = nb.addCell({
        id: "c-sql-quoted-template",
        name: "inside_quotes",
        type: "sql",
        source: "SELECT 제품군 FROM sheet-q4-rev WHERE 카테고리 = '{{category}}'",
    });

    const cJsCalc = nb.addCell({
        id: "c-js-calc",
        name: "margin_summary",
        type: "js",
        source: [
            "const rows = cells.filtered_rev?.rows ?? [];",
            "const total = sum(rows, '매출');",
            "const hi = max(rows, '매출');",
            "const lo = min(rows, '매출');",
            "return {",
            "  projected_margin: round(total * Number(params.margin_rate), 0),",
            "  highest: hi,",
            "  lowest: lo,",
            "  threshold: params.min_revenue,",
            "};",
        ].join("\n"),
    });

    const cJsFreeze = nb.addCell({
        id: "c-js-freeze",
        name: "mutate_params",
        type: "js",
        source: "params.min_revenue = 0; return 1;",
    });

    const cSqlMissingParam = nb.addCell({
        id: "c-sql-missing",
        name: "missing_param_sql",
        type: "sql",
        source: "SELECT * FROM sheet-q4-rev WHERE `Q4 매출 (원)` >= {{does_not_exist}}",
    });

    // Initial runAll
    const initialRuns = nb.runAll();
    const byId = new Map(initialRuns.map(r => [r.cellId, r]));

    // min_revenue = 30M -> 62M, 48M, 35M (3 rows)
    const tbl1 = byId.get(cSqlNum.id)?.output as NotebookTableOutput;
    assert.equal(tbl1.rows.length, 3);
    assert.equal(tbl1.rows[0]["제품군"], "Enterprise Sync");

    // category = 'Enterprise' -> 2 rows
    const catTbl = byId.get(cSqlCat.id)?.output as NotebookTableOutput;
    assert.equal(catTbl.rows.length, 2);

    // Single-quote safe interpolation for "O'Brien"
    const quoteTbl = byId.get(cSqlQuote.id)?.output as NotebookTableOutput;
    assert.equal(quoteTbl.rows.length, 1);
    assert.equal(quoteTbl.rows[0]["제품군"], "O'Brien AI Copilot");

    // Parameter inside existing single quotes '{{category}}'
    const insideTbl = byId.get(cSqlInsideQuotes.id)?.output as NotebookTableOutput;
    assert.equal(insideTbl.rows.length, 2);

    // JS params + min/max calculation: total = 62M + 48M + 35M = 145M, * 0.25 = 36,250,000
    const jsTbl1 = byId.get(cJsCalc.id)?.output as NotebookTableOutput;
    assert.equal(jsTbl1.rows[0]["projected_margin"], 36250000);
    assert.equal(jsTbl1.rows[0]["highest"], 62000000);
    assert.equal(jsTbl1.rows[0]["lowest"], 35000000);
    assert.equal(jsTbl1.rows[0]["threshold"], 30000000);

    // Frozen params enforcement in strict mode
    assert.equal(byId.get(cJsFreeze.id)?.outputKind, "error");

    // Unknown parameter error
    assert.equal(byId.get(cSqlMissingParam.id)?.outputKind, "error");
    assert.match(String(byId.get(cSqlMissingParam.id)?.error), /Unknown notebook parameter/);

    // Live slider update with autoRunAll=true -> 45M leaves only 62M and 48M (total = 110M, * 0.25 = 27.5M)
    const liveRuns = nb.setParamValue("min_revenue", 45000000, true);
    const liveById = new Map(liveRuns.map(r => [r.cellId, r]));
    const tbl2 = liveById.get(cSqlNum.id)?.output as NotebookTableOutput;
    assert.equal(tbl2.rows.length, 2);
    assert.equal(tbl2.rows[0]["매출"], 62000000);
    assert.equal(tbl2.rows[1]["매출"], 48000000);

    const jsTbl2 = liveById.get(cJsCalc.id)?.output as NotebookTableOutput;
    assert.equal(jsTbl2.rows[0]["projected_margin"], 27500000);
    assert.equal(jsTbl2.rows[0]["lowest"], 48000000);
    assert.equal(jsTbl2.rows[0]["threshold"], 45000000);
});

test("v1.7.0 Notebook Pro v2: DAG getDownstreamCellIds() and runCellWithDownstream() cascading SQL -> JS -> Chart", () => {
    const ws = new Workspace({actor: "analyst"});
    const sheet = seedRevenueSheet(ws);
    const nbUnit = ws.createUnit({id: "nb-dag", kind: "notebook", title: "DAG Cascade Test"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);

    // Remove default cells so we have a crisp custom DAG
    for (const c of [...nb.getSpec().cells]) {
        nb.removeCell(c.id);
    }

    const cSql = nb.addCell({
        id: "c-base-sql",
        name: "base_sales",
        type: "sql",
        source: "SELECT 제품군, `Q4 매출 (원)` AS 매출 FROM sheet-q4-rev ORDER BY 매출 DESC",
    });

    const cTransform = nb.addCell({
        id: "c-transform-js",
        name: "millions_tbl",
        type: "js",
        source: [
            "// Depends on base_sales via dot notation",
            "const rows = cells.base_sales?.rows ?? [];",
            "return rows.map(r => ({ product: r['제품군'], m: round(Number(r['매출']) / 1_000_000, 1) }));",
        ].join("\n"),
    });

    const cIndependent = nb.addCell({
        id: "c-independent",
        name: "static_kpi",
        type: "js",
        source: "return 999;",
    });

    const cSummary = nb.addCell({
        id: "c-summary-js",
        name: "total_m",
        type: "js",
        source: 'const rows = cells["millions_tbl"]?.rows ?? []; return sum(rows, "m");',
    });

    const cChart = nb.addCell({
        id: "c-chart-js",
        name: "revenue_chart",
        type: "js",
        source: [
            "// Diamond dependency: depends on both base_sales and total_m",
            "const rows = cells.base_sales?.rows ?? [];",
            "const totalM = Number(cells['total_m'] ?? 0);",
            "return {",
            "  kind: 'bar',",
            "  title: `Total ${totalM}M`,",
            "  data: rows.map(r => ({ label: String(r['제품군']), value: round(Number(r['매출']) / 1_000_000, 1) })),",
            "};",
        ].join("\n"),
    });

    // Verify DAG discovery (transitive + diamond, excluding unrelated static_kpi)
    const downstreamFromSql = nb.getDownstreamCellIds(cSql.id);
    assert.deepEqual(downstreamFromSql, [cTransform.id, cSummary.id, cChart.id]);
    assert.ok(!downstreamFromSql.includes(cIndependent.id));

    const downstreamFromTransform = nb.getDownstreamCellIds(cTransform.id);
    assert.deepEqual(downstreamFromTransform, [cSummary.id, cChart.id]);

    assert.deepEqual(nb.getDownstreamCellIds(cChart.id), []);
    assert.deepEqual(nb.getDownstreamCellIds(cIndependent.id), []);

    // Run cascade from SQL cell: runs SQL -> transform -> summary -> chart (total = 62+48+35+25 = 170M)
    const run1 = nb.runCellWithDownstream(cSql.id);
    assert.deepEqual(
        run1.map(r => r.cellId),
        [cSql.id, cTransform.id, cSummary.id, cChart.id],
    );
    assert.equal(run1[2].output, 170);
    const chart1 = run1[3].output as NotebookChartOutput;
    assert.equal(chart1.kind, "bar");
    assert.equal(chart1.title, "Total 170M");
    assert.equal(chart1.data[0].value, 62);

    // Independent cell was NOT executed by runCellWithDownstream
    const indepSpec = nb.getSpec().cells.find(c => c.id === cIndependent.id);
    assert.equal(indepSpec?.outputKind, "none");

    // Mutate underlying sheet data (+30M on Enterprise Sync -> 92M, total = 200M) and re-run ONLY cSql via DAG cascade
    sheet.setCell(3, 2, {value: 92000000});
    const run2 = nb.runCellWithDownstream(cSql.id);
    assert.equal(run2.length, 4);
    assert.equal(run2[2].output, 200);
    const chart2 = run2[3].output as NotebookChartOutput;
    assert.equal(chart2.title, "Total 200M");
    assert.equal(chart2.data[0].label, "Enterprise Sync");
    assert.equal(chart2.data[0].value, 92);
});
