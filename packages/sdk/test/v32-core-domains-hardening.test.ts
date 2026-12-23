import assert from "node:assert/strict";
import test from "node:test";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {SafeFormulaEvaluator} from "@barocss/office-sheet";
import {extractSlideDeck, syncSlideConnectors, updateObjectFrame} from "@barocss/office-slide";
import {createOffice} from "@barocss/office-sdk";

test("Track W-1: Cross-unit bindings sync Notebook-backed Slide charts, auto-evaluate upstream Notebook DAGs, and resolve cross-sheet formulas", () => {
    const ws = new Workspace({actor: "binding-tester"});
    try {
        const office = createOffice(ws);

        // 1. Source detail sheet + summary sheet referencing Details!B2
        const details = ws.createUnit({id: "sheet-details", kind: "sheet", title: "Details"}) as SheetUnit;
        details.setCell(0, 0, {value: "Segment"});
        details.setCell(0, 1, {value: "ARR"});
        details.setCell(1, 0, {value: "Enterprise"});
        details.setCell(1, 1, {value: 320});
        details.setCell(2, 0, {value: "Team"});
        details.setCell(2, 1, {value: 180});

        const summary = ws.createUnit({id: "sheet-summary", kind: "sheet", title: "Summary"}) as SheetUnit;
        summary.setCell(0, 0, {value: "Total ARR"});
        summary.setCell(0, 1, {formula: "=SUM(Details!B2:B3)"});

        // 2. Notebook with SQL cell -> downstream JS chart cell (intentionally NOT pre-run!)
        ws.createUnit({id: "nb-arr", kind: "notebook", title: "ARR Notebook"});
        const nb = office.notebook("nb-arr");
        nb.setHeader({title: "ARR Notebook", description: "Live pipeline"});
        for (const c of [...nb.getSpec().cells]) {
            nb.removeCell(c.id);
        }
        // Keep one clean SQL cell and one downstream JS chart cell
        const firstId = nb.getSpec().cells[0]?.id;
        if (firstId) {
            nb.updateCell(firstId, {
                name: "arr_rows",
                type: "sql",
                source: "SELECT Segment, ARR FROM `sheet-details` ORDER BY ARR DESC",
            });
        } else {
            nb.addCell({
                name: "arr_rows",
                type: "sql",
                source: "SELECT Segment, ARR FROM `sheet-details` ORDER BY ARR DESC",
            });
        }
        nb.addCell({
            name: "arr_chart",
            type: "js",
            source: [
                "const rows = cells.arr_rows?.rows ?? [];",
                "return {",
                "  kind: 'bar',",
                "  title: `Total ${sum(rows, 'ARR')}M`,",
                "  data: rows.map(r => ({label: String(r.Segment), value: Number(r.ARR) || 0})),",
                "};",
            ].join("\n"),
        });

        // 3. Doc binding both cross-sheet formula cell and un-evaluated downstream Notebook JS cell
        ws.createUnit({id: "doc-exec", kind: "doc", title: "Exec Report"});
        const doc = office.doc("doc-exec");
        doc.appendSection({
            heading: "ARR Snapshot",
            body: "Summary: {{sheet-summary!B1}} / Chart: {{nb-arr!arr_chart}}",
        });

        const firstSync = office.syncBindings("doc-exec");
        assert.equal(firstSync.errorCount, 0);
        assert(doc.readText().includes("500"), `Expected cross-sheet SUM 500 in "${doc.readText()}"`);
        assert(doc.readText().includes("Total 500M (2 pts)"), `Expected upstream-evaluated chart summary in "${doc.readText()}"`);

        // 4. Insert Notebook chart onto Slide, mutate source sheet, re-run Notebook, and sync Slide bindings
        ws.createUnit({id: "slide-arr", kind: "slide", title: "ARR Deck"});
        nb.insertChartToSlide("arr_chart", "slide-arr", 0);

        details.setCell(1, 1, {value: 420}); // Enterprise 320 -> 420 (Total 600)
        nb.runAll();

        const preSlideList = office.listBindings("slide-arr");
        assert.equal(preSlideList.errorCount, 0);
        assert.equal(preSlideList.staleCount, 1);

        const slideSync = office.syncBindings("slide-arr");
        assert.equal(slideSync.errorCount, 0);
        assert.equal(slideSync.updatedCount, 1);

        const chartObj = office.slide("slide-arr").listSlides()[0]?.objects.find(o => o.type === "chart");
        assert(chartObj);
        assert.equal(chartObj.chartData?.[0]?.value, 420);
        assert.equal(chartObj.chartData?.[1]?.value, 180);
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track W-2: Deleting a Slide/Board node cascade-deletes attached connectors, remaps surviving connector IDs, and supports atomic undo", () => {
    const ws = new Workspace({actor: "board-tester"});
    try {
        const office = createOffice(ws);
        const boardUnit = ws.createUnit({id: "board-arch", kind: "slide", title: "Architecture Board"}) as DocUnit;
        const board = office.board("board-arch");

        const n1 = board.addMindmapNode({label: "Root", x: 80, y: 180});
        const n2 = board.addMindmapNode({label: "Dead Branch", parentId: n1.id});
        const n3 = board.addMindmapNode({label: "Active Branch", parentId: n1.id});
        const n4 = board.addMindmapNode({label: "Leaf Service", parentId: n3.id});
        assert(n2.connectorPath && n3.connectorPath && n4.connectorPath);

        // Delete n2 ("Dead Branch"): its connector from n1 must vanish AND n1->n3->n4 connectors must remap IDs cleanly!
        assert.equal(board.removeNode(n2.id), true);

        const deckAfter = extractSlideDeck(boardUnit)[0]!;
        const cardsAfter = board.listCards();
        assert.equal(cardsAfter.length, 3);
        assert(!cardsAfter.some(c => c.label === "Dead Branch"));

        const connectorsAfter = deckAfter.objects.filter(o => o.shapeKind === "arrow");
        assert.equal(connectorsAfter.length, 2, "Only the 2 surviving connectors (Root->Active, Active->Leaf) should remain");

        const cardIdByLabel = new Map(cardsAfter.map(c => [c.label, c.id]));
        const rootId = cardIdByLabel.get("Root")!;
        const activeId = cardIdByLabel.get("Active Branch")!;
        const leafId = cardIdByLabel.get("Leaf Service")!;

        assert(connectorsAfter.some(c => c.fromId === rootId && c.toId === activeId));
        assert(connectorsAfter.some(c => c.fromId === activeId && c.toId === leafId));

        // Moving Leaf Service and running syncSlideConnectors + autoLayout + exportSvg must work with remapped IDs
        const leafObj = deckAfter.objects.find(o => o.id === leafId)!;
        updateObjectFrame(boardUnit, leafObj.path, {y: 460});
        assert(syncSlideConnectors(boardUnit, extractSlideDeck(boardUnit)[0]!) >= 1);
        assert(board.autoLayout() >= 0);
        const svg = board.exportSvg();
        assert(svg.includes("Active Branch") && svg.includes("Leaf Service") && !svg.includes("Dead Branch"));

        // Single atomic undo on deletion (verify on fresh slide)
        const sUnit = ws.createUnit({id: "slide-conn-undo", kind: "slide", title: "Undo Deck"}) as DocUnit;
        const sBoard = office.board("slide-conn-undo");
        const a = sBoard.addMindmapNode({label: "A"});
        const b = sBoard.addMindmapNode({label: "B", parentId: a.id});
        const c = sBoard.addMindmapNode({label: "C", parentId: a.id});
        assert(b.connectorPath && c.connectorPath);

        sBoard.removeNode(b.id);
        assert.equal(sBoard.listCards().length, 2);
        sUnit.undo();
        assert.equal(sBoard.listCards().length, 3);
        const restoredSlide = extractSlideDeck(sUnit)[0]!;
        assert.equal(restoredSlide.objects.filter(o => o.shapeKind === "arrow").length, 2);
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track W-3: DatabaseFacade.removeColumn cleans up dependent rollup columns and view group/date/filter/sort references while guarding last column", () => {
    const ws = new Workspace({actor: "db-tester"});
    try {
        const office = createOffice(ws);
        ws.createUnit({id: "db-tasks", kind: "database", title: "Tasks"});
        ws.createUnit({id: "db-epics", kind: "database", title: "Epics"});

        const tasks = office.db("db-tasks");
        tasks.addRecord({"c-title": "Task A", "c-budget": 4000});

        const epics = office.db("db-epics");
        const relCol = epics.addColumn({id: "c-task-rel", name: "연결 태스크", type: "relation", relationUnitId: "db-tasks"});
        epics.addColumn({
            id: "c-task-sum",
            name: "태스크 예산 합계",
            type: "rollup",
            rollupRelationColId: relCol.id,
            rollupTargetColId: "c-budget",
            rollupAgg: "sum",
        });
        epics.addView({
            id: "v-custom",
            name: "상태 필터 뷰",
            type: "kanban",
            groupByColId: "c-status",
            dateColId: "c-start",
            endDateColId: "c-due",
            filters: [
                {colId: "c-status", op: "equals", value: "진행 중"},
                {colId: "c-budget", op: "gt", value: 1000},
            ],
            sorts: [
                {colId: "c-status", dir: "asc"},
                {colId: "c-budget", dir: "desc"},
            ],
        });

        // Remove relation column -> dependent rollup must clear dangling rollupRelationColId
        epics.removeColumn("c-task-rel");
        const rollupAfter = epics.getSpec().columns.find(c => c.id === "c-task-sum");
        assert(rollupAfter);
        assert.equal(rollupAfter.rollupRelationColId, undefined);

        // Remove c-status -> views grouping/filtering/sorting by c-status must strip only c-status references
        epics.removeColumn("c-status");
        const customView = epics.getSpec().views.find(v => v.id === "v-custom");
        assert(customView);
        assert.equal(customView.groupByColId, undefined);
        assert.deepEqual(customView.filters, [{colId: "c-budget", op: "gt", value: 1000}]);
        assert.deepEqual(customView.sorts, [{colId: "c-budget", dir: "desc"}]);

        // Guard against deleting the very last remaining column
        for (const col of [...epics.getSpec().columns]) {
            epics.removeColumn(col.id);
        }
        assert.equal(epics.getSpec().columns.length, 1);
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track W-4: Notebook SQL supports HAVING (aliases & aggregate expressions), Database rollup columns, and cross-sheet formulas", () => {
    const ws = new Workspace({actor: "nb-tester"});
    try {
        const office = createOffice(ws);

        // Relational Databases with Rollup column
        ws.createUnit({id: "db-items", kind: "database", title: "Items"});
        const items = office.db("db-items");
        const i1 = items.addRecord({"c-title": "API Engine", "c-status": "완료", "c-budget": 15000});
        const i2 = items.addRecord({"c-title": "Auth SSO", "c-status": "진행 중", "c-budget": 25000});
        const i3 = items.addRecord({"c-title": "Audit CLI", "c-status": "완료", "c-budget": 12000});

        ws.createUnit({id: "db-programs", kind: "database", title: "Programs"});
        const programs = office.db("db-programs");
        programs.addColumn({id: "c-items", name: "연결 항목", type: "relation", relationUnitId: "db-items"});
        programs.addColumn({
            id: "c-rollup-budget",
            name: "집계예산",
            type: "rollup",
            rollupRelationColId: "c-items",
            rollupTargetColId: "c-budget",
            rollupAgg: "sum",
        });
        programs.addRecord({"c-title": "Core Platform", "c-items": [i1.id, i2.id]}); // 40000
        programs.addRecord({"c-title": "Compliance", "c-items": [i3.id]});           // 12000

        ws.createUnit({id: "nb-sql-pro", kind: "notebook", title: "SQL Pro"});
        const nb = office.notebook("nb-sql-pro");
        const havingCell = nb.addCell({
            name: "status_having",
            type: "sql",
            source: [
                "SELECT 상태, COUNT(*) AS 건수, SUM(예산) AS 총예산",
                "FROM `db-items`",
                "GROUP BY 상태",
                "HAVING COUNT(*) >= 2 AND 총예산 > 20000",
            ].join("\n"),
        });
        const havingRes = nb.runCell(havingCell.id);
        assert.equal(havingRes.outputKind, "table");
        const havingTable = havingRes.output as {columns: string[]; rows: Array<Record<string, unknown>>};
        assert.equal(havingTable.rows.length, 1);
        assert.equal(havingTable.rows[0]?.["상태"], "완료");
        assert.equal(havingTable.rows[0]?.["건수"], 2);
        assert.equal(havingTable.rows[0]?.["총예산"], 27000);

        const rollupCell = nb.addCell({
            name: "rollup_query",
            type: "sql",
            source: "SELECT 제목, 집계예산 FROM `db-programs` WHERE 집계예산 >= 20000",
        });
        const rollupRes = nb.runCell(rollupCell.id);
        assert.equal(rollupRes.outputKind, "table");
        const rollupTable = rollupRes.output as {columns: string[]; rows: Array<Record<string, unknown>>};
        assert.equal(rollupTable.rows.length, 1);
        assert.equal(rollupTable.rows[0]?.["제목"], "Core Platform");
        assert.equal(rollupTable.rows[0]?.["집계예산"], 40000);
    } finally {
        ws.dispose({discardHistory: true});
    }
});

test("Track W-5: SafeFormulaEvaluator supports Excel escaped double-quotes, postfix percentage %, and cross-sheet/nested named ranges", () => {
    const ws = new Workspace({actor: "formula-pro-tester"});
    try {
        const s1 = ws.createUnit({id: "sheet-rates", kind: "sheet", title: "Rates"}) as SheetUnit;
        const s2 = ws.createUnit({id: "sheet-calc", kind: "sheet", title: "Calc"}) as SheetUnit;

        s1.setCell(0, 0, {value: 2000}); // A1
        s1.setCell(0, 1, {formula: "=BASE_AMOUNT * 15%"}); // B1 -> uses workbook named range on another sheet + postfix %

        s2.setCell(0, 0, {formula: '=" Quote: ""BaroCSS"" "'}); // Escaped ""
        s2.setCell(0, 1, {formula: "=Rates!B1 + (50 + 50)%"});  // 300 + 1 = 301
        s2.setCell(0, 2, {formula: "=SELF_CYCLE"});             // Self-referential named range -> #CYCLE!

        const ev = new SafeFormulaEvaluator(s2, {
            sheets: {Rates: s1, Calc: s2},
            namedRanges: {
                RAW_CELL: "Rates!A1",
                BASE_AMOUNT: "RAW_CELL",
                SELF_CYCLE: "SELF_CYCLE",
            },
        });

        assert.equal(ev.evaluateCell(0, 0), ' Quote: "BaroCSS" ');
        assert.equal(ev.evaluateCell(0, 1), 301);
        assert.equal(ev.evaluateCell(0, 2), "#CYCLE!");
    } finally {
        ws.dispose({discardHistory: true});
    }
});
