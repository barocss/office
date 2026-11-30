import assert from "node:assert/strict";
import test from "node:test";
import {
    SafeFormulaEvaluator,
    colIndexToLabel,
    formatCellValue,
    parseCellRef,
    parseDelimitedGrid,
    sheetToCsv,
    sheetsToXlsxBytes,
    shiftFormulaReferences,
    xlsxBytesToCellPatches,
} from "@doc-office/view-sheet";
import {SheetUnit, Workspace} from "@doc-office/workspace-core";

test("SafeFormulaEvaluator computes SUM, AVERAGE, MAX, MIN, COUNT, IF, and arithmetic safely", () => {
    const ws = new Workspace({actor: "sheet-tester"});
    const sheet = ws.createUnit({id: "sheet-formula", kind: "sheet", title: "KPI"}) as SheetUnit;

    sheet.setCell(1, 1, {value: 48000}); // B2
    sheet.setCell(2, 1, {value: 35000}); // B3
    sheet.setCell(3, 1, {value: 62000}); // B4

    sheet.setCell(4, 1, {formula: "=SUM(B2:B4)"});               // B5 -> 145000
    sheet.setCell(5, 1, {formula: "=ROUND(AVERAGE(B2:B4), 1)"}); // B6 -> 48333.3
    sheet.setCell(6, 1, {formula: "=IF(B5 > 100000, \"Target Met\", \"Miss\")"}); // B7
    sheet.setCell(7, 1, {formula: "=MAX(B2:B4) - MIN(B2:B4)"});  // B8 -> 27000
    sheet.setCell(8, 1, {formula: "=10 / 0"});                   // B9 -> #DIV/0!

    const ev = new SafeFormulaEvaluator(sheet);
    assert.equal(ev.evaluateCell(4, 1), 145000);
    assert.equal(ev.evaluateCell(5, 1), 48333.3);
    assert.equal(ev.evaluateCell(6, 1), "Target Met");
    assert.equal(ev.evaluateCell(7, 1), 27000);
    assert.equal(ev.evaluateCell(8, 1), "#DIV/0!");

    // Cycle detection
    sheet.setCell(10, 0, {formula: "=B11 + 1"}); // A11
    sheet.setCell(10, 1, {formula: "=A11 + 1"}); // B11
    const evCycle = new SafeFormulaEvaluator(sheet);
    assert.equal(evCycle.evaluateCell(10, 0), "#CYCLE!");

    assert.equal(colIndexToLabel(0), "A");
    assert.equal(colIndexToLabel(26), "AA");
    assert.deepEqual(parseCellRef("B4"), {row: 3, col: 1});

    ws.dispose();
});

test("Sheets v2: SUMIF, COUNTIF, VLOOKUP, MEDIAN, IFERROR, &, ^, formatting, AutoFill ref shift, and CSV I/O", () => {
    const ws = new Workspace({actor: "sheet-v2-tester"});
    const sheet = ws.createUnit({id: "sheet-v2", kind: "sheet", title: "Sheets v2"}) as SheetUnit;

    sheet.setCell(0, 0, {value: "Product", bold: true});
    sheet.setCell(0, 1, {value: "Revenue", bold: true});
    sheet.setCell(1, 0, {value: "Docs"});
    sheet.setCell(1, 1, {value: 48000, numberFormat: "currency"});
    sheet.setCell(2, 0, {value: "Sheets"});
    sheet.setCell(2, 1, {value: 35000, numberFormat: "currency"});
    sheet.setCell(3, 0, {value: "Sync"});
    sheet.setCell(3, 1, {value: 62000, numberFormat: "currency"});

    sheet.setCell(4, 1, {formula: '=SUMIF(B2:B4, ">=40000")'});         // 110000
    sheet.setCell(5, 1, {formula: '=COUNTIF(B2:B4, ">=40000") & "건"'}); // "2건"
    sheet.setCell(6, 1, {formula: '=VLOOKUP("Sheets", A2:B4, 2)'});     // 35000
    sheet.setCell(7, 1, {formula: "=MEDIAN(B2:B4)"});                   // 48000
    sheet.setCell(8, 1, {formula: '=IFERROR(10/0, "Safe")'});           // "Safe"
    sheet.setCell(9, 1, {formula: "=2^5"});                             // 32

    const ev = new SafeFormulaEvaluator(sheet);
    assert.equal(ev.evaluateCell(4, 1), 110000);
    assert.equal(ev.evaluateCell(5, 1), "2건");
    assert.equal(ev.evaluateCell(6, 1), 35000);
    assert.equal(ev.evaluateCell(7, 1), 48000);
    assert.equal(ev.evaluateCell(8, 1), "Safe");
    assert.equal(ev.evaluateCell(9, 1), 32);

    // Number formatting
    assert.equal(formatCellValue(48000, "currency"), "₩48,000");
    assert.equal(formatCellValue(0.331, "percent"), "33.1%");
    assert.equal(formatCellValue(12.5, "usd"), "$12.50");

    // Relative formula shifting (AutoFill) respecting $ absolute anchors
    assert.equal(shiftFormulaReferences("=B2/$B$5 + C2", 2, 0), "=B4/$B$5 + C4");
    assert.equal(shiftFormulaReferences("=SUM($A1:B1)", 1, 1), "=SUM($A2:C2)");

    // CSV round-trip
    const csv = sheetToCsv(sheet, 10, 4);
    assert(csv.includes("Product,Revenue"));
    assert(csv.includes("Docs,48000"));
    const parsed = parseDelimitedGrid("A,B\n\"Hello, World\",123");
    assert.deepEqual(parsed, [
        ["A", "B"],
        ["Hello, World", "123"],
    ]);

    ws.dispose();
});

test("Sheets v3: XLSX multi-sheet OpenXML round-trip (formulas + merged cells) and conditional formatting schema", async () => {
    const ws = new Workspace({actor: "sheet-v3-tester"});
    const s1 = ws.createUnit({id: "sheet-v3-a", kind: "sheet", title: "Summary"}) as SheetUnit;
    const s2 = ws.createUnit({id: "sheet-v3-b", kind: "sheet", title: "Details"}) as SheetUnit;

    // Merged title banner A1:B1 + data + formula + conditional format
    s1.setCell(0, 0, {value: "Q4 Summary", bold: true, mergeRows: 1, mergeCols: 2});
    s1.setCell(0, 1, {mergedBy: "0:0"});
    s1.setCell(1, 0, {value: "Docs"});
    s1.setCell(1, 1, {value: 50000, condFormat: "databar"});
    s1.setCell(2, 0, {value: "Total"});
    s1.setCell(2, 1, {formula: "=SUM(B2:B2)", condFormat: "heat"});
    s2.setCell(0, 0, {value: "Detail Note"});

    const bytes = sheetsToXlsxBytes([
        {name: "Summary", unit: s1},
        {name: "Details", unit: s2},
    ]);
    // Standard ZIP signature PK\x03\x04
    assert.equal(bytes[0], 0x50);
    assert.equal(bytes[1], 0x4b);
    assert.equal(bytes[2], 0x03);
    assert.equal(bytes[3], 0x04);

    // Import back into a fresh SheetUnit
    const patches = await xlsxBytesToCellPatches(bytes);
    const reSheet = ws.createUnit({id: "sheet-v3-re", kind: "sheet", title: "Reimported"}) as SheetUnit;
    for (const p of patches) reSheet.setCell(p.row, p.col, p.patch);

    assert.equal(reSheet.getCell(0, 0).value, "Q4 Summary");
    assert.equal(reSheet.getCell(0, 0).mergeCols, 2);
    assert.equal(reSheet.getCell(0, 1).mergedBy, "0:0");
    assert.equal(reSheet.getCell(1, 1).value, 50000);
    assert.equal(reSheet.getCell(2, 1).formula, "=SUM(B2:B2)");
    assert.equal(new SafeFormulaEvaluator(reSheet).evaluateCell(2, 1), 50000);

    ws.dispose();
});
