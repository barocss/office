import assert from "node:assert/strict";
import test from "node:test";
import {SheetUnit} from "@barocss/office-core";
import {SafeFormulaEvaluator} from "../dist/index.js";

test("Sheets v6: XLOOKUP, IFS, SWITCH, SUMPRODUCT, COUNTIFS, AVERAGEIFS, TEXTJOIN, SUBSTITUTE & Date fns", () => {
    const sheet = new SheetUnit({id: "sheet-v6", actor: "tester"});
    sheet.setCell(0, 0, {value: "제품"});
    sheet.setCell(0, 1, {value: "단가"});
    sheet.setCell(0, 2, {value: "수량"});
    sheet.setCell(0, 3, {value: "지역"});

    sheet.setCell(1, 0, {value: "Docs"});
    sheet.setCell(1, 1, {value: 100});
    sheet.setCell(1, 2, {value: 4});
    sheet.setCell(1, 3, {value: "KR"});

    sheet.setCell(2, 0, {value: "Sheets"});
    sheet.setCell(2, 1, {value: 200});
    sheet.setCell(2, 2, {value: 3});
    sheet.setCell(2, 3, {value: "KR"});

    sheet.setCell(3, 0, {value: "Slides"});
    sheet.setCell(3, 1, {value: 150});
    sheet.setCell(3, 2, {value: 2});
    sheet.setCell(3, 3, {value: "US"});

    sheet.setCell(4, 0, {formula: '=XLOOKUP("Sheets", A2:A4, B2:B4, 0)'});
    sheet.setCell(4, 1, {formula: '=XLOOKUP("Unknown", A2:A4, B2:B4, "N/A")'});
    sheet.setCell(4, 2, {formula: "=SUMPRODUCT(B2:B4, C2:C4)"});
    sheet.setCell(4, 3, {formula: '=COUNTIFS(D2:D4, "KR", B2:B4, ">=150")'});

    sheet.setCell(5, 0, {formula: '=AVERAGEIFS(B2:B4, D2:D4, "KR")'});
    sheet.setCell(5, 1, {formula: '=IFS(B2>150, "High", B2>=100, "Mid", TRUE, "Low")'});
    sheet.setCell(5, 2, {formula: '=SWITCH(D4, "KR", "한국", "US", "미국", "기타")'});
    sheet.setCell(5, 3, {formula: '=TEXTJOIN(", ", TRUE, A2:A4)'});

    sheet.setCell(6, 0, {formula: '=SUBSTITUTE("BaroCSS-Old-Office", "Old-", "")'});
    sheet.setCell(6, 1, {formula: '=PROPER("barocss office suite")'});
    sheet.setCell(6, 2, {formula: "=DATE(2026, 12, 1)"});
    sheet.setCell(6, 3, {formula: "=YEAR(C7) + MONTH(C7) + DAY(C7)"});

    sheet.setCell(7, 0, {formula: "=ROUND(STDEV(B2:B4), 2)"});
    sheet.setCell(7, 1, {formula: "=ROUNDUP(12.341, 2)"});
    sheet.setCell(7, 2, {formula: "=ISNUMBER(B2)"});
    sheet.setCell(7, 3, {formula: "=ISERROR(1/0)"});

    const ev = new SafeFormulaEvaluator(sheet);
    assert.equal(ev.evaluateCell(4, 0), 200);
    assert.equal(ev.evaluateCell(4, 1), "N/A");
    assert.equal(ev.evaluateCell(4, 2), 1300); // 400 + 600 + 300
    assert.equal(ev.evaluateCell(4, 3), 1);
    assert.equal(ev.evaluateCell(5, 0), 150);
    assert.equal(ev.evaluateCell(5, 1), "Mid");
    assert.equal(ev.evaluateCell(5, 2), "미국");
    assert.equal(ev.evaluateCell(5, 3), "Docs, Sheets, Slides");
    assert.equal(ev.evaluateCell(6, 0), "BaroCSS-Office");
    assert.equal(ev.evaluateCell(6, 1), "Barocss Office Suite");
    assert.equal(ev.evaluateCell(6, 2), "2026-12-01");
    assert.equal(ev.evaluateCell(6, 3), 2039);
    assert.equal(ev.evaluateCell(7, 0), 50);
    assert.equal(ev.evaluateCell(7, 1), 12.35);
    assert.equal(ev.evaluateCell(7, 2), true);
    assert.equal(ev.evaluateCell(7, 3), true);
});

test("v1.1.0: 1,000x52 large-grid SUM/AVERAGE and AA..AZ column addressing", () => {
    const unit = new SheetUnit({id: "sheet-1000", actor: "qa", rows: 1000, columns: 52});
    let expectedSum = 0;
    for (let i = 1; i <= 500; i++) {
        const v = i * 1000;
        expectedSum += v;
        unit.setCell(i, 0, {value: `SKU-${String(i).padStart(4, "0")}`});
        unit.setCell(i, 1, {value: v});
    }
    unit.setCell(501, 1, {formula: "=SUM(B2:B501)"});
    unit.setCell(502, 1, {formula: "=AVERAGE(B2:B501)"});
    // Column Z (25), AA (26), AZ (51)
    unit.setCell(499, 25, {value: 42});
    unit.setCell(499, 26, {formula: "=Z500*2"});
    unit.setCell(999, 51, {formula: "=AA500+16"});

    const ev = new SafeFormulaEvaluator(unit);
    assert.equal(ev.evaluateCell(501, 1), expectedSum);
    assert.equal(ev.evaluateCell(502, 1), expectedSum / 500);
    assert.equal(ev.evaluateCell(499, 26), 84);
    assert.equal(ev.evaluateCell(999, 51), 100);
});
