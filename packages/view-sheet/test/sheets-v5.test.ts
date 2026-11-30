import assert from "node:assert/strict";
import test from "node:test";
import {SheetUnit} from "@barocss/office-core";
import {
    SafeFormulaEvaluator,
    extractFormulaReferences,
    parseSparklineValue,
} from "@barocss/office-sheet";

test("Sheets v5: cross-sheet formulas, quoted Korean sheet names, cycle detection, SPARKLINE, and ref highlights", () => {
    const rev = new SheetUnit({id: "rev", actor: "human"});
    rev.setCell(0, 0, {value: "월"});
    rev.setCell(0, 1, {value: "매출"});
    rev.setCell(1, 0, {value: "10월"});
    rev.setCell(1, 1, {value: 45_000_000});
    rev.setCell(2, 0, {value: "11월"});
    rev.setCell(2, 1, {value: 52_000_000});
    rev.setCell(3, 0, {value: "12월"});
    rev.setCell(3, 1, {value: 68_000_000});

    const summary = new SheetUnit({id: "summary", actor: "human"});
    summary.setCell(0, 0, {formula: "=SUM('매출 데이터'!B2:B4)"});
    summary.setCell(0, 1, {formula: "=rev!B4 - rev!B2"});
    summary.setCell(0, 2, {formula: '=VLOOKUP("11월", rev!A2:B4, 2)'});
    summary.setCell(0, 3, {formula: '=SPARKLINE(rev!B2:B4, "line")'});
    summary.setCell(0, 4, {formula: '=SPARKLINE(rev!B2:B4, "bar")'});

    const sheets = {"매출 데이터": rev, rev, summary};
    const ev = new SafeFormulaEvaluator(summary, {sheets});

    assert.equal(ev.evaluateCell(0, 0), 165_000_000);
    assert.equal(ev.evaluateCell(0, 1), 23_000_000);
    assert.equal(ev.evaluateCell(0, 2), 52_000_000);

    const lineSpark = parseSparklineValue(ev.evaluateCell(0, 3));
    assert.ok(lineSpark);
    assert.equal(lineSpark.type, "line");
    assert.deepEqual(lineSpark.values, [45_000_000, 52_000_000, 68_000_000]);

    const barSpark = parseSparklineValue(ev.evaluateCell(0, 4));
    assert.ok(barSpark);
    assert.equal(barSpark.type, "bar");
    assert.equal(barSpark.values.length, 3);

    // Cross-sheet cycle detection
    rev.setCell(5, 0, {formula: "=summary!A6"});
    summary.setCell(5, 0, {formula: "=rev!A6"});
    const evCycle = new SafeFormulaEvaluator(summary, {sheets});
    assert.equal(evCycle.evaluateCell(5, 0), "#CYCLE!");

    // Formula reference extraction for colored Canvas highlights
    const refs = extractFormulaReferences("=SUM(B2:B4) + C2 + '매출 데이터'!B3");
    assert.equal(refs.length, 3);
    assert.equal(refs[0].ref, "B2:B4");
    assert.deepEqual(refs[0].start, {row: 1, col: 1});
    assert.deepEqual(refs[0].end, {row: 3, col: 1});
    assert.equal(refs[1].ref, "C2");
    assert.equal(refs[2].sheet, "매출 데이터");
});
