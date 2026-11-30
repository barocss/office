import assert from "node:assert/strict";
import {execFileSync} from "node:child_process";
import {dirname, resolve} from "node:path";
import test from "node:test";
import {fileURLToPath} from "node:url";
import {Workspace} from "@barocss/office-core";
import {parseValidationRule, serializeValidationRule, validateCellValue} from "@barocss/office-sheet";
import {createOffice} from "@barocss/office-sdk";

test("Univer-parity v0.3: Named Ranges, Fluent RangeFacade, Data Validation Lint, and Agent Skill CLI", () => {
    const ws = new Workspace({actor: "ai_agent"});
    ws.createUnit({id: "sheet-kpi", kind: "sheet", title: "KPI"});
    const office = createOffice(ws);
    const sheet = office.sheet("sheet-kpi");

    // 1. Fluent RangeFacade + Named Ranges
    sheet.range("A1:D1").setValues([["제품", "매출", "검수", "상태"]]).setStyle({bold: true, fill: "#f1f5f9"});
    sheet.range("A2:D4").setValues([
        ["Docs", 48_000_000, true, "초과 달성"],
        ["Sheets", 35_000_000, false, "진행 중"],
        ["Sync", 62_000_000, true, "잘못된 상태"],
    ]);
    sheet.range("C2:C4").setValidation({type: "checkbox"});
    sheet.range("D2:D4").setValidation({type: "list", options: ["초과 달성", "진행 중", "미달"]});
    sheet.range("B2:B4").setValidation({type: "number", min: 0, max: 100_000_000});

    sheet.defineNamedRange("Q4_REV", "B2:B4");
    sheet.setCell("B5", "=SUM(Q4_REV)");
    assert.equal(sheet.evaluateCell("B5"), 145_000_000);
    assert.deepEqual(sheet.range("B2:B4").getValues(), [[48_000_000], [35_000_000], [62_000_000]]);

    // 2. Data Validation round-trip + Linter violation detection
    const encoded = serializeValidationRule({type: "list", options: ["초과 달성", "진행 중", "미달"]});
    const decoded = parseValidationRule(encoded);
    assert.deepEqual(decoded, {type: "list", options: ["초과 달성", "진행 중", "미달"]});
    assert.equal(validateCellValue("초과 달성", decoded).valid, true);
    assert.equal(validateCellValue("잘못된 상태", decoded).valid, false);

    const lint = sheet.lint();
    const violation = lint.issues.find(i => i.code === "SHEET_VALIDATION_VIOLATION");
    assert.ok(violation, "Linter should detect SHEET_VALIDATION_VIOLATION on D4");
    assert.equal(violation.location, "D4");

    // Fix D4 -> violation disappears
    sheet.setCell("D4", "초과 달성");
    const lintAfter = sheet.lint();
    assert.equal(lintAfter.issues.filter(i => i.code === "SHEET_VALIDATION_VIOLATION").length, 0);

    // 3. Bundled Portable Agent Skill CLI (`skill show`)
    const cliPath = resolve(dirname(fileURLToPath(import.meta.url)), "../dist/cli.js");
    const skillOut = execFileSync(process.execPath, [cliPath, "skill", "show"], {encoding: "utf8"});
    assert.ok(skillOut.includes("name: barocss-office"));
    assert.ok(skillOut.includes("worktree_create"));
    assert.ok(skillOut.includes("SHEET_VALIDATION_VIOLATION"));
});
