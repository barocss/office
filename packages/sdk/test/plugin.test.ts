import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {createOffice} from "../dist/index.js";
import type {OfficePlugin} from "../dist/index.js";

test("OfficeSDK Plugin API: custom formulas, custom lint rules, domain tools & setup lifecycle", async () => {
    const ws = new Workspace({actor: "plugin-ws"});
    ws.createUnit({id: "doc-policy", kind: "doc", title: "보안 정책 문서"});
    ws.createUnit({id: "sheet-fin", kind: "sheet", title: "재무 시뮬레이션"});

    const office = createOffice(ws);
    let setupCalled = 0;

    const financePlugin: OfficePlugin = {
        name: "barocss-finance-pack",
        version: "1.2.0",
        description: "Custom financial formulas, compliance lint, and KPI summary tool",
        setup() {
            setupCalled += 1;
        },
        formulas: {
            MARGIN: ([rev, cost]) => {
                const r = Number(rev ?? 0);
                const c = Number(cost ?? 0);
                if (!r) return 0;
                return Math.round(((r - c) / r) * 1000) / 10;
            },
            KRW_VAT: ([amount]) => Math.round(Number(amount ?? 0) * 0.1),
        },
        lintRules: [
            ({kind, unitId, office: sdk}) => {
                if (kind !== "doc") return [];
                const text = sdk.doc(unitId).readText();
                if (!text.includes("SECRET-KEY")) return [];
                return [
                    {
                        unitId,
                        kind: "doc",
                        severity: "error",
                        code: "PLUGIN_SECRET_LEAK",
                        message: "문서에 민감한 SECRET-KEY 문자열이 포함되어 있습니다.",
                        location: "document",
                    },
                ];
            },
        ],
        tools: [
            {
                name: "finance_margin_check",
                description: "Evaluates cell formula and returns margin verdict",
                inputSchema: {type: "object", properties: {sheetId: {type: "string"}, ref: {type: "string"}}},
                execute: (args, sdk) => {
                    const sheetId = String(args.sheetId ?? "");
                    const ref = String(args.ref ?? "D2");
                    const margin = Number(sdk.sheet(sheetId).evaluateCell(ref));
                    return {margin, healthy: margin >= 30};
                },
            },
        ],
    };

    office.use(financePlugin).use(financePlugin); // deduplicated!
    assert.equal(setupCalled, 1);
    assert.equal(office.listPlugins().length, 1);
    assert.equal(office.listPlugins()[0].formulaCount, 2);
    assert.equal(office.listPlugins()[0].lintRuleCount, 1);
    assert.equal(office.listPlugins()[0].toolCount, 1);

    // 1. Custom formulas evaluate cleanly in SheetFacade & lintSheetUnit without false #NAME?
    const sheet = office.sheet("sheet-fin");
    sheet.setTable("A1", ["항목", "매출", "원가", "마진율(%)", "부가세"], [
        ["Enterprise", 100000000, 62000000, "=MARGIN(B2, C2)", "=KRW_VAT(B2)"],
    ]);
    assert.equal(sheet.evaluateCell("D2"), 38);
    assert.equal(sheet.evaluateCell("E2"), 10000000);
    const sheetLint = office.lintUnit("sheet-fin");
    assert.equal(sheetLint.ok, true, `Expected clean sheet lint, got: ${JSON.stringify(sheetLint.issues)}`);

    // 2. Custom lint rule detects violation in Doc
    office.doc("doc-policy").appendSection({
        heading: "내부 배포 메모",
        body: "임시 토큰: SECRET-KEY-9991",
    });
    const docLint = office.lintUnit("doc-policy");
    assert.equal(docLint.ok, false);
    assert.ok(docLint.issues.some(i => i.code === "PLUGIN_SECRET_LEAK"));

    // 3. Custom plugin tool invocation
    const tools = office.listPluginTools();
    assert.equal(tools.length, 1);
    assert.equal(tools[0].name, "finance_margin_check");
    const verdict = (await office.invokePluginTool("finance_margin_check", {
        sheetId: "sheet-fin",
        ref: "D2",
    })) as {margin: number; healthy: boolean};
    assert.equal(verdict.margin, 38);
    assert.equal(verdict.healthy, true);
});
