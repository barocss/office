import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import {fileURLToPath, pathToFileURL} from "node:url";
import {build} from "esbuild";
import {DocUnit, Workspace} from "@barocss/office-core";
import {DatabaseFacade, NotebookFacade, createOffice} from "../dist/index.js";
import type * as AutomationsModule from "../src/automations.ts";

let cachedAutomationsMod: typeof AutomationsModule | null = null;

async function loadAutomationsModule(): Promise<typeof AutomationsModule> {
    if (cachedAutomationsMod) return cachedAutomationsMod;

    // Use built dist/index.js once automations is re-exported from src/index.ts
    const distSdk = (await import("../dist/index.js")) as Record<string, unknown>;
    if (
        typeof distSdk.WorkspaceAutomationEngine === "function" &&
        typeof distSdk.getAutomationEngine === "function"
    ) {
        cachedAutomationsMod = distSdk as unknown as typeof AutomationsModule;
        return cachedAutomationsMod;
    }

    // Fallback: bundle src/automations.ts on the fly (sibling .js imports -> .ts)
    const testDir = path.dirname(fileURLToPath(import.meta.url));
    const entry = path.resolve(testDir, "../src/automations.ts");
    const tmpOut = path.resolve(
        testDir,
        `../dist/.tmp-automations-${process.pid}-${Date.now().toString(36)}.mjs`,
    );
    await build({
        entryPoints: [entry],
        outfile: tmpOut,
        bundle: true,
        format: "esm",
        platform: "node",
        target: "es2023",
        packages: "external",
    });
    try {
        cachedAutomationsMod = (await import(pathToFileURL(tmpOut).href)) as typeof AutomationsModule;
        return cachedAutomationsMod;
    } finally {
        try {
            fs.unlinkSync(tmpOut);
        } catch {
            // Best-effort cleanup
        }
    }
}

test("v1.6.0: WorkspaceAutomationEngine executes multi-action form.submitted rule end-to-end", async () => {
    const {getAutomationEngine} = await loadAutomationsModule();

    const ws = new Workspace({actor: "owner"});
    const office = createOffice(ws);

    // 1. Seed Database unit for follow-up tickets
    const dbUnit = ws.createUnit({id: "db-followups", kind: "database", title: "고객 후속 조치"}) as DocUnit;
    const db = new DatabaseFacade(ws, dbUnit);
    db.ensureInitialized();

    // 2. Seed Notebook unit that queries db-followups and computes follow-up count
    const nbUnit = ws.createUnit({id: "nb-support", kind: "notebook", title: "지원 지표 노트북"}) as DocUnit;
    const nb = new NotebookFacade(ws, nbUnit);
    nb.setHeader({title: "지원 지표 노트북", description: "자동화 후속 조치 집계"});
    // Remove default sample cells and add clean cells referencing db-followups
    for (const c of nb.getSpec().cells) {
        nb.removeCell(c.id);
    }
    nb.addCell({
        id: "cell-sql-followups",
        name: "followups_sql",
        type: "sql",
        source: "SELECT 제목, 상태, 우선순위 FROM db-followups",
    });
    nb.addCell({
        id: "cell-js-count",
        name: "followup_count",
        type: "js",
        source: "const rows = cells.followups_sql?.rows ?? []; return rows.length;",
    });

    // 3. Seed Doc unit containing a live binding to the notebook cell
    ws.createUnit({id: "doc-exec", kind: "doc", title: "임원 요약 보고서"});
    office.doc("doc-exec").appendSection({
        heading: "고객 지원 현황",
        body: "현재 에스컬레이션된 후속 티켓: {{nb-support!followup_count}}건",
    });

    // 4. Verify WeakMap singleton semantics via getAutomationEngine(ws)
    const engine = getAutomationEngine(ws);
    assert.strictEqual(getAutomationEngine(ws), engine);

    // 5. Create multi-action automation rule: form.submitted with rating <= 3 (op: lt 4)
    const rule = engine.createRule({
        id: "rule-low-nps",
        name: "Low NPS Escalation Pipeline",
        trigger: {
            kind: "form.submitted",
            unitId: "form-nps",
            conditions: [{field: "rating", op: "lt", value: 4}],
        },
        actions: [
            {
                type: "db.upsert_record",
                dbUnitId: "db-followups",
                values: {
                    "c-title": "Follow-up: {{payload.customer}} ({{payload.rating}}/5)",
                    "c-status": "진행 중",
                    "c-owner": "support-agent",
                    "c-priority": "{{payload.rating}}",
                },
            },
            {
                type: "notebook.run_all",
                notebookUnitId: "nb-support",
            },
            {
                type: "bindings.sync",
                unitId: "doc-exec",
            },
            {
                type: "collab.add_comment",
                unitId: "doc-exec",
                author: "nps-automation",
                body: "@support-agent Low rating ({{payload.rating}}/5) from {{payload.customer}}: {{payload.note}}",
            },
            {
                type: "webhook.post",
                url: "https://hooks.example.test/nps/{{payload.unitId}}",
                dryRun: true,
            },
        ],
    });

    assert.equal(rule.id, "rule-low-nps");
    assert.equal(rule.enabled, true);
    assert.equal(rule.runCount, 0);
    assert.equal(engine.listRules().length, 1);

    // 6. Non-matching rating (rating = 5 > 3) should NOT fire
    const skippedHighRating = await engine.emit("form.submitted", {
        unitId: "form-nps",
        rating: 5,
        customer: "Happy User",
        note: "Love it!",
    });
    assert.equal(skippedHighRating.length, 0);
    assert.equal(db.getSpec().records.length, 0);
    assert.equal(engine.listRules()[0].runCount, 0);

    // 7. Non-matching unitId should NOT fire
    const skippedWrongUnit = await engine.emit("form.submitted", {
        unitId: "form-other",
        rating: 1,
        customer: "Other Form",
    });
    assert.equal(skippedWrongUnit.length, 0);
    assert.equal(engine.listRules()[0].runCount, 0);

    // 8. Matching event (rating = 2 <= 3) should execute all 5 actions
    const logs = await engine.emit("form.submitted", {
        unitId: "form-nps",
        rating: 2,
        customer: "Alice Kim",
        note: "Export took too long",
    });

    assert.equal(logs.length, 1);
    const runLog = logs[0];
    assert.equal(runLog.ok, true);
    assert.equal(runLog.ruleId, "rule-low-nps");
    assert.equal(runLog.ruleName, "Low NPS Escalation Pipeline");
    assert.equal(runLog.triggerKind, "form.submitted");
    assert.equal(runLog.actionResults.length, 5);
    assert.ok(runLog.actionResults.every(r => r.ok), `Expected all actions ok: ${JSON.stringify(runLog.actionResults)}`);
    assert.ok(runLog.actionResults[4].detail.includes("[dry-run]"));
    assert.ok(runLog.actionResults[4].detail.includes("https://hooks.example.test/nps/form-nps"));

    // Verify Database record was upserted with interpolated values
    const dbRecords = db.getSpec().records;
    assert.equal(dbRecords.length, 1);
    assert.equal(dbRecords[0].values["c-title"], "Follow-up: Alice Kim (2/5)");
    assert.equal(dbRecords[0].values["c-status"], "진행 중");
    assert.equal(dbRecords[0].values["c-priority"], 2);

    // Verify Notebook executed and cached output = 1
    const countCell = nb.getSpec().cells.find(c => c.name === "followup_count");
    assert.equal(countCell?.outputKind, "scalar");
    assert.equal(countCell?.outputJson, "1");

    // Verify Doc live binding was synced to => 1
    const docText = office.doc("doc-exec").readText();
    assert.ok(
        docText.includes("{{nb-support!followup_count => 1}}"),
        `Expected synced binding in docText, got: ${docText}`,
    );

    // Verify @support-agent handoff comment is visible across chunks via shared Collab store
    const comments = office.collab.listComments({unitId: "doc-exec", mention: "support-agent"});
    assert.equal(comments.length, 1);
    assert.ok(comments[0].body.includes("Alice Kim"));
    assert.ok(comments[0].body.includes("Export took too long"));
    assert.deepEqual(comments[0].mentions, ["support-agent"]);

    // Verify rule metadata updated (runCount & lastRunAt) and logs recorded
    const updatedRule = engine.listRules()[0];
    assert.equal(updatedRule.runCount, 1);
    assert.ok(typeof updatedRule.lastRunAt === "string" && updatedRule.lastRunAt.length > 0);
    assert.equal(engine.listLogs().length, 1);

    // 9. Disable rule -> emit() must skip it
    const disabled = engine.setRuleEnabled("rule-low-nps", false);
    assert.equal(disabled?.enabled, false);
    const logsWhileDisabled = await engine.emit("form.submitted", {
        unitId: "form-nps",
        rating: 1,
        customer: "Ignored While Disabled",
    });
    assert.equal(logsWhileDisabled.length, 0);
    assert.equal(engine.listRules()[0].runCount, 1);
    assert.equal(db.getSpec().records.length, 1);

    // 10. Re-enable rule -> emit() fires again and updates binding to => 2
    const reEnabled = engine.setRuleEnabled("rule-low-nps", true);
    assert.equal(reEnabled?.enabled, true);
    const secondLogs = await engine.emit("form.submitted", {
        unitId: "form-nps",
        rating: 3,
        customer: "Bob Park",
        note: "Need better filters",
    });
    assert.equal(secondLogs.length, 1);
    assert.equal(secondLogs[0].ok, true);
    assert.equal(engine.listRules()[0].runCount, 2);
    assert.equal(db.getSpec().records.length, 2);
    assert.ok(office.doc("doc-exec").readText().includes("{{nb-support!followup_count => 2}}"));

    // 11. Manual runRule() works directly and increments runCount to 3
    const manualLog = await engine.runRule("rule-low-nps", {
        unitId: "form-nps",
        rating: 2,
        customer: "Manual Run",
        note: "Triggered manually",
    });
    assert.equal(manualLog.ok, true);
    assert.equal(manualLog.triggerKind, "manual");
    assert.equal(engine.listRules()[0].runCount, 3);
    assert.equal(engine.listLogs().length, 3);
    assert.equal(engine.listLogs(2).length, 2);
    assert.equal(engine.listLogs(1)[0].id, manualLog.id);

    // 12. deleteRule() removes rule cleanly
    assert.equal(engine.deleteRule("rule-low-nps"), true);
    assert.equal(engine.deleteRule("rule-low-nps"), false);
    assert.equal(engine.listRules().length, 0);
    assert.equal(engine.setRuleEnabled("nonexistent", false), null);
});

test("v1.6.0: WorkspaceAutomationEngine evaluates equals, contains, gt, and nested conditions across trigger kinds", async () => {
    const {getAutomationEngine} = await loadAutomationsModule();

    const ws = new Workspace({actor: "agent"});
    const engine = getAutomationEngine(ws);

    engine.createRule({
        id: "rule-big-deal",
        name: "Big Enterprise Deal Alert",
        trigger: {
            kind: "db.record_updated",
            unitId: "db-crm",
            conditions: [
                {field: "status", op: "equals", value: "Won"},
                {field: "account", op: "contains", value: "enterprise"},
                {field: "amount", op: "gt", value: 10000},
            ],
        },
        actions: [
            {
                type: "webhook.post",
                url: "https://hooks.example.test/deals",
                dryRun: true,
            },
        ],
    });

    // Missing condition (amount <= 10000) -> skip
    const miss1 = await engine.emit("db.record_updated", {
        unitId: "db-crm",
        values: {status: "Won", account: "Acme Enterprise", amount: 9000},
    });
    assert.equal(miss1.length, 0);

    // Wrong trigger kind -> skip
    const miss2 = await engine.emit("sheet.cell_changed", {
        unitId: "db-crm",
        values: {status: "Won", account: "Acme Enterprise", amount: 50000},
    });
    assert.equal(miss2.length, 0);

    // All 3 conditions match (including fallback lookup inside payload.values) -> fires
    const hit = await engine.emit("db.record_updated", {
        unitId: "db-crm",
        values: {status: "Won", account: "Acme Enterprise Corp", amount: 25000},
    });
    assert.equal(hit.length, 1);
    assert.equal(hit[0].ok, true);
    assert.equal(hit[0].ruleId, "rule-big-deal");
});
