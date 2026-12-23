import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {startOfficeServer} from "../src/server.ts";

test("Track Y-6 HTTP MCP automation_run parity: unitId filter, nested payload.answers, db.upsert_record persistence, notebook.run_all & bindings.sync Hub commit", async () => {
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "barocss-mcp-auto-y6-"));
    const srv = await startOfficeServer({
        dataDir: tmpDir,
        storage: "sqlite",
        authMode: "none",
        apiKey: "admin-secret",
        agentTokens: [{token: "editor-tok", actor: "builder-agent", role: "editor"}],
        port: 0,
    });
    try {
        const invokeMcp = async <T = unknown>(tool: string, args: Record<string, unknown>): Promise<T> => {
            const res = await fetch(`${srv.url}/api/mcp`, {
                method: "POST",
                headers: {
                    "content-type": "application/json",
                    authorization: "Bearer editor-tok",
                },
                body: JSON.stringify({
                    jsonrpc: "2.0",
                    id: 1,
                    method: "tools/call",
                    params: {name: "office_invoke", arguments: {tool, arguments: args}},
                }),
            });
            assert.equal(res.status, 200);
            const body = (await res.json()) as {result: {content: Array<{text: string}>}};
            return JSON.parse(body.result.content[0]!.text) as T;
        };

        // 1. Seed sheet-q4-rev (used by default Notebook template) + a Notebook cell querying `db-escalations` + bound Doc
        await invokeMcp("sheet_set_range", {
            unitId: "sheet-q4-rev",
            cells: {
                A1: "제품군",
                B1: "Q4 매출 (원)",
                C1: "목표 대비",
                A2: "Enterprise",
                B2: 145000000,
                C2: "초과 달성",
            },
        });
        await invokeMcp("notebook_add_cell", {
            unitId: "nb-esc",
            id: "c-count",
            name: "esc_total",
            type: "sql",
            source: 'SELECT COUNT(*) AS cnt FROM "db-escalations"',
        });
        await invokeMcp("wiki_create_page", {
            unitId: "doc-live-kpi",
            title: "Escalation Summary",
            body: "Total escalations: {{nb-esc!esc_total.cnt}}",
        });

        // 2. Create automation rule scoped to unitId: "form-csat" with nested condition on answers.rating < 4
        await invokeMcp("automation_create", {
            name: "CSAT Escalation Pipeline",
            trigger: {
                kind: "form.submitted",
                unitId: "form-csat",
                conditions: [{field: "rating", op: "lt", value: 4}],
            },
            actions: [
                {
                    type: "db.upsert_record",
                    dbUnitId: "db-escalations",
                    values: {
                        "c-title": "Escalated: {{payload.customer}} ({{payload.rating}}/5)",
                        "c-status": "진행 중",
                    },
                },
                {
                    type: "notebook.run_all",
                    notebookUnitId: "nb-esc",
                },
                {
                    type: "bindings.sync",
                    unitId: "doc-live-kpi",
                },
            ],
        });

        // 3. Emit event for DIFFERENT form unitId ("form-other") -> must NOT fire!
        const wrongUnitRun = await invokeMcp<{logs: unknown[]}>("automation_run", {
            triggerKind: "form.submitted",
            payload: {unitId: "form-other", answers: {customer: "Ignored", rating: 1}},
        });
        assert.equal(wrongUnitRun.logs.length, 0);

        // 4. Emit matching event with nested `answers: {customer, rating}` -> must execute all 3 actions & persist to Hub!
        const matchedRun = await invokeMcp<{
            logs: Array<{ok: boolean; actionResults: Array<{type: string; ok: boolean; detail: string}>}>;
        }>("automation_run", {
            triggerKind: "form.submitted",
            payload: {unitId: "form-csat", answers: {customer: "김민수", rating: 2}},
        });
        assert.equal(matchedRun.logs.length, 1);
        assert.equal(matchedRun.logs[0]!.ok, true, JSON.stringify(matchedRun.logs[0]));
        assert.equal(matchedRun.logs[0]!.actionResults.length, 3);

        // 5. Verify Database record actually persisted with interpolated values (not empty!)
        const dbState = await invokeMcp<{spec: {records: Array<{values: Record<string, unknown>}>}}>("db_get", {
            unitId: "db-escalations",
        });
        assert.equal(dbState.spec.records.length, 1);
        assert.equal(dbState.spec.records[0]!.values["c-title"], "Escalated: 김민수 (2/5)");

        // 6. Verify Doc live binding was refreshed and committed back to Server Hub!
        const docSlice = await invokeMcp<{slice: unknown}>("unit_read_slice", {unitId: "doc-live-kpi"});
        const docJson = JSON.stringify(docSlice);
        assert.ok(
            docJson.includes("=> 1}}"),
            `Expected refreshed binding '{{nb-esc!esc_total.cnt => 1}}' in Hub doc, got: ${docJson}`,
        );
    } finally {
        await srv.close();
        fs.rmSync(tmpDir, {recursive: true, force: true});
    }
});
