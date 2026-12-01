import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {syncCrossUnitBindings} from "./binding.js";
import {DatabaseFacade} from "./database.js";
import {MultiAgentCoordinator} from "./multi-agent.js";
import {NotebookFacade} from "./notebook.js";

export type AutomationTriggerKind =
    | "form.submitted"
    | "db.record_updated"
    | "sheet.cell_changed"
    | "manual";

export type AutomationCondition = {
    field: string;
    op: "equals" | "contains" | "gt" | "lt";
    value: string | number | boolean;
};

export type AutomationAction =
    | {type: "notebook.run_all"; notebookUnitId: string}
    | {type: "bindings.sync"; unitId?: string}
    | {type: "db.upsert_record"; dbUnitId: string; values: Record<string, unknown>}
    | {type: "collab.add_comment"; unitId: string; author?: string; body: string}
    | {type: "webhook.post"; url: string; dryRun?: boolean};

export type AutomationRule = {
    id: string;
    name: string;
    enabled: boolean;
    trigger: {
        kind: AutomationTriggerKind;
        unitId?: string;
        conditions?: AutomationCondition[];
    };
    actions: AutomationAction[];
    createdAt: string;
    lastRunAt?: string;
    runCount: number;
};

export type AutomationRunLog = {
    id: string;
    ruleId: string;
    ruleName: string;
    triggerKind: AutomationTriggerKind;
    payload: Record<string, unknown>;
    timestamp: string;
    ok: boolean;
    actionResults: Array<{type: string; ok: boolean; detail: string}>;
};

const AUTOMATIONS_STORE_KEY = Symbol.for("barocss.office.automations.store.v1");
const MAX_RUN_LOGS = 500;
const PAYLOAD_TOKEN_RE = /\{\{\s*payload\.([a-zA-Z0-9_.-]+)\s*\}\}/g;
const FULL_PAYLOAD_TOKEN_RE = /^\{\{\s*payload\.([a-zA-Z0-9_.-]+)\s*\}\}$/;

function getAutomationStoreMap(): WeakMap<Workspace, WorkspaceAutomationEngine> {
    const g = globalThis as unknown as Record<symbol, WeakMap<Workspace, WorkspaceAutomationEngine> | undefined>;
    if (!g[AUTOMATIONS_STORE_KEY]) {
        g[AUTOMATIONS_STORE_KEY] = new WeakMap<Workspace, WorkspaceAutomationEngine>();
    }
    return g[AUTOMATIONS_STORE_KEY]!;
}

function resolvePayloadField(payload: Record<string, unknown>, rawPath: string): unknown {
    const trimmed = rawPath.trim();
    if (!trimmed) return undefined;

    const cleanPath =
        trimmed.startsWith("payload.") && !Object.prototype.hasOwnProperty.call(payload, "payload")
            ? trimmed.slice("payload.".length)
            : trimmed;

    if (Object.prototype.hasOwnProperty.call(payload, cleanPath)) {
        return payload[cleanPath];
    }

    const walk = (root: unknown, segments: string[]): unknown => {
        let cur: unknown = root;
        for (const seg of segments) {
            if (cur === null || cur === undefined || typeof cur !== "object") return undefined;
            cur = (cur as Record<string, unknown>)[seg];
        }
        return cur;
    };

    const segments = cleanPath.split(".").filter(Boolean);
    if (segments.length > 1) {
        const nested = walk(payload, segments);
        if (nested !== undefined) return nested;
    }

    // Convenience fallback for form submissions (`payload.answers`) and db updates (`payload.values`)
    if (payload.answers && typeof payload.answers === "object" && !Array.isArray(payload.answers)) {
        const fromAnswers = walk(payload.answers, segments);
        if (fromAnswers !== undefined) return fromAnswers;
    }
    if (payload.values && typeof payload.values === "object" && !Array.isArray(payload.values)) {
        const fromValues = walk(payload.values, segments);
        if (fromValues !== undefined) return fromValues;
    }

    return undefined;
}

function evaluateCondition(cond: AutomationCondition, payload: Record<string, unknown>): boolean {
    const raw = resolvePayloadField(payload, cond.field);
    const op = cond.op as string;

    if (op === "equals") {
        if (Array.isArray(raw)) {
            return raw.some(item => String(item) === String(cond.value));
        }
        if (typeof cond.value === "boolean") {
            if (typeof raw === "string") {
                const lower = raw.trim().toLowerCase();
                if (lower === "true" || lower === "1") return cond.value === true;
                if (lower === "false" || lower === "0") return cond.value === false;
            }
            return Boolean(raw) === cond.value;
        }
        if (typeof cond.value === "number") {
            if (raw === null || raw === undefined || raw === "") return false;
            return Number(raw) === cond.value;
        }
        return String(raw ?? "") === String(cond.value);
    }

    if (op === "contains") {
        const needle = String(cond.value).toLowerCase();
        if (Array.isArray(raw)) {
            return raw.some(item => String(item).toLowerCase().includes(needle));
        }
        return String(raw ?? "").toLowerCase().includes(needle);
    }

    if (op === "gt" || op === "lt" || op === "gte" || op === "lte") {
        if (raw === null || raw === undefined || raw === "") return false;
        const numLeft = typeof raw === "number" ? raw : Number(raw);
        const numRight = typeof cond.value === "number" ? cond.value : Number(cond.value);
        if (
            typeof raw !== "boolean" &&
            typeof cond.value !== "boolean" &&
            Number.isFinite(numLeft) &&
            Number.isFinite(numRight)
        ) {
            if (op === "gt") return numLeft > numRight;
            if (op === "lt") return numLeft < numRight;
            if (op === "gte") return numLeft >= numRight;
            return numLeft <= numRight;
        }
        const strLeft = String(raw);
        const strRight = String(cond.value);
        if (op === "gt") return strLeft > strRight;
        if (op === "lt") return strLeft < strRight;
        if (op === "gte") return strLeft >= strRight;
        return strLeft <= strRight;
    }

    return false;
}

function interpolateString(template: string, payload: Record<string, unknown>): string {
    return template.replace(PAYLOAD_TOKEN_RE, (_match, path: string) => {
        const val = resolvePayloadField(payload, path);
        if (val === null || val === undefined) return "";
        if (Array.isArray(val)) return val.map(v => String(v ?? "")).join(", ");
        return String(val);
    });
}

function interpolateValue(value: unknown, payload: Record<string, unknown>): unknown {
    if (typeof value === "string") {
        const exact = FULL_PAYLOAD_TOKEN_RE.exec(value);
        if (exact) {
            const resolved = resolvePayloadField(payload, exact[1]);
            return resolved !== undefined ? resolved : "";
        }
        return interpolateString(value, payload);
    }
    if (Array.isArray(value)) {
        return value.map(item => interpolateValue(item, payload));
    }
    if (value && typeof value === "object") {
        const out: Record<string, unknown> = {};
        for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
            out[k] = interpolateValue(v, payload);
        }
        return out;
    }
    return value;
}

/**
 * Declarative Workspace Automation & Event Trigger Engine.
 * Evaluates event rules (`form.submitted`, `db.record_updated`, `sheet.cell_changed`, `manual`)
 * and orchestrates cross-unit actions across Databases, Notebooks, Live Bindings, Collab Comments, and Webhooks.
 */
export class WorkspaceAutomationEngine {
    readonly workspace: Workspace;
    private readonly rules: AutomationRule[] = [];
    private readonly logs: AutomationRunLog[] = [];

    constructor(workspace: Workspace) {
        this.workspace = workspace;
    }

    listRules(): AutomationRule[] {
        return this.rules.map(r => structuredClone(r));
    }

    createRule(
        input: Omit<AutomationRule, "id" | "createdAt" | "runCount" | "enabled"> & {
            id?: string;
            enabled?: boolean;
        },
    ): AutomationRule {
        const id = input.id?.trim() || `rule-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
        const rule: AutomationRule = {
            id,
            name: input.name.trim() || "Untitled Automation",
            enabled: input.enabled ?? true,
            trigger: {
                kind: input.trigger.kind,
                ...(input.trigger.unitId ? {unitId: input.trigger.unitId} : {}),
                ...(input.trigger.conditions?.length
                    ? {conditions: input.trigger.conditions.map(c => ({...c}))}
                    : {}),
            },
            actions: structuredClone(input.actions),
            createdAt: new Date().toISOString(),
            ...(input.lastRunAt ? {lastRunAt: input.lastRunAt} : {}),
            runCount: 0,
        };

        const existingIdx = this.rules.findIndex(r => r.id === id);
        if (existingIdx >= 0) {
            this.rules[existingIdx] = rule;
        } else {
            this.rules.push(rule);
        }
        return structuredClone(rule);
    }

    setRuleEnabled(ruleId: string, enabled: boolean): AutomationRule | null {
        const found = this.rules.find(r => r.id === ruleId);
        if (!found) return null;
        found.enabled = Boolean(enabled);
        return structuredClone(found);
    }

    deleteRule(ruleId: string): boolean {
        const idx = this.rules.findIndex(r => r.id === ruleId);
        if (idx < 0) return false;
        this.rules.splice(idx, 1);
        return true;
    }

    async emit(
        triggerKind: AutomationTriggerKind,
        payload: Record<string, unknown> = {},
    ): Promise<AutomationRunLog[]> {
        const safePayload = structuredClone(payload ?? {});
        const matched = this.rules.filter(rule => {
            if (!rule.enabled) return false;
            if (rule.trigger.kind !== triggerKind) return false;
            if (rule.trigger.unitId) {
                const payloadUnitId =
                    typeof safePayload.unitId === "string" ? safePayload.unitId : "";
                if (payloadUnitId !== rule.trigger.unitId) return false;
            }
            if (rule.trigger.conditions && rule.trigger.conditions.length > 0) {
                for (const cond of rule.trigger.conditions) {
                    if (!evaluateCondition(cond, safePayload)) return false;
                }
            }
            return true;
        });

        const runLogs: AutomationRunLog[] = [];
        for (const rule of matched) {
            runLogs.push(await this.executeRule(rule, triggerKind, safePayload));
        }
        return runLogs;
    }

    async runRule(
        ruleId: string,
        payload: Record<string, unknown> = {},
    ): Promise<AutomationRunLog> {
        const rule = this.rules.find(r => r.id === ruleId);
        if (!rule) {
            throw new Error(`Automation rule not found: ${ruleId}`);
        }
        return this.executeRule(rule, "manual", structuredClone(payload ?? {}));
    }

    listLogs(limit?: number): AutomationRunLog[] {
        const slice =
            typeof limit === "number" && Number.isFinite(limit) && limit >= 0
                ? this.logs.slice(0, Math.floor(limit))
                : this.logs;
        return slice.map(l => structuredClone(l));
    }

    private async executeRule(
        rule: AutomationRule,
        triggerKind: AutomationTriggerKind,
        payload: Record<string, unknown>,
    ): Promise<AutomationRunLog> {
        const timestamp = new Date().toISOString();
        const actionResults: Array<{type: string; ok: boolean; detail: string}> = [];

        for (const action of rule.actions) {
            try {
                const result = await this.executeAction(rule, action, triggerKind, payload, timestamp);
                actionResults.push(result);
            } catch (err) {
                actionResults.push({
                    type: action.type,
                    ok: false,
                    detail: err instanceof Error ? err.message : String(err),
                });
            }
        }

        rule.lastRunAt = timestamp;
        rule.runCount += 1;

        const log: AutomationRunLog = {
            id: `run-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
            ruleId: rule.id,
            ruleName: rule.name,
            triggerKind,
            payload: structuredClone(payload),
            timestamp,
            ok: actionResults.every(r => r.ok),
            actionResults,
        };

        this.logs.unshift(log);
        if (this.logs.length > MAX_RUN_LOGS) {
            this.logs.length = MAX_RUN_LOGS;
        }
        return structuredClone(log);
    }

    private async executeAction(
        rule: AutomationRule,
        action: AutomationAction,
        triggerKind: AutomationTriggerKind,
        payload: Record<string, unknown>,
        timestamp: string,
    ): Promise<{type: string; ok: boolean; detail: string}> {
        if (action.type === "notebook.run_all") {
            const notebookUnitId = interpolateString(action.notebookUnitId, payload);
            const unit = this.workspace.openUnit(notebookUnitId);
            if (!(unit instanceof DocUnit) || unit.kind !== "notebook") {
                throw new Error(`Unit ${notebookUnitId} is not a Notebook DocUnit`);
            }
            const nb = new NotebookFacade(this.workspace, unit);
            const results = nb.runAll();
            const errors = results.filter(r => r.outputKind === "error");
            return {
                type: action.type,
                ok: errors.length === 0,
                detail:
                    errors.length === 0
                        ? `Executed ${results.length} cells in ${notebookUnitId}`
                        : `Executed ${results.length} cells in ${notebookUnitId} (${errors.length} error(s): ${errors[0].error ?? "failed"})`,
            };
        }

        if (action.type === "bindings.sync") {
            const targetUnitId = action.unitId ? interpolateString(action.unitId, payload) : undefined;
            const report = syncCrossUnitBindings(this.workspace, targetUnitId);
            return {
                type: action.type,
                ok: report.errorCount === 0,
                detail: `Synced ${report.updatedCount}/${report.totalBindings} bindings${targetUnitId ? ` in ${targetUnitId}` : ""}${report.errorCount > 0 ? ` (${report.errorCount} error(s))` : ""}`,
            };
        }

        if (action.type === "db.upsert_record") {
            const dbUnitId = interpolateString(action.dbUnitId, payload);
            if (!this.workspace.getUnitMeta(dbUnitId)) {
                this.workspace.createUnit({id: dbUnitId, kind: "database", title: dbUnitId});
            }
            const unit = this.workspace.openUnit(dbUnitId);
            if (!(unit instanceof DocUnit) || unit.kind !== "database") {
                throw new Error(`Unit ${dbUnitId} is not a Database DocUnit`);
            }
            const db = new DatabaseFacade(this.workspace, unit);
            const interpolatedValues = interpolateValue(action.values, payload) as Record<string, unknown>;
            const record = db.upsertRecord({
                values: interpolatedValues,
                updatedBy: `automation:${rule.id}`,
            });
            return {
                type: action.type,
                ok: true,
                detail: `Upserted record ${record.id} in ${dbUnitId}`,
            };
        }

        if (action.type === "collab.add_comment") {
            const targetUnitId = interpolateString(action.unitId, payload);
            const body = interpolateString(action.body, payload);
            const author = action.author ? interpolateString(action.author, payload) : "automation-engine";
            const coord = new MultiAgentCoordinator(this.workspace);
            const comment = coord.addComment({
                unitId: targetUnitId,
                target: `automation:${rule.id}`,
                author: author.trim() || "automation-engine",
                body,
            });
            return {
                type: action.type,
                ok: true,
                detail: `Added comment ${comment.id} on ${targetUnitId}${comment.mentions.length > 0 ? ` (mentions: ${comment.mentions.map(m => `@${m}`).join(", ")})` : ""}`,
            };
        }

        if (action.type === "webhook.post") {
            const url = interpolateString(action.url, payload);
            if (action.dryRun) {
                return {
                    type: action.type,
                    ok: true,
                    detail: `[dry-run] POST ${url} (${Object.keys(payload).length} payload keys)`,
                };
            }
            const response = await fetch(url, {
                method: "POST",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({
                    ruleId: rule.id,
                    ruleName: rule.name,
                    triggerKind,
                    payload,
                    timestamp,
                }),
            });
            return {
                type: action.type,
                ok: response.ok,
                detail: `POST ${url} -> HTTP ${response.status}`,
            };
        }

        throw new Error(`Unsupported automation action: ${String((action as {type?: unknown}).type)}`);
    }
}

export function getAutomationEngine(workspace: Workspace): WorkspaceAutomationEngine {
    const map = getAutomationStoreMap();
    let engine = map.get(workspace);
    if (!engine) {
        engine = new WorkspaceAutomationEngine(workspace);
        map.set(workspace, engine);
    }
    return engine;
}
