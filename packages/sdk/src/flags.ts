import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {LintIssue, UnitLintReport} from "./lint.js";

export interface FlagTargetingRule {
    attribute: string;
    op: "equals" | "in" | "contains";
    value: string | string[];
    serve: boolean;
}

export interface FlagEnvOverride {
    enabled?: boolean;
    rolloutPct?: number;
}

export interface FlagEntryRecord {
    id: string;
    key: string;
    description: string;
    enabled: boolean;
    rolloutPct: number;
    targeting: FlagTargetingRule[];
    envOverrides: Record<string, FlagEnvOverride>;
    owner: string;
    updatedAt: string;
}

export interface FlagsSpec {
    title: string;
    description: string;
    environments: string[];
    flags: FlagEntryRecord[];
}

export interface FlagEvaluationContext {
    env?: string;
    userId?: string;
    attributes?: Record<string, string | number | boolean>;
}

export interface FlagEvaluationResult {
    key: string;
    enabled: boolean;
    reason: "disabled" | "targeting_match" | "rollout_included" | "rollout_excluded" | "not_found";
    bucket?: number;
}

const VALID_FLAG_KEY = /^[a-z][a-z0-9._-]{1,63}$/;

function stableBucket(key: string, userId: string): number {
    const input = `${key}:${userId}`;
    let hash = 2166136261;
    for (let i = 0; i < input.length; i++) {
        hash ^= input.charCodeAt(i);
        hash = Math.imul(hash, 16777619);
    }
    return (hash >>> 0) % 100;
}

function parseJsonSafe<T>(raw: unknown, fallback: T): T {
    if (typeof raw !== "string" || !raw.trim()) return fallback;
    try {
        return JSON.parse(raw) as T;
    } catch {
        return fallback;
    }
}

/**
 * Collaborative CRDT Facade for Feature Flags & Environment Configuration.
 */
export class FlagsFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "flags", title: unitId}) as DocUnit;
        } else {
            this.unit = workspace.requireDocUnit(unitId);
        }
    }

    private readChildren(): NodeJSON[] {
        return structuredClone(this.unit.readModel().children ?? []);
    }

    private replaceChildren(next: NodeJSON[]): void {
        const curLen = this.unit.readModel().children?.length ?? 0;
        this.unit.edit([
            ...(next.length > 0 ? [{op: "insert" as const, at: [0], content: next as never}] : []),
            ...(curLen > 0 ? [{op: "delete" as const, at: [next.length], count: curLen}] : []),
        ]);
    }

    private ensureHeader(children: NodeJSON[]): NodeJSON {
        let hdr = children.find(n => n.type === "flags-header");
        if (!hdr) {
            hdr = {
                type: "flags-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    description: "",
                    environmentsJson: JSON.stringify(["dev", "staging", "prod"]),
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): FlagsSpec {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "flags-header");
        const ha = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const flags: FlagEntryRecord[] = [];
        for (const node of children) {
            if (node.type !== "flag-entry") continue;
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            const id = String(a.flagId ?? "").trim();
            if (!id) continue;
            flags.push({
                id,
                key: String(a.key ?? ""),
                description: typeof a.description === "string" ? a.description : "",
                enabled: Boolean(a.enabled),
                rolloutPct: typeof a.rolloutPct === "number" ? a.rolloutPct : 0,
                targeting: parseJsonSafe<FlagTargetingRule[]>(a.targetingJson, []),
                envOverrides: parseJsonSafe<Record<string, FlagEnvOverride>>(a.envOverridesJson, {}),
                owner: typeof a.owner === "string" ? a.owner : "",
                updatedAt: typeof a.updatedAt === "string" ? a.updatedAt : "",
            });
        }
        return {
            title: typeof ha.title === "string" && ha.title ? ha.title : this.unit.id,
            description: typeof ha.description === "string" ? ha.description : "",
            environments: parseJsonSafe<string[]>(ha.environmentsJson, ["dev", "staging", "prod"]),
            flags,
        };
    }

    upsertFlag(input: {
        id?: string;
        key: string;
        description?: string;
        enabled?: boolean;
        rolloutPct?: number;
        targeting?: FlagTargetingRule[];
        envOverrides?: Record<string, FlagEnvOverride>;
        owner?: string;
    }): FlagEntryRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const flagId = input.id?.trim() || `flag-${input.key.replace(/[^a-z0-9_-]/gi, "-")}`;
        const existingIdx = children.findIndex(
            n =>
                n.type === "flag-entry" &&
                (String((n.attrs as Record<string, unknown> | undefined)?.flagId ?? "") === flagId ||
                    String((n.attrs as Record<string, unknown> | undefined)?.key ?? "") === input.key),
        );
        const prev = existingIdx >= 0 ? ((children[existingIdx].attrs ?? {}) as Record<string, unknown>) : {};
        const rollout =
            input.rolloutPct !== undefined
                ? Math.max(0, Math.min(100, Math.round(input.rolloutPct)))
                : typeof prev.rolloutPct === "number"
                  ? prev.rolloutPct
                  : 0;
        const entryJson: NodeJSON = {
            type: "flag-entry",
            attrs: {
                flagId: typeof prev.flagId === "string" && prev.flagId ? prev.flagId : flagId,
                key: input.key,
                description: input.description ?? (typeof prev.description === "string" ? prev.description : ""),
                enabled: input.enabled ?? Boolean(prev.enabled),
                rolloutPct: rollout,
                targetingJson: JSON.stringify(
                    input.targeting ?? parseJsonSafe<FlagTargetingRule[]>(prev.targetingJson, []),
                ),
                envOverridesJson: JSON.stringify(
                    input.envOverrides ?? parseJsonSafe<Record<string, FlagEnvOverride>>(prev.envOverridesJson, {}),
                ),
                owner: input.owner ?? (typeof prev.owner === "string" ? prev.owner : ""),
                updatedAt: new Date().toISOString(),
            },
        };
        if (existingIdx >= 0) children[existingIdx] = entryJson;
        else children.push(entryJson);
        this.replaceChildren(children);
        return this.getSpec().flags.find(f => f.key === input.key)!;
    }

    evaluate(flagKey: string, ctx: FlagEvaluationContext = {}): FlagEvaluationResult {
        const flag = this.getSpec().flags.find(f => f.key === flagKey);
        if (!flag) return {key: flagKey, enabled: false, reason: "not_found"};

        const override = ctx.env ? flag.envOverrides[ctx.env] : undefined;
        const effectiveEnabled = override?.enabled !== undefined ? override.enabled : flag.enabled;
        const effectiveRollout = override?.rolloutPct !== undefined ? override.rolloutPct : flag.rolloutPct;

        if (!effectiveEnabled) {
            return {key: flagKey, enabled: false, reason: "disabled"};
        }

        const attrs = ctx.attributes ?? {};
        for (const rule of flag.targeting) {
            const raw = attrs[rule.attribute];
            if (raw === undefined) continue;
            const valStr = String(raw);
            const matched =
                rule.op === "equals"
                    ? valStr === String(rule.value)
                    : rule.op === "contains"
                      ? valStr.includes(String(rule.value))
                      : Array.isArray(rule.value) && rule.value.includes(valStr);
            if (matched) {
                return {key: flagKey, enabled: rule.serve, reason: "targeting_match"};
            }
        }

        if (effectiveRollout >= 100) {
            return {key: flagKey, enabled: true, reason: "rollout_included", bucket: 0};
        }
        if (effectiveRollout <= 0) {
            return {key: flagKey, enabled: false, reason: "rollout_excluded"};
        }
        const bucket = stableBucket(flagKey, ctx.userId ?? "anonymous");
        return {
            key: flagKey,
            enabled: bucket < effectiveRollout,
            reason: bucket < effectiveRollout ? "rollout_included" : "rollout_excluded",
            bucket,
        };
    }

    lint(): UnitLintReport {
        const spec = this.getSpec();
        const issues: LintIssue[] = [];
        const seenKeys = new Set<string>();

        for (const flag of spec.flags) {
            if (!VALID_FLAG_KEY.test(flag.key)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "FLAG_INVALID_KEY",
                    location: flag.id,
                    message: `Invalid flag key "${flag.key}" (expected lowercase alphanumeric with ._-).`,
                });
            }
            if (seenKeys.has(flag.key)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "FLAG_DUPLICATE_KEY",
                    location: flag.key,
                    message: `Duplicate feature flag key "${flag.key}".`,
                });
            }
            seenKeys.add(flag.key);

            const prodEnabled = flag.envOverrides.prod?.enabled ?? flag.enabled;
            if (prodEnabled && !flag.owner.trim()) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "FLAG_PROD_UNOWNED",
                    location: flag.key,
                    message: `Production-enabled flag "${flag.key}" has no assigned owner.`,
                });
            }
        }

        const errorCount = issues.filter(i => i.severity === "error").length;
        const warningCount = issues.filter(i => i.severity === "warning").length;
        return {
            unitId: this.unit.id,
            kind: "doc",
            ok: errorCount === 0,
            errorCount,
            warningCount,
            issues,
        };
    }
}
