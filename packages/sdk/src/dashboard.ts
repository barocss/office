import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {resolveSheetBinding} from "./binding.js";
import type {LintIssue, UnitLintReport} from "./lint.js";

export type DashboardWidgetKind = "kpi" | "bar_chart" | "line_chart" | "table" | "status";
export type DashboardStatusTone = "ok" | "warn" | "danger" | "neutral";

export interface DashboardHeader {
    title: string;
    description: string;
    refreshSec: number;
}

export interface DashboardChartPoint {
    label: string;
    value: number;
}

export interface DashboardWidgetRecord {
    id: string;
    kind: DashboardWidgetKind;
    title: string;
    colSpan: number;
    value: string;
    delta: string;
    sourceUnitId?: string;
    sourceRef?: string;
    data: DashboardChartPoint[];
    statusTone: DashboardStatusTone;
}

export interface DashboardResolvedWidget extends DashboardWidgetRecord {
    resolvedValue: string;
    bindingError?: string;
}

export interface DashboardSpec {
    header: DashboardHeader;
    widgets: DashboardWidgetRecord[];
}

function parseDataSafe(raw: unknown): DashboardChartPoint[] {
    if (typeof raw !== "string" || !raw.trim()) return [];
    try {
        const parsed = JSON.parse(raw);
        if (!Array.isArray(parsed)) return [];
        return parsed.map(item => ({
            label: String((item as Record<string, unknown>)?.label ?? ""),
            value: Number((item as Record<string, unknown>)?.value ?? 0) || 0,
        }));
    } catch {
        return [];
    }
}

/**
 * Collaborative CRDT Facade for Real-Time KPI & Analytics Dashboards.
 */
export class DashboardFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "dashboard", title: unitId}) as DocUnit;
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
        let hdr = children.find(n => n.type === "dash-header");
        if (!hdr) {
            hdr = {
                type: "dash-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    description: "",
                    refreshSec: 30,
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): DashboardSpec {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "dash-header");
        const ha = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const widgets: DashboardWidgetRecord[] = [];

        for (const node of children) {
            if (node.type !== "dash-widget") continue;
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            const id = String(a.widgetId ?? "").trim();
            if (!id) continue;
            widgets.push({
                id,
                kind: (typeof a.kind === "string" ? a.kind : "kpi") as DashboardWidgetKind,
                title: typeof a.title === "string" && a.title ? a.title : id,
                colSpan: typeof a.colSpan === "number" ? Math.max(1, Math.min(12, a.colSpan)) : 4,
                value: typeof a.value === "string" ? a.value : "",
                delta: typeof a.delta === "string" ? a.delta : "",
                ...(typeof a.sourceUnitId === "string" && a.sourceUnitId ? {sourceUnitId: a.sourceUnitId} : {}),
                ...(typeof a.sourceRef === "string" && a.sourceRef ? {sourceRef: a.sourceRef} : {}),
                data: parseDataSafe(a.dataJson),
                statusTone: (typeof a.statusTone === "string" ? a.statusTone : "ok") as DashboardStatusTone,
            });
        }

        return {
            header: {
                title: typeof ha.title === "string" && ha.title ? ha.title : this.unit.id,
                description: typeof ha.description === "string" ? ha.description : "",
                refreshSec: typeof ha.refreshSec === "number" ? ha.refreshSec : 30,
            },
            widgets,
        };
    }

    setHeader(patch: Partial<DashboardHeader>): DashboardHeader {
        const children = this.readChildren();
        const hdr = this.ensureHeader(children);
        hdr.attrs = {
            ...(hdr.attrs ?? {}),
            ...(patch.title !== undefined ? {title: patch.title} : {}),
            ...(patch.description !== undefined ? {description: patch.description} : {}),
            ...(patch.refreshSec !== undefined ? {refreshSec: patch.refreshSec} : {}),
        };
        this.replaceChildren(children);
        return this.getSpec().header;
    }

    upsertWidget(input: {
        id?: string;
        kind: DashboardWidgetKind;
        title: string;
        colSpan?: number;
        value?: string;
        delta?: string;
        sourceUnitId?: string;
        sourceRef?: string;
        data?: DashboardChartPoint[];
        statusTone?: DashboardStatusTone;
    }): DashboardWidgetRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "dash-widget").length;
        const id = input.id?.trim() || `w-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "dash-widget" && String((n.attrs as Record<string, unknown> | undefined)?.widgetId ?? "") === id,
        );
        const nodeJson: NodeJSON = {
            type: "dash-widget",
            attrs: {
                widgetId: id,
                kind: input.kind,
                title: input.title,
                colSpan: Math.max(1, Math.min(12, Math.round(input.colSpan ?? (input.kind === "kpi" ? 4 : 6)))),
                value: input.value ?? "",
                delta: input.delta ?? "",
                sourceUnitId: input.sourceUnitId ?? "",
                sourceRef: input.sourceRef ?? "",
                dataJson: JSON.stringify(input.data ?? []),
                statusTone: input.statusTone ?? "ok",
            },
        };
        if (existingIdx >= 0) children[existingIdx] = nodeJson;
        else children.push(nodeJson);
        this.replaceChildren(children);
        return this.getSpec().widgets.find(w => w.id === id)!;
    }

    removeWidget(widgetId: string): boolean {
        const children = this.readChildren();
        const next = children.filter(
            n => !(n.type === "dash-widget" && (n.attrs as Record<string, unknown> | undefined)?.widgetId === widgetId),
        );
        if (next.length === children.length) return false;
        this.replaceChildren(next);
        return true;
    }

    resolveWidgets(): DashboardResolvedWidget[] {
        const spec = this.getSpec();
        return spec.widgets.map(w => {
            if (w.sourceUnitId && w.sourceRef) {
                const res = resolveSheetBinding(this.workspace, w.sourceUnitId, w.sourceRef);
                if (!res.error) {
                    return {...w, resolvedValue: res.value || w.value};
                }
                return {...w, resolvedValue: w.value || "#REF!", bindingError: res.error};
            }
            return {...w, resolvedValue: w.value};
        });
    }

    lint(): UnitLintReport {
        const resolved = this.resolveWidgets();
        const issues: LintIssue[] = [];
        for (const w of resolved) {
            if (w.bindingError) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "DASH_BROKEN_BINDING",
                    location: w.id,
                    message: `Widget "${w.title}" failed to resolve ${w.sourceUnitId}!${w.sourceRef}: ${w.bindingError}`,
                });
            }
            if ((w.kind === "bar_chart" || w.kind === "line_chart") && w.data.length === 0) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "DASH_EMPTY_CHART",
                    location: w.id,
                    message: `Chart widget "${w.title}" has no data points.`,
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
