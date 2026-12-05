import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {LintIssue, UnitLintReport} from "./lint.js";

export type ScheduleItemKind = "event" | "task" | "milestone";

export interface ScheduleHeader {
    title: string;
    timezone: string;
    description: string;
}

export interface ScheduleItemRecord {
    id: string;
    title: string;
    kind: ScheduleItemKind;
    startDate: string;
    endDate: string;
    owner: string;
    track: string;
    color: string;
    progress: number;
    dependsOn: string;
    notes: string;
}

export interface ScheduleSpec {
    header: ScheduleHeader;
    items: ScheduleItemRecord[];
}

function toIcsDate(isoDate: string): string {
    return isoDate.replace(/-/g, "").slice(0, 8) || "20261207";
}

function escapeIcs(raw: string): string {
    return raw.replace(/\\/g, "\\\\").replace(/\n/g, "\\n").replace(/,/g, "\\,").replace(/;/g, "\\;");
}

/**
 * Collaborative CRDT Facade for Schedules (Calendar Events, Gantt Tasks, Milestones).
 */
export class ScheduleFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "schedule", title: unitId}) as DocUnit;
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
        let hdr = children.find(n => n.type === "schedule-header");
        if (!hdr) {
            hdr = {
                type: "schedule-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    timezone: "Asia/Seoul",
                    description: "",
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): ScheduleSpec {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "schedule-header");
        const ha = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const items: ScheduleItemRecord[] = [];

        for (const node of children) {
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            if (node.type === "schedule-item") {
                const id = String(a.itemId ?? "").trim();
                if (!id) continue;
                items.push({
                    id,
                    title: typeof a.title === "string" && a.title ? a.title : id,
                    kind: (typeof a.kind === "string" ? a.kind : "task") as ScheduleItemKind,
                    startDate: typeof a.startDate === "string" && a.startDate ? a.startDate : "2026-12-07",
                    endDate: typeof a.endDate === "string" && a.endDate ? a.endDate : "2026-12-09",
                    owner: typeof a.owner === "string" ? a.owner : "",
                    track: typeof a.track === "string" && a.track ? a.track : "Engineering",
                    color: typeof a.color === "string" && a.color ? a.color : "#2563eb",
                    progress: typeof a.progress === "number" ? a.progress : 0,
                    dependsOn: typeof a.dependsOn === "string" ? a.dependsOn : "",
                    notes: typeof a.notes === "string" ? a.notes : "",
                });
            }
        }

        items.sort((a, b) => a.startDate.localeCompare(b.startDate) || a.id.localeCompare(b.id));

        return {
            header: {
                title: typeof ha.title === "string" && ha.title ? ha.title : this.unit.id,
                timezone: typeof ha.timezone === "string" && ha.timezone ? ha.timezone : "Asia/Seoul",
                description: typeof ha.description === "string" ? ha.description : "",
            },
            items,
        };
    }

    setHeader(patch: Partial<ScheduleHeader>): ScheduleHeader {
        const children = this.readChildren();
        const hdr = this.ensureHeader(children);
        hdr.attrs = {
            ...(hdr.attrs ?? {}),
            ...(patch.title !== undefined ? {title: patch.title} : {}),
            ...(patch.timezone !== undefined ? {timezone: patch.timezone} : {}),
            ...(patch.description !== undefined ? {description: patch.description} : {}),
        };
        this.replaceChildren(children);
        return this.getSpec().header;
    }

    upsertItem(input: {
        id?: string;
        title: string;
        kind?: ScheduleItemKind;
        startDate: string;
        endDate?: string;
        owner?: string;
        track?: string;
        color?: string;
        progress?: number;
        dependsOn?: string;
        notes?: string;
    }): ScheduleItemRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "schedule-item").length;
        const id = input.id?.trim() || `sch-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "schedule-item" && String((n.attrs as Record<string, unknown> | undefined)?.itemId ?? "") === id,
        );
        const prev = existingIdx >= 0 ? ((children[existingIdx].attrs ?? {}) as Record<string, unknown>) : {};
        const endDate = input.endDate ?? (input.kind === "milestone" ? input.startDate : typeof prev.endDate === "string" && prev.endDate ? prev.endDate : input.startDate);
        const itemJson: NodeJSON = {
            type: "schedule-item",
            attrs: {
                itemId: id,
                title: input.title,
                kind: input.kind ?? (typeof prev.kind === "string" ? prev.kind : "task"),
                startDate: input.startDate,
                endDate,
                owner: input.owner ?? (typeof prev.owner === "string" ? prev.owner : ""),
                track: input.track ?? (typeof prev.track === "string" && prev.track ? prev.track : "Engineering"),
                color: input.color ?? (typeof prev.color === "string" && prev.color ? prev.color : "#2563eb"),
                progress: input.progress ?? (typeof prev.progress === "number" ? prev.progress : 0),
                dependsOn: input.dependsOn ?? (typeof prev.dependsOn === "string" ? prev.dependsOn : ""),
                notes: input.notes ?? (typeof prev.notes === "string" ? prev.notes : ""),
            },
        };
        if (existingIdx >= 0) children[existingIdx] = itemJson;
        else children.push(itemJson);
        this.replaceChildren(children);
        return this.getSpec().items.find(i => i.id === id)!;
    }

    removeItem(itemId: string): boolean {
        const children = this.readChildren();
        const next = children.filter(
            n => !(n.type === "schedule-item" && String((n.attrs as Record<string, unknown> | undefined)?.itemId ?? "") === itemId),
        );
        if (next.length === children.length) return false;
        this.replaceChildren(next);
        return true;
    }

    lint(): UnitLintReport {
        const spec = this.getSpec();
        const issues: LintIssue[] = [];
        const byId = new Map(spec.items.map(i => [i.id, i]));

        for (const item of spec.items) {
            if (item.endDate < item.startDate) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "SCHEDULE_INVALID_RANGE",
                    location: item.id,
                    message: `Item "${item.title}" ends (${item.endDate}) before it starts (${item.startDate}).`,
                });
            }
            if (item.dependsOn.trim()) {
                const dep = byId.get(item.dependsOn);
                if (!dep) {
                    issues.push({
                        unitId: this.unit.id,
                        kind: "doc",
                        severity: "error",
                        code: "SCHEDULE_MISSING_DEPENDENCY",
                        location: item.id,
                        message: `Item "${item.title}" depends on missing item "${item.dependsOn}".`,
                    });
                } else if (item.startDate < dep.endDate) {
                    issues.push({
                        unitId: this.unit.id,
                        kind: "doc",
                        severity: "warning",
                        code: "SCHEDULE_DEPENDENCY_INVERSION",
                        location: item.id,
                        message: `Item "${item.title}" starts (${item.startDate}) before dependency "${dep.title}" ends (${dep.endDate}).`,
                    });
                }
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

    exportIcs(): string {
        const spec = this.getSpec();
        const lines = [
            "BEGIN:VCALENDAR",
            "VERSION:2.0",
            "PRODID:-//BaroCSS Office//Schedule//EN",
            `X-WR-CALNAME:${escapeIcs(spec.header.title)}`,
            `X-WR-TIMEZONE:${escapeIcs(spec.header.timezone)}`,
        ];
        for (const item of spec.items) {
            lines.push("BEGIN:VEVENT");
            lines.push(`UID:${item.id}@barocss-office`);
            lines.push(`DTSTART;VALUE=DATE:${toIcsDate(item.startDate)}`);
            lines.push(`DTEND;VALUE=DATE:${toIcsDate(item.endDate)}`);
            lines.push(`SUMMARY:${escapeIcs(item.title)}`);
            if (item.notes || item.owner) {
                const desc = [item.owner ? `Owner: ${item.owner}` : "", item.notes].filter(Boolean).join(" | ");
                lines.push(`DESCRIPTION:${escapeIcs(desc)}`);
            }
            lines.push("END:VEVENT");
        }
        lines.push("END:VCALENDAR");
        return `${lines.join("\r\n")}\r\n`;
    }
}
