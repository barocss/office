import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {LintIssue, UnitLintReport} from "./lint.js";

export type IssueStatus = "backlog" | "todo" | "in_progress" | "in_review" | "done";
export type IssuePriority = "urgent" | "high" | "medium" | "low";
export type SprintStatus = "planned" | "active" | "completed";

export interface IssueTrackerHeader {
    title: string;
    projectKey: string;
    description: string;
}

export interface IssueSprintRecord {
    id: string;
    name: string;
    goal: string;
    startDate: string;
    endDate: string;
    status: SprintStatus;
}

export interface IssueItemRecord {
    id: string;
    key: string;
    title: string;
    status: IssueStatus;
    priority: IssuePriority;
    assignee: string;
    sprintId: string;
    labels: string[];
    points: number;
    blockedBy: string;
    description: string;
}

export interface IssueTrackerSpec {
    header: IssueTrackerHeader;
    sprints: IssueSprintRecord[];
    issues: IssueItemRecord[];
}

function parseLabels(raw: unknown): string[] {
    if (typeof raw !== "string" || !raw.trim()) return [];
    try {
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) ? parsed.map(x => String(x)).filter(Boolean) : [];
    } catch {
        return [];
    }
}

/**
 * Collaborative CRDT Facade for Issue Tracking (Kanban Board, Sprints, Backlog, Blockers).
 */
export class IssueTrackerFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "issue", title: unitId}) as DocUnit;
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
        let hdr = children.find(n => n.type === "issue-header");
        if (!hdr) {
            hdr = {
                type: "issue-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    projectKey: "OFF",
                    description: "",
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): IssueTrackerSpec {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "issue-header");
        const ha = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const sprints: IssueSprintRecord[] = [];
        const issues: IssueItemRecord[] = [];

        for (const node of children) {
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            if (node.type === "issue-sprint") {
                const id = String(a.sprintId ?? "").trim();
                if (!id) continue;
                sprints.push({
                    id,
                    name: typeof a.name === "string" && a.name ? a.name : id,
                    goal: typeof a.goal === "string" ? a.goal : "",
                    startDate: typeof a.startDate === "string" ? a.startDate : "",
                    endDate: typeof a.endDate === "string" ? a.endDate : "",
                    status: (typeof a.status === "string" ? a.status : "active") as SprintStatus,
                });
            } else if (node.type === "issue-item") {
                const id = String(a.issueId ?? "").trim();
                if (!id) continue;
                issues.push({
                    id,
                    key: typeof a.key === "string" && a.key ? a.key : id,
                    title: typeof a.title === "string" && a.title ? a.title : id,
                    status: (typeof a.status === "string" ? a.status : "todo") as IssueStatus,
                    priority: (typeof a.priority === "string" ? a.priority : "medium") as IssuePriority,
                    assignee: typeof a.assignee === "string" ? a.assignee : "",
                    sprintId: typeof a.sprintId === "string" ? a.sprintId : "",
                    labels: parseLabels(a.labelsJson),
                    points: typeof a.points === "number" ? a.points : 2,
                    blockedBy: typeof a.blockedBy === "string" ? a.blockedBy : "",
                    description: typeof a.description === "string" ? a.description : "",
                });
            }
        }

        return {
            header: {
                title: typeof ha.title === "string" && ha.title ? ha.title : this.unit.id,
                projectKey: typeof ha.projectKey === "string" && ha.projectKey ? ha.projectKey : "OFF",
                description: typeof ha.description === "string" ? ha.description : "",
            },
            sprints,
            issues,
        };
    }

    setHeader(patch: Partial<IssueTrackerHeader>): IssueTrackerHeader {
        const children = this.readChildren();
        const hdr = this.ensureHeader(children);
        hdr.attrs = {
            ...(hdr.attrs ?? {}),
            ...(patch.title !== undefined ? {title: patch.title} : {}),
            ...(patch.projectKey !== undefined ? {projectKey: patch.projectKey} : {}),
            ...(patch.description !== undefined ? {description: patch.description} : {}),
        };
        this.replaceChildren(children);
        return this.getSpec().header;
    }

    upsertSprint(input: {
        id?: string;
        name: string;
        goal?: string;
        startDate?: string;
        endDate?: string;
        status?: SprintStatus;
    }): IssueSprintRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "issue-sprint").length;
        const id = input.id?.trim() || `sprint-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "issue-sprint" && String((n.attrs as Record<string, unknown> | undefined)?.sprintId ?? "") === id,
        );
        const sprintJson: NodeJSON = {
            type: "issue-sprint",
            attrs: {
                sprintId: id,
                name: input.name,
                goal: input.goal ?? "",
                startDate: input.startDate ?? "",
                endDate: input.endDate ?? "",
                status: input.status ?? "active",
            },
        };
        if (existingIdx >= 0) children[existingIdx] = sprintJson;
        else children.push(sprintJson);
        this.replaceChildren(children);
        return this.getSpec().sprints.find(s => s.id === id)!;
    }

    upsertIssue(input: {
        id?: string;
        key?: string;
        title: string;
        status?: IssueStatus;
        priority?: IssuePriority;
        assignee?: string;
        sprintId?: string;
        labels?: string[];
        points?: number;
        blockedBy?: string;
        description?: string;
    }): IssueItemRecord {
        const children = this.readChildren();
        const hdr = this.ensureHeader(children);
        const projectKey = String((hdr.attrs as Record<string, unknown> | undefined)?.projectKey ?? "OFF");
        const count = children.filter(n => n.type === "issue-item").length;
        const id = input.id?.trim() || `iss-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "issue-item" && String((n.attrs as Record<string, unknown> | undefined)?.issueId ?? "") === id,
        );
        const prev = existingIdx >= 0 ? ((children[existingIdx].attrs ?? {}) as Record<string, unknown>) : {};
        const itemJson: NodeJSON = {
            type: "issue-item",
            attrs: {
                issueId: id,
                key: input.key ?? (typeof prev.key === "string" && prev.key ? prev.key : `${projectKey}-${count + 1}`),
                title: input.title,
                status: input.status ?? (typeof prev.status === "string" ? prev.status : "todo"),
                priority: input.priority ?? (typeof prev.priority === "string" ? prev.priority : "medium"),
                assignee: input.assignee ?? (typeof prev.assignee === "string" ? prev.assignee : ""),
                sprintId: input.sprintId ?? (typeof prev.sprintId === "string" ? prev.sprintId : ""),
                labelsJson: JSON.stringify(input.labels ?? parseLabels(prev.labelsJson)),
                points: input.points ?? (typeof prev.points === "number" ? prev.points : 2),
                blockedBy: input.blockedBy ?? (typeof prev.blockedBy === "string" ? prev.blockedBy : ""),
                description: input.description ?? (typeof prev.description === "string" ? prev.description : ""),
            },
        };
        if (existingIdx >= 0) children[existingIdx] = itemJson;
        else children.push(itemJson);
        this.replaceChildren(children);
        return this.getSpec().issues.find(i => i.id === id)!;
    }

    moveStatus(issueId: string, status: IssueStatus): IssueItemRecord | null {
        const children = this.readChildren();
        const idx = children.findIndex(
            n => n.type === "issue-item" && String((n.attrs as Record<string, unknown> | undefined)?.issueId ?? "") === issueId,
        );
        if (idx < 0) return null;
        children[idx].attrs = {...(children[idx].attrs ?? {}), status};
        this.replaceChildren(children);
        return this.getSpec().issues.find(i => i.id === issueId) ?? null;
    }

    removeIssue(issueId: string): boolean {
        const children = this.readChildren();
        const next = children.filter(
            n => !(n.type === "issue-item" && String((n.attrs as Record<string, unknown> | undefined)?.issueId ?? "") === issueId),
        );
        if (next.length === children.length) return false;
        this.replaceChildren(next);
        return true;
    }

    lint(): UnitLintReport {
        const spec = this.getSpec();
        const issues: LintIssue[] = [];
        const byId = new Map(spec.issues.map(i => [i.id, i]));
        const byKey = new Map(spec.issues.map(i => [i.key, i]));

        for (const item of spec.issues) {
            if (item.priority === "urgent" && !item.assignee.trim() && item.status !== "done") {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "ISSUE_UNASSIGNED_URGENT",
                    location: item.key,
                    message: `Urgent issue ${item.key} ("${item.title}") has no assignee.`,
                });
            }
            if (item.blockedBy.trim()) {
                const blocker = byId.get(item.blockedBy) ?? byKey.get(item.blockedBy);
                if (!blocker) {
                    issues.push({
                        unitId: this.unit.id,
                        kind: "doc",
                        severity: "error",
                        code: "ISSUE_MISSING_BLOCKER",
                        location: item.key,
                        message: `Issue ${item.key} is blocked by unknown issue "${item.blockedBy}".`,
                    });
                } else if (blocker.id === item.id) {
                    issues.push({
                        unitId: this.unit.id,
                        kind: "doc",
                        severity: "error",
                        code: "ISSUE_SELF_BLOCKED",
                        location: item.key,
                        message: `Issue ${item.key} cannot block itself.`,
                    });
                } else if (item.status === "in_progress" && blocker.status !== "done") {
                    issues.push({
                        unitId: this.unit.id,
                        kind: "doc",
                        severity: "warning",
                        code: "ISSUE_IN_PROGRESS_WHILE_BLOCKED",
                        location: item.key,
                        message: `Issue ${item.key} is in_progress while blocker ${blocker.key} is still ${blocker.status}.`,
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

    exportMarkdown(): string {
        const spec = this.getSpec();
        const lines = [
            `# ${spec.header.title} (${spec.header.projectKey})`,
            "",
            "| Key | Title | Status | Priority | Assignee | Points |",
            "|---|---|---|---|---|---:|",
        ];
        for (const item of spec.issues) {
            lines.push(
                `| ${item.key} | ${item.title.replace(/\|/g, "\\|")} | ${item.status} | ${item.priority} | ${item.assignee || "-"} | ${item.points} |`,
            );
        }
        return `${lines.join("\n")}\n`;
    }
}
