import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {LintIssue, UnitLintReport} from "./lint.js";

export type DiagramType = "architecture" | "flowchart" | "sequence" | "erd";
export type DiagramDirection = "LR" | "TB";
export type DiagramNodeShape = "box" | "rounded" | "diamond" | "cylinder" | "actor" | "service";
export type DiagramEdgeStyle = "solid" | "dashed" | "bidirectional";

export interface DiagramHeader {
    title: string;
    diagramType: DiagramType;
    direction: DiagramDirection;
    description: string;
}

export interface DiagramNodeRecord {
    id: string;
    label: string;
    shape: DiagramNodeShape;
    group?: string;
    x: number;
    y: number;
    fill: string;
    stroke: string;
}

export interface DiagramEdgeRecord {
    id: string;
    fromNodeId: string;
    toNodeId: string;
    label?: string;
    style: DiagramEdgeStyle;
}

export interface DiagramSpec {
    header: DiagramHeader;
    nodes: DiagramNodeRecord[];
    edges: DiagramEdgeRecord[];
}

function sanitizeMermaidId(raw: string): string {
    return raw.replace(/[^a-zA-Z0-9_]/g, "_") || "node";
}

function escapeMermaidLabel(raw: string): string {
    return raw.replace(/"/g, "'");
}

/**
 * Collaborative CRDT Facade for Architecture, Flowchart, Sequence & ERD Diagrams.
 */
export class DiagramFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "diagram", title: unitId}) as DocUnit;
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
        let hdr = children.find(n => n.type === "diag-header");
        if (!hdr) {
            hdr = {
                type: "diag-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    diagramType: "architecture",
                    direction: "LR",
                    description: "",
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): DiagramSpec {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "diag-header");
        const ha = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const nodes: DiagramNodeRecord[] = [];
        const edges: DiagramEdgeRecord[] = [];

        for (const node of children) {
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            if (node.type === "diag-node") {
                const id = String(a.nodeId ?? "").trim();
                if (!id) continue;
                nodes.push({
                    id,
                    label: typeof a.label === "string" && a.label ? a.label : id,
                    shape: (typeof a.shape === "string" ? a.shape : "box") as DiagramNodeShape,
                    ...(typeof a.group === "string" && a.group ? {group: a.group} : {}),
                    x: typeof a.x === "number" ? a.x : 80,
                    y: typeof a.y === "number" ? a.y : 80,
                    fill: typeof a.fill === "string" && a.fill ? a.fill : "#f4f4f5",
                    stroke: typeof a.stroke === "string" && a.stroke ? a.stroke : "#3f3f46",
                });
            } else if (node.type === "diag-edge") {
                const id = String(a.edgeId ?? "").trim();
                if (!id) continue;
                edges.push({
                    id,
                    fromNodeId: String(a.fromNodeId ?? ""),
                    toNodeId: String(a.toNodeId ?? ""),
                    ...(typeof a.label === "string" && a.label ? {label: a.label} : {}),
                    style: (typeof a.style === "string" ? a.style : "solid") as DiagramEdgeStyle,
                });
            }
        }

        return {
            header: {
                title: typeof ha.title === "string" && ha.title ? ha.title : this.unit.id,
                diagramType: (typeof ha.diagramType === "string" ? ha.diagramType : "architecture") as DiagramType,
                direction: ha.direction === "TB" ? "TB" : "LR",
                description: typeof ha.description === "string" ? ha.description : "",
            },
            nodes,
            edges,
        };
    }

    setHeader(patch: Partial<DiagramHeader>): DiagramHeader {
        const children = this.readChildren();
        const hdr = this.ensureHeader(children);
        hdr.attrs = {
            ...(hdr.attrs ?? {}),
            ...(patch.title !== undefined ? {title: patch.title} : {}),
            ...(patch.diagramType !== undefined ? {diagramType: patch.diagramType} : {}),
            ...(patch.direction !== undefined ? {direction: patch.direction} : {}),
            ...(patch.description !== undefined ? {description: patch.description} : {}),
        };
        this.replaceChildren(children);
        return this.getSpec().header;
    }

    addNode(input: {
        id?: string;
        label: string;
        shape?: DiagramNodeShape;
        group?: string;
        x?: number;
        y?: number;
        fill?: string;
        stroke?: string;
    }): DiagramNodeRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "diag-node").length;
        const id = input.id?.trim() || `n${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "diag-node" && String((n.attrs as Record<string, unknown> | undefined)?.nodeId ?? "") === id,
        );
        const nodeJson: NodeJSON = {
            type: "diag-node",
            attrs: {
                nodeId: id,
                label: input.label,
                shape: input.shape ?? "box",
                group: input.group ?? "",
                x: input.x ?? 60 + (count % 3) * 230,
                y: input.y ?? 60 + Math.floor(count / 3) * 120,
                fill: input.fill ?? "#f4f4f5",
                stroke: input.stroke ?? "#3f3f46",
            },
        };
        if (existingIdx >= 0) children[existingIdx] = nodeJson;
        else children.push(nodeJson);
        this.replaceChildren(children);
        return this.getSpec().nodes.find(n => n.id === id)!;
    }

    removeNode(nodeId: string): boolean {
        const children = this.readChildren();
        const next = children.filter(n => {
            const a = (n.attrs ?? {}) as Record<string, unknown>;
            if (n.type === "diag-node" && a.nodeId === nodeId) return false;
            if (n.type === "diag-edge" && (a.fromNodeId === nodeId || a.toNodeId === nodeId)) return false;
            return true;
        });
        if (next.length === children.length) return false;
        this.replaceChildren(next);
        return true;
    }

    connect(input: {
        id?: string;
        fromNodeId: string;
        toNodeId: string;
        label?: string;
        style?: DiagramEdgeStyle;
    }): DiagramEdgeRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const id = input.id?.trim() || `edge-${input.fromNodeId}-${input.toNodeId}`;
        const existingIdx = children.findIndex(
            n => n.type === "diag-edge" && String((n.attrs as Record<string, unknown> | undefined)?.edgeId ?? "") === id,
        );
        const edgeJson: NodeJSON = {
            type: "diag-edge",
            attrs: {
                edgeId: id,
                fromNodeId: input.fromNodeId,
                toNodeId: input.toNodeId,
                label: input.label ?? "",
                style: input.style ?? "solid",
            },
        };
        if (existingIdx >= 0) children[existingIdx] = edgeJson;
        else children.push(edgeJson);
        this.replaceChildren(children);
        return this.getSpec().edges.find(e => e.id === id)!;
    }

    lint(): UnitLintReport {
        const spec = this.getSpec();
        const issues: LintIssue[] = [];
        const nodeIds = new Set(spec.nodes.map(n => n.id));
        const connected = new Set<string>();

        for (const e of spec.edges) {
            if (!nodeIds.has(e.fromNodeId) || !nodeIds.has(e.toNodeId)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "DIAG_BROKEN_EDGE",
                    location: e.id,
                    message: `Edge "${e.id}" references missing node (${e.fromNodeId} -> ${e.toNodeId}).`,
                });
                continue;
            }
            connected.add(e.fromNodeId);
            connected.add(e.toNodeId);
        }

        for (const n of spec.nodes) {
            if (spec.nodes.length > 1 && !connected.has(n.id)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "DIAG_ORPHAN_NODE",
                    location: n.id,
                    message: `Node "${n.label}" (${n.id}) has no incoming or outgoing edges.`,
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

    exportMermaid(): string {
        const spec = this.getSpec();
        if (spec.header.diagramType === "sequence") {
            const lines = ["sequenceDiagram"];
            for (const n of spec.nodes) {
                const kw = n.shape === "actor" ? "actor" : "participant";
                lines.push(`    ${kw} ${sanitizeMermaidId(n.id)} as ${escapeMermaidLabel(n.label)}`);
            }
            for (const e of spec.edges) {
                const arrow = e.style === "dashed" ? "-->>" : "->>";
                lines.push(`    ${sanitizeMermaidId(e.fromNodeId)}${arrow}${sanitizeMermaidId(e.toNodeId)}: ${escapeMermaidLabel(e.label || "call")}`);
            }
            return `${lines.join("\n")}\n`;
        }
        if (spec.header.diagramType === "erd") {
            const lines = ["erDiagram"];
            for (const e of spec.edges) {
                lines.push(`    ${sanitizeMermaidId(e.fromNodeId)} ||--o{ ${sanitizeMermaidId(e.toNodeId)} : "${escapeMermaidLabel(e.label || "relates")}"`);
            }
            if (spec.edges.length === 0) {
                for (const n of spec.nodes) {
                    lines.push(`    ${sanitizeMermaidId(n.id)} {}`);
                }
            }
            return `${lines.join("\n")}\n`;
        }

        const lines = [`flowchart ${spec.header.direction}`];
        for (const n of spec.nodes) {
            const id = sanitizeMermaidId(n.id);
            const lbl = `"${escapeMermaidLabel(n.label)}"`;
            const decl =
                n.shape === "cylinder"
                    ? `${id}[(${lbl})]`
                    : n.shape === "diamond"
                      ? `${id}{${lbl}}`
                      : n.shape === "rounded"
                        ? `${id}(${lbl})`
                        : `${id}[${lbl}]`;
            lines.push(`    ${decl}`);
        }
        for (const e of spec.edges) {
            const from = sanitizeMermaidId(e.fromNodeId);
            const to = sanitizeMermaidId(e.toNodeId);
            const op = e.style === "dashed" ? "-.->" : e.style === "bidirectional" ? "<-->" : "-->";
            lines.push(e.label ? `    ${from} ${op}|"${escapeMermaidLabel(e.label)}"| ${to}` : `    ${from} ${op} ${to}`);
        }
        return `${lines.join("\n")}\n`;
    }
}
