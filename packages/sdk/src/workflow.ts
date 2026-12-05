import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {LintIssue, UnitLintReport} from "./lint.js";

export type WorkflowTriggerMode = "manual" | "webhook" | "schedule" | "event";
export type WorkflowNodeType = "trigger" | "action" | "condition" | "transform" | "ai_agent" | "deploy";

export interface WorkflowHeader {
    title: string;
    description: string;
    triggerMode: WorkflowTriggerMode;
}

export interface WorkflowNodeRecord {
    id: string;
    type: WorkflowNodeType;
    label: string;
    x: number;
    y: number;
    config: Record<string, unknown>;
    secretRef?: string;
}

export interface WorkflowEdgeRecord {
    id: string;
    fromNodeId: string;
    fromPort: string;
    toNodeId: string;
    toPort: string;
    conditionLabel?: string;
}

export interface WorkflowSpec {
    header: WorkflowHeader;
    nodes: WorkflowNodeRecord[];
    edges: WorkflowEdgeRecord[];
}

export interface WorkflowTopologyResult {
    orderedNodeIds: string[];
    hasCycle: boolean;
    cycleNodeIds: string[];
}

const SECRET_LITERAL_PATTERN = /(sk-[a-zA-Z0-9]{12,}|ghp_[a-zA-Z0-9]{20,}|AKIA[0-9A-Z]{16}|Bearer\s+[a-zA-Z0-9._-]{16,})/i;
const SENSITIVE_KEY_PATTERN = /(api[_-]?key|secret|password|token)/i;

function parseJsonObject(raw: unknown): Record<string, unknown> {
    if (typeof raw !== "string" || !raw.trim()) return {};
    try {
        const parsed = JSON.parse(raw);
        return parsed && typeof parsed === "object" && !Array.isArray(parsed)
            ? (parsed as Record<string, unknown>)
            : {};
    } catch {
        return {};
    }
}

/**
 * Collaborative CRDT Facade for Node Workflows & CI/Data Pipeline Builders.
 */
export class WorkflowFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "workflow", title: unitId}) as DocUnit;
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

    private ensureHeaderNode(children: NodeJSON[]): NodeJSON {
        let hdr = children.find(n => n.type === "wf-header");
        if (!hdr) {
            hdr = {
                type: "wf-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    description: "",
                    triggerMode: "manual",
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): WorkflowSpec {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "wf-header");
        const hdrAttrs = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const triggerMode =
            hdrAttrs.triggerMode === "webhook" ||
            hdrAttrs.triggerMode === "schedule" ||
            hdrAttrs.triggerMode === "event"
                ? hdrAttrs.triggerMode
                : "manual";
        const header: WorkflowHeader = {
            title: typeof hdrAttrs.title === "string" && hdrAttrs.title ? hdrAttrs.title : this.unit.id,
            description: typeof hdrAttrs.description === "string" ? hdrAttrs.description : "",
            triggerMode,
        };

        const nodes: WorkflowNodeRecord[] = [];
        const edges: WorkflowEdgeRecord[] = [];
        for (const node of children) {
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            if (node.type === "wf-node") {
                const id = String(a.nodeId ?? "").trim();
                if (!id) continue;
                nodes.push({
                    id,
                    type: (typeof a.nodeType === "string" ? a.nodeType : "action") as WorkflowNodeType,
                    label: typeof a.label === "string" && a.label ? a.label : id,
                    x: typeof a.x === "number" ? a.x : 100,
                    y: typeof a.y === "number" ? a.y : 100,
                    config: parseJsonObject(a.configJson),
                    ...(typeof a.secretRef === "string" && a.secretRef ? {secretRef: a.secretRef} : {}),
                });
            } else if (node.type === "wf-edge") {
                const id = String(a.edgeId ?? "").trim();
                if (!id) continue;
                edges.push({
                    id,
                    fromNodeId: String(a.fromNodeId ?? ""),
                    fromPort: typeof a.fromPort === "string" && a.fromPort ? a.fromPort : "out",
                    toNodeId: String(a.toNodeId ?? ""),
                    toPort: typeof a.toPort === "string" && a.toPort ? a.toPort : "in",
                    ...(typeof a.conditionLabel === "string" && a.conditionLabel
                        ? {conditionLabel: a.conditionLabel}
                        : {}),
                });
            }
        }
        return {header, nodes, edges};
    }

    setHeader(patch: Partial<WorkflowHeader>): WorkflowHeader {
        const children = this.readChildren();
        const hdr = this.ensureHeaderNode(children);
        hdr.attrs = {
            ...(hdr.attrs ?? {}),
            ...(patch.title !== undefined ? {title: patch.title} : {}),
            ...(patch.description !== undefined ? {description: patch.description} : {}),
            ...(patch.triggerMode !== undefined ? {triggerMode: patch.triggerMode} : {}),
        };
        this.replaceChildren(children);
        return this.getSpec().header;
    }

    addNode(input: {
        id?: string;
        type: WorkflowNodeType;
        label: string;
        x?: number;
        y?: number;
        config?: Record<string, unknown>;
        secretRef?: string;
    }): WorkflowNodeRecord {
        const children = this.readChildren();
        this.ensureHeaderNode(children);
        const existingCount = children.filter(n => n.type === "wf-node").length;
        const id = input.id?.trim() || `node-${existingCount + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "wf-node" && String((n.attrs as Record<string, unknown> | undefined)?.nodeId ?? "") === id,
        );
        const nodeJson: NodeJSON = {
            type: "wf-node",
            attrs: {
                nodeId: id,
                nodeType: input.type,
                label: input.label,
                x: input.x ?? 80 + existingCount * 220,
                y: input.y ?? 140,
                configJson: JSON.stringify(input.config ?? {}),
                secretRef: input.secretRef ?? "",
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
            if (n.type === "wf-node" && a.nodeId === nodeId) return false;
            if (n.type === "wf-edge" && (a.fromNodeId === nodeId || a.toNodeId === nodeId)) return false;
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
        fromPort?: string;
        toPort?: string;
        conditionLabel?: string;
    }): WorkflowEdgeRecord {
        const children = this.readChildren();
        this.ensureHeaderNode(children);
        const edgeId = input.id?.trim() || `edge-${input.fromNodeId}-${input.toNodeId}`;
        const existingIdx = children.findIndex(
            n => n.type === "wf-edge" && String((n.attrs as Record<string, unknown> | undefined)?.edgeId ?? "") === edgeId,
        );
        const edgeJson: NodeJSON = {
            type: "wf-edge",
            attrs: {
                edgeId,
                fromNodeId: input.fromNodeId,
                fromPort: input.fromPort ?? "out",
                toNodeId: input.toNodeId,
                toPort: input.toPort ?? "in",
                conditionLabel: input.conditionLabel ?? "",
            },
        };
        if (existingIdx >= 0) children[existingIdx] = edgeJson;
        else children.push(edgeJson);
        this.replaceChildren(children);
        return this.getSpec().edges.find(e => e.id === edgeId)!;
    }

    disconnect(edgeId: string): boolean {
        const children = this.readChildren();
        const next = children.filter(
            n => !(n.type === "wf-edge" && (n.attrs as Record<string, unknown> | undefined)?.edgeId === edgeId),
        );
        if (next.length === children.length) return false;
        this.replaceChildren(next);
        return true;
    }

    topologicalOrder(): WorkflowTopologyResult {
        const {nodes, edges} = this.getSpec();
        const nodeIds = new Set(nodes.map(n => n.id));
        const inDegree = new Map<string, number>();
        const adj = new Map<string, string[]>();
        for (const n of nodes) {
            inDegree.set(n.id, 0);
            adj.set(n.id, []);
        }
        for (const e of edges) {
            if (!nodeIds.has(e.fromNodeId) || !nodeIds.has(e.toNodeId)) continue;
            adj.get(e.fromNodeId)!.push(e.toNodeId);
            inDegree.set(e.toNodeId, (inDegree.get(e.toNodeId) ?? 0) + 1);
        }

        const queue: string[] = [];
        for (const [id, deg] of inDegree.entries()) {
            if (deg === 0) queue.push(id);
        }
        const ordered: string[] = [];
        while (queue.length > 0) {
            const cur = queue.shift()!;
            ordered.push(cur);
            for (const nxt of adj.get(cur) ?? []) {
                const nextDeg = (inDegree.get(nxt) ?? 0) - 1;
                inDegree.set(nxt, nextDeg);
                if (nextDeg === 0) queue.push(nxt);
            }
        }
        const orderedSet = new Set(ordered);
        const cycleNodeIds = nodes.map(n => n.id).filter(id => !orderedSet.has(id));
        return {
            orderedNodeIds: ordered,
            hasCycle: cycleNodeIds.length > 0,
            cycleNodeIds,
        };
    }

    lint(): UnitLintReport {
        const spec = this.getSpec();
        const issues: LintIssue[] = [];
        const nodeMap = new Map(spec.nodes.map(n => [n.id, n]));

        if (spec.nodes.length > 0 && !spec.nodes.some(n => n.type === "trigger")) {
            issues.push({
                unitId: this.unit.id,
                kind: "doc",
                severity: "warning",
                code: "WF_MISSING_TRIGGER",
                location: "workflow",
                message: "Workflow has no trigger node.",
            });
        }

        const connected = new Set<string>();
        const seenEdges = new Set<string>();
        for (const e of spec.edges) {
            if (!nodeMap.has(e.fromNodeId) || !nodeMap.has(e.toNodeId)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "WF_BROKEN_EDGE",
                    location: e.id,
                    message: `Edge "${e.id}" references missing node (${e.fromNodeId} -> ${e.toNodeId}).`,
                });
                continue;
            }
            connected.add(e.fromNodeId);
            connected.add(e.toNodeId);
            const sig = `${e.fromNodeId}:${e.fromPort}->${e.toNodeId}:${e.toPort}`;
            if (seenEdges.has(sig)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "WF_DUPLICATE_EDGE",
                    location: e.id,
                    message: `Duplicate edge detected: ${sig}`,
                });
            }
            seenEdges.add(sig);
        }

        for (const n of spec.nodes) {
            if (spec.nodes.length > 1 && !connected.has(n.id)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "WF_ORPHAN_NODE",
                    location: n.id,
                    message: `Node "${n.label}" (${n.id}) is not connected to the pipeline.`,
                });
            }
            for (const [k, v] of Object.entries(n.config)) {
                if (typeof v !== "string") continue;
                const looksLikeSecret =
                    SECRET_LITERAL_PATTERN.test(v) ||
                    (SENSITIVE_KEY_PATTERN.test(k) && v.trim().length >= 8 && !v.startsWith("${{"));
                if (looksLikeSecret) {
                    issues.push({
                        unitId: this.unit.id,
                        kind: "doc",
                        severity: "error",
                        code: "WF_INLINE_SECRET",
                        location: `${n.id}.${k}`,
                        message: `Plaintext secret detected in "${n.id}.${k}". Store a reference in secretRef instead.`,
                    });
                }
            }
        }

        const topo = this.topologicalOrder();
        if (topo.hasCycle) {
            issues.push({
                unitId: this.unit.id,
                kind: "doc",
                severity: "error",
                code: "WF_CYCLE_DETECTED",
                location: topo.cycleNodeIds.join(","),
                message: `Cycle detected in workflow DAG involving nodes: ${topo.cycleNodeIds.join(", ")}.`,
            });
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

    exportPipelineYaml(): string {
        const spec = this.getSpec();
        const topo = this.topologicalOrder();
        const nodeById = new Map(spec.nodes.map(n => [n.id, n]));
        const ordered = topo.hasCycle
            ? spec.nodes
            : topo.orderedNodeIds.map(id => nodeById.get(id)!).filter(Boolean);

        const lines: string[] = [
            `name: ${JSON.stringify(spec.header.title)}`,
            `on: ${spec.header.triggerMode}`,
            "steps:",
        ];
        for (const node of ordered) {
            const deps = spec.edges.filter(e => e.toNodeId === node.id).map(e => e.fromNodeId);
            lines.push(`  - id: ${node.id}`);
            lines.push(`    type: ${node.type}`);
            lines.push(`    name: ${JSON.stringify(node.label)}`);
            if (deps.length > 0) {
                lines.push(`    needs: [${deps.join(", ")}]`);
            }
            if (node.secretRef) {
                lines.push(`    secretRef: ${node.secretRef}`);
            }
        }
        return `${lines.join("\n")}\n`;
    }
}
