import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Structured Diagram Schema (Architecture, Flowchart, Sequence, ERD).
 * Syncs cleanly to Mermaid syntax and deterministic SVG while supporting real-time
 * multi-user / multi-agent CRDT node & edge editing.
 */
export const OFFICE_DIAGRAM_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-diagram",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-diagram": {
            shape: "flow",
            children: ["diag-header", "diag-node", "diag-edge"],
            default: "diag-header",
        },
        "diag-header": {
            shape: "text",
            attrs: {
                title: {default: "새 다이어그램"},
                diagramType: {default: "architecture", values: ["architecture", "flowchart", "sequence", "erd"]},
                direction: {default: "LR", values: ["LR", "TB"]},
                description: {default: "아키텍처 · 시퀀스 · ERD 실시간 협업 다이어그램"},
            },
        },
        "diag-node": {
            shape: "atom",
            attrs: {
                nodeId: {default: ""},
                label: {default: "Node"},
                shape: {default: "box", values: ["box", "rounded", "diamond", "cylinder", "actor", "service"]},
                group: {default: ""},
                x: {default: 80, min: -10000, max: 10000},
                y: {default: 80, min: -10000, max: 10000},
                fill: {default: "#f4f4f5"},
                stroke: {default: "#3f3f46"},
            },
        },
        "diag-edge": {
            shape: "atom",
            attrs: {
                edgeId: {default: ""},
                fromNodeId: {default: ""},
                toNodeId: {default: ""},
                label: {default: ""},
                style: {default: "solid", values: ["solid", "dashed", "bidirectional"]},
            },
        },
    },
};

checkSchema(OFFICE_DIAGRAM_SCHEMA);

export const OFFICE_DIAGRAM_SCHEMA_VERSION = schemaVersion(OFFICE_DIAGRAM_SCHEMA);
