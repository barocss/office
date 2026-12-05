import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Node Workflow / Pipeline Builder Schema.
 * Models DAG nodes and directed edges as stable ID-keyed CRDT atoms so concurrent
 * human + AI agent graph edits merge cleanly without positional index corruption.
 */
export const OFFICE_WORKFLOW_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-workflow",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-workflow": {
            shape: "flow",
            children: ["wf-header", "wf-node", "wf-edge"],
            default: "wf-header",
        },
        "wf-header": {
            shape: "text",
            attrs: {
                title: {default: "새 워크플로우"},
                description: {default: "노드 기반 자동화 워크플로우 및 CI/데이터 파이프라인"},
                triggerMode: {default: "manual", values: ["manual", "webhook", "schedule", "event"]},
            },
        },
        "wf-node": {
            shape: "atom",
            attrs: {
                nodeId: {default: ""},
                nodeType: {
                    default: "action",
                    values: ["trigger", "action", "condition", "transform", "ai_agent", "deploy"],
                },
                label: {default: "단계"},
                x: {default: 100, min: -10000, max: 10000},
                y: {default: 100, min: -10000, max: 10000},
                configJson: {default: "{}"},
                secretRef: {default: ""},
            },
        },
        "wf-edge": {
            shape: "atom",
            attrs: {
                edgeId: {default: ""},
                fromNodeId: {default: ""},
                fromPort: {default: "out"},
                toNodeId: {default: ""},
                toPort: {default: "in"},
                conditionLabel: {default: ""},
            },
        },
    },
};

checkSchema(OFFICE_WORKFLOW_SCHEMA);

export const OFFICE_WORKFLOW_SCHEMA_VERSION = schemaVersion(OFFICE_WORKFLOW_SCHEMA);
