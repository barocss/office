import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Executable Notebook Schema (v1.5.0).
 * Combines Markdown narrative, SQL queries over live Sheet/Database units,
 * and sandboxed JavaScript compute cells whose verified outputs can be bound
 * directly into Docs & Slides via `{{nb-id!cellName}}`.
 */
export const OFFICE_NOTEBOOK_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-notebook",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-notebook": {
            shape: "flow",
            children: ["nb-header", "nb-cell"],
            default: "nb-header",
        },
        "nb-header": {
            shape: "text",
            attrs: {
                title: {default: "새 데이터 노트북"},
                description: {default: "Sheets·Database 데이터를 SQL/JS로 분석하고 결과를 문서·슬라이드에 실시간 연동합니다."},
            },
        },
        "nb-cell": {
            shape: "atom",
            attrs: {
                cellId: {default: ""},
                name: {default: ""},
                cellType: {
                    default: "sql",
                    values: ["markdown", "sql", "js"],
                },
                source: {default: ""},
                outputJson: {default: ""},
                outputKind: {
                    default: "none",
                    values: ["none", "scalar", "table", "chart", "error"],
                },
                lastRunAt: {default: ""},
                durationMs: {default: 0, min: 0, max: 600000},
            },
        },
    },
};

checkSchema(OFFICE_NOTEBOOK_SCHEMA);

export const OFFICE_NOTEBOOK_SCHEMA_VERSION = schemaVersion(OFFICE_NOTEBOOK_SCHEMA);
