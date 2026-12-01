import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Relational Database Schema (v1.5.0, Bases v2).
 * Uses stable `colId`, `viewId`, and `recordId` CRDT nodes so reordering columns
 * or concurrent agent/human record edits never corrupt positional indexes.
 */
export const OFFICE_DATABASE_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-database",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-database": {
            shape: "flow",
            children: ["db-header", "db-column", "db-view", "db-record"],
            default: "db-header",
        },
        "db-header": {
            shape: "text",
            attrs: {
                title: {default: "새 데이터베이스"},
                description: {default: "타입이 지정된 레코드를 Table · Kanban · Timeline · Calendar 뷰로 관리합니다."},
                icon: {default: "database"},
            },
        },
        "db-column": {
            shape: "atom",
            attrs: {
                colId: {default: ""},
                name: {default: "컬럼"},
                colType: {
                    default: "text",
                    values: ["text", "number", "select", "multi_select", "date", "checkbox", "person", "url", "rating"],
                },
                optionsJson: {default: "[]"},
                width: {default: 160, min: 60, max: 600},
                required: {default: false, values: [false, true]},
            },
        },
        "db-view": {
            shape: "atom",
            attrs: {
                viewId: {default: ""},
                name: {default: "전체 표"},
                viewType: {
                    default: "table",
                    values: ["table", "kanban", "timeline", "calendar", "gallery"],
                },
                groupByColId: {default: ""},
                dateColId: {default: ""},
                endDateColId: {default: ""},
                filterJson: {default: "[]"},
                sortJson: {default: "[]"},
            },
        },
        "db-record": {
            shape: "atom",
            attrs: {
                recordId: {default: ""},
                valuesJson: {default: "{}"},
                createdAt: {default: ""},
                updatedAt: {default: ""},
                updatedBy: {default: ""},
            },
        },
    },
};

checkSchema(OFFICE_DATABASE_SCHEMA);

export const OFFICE_DATABASE_SCHEMA_VERSION = schemaVersion(OFFICE_DATABASE_SCHEMA);
