import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Form Schema (v1.4.0).
 * Replaces JSON-in-paragraph storage with field-level CRDT nodes so multiple
 * humans and AI agents can add/edit different questions concurrently without overwriting each other.
 * Supports conditional visibility (`conditionFieldId`/`conditionOp`/`conditionValue`)
 * and regex pattern validation (`pattern`).
 */
export const OFFICE_FORM_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-form",
    marks: ["bold", "italic", "code"],
    markValues: {
        link: {default: "", pattern: "^(https?://\\S+)?$"},
    },
    nodes: {
        "office-form": {
            shape: "flow",
            children: ["form-header", "form-section", "form-field"],
            default: "form-header",
            attrs: {
                targetSheetId: {default: ""},
                submitLabel: {default: "응답 제출"},
                publicFillMode: {default: false, values: [false, true]},
            },
        },
        "form-header": {
            shape: "text",
            attrs: {
                title: {default: "새 입력 폼"},
                description: {default: "제출된 응답은 연결된 시트에 실시간으로 자동 기록됩니다."},
                targetSheetId: {default: ""},
                submitLabel: {default: "응답 제출"},
            },
        },
        "form-section": {
            shape: "text",
            attrs: {
                title: {default: "섹션"},
                description: {default: ""},
            },
        },
        "form-field": {
            shape: "atom",
            attrs: {
                fieldId: {default: ""},
                label: {default: "새 질문"},
                fieldType: {
                    default: "text",
                    values: ["text", "textarea", "number", "select", "checkbox", "date", "rating"],
                },
                required: {default: false, values: [false, true]},
                placeholder: {default: ""},
                optionsJson: {default: "[]"},
                pattern: {default: ""},
                defaultValue: {default: ""},
                conditionFieldId: {default: ""},
                conditionOp: {
                    default: "equals",
                    values: ["equals", "not_equals", "lte", "gte", "contains"],
                },
                conditionValue: {default: ""},
            },
        },
    },
};

checkSchema(OFFICE_FORM_SCHEMA);

export const OFFICE_FORM_SCHEMA_VERSION = schemaVersion(OFFICE_FORM_SCHEMA);
