import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT API Spec (OpenAPI 3.1) Schema.
 * Stores endpoints and reusable component schemas as stable ID-keyed CRDT atoms
 * for collaborative API design, breaking-change linting, and OpenAPI JSON export.
 */
export const OFFICE_API_SPEC_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-api-spec",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-api-spec": {
            shape: "flow",
            children: ["api-header", "api-endpoint", "api-schema"],
            default: "api-header",
        },
        "api-header": {
            shape: "text",
            attrs: {
                title: {default: "API 스펙"},
                version: {default: "1.0.0"},
                baseUrl: {default: "https://api.example.com"},
                description: {default: "협업형 OpenAPI 3.1 명세서"},
            },
        },
        "api-endpoint": {
            shape: "atom",
            attrs: {
                endpointId: {default: ""},
                method: {default: "GET", values: ["GET", "POST", "PUT", "PATCH", "DELETE"]},
                path: {default: "/"},
                summary: {default: ""},
                auth: {default: "bearer", values: ["none", "bearer", "apiKey", "oauth2"]},
                requestSchemaJson: {default: "{}"},
                responseSchemaJson: {default: "{}"},
                deprecated: {default: false, values: [false, true]},
            },
        },
        "api-schema": {
            shape: "atom",
            attrs: {
                schemaId: {default: ""},
                name: {default: ""},
                fieldsJson: {default: "[]"},
            },
        },
    },
};

checkSchema(OFFICE_API_SPEC_SCHEMA);

export const OFFICE_API_SPEC_SCHEMA_VERSION = schemaVersion(OFFICE_API_SPEC_SCHEMA);
