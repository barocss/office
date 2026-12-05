import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Feature Flag & Runtime Configuration Schema.
 * Supports environment-specific overrides, percentage rollouts, and targeting rules
 * with Worktree PR review and audit logging before production rollout.
 */
export const OFFICE_FLAGS_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-flags",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-flags": {
            shape: "flow",
            children: ["flags-header", "flag-entry"],
            default: "flags-header",
        },
        "flags-header": {
            shape: "text",
            attrs: {
                title: {default: "Feature Flags & 설정"},
                description: {default: "환경별 Feature Flag, 점진적 롤아웃 및 런타임 설정 관리"},
                environmentsJson: {default: "[\"dev\",\"staging\",\"prod\"]"},
            },
        },
        "flag-entry": {
            shape: "atom",
            attrs: {
                flagId: {default: ""},
                key: {default: ""},
                description: {default: ""},
                enabled: {default: false, values: [false, true]},
                rolloutPct: {default: 0, min: 0, max: 100},
                targetingJson: {default: "[]"},
                envOverridesJson: {default: "{}"},
                owner: {default: ""},
                updatedAt: {default: ""},
            },
        },
    },
};

checkSchema(OFFICE_FLAGS_SCHEMA);

export const OFFICE_FLAGS_SCHEMA_VERSION = schemaVersion(OFFICE_FLAGS_SCHEMA);
