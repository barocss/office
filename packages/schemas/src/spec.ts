import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Project Spec & Planning Schema (v1.7.0).
 * Flat 1D node list with stable entity IDs (`sectionId`, `reqId`, `embedId`, `decisionId`, `signoffId`)
 * so concurrent human and AI agent edits never conflict on positional indexes.
 */
export const OFFICE_SPEC_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-spec",
    marks: ["bold", "italic", "underline", "strike", "code"],
    markValues: {
        link: {default: "", pattern: "^(https?://\\S+)?$"},
        highlight: {default: "", inherit: true},
    },
    nodes: {
        "office-spec": {
            shape: "flow",
            children: [
                "spec-header",
                "spec-section",
                "spec-req",
                "spec-embed",
                "spec-decision",
                "spec-signoff",
            ],
            default: "spec-header",
        },
        link: {shape: "span", mark: "link", attr: "url"},
        mention: {
            shape: "inline",
            attrs: {
                kind: {default: "user", values: ["user", "agent", "unit", "date"]},
                id: {default: ""},
                label: {default: ""},
            },
        },
        binding: {
            shape: "inline",
            attrs: {
                unitId: {default: ""},
                ref: {default: "A1"},
                format: {default: ""},
                cachedValue: {default: ""},
                syncedAt: {default: ""},
            },
        },
        "spec-header": {
            shape: "text",
            attrs: {
                projectId: {default: ""},
                specKey: {default: "SPEC-001"},
                title: {default: "새 기획서"},
                summary: {default: ""},
                templateKind: {
                    default: "prd",
                    values: ["prd", "ux_spec", "rfc", "proposal", "gtm", "brief", "postmortem", "custom"],
                },
                status: {
                    default: "draft",
                    values: ["draft", "in_review", "approved", "in_progress", "shipped", "archived"],
                },
                priority: {
                    default: "P1",
                    values: ["P0", "P1", "P2", "P3"],
                },
                owner: {default: ""},
                targetRelease: {default: ""},
                reviewersJson: {default: "[]"},
                linkedDbUnitId: {default: ""},
                linkedDeckUnitId: {default: ""},
                linkedSheetUnitId: {default: ""},
                tagsJson: {default: "[]"},
            },
        },
        "spec-section": {
            shape: "text",
            children: ["link", "mention", "binding"],
            attrs: {
                sectionId: {default: ""},
                sectionKey: {default: "custom"},
                title: {default: "섹션"},
                guidance: {default: ""},
                required: {default: false, values: [false, true]},
                collapsed: {default: false, values: [false, true]},
                order: {default: 0, min: 0, max: 500},
            },
        },
        "spec-req": {
            shape: "atom",
            attrs: {
                reqId: {default: ""},
                sectionId: {default: ""},
                title: {default: "새 요구사항"},
                userStory: {default: ""},
                priority: {
                    default: "P1",
                    values: ["P0", "P1", "P2"],
                },
                status: {
                    default: "draft",
                    values: ["draft", "ready", "in_progress", "implemented", "verified", "cut"],
                },
                acceptanceCriteriaJson: {default: "[]"},
                linkedDbUnitId: {default: ""},
                linkedDbRecordId: {default: ""},
                linkedKpiRef: {default: ""},
                owner: {default: ""},
                verifiedBy: {default: ""},
                verifiedAt: {default: ""},
                evidenceUrl: {default: ""},
            },
        },
        "spec-embed": {
            shape: "atom",
            attrs: {
                embedId: {default: ""},
                sectionId: {default: ""},
                targetKind: {
                    default: "sheet",
                    values: ["sheet", "database", "notebook", "slide", "board", "form", "doc"],
                },
                targetUnitId: {default: ""},
                viewMode: {
                    default: "summary",
                    values: ["summary", "kpi_card", "range_table", "kanban", "table", "timeline", "chart", "strip", "svg"],
                },
                title: {default: ""},
                caption: {default: ""},
                configJson: {default: "{}"},
                cachedSnapshotJson: {default: ""},
                syncedAt: {default: ""},
            },
        },
        "spec-decision": {
            shape: "atom",
            attrs: {
                decisionId: {default: ""},
                sectionId: {default: ""},
                title: {default: "의사결정 항목"},
                context: {default: ""},
                decision: {default: ""},
                alternativesJson: {default: "[]"},
                consequences: {default: ""},
                owner: {default: ""},
                status: {
                    default: "proposed",
                    values: ["proposed", "accepted", "superseded", "rejected"],
                },
                decidedAt: {default: ""},
            },
        },
        "spec-signoff": {
            shape: "atom",
            attrs: {
                signoffId: {default: ""},
                role: {
                    default: "PM",
                    values: ["PM", "Design", "Eng", "QA", "Security", "Finance", "Marketing", "Exec"],
                },
                reviewer: {default: ""},
                status: {
                    default: "pending",
                    values: ["pending", "approved", "changes_requested", "waived"],
                },
                required: {default: true, values: [false, true]},
                comment: {default: ""},
                signedAt: {default: ""},
                signedRevision: {default: 0, min: 0, max: 10000000},
            },
        },
    },
};

checkSchema(OFFICE_SPEC_SCHEMA);

export const OFFICE_SPEC_SCHEMA_VERSION = schemaVersion(OFFICE_SPEC_SCHEMA);
