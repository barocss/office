import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Schedule Schema (Calendar Events, Gantt Tasks, Milestones).
 * Supports dependency tracking, conflict detection, and standard ICS (.ics) export.
 */
export const OFFICE_SCHEDULE_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-schedule",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-schedule": {
            shape: "flow",
            children: ["schedule-header", "schedule-item"],
            default: "schedule-header",
        },
        "schedule-header": {
            shape: "text",
            attrs: {
                title: {default: "새 일정표"},
                timezone: {default: "Asia/Seoul"},
                description: {default: "실시간 협업 캘린더 · 간트 일정표 · 마일스톤"},
            },
        },
        "schedule-item": {
            shape: "atom",
            attrs: {
                itemId: {default: ""},
                title: {default: "새 일정"},
                kind: {default: "task", values: ["event", "task", "milestone"]},
                startDate: {default: "2026-12-07"},
                endDate: {default: "2026-12-09"},
                owner: {default: ""},
                track: {default: "Engineering"},
                color: {default: "#2563eb"},
                progress: {default: 0, min: 0, max: 100},
                dependsOn: {default: ""},
                notes: {default: ""},
            },
        },
    },
};

checkSchema(OFFICE_SCHEDULE_SCHEMA);

export const OFFICE_SCHEDULE_SCHEMA_VERSION = schemaVersion(OFFICE_SCHEDULE_SCHEMA);
