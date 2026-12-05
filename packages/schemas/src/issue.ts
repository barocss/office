import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Issue Tracker Schema (Kanban, Backlog, Sprints, Dependencies).
 * Enables concurrent human & AI agent issue triage, status transitions, and sprint planning.
 */
export const OFFICE_ISSUE_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-issue",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-issue": {
            shape: "flow",
            children: ["issue-header", "issue-sprint", "issue-item"],
            default: "issue-header",
        },
        "issue-header": {
            shape: "text",
            attrs: {
                title: {default: "새 이슈 트래커"},
                projectKey: {default: "OFF"},
                description: {default: "칸반 보드 · 스프린트 · 백로그 실시간 이슈 트래커"},
            },
        },
        "issue-sprint": {
            shape: "atom",
            attrs: {
                sprintId: {default: ""},
                name: {default: "Sprint 1"},
                goal: {default: ""},
                startDate: {default: ""},
                endDate: {default: ""},
                status: {default: "active", values: ["planned", "active", "completed"]},
            },
        },
        "issue-item": {
            shape: "atom",
            attrs: {
                issueId: {default: ""},
                key: {default: "OFF-1"},
                title: {default: "새 이슈"},
                status: {default: "todo", values: ["backlog", "todo", "in_progress", "in_review", "done"]},
                priority: {default: "medium", values: ["urgent", "high", "medium", "low"]},
                assignee: {default: ""},
                sprintId: {default: ""},
                labelsJson: {default: "[]"},
                points: {default: 2, min: 0, max: 100},
                blockedBy: {default: ""},
                description: {default: ""},
            },
        },
    },
};

checkSchema(OFFICE_ISSUE_SCHEMA);

export const OFFICE_ISSUE_SCHEMA_VERSION = schemaVersion(OFFICE_ISSUE_SCHEMA);
