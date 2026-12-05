export {OFFICE_API_SPEC_SCHEMA, OFFICE_API_SPEC_SCHEMA_VERSION} from "./api-spec.js";
export {OFFICE_DASHBOARD_SCHEMA, OFFICE_DASHBOARD_SCHEMA_VERSION} from "./dashboard.js";
export {OFFICE_DATABASE_SCHEMA, OFFICE_DATABASE_SCHEMA_VERSION} from "./database.js";
export {OFFICE_DESIGN_SCHEMA, OFFICE_DESIGN_SCHEMA_VERSION} from "./design.js";
export {OFFICE_DIAGRAM_SCHEMA, OFFICE_DIAGRAM_SCHEMA_VERSION} from "./diagram.js";
export {OFFICE_DOC_SCHEMA, OFFICE_DOC_SCHEMA_VERSION} from "./doc.js";
export {OFFICE_FLAGS_SCHEMA, OFFICE_FLAGS_SCHEMA_VERSION} from "./flags.js";
export {OFFICE_FORM_SCHEMA, OFFICE_FORM_SCHEMA_VERSION} from "./form.js";
export {OFFICE_ISSUE_SCHEMA, OFFICE_ISSUE_SCHEMA_VERSION} from "./issue.js";
export {OFFICE_NOTEBOOK_SCHEMA, OFFICE_NOTEBOOK_SCHEMA_VERSION} from "./notebook.js";
export {OFFICE_SCHEDULE_SCHEMA, OFFICE_SCHEDULE_SCHEMA_VERSION} from "./schedule.js";
export {OFFICE_SHEET_SCHEMA, OFFICE_SHEET_SCHEMA_VERSION} from "./sheet.js";
export {OFFICE_SPEC_SCHEMA, OFFICE_SPEC_SCHEMA_VERSION} from "./spec.js";
export {OFFICE_TIMELINE_SCHEMA, OFFICE_TIMELINE_SCHEMA_VERSION} from "./timeline.js";
export {OFFICE_WORKFLOW_SCHEMA, OFFICE_WORKFLOW_SCHEMA_VERSION} from "./workflow.js";
export {
    OFFICE_SLIDE_SCHEMA,
    OFFICE_SLIDE_SCHEMA_VERSION,
    OFFICE_BOARD_SCHEMA,
    OFFICE_BOARD_SCHEMA_VERSION,
} from "./slide.js";
export {WORKSPACE_META_SCHEMA, WORKSPACE_META_SCHEMA_VERSION, defaultPolicyForTier} from "./workspace.js";
export type {
    OfficeUnitKind,
    OfficeUnitMeta,
    ProjectRecord,
    ProjectStatus,
    TeamspaceRecord,
    UnitClassification,
    WorkspaceAuditAction,
    WorkspaceAuditEntry,
    WorkspaceMember,
    WorkspaceMemberRole,
    WorkspacePolicy,
    WorkspaceProfile,
    WorkspaceTier,
} from "./workspace.js";
export {
    LEGACY_FORM_SPEC_PREFIX,
    WORKSPACE_SNAPSHOT_SCHEMA_VERSION,
    formSpecToSchemaNodes,
    inspectSchemaCompatibility,
    migrateWorkspaceSnapshot,
} from "./migrate.js";
export type {
    LegacyFormFieldLike,
    LegacyFormSpecLike,
    SchemaCompatibilityReport,
    SchemaMigrationReport,
    SerializedSnapshotUnit,
    SerializedWorkspaceSnapshot,
} from "./migrate.js";

import type {Schema} from "@barocss/doc-sync";
import {OFFICE_API_SPEC_SCHEMA, OFFICE_API_SPEC_SCHEMA_VERSION} from "./api-spec.js";
import {OFFICE_DASHBOARD_SCHEMA, OFFICE_DASHBOARD_SCHEMA_VERSION} from "./dashboard.js";
import {OFFICE_DATABASE_SCHEMA, OFFICE_DATABASE_SCHEMA_VERSION} from "./database.js";
import {OFFICE_DESIGN_SCHEMA, OFFICE_DESIGN_SCHEMA_VERSION} from "./design.js";
import {OFFICE_DIAGRAM_SCHEMA, OFFICE_DIAGRAM_SCHEMA_VERSION} from "./diagram.js";
import {OFFICE_DOC_SCHEMA, OFFICE_DOC_SCHEMA_VERSION} from "./doc.js";
import {OFFICE_FLAGS_SCHEMA, OFFICE_FLAGS_SCHEMA_VERSION} from "./flags.js";
import {OFFICE_FORM_SCHEMA, OFFICE_FORM_SCHEMA_VERSION} from "./form.js";
import {OFFICE_ISSUE_SCHEMA, OFFICE_ISSUE_SCHEMA_VERSION} from "./issue.js";
import {OFFICE_NOTEBOOK_SCHEMA, OFFICE_NOTEBOOK_SCHEMA_VERSION} from "./notebook.js";
import {OFFICE_SCHEDULE_SCHEMA, OFFICE_SCHEDULE_SCHEMA_VERSION} from "./schedule.js";
import {OFFICE_SHEET_SCHEMA_VERSION} from "./sheet.js";
import {OFFICE_SPEC_SCHEMA, OFFICE_SPEC_SCHEMA_VERSION} from "./spec.js";
import {OFFICE_TIMELINE_SCHEMA, OFFICE_TIMELINE_SCHEMA_VERSION} from "./timeline.js";
import {OFFICE_WORKFLOW_SCHEMA, OFFICE_WORKFLOW_SCHEMA_VERSION} from "./workflow.js";
import {
    OFFICE_BOARD_SCHEMA,
    OFFICE_BOARD_SCHEMA_VERSION,
    OFFICE_SLIDE_SCHEMA,
    OFFICE_SLIDE_SCHEMA_VERSION,
} from "./slide.js";
import type {OfficeUnitKind} from "./workspace.js";

export function treeSchemaForUnitKind(kind: Exclude<OfficeUnitKind, "sheet">): Schema {
    if (kind === "doc") return OFFICE_DOC_SCHEMA;
    if (kind === "slide") return OFFICE_SLIDE_SCHEMA;
    if (kind === "form") return OFFICE_FORM_SCHEMA;
    if (kind === "database") return OFFICE_DATABASE_SCHEMA;
    if (kind === "notebook") return OFFICE_NOTEBOOK_SCHEMA;
    if (kind === "spec") return OFFICE_SPEC_SCHEMA;
    if (kind === "workflow") return OFFICE_WORKFLOW_SCHEMA;
    if (kind === "flags") return OFFICE_FLAGS_SCHEMA;
    if (kind === "api") return OFFICE_API_SPEC_SCHEMA;
    if (kind === "timeline") return OFFICE_TIMELINE_SCHEMA;
    if (kind === "diagram") return OFFICE_DIAGRAM_SCHEMA;
    if (kind === "dashboard") return OFFICE_DASHBOARD_SCHEMA;
    if (kind === "design") return OFFICE_DESIGN_SCHEMA;
    if (kind === "issue") return OFFICE_ISSUE_SCHEMA;
    if (kind === "schedule") return OFFICE_SCHEDULE_SCHEMA;
    return OFFICE_BOARD_SCHEMA;
}

export function schemaVersionForUnitKind(kind: OfficeUnitKind): string {
    if (kind === "doc") return OFFICE_DOC_SCHEMA_VERSION;
    if (kind === "sheet") return OFFICE_SHEET_SCHEMA_VERSION;
    if (kind === "slide") return OFFICE_SLIDE_SCHEMA_VERSION;
    if (kind === "form") return OFFICE_FORM_SCHEMA_VERSION;
    if (kind === "database") return OFFICE_DATABASE_SCHEMA_VERSION;
    if (kind === "notebook") return OFFICE_NOTEBOOK_SCHEMA_VERSION;
    if (kind === "spec") return OFFICE_SPEC_SCHEMA_VERSION;
    if (kind === "workflow") return OFFICE_WORKFLOW_SCHEMA_VERSION;
    if (kind === "flags") return OFFICE_FLAGS_SCHEMA_VERSION;
    if (kind === "api") return OFFICE_API_SPEC_SCHEMA_VERSION;
    if (kind === "timeline") return OFFICE_TIMELINE_SCHEMA_VERSION;
    if (kind === "diagram") return OFFICE_DIAGRAM_SCHEMA_VERSION;
    if (kind === "dashboard") return OFFICE_DASHBOARD_SCHEMA_VERSION;
    if (kind === "design") return OFFICE_DESIGN_SCHEMA_VERSION;
    if (kind === "issue") return OFFICE_ISSUE_SCHEMA_VERSION;
    if (kind === "schedule") return OFFICE_SCHEDULE_SCHEMA_VERSION;
    return OFFICE_BOARD_SCHEMA_VERSION;
}
