export {OFFICE_DOC_SCHEMA, OFFICE_DOC_SCHEMA_VERSION} from "./doc.js";
export {OFFICE_SHEET_SCHEMA, OFFICE_SHEET_SCHEMA_VERSION} from "./sheet.js";
export {
    OFFICE_SLIDE_SCHEMA,
    OFFICE_SLIDE_SCHEMA_VERSION,
    OFFICE_BOARD_SCHEMA,
    OFFICE_BOARD_SCHEMA_VERSION,
} from "./slide.js";
export {WORKSPACE_META_SCHEMA, WORKSPACE_META_SCHEMA_VERSION} from "./workspace.js";
export type {OfficeUnitKind, OfficeUnitMeta} from "./workspace.js";

import type {Schema} from "@barocss/doc-sync";
import {OFFICE_DOC_SCHEMA, OFFICE_DOC_SCHEMA_VERSION} from "./doc.js";
import {OFFICE_SHEET_SCHEMA_VERSION} from "./sheet.js";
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
    return OFFICE_BOARD_SCHEMA;
}

export function schemaVersionForUnitKind(kind: OfficeUnitKind): string {
    if (kind === "doc") return OFFICE_DOC_SCHEMA_VERSION;
    if (kind === "sheet") return OFFICE_SHEET_SCHEMA_VERSION;
    if (kind === "slide") return OFFICE_SLIDE_SCHEMA_VERSION;
    return OFFICE_BOARD_SCHEMA_VERSION;
}
