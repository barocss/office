import type {NodeJSON} from "@barocss/doc-sync";
import {OFFICE_API_SPEC_SCHEMA_VERSION} from "./api-spec.js";
import {OFFICE_DATABASE_SCHEMA_VERSION} from "./database.js";
import {OFFICE_FLAGS_SCHEMA_VERSION} from "./flags.js";
import {OFFICE_FORM_SCHEMA_VERSION} from "./form.js";
import {OFFICE_DOC_SCHEMA_VERSION} from "./doc.js";
import {OFFICE_NOTEBOOK_SCHEMA_VERSION} from "./notebook.js";
import {OFFICE_SHEET_SCHEMA_VERSION} from "./sheet.js";
import {OFFICE_SPEC_SCHEMA_VERSION} from "./spec.js";
import {OFFICE_DASHBOARD_SCHEMA_VERSION} from "./dashboard.js";
import {OFFICE_DESIGN_SCHEMA_VERSION} from "./design.js";
import {OFFICE_DIAGRAM_SCHEMA_VERSION} from "./diagram.js";
import {OFFICE_ISSUE_SCHEMA_VERSION} from "./issue.js";
import {OFFICE_SCHEDULE_SCHEMA_VERSION} from "./schedule.js";
import {OFFICE_TIMELINE_SCHEMA_VERSION} from "./timeline.js";
import {OFFICE_WORKFLOW_SCHEMA_VERSION} from "./workflow.js";
import {OFFICE_BOARD_SCHEMA_VERSION, OFFICE_SLIDE_SCHEMA_VERSION} from "./slide.js";
import type {OfficeUnitKind, OfficeUnitMeta, ProjectRecord, UnitClassification} from "./workspace.js";

export const WORKSPACE_SNAPSHOT_SCHEMA_VERSION = 2;
export const LEGACY_FORM_SPEC_PREFIX = "BAROCSS_FORM_V1:";
const FORM_PAGE_BREAK_SENTINEL = "__BAROCSS_PAGE_BREAK__";

export interface LegacyFormFieldLike {
    id?: string;
    label?: string;
    type?: string;
    required?: boolean;
    placeholder?: string;
    options?: string[];
    pattern?: string;
    defaultValue?: string;
    conditionFieldId?: string;
    conditionOp?: string;
    conditionValue?: string;
}

export interface LegacyFormSpecLike {
    title?: string;
    description?: string;
    targetSheetId?: string;
    targetDatabaseId?: string;
    submitLabel?: string;
    fields?: LegacyFormFieldLike[];
}

export interface SerializedSnapshotUnit {
    id: string;
    kind: OfficeUnitKind;
    title: string;
    schemaVersion?: string;
    rows?: number;
    columns?: number;
    folderId?: string | null;
    teamspaceId?: string | null;
    classification?: UnitClassification;
    children?: NodeJSON[];
    cells?: Array<{row: number; col: number; cell: Record<string, unknown>}>;
}

export interface SerializedWorkspaceSnapshot {
    version?: number;
    units: SerializedSnapshotUnit[];
    projects?: ProjectRecord[];
    namedRanges?: Record<string, string>;
}

export interface SchemaMigrationReport {
    migrated: boolean;
    fromVersion: number;
    toVersion: number;
    steps: string[];
    snapshot: SerializedWorkspaceSnapshot & {version: number};
}

export interface SchemaCompatibilityReport {
    unitId: string;
    kind: OfficeUnitKind;
    currentVersion: string;
    expectedVersion: string;
    exactMatch: boolean;
    needsMigration: boolean;
}

const VALID_FIELD_TYPES = new Set(["text", "textarea", "number", "select", "checkbox", "date", "rating"]);
const VALID_CONDITION_OPS = new Set(["equals", "not_equals", "lte", "gte", "contains"]);

function expectedSchemaVersion(kind: OfficeUnitKind): string {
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

/**
 * Converts a FormSpec-like object into native OFFICE_FORM_SCHEMA CRDT nodes
 * (`form-header` + `form-field[]`), encoding `page_break` steps via `__BAROCSS_PAGE_BREAK__`
 * sentinel and preserving `targetDatabaseId` fallback in `targetSheetId`.
 */
export function formSpecToSchemaNodes(spec: LegacyFormSpecLike, fallbackTitle = "새 입력 폼"): NodeJSON[] {
    const resolvedTargetId =
        typeof spec.targetSheetId === "string" && spec.targetSheetId
            ? spec.targetSheetId
            : typeof spec.targetDatabaseId === "string"
              ? spec.targetDatabaseId
              : "";
    const header: NodeJSON = {
        type: "form-header",
        attrs: {
            title: typeof spec.title === "string" && spec.title ? spec.title : fallbackTitle,
            description: typeof spec.description === "string" ? spec.description : "",
            targetSheetId: resolvedTargetId,
            submitLabel: typeof spec.submitLabel === "string" && spec.submitLabel ? spec.submitLabel : "응답 제출",
        },
        runs: [{text: typeof spec.title === "string" && spec.title ? spec.title : fallbackTitle, marks: {}}],
    };

    const fieldNodes: NodeJSON[] = (spec.fields ?? []).map((f, idx) => {
        const isPageBreak = f.type === "page_break";
        const rawPlaceholder = typeof f.placeholder === "string" ? f.placeholder : "";
        const isAlreadyEncodedBreak =
            rawPlaceholder === FORM_PAGE_BREAK_SENTINEL || rawPlaceholder.startsWith(`${FORM_PAGE_BREAK_SENTINEL}:`);
        const subtitle = rawPlaceholder.trim();
        const encodedPlaceholder = isPageBreak && !isAlreadyEncodedBreak
            ? (subtitle ? `${FORM_PAGE_BREAK_SENTINEL}:${subtitle}` : FORM_PAGE_BREAK_SENTINEL)
            : rawPlaceholder;
        const fieldType = !isPageBreak && typeof f.type === "string" && VALID_FIELD_TYPES.has(f.type) ? f.type : "text";
        const conditionOp = typeof f.conditionOp === "string" && VALID_CONDITION_OPS.has(f.conditionOp) ? f.conditionOp : "equals";
        return {
            type: "form-field",
            attrs: {
                fieldId: typeof f.id === "string" && f.id ? f.id : `f-${idx + 1}`,
                label: typeof f.label === "string" && f.label ? f.label : `질문 ${idx + 1}`,
                fieldType,
                required: isPageBreak ? false : Boolean(f.required),
                placeholder: encodedPlaceholder,
                optionsJson: JSON.stringify(!isPageBreak && Array.isArray(f.options) ? f.options : []),
                pattern: !isPageBreak && typeof f.pattern === "string" ? f.pattern : "",
                defaultValue: !isPageBreak && typeof f.defaultValue === "string" ? f.defaultValue : "",
                conditionFieldId: typeof f.conditionFieldId === "string" ? f.conditionFieldId : "",
                conditionOp,
                conditionValue: typeof f.conditionValue === "string" ? f.conditionValue : "",
            },
        };
    });

    return [header, ...fieldNodes];
}

function extractRawParagraphText(children: NodeJSON[] | undefined): string {
    if (!Array.isArray(children)) return "";
    const parts: string[] = [];
    for (const node of children) {
        if (Array.isArray(node.runs)) {
            const line = node.runs.map(r => ("text" in r && typeof r.text === "string" ? r.text : "")).join("");
            if (line) parts.push(line);
        }
    }
    return parts.join("\n").trim();
}

/**
 * Declaratively upgrades older serialized workspace snapshots (v1 -> v2):
 *  - Migrates legacy `BAROCSS_FORM_V1:` JSON-in-Doc units into native `kind: "form"` CRDT nodes.
 *  - Stamps current `schemaVersion` onto all units.
 *  - Safe & idempotent: returns `migrated: false` if already at v2 with up-to-date schemas.
 */
export function migrateWorkspaceSnapshot(input: SerializedWorkspaceSnapshot): SchemaMigrationReport {
    const fromVersion = typeof input.version === "number" ? input.version : 1;
    const cloned: SerializedWorkspaceSnapshot & {version: number} = {
        ...structuredClone(input),
        version: WORKSPACE_SNAPSHOT_SCHEMA_VERSION,
        units: structuredClone(input.units ?? []),
    };
    const steps: string[] = [];

    if (fromVersion < WORKSPACE_SNAPSHOT_SCHEMA_VERSION) {
        steps.push(`snapshot:version ${fromVersion} -> ${WORKSPACE_SNAPSHOT_SCHEMA_VERSION}`);
    }

    for (const unit of cloned.units) {
        // 1. Upgrade legacy BAROCSS_FORM_V1: DocUnit -> native CRDT FormUnit
        if (unit.kind === "doc" && Array.isArray(unit.children)) {
            const rawText = extractRawParagraphText(unit.children);
            if (rawText.startsWith(LEGACY_FORM_SPEC_PREFIX)) {
                try {
                    const parsed = JSON.parse(rawText.slice(LEGACY_FORM_SPEC_PREFIX.length)) as LegacyFormSpecLike;
                    unit.kind = "form";
                    unit.children = formSpecToSchemaNodes(parsed, unit.title);
                    unit.schemaVersion = OFFICE_FORM_SCHEMA_VERSION;
                    steps.push(`unit:${unit.id} migrated legacy BAROCSS_FORM_V1 doc -> native OFFICE_FORM_SCHEMA`);
                    continue;
                } catch {
                    // Leave untouched if malformed
                }
            }
        }

        // 2. Ensure schemaVersion is stamped to latest compatible version
        const expected = expectedSchemaVersion(unit.kind);
        if (unit.schemaVersion !== expected) {
            steps.push(`unit:${unit.id} schemaVersion updated -> ${unit.kind}@current`);
            unit.schemaVersion = expected;
        }
    }

    return {
        migrated: steps.length > 0,
        fromVersion,
        toVersion: WORKSPACE_SNAPSHOT_SCHEMA_VERSION,
        steps,
        snapshot: cloned,
    };
}

export function inspectSchemaCompatibility(meta: Pick<OfficeUnitMeta, "id" | "kind" | "schemaVersion">): SchemaCompatibilityReport {
    const expectedVersion = expectedSchemaVersion(meta.kind);
    const currentVersion = meta.schemaVersion || "";
    const exactMatch = currentVersion === expectedVersion;
    return {
        unitId: meta.id,
        kind: meta.kind,
        currentVersion,
        expectedVersion,
        exactMatch,
        needsMigration: !exactMatch,
    };
}
