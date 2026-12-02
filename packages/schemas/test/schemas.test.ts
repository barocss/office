import assert from "node:assert/strict";
import test from "node:test";
import {checkSchema} from "@barocss/doc-sync";
import {
    LEGACY_FORM_SPEC_PREFIX,
    OFFICE_BOARD_SCHEMA,
    OFFICE_BOARD_SCHEMA_VERSION,
    OFFICE_DATABASE_SCHEMA,
    OFFICE_DATABASE_SCHEMA_VERSION,
    OFFICE_DOC_SCHEMA,
    OFFICE_DOC_SCHEMA_VERSION,
    OFFICE_FORM_SCHEMA,
    OFFICE_FORM_SCHEMA_VERSION,
    OFFICE_NOTEBOOK_SCHEMA,
    OFFICE_NOTEBOOK_SCHEMA_VERSION,
    OFFICE_SHEET_SCHEMA,
    OFFICE_SHEET_SCHEMA_VERSION,
    OFFICE_SLIDE_SCHEMA,
    OFFICE_SLIDE_SCHEMA_VERSION,
    OFFICE_SPEC_SCHEMA,
    OFFICE_SPEC_SCHEMA_VERSION,
    WORKSPACE_META_SCHEMA,
    WORKSPACE_META_SCHEMA_VERSION,
    WORKSPACE_SNAPSHOT_SCHEMA_VERSION,
    inspectSchemaCompatibility,
    migrateWorkspaceSnapshot,
    schemaVersionForUnitKind,
    treeSchemaForUnitKind,
} from "@barocss/office-schemas";

test("all office schemas (including v1.4 Form, Doc binding/commentId/columns, Sheet provenance) pass validation", () => {
    checkSchema(OFFICE_DOC_SCHEMA);
    checkSchema(OFFICE_SLIDE_SCHEMA);
    checkSchema(OFFICE_BOARD_SCHEMA);
    checkSchema(OFFICE_FORM_SCHEMA);
    checkSchema(OFFICE_DATABASE_SCHEMA);
    checkSchema(OFFICE_NOTEBOOK_SCHEMA);
    checkSchema(OFFICE_SPEC_SCHEMA);
    checkSchema(WORKSPACE_META_SCHEMA);

    // Doc v1.4 additions: inline binding, columns/column, commentId mark, embed sheet kind
    assert.ok(OFFICE_DOC_SCHEMA.nodes.binding);
    assert.ok(OFFICE_DOC_SCHEMA.nodes.columns);
    assert.ok(OFFICE_DOC_SCHEMA.nodes.column);
    assert.ok(OFFICE_DOC_SCHEMA.markValues?.commentId);

    // Sheet v1.4 additions: underline, strike, valign, hyperlink, updatedBy, provenance
    assert.equal(OFFICE_SHEET_SCHEMA.domain, "spreadsheet");
    assert.ok(OFFICE_SHEET_SCHEMA.fields.underline);
    assert.ok(OFFICE_SHEET_SCHEMA.fields.strike);
    assert.ok(OFFICE_SHEET_SCHEMA.fields.valign);
    assert.ok(OFFICE_SHEET_SCHEMA.fields.hyperlink);
    assert.ok(OFFICE_SHEET_SCHEMA.fields.updatedBy);
    assert.ok(OFFICE_SHEET_SCHEMA.fields.provenance);

    // Form native CRDT schema
    assert.equal(OFFICE_FORM_SCHEMA.root, "office-form");
    assert.ok(OFFICE_FORM_SCHEMA.nodes["form-header"]);
    assert.ok(OFFICE_FORM_SCHEMA.nodes["form-field"]);

    assert.equal(schemaVersionForUnitKind("doc"), OFFICE_DOC_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("sheet"), OFFICE_SHEET_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("slide"), OFFICE_SLIDE_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("board"), OFFICE_BOARD_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("form"), OFFICE_FORM_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("database"), OFFICE_DATABASE_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("notebook"), OFFICE_NOTEBOOK_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("spec"), OFFICE_SPEC_SCHEMA_VERSION);
    assert.equal(typeof WORKSPACE_META_SCHEMA_VERSION, "string");

    assert.equal(treeSchemaForUnitKind("doc"), OFFICE_DOC_SCHEMA);
    assert.equal(treeSchemaForUnitKind("slide"), OFFICE_SLIDE_SCHEMA);
    assert.equal(treeSchemaForUnitKind("board"), OFFICE_BOARD_SCHEMA);
    assert.equal(treeSchemaForUnitKind("form"), OFFICE_FORM_SCHEMA);
    assert.equal(treeSchemaForUnitKind("database"), OFFICE_DATABASE_SCHEMA);
    assert.equal(treeSchemaForUnitKind("notebook"), OFFICE_NOTEBOOK_SCHEMA);
    assert.equal(treeSchemaForUnitKind("spec"), OFFICE_SPEC_SCHEMA);
});

test("migrateWorkspaceSnapshot upgrades legacy BAROCSS_FORM_V1 doc into native OFFICE_FORM_SCHEMA idempotently", () => {
    const legacySpec = {
        version: 1,
        title: "고객 피드백",
        description: "의견 수집",
        targetSheetId: "sheet-csat",
        submitLabel: "제출",
        fields: [
            {id: "f-score", label: "만족도", type: "rating", required: true},
            {
                id: "f-reason",
                label: "개선 사유",
                type: "textarea",
                conditionFieldId: "f-score",
                conditionOp: "lte",
                conditionValue: "2",
            },
        ],
    };

    const report = migrateWorkspaceSnapshot({
        version: 1,
        units: [
            {
                id: "form-csat",
                kind: "doc",
                title: "고객 피드백",
                children: [{type: "paragraph", runs: [{text: `${LEGACY_FORM_SPEC_PREFIX}${JSON.stringify(legacySpec)}`, marks: {}}]}],
            },
            {
                id: "doc-1",
                kind: "doc",
                title: "노트",
                children: [{type: "paragraph", runs: [{text: "hello", marks: {}}]}],
            },
        ],
    });

    assert.equal(report.migrated, true);
    assert.equal(report.toVersion, WORKSPACE_SNAPSHOT_SCHEMA_VERSION);
    const migratedForm = report.snapshot.units.find(u => u.id === "form-csat");
    assert.equal(migratedForm?.kind, "form");
    assert.equal(migratedForm?.schemaVersion, OFFICE_FORM_SCHEMA_VERSION);
    assert.equal(migratedForm?.children?.[0]?.type, "form-header");
    assert.equal(migratedForm?.children?.[1]?.type, "form-field");
    assert.equal(migratedForm?.children?.[2]?.attrs?.conditionFieldId, "f-score");
    assert.equal(migratedForm?.children?.[2]?.attrs?.conditionOp, "lte");

    // Re-running migration on already migrated snapshot is a clean no-op
    const secondPass = migrateWorkspaceSnapshot(report.snapshot);
    assert.equal(secondPass.migrated, false);
    assert.equal(secondPass.steps.length, 0);

    // Compatibility check
    const compat = inspectSchemaCompatibility({id: "form-csat", kind: "form", schemaVersion: "legacy-v0"});
    assert.equal(compat.needsMigration, true);
    assert.equal(compat.expectedVersion, OFFICE_FORM_SCHEMA_VERSION);
});
