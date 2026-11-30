import assert from "node:assert/strict";
import test from "node:test";
import {checkSchema} from "@barocss/doc-sync";
import {
    OFFICE_BOARD_SCHEMA,
    OFFICE_BOARD_SCHEMA_VERSION,
    OFFICE_DOC_SCHEMA,
    OFFICE_DOC_SCHEMA_VERSION,
    OFFICE_SHEET_SCHEMA,
    OFFICE_SHEET_SCHEMA_VERSION,
    OFFICE_SLIDE_SCHEMA,
    OFFICE_SLIDE_SCHEMA_VERSION,
    WORKSPACE_META_SCHEMA,
    WORKSPACE_META_SCHEMA_VERSION,
    schemaVersionForUnitKind,
    treeSchemaForUnitKind,
} from "@barocss/office-schemas";

test("all office schemas pass doc-sync validation and have deterministic versions", () => {
    checkSchema(OFFICE_DOC_SCHEMA);
    checkSchema(OFFICE_SLIDE_SCHEMA);
    checkSchema(OFFICE_BOARD_SCHEMA);
    checkSchema(WORKSPACE_META_SCHEMA);

    assert.equal(OFFICE_SHEET_SCHEMA.domain, "spreadsheet");
    assert.equal(typeof OFFICE_DOC_SCHEMA_VERSION, "string");
    assert.equal(OFFICE_DOC_SCHEMA_VERSION.length > 10, true);
    assert.equal(schemaVersionForUnitKind("doc"), OFFICE_DOC_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("sheet"), OFFICE_SHEET_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("slide"), OFFICE_SLIDE_SCHEMA_VERSION);
    assert.equal(schemaVersionForUnitKind("board"), OFFICE_BOARD_SCHEMA_VERSION);
    assert.equal(typeof WORKSPACE_META_SCHEMA_VERSION, "string");

    assert.equal(treeSchemaForUnitKind("doc"), OFFICE_DOC_SCHEMA);
    assert.equal(treeSchemaForUnitKind("slide"), OFFICE_SLIDE_SCHEMA);
    assert.equal(treeSchemaForUnitKind("board"), OFFICE_BOARD_SCHEMA);
});
