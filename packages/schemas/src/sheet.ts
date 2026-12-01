import {createSpreadsheetSchema, spreadsheetSchemaVersion} from "@barocss/doc-sync";
import type {SpreadsheetSchema} from "@barocss/doc-sync";

/**
 * AI-First collaborative spreadsheet schema.
 * Supports values, formulas, styling, number formatting, and AI provenance/note fields.
 */
export const OFFICE_SHEET_SCHEMA: SpreadsheetSchema = createSpreadsheetSchema({
    domain: "spreadsheet",
    version: 1,
    fields: {
        value: {type: "scalar", default: null},
        formula: {type: "string", default: "", maxLength: 8192},
        fill: {type: "string", default: "", maxLength: 32},
        textColor: {type: "string", default: "", maxLength: 32},
        bold: {type: "boolean", default: false},
        italic: {type: "boolean", default: false},
        align: {type: "string", default: "", values: ["", "left", "center", "right"]},
        fontSize: {type: "number", default: 13, min: 8, max: 36},
        numberFormat: {type: "string", default: "", maxLength: 128},
        mergeRows: {type: "number", default: 1, min: 1, max: 100},
        mergeCols: {type: "number", default: 1, min: 1, max: 52},
        mergedBy: {type: "string", default: "", maxLength: 32},
        condFormat: {type: "string", default: "", maxLength: 64},
        validation: {type: "string", default: "", maxLength: 512},
        border: {type: "string", default: "", maxLength: 64},
        wrapText: {type: "boolean", default: false},
        note: {type: "string", default: "", maxLength: 4096},
    },
});

export const OFFICE_SHEET_SCHEMA_VERSION = spreadsheetSchemaVersion(OFFICE_SHEET_SCHEMA);
