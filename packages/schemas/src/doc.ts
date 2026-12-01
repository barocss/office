import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {AttrSpec, DocumentSchema, NodeSpec} from "@barocss/doc-sync";

const textStyle = (): AttrSpec => ({
    default: {
        align: "left",
        spacing: 1,
        indent: 0,
        firstLineIndent: 0,
        spaceBefore: 0,
        spaceAfter: 10,
    },
    fields: {
        align: {default: "left", values: ["left", "center", "right", "justify"]},
        spacing: {default: 1, min: 0.5, max: 4},
        indent: {default: 0, min: 0, max: 12},
        firstLineIndent: {default: 0, min: 0, max: 80},
        spaceBefore: {default: 0, min: 0, max: 120},
        spaceAfter: {default: 10, min: 0, max: 120},
    },
});

const docBlocks = [
    "paragraph",
    "heading1",
    "heading2",
    "heading3",
    "quote",
    "code-block",
    "task",
    "list",
    "callout",
    "toggle",
    "columns",
    "table",
    "figure",
    "equation",
    "toc",
    "embed",
    "divider",
    "page-break",
];

const baseNodes = (): Record<string, NodeSpec> => ({
    paragraph: {
        shape: "text",
        children: ["link", "mention", "binding", "inline-image", "footnote"],
        attrs: {style: textStyle()},
    },
    heading1: {shape: "text", next: "paragraph"},
    heading2: {shape: "text", next: "paragraph"},
    heading3: {shape: "text", next: "paragraph"},
    quote: {shape: "text"},
    "code-block": {shape: "text", attrs: {language: {default: "text"}}},
    task: {shape: "text", attrs: {checked: {default: false, values: [false, true]}}},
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
    footnote: {
        shape: "inline",
        attrs: {
            content: {default: ""},
        },
    },
    "inline-image": {
        shape: "inline",
        attrs: {
            src: {default: ""},
            alt: {default: ""},
            width: {default: 160, min: 1, max: 100000},
            height: {default: 90, min: 1, max: 100000},
        },
    },
    list: {shape: "group", children: ["list-item"], by: ["listType"]},
    "list-item": {
        shape: "text",
        attrs: {
            listType: {default: "bullet", values: ["bullet", "numbered"], inherit: true},
            level: {default: 0, min: 0, max: 12, inherit: true},
        },
    },
    callout: {
        shape: "flow",
        children: ["paragraph", "list", "code-block", "task"],
        default: "paragraph",
        attrs: {
            tone: {default: "info", values: ["info", "warning", "success", "ai"]},
            icon: {default: "sparkle"},
        },
    },
    toggle: {
        shape: "flow",
        children: ["paragraph", "list", "code-block", "task", "table"],
        default: "paragraph",
        attrs: {
            title: {default: "토글 섹션"},
            collapsed: {default: false, values: [false, true]},
        },
    },
    columns: {
        shape: "flow",
        children: ["paragraph", "column"],
        default: "paragraph",
        attrs: {
            count: {default: 2, min: 2, max: 3},
        },
    },
    column: {
        shape: "flow",
        children: ["paragraph", "heading2", "heading3", "list", "callout", "task", "figure", "embed"],
        default: "paragraph",
    },
    figure: {
        shape: "flow",
        children: ["image-block", "caption"],
        default: "image-block",
        childRules: {"image-block": {min: 1, max: 1}},
        attrs: {alt: {default: ""}},
    },
    "image-block": {shape: "text", text: false, children: ["inline-image"]},
    caption: {shape: "text"},
    table: {
        shape: "grid",
        children: ["row"],
        attrs: {
            header: {default: true, values: [false, true]},
            colWidths: {default: ""},
        },
    },
    row: {shape: "row", children: ["cell"]},
    cell: {
        shape: "cell",
        children: ["cell-body"],
        attrs: {
            colspan: {default: 1, min: 1, computed: true},
            rowspan: {default: 1, min: 1, computed: true},
            spanned: {default: false, computed: true},
            backgroundColor: {default: "", pattern: "^(#[0-9a-fA-F]{6})?$"},
        },
    },
    "cell-body": {
        shape: "flow",
        children: ["paragraph", "list"],
        default: "paragraph",
    },
    equation: {shape: "atom", attrs: {latex: {default: "E = mc^2"}}},
    toc: {shape: "atom", attrs: {title: {default: "목차"}}},
    embed: {
        shape: "atom",
        attrs: {
            src: {default: ""},
            kind: {default: "bookmark", values: ["bookmark", "unit", "sheet", "chart", "video"]},
            unitId: {default: ""},
            range: {default: ""},
            title: {default: ""},
        },
    },
    divider: {shape: "atom"},
    "page-break": {shape: "atom"},
});

/**
 * Full Word-Processor-grade collaborative document schema (v2).
 * Includes typography marks (fontFamily, fontSize, sup/sub, color, highlight, link),
 * paragraph geometry, page-break, TOC, footnotes, equations, toggles, callouts, figures, and tables.
 */
export const OFFICE_DOC_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-doc",
    marks: ["bold", "italic", "underline", "strike", "code", "superscript", "subscript"],
    markValues: {
        link: {default: "", pattern: "^(https?://\\S+)?$"},
        color: {default: "", inherit: true},
        highlight: {default: "", inherit: true},
        fontFamily: {default: "", inherit: true},
        fontSize: {default: 15, min: 8, max: 96, inherit: true},
        suggestion: {default: "", values: ["", "insert", "delete"]},
        commentId: {default: ""},
    },
    nodes: {
        ...baseNodes(),
        "office-doc": {
            shape: "flow",
            children: docBlocks,
            default: "paragraph",
        },
    },
};

checkSchema(OFFICE_DOC_SCHEMA);

export const OFFICE_DOC_SCHEMA_VERSION = schemaVersion(OFFICE_DOC_SCHEMA);
