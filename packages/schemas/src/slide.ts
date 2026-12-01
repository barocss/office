import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {AttrSpec, DocumentSchema, GraphicSchema} from "@barocss/doc-sync";
import {BUILTIN_GRAPHIC_SCHEMA} from "@barocss/doc-sync";

const frameAttr = (): AttrSpec => ({
    default: {x: 80, y: 80, width: 480, height: 180, rotation: 0, z: 0},
    fields: {
        x: {default: 80, min: -100000, max: 100000},
        y: {default: 80, min: -100000, max: 100000},
        width: {default: 480, min: 1, max: 100000},
        height: {default: 180, min: 1, max: 100000},
        rotation: {default: 0, min: -360, max: 360},
        z: {default: 0, min: -10000, max: 10000},
    },
});

const slideObjects = ["paragraph", "text-box", "shape", "image", "chart", "table", "object-group"];

/**
 * Structured presentation schema (DOM/SVG Phase 1, PixiJS-upgradable Phase 2).
 */
export const OFFICE_SLIDE_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-deck",
    marks: ["bold", "italic", "underline", "strike", "code"],
    markValues: {
        color: {default: "", inherit: true},
        fontSize: {default: 18, min: 8, max: 160, inherit: true},
    },
    nodes: {
        "office-deck": {
            shape: "flow",
            children: ["paragraph", "slide"],
            default: "paragraph",
        },
        slide: {
            shape: "flow",
            children: ["slide-title", ...slideObjects, "speaker-notes"],
            default: "slide-title",
            childRules: {"slide-title": {min: 1, max: 1}, "speaker-notes": {min: 1, max: 1}},
            attrs: {
                layout: {default: "blank", values: ["blank", "title", "two-column", "kpi"]},
                transition: {default: "none", values: ["none", "fade", "slide", "zoom"]},
                showSlideNumber: {default: true, values: [false, true]},
                theme: {default: "clean-paper"},
                canvas: {
                    default: {width: 1280, height: 720, background: "#ffffff"},
                    fields: {
                        width: {default: 1280, min: 100, max: 10000},
                        height: {default: 720, min: 100, max: 10000},
                        background: {default: "#ffffff", pattern: "^#[0-9a-fA-F]{6}$"},
                    },
                },
            },
        },
        "slide-title": {shape: "text"},
        "speaker-notes": {shape: "flow", children: ["paragraph"], default: "paragraph"},
        paragraph: {shape: "text"},
        "text-box": {
            shape: "flow",
            children: ["paragraph"],
            default: "paragraph",
            attrs: {
                frame: frameAttr(),
                fontSize: {default: 24, min: 10, max: 140},
                textAlign: {default: "left", values: ["left", "center", "right"]},
                textColor: {default: "", pattern: "^(#[0-9a-fA-F]{6})?$"},
                groupId: {default: ""},
                fromId: {default: ""},
                toId: {default: ""},
                locked: {default: false, values: [false, true]},
                hidden: {default: false, values: [false, true]},
                shadow: {default: false, values: [false, true]},
            },
        },
        shape: {
            shape: "atom",
            attrs: {
                kind: {
                    default: "rectangle",
                    values: ["rectangle", "ellipse", "diamond", "triangle", "line", "arrow", "frame", "freehand", "text"],
                },
                frame: frameAttr(),
                label: {default: ""},
                points: {default: ""},
                connectorStyle: {default: "curved", values: ["curved", "straight", "elbow"]},
                fill: {default: "#f4f6f8", pattern: "^#[0-9a-fA-F]{6}$"},
                stroke: {default: "#1f2937", pattern: "^#[0-9a-fA-F]{6}$"},
                strokeWidth: {default: 2, min: 0, max: 16},
                dashed: {default: false, values: [false, true]},
                shadow: {default: false, values: [false, true]},
                opacity: {default: 100, min: 10, max: 100},
                radius: {default: 12, min: 0, max: 120},
                groupId: {default: ""},
                fromId: {default: ""},
                toId: {default: ""},
                locked: {default: false, values: [false, true]},
                hidden: {default: false, values: [false, true]},
            },
        },
        image: {
            shape: "atom",
            attrs: {
                src: {default: ""},
                alt: {default: ""},
                frame: frameAttr(),
                groupId: {default: ""},
                fromId: {default: ""},
                toId: {default: ""},
                locked: {default: false, values: [false, true]},
                hidden: {default: false, values: [false, true]},
                shadow: {default: false, values: [false, true]},
            },
        },
        chart: {
            shape: "atom",
            attrs: {
                kind: {default: "bar", values: ["bar", "line", "pie"]},
                title: {default: ""},
                dataJson: {default: ""},
                accentColor: {default: "#2563eb", pattern: "^#[0-9a-fA-F]{6}$"},
                sourceUnitId: {default: ""},
                sourceRange: {default: ""},
                lastSyncedAt: {default: ""},
                frame: frameAttr(),
                groupId: {default: ""},
                locked: {default: false, values: [false, true]},
                hidden: {default: false, values: [false, true]},
                shadow: {default: false, values: [false, true]},
            },
        },
        table: {
            shape: "atom",
            attrs: {
                rowsJson: {default: ""},
                headerFill: {default: "#eff6ff", pattern: "^#[0-9a-fA-F]{6}$"},
                accentColor: {default: "#1d4ed8", pattern: "^#[0-9a-fA-F]{6}$"},
                frame: frameAttr(),
                groupId: {default: ""},
                locked: {default: false, values: [false, true]},
                hidden: {default: false, values: [false, true]},
                shadow: {default: false, values: [false, true]},
            },
        },
        "object-group": {
            shape: "flow",
            children: slideObjects,
            default: "paragraph",
            attrs: {frame: frameAttr()},
        },
    },
};

checkSchema(OFFICE_SLIDE_SCHEMA);

export const OFFICE_SLIDE_SCHEMA_VERSION = schemaVersion(OFFICE_SLIDE_SCHEMA);

/** Re-export built-in 17-node graphic schema for freeform whiteboard / vector boards. */
export const OFFICE_BOARD_SCHEMA: GraphicSchema = BUILTIN_GRAPHIC_SCHEMA;
export const OFFICE_BOARD_SCHEMA_VERSION = schemaVersion(OFFICE_BOARD_SCHEMA);
