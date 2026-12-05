import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Collaborative Design Canvas Schema (UI Frames, Layers, Design Tokens).
 * Supports multi-user / multi-agent real-time vector & UI layout design with
 * deterministic SVG and CSS token export.
 */
export const OFFICE_DESIGN_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-design",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-design": {
            shape: "flow",
            children: ["design-header", "design-frame", "design-layer", "design-token"],
            default: "design-header",
        },
        "design-header": {
            shape: "text",
            attrs: {
                title: {default: "새 디자인 캔버스"},
                viewport: {default: "desktop", values: ["desktop", "tablet", "mobile", "component"]},
                description: {default: "실시간 협업 UI 프레임 · 컴포넌트 · 디자인 토큰"},
            },
        },
        "design-frame": {
            shape: "atom",
            attrs: {
                frameId: {default: ""},
                name: {default: "Frame 1"},
                x: {default: 40, min: -20000, max: 20000},
                y: {default: 40, min: -20000, max: 20000},
                width: {default: 390, min: 32, max: 8192},
                height: {default: 844, min: 32, max: 8192},
                background: {default: "#ffffff"},
            },
        },
        "design-layer": {
            shape: "atom",
            attrs: {
                layerId: {default: ""},
                frameId: {default: ""},
                kind: {default: "rect", values: ["rect", "text", "button", "image", "card", "input"]},
                name: {default: "Layer"},
                x: {default: 16, min: -10000, max: 10000},
                y: {default: 16, min: -10000, max: 10000},
                width: {default: 160, min: 4, max: 8192},
                height: {default: 44, min: 4, max: 8192},
                fill: {default: "#f4f4f5"},
                stroke: {default: "#e4e4e7"},
                text: {default: ""},
                radius: {default: 8, min: 0, max: 999},
                opacity: {default: 1, min: 0, max: 1},
            },
        },
        "design-token": {
            shape: "atom",
            attrs: {
                tokenId: {default: ""},
                name: {default: "--color-primary"},
                category: {default: "color", values: ["color", "spacing", "radius", "typography"]},
                value: {default: "#2563eb"},
            },
        },
    },
};

checkSchema(OFFICE_DESIGN_SCHEMA);

export const OFFICE_DESIGN_SCHEMA_VERSION = schemaVersion(OFFICE_DESIGN_SCHEMA);
