import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Multi-Track Video / Audio / Subtitle Timeline Schema.
 * Models tracks, time-ranged clips, and playhead markers as stable ID-keyed CRDT atoms
 * so editors and AI agents can trim, caption, and annotate concurrently.
 */
export const OFFICE_TIMELINE_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-timeline",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-timeline": {
            shape: "flow",
            children: ["tl-header", "tl-track", "tl-clip", "tl-marker"],
            default: "tl-header",
        },
        "tl-header": {
            shape: "text",
            attrs: {
                title: {default: "새 영상 타임라인"},
                fps: {default: 30, min: 1, max: 240},
                resolution: {default: "1920x1080"},
                description: {default: "실시간 멀티트랙 영상 · 오디오 · 자막 타임라인"},
            },
        },
        "tl-track": {
            shape: "atom",
            attrs: {
                trackId: {default: ""},
                kind: {default: "video", values: ["video", "audio", "subtitle", "overlay"]},
                name: {default: "Video 1"},
                muted: {default: false},
                locked: {default: false},
                order: {default: 0, min: 0, max: 100},
            },
        },
        "tl-clip": {
            shape: "atom",
            attrs: {
                clipId: {default: ""},
                trackId: {default: ""},
                label: {default: "Clip"},
                startMs: {default: 0, min: 0, max: 86400000},
                durationMs: {default: 3000, min: 1, max: 86400000},
                sourceUrl: {default: ""},
                text: {default: ""},
                color: {default: "#2563eb"},
            },
        },
        "tl-marker": {
            shape: "atom",
            attrs: {
                markerId: {default: ""},
                timeMs: {default: 0, min: 0, max: 86400000},
                label: {default: "Marker"},
                color: {default: "#f59e0b"},
                note: {default: ""},
            },
        },
    },
};

checkSchema(OFFICE_TIMELINE_SCHEMA);

export const OFFICE_TIMELINE_SCHEMA_VERSION = schemaVersion(OFFICE_TIMELINE_SCHEMA);
