import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {LintIssue, UnitLintReport} from "./lint.js";

export type TimelineTrackKind = "video" | "audio" | "subtitle" | "overlay";

export interface TimelineHeader {
    title: string;
    fps: number;
    resolution: string;
    description: string;
}

export interface TimelineTrackRecord {
    id: string;
    kind: TimelineTrackKind;
    name: string;
    muted: boolean;
    locked: boolean;
    order: number;
}

export interface TimelineClipRecord {
    id: string;
    trackId: string;
    label: string;
    startMs: number;
    durationMs: number;
    sourceUrl?: string;
    text?: string;
    color: string;
}

export interface TimelineMarkerRecord {
    id: string;
    timeMs: number;
    label: string;
    color: string;
    note?: string;
}

export interface TimelineSpec {
    header: TimelineHeader;
    tracks: TimelineTrackRecord[];
    clips: TimelineClipRecord[];
    markers: TimelineMarkerRecord[];
    totalDurationMs: number;
}

function formatSrtTimestamp(ms: number): string {
    const safe = Math.max(0, Math.floor(ms));
    const hours = Math.floor(safe / 3_600_000);
    const minutes = Math.floor((safe % 3_600_000) / 60_000);
    const seconds = Math.floor((safe % 60_000) / 1000);
    const millis = safe % 1000;
    return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}:${String(seconds).padStart(2, "0")},${String(millis).padStart(3, "0")}`;
}

/**
 * Collaborative CRDT Facade for Multi-Track Video / Audio / Subtitle Timelines.
 */
export class TimelineFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "timeline", title: unitId}) as DocUnit;
        } else {
            this.unit = workspace.requireDocUnit(unitId);
        }
    }

    private readChildren(): NodeJSON[] {
        return structuredClone(this.unit.readModel().children ?? []);
    }

    private replaceChildren(next: NodeJSON[]): void {
        const curLen = this.unit.readModel().children?.length ?? 0;
        this.unit.edit([
            ...(next.length > 0 ? [{op: "insert" as const, at: [0], content: next as never}] : []),
            ...(curLen > 0 ? [{op: "delete" as const, at: [next.length], count: curLen}] : []),
        ]);
    }

    private ensureHeader(children: NodeJSON[]): NodeJSON {
        let hdr = children.find(n => n.type === "tl-header");
        if (!hdr) {
            hdr = {
                type: "tl-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    fps: 30,
                    resolution: "1920x1080",
                    description: "",
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): TimelineSpec {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "tl-header");
        const ha = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const tracks: TimelineTrackRecord[] = [];
        const clips: TimelineClipRecord[] = [];
        const markers: TimelineMarkerRecord[] = [];

        for (const node of children) {
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            if (node.type === "tl-track") {
                const id = String(a.trackId ?? "").trim();
                if (!id) continue;
                tracks.push({
                    id,
                    kind: (typeof a.kind === "string" ? a.kind : "video") as TimelineTrackKind,
                    name: typeof a.name === "string" && a.name ? a.name : id,
                    muted: Boolean(a.muted),
                    locked: Boolean(a.locked),
                    order: typeof a.order === "number" ? a.order : tracks.length,
                });
            } else if (node.type === "tl-clip") {
                const id = String(a.clipId ?? "").trim();
                if (!id) continue;
                clips.push({
                    id,
                    trackId: String(a.trackId ?? ""),
                    label: typeof a.label === "string" && a.label ? a.label : id,
                    startMs: typeof a.startMs === "number" ? a.startMs : 0,
                    durationMs: typeof a.durationMs === "number" ? a.durationMs : 3000,
                    ...(typeof a.sourceUrl === "string" && a.sourceUrl ? {sourceUrl: a.sourceUrl} : {}),
                    ...(typeof a.text === "string" && a.text ? {text: a.text} : {}),
                    color: typeof a.color === "string" && a.color ? a.color : "#2563eb",
                });
            } else if (node.type === "tl-marker") {
                const id = String(a.markerId ?? "").trim();
                if (!id) continue;
                markers.push({
                    id,
                    timeMs: typeof a.timeMs === "number" ? a.timeMs : 0,
                    label: typeof a.label === "string" && a.label ? a.label : id,
                    color: typeof a.color === "string" && a.color ? a.color : "#f59e0b",
                    ...(typeof a.note === "string" && a.note ? {note: a.note} : {}),
                });
            }
        }

        tracks.sort((a, b) => a.order - b.order);
        clips.sort((a, b) => a.startMs - b.startMs);
        markers.sort((a, b) => a.timeMs - b.timeMs);

        const totalDurationMs = clips.reduce((acc, c) => Math.max(acc, c.startMs + c.durationMs), 0);

        return {
            header: {
                title: typeof ha.title === "string" && ha.title ? ha.title : this.unit.id,
                fps: typeof ha.fps === "number" ? ha.fps : 30,
                resolution: typeof ha.resolution === "string" && ha.resolution ? ha.resolution : "1920x1080",
                description: typeof ha.description === "string" ? ha.description : "",
            },
            tracks,
            clips,
            markers,
            totalDurationMs,
        };
    }

    setHeader(patch: Partial<TimelineHeader>): TimelineHeader {
        const children = this.readChildren();
        const hdr = this.ensureHeader(children);
        hdr.attrs = {
            ...(hdr.attrs ?? {}),
            ...(patch.title !== undefined ? {title: patch.title} : {}),
            ...(patch.fps !== undefined ? {fps: patch.fps} : {}),
            ...(patch.resolution !== undefined ? {resolution: patch.resolution} : {}),
            ...(patch.description !== undefined ? {description: patch.description} : {}),
        };
        this.replaceChildren(children);
        return this.getSpec().header;
    }

    addTrack(input: {
        id?: string;
        kind: TimelineTrackKind;
        name: string;
        muted?: boolean;
        locked?: boolean;
        order?: number;
    }): TimelineTrackRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "tl-track").length;
        const id = input.id?.trim() || `track-${input.kind}-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "tl-track" && String((n.attrs as Record<string, unknown> | undefined)?.trackId ?? "") === id,
        );
        const nodeJson: NodeJSON = {
            type: "tl-track",
            attrs: {
                trackId: id,
                kind: input.kind,
                name: input.name,
                muted: Boolean(input.muted),
                locked: Boolean(input.locked),
                order: input.order ?? count,
            },
        };
        if (existingIdx >= 0) children[existingIdx] = nodeJson;
        else children.push(nodeJson);
        this.replaceChildren(children);
        return this.getSpec().tracks.find(t => t.id === id)!;
    }

    addClip(input: {
        id?: string;
        trackId: string;
        label: string;
        startMs: number;
        durationMs: number;
        sourceUrl?: string;
        text?: string;
        color?: string;
    }): TimelineClipRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "tl-clip").length;
        const id = input.id?.trim() || `clip-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "tl-clip" && String((n.attrs as Record<string, unknown> | undefined)?.clipId ?? "") === id,
        );
        const nodeJson: NodeJSON = {
            type: "tl-clip",
            attrs: {
                clipId: id,
                trackId: input.trackId,
                label: input.label,
                startMs: Math.max(0, Math.round(input.startMs)),
                durationMs: Math.max(1, Math.round(input.durationMs)),
                sourceUrl: input.sourceUrl ?? "",
                text: input.text ?? "",
                color: input.color ?? "#2563eb",
            },
        };
        if (existingIdx >= 0) children[existingIdx] = nodeJson;
        else children.push(nodeJson);
        this.replaceChildren(children);
        return this.getSpec().clips.find(c => c.id === id)!;
    }

    removeClip(clipId: string): boolean {
        const children = this.readChildren();
        const next = children.filter(
            n => !(n.type === "tl-clip" && (n.attrs as Record<string, unknown> | undefined)?.clipId === clipId),
        );
        if (next.length === children.length) return false;
        this.replaceChildren(next);
        return true;
    }

    addMarker(input: {
        id?: string;
        timeMs: number;
        label: string;
        color?: string;
        note?: string;
    }): TimelineMarkerRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "tl-marker").length;
        const id = input.id?.trim() || `marker-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "tl-marker" && String((n.attrs as Record<string, unknown> | undefined)?.markerId ?? "") === id,
        );
        const nodeJson: NodeJSON = {
            type: "tl-marker",
            attrs: {
                markerId: id,
                timeMs: Math.max(0, Math.round(input.timeMs)),
                label: input.label,
                color: input.color ?? "#f59e0b",
                note: input.note ?? "",
            },
        };
        if (existingIdx >= 0) children[existingIdx] = nodeJson;
        else children.push(nodeJson);
        this.replaceChildren(children);
        return this.getSpec().markers.find(m => m.id === id)!;
    }

    lint(): UnitLintReport {
        const spec = this.getSpec();
        const issues: LintIssue[] = [];
        const trackIds = new Set(spec.tracks.map(t => t.id));
        const byTrack = new Map<string, TimelineClipRecord[]>();

        for (const clip of spec.clips) {
            if (!trackIds.has(clip.trackId)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "TL_MISSING_TRACK",
                    location: clip.id,
                    message: `Clip "${clip.label}" references missing track "${clip.trackId}".`,
                });
                continue;
            }
            const list = byTrack.get(clip.trackId) ?? [];
            list.push(clip);
            byTrack.set(clip.trackId, list);
        }

        for (const [trackId, list] of byTrack.entries()) {
            const sorted = [...list].sort((a, b) => a.startMs - b.startMs);
            for (let i = 1; i < sorted.length; i++) {
                const prev = sorted[i - 1];
                const cur = sorted[i];
                if (prev.startMs + prev.durationMs > cur.startMs) {
                    issues.push({
                        unitId: this.unit.id,
                        kind: "doc",
                        severity: "warning",
                        code: "TL_CLIP_OVERLAP",
                        location: `${trackId}:${cur.id}`,
                        message: `Clip "${cur.label}" overlaps with "${prev.label}" on track "${trackId}".`,
                    });
                }
            }
        }

        const errorCount = issues.filter(i => i.severity === "error").length;
        const warningCount = issues.filter(i => i.severity === "warning").length;
        return {
            unitId: this.unit.id,
            kind: "doc",
            ok: errorCount === 0,
            errorCount,
            warningCount,
            issues,
        };
    }

    exportSrt(): string {
        const spec = this.getSpec();
        const subtitleTrackIds = new Set(spec.tracks.filter(t => t.kind === "subtitle").map(t => t.id));
        const cues = spec.clips
            .filter(c => subtitleTrackIds.has(c.trackId) || Boolean(c.text?.trim()))
            .sort((a, b) => a.startMs - b.startMs);
        if (cues.length === 0) return "";
        return cues
            .map(
                (c, i) =>
                    `${i + 1}\n${formatSrtTimestamp(c.startMs)} --> ${formatSrtTimestamp(c.startMs + c.durationMs)}\n${c.text?.trim() || c.label}\n`,
            )
            .join("\n");
    }

    exportCutlist(): Record<string, unknown> {
        const spec = this.getSpec();
        return {
            title: spec.header.title,
            fps: spec.header.fps,
            resolution: spec.header.resolution,
            totalDurationMs: spec.totalDurationMs,
            tracks: spec.tracks,
            clips: spec.clips,
            markers: spec.markers,
        };
    }
}
