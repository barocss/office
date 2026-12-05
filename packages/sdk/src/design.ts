import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {LintIssue, UnitLintReport} from "./lint.js";

export type DesignViewport = "desktop" | "tablet" | "mobile" | "component";
export type DesignLayerKind = "rect" | "text" | "button" | "image" | "card" | "input";
export type DesignTokenCategory = "color" | "spacing" | "radius" | "typography";

export interface DesignHeader {
    title: string;
    viewport: DesignViewport;
    description: string;
}

export interface DesignFrameRecord {
    id: string;
    name: string;
    x: number;
    y: number;
    width: number;
    height: number;
    background: string;
}

export interface DesignLayerRecord {
    id: string;
    frameId: string;
    kind: DesignLayerKind;
    name: string;
    x: number;
    y: number;
    width: number;
    height: number;
    fill: string;
    stroke: string;
    text: string;
    radius: number;
    opacity: number;
}

export interface DesignTokenRecord {
    id: string;
    name: string;
    category: DesignTokenCategory;
    value: string;
}

export interface DesignSpec {
    header: DesignHeader;
    frames: DesignFrameRecord[];
    layers: DesignLayerRecord[];
    tokens: DesignTokenRecord[];
}

function escapeXml(raw: string): string {
    return raw.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/**
 * Collaborative CRDT Facade for UI Design Canvases (Artboard Frames, Layers, Design Tokens).
 */
export class DesignFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "design", title: unitId}) as DocUnit;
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
        let hdr = children.find(n => n.type === "design-header");
        if (!hdr) {
            hdr = {
                type: "design-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    viewport: "desktop",
                    description: "",
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): DesignSpec {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "design-header");
        const ha = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const frames: DesignFrameRecord[] = [];
        const layers: DesignLayerRecord[] = [];
        const tokens: DesignTokenRecord[] = [];

        for (const node of children) {
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            if (node.type === "design-frame") {
                const id = String(a.frameId ?? "").trim();
                if (!id) continue;
                frames.push({
                    id,
                    name: typeof a.name === "string" && a.name ? a.name : id,
                    x: typeof a.x === "number" ? a.x : 40,
                    y: typeof a.y === "number" ? a.y : 40,
                    width: typeof a.width === "number" ? a.width : 390,
                    height: typeof a.height === "number" ? a.height : 844,
                    background: typeof a.background === "string" && a.background ? a.background : "#ffffff",
                });
            } else if (node.type === "design-layer") {
                const id = String(a.layerId ?? "").trim();
                if (!id) continue;
                layers.push({
                    id,
                    frameId: String(a.frameId ?? ""),
                    kind: (typeof a.kind === "string" ? a.kind : "rect") as DesignLayerKind,
                    name: typeof a.name === "string" && a.name ? a.name : id,
                    x: typeof a.x === "number" ? a.x : 16,
                    y: typeof a.y === "number" ? a.y : 16,
                    width: typeof a.width === "number" ? a.width : 160,
                    height: typeof a.height === "number" ? a.height : 44,
                    fill: typeof a.fill === "string" && a.fill ? a.fill : "#f4f4f5",
                    stroke: typeof a.stroke === "string" ? a.stroke : "#e4e4e7",
                    text: typeof a.text === "string" ? a.text : "",
                    radius: typeof a.radius === "number" ? a.radius : 8,
                    opacity: typeof a.opacity === "number" ? a.opacity : 1,
                });
            } else if (node.type === "design-token") {
                const id = String(a.tokenId ?? "").trim();
                if (!id) continue;
                tokens.push({
                    id,
                    name: typeof a.name === "string" && a.name ? a.name : id,
                    category: (typeof a.category === "string" ? a.category : "color") as DesignTokenCategory,
                    value: typeof a.value === "string" ? a.value : "",
                });
            }
        }

        return {
            header: {
                title: typeof ha.title === "string" && ha.title ? ha.title : this.unit.id,
                viewport: (typeof ha.viewport === "string" ? ha.viewport : "desktop") as DesignViewport,
                description: typeof ha.description === "string" ? ha.description : "",
            },
            frames,
            layers,
            tokens,
        };
    }

    setHeader(patch: Partial<DesignHeader>): DesignHeader {
        const children = this.readChildren();
        const hdr = this.ensureHeader(children);
        hdr.attrs = {
            ...(hdr.attrs ?? {}),
            ...(patch.title !== undefined ? {title: patch.title} : {}),
            ...(patch.viewport !== undefined ? {viewport: patch.viewport} : {}),
            ...(patch.description !== undefined ? {description: patch.description} : {}),
        };
        this.replaceChildren(children);
        return this.getSpec().header;
    }

    addFrame(input: {
        id?: string;
        name: string;
        x?: number;
        y?: number;
        width?: number;
        height?: number;
        background?: string;
    }): DesignFrameRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "design-frame").length;
        const id = input.id?.trim() || `frame-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "design-frame" && String((n.attrs as Record<string, unknown> | undefined)?.frameId ?? "") === id,
        );
        const frameJson: NodeJSON = {
            type: "design-frame",
            attrs: {
                frameId: id,
                name: input.name,
                x: input.x ?? 40 + count * 440,
                y: input.y ?? 40,
                width: input.width ?? 390,
                height: input.height ?? 640,
                background: input.background ?? "#ffffff",
            },
        };
        if (existingIdx >= 0) children[existingIdx] = frameJson;
        else children.push(frameJson);
        this.replaceChildren(children);
        return this.getSpec().frames.find(f => f.id === id)!;
    }

    removeFrame(frameId: string): boolean {
        const children = this.readChildren();
        const next = children.filter(n => {
            const a = (n.attrs ?? {}) as Record<string, unknown>;
            if (n.type === "design-frame" && a.frameId === frameId) return false;
            if (n.type === "design-layer" && a.frameId === frameId) return false;
            return true;
        });
        if (next.length === children.length) return false;
        this.replaceChildren(next);
        return true;
    }

    addLayer(input: {
        id?: string;
        frameId: string;
        kind?: DesignLayerKind;
        name: string;
        x?: number;
        y?: number;
        width?: number;
        height?: number;
        fill?: string;
        stroke?: string;
        text?: string;
        radius?: number;
        opacity?: number;
    }): DesignLayerRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "design-layer").length;
        const id = input.id?.trim() || `layer-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "design-layer" && String((n.attrs as Record<string, unknown> | undefined)?.layerId ?? "") === id,
        );
        const layerJson: NodeJSON = {
            type: "design-layer",
            attrs: {
                layerId: id,
                frameId: input.frameId,
                kind: input.kind ?? "rect",
                name: input.name,
                x: input.x ?? 24,
                y: input.y ?? 24 + (count % 8) * 64,
                width: input.width ?? 220,
                height: input.height ?? 44,
                fill: input.fill ?? (input.kind === "button" ? "#18181b" : "#f4f4f5"),
                stroke: input.stroke ?? "#e4e4e7",
                text: input.text ?? input.name,
                radius: input.radius ?? 8,
                opacity: input.opacity ?? 1,
            },
        };
        if (existingIdx >= 0) children[existingIdx] = layerJson;
        else children.push(layerJson);
        this.replaceChildren(children);
        return this.getSpec().layers.find(l => l.id === id)!;
    }

    removeLayer(layerId: string): boolean {
        const children = this.readChildren();
        const next = children.filter(
            n => !(n.type === "design-layer" && String((n.attrs as Record<string, unknown> | undefined)?.layerId ?? "") === layerId),
        );
        if (next.length === children.length) return false;
        this.replaceChildren(next);
        return true;
    }

    upsertToken(input: {id?: string; name: string; category?: DesignTokenCategory; value: string}): DesignTokenRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "design-token").length;
        const id = input.id?.trim() || `tok-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "design-token" && String((n.attrs as Record<string, unknown> | undefined)?.tokenId ?? "") === id,
        );
        const tokJson: NodeJSON = {
            type: "design-token",
            attrs: {
                tokenId: id,
                name: input.name,
                category: input.category ?? "color",
                value: input.value,
            },
        };
        if (existingIdx >= 0) children[existingIdx] = tokJson;
        else children.push(tokJson);
        this.replaceChildren(children);
        return this.getSpec().tokens.find(t => t.id === id)!;
    }

    lint(): UnitLintReport {
        const spec = this.getSpec();
        const issues: LintIssue[] = [];
        const frameMap = new Map(spec.frames.map(f => [f.id, f]));

        for (const layer of spec.layers) {
            const frame = frameMap.get(layer.frameId);
            if (!frame) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "DESIGN_ORPHAN_LAYER",
                    location: layer.id,
                    message: `Layer "${layer.name}" (${layer.id}) references missing frame "${layer.frameId}".`,
                });
                continue;
            }
            if (layer.x + layer.width > frame.width || layer.y + layer.height > frame.height) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "DESIGN_LAYER_OVERFLOW",
                    location: layer.id,
                    message: `Layer "${layer.name}" overflows frame "${frame.name}" bounds (${frame.width}×${frame.height}).`,
                });
            }
        }

        const tokenNames = new Set<string>();
        for (const t of spec.tokens) {
            if (tokenNames.has(t.name)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "DESIGN_DUPLICATE_TOKEN",
                    location: t.id,
                    message: `Duplicate design token name "${t.name}".`,
                });
            }
            tokenNames.add(t.name);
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

    exportCssTokens(): string {
        const spec = this.getSpec();
        const lines = [`:root {`];
        for (const t of spec.tokens) {
            const varName = t.name.startsWith("--") ? t.name : `--${t.name}`;
            lines.push(`  ${varName}: ${t.value};`);
        }
        lines.push(`}`);
        return `${lines.join("\n")}\n`;
    }

    exportSvg(): string {
        const spec = this.getSpec();
        const maxX = Math.max(480, ...spec.frames.map(f => f.x + f.width + 40));
        const maxY = Math.max(360, ...spec.frames.map(f => f.y + f.height + 40));
        const parts: string[] = [
            `<svg xmlns="http://www.w3.org/2000/svg" width="${maxX}" height="${maxY}" viewBox="0 0 ${maxX} ${maxY}">`,
            `  <rect width="100%" height="100%" fill="#f4f4f5"/>`,
        ];
        for (const f of spec.frames) {
            parts.push(`  <g transform="translate(${f.x}, ${f.y})">`);
            parts.push(`    <text x="0" y="-8" font-family="sans-serif" font-size="12" fill="#52525b">${escapeXml(f.name)} (${f.width}×${f.height})</text>`);
            parts.push(`    <rect width="${f.width}" height="${f.height}" rx="12" fill="${escapeXml(f.background)}" stroke="#d4d4d8"/>`);
            for (const l of spec.layers.filter(item => item.frameId === f.id)) {
                const textColor = l.kind === "button" ? "#ffffff" : "#18181b";
                parts.push(
                    `    <rect x="${l.x}" y="${l.y}" width="${l.width}" height="${l.height}" rx="${l.radius}" fill="${escapeXml(l.fill)}" stroke="${escapeXml(l.stroke)}" opacity="${l.opacity}"/>`,
                );
                if (l.text) {
                    parts.push(
                        `    <text x="${l.x + 12}" y="${l.y + Math.min(l.height - 10, Math.round(l.height / 2 + 4))}" font-family="sans-serif" font-size="13" fill="${textColor}">${escapeXml(l.text)}</text>`,
                    );
                }
            }
            parts.push(`  </g>`);
        }
        parts.push(`</svg>`);
        return parts.join("\n");
    }
}
