import type {EditOp, NodeJSON} from "@barocss/doc-sync";
import type {DocUnit} from "@barocss/office-core";

export interface SlideFrame {
    x: number;
    y: number;
    width: number;
    height: number;
    rotation: number;
    z: number;
}

export type SlideShapeKind =
    | "rectangle"
    | "ellipse"
    | "diamond"
    | "triangle"
    | "line"
    | "arrow"
    | "frame"
    | "freehand"
    | "text";
export type SlideConnectorStyle = "curved" | "straight" | "elbow";
export type SlideAlignMode = "left" | "center" | "right" | "top" | "middle" | "bottom" | "distribute-h" | "distribute-v";
export type SlideTransitionKind = "none" | "fade" | "slide" | "zoom";
export type SlideTemplateId = "blank" | "title" | "two-column" | "comparison" | "kpi";

export type SlideChartKind = "bar" | "line" | "pie";

export interface SlideChartDatum {
    label: string;
    value: number;
}

export interface SpacingGuide {
    axis: "x" | "y";
    from: number;
    to: number;
    cross: number;
    dist: number;
}

export interface SlideObjectView {
    /** Stable model path inside the DocUnit root (e.g. [slideChildIdx, objChildIdx]). */
    path: number[];
    id: string;
    type: "text-box" | "shape" | "image" | "chart" | "table";
    frame: SlideFrame;
    text?: string;
    label?: string;
    fontSize?: number;
    textAlign?: "left" | "center" | "right";
    textColor?: string;
    shapeKind?: SlideShapeKind;
    points?: string;
    connectorStyle?: SlideConnectorStyle;
    fill?: string;
    stroke?: string;
    strokeWidth?: number;
    dashed?: boolean;
    shadow?: boolean;
    opacity?: number;
    radius?: number;
    groupId?: string;
    fromId?: string;
    toId?: string;
    locked?: boolean;
    hidden?: boolean;
    src?: string;
    alt?: string;
    chartKind?: SlideChartKind;
    chartTitle?: string;
    chartData?: SlideChartDatum[];
    chartSourceUnitId?: string;
    chartSourceRange?: string;
    chartLastSyncedAt?: string;
    accentColor?: string;
    tableRows?: string[][];
    headerFill?: string;
}

export interface SlideView {
    /** Child index inside office-deck root */
    rootIndex: number;
    slideNumber: number;
    title: string;
    notes: string;
    layout: string;
    transition: SlideTransitionKind;
    canvas: {
        width: number;
        height: number;
        background: string;
    };
    objects: SlideObjectView[];
}

export interface SnapResult {
    x: number;
    y: number;
    guidesX: number[];
    guidesY: number[];
    spacings: SpacingGuide[];
}

function readNodeText(node: NodeJSON | undefined): string {
    if (!node) return "";
    const parts: string[] = [];
    if (node.runs) {
        for (const r of node.runs) {
            if ("text" in r) parts.push(r.text);
        }
    }
    if (node.children) {
        for (const c of node.children) {
            const t = readNodeText(c);
            if (t) parts.push(t);
        }
    }
    return parts.join("\n");
}

function readFrame(attrs: Record<string, unknown> | undefined): SlideFrame {
    const raw = (attrs?.frame ?? {}) as Partial<SlideFrame>;
    return {
        x: typeof raw.x === "number" ? raw.x : 80,
        y: typeof raw.y === "number" ? raw.y : 80,
        width: typeof raw.width === "number" ? raw.width : 320,
        height: typeof raw.height === "number" ? raw.height : 120,
        rotation: typeof raw.rotation === "number" ? raw.rotation : 0,
        z: typeof raw.z === "number" ? raw.z : 0,
    };
}

/**
 * Extracts all structured slides and their absolute-positioned objects from a DocUnit("slide").
 */
function extractGraphicCanvasSlide(unit: DocUnit, root: NodeJSON): SlideView[] {
    const children = root.children ?? [];
    const objects: SlideObjectView[] = [];

    const readGraphicTransformXY = (attrs: Record<string, unknown> | undefined): {x: number; y: number} => {
        const tr = (attrs?.transform ?? {}) as {e?: number; f?: number};
        return {
            x: typeof tr.e === "number" ? tr.e : 80,
            y: typeof tr.f === "number" ? tr.f : 80,
        };
    };
    const readGraphicSize = (attrs: Record<string, unknown> | undefined, dw = 220, dh = 120): {width: number; height: number} => {
        const sz = (attrs?.size ?? {}) as {width?: number; height?: number};
        return {
            width: typeof sz.width === "number" && sz.width > 0 ? sz.width : dw,
            height: typeof sz.height === "number" && sz.height > 0 ? sz.height : dh,
        };
    };
    const readPaintStroke = (kids: readonly NodeJSON[] | undefined): {fill?: string; stroke?: string; strokeWidth?: number} => {
        let fill: string | undefined;
        let stroke: string | undefined;
        let strokeWidth: number | undefined;
        for (const k of kids ?? []) {
            if (k.type === "paint" && typeof k.attrs?.color === "string") fill = k.attrs.color;
            if (k.type === "stroke") {
                if (typeof k.attrs?.color === "string") stroke = k.attrs.color;
                if (typeof k.attrs?.width === "number") strokeWidth = k.attrs.width;
            }
        }
        return {fill, stroke, strokeWidth};
    };

    for (let idx = 0; idx < children.length; idx++) {
        const child = children[idx];
        const path = [idx];
        const name = typeof child.attrs?.name === "string" ? child.attrs.name : "";
        const {x, y} = readGraphicTransformXY(child.attrs);
        const {width, height} = readGraphicSize(child.attrs);
        const hidden = child.attrs?.visible === false;
        const locked = child.attrs?.locked === true;

        if (child.type === "object-group" && name.startsWith("conn:")) {
            // Format: conn:<id>:<fromId>-><toId>:<style>:<dashed>
            const parts = name.split(":");
            const connId = parts[1] || String(idx);
            const endpoints = (parts[2] || "").split("->");
            const fromId = endpoints[0] || "";
            const toId = endpoints[1] || "";
            const styleRaw = parts[3] || "curved";
            const connectorStyle: SlideConnectorStyle =
                styleRaw === "straight" || styleRaw === "elbow" ? styleRaw : "curved";
            const dashed = parts[4] === "1";
            const pathChild = (child.children ?? []).find(c => c.type === "path");
            const labelChild = (child.children ?? []).find(c => c.type === "label");
            const ps = readPaintStroke(pathChild?.children ?? child.children);
            objects.push({
                path,
                id: connId,
                type: "shape",
                shapeKind: "arrow",
                frame: {x, y, width, height, rotation: 0, z: idx},
                fromId,
                toId,
                connectorStyle,
                dashed,
                stroke: ps.stroke ?? "#4f46e5",
                strokeWidth: ps.strokeWidth ?? 2,
                label: readNodeText(labelChild),
                hidden,
                locked,
            });
            continue;
        }

        if (child.type === "object-group" && name.startsWith("freehand:")) {
            // Format: freehand:<id>:<pts>
            const firstColon = name.indexOf(":");
            const secondColon = name.indexOf(":", firstColon + 1);
            const fhId = secondColon > firstColon ? name.slice(firstColon + 1, secondColon) : String(idx);
            const pts = secondColon > 0 ? name.slice(secondColon + 1) : "";
            const pathChild = (child.children ?? []).find(c => c.type === "path");
            const ps = readPaintStroke(pathChild?.children ?? child.children);
            objects.push({
                path,
                id: fhId,
                type: "shape",
                shapeKind: "freehand",
                points: pts,
                frame: {x, y, width, height, rotation: 0, z: idx + 10},
                stroke: ps.stroke ?? "#18181b",
                strokeWidth: ps.strokeWidth ?? 3,
                label: "",
                hidden,
                locked,
            });
            continue;
        }

        if (child.type === "frame" || (child.type === "object-group" && name.startsWith("frame:"))) {
            const frameId = name.startsWith("frame:") ? name.slice("frame:".length) || String(idx) : String(idx);
            const labelChild = (child.children ?? []).find(c => c.type === "label");
            const ps = readPaintStroke(child.children);
            objects.push({
                path,
                id: frameId,
                type: "shape",
                shapeKind: "frame",
                frame: {x, y, width, height, rotation: 0, z: 0},
                fill: ps.fill ?? "#f4f4f5",
                stroke: ps.stroke ?? "#a1a1aa",
                strokeWidth: ps.strokeWidth ?? 1.5,
                dashed: true,
                radius: 14,
                label: readNodeText(labelChild) || (!name.startsWith("frame:") ? name : ""),
                hidden,
                locked,
            });
            continue;
        }

        if (child.type === "label") {
            const textId = name.startsWith("text:") ? name.slice("text:".length) || String(idx) : String(idx);
            objects.push({
                path,
                id: textId,
                type: "shape",
                shapeKind: "text",
                frame: {x, y, width, height, rotation: 0, z: idx + 10},
                fill: "#ffffff",
                stroke: "#09090b",
                strokeWidth: 0,
                radius: 6,
                label: readNodeText(child),
                hidden,
                locked,
            });
            continue;
        }

        if (child.type === "object-group") {
            // Format: card:<id>:<sticky|mindmap> or generic object-group
            const parts = name.startsWith("card:") ? name.split(":") : [];
            const cardId = parts[1] || String(idx);
            const isMindmap = parts[2] === "mindmap";
            const rectChild = (child.children ?? []).find(c => c.type === "rectangle" || c.type === "ellipse");
            const labelChild = (child.children ?? []).find(c => c.type === "label");
            const ps = readPaintStroke(rectChild?.children ?? child.children);
            const cornerRadius =
                typeof rectChild?.attrs?.cornerRadius === "number"
                    ? rectChild.attrs.cornerRadius
                    : isMindmap
                      ? 24
                      : 10;
            objects.push({
                path,
                id: cardId,
                type: "shape",
                shapeKind: rectChild?.type === "ellipse" ? "ellipse" : "rectangle",
                frame: {x, y, width, height, rotation: 0, z: idx + 2},
                fill: ps.fill ?? (isMindmap ? "#eef2ff" : "#fef08a"),
                stroke: ps.stroke ?? (isMindmap ? "#4f46e5" : "#eab308"),
                strokeWidth: ps.strokeWidth ?? 2,
                radius: cornerRadius,
                shadow: true,
                label: readNodeText(labelChild) || (!name.startsWith("card:") ? name : ""),
                hidden,
                locked,
            });
            continue;
        }

        if (child.type === "rectangle" || child.type === "ellipse") {
            const ps = readPaintStroke(child.children);
            const radius = typeof child.attrs?.cornerRadius === "number" ? child.attrs.cornerRadius : 10;
            objects.push({
                path,
                id: String(idx),
                type: "shape",
                shapeKind: child.type,
                frame: {x, y, width, height, rotation: 0, z: idx + 2},
                fill: ps.fill ?? "#fef08a",
                stroke: ps.stroke ?? "#eab308",
                strokeWidth: ps.strokeWidth ?? 2,
                radius,
                label: name,
                hidden,
                locked,
            });
        }
    }

    return [
        {
            rootIndex: 0,
            slideNumber: 1,
            title: unit.id,
            notes: "",
            layout: "blank",
            transition: "none",
            canvas: {width: 1280, height: 720, background: "#f8fafc"},
            objects,
        },
    ];
}

export function extractSlideDeck(unit: DocUnit): SlideView[] {
    const root = unit.readModel();
    if (root.type === "canvas") {
        return extractGraphicCanvasSlide(unit, root);
    }
    const children = root.children ?? [];
    const slides: SlideView[] = [];

    for (let rootIdx = 0; rootIdx < children.length; rootIdx++) {
        const node = children[rootIdx];
        if (node.type !== "slide") continue;

        const canvasRaw = (node.attrs?.canvas ?? {}) as {width?: number; height?: number; background?: string};
        const canvas = {
            width: typeof canvasRaw.width === "number" ? canvasRaw.width : 1280,
            height: typeof canvasRaw.height === "number" ? canvasRaw.height : 720,
            background: typeof canvasRaw.background === "string" ? canvasRaw.background : "#ffffff",
        };

        let title = "";
        let notes = "";
        const objects: SlideObjectView[] = [];
        const slideChildren = node.children ?? [];

        for (let objIdx = 0; objIdx < slideChildren.length; objIdx++) {
            const child = slideChildren[objIdx];
            if (child.type === "slide-title") {
                title = readNodeText(child);
                continue;
            }
            if (child.type === "speaker-notes") {
                notes = readNodeText(child);
                continue;
            }
            if (
                child.type === "text-box" ||
                child.type === "shape" ||
                child.type === "image" ||
                child.type === "chart" ||
                child.type === "table"
            ) {
                const path = [rootIdx, objIdx];
                let chartData: SlideChartDatum[] | undefined;
                if (child.type === "chart") {
                    try {
                        const parsed = typeof child.attrs?.dataJson === "string" && child.attrs.dataJson
                            ? JSON.parse(child.attrs.dataJson)
                            : null;
                        if (Array.isArray(parsed)) {
                            chartData = parsed
                                .filter((d): d is SlideChartDatum => Boolean(d && typeof d.label === "string" && typeof d.value === "number"));
                        }
                    } catch {
                        chartData = undefined;
                    }
                    if (!chartData || chartData.length === 0) {
                        chartData = [
                            {label: "Docs", value: 48},
                            {label: "Sheets", value: 35},
                            {label: "Sync", value: 62},
                        ];
                    }
                }
                let tableRows: string[][] | undefined;
                if (child.type === "table") {
                    try {
                        const parsed = typeof child.attrs?.rowsJson === "string" && child.attrs.rowsJson
                            ? JSON.parse(child.attrs.rowsJson)
                            : null;
                        if (Array.isArray(parsed)) {
                            tableRows = parsed.map(r => (Array.isArray(r) ? r.map(c => String(c ?? "")) : []));
                        }
                    } catch {
                        tableRows = undefined;
                    }
                    if (!tableRows || tableRows.length === 0) {
                        tableRows = [
                            ["항목", "Q3", "Q4"],
                            ["Docs", "42M", "48M"],
                            ["Sheets", "30M", "35M"],
                        ];
                    }
                }
                objects.push({
                    path,
                    id: path.join("."),
                    type: child.type,
                    frame: readFrame(child.attrs),
                    text: child.type === "text-box" ? readNodeText(child) : undefined,
                    label: typeof child.attrs?.label === "string" ? child.attrs.label : "",
                    fontSize: typeof child.attrs?.fontSize === "number" ? child.attrs.fontSize : undefined,
                    textAlign:
                        child.attrs?.textAlign === "center" || child.attrs?.textAlign === "right"
                            ? child.attrs.textAlign
                            : "left",
                    textColor: typeof child.attrs?.textColor === "string" ? child.attrs.textColor : undefined,
                    shapeKind: child.type === "shape" ? ((child.attrs?.kind as SlideShapeKind) ?? "rectangle") : undefined,
                    points: typeof child.attrs?.points === "string" ? child.attrs.points : "",
                    connectorStyle:
                        child.attrs?.connectorStyle === "straight" || child.attrs?.connectorStyle === "elbow"
                            ? child.attrs.connectorStyle
                            : "curved",
                    fill: typeof child.attrs?.fill === "string" ? child.attrs.fill : undefined,
                    stroke: typeof child.attrs?.stroke === "string" ? child.attrs.stroke : undefined,
                    strokeWidth: typeof child.attrs?.strokeWidth === "number" ? child.attrs.strokeWidth : 2,
                    dashed: child.attrs?.dashed === true,
                    shadow: child.attrs?.shadow === true,
                    opacity: typeof child.attrs?.opacity === "number" ? child.attrs.opacity : 100,
                    radius: typeof child.attrs?.radius === "number" ? child.attrs.radius : 12,
                    groupId: typeof child.attrs?.groupId === "string" ? child.attrs.groupId : "",
                    fromId: typeof child.attrs?.fromId === "string" ? child.attrs.fromId : "",
                    toId: typeof child.attrs?.toId === "string" ? child.attrs.toId : "",
                    locked: child.attrs?.locked === true,
                    hidden: child.attrs?.hidden === true,
                    src: typeof child.attrs?.src === "string" ? child.attrs.src : undefined,
                    alt: typeof child.attrs?.alt === "string" ? child.attrs.alt : undefined,
                    chartKind: child.type === "chart" ? ((child.attrs?.kind as SlideChartKind) ?? "bar") : undefined,
                    chartTitle: child.type === "chart" && typeof child.attrs?.title === "string" ? child.attrs.title : undefined,
                    chartData,
                    chartSourceUnitId:
                        child.type === "chart" && typeof child.attrs?.sourceUnitId === "string" && child.attrs.sourceUnitId
                            ? child.attrs.sourceUnitId
                            : undefined,
                    chartSourceRange:
                        child.type === "chart" && typeof child.attrs?.sourceRange === "string" && child.attrs.sourceRange
                            ? child.attrs.sourceRange
                            : undefined,
                    chartLastSyncedAt:
                        child.type === "chart" && typeof child.attrs?.lastSyncedAt === "string" && child.attrs.lastSyncedAt
                            ? child.attrs.lastSyncedAt
                            : undefined,
                    accentColor: typeof child.attrs?.accentColor === "string" ? child.attrs.accentColor : undefined,
                    tableRows,
                    headerFill: typeof child.attrs?.headerFill === "string" ? child.attrs.headerFill : undefined,
                });
            }
        }

        objects.sort((a, b) => a.frame.z - b.frame.z || a.path[1] - b.path[1]);
        const tr = node.attrs?.transition;
        const transition: SlideTransitionKind =
            tr === "fade" || tr === "slide" || tr === "zoom" ? tr : "none";
        slides.push({
            rootIndex: rootIdx,
            slideNumber: slides.length + 1,
            title,
            notes,
            layout: typeof node.attrs?.layout === "string" ? node.attrs.layout : "blank",
            transition,
            canvas,
            objects,
        });
    }

    return slides;
}

export function createSlideNode(options: {
    title?: string;
    background?: string;
    notes?: string;
    objects?: NodeJSON[];
} = {}): NodeJSON {
    return {
        type: "slide",
        attrs: {
            layout: "blank",
            canvas: {
                width: 1280,
                height: 720,
                background: options.background ?? "#ffffff",
            },
        },
        children: [
            {
                type: "slide-title",
                runs: options.title ? [{text: options.title, marks: {}}] : [],
            },
            ...(options.objects ?? []),
            {
                type: "speaker-notes",
                children: [
                    {
                        type: "paragraph",
                        runs: options.notes ? [{text: options.notes, marks: {}}] : [],
                    },
                ],
            },
        ],
    };
}

export function createTextBoxNode(options: {
    text: string;
    frame: Partial<SlideFrame>;
    bold?: boolean;
}): NodeJSON {
    const frame: SlideFrame = {
        x: options.frame.x ?? 120,
        y: options.frame.y ?? 120,
        width: options.frame.width ?? 480,
        height: options.frame.height ?? 110,
        rotation: options.frame.rotation ?? 0,
        z: options.frame.z ?? 10,
    };
    const lines = options.text.split("\n");
    return {
        type: "text-box",
        attrs: {frame},
        children: lines.map(line => ({
            type: "paragraph",
            runs: line ? [{text: line, marks: options.bold ? {bold: true} : {}}] : [],
        })),
    };
}

export function createShapeNode(options: {
    kind: SlideShapeKind;
    frame: Partial<SlideFrame>;
    label?: string;
    points?: string;
    connectorStyle?: SlideConnectorStyle;
    fill?: string;
    stroke?: string;
    strokeWidth?: number;
    dashed?: boolean;
    shadow?: boolean;
    opacity?: number;
    radius?: number;
}): NodeJSON {
    const frame: SlideFrame = {
        x: options.frame.x ?? 160,
        y: options.frame.y ?? 160,
        width: options.frame.width ?? 240,
        height: options.frame.height ?? 140,
        rotation: options.frame.rotation ?? 0,
        z: options.frame.z ?? 1,
    };
    return {
        type: "shape",
        attrs: {
            kind: options.kind,
            frame,
            label: options.label ?? "",
            points: options.points ?? "",
            connectorStyle: options.connectorStyle ?? "curved",
            fill: options.fill ?? "#eff6ff",
            stroke: options.stroke ?? "#2563eb",
            strokeWidth: options.strokeWidth ?? 2,
            dashed: options.dashed ?? false,
            shadow: options.shadow ?? false,
            opacity: options.opacity ?? 100,
            radius: options.radius ?? 12,
        },
    };
}

export function createImageNode(options: {
    src: string;
    alt?: string;
    frame: Partial<SlideFrame>;
}): NodeJSON {
    const frame: SlideFrame = {
        x: options.frame.x ?? 180,
        y: options.frame.y ?? 140,
        width: options.frame.width ?? 480,
        height: options.frame.height ?? 280,
        rotation: options.frame.rotation ?? 0,
        z: options.frame.z ?? 8,
    };
    return {
        type: "image",
        attrs: {
            src: options.src,
            alt: options.alt ?? "Slide Image",
            frame,
        },
    };
}

/**
 * Appends a new blank (or starter) slide into the DocUnit deck.
 */
export function appendSlide(
    unit: DocUnit,
    options: {title?: string; background?: string; notes?: string; objects?: NodeJSON[]} = {},
): number {
    const rootChildren = unit.readModel().children ?? [];
    const insertAt = rootChildren.length;
    const node = createSlideNode(options);
    unit.edit([{op: "insert", at: [insertAt], content: [node]}]);
    return insertAt;
}

export function deleteSlide(unit: DocUnit, rootIndex: number): void {
    unit.edit([{op: "delete", at: [rootIndex], count: 1}]);
}

function slideInsertIndex(unit: DocUnit, slideRootIndex: number): number {
    const slide = unit.readModel().children?.[slideRootIndex];
    const children = slide?.children ?? [];
    // Insert right before speaker-notes (the required last child)
    const notesIdx = children.findIndex(c => c.type === "speaker-notes");
    return notesIdx >= 0 ? notesIdx : children.length;
}

export function addTextBox(
    unit: DocUnit,
    slideRootIndex: number,
    options: {text: string; frame: Partial<SlideFrame>; bold?: boolean},
): number[] {
    const idx = slideInsertIndex(unit, slideRootIndex);
    unit.edit([{op: "insert", at: [slideRootIndex, idx], content: [createTextBoxNode(options)]}]);
    return [slideRootIndex, idx];
}

export function addShape(
    unit: DocUnit,
    slideRootIndex: number,
    options: {
        kind: SlideShapeKind;
        frame: Partial<SlideFrame>;
        label?: string;
        points?: string;
        connectorStyle?: SlideConnectorStyle;
        fill?: string;
        stroke?: string;
        strokeWidth?: number;
        dashed?: boolean;
        shadow?: boolean;
        opacity?: number;
        radius?: number;
    },
): number[] {
    const idx = slideInsertIndex(unit, slideRootIndex);
    unit.edit([{op: "insert", at: [slideRootIndex, idx], content: [createShapeNode(options)]}]);
    return [slideRootIndex, idx];
}

export function addImage(
    unit: DocUnit,
    slideRootIndex: number,
    options: {src: string; alt?: string; frame: Partial<SlideFrame>},
): number[] {
    const idx = slideInsertIndex(unit, slideRootIndex);
    unit.edit([{op: "insert", at: [slideRootIndex, idx], content: [createImageNode(options)]}]);
    return [slideRootIndex, idx];
}

export function duplicateSlide(unit: DocUnit, slideRootIndex: number): number {
    const source = unit.readModel().children?.[slideRootIndex];
    if (!source || source.type !== "slide") return slideRootIndex;
    const cloned = structuredClone(source);
    const insertAt = slideRootIndex + 1;
    unit.edit([{op: "insert", at: [insertAt], content: [cloned]}]);
    return insertAt;
}

export function cloneSlideObjectNodes(
    unit: DocUnit,
    objectPaths: readonly number[][],
    offsetPx = 28,
): NodeJSON[] {
    const model = unit.readModel();
    const clones: NodeJSON[] = [];
    for (const p of objectPaths) {
        const node = model.children?.[p[0]]?.children?.[p[1]];
        if (!node) continue;
        const copy = structuredClone(node);
        const f = readFrame(copy.attrs);
        copy.attrs = {
            ...(copy.attrs ?? {}),
            frame: {...f, x: f.x + offsetPx, y: f.y + offsetPx, z: f.z + 1},
        };
        clones.push(copy);
    }
    return clones;
}

export function pasteSlideObjectNodes(
    unit: DocUnit,
    slideRootIndex: number,
    nodes: readonly NodeJSON[],
): number[][] {
    if (nodes.length === 0) return [];
    const idx = slideInsertIndex(unit, slideRootIndex);
    const cloned = nodes.map(n => structuredClone(n));
    unit.edit([{op: "insert", at: [slideRootIndex, idx], content: cloned}]);
    return cloned.map((_, i) => [slideRootIndex, idx + i]);
}

export function duplicateSlideObjects(
    unit: DocUnit,
    slideRootIndex: number,
    objectPaths: readonly number[][],
): number[][] {
    const clones = cloneSlideObjectNodes(unit, objectPaths, 28);
    return pasteSlideObjectNodes(unit, slideRootIndex, clones);
}

export function deleteSlideObjects(unit: DocUnit, objectPaths: readonly number[][]): void {
    if (objectPaths.length === 0) return;
    const model = unit.readModel();
    const bySlide = new Map<number, Set<number>>();
    for (const p of objectPaths) {
        if (p.length !== 2) continue;
        const [slideIdx, childIdx] = p;
        const slide = model.children?.[slideIdx];
        if (!slide || slide.type !== "slide") continue;
        const child = slide.children?.[childIdx];
        if (!child || child.type === "slide-title" || child.type === "speaker-notes") continue;
        let set = bySlide.get(slideIdx);
        if (!set) {
            set = new Set<number>();
            bySlide.set(slideIdx, set);
        }
        set.add(childIdx);
    }
    if (bySlide.size === 0) return;

    const edits: EditOp[] = [];
    for (const [slideIdx, toDelete] of bySlide.entries()) {
        const slideChildren = model.children?.[slideIdx]?.children ?? [];
        const deletedIds = new Set<string>([...toDelete].map(cIdx => `${slideIdx}.${cIdx}`));

        // Cascade-delete smart connectors attached to any deleted object on this slide
        for (let cIdx = 0; cIdx < slideChildren.length; cIdx++) {
            if (toDelete.has(cIdx)) continue;
            const child = slideChildren[cIdx];
            if (child.type !== "shape") continue;
            const fromId = typeof child.attrs?.fromId === "string" ? child.attrs.fromId : "";
            const toId = typeof child.attrs?.toId === "string" ? child.attrs.toId : "";
            if ((fromId && deletedIds.has(fromId)) || (toId && deletedIds.has(toId))) {
                toDelete.add(cIdx);
            }
        }

        // Compute post-deletion ID remapping for surviving objects so surviving connectors stay bound
        const oldToNewId = new Map<string, string>();
        let nextIdx = 0;
        for (let cIdx = 0; cIdx < slideChildren.length; cIdx++) {
            if (toDelete.has(cIdx)) continue;
            oldToNewId.set(`${slideIdx}.${cIdx}`, `${slideIdx}.${nextIdx}`);
            nextIdx++;
        }

        const connectorRemaps: Array<{newIdx: number; fromId: string; toId: string}> = [];
        nextIdx = 0;
        for (let cIdx = 0; cIdx < slideChildren.length; cIdx++) {
            if (toDelete.has(cIdx)) continue;
            const child = slideChildren[cIdx];
            if (child.type === "shape") {
                const fromId = typeof child.attrs?.fromId === "string" ? child.attrs.fromId : "";
                const toId = typeof child.attrs?.toId === "string" ? child.attrs.toId : "";
                const nextFrom = fromId ? (oldToNewId.get(fromId) ?? fromId) : "";
                const nextTo = toId ? (oldToNewId.get(toId) ?? toId) : "";
                if (nextFrom !== fromId || nextTo !== toId) {
                    connectorRemaps.push({newIdx: nextIdx, fromId: nextFrom, toId: nextTo});
                }
            }
            nextIdx++;
        }

        const sortedDeletes = [...toDelete].sort((a, b) => b - a);
        for (const cIdx of sortedDeletes) {
            edits.push({op: "delete", at: [slideIdx, cIdx], count: 1});
        }
        for (const remap of connectorRemaps) {
            edits.push({
                op: "update",
                at: [slideIdx, remap.newIdx],
                attrs: {fromId: remap.fromId, toId: remap.toId},
            });
        }
    }

    if (edits.length > 0) unit.edit(edits);
}

export function updateTextBoxStyle(
    unit: DocUnit,
    objectPath: number[],
    style: {fontSize?: number; textAlign?: "left" | "center" | "right"; textColor?: string},
): void {
    const attrs: Record<string, unknown> = {};
    if (style.fontSize !== undefined) attrs.fontSize = Math.max(10, Math.min(140, Math.round(style.fontSize)));
    if (style.textAlign !== undefined) attrs.textAlign = style.textAlign;
    if (style.textColor !== undefined) attrs.textColor = style.textColor;
    if (Object.keys(attrs).length > 0) {
        unit.edit([{op: "update", at: objectPath, attrs}]);
    }
}

export function alignObjects(
    unit: DocUnit,
    objects: readonly SlideObjectView[],
    mode: SlideAlignMode,
    canvasWidth = 1280,
    canvasHeight = 720,
): void {
    if (objects.length === 0) return;
    const edits: EditOp[] = [];
    const multi = objects.length > 1;

    const minX = multi ? Math.min(...objects.map(o => o.frame.x)) : 0;
    const maxX = multi ? Math.max(...objects.map(o => o.frame.x + o.frame.width)) : canvasWidth;
    const minY = multi ? Math.min(...objects.map(o => o.frame.y)) : 0;
    const maxY = multi ? Math.max(...objects.map(o => o.frame.y + o.frame.height)) : canvasHeight;
    const midX = (minX + maxX) / 2;
    const midY = (minY + maxY) / 2;

    if (mode === "distribute-h" && objects.length >= 3) {
        const sorted = [...objects].sort((a, b) => a.frame.x - b.frame.x);
        const totalObjW = sorted.reduce((acc, o) => acc + o.frame.width, 0);
        const span = sorted[sorted.length - 1].frame.x + sorted[sorted.length - 1].frame.width - sorted[0].frame.x;
        const gap = (span - totalObjW) / (sorted.length - 1);
        let curX = sorted[0].frame.x;
        for (const obj of sorted) {
            edits.push({op: "update", at: obj.path, attrs: {frame: {x: Math.round(curX)}}});
            curX += obj.frame.width + gap;
        }
    } else if (mode === "distribute-v" && objects.length >= 3) {
        const sorted = [...objects].sort((a, b) => a.frame.y - b.frame.y);
        const totalObjH = sorted.reduce((acc, o) => acc + o.frame.height, 0);
        const span = sorted[sorted.length - 1].frame.y + sorted[sorted.length - 1].frame.height - sorted[0].frame.y;
        const gap = (span - totalObjH) / (sorted.length - 1);
        let curY = sorted[0].frame.y;
        for (const obj of sorted) {
            edits.push({op: "update", at: obj.path, attrs: {frame: {y: Math.round(curY)}}});
            curY += obj.frame.height + gap;
        }
    } else {
        for (const obj of objects) {
            if (mode === "left") edits.push({op: "update", at: obj.path, attrs: {frame: {x: Math.round(minX)}}});
            if (mode === "center") edits.push({op: "update", at: obj.path, attrs: {frame: {x: Math.round(midX - obj.frame.width / 2)}}});
            if (mode === "right") edits.push({op: "update", at: obj.path, attrs: {frame: {x: Math.round(maxX - obj.frame.width)}}});
            if (mode === "top") edits.push({op: "update", at: obj.path, attrs: {frame: {y: Math.round(minY)}}});
            if (mode === "middle") edits.push({op: "update", at: obj.path, attrs: {frame: {y: Math.round(midY - obj.frame.height / 2)}}});
            if (mode === "bottom") edits.push({op: "update", at: obj.path, attrs: {frame: {y: Math.round(maxY - obj.frame.height)}}});
        }
    }

    if (edits.length > 0) unit.edit(edits);
}

export function bringToFront(unit: DocUnit, target: SlideObjectView, allObjects: readonly SlideObjectView[]): void {
    const maxZ = Math.max(0, ...allObjects.map(o => o.frame.z));
    updateObjectFrame(unit, target.path, {z: maxZ + 1});
}

export function sendToBack(unit: DocUnit, target: SlideObjectView, allObjects: readonly SlideObjectView[]): void {
    const minZ = Math.min(0, ...allObjects.map(o => o.frame.z));
    updateObjectFrame(unit, target.path, {z: minZ - 1});
}

export function updateObjectFrame(
    unit: DocUnit,
    objectPath: number[],
    patch: Partial<SlideFrame>,
): void {
    const rounded: Partial<SlideFrame> = {};
    if (patch.x !== undefined) rounded.x = Math.round(patch.x);
    if (patch.y !== undefined) rounded.y = Math.round(patch.y);
    if (patch.width !== undefined) rounded.width = Math.max(24, Math.round(patch.width));
    if (patch.height !== undefined) rounded.height = Math.max(24, Math.round(patch.height));
    if (patch.rotation !== undefined) rounded.rotation = Math.max(-360, Math.min(360, Math.round(patch.rotation)));
    if (patch.z !== undefined) rounded.z = Math.round(patch.z);
    unit.edit([{op: "update", at: objectPath, attrs: {frame: rounded}}]);
}

export function updateShapeStyle(
    unit: DocUnit,
    objectPath: number[],
    style: {
        label?: string;
        points?: string;
        connectorStyle?: SlideConnectorStyle;
        fill?: string;
        stroke?: string;
        strokeWidth?: number;
        dashed?: boolean;
        shadow?: boolean;
        opacity?: number;
        radius?: number;
    },
): void {
    const attrs: Record<string, unknown> = {};
    if (style.label !== undefined) attrs.label = style.label;
    if (style.points !== undefined) attrs.points = style.points;
    if (style.connectorStyle !== undefined) attrs.connectorStyle = style.connectorStyle;
    if (style.fill !== undefined) attrs.fill = style.fill;
    if (style.stroke !== undefined) attrs.stroke = style.stroke;
    if (style.strokeWidth !== undefined) attrs.strokeWidth = Math.max(0, Math.min(16, Math.round(style.strokeWidth)));
    if (style.dashed !== undefined) attrs.dashed = style.dashed;
    if (style.shadow !== undefined) attrs.shadow = style.shadow;
    if (style.opacity !== undefined) attrs.opacity = Math.max(10, Math.min(100, Math.round(style.opacity)));
    if (style.radius !== undefined) attrs.radius = Math.max(0, Math.min(120, Math.round(style.radius)));
    if (Object.keys(attrs).length > 0) {
        unit.edit([{op: "update", at: objectPath, attrs}]);
    }
}

export function updateObjectMeta(
    unit: DocUnit,
    objectPath: number[],
    meta: {locked?: boolean; hidden?: boolean; groupId?: string; shadow?: boolean},
): void {
    const attrs: Record<string, unknown> = {};
    if (meta.locked !== undefined) attrs.locked = meta.locked;
    if (meta.hidden !== undefined) attrs.hidden = meta.hidden;
    if (meta.groupId !== undefined) attrs.groupId = meta.groupId;
    if (meta.shadow !== undefined) attrs.shadow = meta.shadow;
    if (Object.keys(attrs).length > 0) {
        unit.edit([{op: "update", at: objectPath, attrs}]);
    }
}

export function groupSlideObjects(unit: DocUnit, objects: readonly SlideObjectView[]): string {
    if (objects.length < 2) return "";
    const groupId = `grp-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
    unit.edit(objects.map(o => ({op: "update", at: o.path, attrs: {groupId}})));
    return groupId;
}

export function ungroupSlideObjects(unit: DocUnit, objects: readonly SlideObjectView[]): void {
    if (objects.length === 0) return;
    unit.edit(objects.map(o => ({op: "update", at: o.path, attrs: {groupId: ""}})));
}

export function reorderSlide(unit: DocUnit, fromRootIndex: number, toRootIndex: number): void {
    if (fromRootIndex === toRootIndex) return;
    const children = unit.readModel().children ?? [];
    const target = children[fromRootIndex];
    if (!target || target.type !== "slide") return;
    const cloned = structuredClone(target);
    const adjustedDest = toRootIndex > fromRootIndex ? toRootIndex : toRootIndex;
    unit.edit([
        {op: "delete", at: [fromRootIndex], count: 1},
        {op: "insert", at: [adjustedDest], content: [cloned]},
    ]);
}

export function updateSlideTransition(
    unit: DocUnit,
    slideRootIndex: number,
    transition: SlideTransitionKind,
): void {
    unit.edit([{op: "update", at: [slideRootIndex], attrs: {transition}}]);
}

export const SLIDE_LAYOUT_TEMPLATES: ReadonlyArray<{id: SlideTemplateId; label: string; desc: string}> = [
    {id: "blank", label: "빈 슬라이드", desc: "자유 배치 캔버스"},
    {id: "title", label: "표지 타이틀", desc: "중앙 대제목 + 부제목"},
    {id: "two-column", label: "2단 본문", desc: "제목 + 좌우 2컬럼 카드"},
    {id: "comparison", label: "비교 레이아웃", desc: "Before / After 대비"},
    {id: "kpi", label: "KPI 대시보드", desc: "핵심 지표 3카드"},
];

export function appendSlideFromTemplate(unit: DocUnit, template: SlideTemplateId, slideNumber = 1): number {
    if (template === "title") {
        return appendSlide(unit, {
            title: `표지 ${slideNumber}`,
            background: "#1e293b",
            objects: [
                createShapeNode({kind: "rectangle", frame: {x: 84, y: 210, width: 120, height: 10, z: 2}, fill: "#3b82f6", stroke: "#3b82f6"}),
                createTextBoxNode({text: "프레젠테이션 대제목", frame: {x: 84, y: 246, width: 1080, height: 110, z: 10}, bold: true}),
                createTextBoxNode({text: "부제목 또는 발표자 · 날짜를 입력하세요", frame: {x: 84, y: 374, width: 880, height: 72, z: 11}}),
            ],
        });
    }
    if (template === "two-column") {
        return appendSlide(unit, {
            title: `2단 슬라이드 ${slideNumber}`,
            background: "#ffffff",
            objects: [
                createTextBoxNode({text: "핵심 아젠다 요약", frame: {x: 80, y: 64, width: 1120, height: 80, z: 10}, bold: true}),
                {
                    type: "shape",
                    attrs: {kind: "rectangle", frame: {x: 80, y: 176, width: 540, height: 460, rotation: 0, z: 2}, fill: "#f8fafc", stroke: "#cbd5e1", label: "좌측 섹션 내용을 입력하세요", shadow: true},
                },
                {
                    type: "shape",
                    attrs: {kind: "rectangle", frame: {x: 660, y: 176, width: 540, height: 460, rotation: 0, z: 3}, fill: "#eff6ff", stroke: "#93c5fd", label: "우측 섹션 내용을 입력하세요", shadow: true},
                },
            ],
        });
    }
    if (template === "comparison") {
        return appendSlide(unit, {
            title: `비교 ${slideNumber}`,
            background: "#f8fafc",
            objects: [
                createTextBoxNode({text: "As-Is vs To-Be 비교", frame: {x: 80, y: 58, width: 1120, height: 76, z: 10}, bold: true}),
                {
                    type: "shape",
                    attrs: {kind: "rectangle", frame: {x: 80, y: 170, width: 490, height: 450, rotation: 0, z: 2}, fill: "#fef2f2", stroke: "#f87171", label: "기존 방식 (As-Is)\n• 이중 스토어 동기화 지연\n• 수동 서식 작업", shadow: true},
                },
                createShapeNode({kind: "arrow", frame: {x: 590, y: 375, width: 100, height: 44, z: 6}, fill: "#2563eb", stroke: "#2563eb"}),
                {
                    type: "shape",
                    attrs: {kind: "rectangle", frame: {x: 710, y: 170, width: 490, height: 450, rotation: 0, z: 3}, fill: "#ecfdf5", stroke: "#10b981", label: "DocOffice 방식 (To-Be)\n• 단일 doc-sync CRDT\n• 실시간 MCP AI 협업", shadow: true},
                },
            ],
        });
    }
    if (template === "kpi") {
        return appendSlide(unit, {
            title: `KPI ${slideNumber}`,
            background: "#ffffff",
            objects: [
                createTextBoxNode({text: "분기 핵심 KPI 하이라이트", frame: {x: 80, y: 64, width: 1120, height: 80, z: 10}, bold: true}),
                {
                    type: "shape",
                    attrs: {kind: "rectangle", frame: {x: 80, y: 200, width: 344, height: 340, rotation: 0, z: 2}, fill: "#eff6ff", stroke: "#2563eb", label: "₩1.45억\nQ4 총 매출 (+28%)", shadow: true},
                },
                {
                    type: "shape",
                    attrs: {kind: "rectangle", frame: {x: 468, y: 200, width: 344, height: 340, rotation: 0, z: 3}, fill: "#ecfdf5", stroke: "#059669", label: "99.98%\n실시간 CRDT 동기화율", shadow: true},
                },
                {
                    type: "shape",
                    attrs: {kind: "rectangle", frame: {x: 856, y: 200, width: 344, height: 340, rotation: 0, z: 4}, fill: "#ede9fe", stroke: "#7c3aed", label: "3.4x\nAI 공동 저작 생산성", shadow: true},
                },
            ],
        });
    }
    return appendSlide(unit, {
        title: `슬라이드 ${slideNumber}`,
        background: "#ffffff",
        objects: [createTextBoxNode({text: `슬라이드 ${slideNumber} 제목`, frame: {x: 96, y: 80, width: 1088, height: 84, z: 10}, bold: true})],
    });
}

export function updateSlideBackground(unit: DocUnit, slideRootIndex: number, background: string): void {
    unit.edit([{op: "update", at: [slideRootIndex], attrs: {canvas: {background}}}]);
}

export function updateTextBoxContent(unit: DocUnit, objectPath: number[], nextText: string): void {
    const model = unit.readModel();
    const slide = model.children?.[objectPath[0]];
    const box = slide?.children?.[objectPath[1]];
    if (!box || box.type !== "text-box") return;

    const existingLines = box.children ?? [];
    const edits: EditOp[] = [];

    // Remove extra trailing paragraphs beyond the first
    for (let i = existingLines.length - 1; i >= 1; i--) {
        edits.push({op: "delete", at: [...objectPath, i], count: 1});
    }
    const firstLen = readNodeText(existingLines[0]).length;
    if (firstLen > 0) {
        edits.push({op: "delete", at: [...objectPath, 0, 0], count: firstLen});
    }

    const lines = nextText.replace(/\r\n/g, "\n").split("\n");
    for (let i = 0; i < lines.length; i++) {
        if (i > 0) edits.push({op: "split", at: [...objectPath, i - 1, lines[i - 1].length]});
        if (lines[i].length > 0) {
            edits.push({op: "insert", at: [...objectPath, i, 0], content: lines[i]});
        }
    }

    if (edits.length > 0) unit.edit(edits);
}

export function updateSlideNotes(unit: DocUnit, slideRootIndex: number, notes: string): void {
    const slide = unit.readModel().children?.[slideRootIndex];
    const children = slide?.children ?? [];
    const notesIdx = children.findIndex(c => c.type === "speaker-notes");
    if (notesIdx < 0) return;

    const notesNode = children[notesIdx];
    const firstPara = notesNode.children?.[0];
    const currentLen = readNodeText(firstPara).length;
    const edits: EditOp[] = [];
    if (currentLen > 0) edits.push({op: "delete", at: [slideRootIndex, notesIdx, 0, 0], count: currentLen});
    if (notes.length > 0) edits.push({op: "insert", at: [slideRootIndex, notesIdx, 0, 0], content: notes});
    if (edits.length > 0) unit.edit(edits);
}

export function deleteSlideObject(unit: DocUnit, objectPath: number[]): void {
    deleteSlideObjects(unit, [objectPath]);
}

/**
 * Figma/Keynote-style smart alignment snapping against slide center and sibling object edges.
 */
export function snapFrameToGuides(
    moving: {x: number; y: number; width: number; height: number},
    siblings: readonly SlideObjectView[],
    canvasWidth: number,
    canvasHeight: number,
    threshold = 8,
): SnapResult {
    const targetsX: number[] = [0, canvasWidth / 2, canvasWidth];
    const targetsY: number[] = [0, canvasHeight / 2, canvasHeight];

    for (const s of siblings) {
        targetsX.push(s.frame.x, s.frame.x + s.frame.width / 2, s.frame.x + s.frame.width);
        targetsY.push(s.frame.y, s.frame.y + s.frame.height / 2, s.frame.y + s.frame.height);
    }

    let snappedX = moving.x;
    let bestDx = threshold + 1;
    const guidesX: number[] = [];

    const anchorsX = [
        {offset: 0, pos: moving.x},
        {offset: moving.width / 2, pos: moving.x + moving.width / 2},
        {offset: moving.width, pos: moving.x + moving.width},
    ];
    for (const t of targetsX) {
        for (const a of anchorsX) {
            const dist = Math.abs(a.pos - t);
            if (dist < bestDx) {
                bestDx = dist;
                snappedX = t - a.offset;
                guidesX.length = 0;
                guidesX.push(t);
            }
        }
    }

    let snappedY = moving.y;
    let bestDy = threshold + 1;
    const guidesY: number[] = [];

    const anchorsY = [
        {offset: 0, pos: moving.y},
        {offset: moving.height / 2, pos: moving.y + moving.height / 2},
        {offset: moving.height, pos: moving.y + moving.height},
    ];
    for (const t of targetsY) {
        for (const a of anchorsY) {
            const dist = Math.abs(a.pos - t);
            if (dist < bestDy) {
                bestDy = dist;
                snappedY = t - a.offset;
                guidesY.length = 0;
                guidesY.push(t);
            }
        }
    }

    const spacings: SpacingGuide[] = [];
    const finalX = Math.round(snappedX);
    const finalY = Math.round(snappedY);

    // Figma-style equal-spacing horizontal & vertical gap detection between siblings
    const horizSiblings = siblings
        .filter(s => s.frame.y < finalY + moving.height && s.frame.y + s.frame.height > finalY)
        .sort((a, b) => a.frame.x - b.frame.x);
    let leftNeighbor: SlideObjectView | null = null;
    let rightNeighbor: SlideObjectView | null = null;
    for (const s of horizSiblings) {
        if (s.frame.x + s.frame.width <= finalX + threshold) leftNeighbor = s;
        else if (!rightNeighbor && s.frame.x >= finalX + moving.width - threshold) rightNeighbor = s;
    }
    if (leftNeighbor && rightNeighbor) {
        const leftEdge = leftNeighbor.frame.x + leftNeighbor.frame.width;
        const rightEdge = rightNeighbor.frame.x;
        const available = rightEdge - leftEdge - moving.width;
        if (available >= 8) {
            const idealX = leftEdge + available / 2;
            if (Math.abs(finalX - idealX) <= threshold) {
                snappedX = idealX;
                const gap = Math.round(available / 2);
                const cross = Math.round(finalY + moving.height / 2);
                spacings.push(
                    {axis: "x", from: leftEdge, to: Math.round(idealX), cross, dist: gap},
                    {axis: "x", from: Math.round(idealX + moving.width), to: rightEdge, cross, dist: gap},
                );
            }
        }
    }

    const vertSiblings = siblings
        .filter(s => s.frame.x < finalX + moving.width && s.frame.x + s.frame.width > finalX)
        .sort((a, b) => a.frame.y - b.frame.y);
    let topNeighbor: SlideObjectView | null = null;
    let bottomNeighbor: SlideObjectView | null = null;
    for (const s of vertSiblings) {
        if (s.frame.y + s.frame.height <= finalY + threshold) topNeighbor = s;
        else if (!bottomNeighbor && s.frame.y >= finalY + moving.height - threshold) bottomNeighbor = s;
    }
    if (topNeighbor && bottomNeighbor) {
        const topEdge = topNeighbor.frame.y + topNeighbor.frame.height;
        const bottomEdge = bottomNeighbor.frame.y;
        const available = bottomEdge - topEdge - moving.height;
        if (available >= 8) {
            const idealY = topEdge + available / 2;
            if (Math.abs(finalY - idealY) <= threshold) {
                snappedY = idealY;
                const gap = Math.round(available / 2);
                const cross = Math.round(finalX + moving.width / 2);
                spacings.push(
                    {axis: "y", from: topEdge, to: Math.round(idealY), cross, dist: gap},
                    {axis: "y", from: Math.round(idealY + moving.height), to: bottomEdge, cross, dist: gap},
                );
            }
        }
    }

    return {
        x: Math.round(snappedX),
        y: Math.round(snappedY),
        guidesX: bestDx <= threshold ? guidesX : [],
        guidesY: bestDy <= threshold ? guidesY : [],
        spacings,
    };
}

/**
 * Computes an arrow connector frame spanning cleanly between the outer borders of two slide shapes.
 */
export function computeConnectorFrame(from: SlideFrame, to: SlideFrame, z = 4): SlideFrame {
    const ax = from.x + from.width / 2;
    const ay = from.y + from.height / 2;
    const bx = to.x + to.width / 2;
    const by = to.y + to.height / 2;
    const dx = bx - ax;
    const dy = by - ay;
    const dist = Math.hypot(dx, dy) || 1;
    const ux = dx / dist;
    const uy = dy / dist;

    // Intersect ray with rectangle half-extents + 6px breathing gap
    const padA = Math.min(Math.abs(from.width / 2 / (ux || 1e-6)), Math.abs(from.height / 2 / (uy || 1e-6))) + 6;
    const padB = Math.min(Math.abs(to.width / 2 / (ux || 1e-6)), Math.abs(to.height / 2 / (uy || 1e-6))) + 6;
    const sx = ax + ux * Math.min(padA, dist * 0.42);
    const sy = ay + uy * Math.min(padA, dist * 0.42);
    const ex = bx - ux * Math.min(padB, dist * 0.42);
    const ey = by - uy * Math.min(padB, dist * 0.42);

    const len = Math.max(24, Math.round(Math.hypot(ex - sx, ey - sy)));
    const midX = (sx + ex) / 2;
    const midY = (sy + ey) / 2;
    const h = 36;
    const rotation = Math.round((Math.atan2(ey - sy, ex - sx) * 180) / Math.PI);

    return {
        x: Math.round(midX - len / 2),
        y: Math.round(midY - h / 2),
        width: len,
        height: h,
        rotation,
        z,
    };
}

/**
 * Inserts a smart arrow connector linking two slide objects (`fromObj.id` -> `toObj.id`).
 */
export function connectSlideObjects(
    unit: DocUnit,
    slideRootIndex: number,
    fromObj: SlideObjectView,
    toObj: SlideObjectView,
    stroke = "#4f46e5",
): number[] {
    const frame = computeConnectorFrame(fromObj.frame, toObj.frame, Math.max(fromObj.frame.z, toObj.frame.z) + 1);
    const idx = slideInsertIndex(unit, slideRootIndex);
    unit.edit([
        {
            op: "insert",
            at: [slideRootIndex, idx],
            content: [
                {
                    type: "shape",
                    attrs: {
                        kind: "arrow",
                        frame,
                        fill: stroke,
                        stroke,
                        strokeWidth: 3,
                        fromId: fromObj.id,
                        toId: toObj.id,
                    },
                },
            ],
        },
    ]);
    return [slideRootIndex, idx];
}

/**
 * Recomputes CRDT frames of all smart connectors on a slide after connected objects move or resize.
 */
export function syncSlideConnectors(unit: DocUnit, slide: SlideView): number {
    const byId = new Map(slide.objects.map(o => [o.id, o]));
    let updated = 0;
    for (const obj of slide.objects) {
        if (obj.type !== "shape" || !obj.fromId || !obj.toId) continue;
        const a = byId.get(obj.fromId);
        const b = byId.get(obj.toId);
        if (!a || !b) continue;
        const nextFrame = computeConnectorFrame(a.frame, b.frame, obj.frame.z);
        if (
            nextFrame.x !== obj.frame.x ||
            nextFrame.y !== obj.frame.y ||
            nextFrame.width !== obj.frame.width ||
            nextFrame.rotation !== obj.frame.rotation
        ) {
            updateObjectFrame(unit, obj.path, nextFrame);
            updated++;
        }
    }
    return updated;
}

/**
 * Inserts a native live Chart object (bar / line / pie) onto a slide.
 */
export function addChart(
    unit: DocUnit,
    slideRootIndex: number,
    options: {
        kind?: SlideChartKind;
        title?: string;
        data?: SlideChartDatum[];
        accentColor?: string;
        sourceUnitId?: string;
        sourceRange?: string;
        frame?: Partial<SlideFrame>;
    } = {},
): number[] {
    const idx = slideInsertIndex(unit, slideRootIndex);
    const data = options.data ?? [
        {label: "Docs", value: 48},
        {label: "Sheets", value: 35},
        {label: "Sync", value: 62},
    ];
    const frame: SlideFrame = {
        x: options.frame?.x ?? 180,
        y: options.frame?.y ?? 210,
        width: options.frame?.width ?? 460,
        height: options.frame?.height ?? 280,
        rotation: options.frame?.rotation ?? 0,
        z: options.frame?.z ?? idx + 4,
    };
    unit.edit([
        {
            op: "insert",
            at: [slideRootIndex, idx],
            content: [
                {
                    type: "chart",
                    attrs: {
                        kind: options.kind ?? "bar",
                        title: options.title ?? "Q4 제품별 매출 (백만원)",
                        dataJson: JSON.stringify(data),
                        accentColor: options.accentColor ?? "#2563eb",
                        sourceUnitId: options.sourceUnitId ?? "",
                        sourceRange: options.sourceRange ?? "",
                        lastSyncedAt: options.sourceUnitId ? new Date().toISOString() : "",
                        frame,
                        shadow: true,
                    },
                },
            ],
        },
    ]);
    return [slideRootIndex, idx];
}

export function updateSlideChart(
    unit: DocUnit,
    path: number[],
    patch: {
        kind?: SlideChartKind;
        title?: string;
        data?: SlideChartDatum[];
        accentColor?: string;
        sourceUnitId?: string;
        sourceRange?: string;
        lastSyncedAt?: string;
    },
): void {
    const attrs: Record<string, unknown> = {};
    if (patch.kind !== undefined) attrs.kind = patch.kind;
    if (patch.title !== undefined) attrs.title = patch.title;
    if (patch.data !== undefined) attrs.dataJson = JSON.stringify(patch.data);
    if (patch.accentColor !== undefined) attrs.accentColor = patch.accentColor;
    if (patch.sourceUnitId !== undefined) attrs.sourceUnitId = patch.sourceUnitId;
    if (patch.sourceRange !== undefined) attrs.sourceRange = patch.sourceRange;
    if (patch.lastSyncedAt !== undefined) attrs.lastSyncedAt = patch.lastSyncedAt;
    if (Object.keys(attrs).length === 0) return;
    unit.edit([{op: "update", at: path, attrs}]);
}

/**
 * Inserts a native inline-editable Data Table object onto a slide.
 */
export function addTable(
    unit: DocUnit,
    slideRootIndex: number,
    options: {
        rows?: string[][];
        headerFill?: string;
        accentColor?: string;
        frame?: Partial<SlideFrame>;
    } = {},
): number[] {
    const idx = slideInsertIndex(unit, slideRootIndex);
    const rows = options.rows ?? [
        ["제품군", "Q3 실적", "Q4 목표", "상태"],
        ["Docs Word", "₩42M", "₩48M", "초과 달성"],
        ["Sheets Canvas", "₩30M", "₩35M", "진행 중"],
        ["Enterprise Sync", "₩51M", "₩62M", "초과 달성"],
    ];
    const frame: SlideFrame = {
        x: options.frame?.x ?? 160,
        y: options.frame?.y ?? 220,
        width: options.frame?.width ?? 620,
        height: options.frame?.height ?? 240,
        rotation: options.frame?.rotation ?? 0,
        z: options.frame?.z ?? idx + 4,
    };
    unit.edit([
        {
            op: "insert",
            at: [slideRootIndex, idx],
            content: [
                {
                    type: "table",
                    attrs: {
                        rowsJson: JSON.stringify(rows),
                        headerFill: options.headerFill ?? "#eff6ff",
                        accentColor: options.accentColor ?? "#1d4ed8",
                        frame,
                        shadow: true,
                    },
                },
            ],
        },
    ]);
    return [slideRootIndex, idx];
}

export function updateSlideTable(
    unit: DocUnit,
    path: number[],
    patch: {rows?: string[][]; headerFill?: string; accentColor?: string},
): void {
    const attrs: Record<string, unknown> = {};
    if (patch.rows !== undefined) attrs.rowsJson = JSON.stringify(patch.rows);
    if (patch.headerFill !== undefined) attrs.headerFill = patch.headerFill;
    if (patch.accentColor !== undefined) attrs.accentColor = patch.accentColor;
    if (Object.keys(attrs).length === 0) return;
    unit.edit([{op: "update", at: path, attrs}]);
}
