import {useCallback, useEffect, useMemo, useRef, useState} from "react";
import {
    AlignHorizontalJustifyStart,
    AlignVerticalJustifyStart,
    BringToFront,
    Circle,
    Copy,
    Diamond,
    Download,
    Frame,
    GitFork,
    Hand,
    Image as ImageIcon,
    LayoutList,
    Link2,
    Maximize2,
    Minus,
    MousePointer2,
    PenTool,
    Plus,
    Redo2,
    SendToBack,
    Square,
    StickyNote,
    Trash2,
    Type,
    Undo2,
    Workflow,
} from "lucide-react";
import type {DocUnit} from "@barocss/office-core";
import {BoardFacade} from "@barocss/office-sdk";
import {
    addShape,
    bringToFront,
    connectSlideObjects,
    deleteSlideObject,
    extractSlideDeck,
    sendToBack,
    syncSlideConnectors,
    updateObjectFrame,
    updateShapeStyle,
} from "@barocss/office-slide";
import type {SlideConnectorStyle, SlideObjectView, SlideShapeKind} from "@barocss/office-slide";
import type {OfficeLook} from "../App.tsx";
import {useUnitPresence} from "../lib/presence.ts";

interface BoardStageProps {
    unit: DocUnit;
    look: OfficeLook;
    onBoardMutated?: () => void;
}

type BoardTool = "select" | "pan" | "pen" | "connect";

interface BoardContextMenuState {
    clientX: number;
    clientY: number;
    worldX: number;
    worldY: number;
    targetId: string | null;
}

const STICKY_PALETTE: Array<{name: string; fill: string; stroke: string}> = [
    {name: "노랑", fill: "#fef08a", stroke: "#eab308"},
    {name: "하늘", fill: "#dbeafe", stroke: "#3b82f6"},
    {name: "민트", fill: "#d1fae5", stroke: "#10b981"},
    {name: "핑크", fill: "#fce7f3", stroke: "#ec4899"},
    {name: "라벤더", fill: "#ede9fe", stroke: "#8b5cf6"},
];

const MINDMAP_PALETTE: Array<{name: string; fill: string; stroke: string}> = [
    {name: "인디고", fill: "#eef2ff", stroke: "#4f46e5"},
    {name: "블루", fill: "#eff6ff", stroke: "#2563eb"},
    {name: "에메랄드", fill: "#ecfdf5", stroke: "#059669"},
    {name: "앰버", fill: "#fffbeb", stroke: "#d97706"},
    {name: "슬레이트", fill: "#ffffff", stroke: "#334155"},
];

const FRAME_PALETTE: Array<{name: string; fill: string; stroke: string}> = [
    {name: "징크", fill: "#f4f4f5", stroke: "#a1a1aa"},
    {name: "블루", fill: "#eff6ff", stroke: "#93c5fd"},
    {name: "민트", fill: "#ecfdf5", stroke: "#6ee7b7"},
    {name: "앰버", fill: "#fffbeb", stroke: "#fcd34d"},
];

const PEN_COLORS = ["#18181b", "#2563eb", "#059669", "#dc2626", "#d97706"];

function isConnectorObject(obj: SlideObjectView): boolean {
    return obj.type === "shape" && (obj.shapeKind === "arrow" || obj.shapeKind === "line");
}

function isFrameObject(obj: SlideObjectView): boolean {
    return obj.type === "shape" && obj.shapeKind === "frame";
}

function isFreehandObject(obj: SlideObjectView): boolean {
    return obj.type === "shape" && obj.shapeKind === "freehand";
}

function isMindmapObject(obj: SlideObjectView): boolean {
    return (
        obj.type === "shape" &&
        obj.shapeKind === "rectangle" &&
        (obj.radius ?? 12) >= 20
    );
}

function computeConnectorGeometry(
    sf: {x: number; y: number; width: number; height: number},
    df: {x: number; y: number; width: number; height: number},
    style: SlideConnectorStyle = "curved",
) {
    const sCx = sf.x + sf.width / 2;
    const sCy = sf.y + sf.height / 2;
    const dCx = df.x + df.width / 2;
    const dCy = df.y + df.height / 2;
    const horizontal = Math.abs(dCx - sCx) >= Math.abs(dCy - sCy);
    const x1 = horizontal ? (dCx >= sCx ? sf.x + sf.width : sf.x) : sCx;
    const y1 = horizontal ? sCy : dCy >= sCy ? sf.y + sf.height : sf.y;
    const x2 = horizontal ? (dCx >= sCx ? df.x : df.x + df.width) : dCx;
    const y2 = horizontal ? dCy : dCy >= sCy ? df.y : df.y + df.height;
    const dx = Math.max(48, Math.abs(x2 - x1) * 0.45);
    const dy = Math.max(48, Math.abs(y2 - y1) * 0.45);
    let pathD: string;
    if (style === "straight") {
        pathD = `M ${x1} ${y1} L ${x2} ${y2}`;
    } else if (style === "elbow") {
        const mx = Math.round((x1 + x2) / 2);
        const my = Math.round((y1 + y2) / 2);
        pathD = horizontal
            ? `M ${x1} ${y1} L ${mx} ${y1} L ${mx} ${y2} L ${x2} ${y2}`
            : `M ${x1} ${y1} L ${x1} ${my} L ${x2} ${my} L ${x2} ${y2}`;
    } else {
        pathD = horizontal
            ? `M ${x1} ${y1} C ${x1 + (x2 >= x1 ? dx : -dx)} ${y1}, ${x2 + (x2 >= x1 ? -dx : dx)} ${y2}, ${x2} ${y2}`
            : `M ${x1} ${y1} C ${x1} ${y1 + (y2 >= y1 ? dy : -dy)}, ${x2} ${y2 + (y2 >= y1 ? -dy : dy)}, ${x2} ${y2}`;
    }
    return {pathD, midX: Math.round((x1 + x2) / 2), midY: Math.round((y1 + y2) / 2)};
}

export default function BoardStage({unit, onBoardMutated}: BoardStageProps) {
    const viewportRef = useRef<HTMLDivElement | null>(null);
    const [version, setVersion] = useState(0);
    const [pan, setPan] = useState({x: 60, y: 40});
    const [zoom, setZoom] = useState(0.92);
    const [tool, setTool] = useState<BoardTool>("select");
    const [spacePressed, setSpacePressed] = useState(false);

    // Multi-selection for cards/frames/freehand + single selection for connectors
    const [selectedIds, setSelectedIds] = useState<string[]>([]);
    const [selectedConnectorId, setSelectedConnectorId] = useState<string | null>(null);
    const [editingId, setEditingId] = useState<string | null>(null);
    const [editDraft, setEditDraft] = useState("");
    const [connectSourceId, setConnectSourceId] = useState<string | null>(null);
    const [stickyColorIdx, setStickyColorIdx] = useState(0);
    const [shapeMenuOpen, setShapeMenuOpen] = useState(false);
    const [penColor, setPenColor] = useState("#18181b");
    const [penWidth, setPenWidth] = useState(3);
    const [livePenPoints, setLivePenPoints] = useState<Array<{x: number; y: number}> | null>(null);
    const [marquee, setMarquee] = useState<{x: number; y: number; width: number; height: number} | null>(null);
    const [contextMenu, setContextMenu] = useState<BoardContextMenuState | null>(null);
    const [clipboard, setClipboard] = useState<SlideObjectView[]>([]);
    const [connectorLabelDraft, setConnectorLabelDraft] = useState<string | null>(null);

    const {peers, broadcastCursor} = useUnitPresence(unit.id);

    // Local smooth drag/resize preview overrides (committed to CRDT on pointerup)
    const [dragPreview, setDragPreview] = useState<Record<string, {x: number; y: number; width: number; height: number}>>({});
    const dragRef = useRef<{
        mode: "pan" | "move" | "resize" | "marquee" | "pen";
        items?: Array<{id: string; path: number[]; origFrame: {x: number; y: number; width: number; height: number}}>;
        startClientX: number;
        startClientY: number;
        startWorldX: number;
        startWorldY: number;
        origPanX: number;
        origPanY: number;
        penPoints?: Array<{x: number; y: number}>;
        moved: boolean;
    } | null>(null);

    const refresh = useCallback(() => {
        setVersion(v => v + 1);
        onBoardMutated?.();
    }, [onBoardMutated]);

    useEffect(() => {
        const unsub = unit.client.subscribe({update: () => setVersion(v => v + 1)});
        return () => unsub();
    }, [unit]);

    const boardSlide = useMemo(() => {
        const deck = extractSlideDeck(unit);
        return deck[0] ?? null;
    }, [unit, version]);

    const objects = boardSlide?.objects ?? [];
    const frames = useMemo(() => objects.filter(o => isFrameObject(o) && !o.hidden), [objects]);
    const freehands = useMemo(() => objects.filter(o => isFreehandObject(o) && !o.hidden), [objects]);
    const cards = useMemo(
        () => objects.filter(o => !isConnectorObject(o) && !isFrameObject(o) && !isFreehandObject(o) && !o.hidden),
        [objects],
    );
    const connectors = useMemo(() => objects.filter(o => isConnectorObject(o) && !o.hidden), [objects]);
    const selectableItems = useMemo(() => [...frames, ...cards, ...freehands], [frames, cards, freehands]);

    const getEffectiveFrame = useCallback(
        (obj: SlideObjectView) => {
            const ov = dragPreview[obj.id];
            return ov ?? obj.frame;
        },
        [dragPreview],
    );

    const itemById = useMemo(() => {
        const map = new Map<string, SlideObjectView>();
        for (const item of selectableItems) map.set(item.id, item);
        return map;
    }, [selectableItems]);

    const cardById = useMemo(() => {
        const map = new Map<string, SlideObjectView>();
        for (const c of cards) map.set(c.id, c);
        return map;
    }, [cards]);

    const selectedSet = useMemo(() => new Set(selectedIds), [selectedIds]);
    const selectedObjects = useMemo(
        () => selectedIds.map(id => itemById.get(id)).filter((o): o is SlideObjectView => Boolean(o)),
        [selectedIds, itemById],
    );
    const primaryObj = selectedObjects.length === 1 ? selectedObjects[0] : null;
    const selectedConnector = useMemo(
        () => (selectedConnectorId ? connectors.find(c => c.id === selectedConnectorId) ?? null : null),
        [selectedConnectorId, connectors],
    );

    const screenToWorld = useCallback(
        (clientX: number, clientY: number) => {
            const rect = viewportRef.current?.getBoundingClientRect();
            if (!rect) return {x: 200, y: 200};
            return {
                x: Math.round((clientX - rect.left - pan.x) / zoom),
                y: Math.round((clientY - rect.top - pan.y) / zoom),
            };
        },
        [pan, zoom],
    );

    const fitToContent = useCallback(() => {
        const rect = viewportRef.current?.getBoundingClientRect();
        const allItems = [...frames, ...cards, ...freehands];
        if (!rect || allItems.length === 0) {
            setPan({x: 60, y: 40});
            setZoom(0.95);
            return;
        }
        let minX = Infinity;
        let minY = Infinity;
        let maxX = -Infinity;
        let maxY = -Infinity;
        for (const c of allItems) {
            minX = Math.min(minX, c.frame.x);
            minY = Math.min(minY, c.frame.y);
            maxX = Math.max(maxX, c.frame.x + c.frame.width);
            maxY = Math.max(maxY, c.frame.y + c.frame.height);
        }
        const contentW = Math.max(200, maxX - minX);
        const contentH = Math.max(160, maxY - minY);
        const pad = 88;
        const nextZoom = Math.min(
            1.15,
            Math.max(0.45, Math.min((rect.width - pad * 2) / contentW, (rect.height - pad * 2) / contentH)),
        );
        const nextPanX = Math.round((rect.width - contentW * nextZoom) / 2 - minX * nextZoom);
        const nextPanY = Math.round((rect.height - contentH * nextZoom) / 2 - minY * nextZoom + 14);
        setZoom(Math.round(nextZoom * 100) / 100);
        setPan({x: nextPanX, y: nextPanY});
    }, [frames, cards, freehands]);

    useEffect(() => {
        const t = setTimeout(() => fitToContent(), 40);
        return () => clearTimeout(t);
    }, [unit]);

    // Global pointer handlers for pan / multi-move / resize / marquee / pen
    useEffect(() => {
        const onMove = (e: PointerEvent) => {
            const d = dragRef.current;
            if (!d) return;
            const dx = e.clientX - d.startClientX;
            const dy = e.clientY - d.startClientY;
            if (Math.abs(dx) > 3 || Math.abs(dy) > 3) d.moved = true;

            if (d.mode === "pan") {
                setPan({x: d.origPanX + dx, y: d.origPanY + dy});
            } else if (d.mode === "move" && d.items) {
                const wx = Math.round(dx / zoom);
                const wy = Math.round(dy / zoom);
                const next: Record<string, {x: number; y: number; width: number; height: number}> = {};
                for (const it of d.items) {
                    next[it.id] = {
                        ...it.origFrame,
                        x: it.origFrame.x + wx,
                        y: it.origFrame.y + wy,
                    };
                }
                setDragPreview(next);
            } else if (d.mode === "resize" && d.items && d.items[0]) {
                const it = d.items[0];
                const minW = isFrameObject(itemById.get(it.id)!) ? 240 : 110;
                const minH = isFrameObject(itemById.get(it.id)!) ? 160 : 44;
                setDragPreview({
                    [it.id]: {
                        ...it.origFrame,
                        width: Math.max(minW, Math.round(it.origFrame.width + dx / zoom)),
                        height: Math.max(minH, Math.round(it.origFrame.height + dy / zoom)),
                    },
                });
            } else if (d.mode === "marquee") {
                const cur = screenToWorld(e.clientX, e.clientY);
                setMarquee({
                    x: Math.min(d.startWorldX, cur.x),
                    y: Math.min(d.startWorldY, cur.y),
                    width: Math.abs(cur.x - d.startWorldX),
                    height: Math.abs(cur.y - d.startWorldY),
                });
            } else if (d.mode === "pen" && d.penPoints) {
                const cur = screenToWorld(e.clientX, e.clientY);
                const last = d.penPoints[d.penPoints.length - 1];
                if (!last || Math.hypot(cur.x - last.x, cur.y - last.y) >= 4) {
                    d.penPoints.push(cur);
                    setLivePenPoints([...d.penPoints]);
                }
            }
        };

        const onUp = () => {
            const d = dragRef.current;
            if (!d) return;
            dragRef.current = null;

            if ((d.mode === "move" || d.mode === "resize") && d.items && d.moved && boardSlide) {
                setDragPreview(prev => {
                    let anyUpdated = false;
                    for (const it of d.items!) {
                        const nextFrame = prev[it.id];
                        if (nextFrame) {
                            updateObjectFrame(unit, it.path, nextFrame);
                            anyUpdated = true;
                        }
                    }
                    if (anyUpdated) {
                        const latestSlide = extractSlideDeck(unit)[0];
                        if (latestSlide) syncSlideConnectors(unit, latestSlide);
                        refresh();
                    }
                    return {};
                });
            } else if (d.mode === "marquee") {
                setMarquee(cur => {
                    if (cur && (cur.width > 8 || cur.height > 8)) {
                        const hits = selectableItems
                            .filter(item => {
                                const f = item.frame;
                                return (
                                    f.x + f.width >= cur.x &&
                                    f.x <= cur.x + cur.width &&
                                    f.y + f.height >= cur.y &&
                                    f.y <= cur.y + cur.height
                                );
                            })
                            .map(item => item.id);
                        setSelectedIds(hits);
                        setSelectedConnectorId(null);
                    }
                    return null;
                });
            } else if (d.mode === "pen" && d.penPoints && boardSlide) {
                const pts = d.penPoints;
                setLivePenPoints(null);
                if (pts.length >= 2) {
                    const facade = new BoardFacade(unit);
                    facade.addFreehand({points: pts, stroke: penColor, strokeWidth: penWidth});
                    refresh();
                }
            } else {
                setDragPreview({});
            }
        };

        window.addEventListener("pointermove", onMove);
        window.addEventListener("pointerup", onUp);
        return () => {
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
        };
    }, [zoom, unit, boardSlide, refresh, screenToWorld, selectableItems, itemById, penColor, penWidth]);

    const handleAutoLayout = useCallback(() => {
        const facade = new BoardFacade(unit);
        facade.autoLayout();
        refresh();
        window.setTimeout(() => fitToContent(), 30);
    }, [unit, refresh, fitToContent]);

    const handleExportBoardSvg = useCallback(() => {
        const svg = new BoardFacade(unit).exportSvg();
        const blob = new Blob([svg], {type: "image/svg+xml;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${unit.id}.svg`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
    }, [unit]);

    const handleExportBoardPng = useCallback(() => {
        const svg = new BoardFacade(unit).exportSvg();
        const blob = new Blob([svg], {type: "image/svg+xml;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const img = new window.Image();
        img.onload = () => {
            const scale = 2;
            const canvas = document.createElement("canvas");
            canvas.width = Math.max(640, img.width * scale);
            canvas.height = Math.max(480, img.height * scale);
            const ctx = canvas.getContext("2d");
            if (ctx) {
                ctx.fillStyle = "#f8fafc";
                ctx.fillRect(0, 0, canvas.width, canvas.height);
                ctx.scale(scale, scale);
                ctx.drawImage(img, 0, 0);
                canvas.toBlob(pngBlob => {
                    if (!pngBlob) return;
                    const pngUrl = URL.createObjectURL(pngBlob);
                    const a = document.createElement("a");
                    a.href = pngUrl;
                    a.download = `${unit.id}.png`;
                    document.body.appendChild(a);
                    a.click();
                    a.remove();
                    URL.revokeObjectURL(pngUrl);
                }, "image/png");
            }
            URL.revokeObjectURL(url);
        };
        img.onerror = () => URL.revokeObjectURL(url);
        img.src = url;
    }, [unit]);

    const minimap = useMemo(() => {
        const allItems = [...frames, ...cards, ...freehands];
        if (allItems.length === 0) return null;
        let minX = Infinity;
        let minY = Infinity;
        let maxX = -Infinity;
        let maxY = -Infinity;
        for (const c of allItems) {
            minX = Math.min(minX, c.frame.x);
            minY = Math.min(minY, c.frame.y);
            maxX = Math.max(maxX, c.frame.x + c.frame.width);
            maxY = Math.max(maxY, c.frame.y + c.frame.height);
        }
        const pad = 80;
        minX -= pad;
        minY -= pad;
        maxX += pad;
        maxY += pad;
        const spanW = Math.max(400, maxX - minX);
        const spanH = Math.max(260, maxY - minY);
        const boxW = 160;
        const boxH = 100;
        const scale = Math.min((boxW - 12) / spanW, (boxH - 12) / spanH);
        const offsetX = (boxW - spanW * scale) / 2;
        const offsetY = (boxH - spanH * scale) / 2;
        const rect = viewportRef.current?.getBoundingClientRect();
        const vpW = rect ? rect.width / zoom : 1100;
        const vpH = rect ? rect.height / zoom : 700;
        const vpX = -pan.x / zoom;
        const vpY = -pan.y / zoom;
        return {boxW, boxH, minX, minY, scale, offsetX, offsetY, vpX, vpY, vpW, vpH};
    }, [frames, cards, freehands, pan, zoom]);

    const getViewportCenter = useCallback(() => {
        const rect = viewportRef.current?.getBoundingClientRect();
        return rect ? screenToWorld(rect.left + rect.width / 2, rect.top + rect.height / 2) : {x: 320, y: 220};
    }, [screenToWorld]);

    const addStickyNoteAt = useCallback(
        (wx: number, wy: number, label = "새 아이디어 메모", autoEdit = false) => {
            if (!boardSlide) return;
            const swatch = STICKY_PALETTE[stickyColorIdx % STICKY_PALETTE.length];
            const path = addShape(unit, boardSlide.rootIndex, {
                kind: "rectangle",
                label,
                fill: swatch.fill,
                stroke: swatch.stroke,
                strokeWidth: 2,
                radius: 10,
                shadow: true,
                frame: {x: wx, y: wy, width: 220, height: 140, z: objects.length + 5},
            });
            setStickyColorIdx(i => (i + 1) % STICKY_PALETTE.length);
            const id = path.join(".");
            setSelectedIds([id]);
            setSelectedConnectorId(null);
            setTool("select");
            if (autoEdit) {
                setEditingId(id);
                setEditDraft(label);
            }
            refresh();
        },
        [boardSlide, stickyColorIdx, unit, objects.length, refresh],
    );

    const addBasicShapeAt = useCallback(
        (kind: Extract<SlideShapeKind, "rectangle" | "ellipse" | "diamond" | "text">, wx?: number, wy?: number) => {
            if (!boardSlide) return;
            const center = getViewportCenter();
            const x = wx ?? center.x - 90 + (cards.length % 4) * 16;
            const y = wy ?? center.y - 50 + (cards.length % 3) * 16;
            const defaults: Record<typeof kind, {label: string; fill: string; stroke: string; w: number; h: number; r: number}> = {
                rectangle: {label: "프로세스 단계", fill: "#ffffff", stroke: "#18181b", w: 200, h: 96, r: 8},
                ellipse: {label: "시작 / 종료", fill: "#eff6ff", stroke: "#2563eb", w: 180, h: 108, r: 60},
                diamond: {label: "의사결정?", fill: "#fffbeb", stroke: "#d97706", w: 180, h: 120, r: 4},
                text: {label: "섹션 제목 텍스트", fill: "#ffffff", stroke: "#09090b", w: 220, h: 46, r: 4},
            };
            const cfg = defaults[kind];
            const path = addShape(unit, boardSlide.rootIndex, {
                kind,
                label: cfg.label,
                fill: cfg.fill,
                stroke: cfg.stroke,
                strokeWidth: kind === "text" ? 0 : 2,
                radius: cfg.r,
                shadow: kind !== "text",
                frame: {x, y, width: cfg.w, height: cfg.h, z: objects.length + 8},
            });
            const id = path.join(".");
            setSelectedIds([id]);
            setSelectedConnectorId(null);
            setEditingId(id);
            setEditDraft(cfg.label);
            setShapeMenuOpen(false);
            setTool("select");
            refresh();
        },
        [boardSlide, getViewportCenter, cards.length, unit, objects.length, refresh],
    );

    const addSectionFrameAt = useCallback(
        (wx?: number, wy?: number) => {
            if (!boardSlide) return;
            const center = getViewportCenter();
            const x = wx ?? center.x - 240;
            const y = wy ?? center.y - 160;
            const sw = FRAME_PALETTE[frames.length % FRAME_PALETTE.length];
            const facade = new BoardFacade(unit);
            const created = facade.addFrame({
                label: `섹션 ${frames.length + 1}`,
                x,
                y,
                width: 480,
                height: 320,
                fill: sw.fill,
                stroke: sw.stroke,
            });
            setSelectedIds([created.id]);
            setSelectedConnectorId(null);
            setTool("select");
            refresh();
        },
        [boardSlide, getViewportCenter, frames.length, unit, refresh],
    );

    const addMindmapNode = useCallback(
        (parent?: SlideObjectView | null) => {
            if (!boardSlide) return;
            let x = 220;
            let y = 260;
            if (parent) {
                const siblingCount = connectors.filter(c => c.fromId === parent.id).length;
                x = parent.frame.x + parent.frame.width + 110;
                y = parent.frame.y + siblingCount * 104;
            } else {
                const center = getViewportCenter();
                x = center.x - 110;
                y = center.y - 36;
            }
            const w = 220;
            const h = 76;
            const overlapsAny = (cx: number, cy: number) =>
                cards.some(
                    c =>
                        cx < c.frame.x + c.frame.width + 18 &&
                        cx + w + 18 > c.frame.x &&
                        cy < c.frame.y + c.frame.height + 16 &&
                        cy + h + 16 > c.frame.y,
                );
            let tries = 0;
            while (overlapsAny(x, y) && tries < 12) {
                y += 102;
                tries += 1;
            }
            const swatch = MINDMAP_PALETTE[(cards.length + 1) % MINDMAP_PALETTE.length];
            const newPath = addShape(unit, boardSlide.rootIndex, {
                kind: "rectangle",
                label: parent ? "하위 전략 노드" : "핵심 토픽",
                fill: swatch.fill,
                stroke: swatch.stroke,
                strokeWidth: 2,
                radius: 24,
                shadow: true,
                frame: {x, y, width: 220, height: 76, z: objects.length + 6},
            });
            const newId = newPath.join(".");
            if (parent) {
                const latestSlide = extractSlideDeck(unit)[0];
                const childObj = latestSlide?.objects.find(o => o.id === newId);
                if (childObj) {
                    connectSlideObjects(unit, boardSlide.rootIndex, parent, childObj, swatch.stroke);
                }
            }
            setSelectedIds([newId]);
            setSelectedConnectorId(null);
            setEditingId(newId);
            setEditDraft(parent ? "하위 전략 노드" : "핵심 토픽");
            setTool("select");
            refresh();
        },
        [boardSlide, connectors, cards, objects.length, getViewportCenter, unit, refresh],
    );

    const deleteSelected = useCallback(() => {
        if (!boardSlide) return;
        if (selectedConnector) {
            deleteSlideObject(unit, selectedConnector.path);
            setSelectedConnectorId(null);
            setConnectorLabelDraft(null);
            refresh();
            return;
        }
        if (selectedObjects.length === 0) return;
        const delIds = new Set(selectedObjects.map(o => o.id));
        const attached = connectors.filter(c => (c.fromId && delIds.has(c.fromId)) || (c.toId && delIds.has(c.toId)));
        const uniqueMap = new Map<string, SlideObjectView>();
        for (const item of [...attached, ...selectedObjects]) uniqueMap.set(item.id, item);
        const toDelete = [...uniqueMap.values()].sort((a, b) => b.path[1] - a.path[1]);
        for (const item of toDelete) {
            deleteSlideObject(unit, item.path);
        }
        setSelectedIds([]);
        refresh();
    }, [boardSlide, selectedConnector, selectedObjects, connectors, unit, refresh]);

    const duplicateItems = useCallback(
        (sourceItems: SlideObjectView[], offsetX = 28, offsetY = 28) => {
            if (!boardSlide || sourceItems.length === 0) return;
            const createdIds: string[] = [];
            sourceItems.forEach((src, idx) => {
                const path = addShape(unit, boardSlide.rootIndex, {
                    kind: src.shapeKind ?? "rectangle",
                    label: src.label || "",
                    points: src.points || "",
                    fill: src.fill,
                    stroke: src.stroke,
                    strokeWidth: src.strokeWidth ?? 2,
                    dashed: src.dashed,
                    radius: src.radius ?? 12,
                    shadow: src.shadow ?? true,
                    frame: {
                        x: src.frame.x + offsetX,
                        y: src.frame.y + offsetY,
                        width: src.frame.width,
                        height: src.frame.height,
                        z: objects.length + 6 + idx,
                    },
                });
                createdIds.push(path.join("."));
            });
            setSelectedIds(createdIds);
            setSelectedConnectorId(null);
            refresh();
        },
        [boardSlide, unit, objects.length, refresh],
    );

    const alignSelected = useCallback(
        (axis: "left" | "top") => {
            if (selectedObjects.length < 2) return;
            if (axis === "left") {
                const minX = Math.min(...selectedObjects.map(o => o.frame.x));
                for (const o of selectedObjects) updateObjectFrame(unit, o.path, {x: minX});
            } else {
                const minY = Math.min(...selectedObjects.map(o => o.frame.y));
                for (const o of selectedObjects) updateObjectFrame(unit, o.path, {y: minY});
            }
            const latest = extractSlideDeck(unit)[0];
            if (latest) syncSlideConnectors(unit, latest);
            refresh();
        },
        [selectedObjects, unit, refresh],
    );

    // Spacebar temporary pan + keyboard shortcuts
    useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
            if (editingId || connectorLabelDraft !== null) return;
            const tag = (e.target as HTMLElement | null)?.tagName;
            if (tag === "INPUT" || tag === "TEXTAREA") return;

            if (e.code === "Space" && !e.repeat) {
                e.preventDefault();
                setSpacePressed(true);
                return;
            }
            if (e.key === "Escape") {
                setTool("select");
                setConnectSourceId(null);
                setContextMenu(null);
                setShapeMenuOpen(false);
                setSelectedIds([]);
                setSelectedConnectorId(null);
                return;
            }
            if (!e.metaKey && !e.ctrlKey && !e.altKey) {
                const k = e.key.toLowerCase();
                if (k === "v") {
                    setTool("select");
                    setConnectSourceId(null);
                    return;
                }
                if (k === "h") {
                    setTool("pan");
                    setConnectSourceId(null);
                    return;
                }
                if (k === "p") {
                    setTool("pen");
                    setConnectSourceId(null);
                    return;
                }
                if (k === "c") {
                    setTool("connect");
                    setConnectSourceId(primaryObj?.id ?? null);
                    return;
                }
                if (k === "f") {
                    e.preventDefault();
                    addSectionFrameAt();
                    return;
                }
                if (k === "t") {
                    e.preventDefault();
                    addBasicShapeAt("text");
                    return;
                }
            }

            if ((e.key === "Backspace" || e.key === "Delete") && (selectedObjects.length > 0 || selectedConnector)) {
                e.preventDefault();
                deleteSelected();
            } else if (e.key === "Tab" && primaryObj && !isFrameObject(primaryObj) && !isFreehandObject(primaryObj)) {
                e.preventDefault();
                addMindmapNode(primaryObj);
            } else if (e.key === "Enter" && primaryObj && !isFrameObject(primaryObj) && !isFreehandObject(primaryObj)) {
                e.preventDefault();
                const incoming = connectors.find(c => c.toId === primaryObj.id);
                const parentObj = incoming?.fromId ? cardById.get(incoming.fromId) : undefined;
                if (parentObj) {
                    addMindmapNode(parentObj);
                } else {
                    addStickyNoteAt(primaryObj.frame.x, primaryObj.frame.y + primaryObj.frame.height + 24, "새 메모", true);
                }
            } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "a") {
                e.preventDefault();
                setSelectedIds(cards.map(c => c.id));
                setSelectedConnectorId(null);
            } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "c" && selectedObjects.length > 0) {
                e.preventDefault();
                setClipboard(selectedObjects);
            } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "v" && clipboard.length > 0) {
                e.preventDefault();
                duplicateItems(clipboard, 32, 32);
            } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "d" && selectedObjects.length > 0) {
                e.preventDefault();
                duplicateItems(selectedObjects, 28, 28);
            } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "z") {
                e.preventDefault();
                if (e.shiftKey) unit.redo();
                else unit.undo();
                refresh();
            }
        };
        const onKeyUp = (e: KeyboardEvent) => {
            if (e.code === "Space") setSpacePressed(false);
        };
        window.addEventListener("keydown", onKeyDown);
        window.addEventListener("keyup", onKeyUp);
        return () => {
            window.removeEventListener("keydown", onKeyDown);
            window.removeEventListener("keyup", onKeyUp);
        };
    }, [
        editingId,
        connectorLabelDraft,
        primaryObj,
        selectedObjects,
        selectedConnector,
        connectors,
        cardById,
        cards,
        clipboard,
        unit,
        refresh,
        deleteSelected,
        duplicateItems,
        addMindmapNode,
        addStickyNoteAt,
        addSectionFrameAt,
        addBasicShapeAt,
    ]);

    const commitEdit = useCallback(
        (obj: SlideObjectView) => {
            updateShapeStyle(unit, obj.path, {label: editDraft.trim() || (isFrameObject(obj) ? "섹션" : "메모")});
            setEditingId(null);
            refresh();
        },
        [unit, editDraft, refresh],
    );

    const handleCardSelect = (obj: SlideObjectView, shiftKey: boolean) => {
        setContextMenu(null);
        setSelectedConnectorId(null);
        setConnectorLabelDraft(null);
        if (tool === "connect" && boardSlide && !isFrameObject(obj) && !isFreehandObject(obj)) {
            if (!connectSourceId) {
                setConnectSourceId(obj.id);
                setSelectedIds([obj.id]);
                return;
            }
            if (connectSourceId !== obj.id) {
                const srcObj = cardById.get(connectSourceId);
                if (srcObj) {
                    connectSlideObjects(unit, boardSlide.rootIndex, srcObj, obj, "#4f46e5");
                }
                setTool("select");
                setConnectSourceId(null);
                setSelectedIds([obj.id]);
                refresh();
            }
            return;
        }
        if (shiftKey) {
            setSelectedIds(prev => (prev.includes(obj.id) ? prev.filter(id => id !== obj.id) : [...prev, obj.id]));
        } else if (!selectedSet.has(obj.id)) {
            setSelectedIds([obj.id]);
        }
    };

    const startMoveDrag = (obj: SlideObjectView, e: React.PointerEvent) => {
        const nextSelection = selectedSet.has(obj.id) ? selectedObjects : [obj];
        const moveMap = new Map<string, SlideObjectView>();
        for (const item of nextSelection) {
            moveMap.set(item.id, item);
            // Moving a Section Frame also moves all cards/freehand items whose center lies inside that Frame!
            if (isFrameObject(item)) {
                const ff = item.frame;
                for (const candidate of [...cards, ...freehands]) {
                    const cx = candidate.frame.x + candidate.frame.width / 2;
                    const cy = candidate.frame.y + candidate.frame.height / 2;
                    if (cx >= ff.x && cx <= ff.x + ff.width && cy >= ff.y && cy <= ff.y + ff.height) {
                        moveMap.set(candidate.id, candidate);
                    }
                }
            }
        }
        const pt = screenToWorld(e.clientX, e.clientY);
        dragRef.current = {
            mode: "move",
            items: [...moveMap.values()].map(it => ({id: it.id, path: it.path, origFrame: {...it.frame}})),
            startClientX: e.clientX,
            startClientY: e.clientY,
            startWorldX: pt.x,
            startWorldY: pt.y,
            origPanX: pan.x,
            origPanY: pan.y,
            moved: false,
        };
    };

    const handleWheel = (e: React.WheelEvent<HTMLDivElement>) => {
        if (e.ctrlKey || e.metaKey) {
            e.preventDefault();
            const factor = e.deltaY > 0 ? 0.92 : 1.08;
            setZoom(z => Math.min(2.2, Math.max(0.35, Math.round(z * factor * 100) / 100)));
        } else {
            setPan(p => ({x: p.x - e.deltaX, y: p.y - e.deltaY}));
        }
    };

    const effectiveTool: BoardTool = spacePressed ? "pan" : tool;

    // Selected connector midpoint for floating mini-bar
    const selectedConnectorMid = useMemo(() => {
        if (!selectedConnector) return null;
        const src = selectedConnector.fromId ? cardById.get(selectedConnector.fromId) : undefined;
        const dst = selectedConnector.toId ? cardById.get(selectedConnector.toId) : undefined;
        if (!src || !dst) return null;
        return computeConnectorGeometry(
            getEffectiveFrame(src),
            getEffectiveFrame(dst),
            selectedConnector.connectorStyle ?? "curved",
        );
    }, [selectedConnector, cardById, getEffectiveFrame]);

    return (
        <main className="board-stage" onClick={() => setContextMenu(null)}>
            {/* Floating FigJam / Miro Pro Top Toolbar */}
            <div className="board-floating-bar no-print" role="toolbar" aria-label="화이트보드 도구">
                <button
                    type="button"
                    className={`board-icon-btn ${effectiveTool === "select" ? "active" : ""}`}
                    onClick={() => {
                        setTool("select");
                        setConnectSourceId(null);
                    }}
                    title="선택 / 마키 다중 선택 (V)"
                >
                    <MousePointer2 size={14} />
                </button>
                <button
                    type="button"
                    className={`board-icon-btn ${effectiveTool === "pan" ? "active" : ""}`}
                    onClick={() => {
                        setTool("pan");
                        setConnectSourceId(null);
                    }}
                    title="캔버스 이동 (H 또는 Space+드래그)"
                >
                    <Hand size={14} />
                </button>
                <span className="board-bar-sep" />
                <button
                    type="button"
                    className="board-tool-btn primary"
                    onClick={() => {
                        const center = getViewportCenter();
                        addStickyNoteAt(
                            center.x - 110 + (cards.length % 4) * 18,
                            center.y - 70 + (cards.length % 3) * 18,
                            "새 스티커 메모",
                            true,
                        );
                    }}
                    title="스티커 메모 추가 (빈 캔버스 더블클릭)"
                >
                    <StickyNote size={14} />
                    <span>스티커</span>
                </button>
                <button
                    type="button"
                    className="board-tool-btn"
                    onClick={() => addMindmapNode(null)}
                    title="독립 마인드맵 노드 추가"
                >
                    <Workflow size={14} />
                    <span>마인드맵</span>
                </button>
                <button
                    type="button"
                    className="board-tool-btn"
                    disabled={!primaryObj || isFrameObject(primaryObj) || isFreehandObject(primaryObj)}
                    onClick={() => primaryObj && addMindmapNode(primaryObj)}
                    title="선택한 노드에서 하위 분기 (Tab)"
                >
                    <GitFork size={14} />
                    <span>하위 분기</span>
                </button>

                {/* Shapes Popover Trigger */}
                <div style={{position: "relative"}}>
                    <button
                        type="button"
                        className={`board-tool-btn ${shapeMenuOpen ? "active" : ""}`}
                        onClick={e => {
                            e.stopPropagation();
                            setShapeMenuOpen(o => !o);
                        }}
                        title="기본 도형 추가 (사각형 · 원형 · 마름모)"
                    >
                        <Square size={13} />
                        <span>도형</span>
                    </button>
                    {shapeMenuOpen && (
                        <div className="board-popover-menu" onClick={e => e.stopPropagation()}>
                            <button type="button" onClick={() => addBasicShapeAt("rectangle")}>
                                <Square size={13} /> 사각형
                            </button>
                            <button type="button" onClick={() => addBasicShapeAt("ellipse")}>
                                <Circle size={13} /> 원형
                            </button>
                            <button type="button" onClick={() => addBasicShapeAt("diamond")}>
                                <Diamond size={13} /> 마름모
                            </button>
                        </div>
                    )}
                </div>

                <button
                    type="button"
                    className="board-tool-btn"
                    onClick={() => addBasicShapeAt("text")}
                    title="텍스트 라벨 추가 (T)"
                >
                    <Type size={14} />
                    <span>텍스트</span>
                </button>
                <button
                    type="button"
                    className="board-tool-btn"
                    onClick={() => addSectionFrameAt()}
                    title="섹션 프레임 추가 — 내부 카드를 함께 그룹 이동 (F)"
                >
                    <Frame size={14} />
                    <span>프레임</span>
                </button>
                <button
                    type="button"
                    className={`board-tool-btn ${effectiveTool === "pen" ? "active" : ""}`}
                    onClick={() => {
                        setTool(t => (t === "pen" ? "select" : "pen"));
                        setConnectSourceId(null);
                    }}
                    title="자유 펜 드로잉 (P)"
                >
                    <PenTool size={14} />
                    <span>펜</span>
                </button>
                <button
                    type="button"
                    className={`board-tool-btn ${effectiveTool === "connect" ? "active" : ""}`}
                    onClick={() => {
                        setTool(t => {
                            const next = t === "connect" ? "select" : "connect";
                            setConnectSourceId(next === "connect" && primaryObj ? primaryObj.id : null);
                            return next;
                        });
                    }}
                    title="두 카드를 자석 연결선으로 연결 (C)"
                >
                    <Link2 size={14} />
                    <span>{effectiveTool === "connect" ? (connectSourceId ? "대상 클릭" : "시작 클릭") : "연결선"}</span>
                </button>
                <span className="board-bar-sep" />
                <button
                    type="button"
                    className="board-tool-btn"
                    onClick={handleAutoLayout}
                    title="마인드맵 트리를 좌→우 깔끔하게 자동 정렬"
                >
                    <LayoutList size={14} />
                    <span>자동 정렬</span>
                </button>
                <button
                    type="button"
                    className="board-tool-btn"
                    onClick={handleExportBoardSvg}
                    title="화이트보드를 SVG 벡터 이미지로 저장"
                >
                    <Download size={13} />
                    <span>SVG</span>
                </button>
                <button
                    type="button"
                    className="board-tool-btn"
                    onClick={handleExportBoardPng}
                    title="화이트보드를 고해상도 2x PNG 이미지로 저장"
                >
                    <ImageIcon size={13} />
                    <span>PNG</span>
                </button>
                <span className="board-bar-sep" />
                <button
                    type="button"
                    className="board-icon-btn"
                    onClick={() => {
                        unit.undo();
                        refresh();
                    }}
                    title="실행 취소 (⌘Z)"
                >
                    <Undo2 size={14} />
                </button>
                <button
                    type="button"
                    className="board-icon-btn"
                    onClick={() => {
                        unit.redo();
                        refresh();
                    }}
                    title="다시 실행 (⌘⇧Z)"
                >
                    <Redo2 size={14} />
                </button>
                <span className="board-bar-sep" />
                <button
                    type="button"
                    className="board-icon-btn"
                    onClick={() => setZoom(z => Math.max(0.35, Math.round((z - 0.1) * 100) / 100))}
                    title="축소"
                >
                    <Minus size={13} />
                </button>
                <button
                    type="button"
                    className="board-zoom-label"
                    onClick={fitToContent}
                    title="전체 보드 화면에 맞추기"
                >
                    {Math.round(zoom * 100)}%
                </button>
                <button
                    type="button"
                    className="board-icon-btn"
                    onClick={() => setZoom(z => Math.min(2.2, Math.round((z + 0.1) * 100) / 100))}
                    title="확대"
                >
                    <Plus size={13} />
                </button>
                <button
                    type="button"
                    className="board-icon-btn"
                    onClick={fitToContent}
                    title="전체 맞춤"
                >
                    <Maximize2 size={13} />
                </button>
            </div>

            {/* Pen Options Sub-bar when Pen mode active */}
            {effectiveTool === "pen" && (
                <div className="board-sub-pill no-print" onPointerDown={e => e.stopPropagation()}>
                    <span className="board-sub-label">펜</span>
                    {PEN_COLORS.map(c => (
                        <button
                            key={c}
                            type="button"
                            className={`board-color-dot ${penColor === c ? "is-active" : ""}`}
                            style={{background: c, borderColor: c}}
                            title={c}
                            onClick={() => setPenColor(c)}
                        />
                    ))}
                    <span className="board-minibar-sep" />
                    {[2, 4, 7].map(w => (
                        <button
                            key={w}
                            type="button"
                            className={`board-mini-chip ${penWidth === w ? "active" : ""}`}
                            onClick={() => setPenWidth(w)}
                        >
                            {w}px
                        </button>
                    ))}
                    <button type="button" className="board-mini-chip" onClick={() => setTool("select")}>
                        완료
                    </button>
                </div>
            )}

            {/* Multi-Selection Action Pill when 2+ items selected */}
            {selectedObjects.length >= 2 && (
                <div className="board-sub-pill no-print" onPointerDown={e => e.stopPropagation()}>
                    <span className="board-sub-label">{selectedObjects.length}개 선택</span>
                    <button
                        type="button"
                        className="board-mini-chip"
                        onClick={() => alignSelected("left")}
                        title="왼쪽 기준 정렬"
                    >
                        <AlignHorizontalJustifyStart size={12} /> 왼쪽 정렬
                    </button>
                    <button
                        type="button"
                        className="board-mini-chip"
                        onClick={() => alignSelected("top")}
                        title="위쪽 기준 정렬"
                    >
                        <AlignVerticalJustifyStart size={12} /> 위쪽 정렬
                    </button>
                    <button
                        type="button"
                        className="board-mini-chip"
                        onClick={() => duplicateItems(selectedObjects)}
                        title="선택 항목 복제 (⌘D)"
                    >
                        <Copy size={12} /> 복제
                    </button>
                    <button type="button" className="board-mini-chip danger" onClick={deleteSelected} title="선택 항목 삭제">
                        <Trash2 size={12} /> 삭제
                    </button>
                </div>
            )}

            {/* Infinite Dot-Grid Canvas */}
            <div
                ref={viewportRef}
                className={`board-viewport ${
                    effectiveTool === "connect"
                        ? "is-connecting"
                        : effectiveTool === "pen"
                          ? "is-pen"
                          : effectiveTool === "pan"
                            ? "is-panning"
                            : "is-select"
                }`}
                style={{
                    backgroundSize: `${Math.round(24 * zoom)}px ${Math.round(24 * zoom)}px`,
                    backgroundPosition: `${pan.x}px ${pan.y}px`,
                }}
                onWheel={handleWheel}
                onPointerMove={e => {
                    const pt = screenToWorld(e.clientX, e.clientY);
                    broadcastCursor(pt.x, pt.y);
                }}
                onContextMenu={e => {
                    e.preventDefault();
                    const pt = screenToWorld(e.clientX, e.clientY);
                    setContextMenu({
                        clientX: e.clientX,
                        clientY: e.clientY,
                        worldX: pt.x,
                        worldY: pt.y,
                        targetId: null,
                    });
                }}
                onPointerDown={e => {
                    if (e.button === 2) return;
                    if (e.target !== e.currentTarget && !(e.target as HTMLElement).classList.contains("board-world-svg")) {
                        return;
                    }
                    setContextMenu(null);
                    setShapeMenuOpen(false);
                    setEditingId(null);
                    setSelectedConnectorId(null);
                    setConnectorLabelDraft(null);
                    const pt = screenToWorld(e.clientX, e.clientY);

                    if (effectiveTool === "pen") {
                        dragRef.current = {
                            mode: "pen",
                            startClientX: e.clientX,
                            startClientY: e.clientY,
                            startWorldX: pt.x,
                            startWorldY: pt.y,
                            origPanX: pan.x,
                            origPanY: pan.y,
                            penPoints: [pt],
                            moved: true,
                        };
                        setLivePenPoints([pt]);
                        return;
                    }

                    if (effectiveTool === "pan" || e.button === 1) {
                        setSelectedIds([]);
                        dragRef.current = {
                            mode: "pan",
                            startClientX: e.clientX,
                            startClientY: e.clientY,
                            startWorldX: pt.x,
                            startWorldY: pt.y,
                            origPanX: pan.x,
                            origPanY: pan.y,
                            moved: false,
                        };
                        return;
                    }

                    // Select mode: drag empty canvas to draw Marquee multi-selection box!
                    setSelectedIds([]);
                    dragRef.current = {
                        mode: "marquee",
                        startClientX: e.clientX,
                        startClientY: e.clientY,
                        startWorldX: pt.x,
                        startWorldY: pt.y,
                        origPanX: pan.x,
                        origPanY: pan.y,
                        moved: false,
                    };
                    setMarquee({x: pt.x, y: pt.y, width: 0, height: 0});
                }}
                onDoubleClick={e => {
                    if (effectiveTool === "pen") return;
                    if (e.target !== e.currentTarget && !(e.target as HTMLElement).classList.contains("board-world-svg")) {
                        return;
                    }
                    const pt = screenToWorld(e.clientX, e.clientY);
                    addStickyNoteAt(pt.x - 110, pt.y - 70, "새 스티커 메모", true);
                }}
            >
                <div
                    className="board-world"
                    style={{
                        transform: `translate(${pan.x}px, ${pan.y}px) scale(${zoom})`,
                    }}
                >
                    {/* Section Frames (Group Containers behind cards) */}
                    {frames.map(fr => {
                        const f = getEffectiveFrame(fr);
                        const isSelected = selectedSet.has(fr.id);
                        const isEditing = editingId === fr.id;
                        return (
                            <div
                                key={fr.id}
                                className={`board-section-frame ${isSelected ? "is-selected" : ""}`}
                                style={{
                                    left: f.x,
                                    top: f.y,
                                    width: f.width,
                                    height: f.height,
                                    background: fr.fill || "#f4f4f5",
                                    borderColor: isSelected ? "#4f46e5" : fr.stroke || "#a1a1aa",
                                    zIndex: 1,
                                }}
                                onPointerDown={e => {
                                    if (effectiveTool === "pen") return;
                                    e.stopPropagation();
                                    if (isEditing) return;
                                    handleCardSelect(fr, e.shiftKey);
                                    if (effectiveTool === "connect") return;
                                    startMoveDrag(fr, e);
                                }}
                                onDoubleClick={e => {
                                    e.stopPropagation();
                                    setSelectedIds([fr.id]);
                                    setEditingId(fr.id);
                                    setEditDraft(fr.label || "섹션");
                                }}
                                onContextMenu={e => {
                                    e.preventDefault();
                                    e.stopPropagation();
                                    if (!selectedSet.has(fr.id)) setSelectedIds([fr.id]);
                                    const pt = screenToWorld(e.clientX, e.clientY);
                                    setContextMenu({
                                        clientX: e.clientX,
                                        clientY: e.clientY,
                                        worldX: pt.x,
                                        worldY: pt.y,
                                        targetId: fr.id,
                                    });
                                }}
                            >
                                <div className="board-frame-header">
                                    {isEditing ? (
                                        <input
                                            autoFocus
                                            className="board-frame-title-input"
                                            value={editDraft}
                                            onChange={e => setEditDraft(e.target.value)}
                                            onBlur={() => commitEdit(fr)}
                                            onKeyDown={e => {
                                                if (e.key === "Enter") commitEdit(fr);
                                                if (e.key === "Escape") setEditingId(null);
                                            }}
                                            onPointerDown={e => e.stopPropagation()}
                                        />
                                    ) : (
                                        <span className="board-frame-title">{fr.label || "섹션"}</span>
                                    )}
                                </div>
                                {isSelected && !isEditing && (
                                    <div className="board-card-minibar no-print" onPointerDown={e => e.stopPropagation()}>
                                        {FRAME_PALETTE.map(sw => (
                                            <button
                                                key={sw.fill}
                                                type="button"
                                                className="board-color-dot"
                                                style={{background: sw.fill, borderColor: sw.stroke}}
                                                title={sw.name}
                                                onClick={() => {
                                                    updateShapeStyle(unit, fr.path, {fill: sw.fill, stroke: sw.stroke});
                                                    refresh();
                                                }}
                                            />
                                        ))}
                                        <span className="board-minibar-sep" />
                                        <button
                                            type="button"
                                            className="board-minibar-btn danger"
                                            title="프레임 삭제"
                                            onClick={() => {
                                                deleteSlideObject(unit, fr.path);
                                                setSelectedIds([]);
                                                refresh();
                                            }}
                                        >
                                            <Trash2 size={12} />
                                        </button>
                                    </div>
                                )}
                                {isSelected && !isEditing && (
                                    <div
                                        className="board-resize-handle"
                                        title="드래그해 프레임 크기 조절"
                                        onPointerDown={e => {
                                            e.stopPropagation();
                                            const pt = screenToWorld(e.clientX, e.clientY);
                                            dragRef.current = {
                                                mode: "resize",
                                                items: [{id: fr.id, path: fr.path, origFrame: {...fr.frame}}],
                                                startClientX: e.clientX,
                                                startClientY: e.clientY,
                                                startWorldX: pt.x,
                                                startWorldY: pt.y,
                                                origPanX: pan.x,
                                                origPanY: pan.y,
                                                moved: false,
                                            };
                                        }}
                                    />
                                )}
                            </div>
                        );
                    })}

                    {/* Live Magnetic Connectors + Freehand Strokes + Live Pen Stroke + Marquee */}
                    <svg className="board-world-svg" width={6000} height={4500} style={{left: -1500, top: -1500}}>
                        <defs>
                            <marker id="board-arrow" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto">
                                <path d="M 1 1 L 9 5 L 1 9 z" fill="#6366f1" />
                            </marker>
                            <marker id="board-arrow-sel" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto">
                                <path d="M 1 1 L 9 5 L 1 9 z" fill="#09090b" />
                            </marker>
                        </defs>
                        <g transform="translate(1500, 1500)">
                            {connectors.map(conn => {
                                const src = conn.fromId ? cardById.get(conn.fromId) : undefined;
                                const dst = conn.toId ? cardById.get(conn.toId) : undefined;
                                if (!src || !dst) return null;
                                const geom = computeConnectorGeometry(
                                    getEffectiveFrame(src),
                                    getEffectiveFrame(dst),
                                    conn.connectorStyle ?? "curved",
                                );
                                const isSel = selectedConnectorId === conn.id;
                                return (
                                    <g key={conn.id} style={{pointerEvents: "auto"}}>
                                        {/* Wide invisible hit target for easy clicking */}
                                        <path
                                            d={geom.pathD}
                                            fill="none"
                                            stroke="transparent"
                                            strokeWidth={16}
                                            style={{cursor: "pointer"}}
                                            onPointerDown={e => {
                                                e.stopPropagation();
                                                setSelectedIds([]);
                                                setSelectedConnectorId(conn.id);
                                                setConnectorLabelDraft(null);
                                            }}
                                        />
                                        <path
                                            d={geom.pathD}
                                            fill="none"
                                            stroke={isSel ? "#09090b" : conn.stroke || "#6366f1"}
                                            strokeWidth={isSel ? 3 : 2.2}
                                            strokeDasharray={conn.dashed ? "7 5" : undefined}
                                            strokeLinecap="round"
                                            markerEnd={isSel ? "url(#board-arrow-sel)" : "url(#board-arrow)"}
                                            style={{pointerEvents: "none"}}
                                        />
                                        {conn.label && (
                                            <g
                                                style={{cursor: "pointer"}}
                                                onPointerDown={e => {
                                                    e.stopPropagation();
                                                    setSelectedIds([]);
                                                    setSelectedConnectorId(conn.id);
                                                    setConnectorLabelDraft(conn.label ?? "");
                                                }}
                                            >
                                                <rect
                                                    x={geom.midX - Math.max(28, conn.label.length * 5.2 + 12)}
                                                    y={geom.midY - 12}
                                                    width={Math.max(56, conn.label.length * 10.4 + 24)}
                                                    height={24}
                                                    rx={12}
                                                    fill="#ffffff"
                                                    stroke={isSel ? "#09090b" : conn.stroke || "#6366f1"}
                                                    strokeWidth={1.2}
                                                />
                                                <text
                                                    x={geom.midX}
                                                    y={geom.midY + 4}
                                                    textAnchor="middle"
                                                    fontSize={11}
                                                    fontWeight={600}
                                                    fill="#18181b"
                                                >
                                                    {conn.label}
                                                </text>
                                            </g>
                                        )}
                                    </g>
                                );
                            })}

                            {/* Persisted CRDT Freehand Pen Strokes */}
                            {freehands.map(fh => {
                                if (!fh.points) return null;
                                const f = getEffectiveFrame(fh);
                                const isSel = selectedSet.has(fh.id);
                                const absPts = fh.points
                                    .split(/\s+/)
                                    .map(pair => {
                                        const [px, py] = pair.split(",").map(Number);
                                        if (Number.isNaN(px) || Number.isNaN(py)) return "";
                                        return `${f.x + px},${f.y + py}`;
                                    })
                                    .filter(Boolean)
                                    .join(" ");
                                return (
                                    <g key={fh.id} style={{pointerEvents: "auto"}}>
                                        <polyline
                                            points={absPts}
                                            fill="none"
                                            stroke="transparent"
                                            strokeWidth={14}
                                            style={{cursor: "pointer"}}
                                            onPointerDown={e => {
                                                if (effectiveTool === "pen") return;
                                                e.stopPropagation();
                                                handleCardSelect(fh, e.shiftKey);
                                                startMoveDrag(fh, e);
                                            }}
                                        />
                                        <polyline
                                            points={absPts}
                                            fill="none"
                                            stroke={fh.stroke || "#18181b"}
                                            strokeWidth={fh.strokeWidth ?? 3}
                                            strokeLinecap="round"
                                            strokeLinejoin="round"
                                            style={{pointerEvents: "none"}}
                                        />
                                        {isSel && (
                                            <rect
                                                x={f.x - 6}
                                                y={f.y - 6}
                                                width={f.width + 12}
                                                height={f.height + 12}
                                                rx={6}
                                                fill="none"
                                                stroke="#4f46e5"
                                                strokeWidth={1.2}
                                                strokeDasharray="4 3"
                                                style={{pointerEvents: "none"}}
                                            />
                                        )}
                                    </g>
                                );
                            })}

                            {/* Live Pen Preview while drawing */}
                            {livePenPoints && livePenPoints.length >= 2 && (
                                <polyline
                                    points={livePenPoints.map(p => `${p.x},${p.y}`).join(" ")}
                                    fill="none"
                                    stroke={penColor}
                                    strokeWidth={penWidth}
                                    strokeLinecap="round"
                                    strokeLinejoin="round"
                                    style={{pointerEvents: "none"}}
                                />
                            )}

                            {/* Live Marquee Multi-Selection Rectangle */}
                            {marquee && (marquee.width > 3 || marquee.height > 3) && (
                                <rect
                                    x={marquee.x}
                                    y={marquee.y}
                                    width={marquee.width}
                                    height={marquee.height}
                                    fill="rgba(79, 70, 229, 0.08)"
                                    stroke="#4f46e5"
                                    strokeWidth={1.2}
                                    strokeDasharray="4 3"
                                    style={{pointerEvents: "none"}}
                                />
                            )}
                        </g>
                    </svg>

                    {/* Floating Connector Mini-Bar when a connector is selected */}
                    {selectedConnector && selectedConnectorMid && (
                        <div
                            className="board-connector-minibar no-print"
                            style={{
                                left: selectedConnectorMid.midX,
                                top: selectedConnectorMid.midY - 38,
                            }}
                            onPointerDown={e => e.stopPropagation()}
                        >
                            {connectorLabelDraft !== null ? (
                                <form
                                    onSubmit={e => {
                                        e.preventDefault();
                                        updateShapeStyle(unit, selectedConnector.path, {label: connectorLabelDraft.trim()});
                                        setConnectorLabelDraft(null);
                                        refresh();
                                    }}
                                    style={{display: "flex", gap: 4, alignItems: "center"}}
                                >
                                    <input
                                        autoFocus
                                        className="board-conn-label-input"
                                        placeholder="연결선 라벨..."
                                        value={connectorLabelDraft}
                                        onChange={e => setConnectorLabelDraft(e.target.value)}
                                        onKeyDown={e => {
                                            if (e.key === "Escape") setConnectorLabelDraft(null);
                                        }}
                                    />
                                    <button type="submit" className="board-mini-chip active">
                                        저장
                                    </button>
                                </form>
                            ) : (
                                <>
                                    <button
                                        type="button"
                                        className="board-mini-chip"
                                        onClick={() => setConnectorLabelDraft(selectedConnector.label ?? "")}
                                        title="연결선 라벨 추가/수정"
                                    >
                                        {selectedConnector.label ? "라벨 수정" : "+ 라벨"}
                                    </button>
                                    {(
                                        [
                                            ["curved", "곡선"],
                                            ["straight", "직선"],
                                            ["elbow", "직각"],
                                        ] as const
                                    ).map(([st, lbl]) => (
                                        <button
                                            key={st}
                                            type="button"
                                            className={`board-mini-chip ${(selectedConnector.connectorStyle ?? "curved") === st ? "active" : ""}`}
                                            onClick={() => {
                                                updateShapeStyle(unit, selectedConnector.path, {connectorStyle: st});
                                                refresh();
                                            }}
                                        >
                                            {lbl}
                                        </button>
                                    ))}
                                    <button
                                        type="button"
                                        className={`board-mini-chip ${selectedConnector.dashed ? "active" : ""}`}
                                        onClick={() => {
                                            updateShapeStyle(unit, selectedConnector.path, {dashed: !selectedConnector.dashed});
                                            refresh();
                                        }}
                                    >
                                        점선
                                    </button>
                                    <button
                                        type="button"
                                        className="board-minibar-btn danger"
                                        title="연결선 삭제"
                                        onClick={deleteSelected}
                                    >
                                        <Trash2 size={12} />
                                    </button>
                                </>
                            )}
                        </div>
                    )}

                    {/* CRDT Cards (Sticky Notes, Mindmap Nodes, Basic Shapes, Text Labels) */}
                    {cards.map(card => {
                        const f = getEffectiveFrame(card);
                        const isSelected = selectedSet.has(card.id);
                        const isSingleSelected = selectedIds.length === 1 && isSelected;
                        const isConnectSrc = connectSourceId === card.id;
                        const isEditing = editingId === card.id;
                        const mindmap = isMindmapObject(card);
                        const isTextOnly = card.shapeKind === "text";
                        const isEllipse = card.shapeKind === "ellipse";
                        const isDiamond = card.shapeKind === "diamond";
                        const palette = mindmap ? MINDMAP_PALETTE : STICKY_PALETTE;
                        return (
                            <div
                                key={card.id}
                                className={`board-card ${mindmap ? "is-mindmap" : "is-sticky"} ${isTextOnly ? "is-text-label" : ""} ${isEllipse ? "is-ellipse" : ""} ${isDiamond ? "is-diamond" : ""} ${isSelected ? "is-selected" : ""} ${isConnectSrc ? "is-connect-src" : ""}`}
                                style={{
                                    left: f.x,
                                    top: f.y,
                                    width: f.width,
                                    height: f.height,
                                    background: isTextOnly ? "transparent" : isDiamond ? "transparent" : card.fill || "#fef08a",
                                    borderColor: isTextOnly
                                        ? isSelected
                                            ? "#4f46e5"
                                            : "transparent"
                                        : isDiamond
                                          ? "transparent"
                                          : isSelected
                                            ? "#4f46e5"
                                            : card.stroke || "#cbd5e1",
                                    borderRadius: isEllipse ? "9999px" : mindmap ? 24 : 12,
                                    boxShadow: isTextOnly || isDiamond ? "none" : undefined,
                                    zIndex: isSelected ? 50 : Math.max(4, card.frame.z),
                                }}
                                onPointerDown={e => {
                                    if (effectiveTool === "pen") return;
                                    e.stopPropagation();
                                    if (isEditing) return;
                                    handleCardSelect(card, e.shiftKey);
                                    if (effectiveTool === "connect") return;
                                    startMoveDrag(card, e);
                                }}
                                onDoubleClick={e => {
                                    e.stopPropagation();
                                    setSelectedIds([card.id]);
                                    setEditingId(card.id);
                                    setEditDraft(card.label ?? "");
                                }}
                                onContextMenu={e => {
                                    e.preventDefault();
                                    e.stopPropagation();
                                    if (!selectedSet.has(card.id)) setSelectedIds([card.id]);
                                    const pt = screenToWorld(e.clientX, e.clientY);
                                    setContextMenu({
                                        clientX: e.clientX,
                                        clientY: e.clientY,
                                        worldX: pt.x,
                                        worldY: pt.y,
                                        targetId: card.id,
                                    });
                                }}
                            >
                                {/* SVG Diamond backdrop when shapeKind === "diamond" */}
                                {isDiamond && (
                                    <svg
                                        className="board-diamond-bg"
                                        viewBox={`0 0 ${f.width} ${f.height}`}
                                        width={f.width}
                                        height={f.height}
                                    >
                                        <polygon
                                            points={`${f.width / 2},2 ${f.width - 2},${f.height / 2} ${f.width / 2},${f.height - 2} 2,${f.height / 2}`}
                                            fill={card.fill || "#fffbeb"}
                                            stroke={isSelected ? "#4f46e5" : card.stroke || "#d97706"}
                                            strokeWidth={2}
                                        />
                                    </svg>
                                )}

                                {/* Compact Contextual Mini-Bar above single selected card */}
                                {isSingleSelected && !isEditing && (
                                    <div className="board-card-minibar no-print" onPointerDown={e => e.stopPropagation()}>
                                        {!isTextOnly &&
                                            palette.map(sw => (
                                                <button
                                                    key={sw.fill}
                                                    type="button"
                                                    className="board-color-dot"
                                                    style={{background: sw.fill, borderColor: sw.stroke}}
                                                    title={sw.name}
                                                    onClick={() => {
                                                        updateShapeStyle(unit, card.path, {fill: sw.fill, stroke: sw.stroke});
                                                        refresh();
                                                    }}
                                                />
                                            ))}
                                        {!isTextOnly && <span className="board-minibar-sep" />}
                                        <button
                                            type="button"
                                            className="board-minibar-btn"
                                            title="하위 노드 분기 (Tab)"
                                            onClick={() => addMindmapNode(card)}
                                        >
                                            <GitFork size={12} />
                                        </button>
                                        <button
                                            type="button"
                                            className="board-minibar-btn"
                                            title="다른 카드에 연결 (C)"
                                            onClick={() => {
                                                setTool("connect");
                                                setConnectSourceId(card.id);
                                            }}
                                        >
                                            <Link2 size={12} />
                                        </button>
                                        <button
                                            type="button"
                                            className="board-minibar-btn"
                                            title="복제 (⌘D)"
                                            onClick={() => duplicateItems([card])}
                                        >
                                            <Copy size={12} />
                                        </button>
                                        <button
                                            type="button"
                                            className="board-minibar-btn danger"
                                            title="카드 삭제"
                                            onClick={deleteSelected}
                                        >
                                            <Trash2 size={12} />
                                        </button>
                                    </div>
                                )}

                                {isEditing ? (
                                    <textarea
                                        autoFocus
                                        className="board-card-editor"
                                        value={editDraft}
                                        onChange={e => setEditDraft(e.target.value)}
                                        onBlur={() => commitEdit(card)}
                                        onKeyDown={e => {
                                            if (e.key === "Escape") {
                                                setEditingId(null);
                                            } else if ((e.metaKey || e.ctrlKey) && e.key === "Enter") {
                                                commitEdit(card);
                                            }
                                        }}
                                        onPointerDown={e => e.stopPropagation()}
                                    />
                                ) : (
                                    <div
                                        className="board-card-text"
                                        style={isTextOnly ? {fontSize: 15, fontWeight: 700, color: card.stroke || "#09090b"} : undefined}
                                    >
                                        {card.label || "더블클릭해 입력"}
                                    </div>
                                )}

                                {isSingleSelected && !isEditing && (
                                    <div
                                        className="board-resize-handle"
                                        title="드래그해 크기 조절"
                                        onPointerDown={e => {
                                            e.stopPropagation();
                                            const pt = screenToWorld(e.clientX, e.clientY);
                                            dragRef.current = {
                                                mode: "resize",
                                                items: [{id: card.id, path: card.path, origFrame: {...card.frame}}],
                                                startClientX: e.clientX,
                                                startClientY: e.clientY,
                                                startWorldX: pt.x,
                                                startWorldY: pt.y,
                                                origPanX: pan.x,
                                                origPanY: pan.y,
                                                moved: false,
                                            };
                                        }}
                                    />
                                )}
                            </div>
                        );
                    })}

                    {/* Live Remote Collaborator Cursors (Multi-Tab Presence) */}
                    {peers.map(peer =>
                        peer.cursor ? (
                            <div
                                key={peer.peerId}
                                className="board-remote-cursor"
                                style={{
                                    left: peer.cursor.x,
                                    top: peer.cursor.y,
                                }}
                            >
                                <svg width="16" height="16" viewBox="0 0 16 16" fill="none">
                                    <path d="M1 1L6 14L8.5 8.5L14 6L1 1Z" fill={peer.color} stroke="#ffffff" strokeWidth="1.2" />
                                </svg>
                                <span className="board-remote-cursor-tag" style={{background: peer.color}}>
                                    {peer.name}
                                </span>
                            </div>
                        ) : null,
                    )}
                </div>

                {/* Compact Bottom-Right Interactive Minimap */}
                {minimap && (
                    <div
                        className="board-minimap no-print"
                        title="클릭해 해당 위치로 이동"
                        onPointerDown={e => {
                            e.stopPropagation();
                            const box = e.currentTarget.getBoundingClientRect();
                            const mx = e.clientX - box.left;
                            const my = e.clientY - box.top;
                            const targetWorldX = (mx - minimap.offsetX) / minimap.scale + minimap.minX;
                            const targetWorldY = (my - minimap.offsetY) / minimap.scale + minimap.minY;
                            const vp = viewportRef.current?.getBoundingClientRect();
                            if (vp) {
                                setPan({
                                    x: Math.round(vp.width / 2 - targetWorldX * zoom),
                                    y: Math.round(vp.height / 2 - targetWorldY * zoom),
                                });
                            }
                        }}
                    >
                        <svg width={minimap.boxW} height={minimap.boxH} viewBox={`0 0 ${minimap.boxW} ${minimap.boxH}`}>
                            {frames.map(fr => (
                                <rect
                                    key={fr.id}
                                    x={minimap.offsetX + (fr.frame.x - minimap.minX) * minimap.scale}
                                    y={minimap.offsetY + (fr.frame.y - minimap.minY) * minimap.scale}
                                    width={Math.max(8, fr.frame.width * minimap.scale)}
                                    height={Math.max(6, fr.frame.height * minimap.scale)}
                                    rx={2}
                                    fill={fr.fill || "#f4f4f5"}
                                    stroke={fr.stroke || "#a1a1aa"}
                                    strokeWidth={0.7}
                                    strokeDasharray="2 1"
                                />
                            ))}
                            {cards.map(c => (
                                <rect
                                    key={c.id}
                                    x={minimap.offsetX + (c.frame.x - minimap.minX) * minimap.scale}
                                    y={minimap.offsetY + (c.frame.y - minimap.minY) * minimap.scale}
                                    width={Math.max(4, c.frame.width * minimap.scale)}
                                    height={Math.max(3, c.frame.height * minimap.scale)}
                                    rx={2}
                                    fill={c.fill || "#e4e4e7"}
                                    stroke={c.stroke || "#71717a"}
                                    strokeWidth={0.8}
                                />
                            ))}
                            <rect
                                x={minimap.offsetX + (minimap.vpX - minimap.minX) * minimap.scale}
                                y={minimap.offsetY + (minimap.vpY - minimap.minY) * minimap.scale}
                                width={Math.max(12, minimap.vpW * minimap.scale)}
                                height={Math.max(10, minimap.vpH * minimap.scale)}
                                rx={2}
                                fill="rgba(9, 9, 11, 0.05)"
                                stroke="#09090b"
                                strokeWidth={1.1}
                            />
                        </svg>
                    </div>
                )}

                {/* Right-Click Context Menu */}
                {contextMenu && (
                    <div
                        className="office-ctx-menu no-print"
                        style={{
                            left: Math.min(contextMenu.clientX, window.innerWidth - 220),
                            top: Math.min(contextMenu.clientY, window.innerHeight - 280),
                        }}
                        onClick={e => e.stopPropagation()}
                        onPointerDown={e => e.stopPropagation()}
                    >
                        {contextMenu.targetId && selectedObjects.length > 0 ? (
                            <>
                                <button
                                    type="button"
                                    onClick={() => {
                                        duplicateItems(selectedObjects);
                                        setContextMenu(null);
                                    }}
                                >
                                    <Copy size={13} /> 복제 <span>⌘D</span>
                                </button>
                                <button
                                    type="button"
                                    onClick={() => {
                                        setClipboard(selectedObjects);
                                        setContextMenu(null);
                                    }}
                                >
                                    <Copy size={13} /> 복사 <span>⌘C</span>
                                </button>
                                {primaryObj && !isFrameObject(primaryObj) && !isFreehandObject(primaryObj) && (
                                    <>
                                        <button
                                            type="button"
                                            onClick={() => {
                                                addMindmapNode(primaryObj);
                                                setContextMenu(null);
                                            }}
                                        >
                                            <GitFork size={13} /> 하위 분기 <span>Tab</span>
                                        </button>
                                        <button
                                            type="button"
                                            onClick={() => {
                                                setTool("connect");
                                                setConnectSourceId(primaryObj.id);
                                                setContextMenu(null);
                                            }}
                                        >
                                            <Link2 size={13} /> 연결선 시작 <span>C</span>
                                        </button>
                                    </>
                                )}
                                {primaryObj && boardSlide && (
                                    <>
                                        <div className="office-ctx-sep" />
                                        <button
                                            type="button"
                                            onClick={() => {
                                                bringToFront(unit, primaryObj, objects);
                                                refresh();
                                                setContextMenu(null);
                                            }}
                                        >
                                            <BringToFront size={13} /> 맨 앞으로
                                        </button>
                                        <button
                                            type="button"
                                            onClick={() => {
                                                sendToBack(unit, primaryObj, objects);
                                                refresh();
                                                setContextMenu(null);
                                            }}
                                        >
                                            <SendToBack size={13} /> 맨 뒤로
                                        </button>
                                    </>
                                )}
                                <div className="office-ctx-sep" />
                                <button
                                    type="button"
                                    className="danger"
                                    onClick={() => {
                                        deleteSelected();
                                        setContextMenu(null);
                                    }}
                                >
                                    <Trash2 size={13} /> 삭제 <span>Del</span>
                                </button>
                            </>
                        ) : (
                            <>
                                <button
                                    type="button"
                                    onClick={() => {
                                        addStickyNoteAt(contextMenu.worldX - 110, contextMenu.worldY - 70, "새 스티커 메모", true);
                                        setContextMenu(null);
                                    }}
                                >
                                    <StickyNote size={13} /> 여기에 스티커 메모
                                </button>
                                <button
                                    type="button"
                                    onClick={() => {
                                        addSectionFrameAt(contextMenu.worldX - 240, contextMenu.worldY - 160);
                                        setContextMenu(null);
                                    }}
                                >
                                    <Frame size={13} /> 여기에 섹션 프레임 <span>F</span>
                                </button>
                                <button
                                    type="button"
                                    onClick={() => {
                                        addBasicShapeAt("text", contextMenu.worldX - 110, contextMenu.worldY - 22);
                                        setContextMenu(null);
                                    }}
                                >
                                    <Type size={13} /> 여기에 텍스트 라벨 <span>T</span>
                                </button>
                                {clipboard.length > 0 && (
                                    <button
                                        type="button"
                                        onClick={() => {
                                            const minX = Math.min(...clipboard.map(c => c.frame.x));
                                            const minY = Math.min(...clipboard.map(c => c.frame.y));
                                            duplicateItems(clipboard, contextMenu.worldX - minX, contextMenu.worldY - minY);
                                            setContextMenu(null);
                                        }}
                                    >
                                        <Copy size={13} /> 여기에 붙여넣기 <span>⌘V</span>
                                    </button>
                                )}
                                <div className="office-ctx-sep" />
                                <button
                                    type="button"
                                    onClick={() => {
                                        handleAutoLayout();
                                        setContextMenu(null);
                                    }}
                                >
                                    <LayoutList size={13} /> 마인드맵 자동 정렬
                                </button>
                                <button
                                    type="button"
                                    onClick={() => {
                                        fitToContent();
                                        setContextMenu(null);
                                    }}
                                >
                                    <Maximize2 size={13} /> 전체 화면 맞춤
                                </button>
                            </>
                        )}
                    </div>
                )}
            </div>
        </main>
    );
}
