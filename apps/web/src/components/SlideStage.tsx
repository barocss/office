import {useEffect, useMemo, useRef, useState} from "react";
import {
    AlignCenter,
    AlignCenterHorizontal,
    AlignCenterVertical,
    AlignEndHorizontal,
    AlignEndVertical,
    AlignHorizontalDistributeCenter,
    AlignLeft,
    AlignRight,
    AlignStartHorizontal,
    AlignStartVertical,
    AlignVerticalDistributeCenter,
    ArrowRight,
    BringToFront,
    ChevronLeft,
    ChevronRight,
    Circle,
    Copy,
    Diamond,
    Download,
    Eye,
    EyeOff,
    FileText,
    Group,
    ImagePlus,
    Layers,
    LayoutTemplate,
    Lock,
    Minus,
    Play,
    Plus,
    Redo2,
    RotateCw,
    SendToBack,
    SlidersHorizontal,
    Square,
    Trash2,
    Triangle,
    Type,
    Undo2,
    Ungroup,
    Unlock,
    Upload,
    X,
    ZoomIn,
    ZoomOut,
} from "lucide-react";
import type {NodeJSON} from "@barocss/doc-sync";
import {
    SLIDE_LAYOUT_TEMPLATES,
    addImage,
    addShape,
    addTextBox,
    alignObjects,
    appendSlideFromTemplate,
    bringToFront,
    cloneSlideObjectNodes,
    deleteSlide,
    deleteSlideObjects,
    duplicateSlide,
    duplicateSlideObjects,
    extractSlideDeck,
    groupSlideObjects,
    pasteSlideObjectNodes,
    reorderSlide,
    sendToBack,
    slidesToPptxBytes,
    snapFrameToGuides,
    ungroupSlideObjects,
    updateObjectFrame,
    updateObjectMeta,
    updateShapeStyle,
    updateSlideBackground,
    updateSlideNotes,
    updateSlideTransition,
    updateTextBoxContent,
    updateTextBoxStyle,
} from "@doc-office/view-slide";
import type {
    SlideAlignMode,
    SlideFrame,
    SlideObjectView,
    SlideShapeKind,
    SlideTemplateId,
    SlideTransitionKind,
    SlideView,
} from "@doc-office/view-slide";
import type {DocUnit} from "@doc-office/workspace-core";

interface SlideStageProps {
    unit: DocUnit;
    look?: "space" | "classic";
}

type ResizeHandle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";

type DragState =
    | {
          mode: "move";
          items: Array<{id: string; path: number[]; startFrame: SlideFrame}>;
          primaryId: string;
          startClientX: number;
          startClientY: number;
      }
    | {
          mode: "resize";
          handle: ResizeHandle;
          objectPath: number[];
          objectId: string;
          startClientX: number;
          startClientY: number;
          startFrame: SlideFrame;
      }
    | {
          mode: "rotate";
          objectPath: number[];
          objectId: string;
          startClientX: number;
          startClientY: number;
          startFrame: SlideFrame;
          centerClientX: number;
          centerClientY: number;
      }
    | {
          mode: "marquee";
          startX: number;
          startY: number;
      };

const SWATCHES = ["#ffffff", "#f8fafc", "#eff6ff", "#ecfdf5", "#fef3c7", "#fce7f3", "#ede9fe", "#1e293b"];
const STROKE_SWATCHES = ["#2563eb", "#059669", "#d97706", "#db2777", "#7c3aed", "#0f172a", "#94a3b8"];
const TEXT_SWATCHES = ["", "#0f172a", "#ffffff", "#2563eb", "#059669", "#d97706", "#dc2626", "#7c3aed"];

const SAMPLE_SLIDE_IMG = `data:image/svg+xml;utf8,${encodeURIComponent(
    `<svg xmlns="http://www.w3.org/2000/svg" width="520" height="280" viewBox="0 0 520 280">
      <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#2563eb"/><stop offset="100%" stop-color="#7c3aed"/></linearGradient></defs>
      <rect width="520" height="280" rx="18" fill="url(#g)"/>
      <circle cx="430" cy="70" r="90" fill="rgba(255,255,255,0.12)"/>
      <circle cx="95" cy="235" r="70" fill="rgba(255,255,255,0.10)"/>
      <text x="42" y="128" font-family="sans-serif" font-size="28" font-weight="800" fill="#ffffff">DocOffice Suite</text>
      <text x="42" y="164" font-family="sans-serif" font-size="15" fill="rgba(255,255,255,0.88)">Unified CRDT Core · Real-Time Collaborative Canvas</text>
    </svg>`,
)}`;

function downloadPptx(filename: string, bytes: Uint8Array): void {
    const blob = new Blob([new Uint8Array(bytes)], {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
}

function renderShapeSvg(obj: SlideObjectView) {
    const fill = obj.fill ?? "#eff6ff";
    const stroke = obj.stroke ?? "#2563eb";
    const strokeW = obj.strokeWidth ?? 2;
    const dash = obj.dashed ? "8 6" : undefined;
    const opacity = (obj.opacity ?? 100) / 100;
    const radius = obj.radius ?? 12;
    const w = Math.max(1, obj.frame.width);
    const h = Math.max(1, obj.frame.height);
    const filter = obj.shadow ? "drop-shadow(0 8px 18px rgba(15,23,42,0.16))" : undefined;

    if (obj.shapeKind === "ellipse") {
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{opacity, filter}}>
                <ellipse cx={w / 2} cy={h / 2} rx={Math.max(1, w / 2 - strokeW)} ry={Math.max(1, h / 2 - strokeW)} fill={fill} stroke={stroke} strokeWidth={strokeW} strokeDasharray={dash} />
            </svg>
        );
    }
    if (obj.shapeKind === "diamond") {
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{opacity, filter}}>
                <polygon points={`${w / 2},2 ${w - 2},${h / 2} ${w / 2},${h - 2} 2,${h / 2}`} fill={fill} stroke={stroke} strokeWidth={strokeW} strokeDasharray={dash} strokeLinejoin="round" />
            </svg>
        );
    }
    if (obj.shapeKind === "triangle") {
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{opacity, filter}}>
                <polygon points={`${w / 2},3 ${w - 3},${h - 3} 3,${h - 3}`} fill={fill} stroke={stroke} strokeWidth={strokeW} strokeDasharray={dash} strokeLinejoin="round" />
            </svg>
        );
    }
    if (obj.shapeKind === "line") {
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} style={{opacity}}>
                <line x1={4} y1={h / 2} x2={Math.max(4, w - 4)} y2={h / 2} stroke={stroke} strokeWidth={Math.max(2, strokeW)} strokeDasharray={dash} strokeLinecap="round" />
            </svg>
        );
    }
    if (obj.shapeKind === "arrow") {
        const y = h / 2;
        const x2 = Math.max(16, w - 6);
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} style={{opacity}}>
                <line x1={4} y1={y} x2={x2 - 8} y2={y} stroke={stroke} strokeWidth={Math.max(2, strokeW)} strokeDasharray={dash} strokeLinecap="round" />
                <polygon points={`${x2},${y} ${x2 - 14},${y - 8} ${x2 - 14},${y + 8}`} fill={stroke} />
            </svg>
        );
    }
    return (
        <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{opacity, filter}}>
            <rect x={strokeW / 2 + 0.5} y={strokeW / 2 + 0.5} width={Math.max(1, w - strokeW - 1)} height={Math.max(1, h - strokeW - 1)} rx={radius} fill={fill} stroke={stroke} strokeWidth={strokeW} strokeDasharray={dash} />
        </svg>
    );
}

function renderObjectBody(obj: SlideObjectView, slideBg: string) {
    if (obj.type === "shape") {
        const darkFill = obj.fill === "#1e293b" || obj.fill === "#2563eb";
        return (
            <div style={{position: "relative", width: "100%", height: "100%"}}>
                {renderShapeSvg(obj)}
                {obj.label && obj.shapeKind !== "line" && obj.shapeKind !== "arrow" && (
                    <div
                        className="slide-shape-label"
                        style={{color: darkFill ? "#ffffff" : "#0f172a"}}
                    >
                        {obj.label}
                    </div>
                )}
            </div>
        );
    }
    if (obj.type === "image") {
        return (
            <img
                src={obj.src || SAMPLE_SLIDE_IMG}
                alt={obj.alt || "Slide Image"}
                draggable={false}
                style={{
                    width: "100%",
                    height: "100%",
                    objectFit: "cover",
                    borderRadius: 10,
                    display: "block",
                    pointerEvents: "none",
                    boxShadow: obj.shadow ? "0 12px 28px rgba(15,23,42,0.22)" : undefined,
                }}
            />
        );
    }
    const isHeadingSize = obj.frame.y < 180 && obj.frame.width > 500;
    const fontSize = obj.fontSize ?? (isHeadingSize ? 40 : 22);
    const color = obj.textColor || (slideBg === "#1e293b" ? "#f8fafc" : "#0f172a");
    return (
        <div
            className="slide-textbox-render"
            style={{
                fontSize,
                fontWeight: isHeadingSize ? 800 : 500,
                textAlign: obj.textAlign ?? "left",
                color,
            }}
        >
            {obj.text || "더블클릭하여 텍스트 입력"}
        </div>
    );
}

function objectDisplayName(obj: SlideObjectView): string {
    if (obj.type === "text-box") return (obj.text || "텍스트 상자").split("\n")[0].slice(0, 18);
    if (obj.type === "image") return obj.alt || "이미지";
    if (obj.label) return obj.label.split("\n")[0].slice(0, 18);
    return `도형 (${obj.shapeKind ?? "rect"})`;
}

/**
 * Keynote / Figma Slides-grade Absolute-Coordinate Design Studio (v3):
 * - Direct text editing inside shapes (double-click any shape!)
 * - CRDT Group / Ungroup (⌘G / ⌘⇧G), Lock, Hide, and Right-side Layers Panel
 * - Filmstrip drag-and-drop slide reordering + 5 Layout Templates
 * - Right-click Context Menu on canvas
 * - Stroke width, dashed borders, drop shadow, slide transitions, and native .pptx export
 */
export function SlideStage({unit, look = "classic"}: SlideStageProps) {
    const [tick, setTick] = useState(0);
    const [activeSlideIdx, setActiveSlideIdx] = useState(0);
    const [selectedIds, setSelectedIds] = useState<string[]>([]);
    const [editingObjId, setEditingObjId] = useState<string | null>(null);
    const [editDraft, setEditDraft] = useState("");
    const [zoom, setZoom] = useState(0.66);
    const [liveFrames, setLiveFrames] = useState<Record<string, SlideFrame>>({});
    const [marquee, setMarquee] = useState<{x: number; y: number; w: number; h: number} | null>(null);
    const [guides, setGuides] = useState<{x: number[]; y: number[]}>({x: [], y: []});
    const [openPopover, setOpenPopover] = useState<"image" | "template" | null>(null);
    const [inspectorTab, setInspectorTab] = useState<"props" | "layers">("props");
    const [spaceInspectorPinned, setSpaceInspectorPinned] = useState(false);
    const [contextMenu, setContextMenu] = useState<{x: number; y: number} | null>(null);
    const [dragSlideIdx, setDragSlideIdx] = useState<number | null>(null);
    const [imageUrl, setImageUrl] = useState("");
    const [presenting, setPresenting] = useState(false);
    const [presentNotesOpen, setPresentNotesOpen] = useState(false);
    const [viewportSize, setViewportSize] = useState(() => ({
        w: typeof window !== "undefined" ? window.innerWidth : 1280,
        h: typeof window !== "undefined" ? window.innerHeight : 720,
    }));

    const clipboardRef = useRef<NodeJSON[]>([]);
    const dragRef = useRef<DragState | null>(null);
    const canvasElRef = useRef<HTMLDivElement | null>(null);
    const imageInputRef = useRef<HTMLInputElement | null>(null);

    const bump = () => setTick(t => t + 1);

    useEffect(() => {
        const unsub = unit.client.subscribe({update: () => bump()});
        return () => unsub();
    }, [unit]);

    useEffect(() => {
        if (!presenting) return;
        const onResize = () => setViewportSize({w: window.innerWidth, h: window.innerHeight});
        window.addEventListener("resize", onResize);
        return () => window.removeEventListener("resize", onResize);
    }, [presenting]);

    const deck: SlideView[] = useMemo(() => extractSlideDeck(unit), [unit, tick]);
    const safeSlideIdx = Math.min(activeSlideIdx, Math.max(0, deck.length - 1));
    const currentSlide = deck[safeSlideIdx];

    const selectedObjects = useMemo(() => {
        if (!currentSlide || selectedIds.length === 0) return [];
        const set = new Set(selectedIds);
        return currentSlide.objects.filter(o => set.has(o.id));
    }, [currentSlide, selectedIds]);

    const primaryObj = selectedObjects[0] ?? null;
    const hasGroupedSelection = selectedObjects.some(o => Boolean(o.groupId));
    const effectiveFrame = (obj: SlideObjectView): SlideFrame => liveFrames[obj.id] ?? obj.frame;

    const expandWithGroup = (obj: SlideObjectView, slide: SlideView): string[] => {
        if (!obj.groupId) return [obj.id];
        return slide.objects.filter(o => o.groupId === obj.groupId).map(o => o.id);
    };

    // Keyboard shortcuts: Present mode, Undo/Redo, Group/Ungroup, Copy/Paste/Duplicate, Nudge, Delete
    useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
            if (presenting) {
                if (e.key === "Escape") { e.preventDefault(); setPresenting(false); }
                else if (e.key === "ArrowRight" || e.key === " " || e.key === "PageDown") { e.preventDefault(); setActiveSlideIdx(i => Math.min(deck.length - 1, i + 1)); }
                else if (e.key === "ArrowLeft" || e.key === "PageUp") { e.preventDefault(); setActiveSlideIdx(i => Math.max(0, i - 1)); }
                else if (e.key.toLowerCase() === "n") { e.preventDefault(); setPresentNotesOpen(o => !o); }
                return;
            }

            if (editingObjId) return;
            const tag = (e.target as HTMLElement | null)?.tagName;
            if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
            const mod = e.metaKey || e.ctrlKey;

            if (mod && e.key.toLowerCase() === "z") {
                e.preventDefault();
                if (e.shiftKey) unit.redo();
                else unit.undo();
                bump();
                return;
            }
            if (mod && e.key.toLowerCase() === "a" && currentSlide) {
                e.preventDefault();
                setSelectedIds(currentSlide.objects.filter(o => !o.hidden).map(o => o.id));
                return;
            }
            if (mod && e.key.toLowerCase() === "g" && selectedObjects.length > 0) {
                e.preventDefault();
                if (e.shiftKey) ungroupSlideObjects(unit, selectedObjects);
                else if (selectedObjects.length >= 2) groupSlideObjects(unit, selectedObjects);
                bump();
                return;
            }
            if (mod && e.key.toLowerCase() === "c" && selectedObjects.length > 0) {
                e.preventDefault();
                clipboardRef.current = cloneSlideObjectNodes(unit, selectedObjects.map(o => o.path), 28);
                return;
            }
            if (mod && e.key.toLowerCase() === "v" && currentSlide && clipboardRef.current.length > 0) {
                e.preventDefault();
                const pasted = pasteSlideObjectNodes(unit, currentSlide.rootIndex, clipboardRef.current);
                setSelectedIds(pasted.map(p => p.join(".")));
                bump();
                return;
            }
            if (mod && e.key.toLowerCase() === "d" && currentSlide && selectedObjects.length > 0) {
                e.preventDefault();
                const dupPaths = duplicateSlideObjects(unit, currentSlide.rootIndex, selectedObjects.map(o => o.path));
                setSelectedIds(dupPaths.map(p => p.join(".")));
                bump();
                return;
            }

            const unlocked = selectedObjects.filter(o => !o.locked);
            if (unlocked.length === 0) return;

            if (e.key === "Delete" || e.key === "Backspace") {
                e.preventDefault();
                deleteSlideObjects(unit, unlocked.map(o => o.path));
                setSelectedIds([]);
                bump();
                return;
            }
            const step = e.shiftKey ? 16 : 4;
            if (["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"].includes(e.key)) {
                e.preventDefault();
                const dx = e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0;
                const dy = e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0;
                for (const obj of unlocked) {
                    updateObjectFrame(unit, obj.path, {x: obj.frame.x + dx, y: obj.frame.y + dy});
                }
                bump();
            }
        };
        window.addEventListener("keydown", onKeyDown);
        return () => window.removeEventListener("keydown", onKeyDown);
    }, [presenting, editingObjId, selectedObjects, currentSlide, deck.length, unit]);

    // Global pointer move/up for 60fps multi-drag, resize, rotate, marquee
    useEffect(() => {
        const onMove = (e: PointerEvent) => {
            const drag = dragRef.current;
            if (!drag || !currentSlide) return;

            if (drag.mode === "marquee") {
                const rect = canvasElRef.current?.getBoundingClientRect();
                if (!rect) return;
                const cx = (e.clientX - rect.left) / zoom;
                const cy = (e.clientY - rect.top) / zoom;
                const x = Math.min(drag.startX, cx);
                const y = Math.min(drag.startY, cy);
                const w = Math.abs(cx - drag.startX);
                const h = Math.abs(cy - drag.startY);
                setMarquee({x, y, w, h});
                if (w > 4 || h > 4) {
                    const hits = currentSlide.objects
                        .filter(o => !o.hidden && o.frame.x < x + w && o.frame.x + o.frame.width > x && o.frame.y < y + h && o.frame.y + o.frame.height > y)
                        .map(o => o.id);
                    setSelectedIds(hits);
                }
                return;
            }

            const dx = (e.clientX - drag.startClientX) / zoom;
            const dy = (e.clientY - drag.startClientY) / zoom;

            if (drag.mode === "move") {
                const primary = drag.items.find(it => it.id === drag.primaryId) ?? drag.items[0];
                const raw = {
                    x: primary.startFrame.x + dx,
                    y: primary.startFrame.y + dy,
                    width: primary.startFrame.width,
                    height: primary.startFrame.height,
                };
                const movingIds = new Set(drag.items.map(it => it.id));
                const siblings = currentSlide.objects.filter(o => !movingIds.has(o.id) && !o.hidden);
                const snapped = snapFrameToGuides(raw, siblings, currentSlide.canvas.width, currentSlide.canvas.height, 8);
                const snapDx = snapped.x - primary.startFrame.x;
                const snapDy = snapped.y - primary.startFrame.y;
                setGuides({x: snapped.guidesX, y: snapped.guidesY});

                const nextMap: Record<string, SlideFrame> = {};
                for (const it of drag.items) {
                    nextMap[it.id] = {
                        ...it.startFrame,
                        x: Math.round(it.startFrame.x + snapDx),
                        y: Math.round(it.startFrame.y + snapDy),
                    };
                }
                setLiveFrames(nextMap);
                return;
            }

            const s = drag.startFrame;
            if (drag.mode === "rotate") {
                const angle = Math.atan2(e.clientY - drag.centerClientY, e.clientX - drag.centerClientX) * (180 / Math.PI) + 90;
                const snapped = e.shiftKey ? Math.round(angle / 15) * 15 : Math.round(angle);
                setLiveFrames({[drag.objectId]: {...s, rotation: snapped}});
                return;
            }

            if (drag.mode === "resize") {
                let {x, y, width, height} = s;
                const h = drag.handle;
                if (h.includes("e")) width = Math.max(40, s.width + dx);
                if (h.includes("s")) height = Math.max(32, s.height + dy);
                if (h.includes("w")) {
                    const nextW = Math.max(40, s.width - dx);
                    x = s.x + (s.width - nextW);
                    width = nextW;
                }
                if (h.includes("n")) {
                    const nextH = Math.max(32, s.height - dy);
                    y = s.y + (s.height - nextH);
                    height = nextH;
                }
                setLiveFrames({
                    [drag.objectId]: {...s, x: Math.round(x), y: Math.round(y), width: Math.round(width), height: Math.round(height)},
                });
            }
        };

        const onUp = () => {
            const drag = dragRef.current;
            if (!drag) return;
            dragRef.current = null;
            setGuides({x: [], y: []});
            setMarquee(null);
            if (drag.mode === "marquee") return;

            setLiveFrames(prev => {
                if (drag.mode === "move") {
                    let changed = false;
                    for (const it of drag.items) {
                        const f = prev[it.id];
                        if (f) { updateObjectFrame(unit, it.path, f); changed = true; }
                    }
                    if (changed) bump();
                } else {
                    const f = prev[drag.objectId];
                    if (f) { updateObjectFrame(unit, drag.objectPath, f); bump(); }
                }
                return {};
            });
        };

        window.addEventListener("pointermove", onMove);
        window.addEventListener("pointerup", onUp);
        return () => {
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
        };
    }, [currentSlide, zoom, unit]);

    const startMove = (e: React.PointerEvent, obj: SlideObjectView) => {
        if (e.button !== 0 || editingObjId === obj.id || !currentSlide) return;
        e.stopPropagation();
        setOpenPopover(null);
        setContextMenu(null);

        const groupIds = expandWithGroup(obj, currentSlide);
        let nextIds = selectedIds;
        if (e.shiftKey) {
            const already = groupIds.every(id => selectedIds.includes(id));
            nextIds = already
                ? selectedIds.filter(id => !groupIds.includes(id))
                : [...new Set([...selectedIds, ...groupIds])];
            setSelectedIds(nextIds);
            return;
        }
        if (!selectedIds.includes(obj.id)) {
            nextIds = groupIds;
            setSelectedIds(nextIds);
        }

        const movingSet = new Set(nextIds);
        const items = currentSlide.objects
            .filter(o => movingSet.has(o.id) && !o.locked)
            .map(o => ({id: o.id, path: o.path, startFrame: {...o.frame}}));
        if (items.length === 0) return;

        dragRef.current = {
            mode: "move",
            items,
            primaryId: obj.id,
            startClientX: e.clientX,
            startClientY: e.clientY,
        };
    };

    const startResize = (e: React.PointerEvent, obj: SlideObjectView, handle: ResizeHandle) => {
        e.stopPropagation();
        if (obj.locked) return;
        dragRef.current = {
            mode: "resize",
            handle,
            objectPath: obj.path,
            objectId: obj.id,
            startClientX: e.clientX,
            startClientY: e.clientY,
            startFrame: {...obj.frame},
        };
    };

    const startRotate = (e: React.PointerEvent, obj: SlideObjectView) => {
        e.stopPropagation();
        if (obj.locked) return;
        const canvasRect = canvasElRef.current?.getBoundingClientRect();
        if (!canvasRect) return;
        const cx = canvasRect.left + (obj.frame.x + obj.frame.width / 2) * zoom;
        const cy = canvasRect.top + (obj.frame.y + obj.frame.height / 2) * zoom;
        dragRef.current = {
            mode: "rotate",
            objectPath: obj.path,
            objectId: obj.id,
            startClientX: e.clientX,
            startClientY: e.clientY,
            startFrame: {...obj.frame},
            centerClientX: cx,
            centerClientY: cy,
        };
    };

    const handleArtboardPointerDown = (e: React.PointerEvent) => {
        if (e.button !== 0) return;
        if (editingObjId) commitInlineEdit();
        setOpenPopover(null);
        setContextMenu(null);
        setSelectedIds([]);
        const rect = canvasElRef.current?.getBoundingClientRect();
        if (!rect) return;
        dragRef.current = {mode: "marquee", startX: (e.clientX - rect.left) / zoom, startY: (e.clientY - rect.top) / zoom};
    };

    const handleInsertTextBox = () => {
        if (!currentSlide) return;
        const offset = (currentSlide.objects.length % 5) * 28;
        const path = addTextBox(unit, currentSlide.rootIndex, {
            text: "새 텍스트 상자",
            frame: {x: 180 + offset, y: 180 + offset, width: 380, height: 84, z: currentSlide.objects.length + 10},
        });
        setSelectedIds([path.join(".")]);
        bump();
    };

    const handleInsertShape = (kind: SlideShapeKind) => {
        if (!currentSlide) return;
        const offset = (currentSlide.objects.length % 5) * 28;
        const palette: Record<SlideShapeKind, {fill: string; stroke: string}> = {
            rectangle: {fill: "#eff6ff", stroke: "#2563eb"},
            ellipse: {fill: "#fef3c7", stroke: "#d97706"},
            diamond: {fill: "#ede9fe", stroke: "#7c3aed"},
            triangle: {fill: "#ecfdf5", stroke: "#059669"},
            arrow: {fill: "#2563eb", stroke: "#2563eb"},
            line: {fill: "#0f172a", stroke: "#0f172a"},
        };
        const path = addShape(unit, currentSlide.rootIndex, {
            kind,
            frame: {
                x: 240 + offset,
                y: 220 + offset,
                width: 220,
                height: kind === "arrow" || kind === "line" ? 44 : 150,
                z: currentSlide.objects.length + 5,
            },
            fill: palette[kind].fill,
            stroke: palette[kind].stroke,
        });
        setSelectedIds([path.join(".")]);
        bump();
    };

    const handleInsertImage = (src: string, alt = "Slide Image") => {
        if (!currentSlide || !src.trim()) return;
        const offset = (currentSlide.objects.length % 4) * 24;
        const path = addImage(unit, currentSlide.rootIndex, {
            src: src.trim(),
            alt,
            frame: {x: 200 + offset, y: 160 + offset, width: 480, height: 260, z: currentSlide.objects.length + 8},
        });
        setSelectedIds([path.join(".")]);
        setOpenPopover(null);
        setImageUrl("");
        bump();
    };

    const handleImageFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
            if (typeof reader.result === "string") handleInsertImage(reader.result, file.name);
        };
        reader.readAsDataURL(file);
        e.target.value = "";
    };

    const handleAddTemplateSlide = (template: SlideTemplateId) => {
        appendSlideFromTemplate(unit, template, deck.length + 1);
        setActiveSlideIdx(deck.length);
        setSelectedIds([]);
        setOpenPopover(null);
        bump();
    };

    const handleAlign = (mode: SlideAlignMode) => {
        if (!currentSlide || selectedObjects.length === 0) return;
        alignObjects(unit, selectedObjects.filter(o => !o.locked), mode, currentSlide.canvas.width, currentSlide.canvas.height);
        bump();
    };

    const commitInlineEdit = () => {
        if (!editingObjId || !currentSlide) return;
        const obj = currentSlide.objects.find(o => o.id === editingObjId);
        if (obj) {
            if (obj.type === "text-box") updateTextBoxContent(unit, obj.path, editDraft);
            else if (obj.type === "shape") updateShapeStyle(unit, obj.path, {label: editDraft});
        }
        setEditingObjId(null);
        bump();
    };

    if (!currentSlide) {
        return (
            <div className="stage-column" style={{display: "grid", placeItems: "center"}}>
                <button type="button" className="tool-btn active" onClick={() => handleAddTemplateSlide("blank")}>
                    <Plus size={15} /> 새 슬라이드 만들기
                </button>
            </div>
        );
    }

    const activeFrame = primaryObj ? effectiveFrame(primaryObj) : null;
    const presentScale = Math.min(
        (viewportSize.w - 64) / currentSlide.canvas.width,
        (viewportSize.h - (presentNotesOpen ? 190 : 96)) / currentSlide.canvas.height,
    );
    const layersOrdered = [...currentSlide.objects].reverse();
    const showInspector = look === "classic" || spaceInspectorPinned || selectedObjects.length > 0;

    return (
        <div
            className={`stage-column ${look === "space" ? "look-space-stage" : "look-classic-stage"}`}
            onClick={() => contextMenu && setContextMenu(null)}
        >
            {/* Classic Office Top Toolbar (Hidden in AI Space look — replaced by Floating Capsule Dock) */}
            {look === "classic" && (
            <div className="ribbon no-print">
                <div className="ribbon-group">
                    <button type="button" className="tool-btn" onClick={() => { unit.undo(); bump(); }} title="실행 취소 (⌘Z)"><Undo2 size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => { unit.redo(); bump(); }} title="다시 실행 (⌘⇧Z)"><Redo2 size={15} /></button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <button type="button" className="tool-btn" onClick={() => handleAddTemplateSlide("blank")} title="새 빈 슬라이드 추가">
                        <Plus size={15} /><span>슬라이드</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "template" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "template" ? null : "template"))}
                        title="레이아웃 템플릿으로 슬라이드 추가"
                    >
                        <LayoutTemplate size={14} /><span>템플릿</span>
                    </button>
                    {openPopover === "template" && (
                        <div className="ribbon-popover" style={{left: 0, width: 236}}>
                            <div className="popover-label">레이아웃 템플릿 추가</div>
                            {SLIDE_LAYOUT_TEMPLATES.map(tpl => (
                                <button
                                    key={tpl.id}
                                    type="button"
                                    className="popover-menu-btn"
                                    style={{display: "flex", flexDirection: "column", alignItems: "flex-start", gap: 2}}
                                    onClick={() => handleAddTemplateSlide(tpl.id)}
                                >
                                    <span style={{fontWeight: 700, fontSize: 12}}>{tpl.label}</span>
                                    <span style={{fontSize: 11, color: "#64748b"}}>{tpl.desc}</span>
                                </button>
                            ))}
                        </div>
                    )}
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => {
                            duplicateSlide(unit, currentSlide.rootIndex);
                            setActiveSlideIdx(safeSlideIdx + 1);
                            setSelectedIds([]);
                            bump();
                        }}
                        title="현재 슬라이드 복제"
                    >
                        <Copy size={14} />
                    </button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <button type="button" className="tool-btn" onClick={handleInsertTextBox} title="텍스트 상자 추가"><Type size={15} /><span>텍스트</span></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("rectangle")} title="사각형 추가"><Square size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("ellipse")} title="원형 추가"><Circle size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("diamond")} title="마름모 추가"><Diamond size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("triangle")} title="삼각형 추가"><Triangle size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("arrow")} title="화살표 추가"><ArrowRight size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("line")} title="선 추가"><Minus size={15} /></button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "image" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "image" ? null : "image"))}
                        title="이미지 삽입"
                    >
                        <ImagePlus size={15} /><span>이미지</span>
                    </button>
                    {openPopover === "image" && (
                        <div className="ribbon-popover" style={{right: 0, width: 264}}>
                            <div className="popover-label">슬라이드 이미지 배치</div>
                            <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                <input className="popover-input" value={imageUrl} onChange={e => setImageUrl(e.target.value)} placeholder="이미지 URL (https://...)" />
                                <div style={{display: "flex", gap: 6}}>
                                    <button type="button" className="btn-xs" onClick={() => handleInsertImage(imageUrl)}>URL 배치</button>
                                    <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={() => imageInputRef.current?.click()}><Upload size={11} /> 파일</button>
                                    <button type="button" className="btn-xs" onClick={() => handleInsertImage(SAMPLE_SLIDE_IMG, "DocOffice Banner")}>샘플 배너</button>
                                </div>
                                <input ref={imageInputRef} type="file" accept="image/*" style={{display: "none"}} onChange={handleImageFile} />
                            </div>
                        </div>
                    )}
                </div>

                {selectedObjects.length > 0 && (
                    <div className="ribbon-group">
                        {selectedObjects.length >= 2 && (
                            <button
                                type="button"
                                className="tool-btn"
                                onClick={() => { groupSlideObjects(unit, selectedObjects); bump(); }}
                                title="선택 오브젝트 그룹화 (⌘G)"
                            >
                                <Group size={14} /><span>그룹</span>
                            </button>
                        )}
                        {hasGroupedSelection && (
                            <button
                                type="button"
                                className="tool-btn"
                                onClick={() => { ungroupSlideObjects(unit, selectedObjects); bump(); }}
                                title="그룹 해제 (⌘⇧G)"
                            >
                                <Ungroup size={14} />
                            </button>
                        )}
                        <button
                            type="button"
                            className="tool-btn"
                            onClick={() => {
                                const dupPaths = duplicateSlideObjects(unit, currentSlide.rootIndex, selectedObjects.map(o => o.path));
                                setSelectedIds(dupPaths.map(p => p.join(".")));
                                bump();
                            }}
                            title="선택 오브젝트 복제 (⌘D)"
                        >
                            <Copy size={14} />
                        </button>
                        {primaryObj && (
                            <>
                                <button type="button" className="tool-btn" onClick={() => { bringToFront(unit, primaryObj, currentSlide.objects); bump(); }} title="맨 앞으로 가져오기"><BringToFront size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => { sendToBack(unit, primaryObj, currentSlide.objects); bump(); }} title="맨 뒤로 보내기"><SendToBack size={15} /></button>
                            </>
                        )}
                        <button
                            type="button"
                            className="tool-btn"
                            style={{color: "#dc2626"}}
                            onClick={() => {
                                deleteSlideObjects(unit, selectedObjects.filter(o => !o.locked).map(o => o.path));
                                setSelectedIds([]);
                                bump();
                            }}
                            title="선택 오브젝트 삭제 (Delete)"
                        >
                            <Trash2 size={15} />
                        </button>
                    </div>
                )}

                <div className="ribbon-group" style={{marginLeft: "auto"}}>
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => downloadPptx("doc-office-deck.pptx", slidesToPptxBytes(deck))}
                        title="PowerPoint (.pptx) 파일 내보내기"
                    >
                        <Download size={14} /><span>PPTX</span>
                    </button>
                    <button type="button" className="tool-btn" onClick={() => setZoom(z => Math.max(0.35, +(z - 0.1).toFixed(2)))} title="축소"><ZoomOut size={14} /></button>
                    <span style={{fontSize: 12, fontWeight: 600, minWidth: 40, textAlign: "center"}}>{Math.round(zoom * 100)}%</span>
                    <button type="button" className="tool-btn" onClick={() => setZoom(z => Math.min(1.25, +(z + 0.1).toFixed(2)))} title="확대"><ZoomIn size={14} /></button>
                    <button
                        type="button"
                        className="tool-btn present-btn"
                        onClick={() => { if (editingObjId) commitInlineEdit(); setPresenting(true); }}
                        title="전체화면 프레젠테이션 시작"
                    >
                        <Play size={13} fill="currentColor" /><span>발표</span>
                    </button>
                </div>
            </div>
            )}

            {/* 3-Zone Presentation Studio */}
            <div className="slide-studio">
                {/* Left Filmstrip with Drag-and-Drop Reordering */}
                <div className="slide-filmstrip">
                    {deck.map((slide, idx) => (
                        <div
                            key={slide.rootIndex}
                            draggable
                            onDragStart={() => setDragSlideIdx(idx)}
                            onDragOver={e => e.preventDefault()}
                            onDrop={() => {
                                if (dragSlideIdx !== null && dragSlideIdx !== idx) {
                                    const fromRoot = deck[dragSlideIdx].rootIndex;
                                    const toRoot = deck[idx].rootIndex;
                                    reorderSlide(unit, fromRoot, toRoot);
                                    setActiveSlideIdx(idx);
                                    bump();
                                }
                                setDragSlideIdx(null);
                            }}
                            onDragEnd={() => setDragSlideIdx(null)}
                            className={`slide-thumb-item ${idx === safeSlideIdx ? "active" : ""}`}
                            onClick={() => { setActiveSlideIdx(idx); setSelectedIds([]); setEditingObjId(null); }}
                            title="드래그하여 슬라이드 순서 변경"
                        >
                            <div className="slide-thumb-num">{slide.slideNumber}</div>
                            <div className="slide-thumb-frame" style={{background: slide.canvas.background}}>
                                <div className="slide-thumb-scaled">
                                    {slide.objects.filter(o => !o.hidden).map(obj => (
                                        <div
                                            key={obj.id}
                                            style={{
                                                position: "absolute",
                                                left: obj.frame.x,
                                                top: obj.frame.y,
                                                width: obj.frame.width,
                                                height: obj.frame.height,
                                                transform: `rotate(${obj.frame.rotation}deg)`,
                                                zIndex: obj.frame.z,
                                                overflow: "hidden",
                                            }}
                                        >
                                            {renderObjectBody(obj, slide.canvas.background)}
                                        </div>
                                    ))}
                                </div>
                            </div>
                            {deck.length > 1 && idx === safeSlideIdx && (
                                <button
                                    type="button"
                                    className="slide-thumb-del"
                                    title="슬라이드 삭제"
                                    onClick={e => {
                                        e.stopPropagation();
                                        deleteSlide(unit, slide.rootIndex);
                                        setActiveSlideIdx(Math.max(0, idx - 1));
                                        setSelectedIds([]);
                                        bump();
                                    }}
                                >
                                    <Trash2 size={11} />
                                </button>
                            )}
                        </div>
                    ))}
                    <button type="button" className="slide-add-thumb-btn" onClick={() => handleAddTemplateSlide("blank")}>
                        <Plus size={14} /> 새 슬라이드
                    </button>
                </div>

                {/* Center Dot-Grid Design Artboard */}
                <div className="slide-canvas-area">
                    <div
                        className="slide-artboard-scroll"
                        onPointerDown={handleArtboardPointerDown}
                        onContextMenu={e => {
                            e.preventDefault();
                            setContextMenu({x: e.clientX, y: e.clientY});
                        }}
                    >
                        <div style={{width: currentSlide.canvas.width * zoom, height: currentSlide.canvas.height * zoom, position: "relative", margin: "auto"}}>
                            <div
                                ref={canvasElRef}
                                className="slide-artboard"
                                style={{
                                    width: currentSlide.canvas.width,
                                    height: currentSlide.canvas.height,
                                    background: currentSlide.canvas.background,
                                    transform: `scale(${zoom})`,
                                    transformOrigin: "top left",
                                }}
                            >
                                {currentSlide.objects.filter(o => !o.hidden).map(obj => {
                                    const f = effectiveFrame(obj);
                                    const isSelected = selectedIds.includes(obj.id);
                                    const isSingleSelected = isSelected && selectedIds.length === 1;
                                    const isEditing = editingObjId === obj.id;
                                    const isHeadingSize = f.y < 180 && f.width > 500;

                                    return (
                                        <div
                                            key={obj.id}
                                            data-slide-object={obj.id}
                                            className={`slide-object ${isSelected ? "selected" : ""} ${obj.locked ? "locked" : ""}`}
                                            style={{
                                                left: f.x,
                                                top: f.y,
                                                width: f.width,
                                                height: f.height,
                                                zIndex: f.z,
                                                transform: `rotate(${f.rotation}deg)`,
                                            }}
                                            onPointerDown={e => startMove(e, obj)}
                                            onContextMenu={e => {
                                                e.preventDefault();
                                                e.stopPropagation();
                                                if (!selectedIds.includes(obj.id)) {
                                                    setSelectedIds(expandWithGroup(obj, currentSlide));
                                                }
                                                setContextMenu({x: e.clientX, y: e.clientY});
                                            }}
                                            onDoubleClick={e => {
                                                e.stopPropagation();
                                                if (obj.locked) return;
                                                if (obj.type === "text-box") {
                                                    setSelectedIds([obj.id]);
                                                    setEditingObjId(obj.id);
                                                    setEditDraft(obj.text ?? "");
                                                } else if (obj.type === "shape" && obj.shapeKind !== "line" && obj.shapeKind !== "arrow") {
                                                    setSelectedIds([obj.id]);
                                                    setEditingObjId(obj.id);
                                                    setEditDraft(obj.label ?? "");
                                                }
                                            }}
                                        >
                                            {isEditing && obj.type === "shape" ? (
                                                <div style={{position: "relative", width: "100%", height: "100%"}}>
                                                    {renderShapeSvg(obj)}
                                                    <textarea
                                                        autoFocus
                                                        className="slide-shape-editor"
                                                        value={editDraft}
                                                        onChange={e => setEditDraft(e.target.value)}
                                                        onBlur={commitInlineEdit}
                                                        onKeyDown={e => { if (e.key === "Escape") commitInlineEdit(); }}
                                                        onPointerDown={e => e.stopPropagation()}
                                                        placeholder="도형 텍스트 입력..."
                                                    />
                                                </div>
                                            ) : isEditing ? (
                                                <textarea
                                                    autoFocus
                                                    className="slide-textbox-editor"
                                                    style={{
                                                        fontSize: obj.fontSize ?? (isHeadingSize ? 40 : 22),
                                                        fontWeight: isHeadingSize ? 800 : 500,
                                                        textAlign: obj.textAlign ?? "left",
                                                    }}
                                                    value={editDraft}
                                                    onChange={e => setEditDraft(e.target.value)}
                                                    onBlur={commitInlineEdit}
                                                    onKeyDown={e => { if (e.key === "Escape") commitInlineEdit(); }}
                                                    onPointerDown={e => e.stopPropagation()}
                                                />
                                            ) : (
                                                renderObjectBody(obj, currentSlide.canvas.background)
                                            )}

                                            {isSingleSelected && !isEditing && !obj.locked && (
                                                <>
                                                    <div className="slide-rotate-handle" title="드래그하여 회전 (Shift: 15° 스냅)" onPointerDown={e => startRotate(e, obj)}>
                                                        <RotateCw size={12} />
                                                    </div>
                                                    {(["nw", "n", "ne", "e", "se", "s", "sw", "w"] as ResizeHandle[]).map(h => (
                                                        <div key={h} className={`slide-resize-handle handle-${h}`} onPointerDown={e => startResize(e, obj, h)} />
                                                    ))}
                                                </>
                                            )}
                                        </div>
                                    );
                                })}

                                {marquee && <div className="slide-marquee-box" style={{left: marquee.x, top: marquee.y, width: marquee.w, height: marquee.h}} />}
                                {guides.x.map((gx, i) => <div key={`gx-${i}`} className="slide-guide-v" style={{left: gx}} />)}
                                {guides.y.map((gy, i) => <div key={`gy-${i}`} className="slide-guide-h" style={{top: gy}} />)}
                            </div>
                        </div>
                    </div>

                    {/* Floating AI Space Capsule Dock */}
                    {look === "space" && (
                        <div className="space-slide-dock no-print">
                            <button type="button" className="space-icon-btn" onClick={() => { unit.undo(); bump(); }} title="실행 취소 (⌘Z)"><Undo2 size={14} /></button>
                            <button type="button" className="space-icon-btn" onClick={() => { unit.redo(); bump(); }} title="다시 실행 (⌘⇧Z)"><Redo2 size={14} /></button>
                            <div className="space-divider" />
                            <button type="button" className="space-btn" onClick={() => handleAddTemplateSlide("blank")} title="새 슬라이드">
                                <Plus size={14} /><span>슬라이드</span>
                            </button>
                            <button
                                type="button"
                                className={`space-btn ${openPopover === "template" ? "active" : ""}`}
                                onClick={() => setOpenPopover(p => (p === "template" ? null : "template"))}
                                title="레이아웃 템플릿"
                            >
                                <LayoutTemplate size={14} /><span>템플릿</span>
                            </button>
                            {openPopover === "template" && (
                                <div className="ribbon-popover dock-popover-up" style={{left: 60, width: 236}}>
                                    <div className="popover-label">레이아웃 템플릿 추가</div>
                                    {SLIDE_LAYOUT_TEMPLATES.map(tpl => (
                                        <button
                                            key={tpl.id}
                                            type="button"
                                            className="popover-menu-btn"
                                            style={{display: "flex", flexDirection: "column", alignItems: "flex-start", gap: 2}}
                                            onClick={() => handleAddTemplateSlide(tpl.id)}
                                        >
                                            <span style={{fontWeight: 700, fontSize: 12}}>{tpl.label}</span>
                                            <span style={{fontSize: 11, color: "#64748b"}}>{tpl.desc}</span>
                                        </button>
                                    ))}
                                </div>
                            )}
                            <div className="space-divider" />
                            <button type="button" className="space-icon-btn" onClick={handleInsertTextBox} title="텍스트 추가"><Type size={14} /></button>
                            <button type="button" className="space-icon-btn" onClick={() => handleInsertShape("rectangle")} title="사각형 추가"><Square size={14} /></button>
                            <button type="button" className="space-icon-btn" onClick={() => handleInsertShape("ellipse")} title="원형 추가"><Circle size={14} /></button>
                            <button type="button" className="space-icon-btn" onClick={() => handleInsertShape("arrow")} title="화살표 추가"><ArrowRight size={14} /></button>
                            <button type="button" className="space-icon-btn" onClick={() => handleInsertImage(SAMPLE_SLIDE_IMG, "DocOffice Banner")} title="배너 이미지 추가"><ImagePlus size={14} /></button>
                            <div className="space-divider" />
                            <button
                                type="button"
                                className={`space-btn ${showInspector ? "active" : ""}`}
                                onClick={() => setSpaceInspectorPinned(p => !p)}
                                title="속성 · 레이어 패널 토글"
                            >
                                <SlidersHorizontal size={13} /><span>속성</span>
                            </button>
                            <button
                                type="button"
                                className="space-icon-btn"
                                onClick={() => downloadPptx("doc-office-deck.pptx", slidesToPptxBytes(deck))}
                                title="PowerPoint (.pptx) 내보내기"
                            >
                                <Download size={14} />
                            </button>
                            <button
                                type="button"
                                className="space-present-pill"
                                onClick={() => { if (editingObjId) commitInlineEdit(); setPresenting(true); }}
                                title="전체화면 발표 시작"
                            >
                                <Play size={12} fill="currentColor" /><span>발표</span>
                            </button>
                        </div>
                    )}

                    {/* Speaker Notes Strip */}
                    <div className="slide-notes-bar">
                        <span className="slide-notes-label">발표자 노트</span>
                        <input
                            className="slide-notes-input"
                            value={currentSlide.notes}
                            onChange={e => { updateSlideNotes(unit, currentSlide.rootIndex, e.target.value); bump(); }}
                            placeholder="이 슬라이드의 발표자 노트를 입력하세요..."
                        />
                    </div>
                </div>

                {/* Right Inspector with Props | Layers Tabs (Auto-hides in AI Space when nothing is selected) */}
                {showInspector && (
                <aside className={`slide-inspector ${look === "space" ? "floating-space-inspector" : ""}`}>
                    <div className="insp-tabs">
                        <button type="button" className={`insp-tab-btn ${inspectorTab === "props" ? "active" : ""}`} onClick={() => setInspectorTab("props")}>
                            <SlidersHorizontal size={12} /> 속성
                        </button>
                        <button type="button" className={`insp-tab-btn ${inspectorTab === "layers" ? "active" : ""}`} onClick={() => setInspectorTab("layers")}>
                            <Layers size={12} /> 레이어 ({currentSlide.objects.length})
                        </button>
                    </div>

                    {inspectorTab === "layers" ? (
                        <div className="layers-list">
                            {layersOrdered.map(obj => {
                                const isSel = selectedIds.includes(obj.id);
                                return (
                                    <div
                                        key={obj.id}
                                        className={`layer-row ${isSel ? "active" : ""} ${obj.hidden ? "is-hidden" : ""}`}
                                        onClick={() => setSelectedIds(expandWithGroup(obj, currentSlide))}
                                    >
                                        <span className="layer-name">
                                            {obj.groupId ? "▣ " : ""}{objectDisplayName(obj)}
                                        </span>
                                        <div className="layer-actions">
                                            <button
                                                type="button"
                                                className="layer-icon-btn"
                                                title={obj.locked ? "잠금 해제" : "잠금"}
                                                onClick={e => { e.stopPropagation(); updateObjectMeta(unit, obj.path, {locked: !obj.locked}); bump(); }}
                                            >
                                                {obj.locked ? <Lock size={12} color="#d97706" /> : <Unlock size={12} />}
                                            </button>
                                            <button
                                                type="button"
                                                className="layer-icon-btn"
                                                title={obj.hidden ? "표시" : "숨기기"}
                                                onClick={e => { e.stopPropagation(); updateObjectMeta(unit, obj.path, {hidden: !obj.hidden}); bump(); }}
                                            >
                                                {obj.hidden ? <EyeOff size={12} color="#94a3b8" /> : <Eye size={12} />}
                                            </button>
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    ) : selectedObjects.length > 1 ? (
                        <>
                            <div className="insp-title">
                                다중 선택 ({selectedObjects.length}개){hasGroupedSelection ? " · 그룹" : ""}
                            </div>
                            <div style={{display: "flex", gap: 6, marginBottom: 10}}>
                                <button type="button" className="btn-xs" style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}} onClick={() => { groupSlideObjects(unit, selectedObjects); bump(); }}>
                                    <Group size={12} /> 그룹화 (⌘G)
                                </button>
                                {hasGroupedSelection && (
                                    <button type="button" className="btn-xs" style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}} onClick={() => { ungroupSlideObjects(unit, selectedObjects); bump(); }}>
                                        <Ungroup size={12} /> 해제
                                    </button>
                                )}
                            </div>
                            <div className="insp-subtitle">정렬 (Align)</div>
                            <div className="align-btn-grid">
                                <button type="button" className="tool-btn" onClick={() => handleAlign("left")} title="왼쪽 맞춤"><AlignStartVertical size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("center")} title="가로 가운데 맞춤"><AlignCenterVertical size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("right")} title="오른쪽 맞춤"><AlignEndVertical size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("top")} title="위쪽 맞춤"><AlignStartHorizontal size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("middle")} title="세로 가운데 맞춤"><AlignCenterHorizontal size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("bottom")} title="아래쪽 맞춤"><AlignEndHorizontal size={15} /></button>
                            </div>
                            {selectedObjects.length >= 3 && (
                                <>
                                    <div className="insp-subtitle">균등 분배 (Distribute)</div>
                                    <div style={{display: "flex", gap: 6}}>
                                        <button type="button" className="btn-xs" style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}} onClick={() => handleAlign("distribute-h")}><AlignHorizontalDistributeCenter size={13} /> 가로</button>
                                        <button type="button" className="btn-xs" style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}} onClick={() => handleAlign("distribute-v")}><AlignVerticalDistributeCenter size={13} /> 세로</button>
                                    </div>
                                </>
                            )}
                        </>
                    ) : primaryObj && activeFrame ? (
                        <>
                            <div className="insp-title">
                                {primaryObj.type === "shape" ? `도형 (${primaryObj.shapeKind})` : primaryObj.type === "image" ? "이미지" : "텍스트 상자"} 속성
                            </div>

                            <div className="insp-subtitle" style={{marginTop: 0}}>캔버스 정렬</div>
                            <div className="align-btn-grid" style={{marginBottom: 10}}>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("left")} title="캔버스 왼쪽"><AlignStartVertical size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("center")} title="캔버스 가로 중앙"><AlignCenterVertical size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("right")} title="캔버스 오른쪽"><AlignEndVertical size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("top")} title="캔버스 상단"><AlignStartHorizontal size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("middle")} title="캔버스 세로 중앙"><AlignCenterHorizontal size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("bottom")} title="캔버스 하단"><AlignEndHorizontal size={14} /></button>
                            </div>

                            <div className="insp-grid">
                                <label className="insp-field"><span>X</span><input type="number" value={activeFrame.x} onChange={e => { updateObjectFrame(unit, primaryObj.path, {x: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>Y</span><input type="number" value={activeFrame.y} onChange={e => { updateObjectFrame(unit, primaryObj.path, {y: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>W</span><input type="number" value={activeFrame.width} onChange={e => { updateObjectFrame(unit, primaryObj.path, {width: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>H</span><input type="number" value={activeFrame.height} onChange={e => { updateObjectFrame(unit, primaryObj.path, {height: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>회전°</span><input type="number" value={activeFrame.rotation} onChange={e => { updateObjectFrame(unit, primaryObj.path, {rotation: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>레이어 Z</span><input type="number" value={activeFrame.z} onChange={e => { updateObjectFrame(unit, primaryObj.path, {z: Number(e.target.value)}); bump(); }} /></label>
                            </div>

                            {primaryObj.type === "shape" && (
                                <>
                                    <div className="insp-subtitle">채우기 색상</div>
                                    <div className="swatch-row">
                                        {SWATCHES.map(c => (
                                            <button key={c} type="button" className={`swatch ${primaryObj.fill === c ? "active" : ""}`} style={{background: c}} onClick={() => { updateShapeStyle(unit, primaryObj.path, {fill: c}); bump(); }} />
                                        ))}
                                    </div>
                                    <div className="insp-subtitle">테두리 색상</div>
                                    <div className="swatch-row">
                                        {STROKE_SWATCHES.map(c => (
                                            <button key={c} type="button" className={`swatch ${primaryObj.stroke === c ? "active" : ""}`} style={{background: c}} onClick={() => { updateShapeStyle(unit, primaryObj.path, {stroke: c}); bump(); }} />
                                        ))}
                                    </div>
                                    <div className="insp-subtitle">테두리 굵기 ({primaryObj.strokeWidth ?? 2}px)</div>
                                    <input type="range" min={0} max={10} value={primaryObj.strokeWidth ?? 2} style={{width: "100%"}} onChange={e => { updateShapeStyle(unit, primaryObj.path, {strokeWidth: Number(e.target.value)}); bump(); }} />
                                    <div style={{display: "flex", gap: 6, marginTop: 6}}>
                                        <button type="button" className={`btn-xs ${primaryObj.dashed ? "active" : ""}`} style={{flex: 1}} onClick={() => { updateShapeStyle(unit, primaryObj.path, {dashed: !primaryObj.dashed}); bump(); }}>점선 테두리</button>
                                        <button type="button" className={`btn-xs ${primaryObj.shadow ? "active" : ""}`} style={{flex: 1}} onClick={() => { updateShapeStyle(unit, primaryObj.path, {shadow: !primaryObj.shadow}); bump(); }}>그림자</button>
                                    </div>
                                    <div className="insp-subtitle">투명도 ({primaryObj.opacity ?? 100}%)</div>
                                    <input type="range" min={10} max={100} value={primaryObj.opacity ?? 100} style={{width: "100%"}} onChange={e => { updateShapeStyle(unit, primaryObj.path, {opacity: Number(e.target.value)}); bump(); }} />
                                    {primaryObj.shapeKind === "rectangle" && (
                                        <>
                                            <div className="insp-subtitle">모서리 둥글기 ({primaryObj.radius ?? 12}px)</div>
                                            <input type="range" min={0} max={64} value={primaryObj.radius ?? 12} style={{width: "100%"}} onChange={e => { updateShapeStyle(unit, primaryObj.path, {radius: Number(e.target.value)}); bump(); }} />
                                        </>
                                    )}
                                    <div style={{fontSize: 11, color: "#64748b", marginTop: 8}}>
                                        팁: 도형을 <strong>더블클릭</strong>하면 도형 안에 직접 텍스트를 입력할 수 있습니다.
                                    </div>
                                </>
                            )}

                            {primaryObj.type === "text-box" && (
                                <>
                                    <div className="insp-subtitle">글자 크기 & 정렬</div>
                                    <div style={{display: "flex", gap: 6, alignItems: "center"}}>
                                        <input type="number" min={10} max={120} className="popover-input" style={{width: 66}} value={primaryObj.fontSize ?? (activeFrame.y < 180 && activeFrame.width > 500 ? 40 : 22)} onChange={e => { updateTextBoxStyle(unit, primaryObj.path, {fontSize: Number(e.target.value)}); bump(); }} />
                                        <button type="button" className={`tool-btn ${primaryObj.textAlign === "left" ? "active" : ""}`} onClick={() => { updateTextBoxStyle(unit, primaryObj.path, {textAlign: "left"}); bump(); }}><AlignLeft size={14} /></button>
                                        <button type="button" className={`tool-btn ${primaryObj.textAlign === "center" ? "active" : ""}`} onClick={() => { updateTextBoxStyle(unit, primaryObj.path, {textAlign: "center"}); bump(); }}><AlignCenter size={14} /></button>
                                        <button type="button" className={`tool-btn ${primaryObj.textAlign === "right" ? "active" : ""}`} onClick={() => { updateTextBoxStyle(unit, primaryObj.path, {textAlign: "right"}); bump(); }}><AlignRight size={14} /></button>
                                    </div>
                                    <div className="insp-subtitle">글자 색상</div>
                                    <div className="swatch-row">
                                        {TEXT_SWATCHES.map(c => (
                                            <button key={c || "auto"} type="button" className={`swatch ${primaryObj.textColor === c ? "active" : ""}`} style={{background: c || "#ffffff"}} title={c || "자동"} onClick={() => { updateTextBoxStyle(unit, primaryObj.path, {textColor: c}); bump(); }} />
                                        ))}
                                    </div>
                                </>
                            )}
                        </>
                    ) : (
                        <>
                            <div className="insp-title">슬라이드 캔버스</div>
                            <div style={{fontSize: 12, color: "#475569", marginBottom: 10}}>
                                크기: <strong>{currentSlide.canvas.width} × {currentSlide.canvas.height}</strong> (16:9)
                            </div>
                            <div className="insp-subtitle">배경 테마</div>
                            <div className="swatch-row">
                                {SWATCHES.map(c => (
                                    <button key={c} type="button" className={`swatch ${currentSlide.canvas.background === c ? "active" : ""}`} style={{background: c}} onClick={() => { updateSlideBackground(unit, currentSlide.rootIndex, c); bump(); }} />
                                ))}
                            </div>
                            <div className="insp-subtitle">발표 전환 효과 (Transition)</div>
                            <select
                                className="ribbon-select"
                                style={{width: "100%", height: 30}}
                                value={currentSlide.transition}
                                onChange={e => { updateSlideTransition(unit, currentSlide.rootIndex, e.target.value as SlideTransitionKind); bump(); }}
                            >
                                <option value="none">없음 (None)</option>
                                <option value="fade">페이드 (Fade)</option>
                                <option value="slide">슬라이드 밀기 (Slide)</option>
                                <option value="zoom">확대 전환 (Zoom)</option>
                            </select>
                            <div style={{fontSize: 11, color: "#64748b", marginTop: 14, lineHeight: 1.6}}>
                                • 도형 더블클릭으로 내부 텍스트 직접 입력<br />
                                • 캔버스 우클릭으로 빠른 컨텍스트 메뉴 열기<br />
                                • 좌측 필름스트립을 드래그해 슬라이드 순서 변경
                            </div>
                        </>
                    )}
                </aside>
                )}
            </div>

            {/* Canvas Right-Click Context Menu */}
            {contextMenu && (
                <div
                    className="ctx-menu"
                    style={{left: Math.min(contextMenu.x, window.innerWidth - 200), top: Math.min(contextMenu.y, window.innerHeight - 260)}}
                    onClick={e => e.stopPropagation()}
                >
                    {selectedObjects.length > 0 && (
                        <>
                            <button type="button" className="ctx-menu-item" onClick={() => { clipboardRef.current = cloneSlideObjectNodes(unit, selectedObjects.map(o => o.path), 28); setContextMenu(null); }}>복사 (⌘C)</button>
                            <button type="button" className="ctx-menu-item" onClick={() => { const d = duplicateSlideObjects(unit, currentSlide.rootIndex, selectedObjects.map(o => o.path)); setSelectedIds(d.map(p => p.join("."))); setContextMenu(null); bump(); }}>복제 (⌘D)</button>
                            {selectedObjects.length >= 2 && (
                                <button type="button" className="ctx-menu-item" onClick={() => { groupSlideObjects(unit, selectedObjects); setContextMenu(null); bump(); }}>그룹화 (⌘G)</button>
                            )}
                            {hasGroupedSelection && (
                                <button type="button" className="ctx-menu-item" onClick={() => { ungroupSlideObjects(unit, selectedObjects); setContextMenu(null); bump(); }}>그룹 해제 (⌘⇧G)</button>
                            )}
                            {primaryObj && (
                                <>
                                    <div className="ctx-menu-sep" />
                                    <button type="button" className="ctx-menu-item" onClick={() => { bringToFront(unit, primaryObj, currentSlide.objects); setContextMenu(null); bump(); }}>맨 앞으로 가져오기</button>
                                    <button type="button" className="ctx-menu-item" onClick={() => { sendToBack(unit, primaryObj, currentSlide.objects); setContextMenu(null); bump(); }}>맨 뒤로 보내기</button>
                                    <button type="button" className="ctx-menu-item" onClick={() => { updateObjectMeta(unit, primaryObj.path, {locked: !primaryObj.locked}); setContextMenu(null); bump(); }}>{primaryObj.locked ? "잠금 해제" : "위치 잠금"}</button>
                                </>
                            )}
                            <div className="ctx-menu-sep" />
                            <button type="button" className="ctx-menu-item danger" onClick={() => { deleteSlideObjects(unit, selectedObjects.filter(o => !o.locked).map(o => o.path)); setSelectedIds([]); setContextMenu(null); bump(); }}>삭제 (Delete)</button>
                        </>
                    )}
                    {clipboardRef.current.length > 0 && (
                        <button type="button" className="ctx-menu-item" onClick={() => { const p = pasteSlideObjectNodes(unit, currentSlide.rootIndex, clipboardRef.current); setSelectedIds(p.map(x => x.join("."))); setContextMenu(null); bump(); }}>붙여넣기 (⌘V)</button>
                    )}
                    {selectedObjects.length === 0 && clipboardRef.current.length === 0 && (
                        <>
                            <button type="button" className="ctx-menu-item" onClick={() => { handleInsertTextBox(); setContextMenu(null); }}>텍스트 상자 추가</button>
                            <button type="button" className="ctx-menu-item" onClick={() => { handleInsertShape("rectangle"); setContextMenu(null); }}>사각형 추가</button>
                        </>
                    )}
                </div>
            )}

            <div className="status-footer">
                <span>
                    DocOffice Slides · 절대좌표 디자인 캔버스 (1280×720 · CRDT) · 슬라이드 {currentSlide.slideNumber} / {deck.length}
                </span>
                <span>
                    {selectedObjects.length > 1
                        ? `다중 선택: ${selectedObjects.length}개 오브젝트`
                        : primaryObj && activeFrame
                          ? `선택: ${primaryObj.type} (X:${activeFrame.x}, Y:${activeFrame.y}, W:${activeFrame.width}, H:${activeFrame.height}, ${activeFrame.rotation}°)`
                          : `오브젝트 ${currentSlide.objects.length}개 · 전환: ${currentSlide.transition}`}
                </span>
            </div>

            {/* Full-Screen Presentation Mode Overlay with Slide Transitions */}
            {presenting && (
                <div className="present-overlay" role="dialog" aria-label="프레젠테이션 모드">
                    <div className="present-stage">
                        <div
                            key={`${currentSlide.rootIndex}-${currentSlide.transition}`}
                            className={`present-slide-box present-tr-${currentSlide.transition}`}
                            style={{width: currentSlide.canvas.width * presentScale, height: currentSlide.canvas.height * presentScale}}
                        >
                            <div
                                style={{
                                    width: currentSlide.canvas.width,
                                    height: currentSlide.canvas.height,
                                    background: currentSlide.canvas.background,
                                    transform: `scale(${presentScale})`,
                                    transformOrigin: "top left",
                                    position: "relative",
                                    overflow: "hidden",
                                    borderRadius: 8,
                                    boxShadow: "0 24px 64px rgba(0, 0, 0, 0.55)",
                                }}
                            >
                                {currentSlide.objects.filter(o => !o.hidden).map(obj => (
                                    <div
                                        key={obj.id}
                                        style={{
                                            position: "absolute",
                                            left: obj.frame.x,
                                            top: obj.frame.y,
                                            width: obj.frame.width,
                                            height: obj.frame.height,
                                            zIndex: obj.frame.z,
                                            transform: `rotate(${obj.frame.rotation}deg)`,
                                        }}
                                    >
                                        {renderObjectBody(obj, currentSlide.canvas.background)}
                                    </div>
                                ))}
                            </div>
                        </div>
                    </div>

                    {presentNotesOpen && (
                        <div className="present-notes-drawer">
                            <strong>발표자 노트 ({currentSlide.slideNumber}/{deck.length}):</strong>{" "}
                            {currentSlide.notes || "등록된 발표자 노트가 없습니다."}
                        </div>
                    )}

                    <div className="present-hud">
                        <button type="button" className="present-hud-btn" disabled={safeSlideIdx === 0} onClick={() => setActiveSlideIdx(i => Math.max(0, i - 1))} title="이전 슬라이드 (←)"><ChevronLeft size={16} /></button>
                        <span className="present-counter">{currentSlide.slideNumber} / {deck.length}</span>
                        <button type="button" className="present-hud-btn" disabled={safeSlideIdx >= deck.length - 1} onClick={() => setActiveSlideIdx(i => Math.min(deck.length - 1, i + 1))} title="다음 슬라이드 (→ / Space)"><ChevronRight size={16} /></button>
                        <span className="present-hud-sep" />
                        <button type="button" className={`present-hud-btn ${presentNotesOpen ? "active" : ""}`} onClick={() => setPresentNotesOpen(o => !o)} title="발표자 노트 보기 (N)"><FileText size={14} /> 노트</button>
                        <button type="button" className="present-hud-btn exit" onClick={() => setPresenting(false)} title="프레젠테이션 종료 (ESC)"><X size={14} /> 종료</button>
                    </div>
                </div>
            )}
        </div>
    );
}
