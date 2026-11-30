import {useCallback, useEffect, useMemo, useRef, useState} from "react";
import {
    Download,
    GitFork,
    LayoutList,
    Link2,
    Maximize2,
    Minus,
    Plus,
    Redo2,
    StickyNote,
    Trash2,
    Undo2,
    Workflow,
} from "lucide-react";
import type {DocUnit} from "@barocss/office-core";
import {BoardFacade} from "@barocss/office-sdk";
import {
    addShape,
    connectSlideObjects,
    deleteSlideObject,
    extractSlideDeck,
    syncSlideConnectors,
    updateObjectFrame,
    updateShapeStyle,
} from "@barocss/office-slide";
import type {SlideObjectView} from "@barocss/office-slide";
import type {OfficeLook} from "../App.tsx";
import {useUnitPresence} from "../lib/presence.ts";

interface BoardStageProps {
    unit: DocUnit;
    look: OfficeLook;
    onBoardMutated?: () => void;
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

function isConnectorObject(obj: SlideObjectView): boolean {
    return obj.type === "shape" && (obj.shapeKind === "arrow" || obj.shapeKind === "line");
}

function isMindmapObject(obj: SlideObjectView): boolean {
    return obj.type === "shape" && !isConnectorObject(obj) && (obj.radius ?? 12) >= 20;
}

export default function BoardStage({unit, onBoardMutated}: BoardStageProps) {
    const viewportRef = useRef<HTMLDivElement | null>(null);
    const [version, setVersion] = useState(0);
    const [pan, setPan] = useState({x: 60, y: 40});
    const [zoom, setZoom] = useState(0.92);
    const [selectedId, setSelectedId] = useState<string | null>(null);
    const [editingId, setEditingId] = useState<string | null>(null);
    const [editDraft, setEditDraft] = useState("");
    const [connectMode, setConnectMode] = useState(false);
    const [connectSourceId, setConnectSourceId] = useState<string | null>(null);
    const [stickyColorIdx, setStickyColorIdx] = useState(0);
    const {peers, broadcastCursor} = useUnitPresence(unit.id);

    // Local smooth drag/resize preview overrides (committed to CRDT on pointerup)
    const [dragPreview, setDragPreview] = useState<Record<string, {x: number; y: number; width: number; height: number}>>({});
    const dragRef = useRef<{
        mode: "pan" | "move" | "resize";
        objId?: string;
        objPath?: number[];
        startClientX: number;
        startClientY: number;
        origPanX: number;
        origPanY: number;
        origFrame?: {x: number; y: number; width: number; height: number};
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
    const cards = useMemo(() => objects.filter(o => !isConnectorObject(o) && !o.hidden), [objects]);
    const connectors = useMemo(() => objects.filter(o => isConnectorObject(o) && !o.hidden), [objects]);

    const getEffectiveFrame = useCallback(
        (obj: SlideObjectView) => {
            const ov = dragPreview[obj.id];
            return ov ?? obj.frame;
        },
        [dragPreview],
    );

    const cardById = useMemo(() => {
        const map = new Map<string, SlideObjectView>();
        for (const c of cards) map.set(c.id, c);
        return map;
    }, [cards]);

    const selectedObj = selectedId ? cardById.get(selectedId) ?? null : null;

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
        if (!rect || cards.length === 0) {
            setPan({x: 60, y: 40});
            setZoom(0.95);
            return;
        }
        let minX = Infinity;
        let minY = Infinity;
        let maxX = -Infinity;
        let maxY = -Infinity;
        for (const c of cards) {
            minX = Math.min(minX, c.frame.x);
            minY = Math.min(minY, c.frame.y);
            maxX = Math.max(maxX, c.frame.x + c.frame.width);
            maxY = Math.max(maxY, c.frame.y + c.frame.height);
        }
        const contentW = Math.max(200, maxX - minX);
        const contentH = Math.max(160, maxY - minY);
        const pad = 88;
        const nextZoom = Math.min(1.15, Math.max(0.45, Math.min((rect.width - pad * 2) / contentW, (rect.height - pad * 2) / contentH)));
        const nextPanX = Math.round((rect.width - contentW * nextZoom) / 2 - minX * nextZoom);
        const nextPanY = Math.round((rect.height - contentH * nextZoom) / 2 - minY * nextZoom + 14);
        setZoom(Math.round(nextZoom * 100) / 100);
        setPan({x: nextPanX, y: nextPanY});
    }, [cards]);

    useEffect(() => {
        const t = setTimeout(() => fitToContent(), 40);
        return () => clearTimeout(t);
    }, [unit]);

    // Global pointer handlers for pan / drag / resize
    useEffect(() => {
        const onMove = (e: PointerEvent) => {
            const d = dragRef.current;
            if (!d) return;
            const dx = e.clientX - d.startClientX;
            const dy = e.clientY - d.startClientY;
            if (Math.abs(dx) > 3 || Math.abs(dy) > 3) d.moved = true;

            if (d.mode === "pan") {
                setPan({x: d.origPanX + dx, y: d.origPanY + dy});
            } else if (d.mode === "move" && d.objId && d.origFrame) {
                setDragPreview(prev => ({
                    ...prev,
                    [d.objId!]: {
                        ...d.origFrame!,
                        x: Math.round(d.origFrame!.x + dx / zoom),
                        y: Math.round(d.origFrame!.y + dy / zoom),
                    },
                }));
            } else if (d.mode === "resize" && d.objId && d.origFrame) {
                setDragPreview(prev => ({
                    ...prev,
                    [d.objId!]: {
                        ...d.origFrame!,
                        width: Math.max(140, Math.round(d.origFrame!.width + dx / zoom)),
                        height: Math.max(64, Math.round(d.origFrame!.height + dy / zoom)),
                    },
                }));
            }
        };

        const onUp = () => {
            const d = dragRef.current;
            if (!d) return;
            dragRef.current = null;
            if ((d.mode === "move" || d.mode === "resize") && d.objId && d.objPath && d.moved && boardSlide) {
                setDragPreview(prev => {
                    const nextFrame = prev[d.objId!];
                    if (nextFrame) {
                        updateObjectFrame(unit, d.objPath!, nextFrame);
                        const latestSlide = extractSlideDeck(unit)[0];
                        if (latestSlide) syncSlideConnectors(unit, latestSlide);
                        refresh();
                    }
                    const copy = {...prev};
                    delete copy[d.objId!];
                    return copy;
                });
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
    }, [zoom, unit, boardSlide, refresh]);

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

    const minimap = useMemo(() => {
        if (cards.length === 0) return null;
        let minX = Infinity;
        let minY = Infinity;
        let maxX = -Infinity;
        let maxY = -Infinity;
        for (const c of cards) {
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
    }, [cards, pan, zoom]);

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
            setSelectedId(id);
            if (autoEdit) {
                setEditingId(id);
                setEditDraft(label);
            }
            refresh();
        },
        [boardSlide, stickyColorIdx, unit, objects.length, refresh],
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
                const rect = viewportRef.current?.getBoundingClientRect();
                if (rect) {
                    const center = screenToWorld(rect.left + rect.width / 2, rect.top + rect.height / 2);
                    x = center.x - 110;
                    y = center.y - 36;
                }
            }
            // Collision-aware placement: nudge down cleanly if another card already occupies (x, y)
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
            setSelectedId(newId);
            setEditingId(newId);
            setEditDraft(parent ? "하위 전략 노드" : "핵심 토픽");
            refresh();
        },
        [boardSlide, connectors, cards, objects.length, screenToWorld, unit, refresh],
    );

    // Delete / Undo / Redo / Tab (child branch) / Enter (sibling) / Cmd+D (duplicate)
    useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
            if (editingId) return;
            const tag = (e.target as HTMLElement | null)?.tagName;
            if (tag === "INPUT" || tag === "TEXTAREA") return;
            if ((e.key === "Backspace" || e.key === "Delete") && selectedObj && boardSlide) {
                e.preventDefault();
                const attached = connectors.filter(c => c.fromId === selectedObj.id || c.toId === selectedObj.id);
                const toDelete = [...attached, selectedObj].sort((a, b) => b.path[1] - a.path[1]);
                for (const item of toDelete) {
                    deleteSlideObject(unit, item.path);
                }
                setSelectedId(null);
                refresh();
            } else if (e.key === "Tab" && selectedObj && boardSlide) {
                e.preventDefault();
                addMindmapNode(selectedObj);
            } else if (e.key === "Enter" && selectedObj && boardSlide) {
                e.preventDefault();
                const incoming = connectors.find(c => c.toId === selectedObj.id);
                const parentObj = incoming?.fromId ? cardById.get(incoming.fromId) : undefined;
                if (parentObj) {
                    addMindmapNode(parentObj);
                } else {
                    addStickyNoteAt(selectedObj.frame.x, selectedObj.frame.y + selectedObj.frame.height + 24, "새 메모", true);
                }
            } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "d" && selectedObj && boardSlide) {
                e.preventDefault();
                const path = addShape(unit, boardSlide.rootIndex, {
                    kind: "rectangle",
                    label: selectedObj.label || "복제 카드",
                    fill: selectedObj.fill,
                    stroke: selectedObj.stroke,
                    strokeWidth: 2,
                    radius: selectedObj.radius ?? 12,
                    shadow: true,
                    frame: {
                        x: selectedObj.frame.x + 28,
                        y: selectedObj.frame.y + 28,
                        width: selectedObj.frame.width,
                        height: selectedObj.frame.height,
                        z: objects.length + 6,
                    },
                });
                setSelectedId(path.join("."));
                refresh();
            } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "z") {
                e.preventDefault();
                if (e.shiftKey) unit.redo();
                else unit.undo();
                refresh();
            }
        };
        window.addEventListener("keydown", onKeyDown);
        return () => window.removeEventListener("keydown", onKeyDown);
    }, [editingId, selectedObj, connectors, cardById, boardSlide, unit, objects.length, refresh, addMindmapNode, addStickyNoteAt]);

    const commitEdit = useCallback(
        (obj: SlideObjectView) => {
            updateShapeStyle(unit, obj.path, {label: editDraft.trim() || "메모"});
            setEditingId(null);
            refresh();
        },
        [unit, editDraft, refresh],
    );

    const handleCardClick = (obj: SlideObjectView) => {
        if (connectMode && boardSlide) {
            if (!connectSourceId) {
                setConnectSourceId(obj.id);
                setSelectedId(obj.id);
                return;
            }
            if (connectSourceId !== obj.id) {
                const srcObj = cardById.get(connectSourceId);
                if (srcObj) {
                    connectSlideObjects(unit, boardSlide.rootIndex, srcObj, obj, "#4f46e5");
                }
                setConnectMode(false);
                setConnectSourceId(null);
                setSelectedId(obj.id);
                refresh();
            }
            return;
        }
        setSelectedId(obj.id);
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

    return (
        <main className="board-stage">
            {/* Floating FigJam / Univer Boards Top Toolbar */}
            <div className="board-floating-bar no-print" role="toolbar" aria-label="화이트보드 도구">
                <button
                    type="button"
                    className="board-tool-btn primary"
                    onClick={() => {
                        const rect = viewportRef.current?.getBoundingClientRect();
                        const center = rect
                            ? screenToWorld(rect.left + rect.width / 2, rect.top + rect.height / 2)
                            : {x: 320, y: 220};
                        addStickyNoteAt(center.x - 110 + (cards.length % 4) * 18, center.y - 70 + (cards.length % 3) * 18, "새 스티커 메모", true);
                    }}
                    title="스티커 메모 추가 (빈 캔버스 더블클릭으로도 생성)"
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
                    disabled={!selectedObj}
                    onClick={() => selectedObj && addMindmapNode(selectedObj)}
                    title="선택한 노드에서 하위 가지 노드 자동 분기"
                >
                    <GitFork size={14} />
                    <span>하위 분기</span>
                </button>
                <button
                    type="button"
                    className={`board-tool-btn ${connectMode ? "active" : ""}`}
                    onClick={() => {
                        setConnectMode(m => {
                            const next = !m;
                            setConnectSourceId(next && selectedId ? selectedId : null);
                            return next;
                        });
                    }}
                    title="두 카드를 자석 연결선으로 연결"
                >
                    <Link2 size={14} />
                    <span>{connectMode ? (connectSourceId ? "대상 클릭" : "시작 클릭") : "연결선"}</span>
                </button>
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
                    title="현재 화이트보드를 SVG 벡터 이미지로 저장"
                >
                    <Download size={14} />
                    <span>SVG</span>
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

            {/* Infinite Dot-Grid Canvas */}
            <div
                ref={viewportRef}
                className={`board-viewport ${connectMode ? "is-connecting" : ""}`}
                style={{
                    backgroundSize: `${Math.round(24 * zoom)}px ${Math.round(24 * zoom)}px`,
                    backgroundPosition: `${pan.x}px ${pan.y}px`,
                }}
                onWheel={handleWheel}
                onPointerMove={e => {
                    const pt = screenToWorld(e.clientX, e.clientY);
                    broadcastCursor(pt.x, pt.y);
                }}
                onPointerDown={e => {
                    if (e.target !== e.currentTarget && !(e.target as HTMLElement).classList.contains("board-world-svg")) {
                        return;
                    }
                    setSelectedId(null);
                    setEditingId(null);
                    dragRef.current = {
                        mode: "pan",
                        startClientX: e.clientX,
                        startClientY: e.clientY,
                        origPanX: pan.x,
                        origPanY: pan.y,
                        moved: false,
                    };
                }}
                onDoubleClick={e => {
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
                    {/* Live Magnetic Curved Bezier Connectors */}
                    <svg className="board-world-svg" width={4000} height={3000} style={{left: -1000, top: -1000}}>
                        <defs>
                            <marker id="board-arrow" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto">
                                <path d="M 1 1 L 9 5 L 1 9 z" fill="#6366f1" />
                            </marker>
                        </defs>
                        <g transform="translate(1000, 1000)">
                            {connectors.map(conn => {
                                const src = conn.fromId ? cardById.get(conn.fromId) : undefined;
                                const dst = conn.toId ? cardById.get(conn.toId) : undefined;
                                if (!src || !dst) return null;
                                const sf = getEffectiveFrame(src);
                                const df = getEffectiveFrame(dst);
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
                                const pathD = horizontal
                                    ? `M ${x1} ${y1} C ${x1 + (x2 >= x1 ? dx : -dx)} ${y1}, ${x2 + (x2 >= x1 ? -dx : dx)} ${y2}, ${x2} ${y2}`
                                    : `M ${x1} ${y1} C ${x1} ${y1 + (y2 >= y1 ? dy : -dy)}, ${x2} ${y2 + (y2 >= y1 ? -dy : dy)}, ${x2} ${y2}`;
                                return (
                                    <path
                                        key={conn.id}
                                        d={pathD}
                                        fill="none"
                                        stroke={conn.stroke || "#6366f1"}
                                        strokeWidth={2.2}
                                        strokeLinecap="round"
                                        markerEnd="url(#board-arrow)"
                                    />
                                );
                            })}
                        </g>
                    </svg>

                    {/* CRDT Cards (Sticky Notes & Mindmap Nodes) */}
                    {cards.map(card => {
                        const f = getEffectiveFrame(card);
                        const isSelected = selectedId === card.id;
                        const isConnectSrc = connectSourceId === card.id;
                        const isEditing = editingId === card.id;
                        const mindmap = isMindmapObject(card);
                        const palette = mindmap ? MINDMAP_PALETTE : STICKY_PALETTE;
                        return (
                            <div
                                key={card.id}
                                className={`board-card ${mindmap ? "is-mindmap" : "is-sticky"} ${isSelected ? "is-selected" : ""} ${isConnectSrc ? "is-connect-src" : ""}`}
                                style={{
                                    left: f.x,
                                    top: f.y,
                                    width: f.width,
                                    height: f.height,
                                    background: card.fill || "#fef08a",
                                    borderColor: isSelected ? "#4f46e5" : card.stroke || "#cbd5e1",
                                    borderRadius: mindmap ? 24 : 12,
                                    zIndex: isSelected ? 50 : Math.max(2, card.frame.z),
                                }}
                                onPointerDown={e => {
                                    e.stopPropagation();
                                    if (isEditing) return;
                                    handleCardClick(card);
                                    if (connectMode) return;
                                    dragRef.current = {
                                        mode: "move",
                                        objId: card.id,
                                        objPath: card.path,
                                        startClientX: e.clientX,
                                        startClientY: e.clientY,
                                        origPanX: pan.x,
                                        origPanY: pan.y,
                                        origFrame: {...card.frame},
                                        moved: false,
                                    };
                                }}
                                onDoubleClick={e => {
                                    e.stopPropagation();
                                    setSelectedId(card.id);
                                    setEditingId(card.id);
                                    setEditDraft(card.label ?? "");
                                }}
                            >
                                {/* Compact Contextual Mini-Bar above selected card */}
                                {isSelected && !isEditing && (
                                    <div
                                        className="board-card-minibar no-print"
                                        onPointerDown={e => e.stopPropagation()}
                                    >
                                        {palette.map(sw => (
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
                                        <span className="board-minibar-sep" />
                                        <button
                                            type="button"
                                            className="board-minibar-btn"
                                            title="하위 노드 분기"
                                            onClick={() => addMindmapNode(card)}
                                        >
                                            <GitFork size={12} />
                                        </button>
                                        <button
                                            type="button"
                                            className="board-minibar-btn"
                                            title="다른 카드에 연결"
                                            onClick={() => {
                                                setConnectMode(true);
                                                setConnectSourceId(card.id);
                                            }}
                                        >
                                            <Link2 size={12} />
                                        </button>
                                        <button
                                            type="button"
                                            className="board-minibar-btn danger"
                                            title="카드 삭제"
                                            onClick={() => {
                                                const attached = connectors.filter(c => c.fromId === card.id || c.toId === card.id);
                                                const toDelete = [...attached, card].sort((a, b) => b.path[1] - a.path[1]);
                                                for (const item of toDelete) deleteSlideObject(unit, item.path);
                                                setSelectedId(null);
                                                refresh();
                                            }}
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
                                    <div className="board-card-text">{card.label || "더블클릭해 입력"}</div>
                                )}

                                {isSelected && !isEditing && (
                                    <div
                                        className="board-resize-handle"
                                        title="드래그해 크기 조절"
                                        onPointerDown={e => {
                                            e.stopPropagation();
                                            dragRef.current = {
                                                mode: "resize",
                                                objId: card.id,
                                                objPath: card.path,
                                                startClientX: e.clientX,
                                                startClientY: e.clientY,
                                                origPanX: pan.x,
                                                origPanY: pan.y,
                                                origFrame: {...card.frame},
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
            </div>
        </main>
    );
}
