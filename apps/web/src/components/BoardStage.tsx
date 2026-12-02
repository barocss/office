import {useCallback, useEffect, useMemo, useRef, useState} from "react";
import {
    AlignHorizontalJustifyStart,
    AlignVerticalJustifyStart,
    BringToFront,
    ChevronDown,
    ChevronLeft,
    ChevronRight,
    ChevronUp,
    Circle,
    Copy,
    Diamond,
    Download,
    Frame,
    GitBranch,
    GitFork,
    Hand,
    Image as ImageIcon,
    LayoutGrid,
    LayoutList,
    Link2,
    Maximize2,
    Minus,
    MousePointer2,
    Pause,
    PenTool,
    Play,
    Plus,
    Redo2,
    RotateCcw,
    Search,
    SendToBack,
    Square,
    StickyNote,
    ThumbsUp,
    Timer,
    Trash2,
    Type,
    Undo2,
    Workflow,
    X,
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
import {Button, IconButton, ToolbarDivider} from "../ui/index.tsx";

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
    {name: "징크", fill: "#fafafa", stroke: "#18181b"},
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

const TIMER_PRESETS: Array<{label: string; seconds: number}> = [
    {label: "3m", seconds: 180},
    {label: "5m", seconds: 300},
    {label: "10m", seconds: 600},
];

function formatTimerClock(totalSeconds: number): string {
    const safe = Math.max(0, Math.floor(totalSeconds));
    const mins = Math.floor(safe / 60);
    const secs = safe % 60;
    return `${String(mins).padStart(2, "0")}:${String(secs).padStart(2, "0")}`;
}

function getBoardVoteStorageKey(unitId: string): string {
    return `doc-office:board-votes:${unitId}`;
}

function loadBoardVotes(unitId: string): Record<string, number> {
    try {
        const raw = window.localStorage.getItem(getBoardVoteStorageKey(unitId));
        if (!raw) return {};
        const parsed = JSON.parse(raw) as unknown;
        if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return {};
        const out: Record<string, number> = {};
        for (const [k, v] of Object.entries(parsed as Record<string, unknown>)) {
            if (typeof v === "number" && Number.isFinite(v) && v > 0) {
                out[k] = Math.floor(v);
            }
        }
        return out;
    } catch {
        return {};
    }
}

function saveBoardVotes(unitId: string, votes: Record<string, number>): void {
    try {
        const key = getBoardVoteStorageKey(unitId);
        if (Object.keys(votes).length === 0) {
            window.localStorage.removeItem(key);
        } else {
            window.localStorage.setItem(key, JSON.stringify(votes));
        }
    } catch {
        // Ignore storage errors in restricted environments
    }
}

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

interface ParsedDiagramNode {
    key: string;
    label: string;
    shapeKind: Extract<SlideShapeKind, "rectangle" | "ellipse" | "diamond">;
    rounded?: boolean;
}

interface ParsedDiagramEdge {
    from: string;
    to: string;
    label?: string;
}

interface ParsedDiagram {
    mode: "mermaid" | "outline";
    nodes: ParsedDiagramNode[];
    edges: ParsedDiagramEdge[];
}

const MERMAID_SAMPLE = `A[사용자 요청] --> B[API 게이트웨이]
B --> C[CRDT 엔진]
B --> D[AI MCP 브릿지]
C --> E[실시간 동기화]`;

const OUTLINE_SAMPLE = `Q4 제품 아키텍처
  - 코어 CRDT 엔진
    - 문서·시트·보드 실시간 동기화
    - Worktree 충돌 감지
  - AI MCP 브릿지
    - 시맨틱 도구 호출
    - 인라인 Diff 승인`;

function parseMermaidToken(raw: string): {
    key: string;
    label?: string;
    shapeKind: Extract<SlideShapeKind, "rectangle" | "ellipse" | "diamond">;
    rounded?: boolean;
} | null {
    const token = raw.trim().replace(/;$/, "").trim();
    if (!token) return null;
    const patterns: Array<{
        re: RegExp;
        shapeKind: Extract<SlideShapeKind, "rectangle" | "ellipse" | "diamond">;
        rounded?: boolean;
    }> = [
        {re: /^([A-Za-z0-9_가-힣-]+)\s*\(\(\s*(.+?)\s*\)\)$/, shapeKind: "ellipse"},
        {re: /^([A-Za-z0-9_가-힣-]+)\s*\(\[\s*(.+?)\s*\]\)$/, shapeKind: "ellipse"},
        {re: /^([A-Za-z0-9_가-힣-]+)\s*\{\s*(.+?)\s*\}$/, shapeKind: "diamond"},
        {re: /^([A-Za-z0-9_가-힣-]+)\s*\[\s*(.+?)\s*\]$/, shapeKind: "rectangle", rounded: false},
        {re: /^([A-Za-z0-9_가-힣-]+)\s*\(\s*(.+?)\s*\)$/, shapeKind: "rectangle", rounded: true},
    ];
    for (const p of patterns) {
        const m = p.re.exec(token);
        if (m) {
            const cleanLabel = m[2].replace(/^["']|["']$/g, "").trim();
            return {key: m[1], label: cleanLabel || m[1], shapeKind: p.shapeKind, rounded: p.rounded};
        }
    }
    const bare = token.replace(/^["']|["']$/g, "").trim();
    if (!bare) return null;
    return {key: bare, shapeKind: "rectangle", rounded: false};
}

function parseDiagramText(rawInput: string): ParsedDiagram {
    const rawLines = rawInput.split(/\r?\n/);
    const nonEmpty = rawLines.filter(l => {
        const t = l.trim();
        return t.length > 0 && !t.startsWith("%%") && !t.startsWith("//");
    });
    const hasArrows = nonEmpty.some(l => /(?:-->|--->|->|-.->|==>|--\s+[^-\n]+\s+-->)/.test(l));

    if (hasArrows) {
        const nodeMap = new Map<string, ParsedDiagramNode>();
        const edges: ParsedDiagramEdge[] = [];
        const edgeSeen = new Set<string>();

        const upsertNode = (tok: ReturnType<typeof parseMermaidToken>): string | null => {
            if (!tok) return null;
            const prev = nodeMap.get(tok.key);
            if (!prev) {
                nodeMap.set(tok.key, {
                    key: tok.key,
                    label: tok.label ?? tok.key,
                    shapeKind: tok.shapeKind,
                    rounded: tok.rounded,
                });
            } else if (tok.label && prev.label === prev.key) {
                prev.label = tok.label;
                prev.shapeKind = tok.shapeKind;
                prev.rounded = tok.rounded;
            }
            return tok.key;
        };

        for (const rawLine of nonEmpty) {
            const line = rawLine.trim();
            if (/^(graph|flowchart|mindmap|subgraph|end)\b/i.test(line)) continue;

            // Split chained arrows while capturing optional edge labels (-- label --> or -->|label|)
            const arrowRe = /\s*(?:--\s*([^|\-\n>]+?)\s*-->|(?:--->|-->|-.->|==>|->)(?:\s*\|([^|\n]+)\|)?)\s*/g;
            const parts: string[] = [];
            const labels: Array<string | undefined> = [];
            let lastIdx = 0;
            let match: RegExpExecArray | null;
            while ((match = arrowRe.exec(line)) !== null) {
                parts.push(line.slice(lastIdx, match.index));
                labels.push((match[1] ?? match[2])?.trim() || undefined);
                lastIdx = match.index + match[0].length;
            }
            parts.push(line.slice(lastIdx));

            if (parts.length >= 2) {
                for (let i = 0; i < parts.length - 1; i++) {
                    const fromKey = upsertNode(parseMermaidToken(parts[i]));
                    const toKey = upsertNode(parseMermaidToken(parts[i + 1]));
                    if (fromKey && toKey && fromKey !== toKey) {
                        const sig = `${fromKey}->${toKey}:${labels[i] ?? ""}`;
                        if (!edgeSeen.has(sig)) {
                            edgeSeen.add(sig);
                            edges.push({from: fromKey, to: toKey, label: labels[i]});
                        }
                    }
                }
            } else {
                upsertNode(parseMermaidToken(line));
            }
        }

        return {mode: "mermaid", nodes: [...nodeMap.values()], edges};
    }

    // Indented bullet / outline hierarchy parser
    const nodes: ParsedDiagramNode[] = [];
    const edges: ParsedDiagramEdge[] = [];
    const stack: Array<{indent: number; key: string}> = [];

    for (const rawLine of rawLines) {
        const trimmed = rawLine.trim();
        if (!trimmed || trimmed.startsWith("%%") || trimmed.startsWith("//")) continue;
        if (/^(mindmap|graph|flowchart)\b/i.test(trimmed)) continue;

        const leading = rawLine.slice(0, rawLine.length - rawLine.trimStart().length);
        const indent = leading.replace(/\t/g, "  ").length;
        const label = trimmed.replace(/^(?:[-*•+]|\d+[.)])\s+/, "").trim();
        if (!label) continue;

        const key = `node_${nodes.length + 1}`;
        while (stack.length > 0 && stack[stack.length - 1].indent >= indent) {
            stack.pop();
        }
        const isRoot = stack.length === 0;
        nodes.push({
            key,
            label,
            shapeKind: "rectangle",
            rounded: !isRoot,
        });
        if (stack.length > 0) {
            edges.push({from: stack[stack.length - 1].key, to: key});
        }
        stack.push({indent, key});
    }

    return {mode: "outline", nodes, edges};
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

    // Frame Presentation Tour Mode & Mermaid-to-Diagram Modal state
    const [tourOpen, setTourOpen] = useState(false);
    const [tourIndex, setTourIndex] = useState(0);
    const [cameraSmooth, setCameraSmooth] = useState(false);
    const [diagramModalOpen, setDiagramModalOpen] = useState(false);
    const [diagramInput, setDiagramInput] = useState(MERMAID_SAMPLE);

    // Boards Pro v2: Workshop Countdown Timer, Dot Voting & Canvas Search
    const [timerOpen, setTimerOpen] = useState(false);
    const [timerPresetSec, setTimerPresetSec] = useState(300);
    const [timerRemainingSec, setTimerRemainingSec] = useState(300);
    const [timerRunning, setTimerRunning] = useState(false);
    const [timerFinished, setTimerFinished] = useState(false);

    const [votingMode, setVotingMode] = useState(false);
    const [votesById, setVotesById] = useState<Record<string, number>>(() => loadBoardVotes(unit.id));

    const [searchOpen, setSearchOpen] = useState(false);
    const [searchQuery, setSearchQuery] = useState("");
    const [searchMatchIdx, setSearchMatchIdx] = useState(0);
    const searchInputRef = useRef<HTMLInputElement | null>(null);
    const cameraSmoothTimeoutRef = useRef<number | null>(null);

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
    const sortedFrames = useMemo(
        () =>
            [...frames].sort((a, b) => {
                if (Math.abs(a.frame.y - b.frame.y) > 120) return a.frame.y - b.frame.y;
                return a.frame.x - b.frame.x;
            }),
        [frames],
    );
    const parsedDiagramPreview = useMemo(() => parseDiagramText(diagramInput), [diagramInput]);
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

    const enableCameraSmoothTemporarily = useCallback((durationMs = 460) => {
        setCameraSmooth(true);
        if (cameraSmoothTimeoutRef.current !== null) {
            window.clearTimeout(cameraSmoothTimeoutRef.current);
        }
        cameraSmoothTimeoutRef.current = window.setTimeout(() => {
            setCameraSmooth(false);
            cameraSmoothTimeoutRef.current = null;
        }, durationMs);
    }, []);

    useEffect(() => {
        return () => {
            if (cameraSmoothTimeoutRef.current !== null) {
                window.clearTimeout(cameraSmoothTimeoutRef.current);
            }
        };
    }, []);

    // Reload persisted votes & reset search when switching board units
    useEffect(() => {
        setVotesById(loadBoardVotes(unit.id));
        setSearchOpen(false);
        setSearchQuery("");
        setSearchMatchIdx(0);
    }, [unit.id]);

    // Workshop Countdown Timer ticker
    useEffect(() => {
        if (!timerRunning) return;
        const intervalId = window.setInterval(() => {
            setTimerRemainingSec(prev => {
                if (prev <= 1) {
                    setTimerRunning(false);
                    setTimerFinished(true);
                    return 0;
                }
                return prev - 1;
            });
        }, 1000);
        return () => window.clearInterval(intervalId);
    }, [timerRunning]);

    const handleSelectTimerPreset = useCallback((seconds: number) => {
        setTimerRunning(false);
        setTimerFinished(false);
        setTimerPresetSec(seconds);
        setTimerRemainingSec(seconds);
    }, []);

    const handleToggleTimerRun = useCallback(() => {
        setTimerFinished(false);
        if (timerRunning) {
            setTimerRunning(false);
            return;
        }
        setTimerRemainingSec(prev => (prev <= 0 ? timerPresetSec : prev));
        setTimerRunning(true);
    }, [timerRunning, timerPresetSec]);

    const handleResetTimer = useCallback(() => {
        setTimerRunning(false);
        setTimerFinished(false);
        setTimerRemainingSec(timerPresetSec);
    }, [timerPresetSec]);

    // Sticky Note Dot Voting helpers (persisted in localStorage per unit.id)
    const updateVotes = useCallback(
        (updater: (prev: Record<string, number>) => Record<string, number>) => {
            setVotesById(prev => {
                const next = updater(prev);
                saveBoardVotes(unit.id, next);
                return next;
            });
        },
        [unit.id],
    );

    const incrementVote = useCallback(
        (nodeId: string) => {
            updateVotes(prev => ({...prev, [nodeId]: (prev[nodeId] ?? 0) + 1}));
        },
        [updateVotes],
    );

    const decrementVote = useCallback(
        (nodeId: string) => {
            updateVotes(prev => {
                const cur = prev[nodeId] ?? 0;
                if (cur <= 1) {
                    const next = {...prev};
                    delete next[nodeId];
                    return next;
                }
                return {...prev, [nodeId]: cur - 1};
            });
        },
        [updateVotes],
    );

    const resetVotes = useCallback(() => {
        updateVotes(() => ({}));
    }, [updateVotes]);

    const {totalVotes, maxVotes} = useMemo(() => {
        let total = 0;
        let max = 0;
        for (const card of cards) {
            const count = votesById[card.id] ?? 0;
            if (count > 0) {
                total += count;
                if (count > max) max = count;
            }
        }
        return {totalVotes: total, maxVotes: max};
    }, [cards, votesById]);

    const focusCameraOnFrame = useCallback((frameObj: SlideObjectView) => {
        const rect = viewportRef.current?.getBoundingClientRect();
        if (!rect) return;
        const f = frameObj.frame;
        const availW = Math.max(240, rect.width - 152);
        const availH = Math.max(200, rect.height - 172);
        const nextZoom = Math.min(
            1.85,
            Math.max(0.35, Math.min(availW / Math.max(120, f.width), availH / Math.max(100, f.height))),
        );
        const roundedZoom = Math.round(nextZoom * 100) / 100;
        const nextPanX = Math.round((rect.width - f.width * roundedZoom) / 2 - f.x * roundedZoom);
        const nextPanY = Math.round((rect.height - 44 - f.height * roundedZoom) / 2 - f.y * roundedZoom);
        setCameraSmooth(true);
        setZoom(roundedZoom);
        setPan({x: nextPanX, y: nextPanY});
    }, []);

    const focusCameraOnObject = useCallback(
        (obj: SlideObjectView) => {
            const rect = viewportRef.current?.getBoundingClientRect();
            if (!rect) return;
            if (isFrameObject(obj)) {
                focusCameraOnFrame(obj);
                enableCameraSmoothTemporarily(460);
                return;
            }
            const f = obj.frame;
            const nextZoom = Math.round(Math.max(0.85, Math.min(1.25, zoom)) * 100) / 100;
            const cx = f.x + f.width / 2;
            const cy = f.y + f.height / 2;
            const nextPanX = Math.round(rect.width / 2 - cx * nextZoom);
            const nextPanY = Math.round(rect.height / 2 - cy * nextZoom);
            enableCameraSmoothTemporarily(460);
            setZoom(nextZoom);
            setPan({x: nextPanX, y: nextPanY});
        },
        [focusCameraOnFrame, zoom, enableCameraSmoothTemporarily],
    );

    const fitToFreshSlideContent = useCallback(() => {
        const rect = viewportRef.current?.getBoundingClientRect();
        const latestSlide = extractSlideDeck(unit)[0];
        if (!rect || !latestSlide) return;
        const allItems = latestSlide.objects.filter(o => !isConnectorObject(o) && !o.hidden);
        if (allItems.length === 0) {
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
            Math.max(0.35, Math.min((rect.width - pad * 2) / contentW, (rect.height - pad * 2) / contentH)),
        );
        const roundedZoom = Math.round(nextZoom * 100) / 100;
        const nextPanX = Math.round((rect.width - contentW * roundedZoom) / 2 - minX * roundedZoom);
        const nextPanY = Math.round((rect.height - contentH * roundedZoom) / 2 - minY * roundedZoom + 14);
        enableCameraSmoothTemporarily(460);
        setZoom(roundedZoom);
        setPan({x: nextPanX, y: nextPanY});
    }, [unit, enableCameraSmoothTemporarily]);

    // Canvas Search (⌘F / 검색)
    const searchableObjects = useMemo(
        () =>
            [...frames, ...cards].sort((a, b) => {
                if (Math.abs(a.frame.y - b.frame.y) > 40) return a.frame.y - b.frame.y;
                return a.frame.x - b.frame.x;
            }),
        [frames, cards],
    );

    const searchMatches = useMemo(() => {
        const q = searchQuery.trim().toLowerCase();
        if (!q) return [];
        return searchableObjects.filter(obj => (obj.label ?? "").toLowerCase().includes(q));
    }, [searchableObjects, searchQuery]);

    const activeSearchMatch =
        searchOpen && searchMatches.length > 0
            ? searchMatches[Math.min(searchMatchIdx, searchMatches.length - 1)]
            : null;

    const searchMatchIdSet = useMemo(
        () => (searchOpen && searchQuery.trim() ? new Set(searchMatches.map(m => m.id)) : new Set<string>()),
        [searchOpen, searchQuery, searchMatches],
    );

    const openCanvasSearch = useCallback(() => {
        setShapeMenuOpen(false);
        setContextMenu(null);
        setSearchOpen(true);
        window.setTimeout(() => {
            searchInputRef.current?.focus();
            searchInputRef.current?.select();
        }, 10);
    }, []);

    const closeCanvasSearch = useCallback(() => {
        setSearchOpen(false);
    }, []);

    const focusSearchMatchAt = useCallback(
        (idx: number, matches: SlideObjectView[]) => {
            if (matches.length === 0) return;
            const wrapped = ((idx % matches.length) + matches.length) % matches.length;
            setSearchMatchIdx(wrapped);
            const target = matches[wrapped];
            setSelectedIds([target.id]);
            setSelectedConnectorId(null);
            focusCameraOnObject(target);
        },
        [focusCameraOnObject],
    );

    const handleSearchQueryChange = useCallback(
        (nextQuery: string) => {
            setSearchQuery(nextQuery);
            const q = nextQuery.trim().toLowerCase();
            if (!q) {
                setSearchMatchIdx(0);
                return;
            }
            const matches = searchableObjects.filter(obj => (obj.label ?? "").toLowerCase().includes(q));
            if (matches.length > 0) {
                setSearchMatchIdx(0);
                setSelectedIds([matches[0].id]);
                setSelectedConnectorId(null);
                focusCameraOnObject(matches[0]);
            } else {
                setSearchMatchIdx(0);
            }
        },
        [searchableObjects, focusCameraOnObject],
    );

    // Sticky Auto-Cluster (group sticky/card nodes by fill color into labeled 2-column Section Frames)
    const handleAutoCluster = useCallback(() => {
        const slide = extractSlideDeck(unit)[0];
        if (!slide) return;
        const clusterCards = slide.objects.filter(
            o => !isConnectorObject(o) && !isFrameObject(o) && !isFreehandObject(o) && !o.hidden,
        );
        if (clusterCards.length === 0) return;

        const groupsMap = new Map<string, {colorKey: string; items: SlideObjectView[]}>();
        for (const card of clusterCards) {
            const colorKey = (card.fill || "#fef08a").trim().toLowerCase();
            const existing = groupsMap.get(colorKey);
            if (existing) {
                existing.items.push(card);
            } else {
                groupsMap.set(colorKey, {colorKey, items: [card]});
            }
        }

        const paletteOrder = new Map(STICKY_PALETTE.map((sw, idx) => [sw.fill.toLowerCase(), idx]));
        const groups = [...groupsMap.values()].sort((a, b) => {
            if (b.items.length !== a.items.length) return b.items.length - a.items.length;
            const pa = paletteOrder.get(a.colorKey) ?? 999;
            const pb = paletteOrder.get(b.colorKey) ?? 999;
            if (pa !== pb) return pa - pb;
            return a.colorKey.localeCompare(b.colorKey);
        });

        for (const group of groups) {
            group.items.sort((a, b) => {
                if (Math.abs(a.frame.y - b.frame.y) > 40) return a.frame.y - b.frame.y;
                return a.frame.x - b.frame.x;
            });
        }

        const framePadX = 24;
        const framePadTop = 52;
        const framePadBottom = 24;
        const gapX = 20;
        const gapY = 20;
        const clusterGapX = 48;
        const clusterGapY = 48;
        const maxClustersPerRow = 3;

        const layouts = groups.map(group => {
            const cols = Math.min(2, group.items.length);
            const rows = Math.ceil(group.items.length / cols);
            const colWidths = Array.from({length: cols}, () => 180);
            const rowHeights = Array.from({length: rows}, () => 100);

            group.items.forEach((item, idx) => {
                const col = idx % cols;
                const row = Math.floor(idx / cols);
                colWidths[col] = Math.max(colWidths[col], item.frame.width);
                rowHeights[row] = Math.max(rowHeights[row], item.frame.height);
            });

            const frameWidth =
                framePadX * 2 + colWidths.reduce((s, w) => s + w, 0) + gapX * Math.max(0, cols - 1);
            const frameHeight =
                framePadTop + framePadBottom + rowHeights.reduce((s, h) => s + h, 0) + gapY * Math.max(0, rows - 1);

            return {group, cols, colWidths, rowHeights, frameWidth, frameHeight, frameX: 0, frameY: 0};
        });

        let cursorX = 80;
        let cursorY = 80;
        let rowMaxH = 0;

        layouts.forEach((lay, idx) => {
            if (idx > 0 && idx % maxClustersPerRow === 0) {
                cursorX = 80;
                cursorY += rowMaxH + clusterGapY;
                rowMaxH = 0;
            }
            lay.frameX = cursorX;
            lay.frameY = cursorY;
            cursorX += lay.frameWidth + clusterGapX;
            rowMaxH = Math.max(rowMaxH, lay.frameHeight);
        });

        // 1. Reposition all sticky/card nodes inside their neat 2-column grid
        for (const lay of layouts) {
            lay.group.items.forEach((item, idx) => {
                const col = idx % lay.cols;
                const row = Math.floor(idx / lay.cols);
                let xOffset = framePadX;
                for (let c = 0; c < col; c++) xOffset += lay.colWidths[c] + gapX;
                let yOffset = framePadTop;
                for (let r = 0; r < row; r++) yOffset += lay.rowHeights[r] + gapY;
                updateObjectFrame(unit, item.path, {
                    x: Math.round(lay.frameX + xOffset),
                    y: Math.round(lay.frameY + yOffset),
                });
            });
        }

        // 2. Create or update clean labeled Section Frames per color group
        const freshSlide = extractSlideDeck(unit)[0];
        if (freshSlide) {
            const existingClusterFrames = freshSlide.objects.filter(
                o => isFrameObject(o) && !o.hidden && /^Cluster\s+\d+/i.test((o.label ?? "").trim()),
            );

            layouts.forEach((lay, idx) => {
                const label = `Cluster ${idx + 1} (${lay.group.items.length})`;
                const existing = existingClusterFrames[idx];
                if (existing) {
                    updateObjectFrame(unit, existing.path, {
                        x: Math.round(lay.frameX),
                        y: Math.round(lay.frameY),
                        width: Math.round(lay.frameWidth),
                        height: Math.round(lay.frameHeight),
                        z: 0,
                    });
                    updateShapeStyle(unit, existing.path, {
                        label,
                        fill: "#fafafa",
                        stroke: "#d4d4d8",
                    });
                } else {
                    addShape(unit, freshSlide.rootIndex, {
                        kind: "frame",
                        label,
                        fill: "#fafafa",
                        stroke: "#d4d4d8",
                        strokeWidth: 1.5,
                        dashed: true,
                        radius: 14,
                        shadow: false,
                        frame: {
                            x: Math.round(lay.frameX),
                            y: Math.round(lay.frameY),
                            width: Math.round(lay.frameWidth),
                            height: Math.round(lay.frameHeight),
                            z: 0,
                        },
                    });
                }
            });

            if (existingClusterFrames.length > layouts.length) {
                const surplus = existingClusterFrames
                    .slice(layouts.length)
                    .sort((a, b) => b.path[1] - a.path[1]);
                for (const fr of surplus) {
                    deleteSlideObject(unit, fr.path);
                }
            }
        }

        const finalSlide = extractSlideDeck(unit)[0];
        if (finalSlide) syncSlideConnectors(unit, finalSlide);
        setSelectedIds([]);
        setSelectedConnectorId(null);
        refresh();
        fitToFreshSlideContent();
    }, [unit, refresh, fitToFreshSlideContent]);

    const tourTotal = Math.max(1, sortedFrames.length);
    const activeTourFrame = tourOpen && sortedFrames.length > 0 ? sortedFrames[Math.min(tourIndex, sortedFrames.length - 1)] : null;

    const goToTourStep = useCallback(
        (nextIdx: number) => {
            if (sortedFrames.length === 0) {
                setTourIndex(0);
                setCameraSmooth(true);
                fitToContent();
                return;
            }
            const clamped = Math.max(0, Math.min(sortedFrames.length - 1, nextIdx));
            setTourIndex(clamped);
            focusCameraOnFrame(sortedFrames[clamped]);
        },
        [sortedFrames, focusCameraOnFrame, fitToContent],
    );

    const startPresentationTour = useCallback(() => {
        setSelectedIds([]);
        setSelectedConnectorId(null);
        setEditingId(null);
        setContextMenu(null);
        setShapeMenuOpen(false);
        setDiagramModalOpen(false);
        setSearchOpen(false);
        setTool("select");
        setTourOpen(true);
        setTourIndex(0);
        setCameraSmooth(true);
        if (sortedFrames.length > 0) {
            focusCameraOnFrame(sortedFrames[0]);
        } else {
            fitToContent();
        }
    }, [sortedFrames, focusCameraOnFrame, fitToContent]);

    const exitPresentationTour = useCallback(() => {
        setTourOpen(false);
        window.setTimeout(() => setCameraSmooth(false), 450);
    }, []);

    const handleGenerateDiagramFromText = useCallback(() => {
        if (!boardSlide) return;
        const parsed = parseDiagramText(diagramInput);
        if (parsed.nodes.length === 0) return;

        const incomingCount = new Map<string, number>();
        for (const e of parsed.edges) {
            incomingCount.set(e.to, (incomingCount.get(e.to) ?? 0) + 1);
        }

        const createdIdByKey = new Map<string, string>();
        const createdIds: string[] = [];
        const baseZ = objects.length + 8;

        parsed.nodes.forEach((node, idx) => {
            const isRoot = (incomingCount.get(node.key) ?? 0) === 0;
            const width = node.shapeKind === "diamond" ? 190 : node.shapeKind === "ellipse" ? 196 : 216;
            const height = node.shapeKind === "diamond" ? 116 : node.shapeKind === "ellipse" ? 84 : 74;
            const fill = isRoot ? "#fafafa" : "#ffffff";
            const stroke = isRoot ? "#09090b" : node.shapeKind === "diamond" ? "#52525b" : "#18181b";
            const radius = node.shapeKind === "ellipse" ? 60 : node.shapeKind === "diamond" ? 4 : node.rounded ? 24 : 10;

            const path = addShape(unit, boardSlide.rootIndex, {
                kind: node.shapeKind,
                label: node.label,
                fill,
                stroke,
                strokeWidth: isRoot ? 2.2 : 1.6,
                radius,
                shadow: true,
                frame: {
                    x: 100 + (idx % 4) * 260,
                    y: 100 + Math.floor(idx / 4) * 140,
                    width,
                    height,
                    z: baseZ + idx,
                },
            });
            const id = path.join(".");
            createdIdByKey.set(node.key, id);
            createdIds.push(id);
        });

        const latestSlide = extractSlideDeck(unit)[0];
        if (latestSlide) {
            const objById = new Map(latestSlide.objects.map(o => [o.id, o]));
            for (const edge of parsed.edges) {
                const srcId = createdIdByKey.get(edge.from);
                const dstId = createdIdByKey.get(edge.to);
                const srcObj = srcId ? objById.get(srcId) : undefined;
                const dstObj = dstId ? objById.get(dstId) : undefined;
                if (srcObj && dstObj) {
                    const connPath = connectSlideObjects(unit, boardSlide.rootIndex, srcObj, dstObj, "#52525b");
                    if (edge.label) {
                        updateShapeStyle(unit, connPath, {label: edge.label, connectorStyle: "curved"});
                    }
                }
            }
        }

        const facade = new BoardFacade(unit);
        facade.autoLayout();
        setDiagramModalOpen(false);
        setSelectedIds(createdIds);
        setSelectedConnectorId(null);
        setTool("select");
        refresh();
        setCameraSmooth(true);
        window.setTimeout(() => {
            fitToContent();
            window.setTimeout(() => setCameraSmooth(false), 450);
        }, 40);
    }, [boardSlide, diagramInput, objects.length, unit, refresh, fitToContent]);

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
                setCameraSmooth(false);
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
                ctx.fillStyle = "#fafafa";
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

    // Spacebar temporary pan + keyboard shortcuts (incl. Presentation Tour navigation)
    useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
            if (diagramModalOpen) {
                if (e.key === "Escape") {
                    e.preventDefault();
                    setDiagramModalOpen(false);
                }
                return;
            }
            if (tourOpen) {
                if (e.key === "Escape") {
                    e.preventDefault();
                    exitPresentationTour();
                } else if (e.key === "ArrowRight" || e.key === "PageDown" || e.code === "Space") {
                    e.preventDefault();
                    goToTourStep(tourIndex + 1);
                } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
                    e.preventDefault();
                    goToTourStep(tourIndex - 1);
                }
                return;
            }
            if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "f") {
                e.preventDefault();
                openCanvasSearch();
                return;
            }
            if (editingId || connectorLabelDraft !== null) return;
            const tag = (e.target as HTMLElement | null)?.tagName;
            if (tag === "INPUT" || tag === "TEXTAREA") return;

            if (e.code === "Space" && !e.repeat) {
                e.preventDefault();
                setSpacePressed(true);
                return;
            }
            if (e.key === "Escape") {
                if (searchOpen) {
                    closeCanvasSearch();
                    return;
                }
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
        diagramModalOpen,
        tourOpen,
        tourIndex,
        exitPresentationTour,
        goToTourStep,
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
        searchOpen,
        openCanvasSearch,
        closeCanvasSearch,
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
                    connectSlideObjects(unit, boardSlide.rootIndex, srcObj, obj, "#18181b");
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
        setCameraSmooth(false);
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
        <main
            className="board-stage"
            style={{background: "var(--ds-bg-canvas)"}}
            onClick={() => setContextMenu(null)}
        >
            <style>{`
                @keyframes boardTimerPulse {
                    0%, 100% { box-shadow: 0 0 0 0 rgba(9, 9, 11, 0.24), 0 8px 24px rgba(9, 9, 11, 0.08); border-color: #09090b; }
                    50% { box-shadow: 0 0 0 6px rgba(9, 9, 11, 0.06), 0 8px 24px rgba(9, 9, 11, 0.14); border-color: #52525b; }
                }
            `}</style>
            {/* Floating FigJam / Miro Pro Top Toolbar (hidden during Frame Presentation Tour) */}
            {!tourOpen && (
            <div
                className="board-floating-bar no-print"
                role="toolbar"
                aria-label="화이트보드 도구"
                style={{
                    background: "var(--ds-bg-surface)",
                    border: "1px solid var(--ds-border)",
                    borderRadius: "var(--ds-radius-lg)",
                    boxShadow: "var(--ds-shadow-popover)",
                }}
            >
                <IconButton
                    size="sm"
                    active={effectiveTool === "select"}
                    onClick={() => {
                        setTool("select");
                        setConnectSourceId(null);
                    }}
                    title="선택 / 마키 다중 선택 (V)"
                    aria-label="선택"
                >
                    <MousePointer2 size={14} />
                </IconButton>
                <IconButton
                    size="sm"
                    active={effectiveTool === "pan"}
                    onClick={() => {
                        setTool("pan");
                        setConnectSourceId(null);
                    }}
                    title="캔버스 이동 (H 또는 Space+드래그)"
                    aria-label="캔버스 이동"
                >
                    <Hand size={14} />
                </IconButton>
                <ToolbarDivider />
                <Button
                    variant="primary"
                    size="sm"
                    icon={<StickyNote size={13} />}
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
                    스티커
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    icon={<Workflow size={13} />}
                    onClick={() => addMindmapNode(null)}
                    title="독립 마인드맵 노드 추가"
                >
                    마인드맵
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    icon={<GitFork size={13} />}
                    disabled={!primaryObj || isFrameObject(primaryObj) || isFreehandObject(primaryObj)}
                    onClick={() => primaryObj && addMindmapNode(primaryObj)}
                    title="선택한 노드에서 하위 분기 (Tab)"
                >
                    하위 분기
                </Button>

                {/* Shapes Popover Trigger */}
                <div className="ds-menu-wrap">
                    <Button
                        variant="ghost"
                        size="sm"
                        active={shapeMenuOpen}
                        icon={<Square size={13} />}
                        onClick={e => {
                            e.stopPropagation();
                            setShapeMenuOpen(o => !o);
                        }}
                        title="기본 도형 추가 (사각형 · 원형 · 마름모)"
                    >
                        도형
                    </Button>
                    {shapeMenuOpen && (
                        <div
                            className="ds-popover"
                            role="menu"
                            style={{left: 0, minWidth: 148}}
                            onClick={e => e.stopPropagation()}
                        >
                            <button type="button" role="menuitem" className="ds-menu-item" onClick={() => addBasicShapeAt("rectangle")}>
                                <span className="ds-menu-item-left"><Square size={13} /><span>사각형</span></span>
                            </button>
                            <button type="button" role="menuitem" className="ds-menu-item" onClick={() => addBasicShapeAt("ellipse")}>
                                <span className="ds-menu-item-left"><Circle size={13} /><span>원형</span></span>
                            </button>
                            <button type="button" role="menuitem" className="ds-menu-item" onClick={() => addBasicShapeAt("diamond")}>
                                <span className="ds-menu-item-left"><Diamond size={13} /><span>마름모</span></span>
                            </button>
                        </div>
                    )}
                </div>

                <Button
                    variant="ghost"
                    size="sm"
                    icon={<Type size={13} />}
                    onClick={() => addBasicShapeAt("text")}
                    title="텍스트 라벨 추가 (T)"
                >
                    텍스트
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    icon={<Frame size={13} />}
                    onClick={() => addSectionFrameAt()}
                    title="섹션 프레임 추가 — 내부 카드를 함께 그룹 이동 (F)"
                >
                    프레임
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    active={effectiveTool === "pen"}
                    icon={<PenTool size={13} />}
                    onClick={() => {
                        setTool(t => (t === "pen" ? "select" : "pen"));
                        setConnectSourceId(null);
                    }}
                    title="자유 펜 드로잉 (P)"
                >
                    펜
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    active={effectiveTool === "connect"}
                    icon={<Link2 size={13} />}
                    onClick={() => {
                        setTool(t => {
                            const next = t === "connect" ? "select" : "connect";
                            setConnectSourceId(next === "connect" && primaryObj ? primaryObj.id : null);
                            return next;
                        });
                    }}
                    title="두 카드를 자석 연결선으로 연결 (C)"
                >
                    {effectiveTool === "connect" ? (connectSourceId ? "대상 클릭" : "시작 클릭") : "연결선"}
                </Button>
                <ToolbarDivider />
                <Button
                    variant="ghost"
                    size="sm"
                    icon={<LayoutList size={13} />}
                    onClick={handleAutoLayout}
                    title="마인드맵 트리를 좌→우 깔끔하게 자동 정렬"
                >
                    자동 정렬
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    icon={<LayoutGrid size={13} />}
                    disabled={cards.length === 0}
                    onClick={handleAutoCluster}
                    title="스티커·카드 노드를 색상별 섹션 프레임으로 자동 클러스터링"
                >
                    자동 클러스터
                </Button>
                <Button
                    variant={votingMode ? "primary" : "ghost"}
                    size="sm"
                    icon={<ThumbsUp size={13} />}
                    onClick={() => setVotingMode(v => !v)}
                    title="스티커 메모 도트 투표 모드 켜기/끄기"
                >
                    <span>투표 모드</span>
                    {totalVotes > 0 && (
                        <span
                            style={{
                                fontVariantNumeric: "tabular-nums",
                                fontSize: 10.5,
                                fontWeight: 700,
                                padding: "0 5px",
                                borderRadius: 999,
                                background: votingMode ? "#ffffff" : "#f4f4f5",
                                color: "#18181b",
                                border: votingMode ? "none" : "1px solid var(--ds-border)",
                            }}
                        >
                            {totalVotes}
                        </span>
                    )}
                </Button>
                {totalVotes > 0 && (
                    <Button
                        variant="ghost"
                        size="sm"
                        icon={<RotateCcw size={12} />}
                        onClick={resetVotes}
                        title="현재 보드의 모든 투표 수 초기화"
                    >
                        투표 초기화
                    </Button>
                )}
                <Button
                    variant={timerFinished || timerOpen ? "primary" : "ghost"}
                    size="sm"
                    active={timerRunning && !timerOpen && !timerFinished}
                    icon={<Timer size={13} />}
                    onClick={() => setTimerOpen(o => !o)}
                    title="워크숍 카운트다운 타이머 열기/닫기"
                >
                    <span style={{fontVariantNumeric: "tabular-nums"}}>
                        {timerRunning || timerFinished ? formatTimerClock(timerRemainingSec) : "타이머"}
                    </span>
                </Button>
                <Button
                    variant={searchOpen ? "primary" : "ghost"}
                    size="sm"
                    icon={<Search size={13} />}
                    onClick={() => (searchOpen ? closeCanvasSearch() : openCanvasSearch())}
                    title="캔버스 노드·프레임 검색 (⌘F)"
                >
                    검색
                </Button>
                <ToolbarDivider />
                <Button
                    variant="ghost"
                    size="sm"
                    active={diagramModalOpen}
                    icon={<GitBranch size={13} />}
                    onClick={() => {
                        setShapeMenuOpen(false);
                        setContextMenu(null);
                        setDiagramModalOpen(true);
                    }}
                    title="Mermaid 플로우차트 또는 들여쓰기 텍스트로 다이어그램 자동 생성"
                >
                    Mermaid / 텍스트
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    icon={<Play size={13} />}
                    onClick={startPresentationTour}
                    title="섹션 프레임 순서대로 발표 투어 모드 시작"
                >
                    발표 투어
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    icon={<Download size={13} />}
                    onClick={handleExportBoardSvg}
                    title="화이트보드를 SVG 벡터 이미지로 저장"
                >
                    SVG
                </Button>
                <Button
                    variant="ghost"
                    size="sm"
                    icon={<ImageIcon size={13} />}
                    onClick={handleExportBoardPng}
                    title="화이트보드를 고해상도 2x PNG 이미지로 저장"
                >
                    PNG
                </Button>
                <ToolbarDivider />
                <IconButton
                    size="sm"
                    onClick={() => {
                        unit.undo();
                        refresh();
                    }}
                    title="실행 취소 (⌘Z)"
                    aria-label="실행 취소"
                >
                    <Undo2 size={14} />
                </IconButton>
                <IconButton
                    size="sm"
                    onClick={() => {
                        unit.redo();
                        refresh();
                    }}
                    title="다시 실행 (⌘⇧Z)"
                    aria-label="다시 실행"
                >
                    <Redo2 size={14} />
                </IconButton>
                <ToolbarDivider />
                <IconButton
                    size="sm"
                    onClick={() => setZoom(z => Math.max(0.35, Math.round((z - 0.1) * 100) / 100))}
                    title="축소"
                    aria-label="축소"
                >
                    <Minus size={13} />
                </IconButton>
                <Button
                    variant="ghost"
                    size="xs"
                    onClick={fitToContent}
                    title="전체 보드 화면에 맞추기"
                    style={{minWidth: 44, fontVariantNumeric: "tabular-nums"}}
                >
                    {Math.round(zoom * 100)}%
                </Button>
                <IconButton
                    size="sm"
                    onClick={() => setZoom(z => Math.min(2.2, Math.round((z + 0.1) * 100) / 100))}
                    title="확대"
                    aria-label="확대"
                >
                    <Plus size={13} />
                </IconButton>
                <IconButton
                    size="sm"
                    onClick={fitToContent}
                    title="전체 맞춤"
                    aria-label="전체 맞춤"
                >
                    <Maximize2 size={13} />
                </IconButton>
            </div>
            )}

            {/* Pen Options Sub-bar when Pen mode active */}
            {!tourOpen && effectiveTool === "pen" && (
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
                        transition: cameraSmooth ? "transform 420ms cubic-bezier(0.22, 1, 0.36, 1)" : undefined,
                    }}
                >
                    {/* Section Frames (Group Containers behind cards) */}
                    {frames.map(fr => {
                        const f = getEffectiveFrame(fr);
                        const isSelected = selectedSet.has(fr.id);
                        const isTourFocus = Boolean(activeTourFrame && activeTourFrame.id === fr.id);
                        const isActiveSearch = Boolean(activeSearchMatch && activeSearchMatch.id === fr.id);
                        const isSearchMatch = searchMatchIdSet.has(fr.id);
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
                                    borderColor:
                                        isTourFocus || isActiveSearch
                                            ? "#09090b"
                                            : isSearchMatch
                                              ? "#52525b"
                                              : isSelected
                                                ? "var(--ds-primary)"
                                                : fr.stroke || "#a1a1aa",
                                    borderStyle: isTourFocus || isActiveSearch ? "solid" : undefined,
                                    borderWidth: isTourFocus || isActiveSearch ? 2 : undefined,
                                    boxShadow: isTourFocus
                                        ? "0 12px 36px rgba(9, 9, 11, 0.10)"
                                        : isActiveSearch
                                          ? "0 0 0 3px rgba(9, 9, 11, 0.18), 0 12px 32px rgba(9, 9, 11, 0.08)"
                                          : undefined,
                                    opacity: tourOpen && activeTourFrame && !isTourFocus ? 0.42 : 1,
                                    transition: tourOpen ? "opacity 280ms ease, border-color 280ms ease" : undefined,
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
                                <path d="M 1 1 L 9 5 L 1 9 z" fill="#52525b" />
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
                                            stroke={isSel ? "#09090b" : conn.stroke || "#52525b"}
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
                                                    stroke={isSel ? "#09090b" : conn.stroke || "#52525b"}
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
                                                stroke="#18181b"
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
                                    fill="rgba(24, 24, 27, 0.06)"
                                    stroke="#18181b"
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
                        const isActiveSearch = Boolean(activeSearchMatch && activeSearchMatch.id === card.id);
                        const isSearchMatch = searchMatchIdSet.has(card.id);
                        const mindmap = isMindmapObject(card);
                        const isTextOnly = card.shapeKind === "text";
                        const isEllipse = card.shapeKind === "ellipse";
                        const isDiamond = card.shapeKind === "diamond";
                        const palette = mindmap ? MINDMAP_PALETTE : STICKY_PALETTE;
                        const voteCount = votesById[card.id] ?? 0;
                        const isTopVoted = voteCount > 0 && voteCount === maxVotes;
                        const showVotePill = !isEditing && (votingMode || voteCount > 0);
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
                                        ? isActiveSearch
                                            ? "#09090b"
                                            : isSelected
                                              ? "var(--ds-primary)"
                                              : "transparent"
                                        : isDiamond
                                          ? "transparent"
                                          : isActiveSearch
                                            ? "#09090b"
                                            : isSelected
                                              ? "var(--ds-primary)"
                                              : card.stroke || "#e4e4e7",
                                    borderRadius: isEllipse ? "9999px" : mindmap ? 24 : 12,
                                    boxShadow: isActiveSearch
                                        ? "0 0 0 3px #09090b, 0 12px 28px rgba(9, 9, 11, 0.16)"
                                        : isSearchMatch
                                          ? "0 0 0 2px #52525b, 0 6px 18px rgba(9, 9, 11, 0.10)"
                                          : isTextOnly || isDiamond
                                            ? "none"
                                            : undefined,
                                    zIndex: isActiveSearch ? 60 : isSelected ? 50 : Math.max(4, card.frame.z),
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
                                            stroke={isSelected ? "#18181b" : card.stroke || "#d97706"}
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
                                        style={
                                            isTextOnly
                                                ? {fontSize: 15, fontWeight: 700, color: card.stroke || "#09090b"}
                                                : /^#(09090b|111113|18181b|0f172a|1e293b|27272a)$/i.test(card.fill ?? "")
                                                  ? {color: "#ffffff"}
                                                  : undefined
                                        }
                                    >
                                        {card.label || "더블클릭해 입력"}
                                    </div>
                                )}

                                {showVotePill && (
                                    <div
                                        className="no-print"
                                        style={{
                                            position: "absolute",
                                            right: isSingleSelected ? 18 : 8,
                                            bottom: 8,
                                            zIndex: 12,
                                            display: "inline-flex",
                                            alignItems: "center",
                                            borderRadius: 999,
                                            overflow: "hidden",
                                            background: isTopVoted ? "#09090b" : voteCount > 0 ? "#ffffff" : "#fafafa",
                                            color: isTopVoted ? "#ffffff" : voteCount > 0 ? "#09090b" : "#52525b",
                                            border: `1px solid ${isTopVoted ? "#09090b" : voteCount > 0 ? "#d4d4d8" : "#e4e4e7"}`,
                                            boxShadow: "0 2px 8px rgba(9, 9, 11, 0.08)",
                                            fontVariantNumeric: "tabular-nums",
                                        }}
                                        onPointerDown={e => e.stopPropagation()}
                                        onClick={e => e.stopPropagation()}
                                        onDoubleClick={e => e.stopPropagation()}
                                        onContextMenu={e => {
                                            e.preventDefault();
                                            e.stopPropagation();
                                            decrementVote(card.id);
                                        }}
                                    >
                                        <button
                                            type="button"
                                            onClick={() => incrementVote(card.id)}
                                            title={
                                                voteCount > 0
                                                    ? `투표 +1 (현재 ${voteCount}표 · 우클릭 또는 −로 감소)`
                                                    : "클릭해 +1 투표"
                                            }
                                            style={{
                                                border: "none",
                                                background: "transparent",
                                                color: "inherit",
                                                padding: "2px 7px",
                                                height: 22,
                                                display: "inline-flex",
                                                alignItems: "center",
                                                gap: 4,
                                                fontSize: 11,
                                                fontWeight: 700,
                                                cursor: "pointer",
                                                lineHeight: 1,
                                            }}
                                        >
                                            <span>{voteCount > 0 ? `▲ ${voteCount}` : "+1"}</span>
                                        </button>
                                        {voteCount > 0 && (
                                            <button
                                                type="button"
                                                aria-label="투표 감소"
                                                title="투표 −1 감소"
                                                onClick={() => decrementVote(card.id)}
                                                style={{
                                                    border: "none",
                                                    borderLeft: `1px solid ${isTopVoted ? "rgba(255, 255, 255, 0.22)" : "#e4e4e7"}`,
                                                    background: "transparent",
                                                    color: "inherit",
                                                    width: 20,
                                                    height: 22,
                                                    padding: 0,
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                    fontSize: 12,
                                                    fontWeight: 600,
                                                    cursor: "pointer",
                                                    lineHeight: 1,
                                                }}
                                            >
                                                −
                                            </button>
                                        )}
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

                {/* Floating Canvas Search Bar (⌘F) */}
                {!tourOpen && searchOpen && (
                    <div
                        className="no-print"
                        role="search"
                        aria-label="캔버스 노드 및 프레임 검색"
                        style={{
                            position: "absolute",
                            top: 64,
                            left: 18,
                            zIndex: 730,
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 6,
                            padding: "6px 8px 6px 10px",
                            background: "#ffffff",
                            border: "1px solid #e4e4e7",
                            borderRadius: 10,
                            boxShadow: "0 8px 24px rgba(9, 9, 11, 0.08)",
                            color: "#09090b",
                        }}
                        onPointerDown={e => e.stopPropagation()}
                        onClick={e => e.stopPropagation()}
                        onDoubleClick={e => e.stopPropagation()}
                        onWheel={e => e.stopPropagation()}
                    >
                        <Search size={14} color="#52525b" style={{flexShrink: 0}} />
                        <input
                            ref={searchInputRef}
                            type="text"
                            value={searchQuery}
                            onChange={e => handleSearchQueryChange(e.target.value)}
                            onKeyDown={e => {
                                if (e.key === "Escape") {
                                    e.preventDefault();
                                    closeCanvasSearch();
                                } else if (e.key === "ArrowDown" || (e.key === "Enter" && !e.shiftKey)) {
                                    e.preventDefault();
                                    focusSearchMatchAt(searchMatchIdx + 1, searchMatches);
                                } else if (e.key === "ArrowUp" || (e.key === "Enter" && e.shiftKey)) {
                                    e.preventDefault();
                                    focusSearchMatchAt(searchMatchIdx - 1, searchMatches);
                                }
                            }}
                            placeholder="노드·프레임 검색..."
                            style={{
                                width: 184,
                                height: 26,
                                border: "none",
                                outline: "none",
                                background: "transparent",
                                color: "#09090b",
                                fontSize: 12.5,
                                fontWeight: 500,
                            }}
                        />
                        <span
                            style={{
                                fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace",
                                fontVariantNumeric: "tabular-nums",
                                fontSize: 11,
                                fontWeight: 600,
                                color: searchQuery.trim() && searchMatches.length === 0 ? "#71717a" : "#09090b",
                                background: "#fafafa",
                                border: "1px solid #e4e4e7",
                                borderRadius: 5,
                                padding: "2px 6px",
                                minWidth: 38,
                                textAlign: "center",
                                whiteSpace: "nowrap",
                            }}
                        >
                            {searchQuery.trim()
                                ? `${searchMatches.length > 0 ? Math.min(searchMatchIdx, searchMatches.length - 1) + 1 : 0} / ${searchMatches.length}`
                                : "⌘F"}
                        </span>
                        <button
                            type="button"
                            disabled={searchMatches.length === 0}
                            onClick={() => focusSearchMatchAt(searchMatchIdx - 1, searchMatches)}
                            title="이전 결과 (↑ / Shift+Enter)"
                            style={{
                                width: 24,
                                height: 24,
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                borderRadius: 6,
                                border: "1px solid #e4e4e7",
                                background: "#fafafa",
                                color: searchMatches.length === 0 ? "#a1a1aa" : "#09090b",
                                cursor: searchMatches.length === 0 ? "not-allowed" : "pointer",
                                padding: 0,
                            }}
                        >
                            <ChevronUp size={13} />
                        </button>
                        <button
                            type="button"
                            disabled={searchMatches.length === 0}
                            onClick={() => focusSearchMatchAt(searchMatchIdx + 1, searchMatches)}
                            title="다음 결과 (↓ / Enter)"
                            style={{
                                width: 24,
                                height: 24,
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                borderRadius: 6,
                                border: "1px solid #e4e4e7",
                                background: "#fafafa",
                                color: searchMatches.length === 0 ? "#a1a1aa" : "#09090b",
                                cursor: searchMatches.length === 0 ? "not-allowed" : "pointer",
                                padding: 0,
                            }}
                        >
                            <ChevronDown size={13} />
                        </button>
                        <button
                            type="button"
                            onClick={closeCanvasSearch}
                            title="검색 닫기 (Esc)"
                            style={{
                                width: 24,
                                height: 24,
                                display: "inline-flex",
                                alignItems: "center",
                                justifyContent: "center",
                                borderRadius: 6,
                                border: "1px solid #e4e4e7",
                                background: "#ffffff",
                                color: "#09090b",
                                cursor: "pointer",
                                padding: 0,
                            }}
                        >
                            <X size={13} />
                        </button>
                    </div>
                )}

                {/* Floating Workshop Countdown Timer Widget */}
                {!tourOpen && timerOpen && (
                    <div
                        className="no-print"
                        role="region"
                        aria-label="워크숍 카운트다운 타이머"
                        style={{
                            position: "absolute",
                            top: 64,
                            right: 18,
                            zIndex: 720,
                            width: 224,
                            background: "#ffffff",
                            border: `1px solid ${timerFinished ? "#09090b" : "#e4e4e7"}`,
                            borderRadius: 10,
                            boxShadow: "0 8px 24px rgba(9, 9, 11, 0.08)",
                            overflow: "hidden",
                            color: "#09090b",
                            animation: timerFinished ? "boardTimerPulse 1.4s ease-in-out infinite" : undefined,
                        }}
                        onPointerDown={e => e.stopPropagation()}
                        onClick={e => e.stopPropagation()}
                        onDoubleClick={e => e.stopPropagation()}
                        onWheel={e => e.stopPropagation()}
                    >
                        <div
                            style={{
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "space-between",
                                padding: "8px 10px",
                                background: "#fafafa",
                                borderBottom: "1px solid #e4e4e7",
                            }}
                        >
                            <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                <Timer size={13} color="#09090b" />
                                <span style={{fontSize: 12, fontWeight: 600, color: "#09090b"}}>타이머</span>
                                {timerFinished && (
                                    <span
                                        style={{
                                            fontSize: 10,
                                            fontWeight: 700,
                                            padding: "1px 5px",
                                            borderRadius: 4,
                                            background: "#09090b",
                                            color: "#ffffff",
                                        }}
                                    >
                                        종료
                                    </span>
                                )}
                            </div>
                            <button
                                type="button"
                                onClick={() => setTimerOpen(false)}
                                title="타이머 닫기"
                                style={{
                                    width: 22,
                                    height: 22,
                                    display: "inline-flex",
                                    alignItems: "center",
                                    justifyContent: "center",
                                    borderRadius: 5,
                                    border: "1px solid #e4e4e7",
                                    background: "#ffffff",
                                    color: "#09090b",
                                    cursor: "pointer",
                                    padding: 0,
                                }}
                            >
                                <X size={12} />
                            </button>
                        </div>

                        <div style={{padding: 12, display: "flex", flexDirection: "column", gap: 10}}>
                            <div
                                style={{
                                    fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace",
                                    fontVariantNumeric: "tabular-nums",
                                    fontSize: 32,
                                    fontWeight: 700,
                                    letterSpacing: "-0.02em",
                                    lineHeight: 1.15,
                                    textAlign: "center",
                                    padding: "10px 0",
                                    borderRadius: 8,
                                    background: timerFinished ? "#09090b" : "#fafafa",
                                    color: timerFinished ? "#ffffff" : "#09090b",
                                    border: `1px solid ${timerFinished ? "#09090b" : "#e4e4e7"}`,
                                }}
                            >
                                {formatTimerClock(timerRemainingSec)}
                            </div>

                            <div style={{display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 6}}>
                                {TIMER_PRESETS.map(preset => {
                                    const active = timerPresetSec === preset.seconds;
                                    return (
                                        <button
                                            key={preset.label}
                                            type="button"
                                            onClick={() => handleSelectTimerPreset(preset.seconds)}
                                            style={{
                                                height: 26,
                                                borderRadius: 6,
                                                border: `1px solid ${active ? "#09090b" : "#e4e4e7"}`,
                                                background: active ? "#09090b" : "#fafafa",
                                                color: active ? "#ffffff" : "#09090b",
                                                fontSize: 11.5,
                                                fontWeight: 600,
                                                fontVariantNumeric: "tabular-nums",
                                                cursor: "pointer",
                                            }}
                                        >
                                            {preset.label}
                                        </button>
                                    );
                                })}
                            </div>

                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                <button
                                    type="button"
                                    onClick={handleToggleTimerRun}
                                    style={{
                                        flex: 1,
                                        height: 30,
                                        display: "inline-flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        gap: 5,
                                        borderRadius: 6,
                                        border: "1px solid #09090b",
                                        background: "#09090b",
                                        color: "#ffffff",
                                        fontSize: 12,
                                        fontWeight: 600,
                                        cursor: "pointer",
                                    }}
                                >
                                    {timerRunning ? <Pause size={12} /> : <Play size={12} />}
                                    <span>{timerRunning ? "일시정지" : "시작"}</span>
                                </button>
                                <button
                                    type="button"
                                    onClick={handleResetTimer}
                                    title="타이머 초기화"
                                    style={{
                                        height: 30,
                                        padding: "0 10px",
                                        display: "inline-flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        gap: 4,
                                        borderRadius: 6,
                                        border: "1px solid #e4e4e7",
                                        background: "#ffffff",
                                        color: "#09090b",
                                        fontSize: 12,
                                        fontWeight: 500,
                                        cursor: "pointer",
                                    }}
                                >
                                    <RotateCcw size={12} />
                                    <span>초기화</span>
                                </button>
                            </div>
                        </div>
                    </div>
                )}

                {/* Compact Bottom-Right Interactive Minimap */}
                {!tourOpen && minimap && (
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
                                        handleAutoCluster();
                                        setContextMenu(null);
                                    }}
                                >
                                    <LayoutGrid size={13} /> 색상별 자동 클러스터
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

                {/* Frame Presentation Tour Overlay & Floating Swiss-Minimal Bottom HUD */}
                {tourOpen && (
                    <>
                        <div
                            className="no-print"
                            style={{
                                position: "absolute",
                                top: 16,
                                left: 20,
                                zIndex: 900,
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 8,
                                padding: "6px 12px",
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                borderRadius: 8,
                                color: "#09090b",
                                fontSize: 12,
                                fontWeight: 600,
                                boxShadow: "0 4px 16px rgba(9, 9, 11, 0.06)",
                            }}
                            onPointerDown={e => e.stopPropagation()}
                        >
                            <span
                                style={{
                                    width: 7,
                                    height: 7,
                                    borderRadius: 999,
                                    background: "#09090b",
                                    display: "inline-block",
                                }}
                            />
                            <span>프레임 발표 모드</span>
                            <span style={{color: "#71717a", fontWeight: 400}}>
                                {sortedFrames.length > 0 ? "← / → 이동 · Esc 종료" : "등록된 프레임 없음 (전체 보기)"}
                            </span>
                        </div>

                        <div
                            className="no-print"
                            role="region"
                            aria-label="프레임 발표 투어 컨트롤"
                            style={{
                                position: "absolute",
                                bottom: 20,
                                left: "50%",
                                transform: "translateX(-50%)",
                                zIndex: 910,
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 10,
                                padding: "8px 12px",
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                borderRadius: 10,
                                color: "#09090b",
                                boxShadow: "0 8px 28px rgba(9, 9, 11, 0.08)",
                                maxWidth: "calc(100% - 32px)",
                            }}
                            onPointerDown={e => e.stopPropagation()}
                        >
                            <div
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 6,
                                    fontSize: 12.5,
                                    fontWeight: 600,
                                    color: "#09090b",
                                    whiteSpace: "nowrap",
                                }}
                            >
                                <span
                                    style={{
                                        fontFamily: "ui-monospace, Menlo, monospace",
                                        fontSize: 11.5,
                                        color: "#52525b",
                                        background: "#fafafa",
                                        border: "1px solid #e4e4e7",
                                        borderRadius: 5,
                                        padding: "2px 7px",
                                    }}
                                >
                                    Frame {tourIndex + 1} / {tourTotal}
                                </span>
                                <span style={{color: "#a1a1aa"}}>·</span>
                                <span
                                    style={{
                                        maxWidth: 220,
                                        overflow: "hidden",
                                        textOverflow: "ellipsis",
                                    }}
                                >
                                    {activeTourFrame?.label || (sortedFrames.length === 0 ? "전체 보드" : `섹션 ${tourIndex + 1}`)}
                                </span>
                            </div>

                            {sortedFrames.length > 1 && (
                                <div style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                    {sortedFrames.map((fr, idx) => (
                                        <button
                                            key={fr.id}
                                            type="button"
                                            title={`${idx + 1}. ${fr.label || `섹션 ${idx + 1}`}`}
                                            onClick={() => goToTourStep(idx)}
                                            style={{
                                                width: idx === tourIndex ? 16 : 6,
                                                height: 6,
                                                borderRadius: 999,
                                                border: "none",
                                                padding: 0,
                                                cursor: "pointer",
                                                background: idx === tourIndex ? "#09090b" : "#d4d4d8",
                                                transition: "width 180ms ease, background 180ms ease",
                                            }}
                                        />
                                    ))}
                                </div>
                            )}

                            <span style={{width: 1, height: 18, background: "#e4e4e7"}} />

                            <button
                                type="button"
                                disabled={tourIndex <= 0}
                                onClick={() => goToTourStep(tourIndex - 1)}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    height: 28,
                                    padding: "0 10px",
                                    fontSize: 12,
                                    fontWeight: 500,
                                    borderRadius: 6,
                                    border: "1px solid #e4e4e7",
                                    background: "#fafafa",
                                    color: tourIndex <= 0 ? "#a1a1aa" : "#09090b",
                                    cursor: tourIndex <= 0 ? "not-allowed" : "pointer",
                                }}
                                title="이전 프레임 (←)"
                            >
                                <ChevronLeft size={13} />
                                <span>← 이전</span>
                            </button>
                            <button
                                type="button"
                                disabled={tourIndex >= tourTotal - 1}
                                onClick={() => goToTourStep(tourIndex + 1)}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    height: 28,
                                    padding: "0 10px",
                                    fontSize: 12,
                                    fontWeight: 500,
                                    borderRadius: 6,
                                    border: "1px solid #e4e4e7",
                                    background: "#fafafa",
                                    color: tourIndex >= tourTotal - 1 ? "#a1a1aa" : "#09090b",
                                    cursor: tourIndex >= tourTotal - 1 ? "not-allowed" : "pointer",
                                }}
                                title="다음 프레임 (→)"
                            >
                                <span>다음 →</span>
                                <ChevronRight size={13} />
                            </button>
                            <button
                                type="button"
                                onClick={exitPresentationTour}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    height: 28,
                                    padding: "0 10px",
                                    fontSize: 12,
                                    fontWeight: 600,
                                    borderRadius: 6,
                                    border: "1px solid #09090b",
                                    background: "#09090b",
                                    color: "#ffffff",
                                    cursor: "pointer",
                                }}
                                title="발표 종료 (Esc)"
                            >
                                <X size={13} />
                                <span>Esc 종료</span>
                            </button>
                        </div>
                    </>
                )}
            </div>

            {/* Mermaid / Text Outline -> Auto Diagram Modal */}
            {diagramModalOpen && (
                <div
                    className="no-print"
                    role="dialog"
                    aria-modal="true"
                    aria-label="텍스트 → 다이어그램 자동 생성"
                    style={{
                        position: "fixed",
                        inset: 0,
                        zIndex: 9200,
                        background: "rgba(9, 9, 11, 0.34)",
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "center",
                        padding: 20,
                    }}
                    onClick={() => setDiagramModalOpen(false)}
                    onPointerDown={e => e.stopPropagation()}
                >
                    <div
                        style={{
                            width: "100%",
                            maxWidth: 560,
                            background: "#ffffff",
                            border: "1px solid #e4e4e7",
                            borderRadius: 12,
                            boxShadow: "0 20px 50px rgba(9, 9, 11, 0.14)",
                            overflow: "hidden",
                            color: "#09090b",
                        }}
                        onClick={e => e.stopPropagation()}
                    >
                        <div
                            style={{
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "space-between",
                                padding: "14px 18px",
                                background: "#fafafa",
                                borderBottom: "1px solid #e4e4e7",
                            }}
                        >
                            <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                <GitBranch size={15} color="#09090b" />
                                <strong style={{fontSize: 14, fontWeight: 600, color: "#09090b"}}>
                                    텍스트 → 다이어그램
                                </strong>
                                <span
                                    style={{
                                        fontSize: 11,
                                        color: "#71717a",
                                        background: "#ffffff",
                                        border: "1px solid #e4e4e7",
                                        borderRadius: 4,
                                        padding: "1px 6px",
                                    }}
                                >
                                    Mermaid · 들여쓰기 개요
                                </span>
                            </div>
                            <button
                                type="button"
                                onClick={() => setDiagramModalOpen(false)}
                                style={{
                                    width: 28,
                                    height: 28,
                                    display: "inline-flex",
                                    alignItems: "center",
                                    justifyContent: "center",
                                    borderRadius: 6,
                                    border: "1px solid #e4e4e7",
                                    background: "#ffffff",
                                    color: "#09090b",
                                    cursor: "pointer",
                                }}
                                title="닫기 (Esc)"
                            >
                                <X size={14} />
                            </button>
                        </div>

                        <div style={{padding: 18, display: "flex", flexDirection: "column", gap: 12}}>
                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap"}}>
                                <span style={{fontSize: 12, color: "#52525b"}}>
                                    <code>A[노드] --&gt; B[노드]</code> 형식 또는 들여쓰기 불릿 목록을 입력하세요.
                                </span>
                                <div style={{display: "inline-flex", gap: 6}}>
                                    <button
                                        type="button"
                                        onClick={() => setDiagramInput(MERMAID_SAMPLE)}
                                        style={{
                                            fontSize: 11,
                                            fontWeight: 500,
                                            padding: "3px 8px",
                                            borderRadius: 5,
                                            border: "1px solid #e4e4e7",
                                            background: "#fafafa",
                                            color: "#09090b",
                                            cursor: "pointer",
                                        }}
                                    >
                                        플로우차트 예시
                                    </button>
                                    <button
                                        type="button"
                                        onClick={() => setDiagramInput(OUTLINE_SAMPLE)}
                                        style={{
                                            fontSize: 11,
                                            fontWeight: 500,
                                            padding: "3px 8px",
                                            borderRadius: 5,
                                            border: "1px solid #e4e4e7",
                                            background: "#fafafa",
                                            color: "#09090b",
                                            cursor: "pointer",
                                        }}
                                    >
                                        개요 트리 예시
                                    </button>
                                </div>
                            </div>

                            <textarea
                                autoFocus
                                rows={9}
                                value={diagramInput}
                                onChange={e => setDiagramInput(e.target.value)}
                                placeholder={MERMAID_SAMPLE}
                                spellCheck={false}
                                style={{
                                    width: "100%",
                                    boxSizing: "border-box",
                                    padding: "12px 14px",
                                    fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace",
                                    fontSize: 12.5,
                                    lineHeight: 1.6,
                                    color: "#09090b",
                                    background: "#fafafa",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 8,
                                    resize: "vertical",
                                    outline: "none",
                                }}
                            />

                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                    padding: "8px 12px",
                                    background: "#fafafa",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 8,
                                    fontSize: 12,
                                    color: "#52525b",
                                }}
                            >
                                <span>
                                    인식 결과:{" "}
                                    <strong style={{color: "#09090b"}}>
                                        노드 {parsedDiagramPreview.nodes.length}개 · 연결선 {parsedDiagramPreview.edges.length}개
                                    </strong>
                                </span>
                                <span
                                    style={{
                                        fontSize: 11,
                                        fontFamily: "ui-monospace, Menlo, monospace",
                                        color: "#71717a",
                                    }}
                                >
                                    {parsedDiagramPreview.mode === "mermaid" ? "Mermaid 그래프" : "들여쓰기 개요"}
                                </span>
                            </div>
                        </div>

                        <div
                            style={{
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "flex-end",
                                gap: 8,
                                padding: "12px 18px",
                                background: "#fafafa",
                                borderTop: "1px solid #e4e4e7",
                            }}
                        >
                            <button
                                type="button"
                                onClick={() => setDiagramModalOpen(false)}
                                style={{
                                    height: 32,
                                    padding: "0 12px",
                                    fontSize: 12.5,
                                    fontWeight: 500,
                                    borderRadius: 6,
                                    border: "1px solid #e4e4e7",
                                    background: "#ffffff",
                                    color: "#09090b",
                                    cursor: "pointer",
                                }}
                            >
                                취소
                            </button>
                            <button
                                type="button"
                                disabled={parsedDiagramPreview.nodes.length === 0}
                                onClick={handleGenerateDiagramFromText}
                                style={{
                                    height: 32,
                                    padding: "0 14px",
                                    fontSize: 12.5,
                                    fontWeight: 600,
                                    borderRadius: 6,
                                    border: "1px solid #09090b",
                                    background: parsedDiagramPreview.nodes.length === 0 ? "#a1a1aa" : "#09090b",
                                    color: "#ffffff",
                                    cursor: parsedDiagramPreview.nodes.length === 0 ? "not-allowed" : "pointer",
                                }}
                            >
                                다이어그램 생성
                            </button>
                        </div>
                    </div>
                </div>
            )}
        </main>
    );
}
