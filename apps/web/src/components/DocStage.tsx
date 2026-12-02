import {useEffect, useMemo, useRef, useState} from "react";
import {
    AlignCenter,
    AlignJustify,
    AlignLeft,
    AlignRight,
    ArrowDown,
    ArrowUp,
    Asterisk,
    AtSign,
    Bold,
    BookOpen,
    Braces,
    Calendar,
    Check,
    CheckCircle2,
    ChevronDown,
    ChevronRightSquare,
    ChevronUp,
    Code,
    Columns2,
    Columns3,
    Copy,
    Database,
    Download,
    ExternalLink,
    Eye,
    FilePlus2,
    GitCompareArrows,
    GripVertical,
    Heading1,
    Heading2,
    Heading3,
    Highlighter,
    ImagePlus,
    IndentDecrease,
    IndentIncrease,
    Italic,
    Link2,
    List,
    ListOrdered,
    ListTodo,
    ListTree,
    Maximize2,
    Merge,
    MessageSquarePlus,
    MessageSquareText,
    Minimize2,
    Minus,
    Paintbrush,
    Palette,
    PanelLeft,
    PanelTop,
    Pencil,
    Pilcrow,
    Plus,
    Printer,
    Quote,
    Redo2,
    RefreshCw,
    RemoveFormatting,
    Rows3,
    ScrollText,
    Search,
    Sigma,
    SlidersHorizontal,
    Sparkles,
    Split,
    SquareCode,
    Strikethrough,
    Subscript,
    Superscript,
    Table,
    Terminal,
    Trash2,
    Underline,
    Undo2,
    Unlink,
    Upload,
    X,
    ZoomIn,
    ZoomOut,
} from "lucide-react";
import type {EditOp, NodeJSON} from "@barocss/doc-sync";
import type {EditProposal} from "@barocss/office-ai-harness";
import {
    MARGIN_PRESETS,
    NativeDocEditor,
    PAPER_SIZES,
    buildMoveBlockEdits,
    buildPageConfig,
    computeProposalDiff,
    documentToDocxBytes,
    documentToHtml,
    documentToMarkdown,
    extractNodeText,
} from "@barocss/office-doc";
import type {
    DocEditMode,
    DocEditorStats,
    DocLayoutMode,
    MarginPresetKey,
    PaperSizeKey,
    ParagraphAlign,
    SlashMenuState,
    WikiLinkMenuState,
} from "@barocss/office-doc";
import {SheetUnit} from "@barocss/office-core";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {SafeFormulaEvaluator, colIndexToLabel, formatCellValue} from "@barocss/office-sheet";
import type {NumberFormatPreset} from "@barocss/office-sheet";
import {createOffice} from "@barocss/office-sdk";
import type {WikiGraphReport} from "@barocss/office-sdk";
import {SegmentedControl, ToolbarDivider} from "../ui/index.tsx";

interface BindableTarget {
    id: string;
    kind: "sheet" | "notebook";
    unitId: string;
    unitTitle: string;
    ref: string;
    token: string;
    label: string;
    previewValue: string;
    hasFormula?: boolean;
    searchText: string;
}

interface BindingMenuState {
    mode: "inline" | "manual";
    query: string;
    nodePath: number[];
    triggerOffset: number;
    cursorOffset: number;
    x: number;
    y: number;
}

function collectBindableTargets(workspace?: Workspace): BindableTarget[] {
    if (!workspace) return [];
    const results: BindableTarget[] = [];
    const office = createOffice(workspace);
    const units = workspace.listUnits();

    // 1. Evaluated Sheet cells
    for (const meta of units) {
        if (meta.kind !== "sheet") continue;
        try {
            const opened = workspace.openUnit(meta.id);
            if (!(opened instanceof SheetUnit)) continue;
            const entries = opened.readRange({
                row: 0,
                column: 0,
                rowCount: Math.min(opened.rows, 60),
                columnCount: Math.min(opened.columns, 20),
                limit: 500,
            });
            if (entries.length === 0) continue;

            const evaluator = new SafeFormulaEvaluator(opened);
            const colHeaders = new Map<number, string>();
            const rowHeaders = new Map<number, string>();

            for (const entry of entries) {
                if (entry.row === 0) {
                    const val = evaluator.evaluateCell(0, entry.column);
                    if (val !== null && val !== undefined && String(val).trim()) {
                        colHeaders.set(entry.column, String(val).trim());
                    }
                }
                if (entry.column === 0 && entry.row > 0) {
                    const val = evaluator.evaluateCell(entry.row, 0);
                    if (val !== null && val !== undefined && String(val).trim()) {
                        rowHeaders.set(entry.row, String(val).trim());
                    }
                }
            }

            const sheetItems: Array<BindableTarget & {score: number; row: number; col: number}> = [];
            for (const entry of entries) {
                if (entry.row === 0) continue;
                const hasFormula = typeof entry.cell.formula === "string" && entry.cell.formula.trim().length > 0;
                const rawVal = evaluator.evaluateCell(entry.row, entry.column);
                if (rawVal === null || rawVal === undefined || String(rawVal).trim() === "") continue;

                const numFmt =
                    typeof entry.cell.numberFormat === "string" &&
                    entry.cell.numberFormat &&
                    entry.cell.numberFormat !== "general"
                        ? entry.cell.numberFormat
                        : "";
                const previewValue = formatCellValue(rawVal, (numFmt || "general") as NumberFormatPreset) || String(rawVal);
                const a1 = `${colIndexToLabel(entry.column)}${entry.row + 1}`;
                const ref = numFmt ? `${a1}:${numFmt}` : a1;
                const token = `{{${meta.id}!${ref}}}`;
                const rowLabel = rowHeaders.get(entry.row) ?? "";
                const colLabel = colHeaders.get(entry.column) ?? "";
                const contextParts = [rowLabel && entry.column > 0 ? rowLabel : "", colLabel].filter(Boolean);
                const label = contextParts.length > 0 ? contextParts.join(" · ") : meta.title;

                const isNumeric = typeof rawVal === "number";
                const score = (hasFormula ? 20 : 0) + (numFmt ? 10 : 0) + (isNumeric ? 5 : 0);

                sheetItems.push({
                    id: `sheet:${meta.id}:${ref}`,
                    kind: "sheet",
                    unitId: meta.id,
                    unitTitle: meta.title,
                    ref,
                    token,
                    label,
                    previewValue,
                    hasFormula,
                    searchText: `${meta.id} ${meta.title} ${a1} ${ref} ${label} ${previewValue}`.toLowerCase(),
                    score,
                    row: entry.row,
                    col: entry.column,
                });
            }

            sheetItems.sort((a, b) => b.score - a.score || a.row - b.row || a.col - b.col);
            for (const item of sheetItems.slice(0, 32)) {
                results.push({
                    id: item.id,
                    kind: item.kind,
                    unitId: item.unitId,
                    unitTitle: item.unitTitle,
                    ref: item.ref,
                    token: item.token,
                    label: item.label,
                    previewValue: item.previewValue,
                    hasFormula: item.hasFormula,
                    searchText: item.searchText,
                });
            }
        } catch {
            // Skip unreadable sheet
        }
    }

    // 2. Notebook cells
    for (const meta of units) {
        if (meta.kind !== "notebook") continue;
        try {
            const nb = office.notebook(meta.id);
            const spec = nb.getSpec();
            for (const cell of spec.cells) {
                if (cell.type === "markdown" && !cell.name) continue;
                const cellRef = (cell.name || cell.id).trim();
                if (!cellRef) continue;
                let previewValue = "";
                try {
                    const resolved = nb.readCellBindingValue(cellRef);
                    previewValue = resolved.value;
                } catch {
                    previewValue = cell.outputKind !== "none" ? cell.outputKind : "미실행";
                }
                const kindLabel = cell.type === "sql" ? "SQL" : cell.type === "js" ? "JS" : "MD";
                const token = `{{${meta.id}!${cellRef}}}`;
                const label = `${meta.title} · ${kindLabel} 셀`;
                results.push({
                    id: `nb:${meta.id}:${cellRef}`,
                    kind: "notebook",
                    unitId: meta.id,
                    unitTitle: meta.title,
                    ref: cellRef,
                    token,
                    label,
                    previewValue: previewValue.length > 34 ? `${previewValue.slice(0, 34)}…` : previewValue,
                    searchText: `${meta.id} ${meta.title} ${cellRef} ${cell.type} ${previewValue}`.toLowerCase(),
                });
            }
        } catch {
            // Skip unreadable notebook
        }
    }

    return results;
}

interface DocStageProps {
    unit: DocUnit;
    workspace?: Workspace;
    look?: "space" | "classic";
    title: string;
    pendingProposals: EditProposal[];
    staleBindingCount?: number;
    wikiGraph?: WikiGraphReport | null;
    initialLeftTab?: "outline" | "wiki";
    onCreateWikiPage?: (pageTitle: string, parentTitle?: string) => void;
    onSyncBindings?: () => void;
    onInspectBinding?: (sheetId: string, cellRef: string) => {formula: string; value: string; error?: string};
    onJumpToUnit?: (kind: "doc" | "sheet" | "slide", unitId: string) => void;
    onApproveProposal: (id: string) => void;
    onRejectProposal: (id: string) => void;
}

const TEXT_COLORS = ["", "#0f172a", "#2563eb", "#059669", "#d97706", "#dc2626", "#7c3aed"];
const HIGHLIGHT_COLORS = ["", "#fef08a", "#bbf7d0", "#bfdbfe", "#fbcfe8", "#e9d5ff"];
const CELL_BG_COLORS = ["", "#f8fafc", "#eff6ff", "#ecfdf5", "#fef3c7", "#fce7f3"];

const SAMPLE_DIAGRAM_SVG = `data:image/svg+xml;utf8,${encodeURIComponent(
    `<svg xmlns="http://www.w3.org/2000/svg" width="640" height="320" viewBox="0 0 640 320">
      <rect width="640" height="320" rx="16" fill="#f8fafc" stroke="#cbd5e1" stroke-width="2"/>
      <rect x="36" y="108" width="160" height="104" rx="12" fill="#eff6ff" stroke="#2563eb" stroke-width="2.5"/>
      <text x="116" y="156" text-anchor="middle" font-family="sans-serif" font-size="16" font-weight="700" fill="#1e3a8a">Native DOM</text>
      <text x="116" y="178" text-anchor="middle" font-family="sans-serif" font-size="12" fill="#3b82f6">A4 Word Engine</text>
      <rect x="240" y="108" width="160" height="104" rx="12" fill="#f4f4f5" stroke="#18181b" stroke-width="2.5"/>
      <text x="320" y="156" text-anchor="middle" font-family="sans-serif" font-size="16" font-weight="700" fill="#09090b">doc-sync</text>
      <text x="320" y="178" text-anchor="middle" font-family="sans-serif" font-size="12" fill="#3f3f46">RGA CRDT Core</text>
      <rect x="444" y="108" width="160" height="104" rx="12" fill="#ecfdf5" stroke="#059669" stroke-width="2.5"/>
      <text x="524" y="156" text-anchor="middle" font-family="sans-serif" font-size="16" font-weight="700" fill="#065f46">MCP / AI</text>
      <text x="524" y="178" text-anchor="middle" font-family="sans-serif" font-size="12" fill="#059669">Proposal Sync</text>
      <line x1="196" y1="160" x2="236" y2="160" stroke="#64748b" stroke-width="2.5"/>
      <line x1="400" y1="160" x2="440" y2="160" stroke="#64748b" stroke-width="2.5"/>
    </svg>`,
)}`;

function triggerDownload(filename: string, content: string | Uint8Array, mime: string): void {
    const part: BlobPart = typeof content === "string" ? content : new Uint8Array(content);
    const blob = new Blob([part], {type: mime});
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
}

export function DocStage({
    unit,
    workspace,
    look = "classic",
    title,
    pendingProposals,
    staleBindingCount = 0,
    wikiGraph = null,
    initialLeftTab = "outline",
    onCreateWikiPage,
    onSyncBindings,
    onInspectBinding,
    onJumpToUnit,
    onApproveProposal,
    onRejectProposal,
}: DocStageProps) {
    const mountRef = useRef<HTMLDivElement | null>(null);
    const editorRef = useRef<NativeDocEditor | null>(null);
    const findInputRef = useRef<HTMLInputElement | null>(null);
    const fileInputRef = useRef<HTMLInputElement | null>(null);
    const mdImportRef = useRef<HTMLInputElement | null>(null);
    const docxImportRef = useRef<HTMLInputElement | null>(null);

    const [layoutMode, setLayoutMode] = useState<DocLayoutMode>(() => (look === "space" ? "continuous" : "paged"));
    const [zoom, setZoom] = useState(1);
    const [stats, setStats] = useState<DocEditorStats | null>(null);
    const [outlineOpen, setOutlineOpen] = useState(() => {
        if (typeof window !== "undefined" && window.innerWidth < 960) return false;
        return look === "classic" || initialLeftTab === "wiki";
    });
    const [leftTab, setLeftTab] = useState<"outline" | "wiki">(initialLeftTab);
    const [newWikiTitle, setNewWikiTitle] = useState("");
    const [selectionBubble, setSelectionBubble] = useState<{x: number; y: number} | null>(null);
    const [activeBinding, setActiveBinding] = useState<{
        sheetId: string;
        cellRef: string;
        formula: string;
        value: string;
        x: number;
        y: number;
    } | null>(null);
    const [activeLink, setActiveLink] = useState<{
        nodePath: number[];
        start: number;
        end: number;
        url: string;
        draftUrl: string;
        x: number;
        y: number;
    } | null>(null);
    const [activeSuggestion, setActiveSuggestion] = useState<{
        nodePath: number[];
        offset: number;
        kind: "insert" | "delete";
        text: string;
        x: number;
        y: number;
    } | null>(null);
    const [bubbleLinkMode, setBubbleLinkMode] = useState(false);
    const [bubbleLinkUrl, setBubbleLinkUrl] = useState("");
    const [hoveredBlock, setHoveredBlock] = useState<{
        index: number;
        top: number;
        left: number;
        type: string;
    } | null>(null);
    const [blockMenu, setBlockMenu] = useState<{
        index: number;
        type: string;
        x: number;
        y: number;
    } | null>(null);
    const [blockDrag, setBlockDrag] = useState<{
        fromIndex: number;
        targetIndex: number;
        placement: "before" | "after";
        lineY: number;
        lineLeft: number;
        lineWidth: number;
    } | null>(null);
    const draggedBlockIdxRef = useRef<number | null>(null);
    const blockMenuOpenRef = useRef(false);
    blockMenuOpenRef.current = blockMenu !== null;

    useEffect(() => {
        const container = mountRef.current;
        if (!container) return;
        const parseNodePath = (raw?: string): number[] | null => {
            if (!raw) return null;
            const parts = raw.split(".").map(Number);
            return parts.every(n => Number.isInteger(n) && n >= 0) ? parts : null;
        };
        const onPointerDownCapture = (ev: PointerEvent) => {
            const target = ev.target as HTMLElement | null;
            // 0. Inline Clickable [[WikiLink]] Chip
            const wikiChip = target?.closest?.(".doc-wikilink-chip") as HTMLElement | null;
            if (wikiChip) {
                if (ev.altKey) return; // Alt+click edits raw [[...]] token
                ev.preventDefault();
                ev.stopPropagation();
                const targetTitle = (wikiChip.dataset.wikilinkTarget ?? "").trim();
                if (targetTitle) {
                    const match = wikiGraph?.pages.find(
                        p => p.title.toLowerCase() === targetTitle.toLowerCase() || p.unitId === targetTitle,
                    );
                    if (match) {
                        onJumpToUnit?.("doc", match.unitId);
                    } else if (onCreateWikiPage) {
                        onCreateWikiPage(targetTitle, title);
                    }
                }
                return;
            }
            // 1. Live Sheet Binding Chip
            const chip = target?.closest?.(".doc-binding-chip") as HTMLElement | null;
            if (chip) {
                if (ev.altKey) return; // Alt+click edits raw {{...}} token
                ev.preventDefault();
                ev.stopPropagation();
                setActiveLink(null);
                setActiveSuggestion(null);
                setBlockMenu(null);
                const ref = chip.dataset.bindingRef ?? "";
                const [sheetId, cellRef] = ref.split("!");
                if (!sheetId || !cellRef) return;
                const rect = chip.getBoundingClientRect();
                const info = onInspectBinding?.(sheetId, cellRef) ?? {formula: "", value: chip.textContent ?? ""};
                setActiveBinding({
                    sheetId,
                    cellRef,
                    formula: info.formula,
                    value: info.value,
                    x: Math.max(24, Math.min(window.innerWidth - 310, rect.left)),
                    y: Math.min(window.innerHeight - 160, rect.bottom + 8),
                });
                return;
            }
            // 2. Per-hunk Track Changes Suggestion Span
            const sugEl = target?.closest?.("[data-suggestion]") as HTMLElement | null;
            if (sugEl && !ev.altKey) {
                const nodePath = parseNodePath(sugEl.dataset.nodePath);
                const runStart = Number(sugEl.dataset.runStart ?? "0");
                if (nodePath) {
                    const span = editorRef.current?.getSuggestionSpanAt(nodePath, runStart);
                    if (span) {
                        ev.preventDefault();
                        ev.stopPropagation();
                        setActiveBinding(null);
                        setActiveLink(null);
                        setBlockMenu(null);
                        const rect = sugEl.getBoundingClientRect();
                        setActiveSuggestion({
                            nodePath,
                            offset: span.start,
                            kind: span.kind,
                            text: span.text,
                            x: Math.max(24, Math.min(window.innerWidth - 300, rect.left)),
                            y: Math.min(window.innerHeight - 150, rect.bottom + 8),
                        });
                        return;
                    }
                }
            }
            // 3. Inline Hyperlink Popover (Cmd/Ctrl+click still opens URL directly)
            const linkEl = target?.closest?.("a.doc-link") as HTMLAnchorElement | null;
            if (linkEl && !(ev.metaKey || ev.ctrlKey) && !ev.altKey) {
                const nodePath = parseNodePath(linkEl.dataset.nodePath);
                const runStart = Number(linkEl.dataset.runStart ?? "0");
                if (nodePath) {
                    const span = editorRef.current?.getLinkSpanAt(nodePath, runStart);
                    if (span) {
                        ev.preventDefault();
                        ev.stopPropagation();
                        setActiveBinding(null);
                        setActiveSuggestion(null);
                        setBlockMenu(null);
                        const rect = linkEl.getBoundingClientRect();
                        setActiveLink({
                            nodePath,
                            start: span.start,
                            end: span.end,
                            url: span.url,
                            draftUrl: span.url,
                            x: Math.max(24, Math.min(window.innerWidth - 340, rect.left)),
                            y: Math.min(window.innerHeight - 150, rect.bottom + 8),
                        });
                        return;
                    }
                }
            }
            setActiveBinding(null);
            setActiveLink(null);
            setActiveSuggestion(null);
            setBlockMenu(null);
            setOpenPopover(null);
            setBindingMenu(prev => (prev?.mode === "manual" ? null : prev));
        };
        container.addEventListener("pointerdown", onPointerDownCapture, true);
        return () => container.removeEventListener("pointerdown", onPointerDownCapture, true);
    }, [onInspectBinding, wikiGraph, onJumpToUnit, onCreateWikiPage, title]);

    // Hover tracking for Notion-style left Block Gutter Handle (+ / ⋮⋮)
    useEffect(() => {
        const container = mountRef.current;
        if (!container) return;
        const onPointerMove = (ev: PointerEvent) => {
            if (blockMenuOpenRef.current || draggedBlockIdxRef.current !== null) return;
            const target = ev.target as HTMLElement | null;
            if (target?.closest?.(".doc-block-gutter")) return;
            const blocks = Array.from(container.querySelectorAll<HTMLElement>(".doc-blk[data-block-index]"));
            if (blocks.length === 0) return;
            let matched: HTMLElement | null = null;
            for (const blk of blocks) {
                const r = blk.getBoundingClientRect();
                if (ev.clientY >= r.top - 4 && ev.clientY <= r.bottom + 4 && ev.clientX >= r.left - 68 && ev.clientX <= r.right + 24) {
                    matched = blk;
                    break;
                }
            }
            if (!matched) {
                setHoveredBlock(null);
                return;
            }
            const idx = Number(matched.dataset.blockIndex ?? "-1");
            if (!Number.isInteger(idx) || idx < 0) return;
            const rect = matched.getBoundingClientRect();
            const blkType = editorRef.current?.getBlockType(idx) ?? "paragraph";
            const targetTop = Math.max(54, rect.top + 1);
            const targetLeft = Math.max(6, rect.left - 54);
            setHoveredBlock(prev => {
                if (prev && prev.index === idx && Math.abs(prev.top - targetTop) < 2 && Math.abs(prev.left - targetLeft) < 2) {
                    return prev;
                }
                return {
                    index: idx,
                    top: targetTop,
                    left: targetLeft,
                    type: blkType,
                };
            });
        };
        const onScroll = () => {
            if (!blockMenuOpenRef.current && draggedBlockIdxRef.current === null) setHoveredBlock(null);
        };
        window.addEventListener("pointermove", onPointerMove, {passive: true});
        window.addEventListener("scroll", onScroll, true);
        return () => {
            window.removeEventListener("pointermove", onPointerMove);
            window.removeEventListener("scroll", onScroll, true);
        };
    }, []);

    // HTML5 Drag-and-Drop block reordering (⋮⋮ GripVertical handle) + click-to-open-menu
    const computeBlockDrop = (clientY: number, fromIndex: number) => {
        const container = mountRef.current;
        if (!container) return null;
        const blocks = Array.from(container.querySelectorAll<HTMLElement>(".doc-blk[data-block-index]"));
        if (blocks.length === 0) return null;

        for (const blk of blocks) {
            const idx = Number(blk.dataset.blockIndex ?? "0");
            const r = blk.getBoundingClientRect();
            const mid = (r.top + r.bottom) / 2;
            if (clientY < mid) {
                const chosenIdx = idx > fromIndex ? idx - 1 : idx;
                return {
                    targetIndex: Math.max(0, Math.min(blocks.length - 1, chosenIdx)),
                    placement: "before" as const,
                    lineY: r.top - 1,
                    lineLeft: r.left,
                    lineWidth: r.width,
                };
            }
        }
        const last = blocks[blocks.length - 1].getBoundingClientRect();
        return {
            targetIndex: blocks.length - 1,
            placement: "after" as const,
            lineY: last.bottom + 1,
            lineLeft: last.left,
            lineWidth: last.width,
        };
    };

    const clearBlockDrag = () => {
        draggedBlockIdxRef.current = null;
        setBlockDrag(null);
        mountRef.current
            ?.querySelectorAll<HTMLElement>(".doc-blk-dragging")
            .forEach(el => el.classList.remove("doc-blk-dragging"));
    };

    const handleBlockDragStart = (ev: React.DragEvent<HTMLButtonElement>, blockIndex: number) => {
        if (editMode !== "editing") {
            ev.preventDefault();
            return;
        }
        draggedBlockIdxRef.current = blockIndex;
        setBlockMenu(null);
        ev.dataTransfer.effectAllowed = "move";
        ev.dataTransfer.setData("text/plain", String(blockIndex));
        ev.dataTransfer.setData("application/x-doc-block-index", String(blockIndex));
        const draggedEl = mountRef.current?.querySelector<HTMLElement>(`.doc-blk[data-block-index="${blockIndex}"]`);
        if (draggedEl) {
            draggedEl.classList.add("doc-blk-dragging");
        }
    };

    const handleStageDragOver = (ev: React.DragEvent<HTMLDivElement>) => {
        const fromIndex = draggedBlockIdxRef.current;
        if (fromIndex === null) return;
        ev.preventDefault();
        ev.dataTransfer.dropEffect = "move";
        const drop = computeBlockDrop(ev.clientY, fromIndex);
        if (!drop) return;
        setBlockDrag(prev => {
            if (
                prev &&
                prev.fromIndex === fromIndex &&
                prev.targetIndex === drop.targetIndex &&
                Math.abs(prev.lineY - drop.lineY) < 1
            ) {
                return prev;
            }
            return {
                fromIndex,
                targetIndex: drop.targetIndex,
                placement: drop.placement,
                lineY: drop.lineY,
                lineLeft: drop.lineLeft,
                lineWidth: drop.lineWidth,
            };
        });
    };

    const handleStageDrop = (ev: React.DragEvent<HTMLDivElement>) => {
        const rawFrom = ev.dataTransfer.getData("application/x-doc-block-index");
        const parsedFrom = rawFrom !== "" ? Number(rawFrom) : NaN;
        const fromIndex = draggedBlockIdxRef.current ?? (Number.isInteger(parsedFrom) ? parsedFrom : null);
        if (fromIndex === null) return;
        ev.preventDefault();
        const drop = computeBlockDrop(ev.clientY, fromIndex);
        const targetIndex = drop?.targetIndex ?? blockDrag?.targetIndex;
        clearBlockDrag();
        setHoveredBlock(null);
        if (targetIndex !== undefined && targetIndex !== fromIndex) {
            if (editorRef.current) {
                editorRef.current.moveBlock(fromIndex, targetIndex);
            } else {
                const edits = buildMoveBlockEdits(unit.readModel(), fromIndex, targetIndex);
                if (edits.length > 0) unit.edit(edits);
            }
        }
    };

    const handleBlockDragEnd = () => {
        clearBlockDrag();
    };

    const handleBlockGripClick = (ev: React.MouseEvent<HTMLButtonElement>, blockIndex: number, blockType: string) => {
        ev.preventDefault();
        ev.stopPropagation();
        const handleRect = ev.currentTarget.getBoundingClientRect();
        setBlockMenu(prev =>
            prev && prev.index === blockIndex
                ? null
                : {
                    index: blockIndex,
                    type: blockType,
                    x: Math.max(16, Math.min(window.innerWidth - 230, handleRect.right + 6)),
                    y: Math.max(58, Math.min(window.innerHeight - 310, handleRect.top)),
                },
        );
    };

    useEffect(() => {
        setLayoutMode(look === "space" ? "continuous" : "paged");
        setOutlineOpen(
            look === "classic" && !(typeof window !== "undefined" && window.innerWidth < 960),
        );
    }, [look]);

    // Track CRDT (.doc-selected) and DOM text selections inside the Doc editor for the Floating Selection Bubble Toolbar
    useEffect(() => {
        const updateBubble = () => {
            const container = mountRef.current;
            if (!container) {
                setSelectionBubble(null);
                return;
            }
            // Primary: NativeDocEditor custom CRDT selection spans (.doc-selected)
            const selectedSpans = Array.from(container.querySelectorAll<HTMLElement>(".doc-selected"));
            if (selectedSpans.length > 0 && stats && !stats.selectionCollapsed) {
                let minLeft = Infinity;
                let maxRight = -Infinity;
                let minTop = Infinity;
                for (const el of selectedSpans) {
                    const r = el.getBoundingClientRect();
                    if (r.width === 0 && r.height === 0) continue;
                    if (r.left < minLeft) minLeft = r.left;
                    if (r.right > maxRight) maxRight = r.right;
                    if (r.top < minTop) minTop = r.top;
                }
                if (Number.isFinite(minLeft) && Number.isFinite(minTop)) {
                    setSelectionBubble({
                        x: Math.max(140, Math.min(window.innerWidth - 160, (minLeft + maxRight) / 2)),
                        y: Math.max(54, minTop - 10),
                    });
                    return;
                }
            }
            // Fallback: native browser DOM selection (e.g. inside nested callout/table cells)
            const sel = window.getSelection();
            if (!sel || sel.isCollapsed || sel.rangeCount === 0) {
                setSelectionBubble(null);
                return;
            }
            const range = sel.getRangeAt(0);
            if (!container.contains(range.commonAncestorContainer) || !sel.toString().trim()) {
                setSelectionBubble(null);
                return;
            }
            const rect = range.getBoundingClientRect();
            if (rect.width < 2 && rect.height < 2) {
                setSelectionBubble(null);
                return;
            }
            setSelectionBubble({
                x: Math.max(140, Math.min(window.innerWidth - 160, rect.left + rect.width / 2)),
                y: Math.max(54, rect.top - 10),
            });
        };
        const raf = requestAnimationFrame(updateBubble);
        document.addEventListener("selectionchange", updateBubble);
        window.addEventListener("scroll", updateBubble, true);
        return () => {
            cancelAnimationFrame(raf);
            document.removeEventListener("selectionchange", updateBubble);
            window.removeEventListener("scroll", updateBubble, true);
        };
    }, [stats]);

    const handleInsertLiveSheetBinding = () => {
        const idx = unit.readModel().children?.length ?? 0;
        unit.edit([
            {
                op: "insert",
                at: [idx],
                content: [
                    {
                        type: "callout",
                        attrs: {tone: "ai", icon: "sparkle"},
                        children: [
                            {
                                type: "paragraph",
                                runs: [
                                    {
                                        text: "실시간 시트 KPI 연동 · Q4 총 매출: {{sheet-q4-rev!B5:currency}} (평균: {{sheet-q4-rev!B6:currency}})",
                                        marks: {},
                                    },
                                ],
                            },
                        ],
                    },
                ],
            },
        ]);
        onSyncBindings?.();
    };

    const handleInsertTwoColumns = () => {
        const model = unit.readModel();
        const curIdx = stats?.cursor.blockIndex ?? Math.max(0, (model.children?.length ?? 1) - 1);
        const insertAt = Math.min(model.children?.length ?? 0, curIdx + 1);
        unit.edit([
            {
                op: "insert",
                at: [insertAt],
                content: [
                    {
                        type: "columns",
                        attrs: {count: 2},
                        children: [
                            {
                                type: "column",
                                children: [{type: "paragraph", runs: [{text: "좌측 컬럼 내용", marks: {}}]}],
                            },
                            {
                                type: "column",
                                children: [{type: "paragraph", runs: [{text: "우측 컬럼 내용", marks: {}}]}],
                            },
                        ],
                    },
                ],
            },
        ]);
        editorRef.current?.render();
        editorRef.current?.focus();
        setOpenPopover(null);
    };

    const [commentsOpen, setCommentsOpen] = useState(false);
    const [commentDraft, setCommentDraft] = useState("");
    const [findOpen, setFindOpen] = useState(false);
    const [findQuery, setFindQuery] = useState("");
    const [replaceText, setReplaceText] = useState("");
    const [slashMenu, setSlashMenu] = useState<SlashMenuState | null>(null);
    const [wikiMenu, setWikiMenu] = useState<WikiLinkMenuState | null>(null);
    const [wikiMenuIdx, setWikiMenuIdx] = useState(0);
    const [bindingMenu, setBindingMenu] = useState<BindingMenuState | null>(null);
    const [bindingMenuIdx, setBindingMenuIdx] = useState(0);
    const bindingSearchRef = useRef<HTMLInputElement | null>(null);
    const [openPopover, setOpenPopover] = useState<
        "color" | "highlight" | "link" | "image" | "insert" | "page" | "headerFooter" | "export" | null
    >(null);
    const [focusMode, setFocusMode] = useState(false);
    const [showPageNumbers, setShowPageNumbers] = useState(true);
    const [pasteNotice, setPasteNotice] = useState<string | null>(null);
    const pasteNoticeTimerRef = useRef<number | null>(null);
    const [linkInput, setLinkInput] = useState("https://");
    const [imageUrl, setImageUrl] = useState("");
    const [imageCaption, setImageCaption] = useState("아키텍처 다이어그램");
    const [footnoteDraft, setFootnoteDraft] = useState("");

    // Page setup state
    const [paperSize, setPaperSize] = useState<PaperSizeKey>("a4");
    const [orientation, setOrientation] = useState<"portrait" | "landscape">("portrait");
    const [marginPreset, setMarginPreset] = useState<MarginPresetKey>("normal");
    const [columns, setColumns] = useState<1 | 2 | 3>(1);
    const [headerText, setHeaderText] = useState(`${title} · BaroCSS Office`);
    const [footerText, setFooterText] = useState("Confidential · Q4 Product Strategy");

    useEffect(() => {
        const container = mountRef.current;
        if (!container) return;

        const editor = new NativeDocEditor({
            unit,
            container,
            layoutMode,
            pageConfig: buildPageConfig({
                size: paperSize,
                orientation,
                margin: marginPreset,
                columns,
                headerText,
                footerText,
            }),
            userProfile: {name: "Owner", color: "#2563eb"},
            onStateChange: next => setStats(next),
            onSlashMenuChange: next => setSlashMenu(next),
            onWikiLinkMenuChange: next => setWikiMenu(next),
            onRequestFind: () => {
                setFindOpen(true);
                setTimeout(() => findInputRef.current?.focus(), 0);
            },
            onReadSheetEmbed: (sheetUnitId, range) => {
                if (!workspace || !workspace.getUnitMeta(sheetUnitId)) return null;
                try {
                    const cells = createOffice(workspace).sheet(sheetUnitId).readRangeEvaluated(range);
                    const rows = cells.map(row => row.map(v => (v === null || v === undefined ? "" : String(v))));
                    return {headers: rows[0] ?? [], rows};
                } catch {
                    return null;
                }
            },
        });
        editorRef.current = editor;
        setStats(editor.getStats());

        return () => {
            editor.destroy();
            editorRef.current = null;
        };
    }, [unit, title]);

    useEffect(() => {
        editorRef.current?.setLayoutMode(layoutMode);
    }, [layoutMode]);

    // Global Cmd/Ctrl+F & Escape (Find / Focus Mode) shortcuts inside Docs view
    useEffect(() => {
        const onKey = (e: KeyboardEvent) => {
            if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "f") {
                e.preventDefault();
                setFindOpen(true);
                setTimeout(() => findInputRef.current?.focus(), 0);
            } else if (e.key === "Escape") {
                if (findOpen) {
                    setFindOpen(false);
                    setFindQuery("");
                    editorRef.current?.setFindQuery("");
                    editorRef.current?.focus();
                } else if (openPopover) {
                    setOpenPopover(null);
                } else if (focusMode && !slashMenu && !wikiMenu && !bindingMenu && !blockMenu) {
                    setFocusMode(false);
                }
            }
        };
        window.addEventListener("keydown", onKey);
        return () => window.removeEventListener("keydown", onKey);
    }, [findOpen, focusMode, openPopover, slashMenu, wikiMenu, bindingMenu, blockMenu]);

    useEffect(() => {
        return () => {
            if (pasteNoticeTimerRef.current !== null) {
                window.clearTimeout(pasteNoticeTimerRef.current);
            }
        };
    }, []);

    const applyPageSetup = (next: {
        size?: PaperSizeKey;
        orientation?: "portrait" | "landscape";
        margin?: MarginPresetKey;
        columns?: 1 | 2 | 3;
        header?: string;
        footer?: string;
    }) => {
        const s = next.size ?? paperSize;
        const o = next.orientation ?? orientation;
        const m = next.margin ?? marginPreset;
        const c = next.columns ?? columns;
        const h = next.header ?? headerText;
        const f = next.footer ?? footerText;
        setPaperSize(s);
        setOrientation(o);
        setMarginPreset(m);
        setColumns(c);
        setHeaderText(h);
        setFooterText(f);
        editorRef.current?.setPageConfig(
            buildPageConfig({size: s, orientation: o, margin: m, columns: c, headerText: h, footerText: f}),
        );
    };

    const [slashIdx, setSlashIdx] = useState(0);

    const openBindingPicker = (anchorRect?: {left: number; bottom: number} | null) => {
        const caret = mountRef.current?.querySelector<HTMLElement>("[data-active-caret='1']");
        const caretRect = caret?.getBoundingClientRect();
        const x = anchorRect ? anchorRect.left : caretRect ? caretRect.left : 220;
        const y = anchorRect ? anchorRect.bottom + 8 : caretRect ? caretRect.bottom + 8 : 140;
        const nodePath = stats?.activeNodePath?.length ? stats.activeNodePath : [stats?.cursor.blockIndex ?? 0];
        const offset = stats?.cursor.offset ?? 0;
        setOpenPopover(null);
        setSlashMenu(null);
        setWikiMenu(null);
        setBindingMenu({
            mode: "manual",
            query: "",
            nodePath,
            triggerOffset: offset,
            cursorOffset: offset,
            x,
            y,
        });
        setBindingMenuIdx(0);
        setTimeout(() => bindingSearchRef.current?.focus(), 0);
    };

    const slashItems = useMemo(() => {
        const all = [
            {id: "h1", label: "제목 1 (H1)", keywords: "h1 heading 제목", icon: Heading1, run: () => editorRef.current?.setBlockType("heading1")},
            {id: "h2", label: "제목 2 (H2)", keywords: "h2 heading 제목", icon: Heading2, run: () => editorRef.current?.setBlockType("heading2")},
            {id: "columns", label: "2단 컬럼 (2 Columns)", keywords: "columns col 2단 컬럼 다단 분할 layout", icon: Columns2, run: handleInsertTwoColumns},
            {id: "table", label: "표 삽입 (3×3)", keywords: "table 표 grid", icon: Table, run: () => editorRef.current?.insertTable(3, 3)},
            {id: "callout", label: "콜아웃 박스", keywords: "callout 콜아웃 안내", icon: MessageSquareText, run: () => editorRef.current?.insertCallout("info")},
            {id: "task", label: "체크리스트", keywords: "task todo 체크", icon: ListTodo, run: () => editorRef.current?.setBlockType("task")},
            {
                id: "binding",
                label: "{{ 실시간 바인딩 선택 (Sheets · Notebook)",
                keywords: "sheet binding notebook 시트 노트북 연동 바인딩 kpi {{",
                icon: Braces,
                run: () => {
                    if (workspace) {
                        openBindingPicker();
                    } else {
                        editorRef.current?.insertText("{{sheet-q4-rev!B5:currency}} ");
                        onSyncBindings?.();
                    }
                },
            },
            {
                id: "wikilink",
                label: "위키 페이지 링크 ([[팀 지식베이스 (Wiki)]])",
                keywords: "wiki link 위키 페이지 연결 backlink",
                icon: ListTree,
                run: () => {
                    editorRef.current?.insertText("[[팀 지식베이스 (Wiki)]]");
                },
            },
            {id: "image", label: "샘플 다이어그램 이미지", keywords: "image figure 이미지 그림", icon: ImagePlus, run: () => editorRef.current?.insertFigureImage(SAMPLE_DIAGRAM_SVG, "Architecture", "BaroCSS Office 아키텍처 다이어그램")},
            {id: "toc", label: "자동 목차 (TOC)", keywords: "toc 목차 outline", icon: ListTree, run: () => editorRef.current?.insertToc()},
            {id: "equation", label: "수식 블록 (LaTeX)", keywords: "equation math 수식 latex", icon: Sigma, run: () => editorRef.current?.insertEquation("E = mc^2")},
            {id: "toggle", label: "토글 섹션", keywords: "toggle 토글 접기", icon: ChevronRightSquare, run: () => editorRef.current?.insertToggle()},
            {id: "mention", label: "@AI 에이전트 멘션 칩", keywords: "mention ai 멘션 @", icon: AtSign, run: () => editorRef.current?.insertMention("agent", "Antigravity AI")},
            {id: "date", label: "오늘 날짜 스마트 칩", keywords: "date today 날짜", icon: Calendar, run: () => editorRef.current?.insertMention("date", new Date().toISOString().slice(0, 10))},
            {id: "pagebreak", label: "페이지 나누기 (⌘Enter)", keywords: "page break 페이지 나누기", icon: FilePlus2, run: () => editorRef.current?.insertPageBreak()},
            {id: "code", label: "코드 블록", keywords: "code 코드", icon: SquareCode, run: () => editorRef.current?.setBlockType("code-block")},
            {id: "divider", label: "구분선", keywords: "divider hr 구분선", icon: Minus, run: () => editorRef.current?.insertDivider()},
        ];
        const q = slashMenu?.query.trim().toLowerCase() ?? "";
        if (!q) return all;
        return all.filter(item => item.label.toLowerCase().includes(q) || item.keywords.includes(q));
    }, [slashMenu, onSyncBindings, workspace, stats]);

    useEffect(() => {
        setSlashIdx(0);
    }, [slashMenu?.query]);

    useEffect(() => {
        if (!slashMenu || slashItems.length === 0) return;
        const onKey = (e: KeyboardEvent) => {
            if (e.key === "ArrowDown") {
                e.preventDefault();
                e.stopPropagation();
                setSlashIdx(i => (i + 1) % slashItems.length);
            } else if (e.key === "ArrowUp") {
                e.preventDefault();
                e.stopPropagation();
                setSlashIdx(i => (i - 1 + slashItems.length) % slashItems.length);
            } else if (e.key === "Enter") {
                e.preventDefault();
                e.stopPropagation();
                const picked = slashItems[slashIdx % slashItems.length];
                if (picked) runSlashCommand(picked.run);
            } else if (e.key === "Escape") {
                e.preventDefault();
                e.stopPropagation();
                setSlashMenu(null);
            }
        };
        window.addEventListener("keydown", onKey, true);
        return () => window.removeEventListener("keydown", onKey, true);
    }, [slashMenu, slashItems, slashIdx]);

    const runSlashCommand = (fn: () => void) => {
        editorRef.current?.consumeSlashCommand();
        fn();
        setSlashMenu(null);
    };

    const wikiCandidates = useMemo(() => {
        if (!wikiMenu) return [];
        const q = wikiMenu.query.trim().toLowerCase();
        const pages = wikiGraph?.pages ?? [];
        const filtered = q
            ? pages.filter(p => p.title.toLowerCase().includes(q) || p.unitId.toLowerCase().includes(q))
            : pages;
        const items: Array<{id: string; title: string; isNew?: boolean; backlinks?: number}> = filtered.map(p => ({
            id: p.unitId,
            title: p.title,
            backlinks: p.backlinks.length,
        }));
        const exactMatch = q && pages.some(p => p.title.toLowerCase() === q);
        if (q && !exactMatch) {
            items.push({id: "__new__", title: wikiMenu.query.trim(), isNew: true});
        }
        return items;
    }, [wikiMenu, wikiGraph]);

    useEffect(() => {
        setWikiMenuIdx(0);
    }, [wikiMenu?.query]);

    const applyWikiCandidate = (cand: {id: string; title: string; isNew?: boolean}) => {
        editorRef.current?.completeWikiLink(cand.title);
        setWikiMenu(null);
        if (cand.isNew && onCreateWikiPage) {
            onCreateWikiPage(cand.title, title);
        }
    };

    useEffect(() => {
        if (!wikiMenu || wikiCandidates.length === 0) return;
        const onKey = (e: KeyboardEvent) => {
            if (e.key === "ArrowDown") {
                e.preventDefault();
                e.stopPropagation();
                setWikiMenuIdx(i => (i + 1) % wikiCandidates.length);
            } else if (e.key === "ArrowUp") {
                e.preventDefault();
                e.stopPropagation();
                setWikiMenuIdx(i => (i - 1 + wikiCandidates.length) % wikiCandidates.length);
            } else if (e.key === "Enter" || e.key === "Tab") {
                e.preventDefault();
                e.stopPropagation();
                const picked = wikiCandidates[wikiMenuIdx % wikiCandidates.length];
                if (picked) applyWikiCandidate(picked);
            } else if (e.key === "Escape") {
                e.preventDefault();
                e.stopPropagation();
                editorRef.current?.closeWikiLinkMenu();
                setWikiMenu(null);
            }
        };
        window.addEventListener("keydown", onKey, true);
        return () => window.removeEventListener("keydown", onKey, true);
    }, [wikiMenu, wikiCandidates, wikiMenuIdx]);

    // Real-Time `{{` Cross-Unit Binding Autocomplete trigger detection
    useEffect(() => {
        if (!stats || !stats.selectionCollapsed || stats.editMode === "viewing") {
            setBindingMenu(prev => (prev?.mode === "inline" ? null : prev));
            return;
        }
        const nodePath = stats.activeNodePath.length > 0 ? stats.activeNodePath : [stats.cursor.blockIndex];
        const model = unit.readModel();
        let node: NodeJSON | undefined = model;
        for (const idx of nodePath) {
            node = node?.children?.[idx];
        }
        if (!node) {
            setBindingMenu(prev => (prev?.mode === "inline" ? null : prev));
            return;
        }
        const text = extractNodeText(node);
        const offset = Math.max(0, Math.min(stats.cursor.offset, text.length));
        const beforeCaret = text.slice(0, offset);
        const m = /(\{\{[^{}\n]{0,48})$/.exec(beforeCaret);
        if (!m) {
            setBindingMenu(prev => (prev?.mode === "inline" ? null : prev));
            return;
        }
        const token = m[1];
        const triggerOffset = offset - token.length;
        const caret = mountRef.current?.querySelector<HTMLElement>("[data-active-caret='1']");
        const rect = caret?.getBoundingClientRect();
        setBindingMenu({
            mode: "inline",
            query: token.slice(2),
            nodePath,
            triggerOffset,
            cursorOffset: offset,
            x: rect ? rect.left : 220,
            y: rect ? rect.bottom + 8 : 220,
        });
    }, [stats, unit]);

    const bindingMenuOpen = bindingMenu !== null;
    const allBindableTargets = useMemo(() => {
        if (!bindingMenuOpen || !workspace) return [];
        return collectBindableTargets(workspace);
    }, [bindingMenuOpen, workspace, staleBindingCount]);

    const bindingCandidates = useMemo(() => {
        if (!bindingMenu) return [];
        const q = bindingMenu.query.trim().toLowerCase();
        const filtered = q ? allBindableTargets.filter(item => item.searchText.includes(q)) : allBindableTargets;
        return filtered.slice(0, 24);
    }, [bindingMenu, allBindableTargets]);

    useEffect(() => {
        setBindingMenuIdx(0);
    }, [bindingMenu?.query]);

    const applyBindingCandidate = (cand: BindableTarget) => {
        if (!bindingMenu) return;
        const replacement = `${cand.token} `;
        if (bindingMenu.mode === "inline") {
            const count = Math.max(0, bindingMenu.cursorOffset - bindingMenu.triggerOffset);
            const edits: EditOp[] = [];
            if (count > 0) {
                edits.push({op: "delete", at: [...bindingMenu.nodePath, bindingMenu.triggerOffset], count});
            }
            edits.push({op: "insert", at: [...bindingMenu.nodePath, bindingMenu.triggerOffset], content: replacement});
            setBindingMenu(null);
            unit.edit(edits);
        } else {
            setBindingMenu(null);
            editorRef.current?.insertText(replacement);
        }
        if (onSyncBindings) {
            onSyncBindings();
        } else if (workspace) {
            try {
                createOffice(workspace).syncBindings(unit.id);
            } catch {
                // Ignore sync error
            }
        }
        editorRef.current?.render();
        editorRef.current?.focus();
    };

    useEffect(() => {
        if (!bindingMenu) return;
        const onKey = (e: KeyboardEvent) => {
            if (e.key === "Escape") {
                e.preventDefault();
                e.stopPropagation();
                setBindingMenu(null);
                editorRef.current?.focus();
                return;
            }
            if (bindingCandidates.length === 0) return;
            if (e.key === "ArrowDown") {
                e.preventDefault();
                e.stopPropagation();
                setBindingMenuIdx(i => (i + 1) % bindingCandidates.length);
            } else if (e.key === "ArrowUp") {
                e.preventDefault();
                e.stopPropagation();
                setBindingMenuIdx(i => (i - 1 + bindingCandidates.length) % bindingCandidates.length);
            } else if (e.key === "Enter" || e.key === "Tab") {
                e.preventDefault();
                e.stopPropagation();
                const picked = bindingCandidates[bindingMenuIdx % bindingCandidates.length];
                if (picked) applyBindingCandidate(picked);
            }
        };
        window.addEventListener("keydown", onKey, true);
        return () => window.removeEventListener("keydown", onKey, true);
    }, [bindingMenu, bindingCandidates, bindingMenuIdx]);

    const activeMarks = stats?.activeMarks ?? {};
    const activeBlock = stats?.activeBlockType ?? "paragraph";
    const activeStyle = stats?.activeStyle ?? {align: "left" as ParagraphAlign, spacing: 1, indent: 0};
    const activeTable = stats?.activeTable ?? null;
    const editMode: DocEditMode = stats?.editMode ?? "editing";
    const suggestionCount = stats?.suggestionCount ?? 0;
    const formatPainterActive = stats?.formatPainterActive ?? false;
    const outline = stats?.outline ?? [];
    const comments = stats?.comments ?? [];
    const unresolvedCount = comments.filter(c => !c.resolved).length;
    const currentPageCfg = buildPageConfig({size: paperSize, orientation, margin: marginPreset, columns, headerText, footerText});

    const handleFindChange = (q: string) => {
        setFindQuery(q);
        editorRef.current?.setFindQuery(q);
    };

    const handleCloseFind = () => {
        setFindOpen(false);
        setFindQuery("");
        editorRef.current?.setFindQuery("");
        editorRef.current?.focus();
    };

    const handleImageFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
            if (typeof reader.result === "string") {
                editorRef.current?.insertFigureImage(reader.result, file.name, file.name);
                setOpenPopover(null);
            }
        };
        reader.readAsDataURL(file);
        e.target.value = "";
    };

    const toggleFocusMode = () => {
        setFocusMode(prev => {
            const next = !prev;
            if (next) {
                setOpenPopover(null);
                setBlockMenu(null);
            }
            return next;
        });
    };

    // Clipboard Image Paste (⌘V): intercepts image/* clipboard items and inserts a schema-valid figure block
    const handleEditorPaste = (e: React.ClipboardEvent<HTMLDivElement>) => {
        if (editMode === "viewing") return;
        const target = e.target as HTMLElement | null;
        if (
            target &&
            (target.tagName === "INPUT" || target.tagName === "TEXTAREA") &&
            !target.classList.contains("doc-native-ime-input")
        ) {
            return;
        }
        const items = Array.from(e.clipboardData?.items ?? []);
        const imageItem = items.find(item => item.type.startsWith("image/"));
        const imageFile =
            imageItem?.getAsFile() ??
            Array.from(e.clipboardData?.files ?? []).find(f => f.type.startsWith("image/")) ??
            null;
        if (!imageFile) return;

        e.preventDefault();
        e.stopPropagation();

        const reader = new FileReader();
        reader.onload = () => {
            const dataUrl = typeof reader.result === "string" ? reader.result : "";
            if (!dataUrl) return;
            const alt = imageFile.name && imageFile.name !== "image.png" ? imageFile.name : "Pasted image";
            if (editorRef.current) {
                editorRef.current.insertFigureImage(dataUrl, alt, alt, 520);
            } else {
                const model = unit.readModel();
                const curIdx = stats?.cursor.blockIndex ?? Math.max(0, (model.children?.length ?? 1) - 1);
                const insertAt = Math.min(model.children?.length ?? 0, curIdx + 1);
                unit.edit([
                    {
                        op: "insert",
                        at: [insertAt],
                        content: [
                            {
                                type: "figure",
                                attrs: {alt},
                                children: [
                                    {
                                        type: "image-block",
                                        runs: [
                                            {
                                                type: "inline-image",
                                                attrs: {src: dataUrl, alt, width: 520, height: Math.round(520 * 0.56)},
                                            },
                                        ],
                                    },
                                    {
                                        type: "caption",
                                        runs: [{text: alt, marks: {}}],
                                    },
                                ],
                            },
                        ],
                    },
                ]);
            }
            setPasteNotice("클립보드 이미지가 삽입되었습니다 (⌘V)");
            if (pasteNoticeTimerRef.current !== null) {
                window.clearTimeout(pasteNoticeTimerRef.current);
            }
            pasteNoticeTimerRef.current = window.setTimeout(() => {
                setPasteNotice(null);
                pasteNoticeTimerRef.current = null;
            }, 2200);
        };
        reader.readAsDataURL(imageFile);
    };

    const renderHeaderFooterPopover = (positionStyle: React.CSSProperties) => (
        <div
            className="ribbon-popover doc-hf-popover"
            style={{
                width: 296,
                background: "var(--ds-bg-surface)",
                border: "1px solid var(--ds-border)",
                borderRadius: 10,
                boxShadow: "var(--ds-shadow-popover)",
                padding: 12,
                ...positionStyle,
            }}
            role="dialog"
            aria-label="A4 머리글 및 바닥글 설정"
        >
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    paddingBottom: 8,
                    marginBottom: 10,
                    borderBottom: "1px solid var(--ds-border)",
                }}
            >
                <span style={{fontSize: 12, fontWeight: 700, color: "var(--ds-text)", letterSpacing: "-0.01em"}}>
                    머리글 / 바닥글 설정
                </span>
                <div style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                    <button
                        type="button"
                        onClick={() => setLayoutMode(layoutMode === "paged" ? "continuous" : "paged")}
                        style={{
                            height: 22,
                            padding: "0 7px",
                            fontSize: 10.5,
                            fontWeight: 600,
                            borderRadius: 5,
                            border: "1px solid var(--ds-border)",
                            background: layoutMode === "paged" ? "var(--ds-primary)" : "var(--ds-bg-canvas)",
                            color: layoutMode === "paged" ? "var(--ds-primary-fg)" : "var(--ds-text)",
                            cursor: "pointer",
                        }}
                        title="A4 페이지 레이아웃과 연속 스크롤 전환"
                    >
                        {layoutMode === "paged" ? "A4 페이지 중" : "A4 보기로 전환"}
                    </button>
                    <button
                        type="button"
                        className="tool-btn"
                        style={{padding: 2, color: "var(--ds-text-muted)"}}
                        onClick={() => setOpenPopover(null)}
                        title="닫기"
                    >
                        <X size={13} />
                    </button>
                </div>
            </div>

            <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                    <span style={{fontSize: 11, fontWeight: 600, color: "var(--ds-text-secondary)"}}>머리글 (Header)</span>
                    <input
                        className="popover-input"
                        value={headerText}
                        onChange={e => applyPageSetup({header: e.target.value})}
                        placeholder="BaroCSS Office · Confidential"
                        style={{
                            width: "100%",
                            boxSizing: "border-box",
                            background: "var(--ds-bg-canvas)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: 6,
                            color: "var(--ds-text)",
                            fontSize: 12,
                            padding: "6px 8px",
                        }}
                    />
                </label>

                <label style={{display: "flex", flexDirection: "column", gap: 4}}>
                    <span style={{fontSize: 11, fontWeight: 600, color: "var(--ds-text-secondary)"}}>바닥글 (Footer)</span>
                    <input
                        className="popover-input"
                        value={footerText}
                        onChange={e => applyPageSetup({footer: e.target.value})}
                        placeholder="Q4 Product Strategy"
                        style={{
                            width: "100%",
                            boxSizing: "border-box",
                            background: "var(--ds-bg-canvas)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: 6,
                            color: "var(--ds-text)",
                            fontSize: 12,
                            padding: "6px 8px",
                        }}
                    />
                </label>

                <label
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        padding: "7px 9px",
                        borderRadius: 7,
                        background: "var(--ds-bg-canvas)",
                        border: "1px solid var(--ds-border)",
                        cursor: "pointer",
                        userSelect: "none",
                    }}
                >
                    <span style={{fontSize: 11.5, fontWeight: 600, color: "var(--ds-text)"}}>페이지 번호 표시 (1 / N)</span>
                    <input
                        type="checkbox"
                        checked={showPageNumbers}
                        onChange={e => setShowPageNumbers(e.target.checked)}
                        style={{accentColor: "var(--ds-primary)", width: 14, height: 14, cursor: "pointer"}}
                    />
                </label>

                {/* Swiss-minimal live A4 header/footer preview */}
                <div
                    style={{
                        background: "var(--ds-bg-surface)",
                        border: "1px solid var(--ds-border)",
                        borderRadius: 6,
                        padding: "8px 10px",
                        display: "flex",
                        flexDirection: "column",
                        gap: 10,
                    }}
                >
                    <div
                        style={{
                            fontSize: 10,
                            color: "var(--ds-text-muted)",
                            borderBottom: headerText.trim() ? "1px solid var(--ds-border)" : "1px dashed var(--ds-border)",
                            paddingBottom: 4,
                            minHeight: 14,
                            whiteSpace: "nowrap",
                            overflow: "hidden",
                            textOverflow: "ellipsis",
                        }}
                    >
                        {headerText.trim() || "(머리글 없음)"}
                    </div>
                    <div style={{display: "flex", flexDirection: "column", gap: 3, opacity: 0.35}}>
                        <div style={{height: 3, width: "68%", background: "var(--ds-primary)", borderRadius: 2}} />
                        <div style={{height: 3, width: "92%", background: "var(--ds-primary)", borderRadius: 2}} />
                    </div>
                    <div
                        style={{
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            gap: 8,
                            fontSize: 10,
                            color: "var(--ds-text-muted)",
                            borderTop: footerText.trim() || showPageNumbers ? "1px solid var(--ds-border)" : "1px dashed var(--ds-border)",
                            paddingTop: 4,
                            minHeight: 14,
                            fontVariantNumeric: "tabular-nums",
                        }}
                    >
                        <span style={{whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis"}}>
                            {footerText.trim() || "(바닥글 없음)"}
                        </span>
                        {showPageNumbers && (
                            <span style={{flexShrink: 0, fontWeight: 600, color: "var(--ds-text)"}}>
                                Page 1 / {stats?.pages ?? 1}
                            </span>
                        )}
                    </div>
                </div>
            </div>
        </div>
    );

    const handleAddComment = (e: React.FormEvent) => {
        e.preventDefault();
        if (!commentDraft.trim()) return;
        const created = editorRef.current?.addComment(commentDraft);
        // Mirror @agent handoff comments into MultiAgentCoordinator so MCP agents can pick them up
        if (workspace && /@[a-zA-Z0-9_-]+/.test(commentDraft)) {
            createOffice(workspace).collab.addComment({
                unitId: unit.id,
                target: created?.id ? `comment:${created.id}` : "document",
                author: "owner",
                body: commentDraft.trim(),
            });
        }
        setCommentDraft("");
    };

    const handleMdImportFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
            if (typeof reader.result === "string") {
                editorRef.current?.importMarkdown(reader.result);
                setOpenPopover(null);
            }
        };
        reader.readAsText(file, "utf-8");
        e.target.value = "";
    };

    const handleDocxImportFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        void file.arrayBuffer().then(buf => editorRef.current?.importDocxBytes(new Uint8Array(buf))).then(() => {
            setOpenPopover(null);
        });
        e.target.value = "";
    };

    return (
        <div
            className={[
                "stage-column",
                look === "space" ? "look-space-stage" : "look-classic-stage",
                focusMode ? "doc-focus-mode" : "",
                !showPageNumbers ? "doc-hide-page-numbers" : "",
                !headerText.trim() ? "doc-empty-header" : "",
                !footerText.trim() && !showPageNumbers ? "doc-empty-footer" : "",
            ]
                .filter(Boolean)
                .join(" ")}
        >
            {/* Floating Exit Pill when Focus / Zen Mode is active */}
            {focusMode && (
                <button
                    type="button"
                    className="doc-focus-exit-pill no-print"
                    onClick={() => setFocusMode(false)}
                    title="집중 모드 종료 (Esc)"
                >
                    <Minimize2 size={13} />
                    <span>집중 모드 종료 (Esc)</span>
                </button>
            )}

            {/* Brief Monochrome Notice on Clipboard Image Paste */}
            {pasteNotice && (
                <div className="doc-paste-toast no-print" role="status" aria-live="polite">
                    <ImagePlus size={13} />
                    <span>{pasteNotice}</span>
                </div>
            )}

            {/* AI Space Minimal Co-Editing Bar vs Classic Full Word Ribbon */}
            {!focusMode && (look === "space" ? (
                <div className="space-toolbar no-print">
                    <div className="space-toolbar-left">
                        <button
                            type="button"
                            className={`space-btn ${outlineOpen && leftTab === "outline" ? "active" : ""}`}
                            onClick={() => {
                                if (outlineOpen && leftTab === "outline") setOutlineOpen(false);
                                else {
                                    setLeftTab("outline");
                                    setOutlineOpen(true);
                                }
                            }}
                            title="문서 목차 토글"
                        >
                            <PanelLeft size={14} />
                            <span>목차</span>
                        </button>
                        {wikiGraph && (
                            <button
                                type="button"
                                className={`space-btn ${outlineOpen && leftTab === "wiki" ? "active" : ""}`}
                                onClick={() => {
                                    if (outlineOpen && leftTab === "wiki") setOutlineOpen(false);
                                    else {
                                        setLeftTab("wiki");
                                        setOutlineOpen(true);
                                    }
                                }}
                                title="위키 페이지 트리 및 백링크 열기"
                            >
                                <ListTree size={14} />
                                <span>위키</span>
                            </button>
                        )}
                        <ToolbarDivider />
                        <button type="button" className="space-icon-btn" onClick={() => editorRef.current?.undo()} title="실행 취소 (⌘Z)">
                            <Undo2 size={14} />
                        </button>
                        <button type="button" className="space-icon-btn" onClick={() => editorRef.current?.redo()} title="다시 실행 (⌘⇧Z)">
                            <Redo2 size={14} />
                        </button>
                        <ToolbarDivider />
                        <button type="button" className={`space-icon-btn ${activeBlock === "heading1" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("heading1")} title="제목 1">
                            <Heading1 size={14} />
                        </button>
                        <button type="button" className={`space-icon-btn ${activeBlock === "heading2" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("heading2")} title="제목 2">
                            <Heading2 size={14} />
                        </button>
                        <button type="button" className={`space-icon-btn ${activeBlock === "paragraph" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("paragraph")} title="본문">
                            <Pilcrow size={14} />
                        </button>
                        <ToolbarDivider />
                        <button type="button" className={`space-icon-btn ${activeMarks.bold ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("bold")} title="굵게 (⌘B)">
                            <Bold size={14} />
                        </button>
                        <button type="button" className={`space-icon-btn ${activeMarks.italic ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("italic")} title="기울임 (⌘I)">
                            <Italic size={14} />
                        </button>
                        <button type="button" className={`space-icon-btn ${activeMarks.code ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("code")} title="인라인 코드">
                            <Code size={14} />
                        </button>
                        <ToolbarDivider />
                        <button type="button" className="space-icon-btn" onClick={() => editorRef.current?.toggleList("bullet")} title="글머리 목록">
                            <List size={14} />
                        </button>
                        <button type="button" className={`space-icon-btn ${activeBlock === "task" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("task")} title="체크리스트">
                            <ListTodo size={14} />
                        </button>
                        <button type="button" className="space-icon-btn" onClick={() => editorRef.current?.insertTable(3, 3)} title="표 삽입">
                            <Table size={14} />
                        </button>
                        <button type="button" className="space-icon-btn" onClick={handleInsertTwoColumns} title="2단 컬럼 블록 삽입 (2 Columns)">
                            <Columns2 size={14} />
                        </button>
                        <button type="button" className="space-icon-btn" onClick={() => editorRef.current?.insertCallout("ai")} title="AI 콜아웃 삽입">
                            <Sparkles size={14} />
                        </button>
                        <button
                            type="button"
                            className={`space-btn ${bindingMenu ? "active" : ""}`}
                            onClick={e => {
                                if (bindingMenu) setBindingMenu(null);
                                else openBindingPicker(e.currentTarget.getBoundingClientRect());
                            }}
                            title="실시간 크로스 유닛 바인딩 선택 ({{Sheets / Notebook}})"
                        >
                            <Braces size={13} /><span>{"{{ 바인딩"}</span>
                        </button>
                        <button type="button" className="space-btn" onClick={handleInsertLiveSheetBinding} title="실시간 Sheets 셀 값 KPI 블록 삽입 ({{sheet-q4-rev!B5}})">
                            <Database size={13} /><span>시트 연동</span>
                        </button>
                        {staleBindingCount > 0 && onSyncBindings && (
                            <button type="button" className="space-btn active" onClick={onSyncBindings} title="변경된 Sheets 값으로 문서 내 바인딩 동기화">
                                <RefreshCw size={12} /><span>동기화 ({staleBindingCount})</span>
                            </button>
                        )}
                    </div>

                    <div className="space-toolbar-right" style={{position: "relative"}}>
                        <div className="mode-pill-group" role="group" aria-label="AI 협업 편집 모드">
                            <button
                                type="button"
                                className={`mode-pill-btn ${editMode === "editing" ? "active" : ""}`}
                                onClick={() => editorRef.current?.setEditMode("editing")}
                            >
                                <Pencil size={12} /><span>편집</span>
                            </button>
                            <button
                                type="button"
                                className={`mode-pill-btn suggesting ${editMode === "suggesting" ? "active" : ""}`}
                                onClick={() => editorRef.current?.setEditMode("suggesting")}
                            >
                                <GitCompareArrows size={12} /><span>제안</span>
                            </button>
                        </div>
                        <button
                            type="button"
                            className={`space-icon-btn ${commentsOpen ? "active" : ""}`}
                            onClick={() => setCommentsOpen(o => !o)}
                            title="코멘트"
                        >
                            <MessageSquarePlus size={14} />
                            {unresolvedCount > 0 && <span className="comment-badge">{unresolvedCount}</span>}
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${findOpen ? "active" : ""}`}
                            onClick={() => {
                                if (findOpen) handleCloseFind();
                                else {
                                    setFindOpen(true);
                                    setTimeout(() => findInputRef.current?.focus(), 0);
                                }
                            }}
                            title="찾기 (⌘F)"
                        >
                            <Search size={14} />
                        </button>
                        <button
                            type="button"
                            className={`space-btn ${openPopover === "headerFooter" ? "active" : ""}`}
                            onClick={() => setOpenPopover(p => (p === "headerFooter" ? null : "headerFooter"))}
                            title="A4 머리글/바닥글 및 페이지 번호 설정"
                        >
                            <PanelTop size={13} /><span>머리글/바닥글</span>
                        </button>
                        {openPopover === "headerFooter" && renderHeaderFooterPopover({right: 0, top: 38})}
                        <button
                            type="button"
                            className={`space-btn ${focusMode ? "active" : ""}`}
                            onClick={toggleFocusMode}
                            title="집중 모드 (Focus / Zen Mode · Esc로 종료)"
                            aria-pressed={focusMode}
                        >
                            {focusMode ? <Minimize2 size={13} /> : <Maximize2 size={13} />}
                            <span>집중 모드</span>
                        </button>
                        <button
                            type="button"
                            className={`space-btn ${openPopover === "export" ? "active" : ""}`}
                            onClick={() => setOpenPopover(p => (p === "export" ? null : "export"))}
                        >
                            <Download size={13} /><span>내보내기</span>
                        </button>
                        {openPopover === "export" && (
                            <div className="ribbon-popover" style={{right: 0, top: 38, width: 214}}>
                                <div className="popover-label">가져오기 / 내보내기</div>
                                <button type="button" className="popover-menu-btn" onClick={() => docxImportRef.current?.click()}>Word 가져오기 (.docx)</button>
                                <button type="button" className="popover-menu-btn" onClick={() => mdImportRef.current?.click()}>Markdown 가져오기 (.md)</button>
                                <div style={{borderTop: "1px solid #e2e8f0", margin: "4px 0"}} />
                                <button type="button" className="popover-menu-btn" onClick={() => { triggerDownload(`${title}.docx`, documentToDocxBytes(unit.readModel()), "application/vnd.openxmlformats-officedocument.wordprocessingml.document"); setOpenPopover(null); }}>Word 내보내기 (.docx)</button>
                                <button type="button" className="popover-menu-btn" onClick={() => { triggerDownload(`${title}.md`, documentToMarkdown(unit.readModel()), "text/markdown;charset=utf-8"); setOpenPopover(null); }}>Markdown 내보내기 (.md)</button>
                                <button type="button" className="popover-menu-btn" onClick={() => { triggerDownload(`${title}.html`, documentToHtml(unit.readModel(), title), "text/html;charset=utf-8"); setOpenPopover(null); }}>HTML 내보내기 (.html)</button>
                            </div>
                        )}
                        <input ref={mdImportRef} type="file" accept=".md,.markdown,.txt" style={{display: "none"}} onChange={handleMdImportFile} />
                        <input ref={docxImportRef} type="file" accept=".docx" style={{display: "none"}} onChange={handleDocxImportFile} />
                    </div>
                </div>
            ) : (
            <div className="ribbon no-print">
                <div className="ribbon-group">
                    <button
                        type="button"
                        className={`tool-btn ${outlineOpen ? "active" : ""}`}
                        onClick={() => setOutlineOpen(o => !o)}
                        title="문서 개요 (목차) 패널"
                    >
                        <PanelLeft size={15} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.undo()} title="실행 취소 (⌘Z)">
                        <Undo2 size={15} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.redo()} title="다시 실행 (⌘⇧Z)">
                        <Redo2 size={15} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${formatPainterActive ? "active" : ""}`}
                        onClick={() => editorRef.current?.toggleFormatPainter()}
                        title="서식 복사 (Format Painter)"
                    >
                        <Paintbrush size={14} />
                    </button>
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => editorRef.current?.clearFormatting()}
                        title="선택 영역 서식 지우기"
                    >
                        <RemoveFormatting size={14} />
                    </button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <button
                        type="button"
                        className={`tool-btn ${layoutMode === "continuous" ? "active" : ""}`}
                        onClick={() => setLayoutMode("continuous")}
                        title="연속 웹 문서 보기"
                    >
                        <ScrollText size={14} />
                        <span>Web</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${layoutMode === "paged" ? "active" : ""}`}
                        onClick={() => setLayoutMode("paged")}
                        title="페이지 레이아웃 보기"
                    >
                        <BookOpen size={14} />
                        <span>{paperSize.toUpperCase()}</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "headerFooter" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "headerFooter" ? null : "headerFooter"))}
                        title="A4 머리글/바닥글 및 페이지 번호 설정"
                    >
                        <PanelTop size={14} />
                        <span>머리글/바닥글</span>
                    </button>
                    {openPopover === "headerFooter" && renderHeaderFooterPopover({left: 0, top: 34})}
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "page" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "page" ? null : "page"))}
                        title="페이지 설정 및 머리글/바닥글"
                    >
                        <SlidersHorizontal size={14} />
                    </button>
                    {openPopover === "page" && (
                        <div className="ribbon-popover" style={{left: 0, width: 280}}>
                            <div className="popover-label">페이지 설정 & 머리글/바닥글</div>
                            <div className="page-setup-grid">
                                <label>
                                    <span>용지 크기</span>
                                    <select value={paperSize} onChange={e => applyPageSetup({size: e.target.value as PaperSizeKey})}>
                                        {(Object.entries(PAPER_SIZES) as Array<[PaperSizeKey, {label: string}]>).map(([k, v]) => (
                                            <option key={k} value={k}>{v.label}</option>
                                        ))}
                                    </select>
                                </label>
                                <label>
                                    <span>방향</span>
                                    <select value={orientation} onChange={e => applyPageSetup({orientation: e.target.value as "portrait" | "landscape"})}>
                                        <option value="portrait">세로 (Portrait)</option>
                                        <option value="landscape">가로 (Landscape)</option>
                                    </select>
                                </label>
                                <label>
                                    <span>여백</span>
                                    <select value={marginPreset} onChange={e => applyPageSetup({margin: e.target.value as MarginPresetKey})}>
                                        {(Object.entries(MARGIN_PRESETS) as Array<[MarginPresetKey, {label: string}]>).map(([k, v]) => (
                                            <option key={k} value={k}>{v.label}</option>
                                        ))}
                                    </select>
                                </label>
                                <label>
                                    <span>다단 (Columns)</span>
                                    <select value={columns} onChange={e => applyPageSetup({columns: Number(e.target.value) as 1 | 2 | 3})}>
                                        <option value={1}>1단 (기본)</option>
                                        <option value={2}>2단 편집</option>
                                        <option value={3}>3단 편집</option>
                                    </select>
                                </label>
                                <label>
                                    <span>머리글</span>
                                    <input className="popover-input" value={headerText} onChange={e => applyPageSetup({header: e.target.value})} placeholder="BaroCSS Office · Confidential" />
                                </label>
                                <label>
                                    <span>바닥글</span>
                                    <input className="popover-input" value={footerText} onChange={e => applyPageSetup({footer: e.target.value})} placeholder="Q4 Product Strategy" />
                                </label>
                                <label style={{display: "flex", flexDirection: "row", alignItems: "center", justifyContent: "space-between", gridColumn: "1 / -1"}}>
                                    <span>페이지 번호 표시 (1 / N)</span>
                                    <input
                                        type="checkbox"
                                        checked={showPageNumbers}
                                        onChange={e => setShowPageNumbers(e.target.checked)}
                                        style={{accentColor: "#09090b", cursor: "pointer"}}
                                    />
                                </label>
                            </div>
                        </div>
                    )}
                </div>

                <div className="ribbon-group">
                    <button type="button" className={`tool-btn ${activeBlock === "paragraph" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("paragraph")} title="본문">
                        <Pilcrow size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeBlock === "heading1" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("heading1")} title="제목 1">
                        <Heading1 size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeBlock === "heading2" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("heading2")} title="제목 2">
                        <Heading2 size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeBlock === "heading3" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("heading3")} title="제목 3">
                        <Heading3 size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeBlock === "quote" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("quote")} title="인용구">
                        <Quote size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeBlock === "code-block" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("code-block")} title="코드 블록">
                        <SquareCode size={15} />
                    </button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <select
                        className="ribbon-select"
                        title="글꼴"
                        value={typeof activeMarks.fontFamily === "string" ? activeMarks.fontFamily : ""}
                        onChange={e => editorRef.current?.setMarkValue("fontFamily", e.target.value)}
                    >
                        <option value="">기본 고딕</option>
                        <option value="Georgia, 'Noto Serif KR', serif">명조 (Serif)</option>
                        <option value="'JetBrains Mono', ui-monospace, monospace">고정폭 (Mono)</option>
                    </select>
                    <select
                        className="ribbon-select"
                        style={{width: 58}}
                        title="글자 크기"
                        value={typeof activeMarks.fontSize === "number" ? String(activeMarks.fontSize) : "15"}
                        onChange={e => editorRef.current?.setMarkValue("fontSize", Number(e.target.value))}
                    >
                        {[12, 13, 14, 15, 18, 22, 28, 36].map(sz => (
                            <option key={sz} value={sz}>{sz}px</option>
                        ))}
                    </select>
                    <button type="button" className={`tool-btn ${activeMarks.bold ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("bold")} title="굵게 (⌘B)">
                        <Bold size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeMarks.italic ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("italic")} title="기울임 (⌘I)">
                        <Italic size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeMarks.underline ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("underline")} title="밑줄 (⌘U)">
                        <Underline size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeMarks.strike ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("strike")} title="취소선">
                        <Strikethrough size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeMarks.superscript ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("superscript")} title="위첨자">
                        <Superscript size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeMarks.subscript ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("subscript")} title="아래첨자">
                        <Subscript size={15} />
                    </button>
                    <button type="button" className={`tool-btn ${activeMarks.code ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("code")} title="인라인 코드 (⌘E)">
                        <Code size={15} />
                    </button>

                    <button type="button" className={`tool-btn ${openPopover === "color" ? "active" : ""}`} onClick={() => setOpenPopover(p => (p === "color" ? null : "color"))} title="글자 색상">
                        <Palette size={15} style={{color: typeof activeMarks.color === "string" && activeMarks.color ? activeMarks.color : undefined}} />
                    </button>
                    {openPopover === "color" && (
                        <div className="ribbon-popover" style={{left: 110}}>
                            <div className="popover-label">글자 색상</div>
                            <div className="swatch-row">
                                {TEXT_COLORS.map(c => (
                                    <button key={c || "default"} type="button" className="swatch" style={{background: c || "#ffffff"}} title={c || "기본색"} onClick={() => { editorRef.current?.setMarkValue("color", c); setOpenPopover(null); }} />
                                ))}
                            </div>
                        </div>
                    )}

                    <button type="button" className={`tool-btn ${openPopover === "highlight" ? "active" : ""}`} onClick={() => setOpenPopover(p => (p === "highlight" ? null : "highlight"))} title="형광펜 강조">
                        <Highlighter size={15} />
                    </button>
                    {openPopover === "highlight" && (
                        <div className="ribbon-popover" style={{left: 140}}>
                            <div className="popover-label">형광펜</div>
                            <div className="swatch-row">
                                {HIGHLIGHT_COLORS.map(c => (
                                    <button key={c || "none"} type="button" className="swatch" style={{background: c || "#ffffff"}} title={c || "없음"} onClick={() => { editorRef.current?.setMarkValue("highlight", c); setOpenPopover(null); }} />
                                ))}
                            </div>
                        </div>
                    )}

                    <button type="button" className={`tool-btn ${openPopover === "link" ? "active" : ""}`} onClick={() => setOpenPopover(p => (p === "link" ? null : "link"))} title="하이퍼링크 삽입">
                        <Link2 size={15} />
                    </button>
                    {openPopover === "link" && (
                        <div className="ribbon-popover" style={{left: 140, width: 240}}>
                            <div className="popover-label">링크 URL (선택 텍스트에 적용)</div>
                            <div style={{display: "flex", gap: 4}}>
                                <input className="popover-input" value={linkInput} onChange={e => setLinkInput(e.target.value)} placeholder="https://..." />
                                <button type="button" className="btn-xs" onClick={() => { if (/^https?:\/\/\S+$/.test(linkInput.trim())) editorRef.current?.setMarkValue("link", linkInput.trim()); setOpenPopover(null); }}>적용</button>
                            </div>
                        </div>
                    )}
                </div>

                <div className="ribbon-group">
                    <button type="button" className={`tool-btn ${activeStyle.align === "left" ? "active" : ""}`} onClick={() => editorRef.current?.setAlign("left")} title="왼쪽 정렬"><AlignLeft size={15} /></button>
                    <button type="button" className={`tool-btn ${activeStyle.align === "center" ? "active" : ""}`} onClick={() => editorRef.current?.setAlign("center")} title="가운데 정렬"><AlignCenter size={15} /></button>
                    <button type="button" className={`tool-btn ${activeStyle.align === "right" ? "active" : ""}`} onClick={() => editorRef.current?.setAlign("right")} title="오른쪽 정렬"><AlignRight size={15} /></button>
                    <button type="button" className={`tool-btn ${activeStyle.align === "justify" ? "active" : ""}`} onClick={() => editorRef.current?.setAlign("justify")} title="양쪽 정렬"><AlignJustify size={15} /></button>
                    {[1, 1.5, 2].map(sp => (
                        <button key={sp} type="button" className={`tool-btn ${activeStyle.spacing === sp ? "active" : ""}`} onClick={() => editorRef.current?.setSpacing(sp)} title={`줄간격 ${sp}x`}><span>{sp}x</span></button>
                    ))}
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.adjustIndent(-1)} title="내어쓰기 (⇧Tab)"><IndentDecrease size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.adjustIndent(1)} title="들여쓰기 (Tab)"><IndentIncrease size={15} /></button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.toggleList("bullet")} title="글머리 기호 목록"><List size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.toggleList("numbered")} title="번호 매기기 목록"><ListOrdered size={15} /></button>
                    <button type="button" className={`tool-btn ${activeBlock === "task" ? "active" : ""}`} onClick={() => editorRef.current?.setBlockType("task")} title="체크리스트"><ListTodo size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.insertTable(3, 3)} title="3×3 표 삽입"><Table size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.insertCallout("info")} title="콜아웃 박스 삽입"><MessageSquareText size={15} /></button>
                    <button type="button" className={`tool-btn ${openPopover === "image" ? "active" : ""}`} onClick={() => setOpenPopover(p => (p === "image" ? null : "image"))} title="이미지 삽입"><ImagePlus size={15} /></button>
                    {openPopover === "image" && (
                        <div className="ribbon-popover" style={{left: 80, width: 270}}>
                            <div className="popover-label">이미지 블록 삽입 (Figure + Caption)</div>
                            <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                <input className="popover-input" value={imageUrl} onChange={e => setImageUrl(e.target.value)} placeholder="이미지 URL (https://...)" />
                                <input className="popover-input" value={imageCaption} onChange={e => setImageCaption(e.target.value)} placeholder="캡션 설명" />
                                <div style={{display: "flex", gap: 6}}>
                                    <button
                                        type="button"
                                        className="btn-xs"
                                        onClick={() => {
                                            if (imageUrl.trim()) {
                                                editorRef.current?.insertFigureImage(imageUrl.trim(), imageCaption, imageCaption);
                                                setImageUrl("");
                                                setOpenPopover(null);
                                            }
                                        }}
                                    >
                                        URL 삽입
                                    </button>
                                    <button
                                        type="button"
                                        className="btn-xs"
                                        style={{display: "inline-flex", alignItems: "center", gap: 4}}
                                        onClick={() => fileInputRef.current?.click()}
                                    >
                                        <Upload size={11} /> 파일 선택
                                    </button>
                                    <button
                                        type="button"
                                        className="btn-xs"
                                        onClick={() => {
                                            editorRef.current?.insertFigureImage(SAMPLE_DIAGRAM_SVG, "Architecture", imageCaption);
                                            setOpenPopover(null);
                                        }}
                                    >
                                        샘플 도표
                                    </button>
                                </div>
                                <input ref={fileInputRef} type="file" accept="image/*" style={{display: "none"}} onChange={handleImageFile} />
                            </div>
                        </div>
                    )}
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.insertDivider()} title="구분선 삽입"><Minus size={15} /></button>
                    <button type="button" className="tool-btn" onClick={handleInsertTwoColumns} title="2단 컬럼 블록 삽입 (2 Columns)">
                        <Columns2 size={15} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${bindingMenu ? "active" : ""}`}
                        onClick={e => {
                            if (bindingMenu) setBindingMenu(null);
                            else openBindingPicker(e.currentTarget.getBoundingClientRect());
                        }}
                        title="실시간 크로스 유닛 바인딩 삽입 ({{Sheets · Notebook}})"
                    >
                        <Braces size={14} />
                        <span>{"{{ 바인딩"}</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "insert" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "insert" ? null : "insert"))}
                        title="고급 워드 요소 삽입 (2단 컬럼 · 바인딩 · 페이지 나누기 · 목차 · 수식 · 토글 · 각주)"
                    >
                        <Plus size={14} />
                        <span>삽입</span>
                    </button>
                    {openPopover === "insert" && (
                        <div className="ribbon-popover" style={{right: 0, width: 248}}>
                            <div className="popover-label">워드 요소 삽입</div>
                            <button type="button" className="popover-menu-btn" style={{display: "flex", alignItems: "center", gap: 8}} onClick={handleInsertTwoColumns}>
                                <Columns2 size={14} /> 2단 컬럼 (2 Columns)
                            </button>
                            <button
                                type="button"
                                className="popover-menu-btn"
                                style={{display: "flex", alignItems: "center", gap: 8}}
                                onClick={e => openBindingPicker(e.currentTarget.getBoundingClientRect())}
                            >
                                <Braces size={14} /> {"{{ 실시간 바인딩 (Sheets · NB)"}
                            </button>
                            <button type="button" className="popover-menu-btn" style={{display: "flex", alignItems: "center", gap: 8}} onClick={() => { editorRef.current?.insertPageBreak(); setOpenPopover(null); }}>
                                <FilePlus2 size={14} /> 페이지 나누기 (⌘Enter)
                            </button>
                            <button type="button" className="popover-menu-btn" style={{display: "flex", alignItems: "center", gap: 8}} onClick={() => { editorRef.current?.insertToc(); setOpenPopover(null); }}>
                                <ListTree size={14} /> 자동 목차 블록 (TOC)
                            </button>
                            <button type="button" className="popover-menu-btn" style={{display: "flex", alignItems: "center", gap: 8}} onClick={() => { editorRef.current?.insertEquation("\\sum_{i=1}^{n} x_i = \\text{Total}"); setOpenPopover(null); }}>
                                <Sigma size={14} /> 수식 블록 (LaTeX)
                            </button>
                            <button type="button" className="popover-menu-btn" style={{display: "flex", alignItems: "center", gap: 8}} onClick={() => { editorRef.current?.insertToggle(); setOpenPopover(null); }}>
                                <ChevronRightSquare size={14} /> 접이식 토글 섹션
                            </button>
                            <div style={{borderTop: "1px solid #e2e8f0", margin: "6px 0", paddingTop: 6}}>
                                <div className="popover-label" style={{marginBottom: 4}}>스마트 칩 (@멘션 · 날짜)</div>
                                <div style={{display: "flex", gap: 4, flexWrap: "wrap"}}>
                                    <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 3}} onClick={() => { editorRef.current?.insertMention("user", "Owner"); setOpenPopover(null); }}>
                                        <AtSign size={11} /> @Owner
                                    </button>
                                    <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 3}} onClick={() => { editorRef.current?.insertMention("agent", "Antigravity AI"); setOpenPopover(null); }}>
                                        <Sparkles size={11} /> @AI
                                    </button>
                                    <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 3}} onClick={() => { editorRef.current?.insertMention("date", new Date().toISOString().slice(0, 10)); setOpenPopover(null); }}>
                                        <Calendar size={11} /> 오늘 날짜
                                    </button>
                                </div>
                            </div>
                            <div style={{borderTop: "1px solid #e2e8f0", margin: "8px 0 6px", paddingTop: 6}}>
                                <div className="popover-label" style={{marginBottom: 4}}>각주(Footnote) 삽입</div>
                                <div style={{display: "flex", gap: 4}}>
                                    <input className="popover-input" value={footnoteDraft} onChange={e => setFootnoteDraft(e.target.value)} placeholder="각주 설명 입력..." />
                                    <button
                                        type="button"
                                        className="btn-xs"
                                        onClick={() => {
                                            if (footnoteDraft.trim()) {
                                                editorRef.current?.insertFootnote(footnoteDraft);
                                                setFootnoteDraft("");
                                                setOpenPopover(null);
                                            }
                                        }}
                                    >
                                        <Asterisk size={11} />
                                    </button>
                                </div>
                            </div>
                        </div>
                    )}
                </div>

                <div className="ribbon-group" style={{marginLeft: "auto", position: "relative"}}>
                    <div className="mode-pill" role="group" aria-label="문서 편집 모드">
                        <button
                            type="button"
                            className={`mode-pill-btn ${editMode === "editing" ? "active" : ""}`}
                            onClick={() => editorRef.current?.setEditMode("editing")}
                            title="직접 편집 모드"
                        >
                            <Pencil size={12} />
                            <span>편집</span>
                        </button>
                        <button
                            type="button"
                            className={`mode-pill-btn suggest ${editMode === "suggesting" ? "active" : ""}`}
                            onClick={() => editorRef.current?.setEditMode("suggesting")}
                            title="제안 모드 (변경 내용 추적 / Track Changes)"
                        >
                            <GitCompareArrows size={12} />
                            <span>제안</span>
                        </button>
                        <button
                            type="button"
                            className={`mode-pill-btn ${editMode === "viewing" ? "active" : ""}`}
                            onClick={() => editorRef.current?.setEditMode("viewing")}
                            title="열람 전용 모드 (읽기 전용)"
                        >
                            <Eye size={12} />
                            <span>열람</span>
                        </button>
                    </div>
                    <button
                        type="button"
                        className={`tool-btn ${commentsOpen ? "active" : ""}`}
                        onClick={() => setCommentsOpen(o => !o)}
                        title="코멘트 패널 (CRDT 앵커)"
                    >
                        <MessageSquarePlus size={15} />
                        {unresolvedCount > 0 && <span className="comment-badge">{unresolvedCount}</span>}
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${findOpen ? "active" : ""}`}
                        onClick={() => {
                            if (findOpen) handleCloseFind();
                            else {
                                setFindOpen(true);
                                setTimeout(() => findInputRef.current?.focus(), 0);
                            }
                        }}
                        title="찾기 및 바꾸기 (⌘F)"
                    >
                        <Search size={15} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "export" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "export" ? null : "export"))}
                        title="내보내기 (Markdown / HTML)"
                    >
                        <Download size={15} />
                    </button>
                    {openPopover === "export" && (
                        <div className="ribbon-popover" style={{right: 0, width: 214}}>
                            <div className="popover-label">가져오기 / 내보내기</div>
                            <button type="button" className="popover-menu-btn" onClick={() => docxImportRef.current?.click()}>
                                Word 문서 가져오기 (.docx)
                            </button>
                            <button type="button" className="popover-menu-btn" onClick={() => mdImportRef.current?.click()}>
                                Markdown 가져오기 (.md)
                            </button>
                            <div style={{borderTop: "1px solid #e2e8f0", margin: "4px 0"}} />
                            <button
                                type="button"
                                className="popover-menu-btn"
                                onClick={() => {
                                    triggerDownload(
                                        `${title}.docx`,
                                        documentToDocxBytes(unit.readModel()),
                                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    );
                                    setOpenPopover(null);
                                }}
                            >
                                Word 문서 내보내기 (.docx)
                            </button>
                            <button type="button" className="popover-menu-btn" onClick={() => { triggerDownload(`${title}.md`, documentToMarkdown(unit.readModel()), "text/markdown;charset=utf-8"); setOpenPopover(null); }}>
                                Markdown 내보내기 (.md)
                            </button>
                            <button type="button" className="popover-menu-btn" onClick={() => { triggerDownload(`${title}.html`, documentToHtml(unit.readModel(), title), "text/html;charset=utf-8"); setOpenPopover(null); }}>
                                HTML 내보내기 (.html)
                            </button>
                        </div>
                    )}
                    <input ref={mdImportRef} type="file" accept=".md,.markdown,.txt" style={{display: "none"}} onChange={handleMdImportFile} />
                    <input ref={docxImportRef} type="file" accept=".docx" style={{display: "none"}} onChange={handleDocxImportFile} />
                    <button
                        type="button"
                        className={`tool-btn ${focusMode ? "active" : ""}`}
                        onClick={toggleFocusMode}
                        title="집중 모드 (Focus / Zen Mode · Esc로 종료)"
                        aria-pressed={focusMode}
                    >
                        {focusMode ? <Minimize2 size={14} /> : <Maximize2 size={14} />}
                        <span>집중 모드</span>
                    </button>
                    <button type="button" className="tool-btn" onClick={() => window.print()} title="인쇄 / PDF 저장">
                        <Printer size={15} />
                    </button>
                </div>
            </div>
            ))}

            {/* Track Changes / Viewing Mode Banner */}
            {!focusMode && (editMode === "suggesting" || suggestionCount > 0 || editMode === "viewing") && (
                <div className={`track-changes-bar no-print ${editMode === "viewing" ? "viewing" : ""}`}>
                    {editMode === "viewing" ? (
                        <>
                            <span className="track-changes-badge">
                                <Eye size={13} /> 열람 전용 모드 — 문서 편집이 잠겨 있습니다
                            </span>
                            <button type="button" className="btn-xs" onClick={() => editorRef.current?.setEditMode("editing")}>
                                편집 모드로 전환
                            </button>
                        </>
                    ) : (
                        <>
                            <span className="track-changes-badge">
                                <GitCompareArrows size={13} />
                                {editMode === "suggesting"
                                    ? "제안 모드 (Track Changes) 활성 — 입력은 초록 밑줄, 삭제는 빨간 취소선으로 기록됩니다"
                                    : "검토 대기 중인 제안 변경 사항이 있습니다"}
                                {suggestionCount > 0 && ` · 제안 ${suggestionCount}건`}
                            </span>
                            {suggestionCount > 0 && (
                                <div style={{display: "inline-flex", gap: 6, marginLeft: "auto"}}>
                                    <button
                                        type="button"
                                        className="btn-xs btn-accept"
                                        style={{display: "inline-flex", alignItems: "center", gap: 4}}
                                        onClick={() => editorRef.current?.acceptAllSuggestions()}
                                    >
                                        <Check size={12} /> 모두 수락
                                    </button>
                                    <button
                                        type="button"
                                        className="btn-xs btn-reject"
                                        style={{display: "inline-flex", alignItems: "center", gap: 4}}
                                        onClick={() => editorRef.current?.rejectAllSuggestions()}
                                    >
                                        <X size={12} /> 모두 거절
                                    </button>
                                </div>
                            )}
                        </>
                    )}
                </div>
            )}

            {/* Contextual Table Editing Bar */}
            {!focusMode && activeTable && (
                <div className="table-context-bar no-print">
                    <span className="table-ctx-badge">
                        표 편집 · 행 {activeTable.rowIndex + 1}/{activeTable.rows}, 열 {activeTable.colIndex + 1}/{activeTable.cols}
                        {(activeTable.colspan > 1 || activeTable.rowspan > 1) && ` (${activeTable.colspan}×${activeTable.rowspan} 병합)`}
                    </span>
                    <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={() => editorRef.current?.insertTableRowAfter()}>
                        <Rows3 size={12} /> + 행
                    </button>
                    <button type="button" className="btn-xs" onClick={() => editorRef.current?.deleteTableRow()}>행 삭제</button>
                    <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={() => editorRef.current?.insertTableColumnAfter()}>
                        <Columns3 size={12} /> + 열
                    </button>
                    <button type="button" className="btn-xs" onClick={() => editorRef.current?.deleteTableColumn()}>열 삭제</button>
                    <span style={{width: 1, height: 16, background: "#cbd5e1", margin: "0 2px"}} />
                    <button
                        type="button"
                        className="btn-xs"
                        disabled={!activeTable.canMergeRight}
                        style={{display: "inline-flex", alignItems: "center", gap: 3, opacity: activeTable.canMergeRight ? 1 : 0.45}}
                        onClick={() => editorRef.current?.mergeTableCellRight()}
                        title="오른쪽 셀과 병합 (colspan)"
                    >
                        <Merge size={12} /> 우측 병합
                    </button>
                    <button
                        type="button"
                        className="btn-xs"
                        disabled={!activeTable.canMergeDown}
                        style={{display: "inline-flex", alignItems: "center", gap: 3, opacity: activeTable.canMergeDown ? 1 : 0.45}}
                        onClick={() => editorRef.current?.mergeTableCellDown()}
                        title="아래쪽 셀과 병합 (rowspan)"
                    >
                        <Merge size={12} style={{transform: "rotate(90deg)"}} /> 하단 병합
                    </button>
                    <button
                        type="button"
                        className="btn-xs"
                        disabled={!activeTable.canSplit}
                        style={{display: "inline-flex", alignItems: "center", gap: 3, opacity: activeTable.canSplit ? 1 : 0.45}}
                        onClick={() => editorRef.current?.splitTableCell()}
                        title="병합된 셀 분할"
                    >
                        <Split size={12} /> 셀 분할
                    </button>
                    <span style={{fontSize: 11, color: "#64748b", marginLeft: 4}}>셀 배경:</span>
                    <div style={{display: "inline-flex", gap: 4}}>
                        {CELL_BG_COLORS.map(c => (
                            <button key={c || "clear"} type="button" className="swatch" style={{width: 18, height: 18, background: c || "#ffffff"}} title={c || "없음"} onClick={() => editorRef.current?.setTableCellBackground(c)} />
                        ))}
                    </div>
                    <button type="button" className="btn-xs" style={{marginLeft: "auto", color: "#dc2626", display: "inline-flex", alignItems: "center", gap: 3}} onClick={() => editorRef.current?.deleteActiveTable()}>
                        <Trash2 size={12} /> 표 삭제
                    </button>
                </div>
            )}

            {/* Find & Replace Bar */}
            {findOpen && (
                <div className="find-bar no-print">
                    <Search size={14} style={{color: "#64748b"}} />
                    <input ref={findInputRef} className="find-input" value={findQuery} onChange={e => handleFindChange(e.target.value)} onKeyDown={e => { if (e.key === "Enter") editorRef.current?.stepFindMatch(e.shiftKey ? -1 : 1); }} placeholder="문서 내 찾기..." />
                    <span className="find-count">{stats && stats.findMatchCount > 0 ? `${stats.activeFindIndex + 1} / ${stats.findMatchCount}` : "0 / 0"}</span>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.stepFindMatch(-1)} title="이전 항목"><ChevronUp size={14} /></button>
                    <button type="button" className="tool-btn" onClick={() => editorRef.current?.stepFindMatch(1)} title="다음 항목"><ChevronDown size={14} /></button>
                    <span style={{color: "#cbd5e1"}}>|</span>
                    <input className="find-input" value={replaceText} onChange={e => setReplaceText(e.target.value)} placeholder="바꿀 내용..." />
                    <button type="button" className="btn-xs" onClick={() => editorRef.current?.replaceCurrentMatch(replaceText)}>바꾸기</button>
                    <button type="button" className="btn-xs" onClick={() => editorRef.current?.replaceAllMatches(replaceText)}>모두 바꾸기</button>
                    <button type="button" className="tool-btn" onClick={handleCloseFind} title="닫기 (Esc)"><X size={14} /></button>
                </div>
            )}

            {/* Word Horizontal Ruler */}
            {!focusMode && layoutMode === "paged" && (
                <div className="word-ruler-bar no-print" aria-label="Word page ruler">
                    <div className="word-ruler-track" style={{width: `${currentPageCfg.widthPx * zoom}px`}}>
                        <div className="word-ruler-margin-left" style={{width: `${currentPageCfg.marginLeftPx * zoom}px`}} />
                        <div className="word-ruler-margin-right" style={{width: `${currentPageCfg.marginRightPx * zoom}px`}} />
                        <div className="word-ruler-ticks" style={{inset: `0 ${currentPageCfg.marginRightPx * zoom}px`}}>
                            {Array.from({length: 17}, (_, cm) => (
                                <span key={cm}>{cm}</span>
                            ))}
                        </div>
                        <div
                            className="word-ruler-indent"
                            style={{left: `${(currentPageCfg.marginLeftPx + activeStyle.indent * 24) * zoom}px`}}
                            title={`문단 들여쓰기: ${activeStyle.indent}`}
                        />
                    </div>
                </div>
            )}

            {/* Main Body: Outline TOC | Word Page Canvas | Optional Comments Drawer */}
            <div className="doc-workspace-body">
                {!focusMode && outlineOpen && (
                    <aside className="doc-outline-pane no-print" aria-label={leftTab === "wiki" ? "오피스 위키" : "문서 개요"}>
                        <div
                            className="wiki-left-tabs"
                            style={{
                                display: "block",
                                padding: "0 0 10px",
                                marginBottom: 10,
                                borderBottom: "1px solid var(--ds-border)",
                            }}
                        >
                            <SegmentedControl
                                fullWidth
                                ariaLabel="문서 개요 및 위키 전환"
                                value={leftTab}
                                onChange={setLeftTab}
                                options={[
                                    {value: "outline", label: "목차"},
                                    {
                                        value: "wiki",
                                        label: "위키",
                                        badge: wikiGraph ? wikiGraph.totalPages : undefined,
                                    },
                                ]}
                            />
                        </div>

                        {leftTab === "outline" ? (
                            outline.length === 0 ? (
                                <div className="doc-outline-empty">H1~H3 제목을 추가하면 목차가 자동으로 구성됩니다.</div>
                            ) : (
                                <nav className="doc-outline-list">
                                    {outline.map(item => (
                                        <button
                                            key={`${item.blockIndex}-${item.text}`}
                                            type="button"
                                            className={`doc-outline-item level-${item.level} ${stats?.cursor.blockIndex === item.blockIndex ? "active" : ""}`}
                                            onClick={() => editorRef.current?.scrollToBlock(item.blockIndex)}
                                        >
                                            {item.text}
                                        </button>
                                    ))}
                                </nav>
                            )
                        ) : (
                            <div className="wiki-pane-body">
                                {onCreateWikiPage && (
                                    <div className="wiki-create-row">
                                        <input
                                            type="text"
                                            className="wiki-create-input"
                                            value={newWikiTitle}
                                            onChange={e => setNewWikiTitle(e.target.value)}
                                            placeholder="새 위키 페이지 제목..."
                                            onKeyDown={e => {
                                                if (e.key === "Enter" && newWikiTitle.trim()) {
                                                    onCreateWikiPage(newWikiTitle.trim(), title);
                                                    setNewWikiTitle("");
                                                }
                                            }}
                                        />
                                        <button
                                            type="button"
                                            className="btn-xs"
                                            onClick={() => {
                                                if (!newWikiTitle.trim()) return;
                                                onCreateWikiPage(newWikiTitle.trim(), title);
                                                setNewWikiTitle("");
                                            }}
                                        >
                                            추가
                                        </button>
                                    </div>
                                )}

                                <div className="wiki-section-label">페이지 트리</div>
                                <nav className="wiki-tree-list">
                                    {(() => {
                                        const pages = wikiGraph?.pages ?? [];
                                        const roots = pages.filter(p => !p.parentId);
                                        const byParent = new Map<string, typeof pages>();
                                        for (const p of pages) {
                                            if (p.parentId) {
                                                const arr = byParent.get(p.parentId) ?? [];
                                                arr.push(p);
                                                byParent.set(p.parentId, arr);
                                            }
                                        }
                                        const ordered: Array<{page: (typeof pages)[number]; depth: number}> = [];
                                        const visited = new Set<string>();
                                        const walk = (p: (typeof pages)[number], depth: number) => {
                                            if (visited.has(p.unitId)) return;
                                            visited.add(p.unitId);
                                            ordered.push({page: p, depth});
                                            for (const child of byParent.get(p.unitId) ?? []) walk(child, depth + 1);
                                        };
                                        for (const r of roots) walk(r, 0);
                                        for (const p of pages) if (!visited.has(p.unitId)) walk(p, 0);

                                        return ordered.map(({page: wp, depth}) => (
                                            <button
                                                key={wp.unitId}
                                                type="button"
                                                className={`wiki-tree-item ${wp.unitId === unit.id ? "active" : ""}`}
                                                style={{paddingLeft: 10 + depth * 14}}
                                                onClick={() => onJumpToUnit?.("doc", wp.unitId)}
                                            >
                                                <span className="wiki-tree-dot">{depth > 0 ? "└" : "•"}</span>
                                                <span className="wiki-tree-title">{wp.title}</span>
                                                {wp.backlinks.length > 0 && (
                                                    <span className="wiki-tree-badge">{wp.backlinks.length}</span>
                                                )}
                                            </button>
                                        ));
                                    })()}
                                </nav>

                                {(() => {
                                    const current = wikiGraph?.pages.find(p => p.unitId === unit.id);
                                    if (!current) return null;
                                    return (
                                        <>
                                            <div className="wiki-section-label" style={{marginTop: 14}}>
                                                백링크 ({current.backlinks.length})
                                            </div>
                                            {current.backlinks.length === 0 ? (
                                                <div className="doc-outline-empty" style={{padding: "4px 6px"}}>
                                                    다른 문서에서 <code>{`[[${current.title}]]`}</code>를 언급하면 이곳에 자동 표시됩니다.
                                                </div>
                                            ) : (
                                                <div className="wiki-backlinks">
                                                    {current.backlinks.map((bl, idx) => (
                                                        <button
                                                            key={`${bl.fromUnitId}-${idx}`}
                                                            type="button"
                                                            className="wiki-backlink-card"
                                                            onClick={() => onJumpToUnit?.("doc", bl.fromUnitId)}
                                                        >
                                                            <strong>{bl.fromTitle}</strong>
                                                            <span>{bl.snippet}</span>
                                                        </button>
                                                    ))}
                                                </div>
                                            )}

                                            {current.outgoingLinks.length > 0 && (
                                                <>
                                                    <div className="wiki-section-label" style={{marginTop: 14}}>
                                                        연결된 [[링크]] ({current.outgoingLinks.length})
                                                    </div>
                                                    <div className="wiki-outlinks">
                                                        {current.outgoingLinks.map(lk => (
                                                            <button
                                                                key={lk.raw}
                                                                type="button"
                                                                className={`wiki-outlink-pill ${lk.targetUnitId ? "" : "broken"}`}
                                                                onClick={() => {
                                                                    if (lk.targetUnitId) onJumpToUnit?.("doc", lk.targetUnitId);
                                                                    else onCreateWikiPage?.(lk.raw, current.title);
                                                                }}
                                                                title={lk.targetUnitId ? "해당 위키 페이지로 이동" : "없는 페이지 — 클릭해 새로 생성"}
                                                            >
                                                                {lk.targetUnitId ? `[[${lk.targetTitle}]]` : `+ [[${lk.raw}]] 생성`}
                                                            </button>
                                                        ))}
                                                    </div>
                                                </>
                                            )}
                                        </>
                                    );
                                })()}
                            </div>
                        )}
                    </aside>
                )}

                <div
                    className="stage-scroll"
                    onDragOver={handleStageDragOver}
                    onDrop={handleStageDrop}
                    onPasteCapture={handleEditorPaste}
                >
                    {pendingProposals.map(proposal => {
                        if (proposal.preview.kind !== "tree") return null;
                        const hunks = computeProposalDiff(proposal.preview.before, proposal.preview.after);
                        return (
                            <div key={proposal.id} className="proposal-banner no-print" data-proposal-id={proposal.id}>
                                <div className="proposal-header">
                                    <div className="proposal-title" style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                        <Sparkles size={15} />
                                        <span>AI Proposal ({proposal.id}) · {proposal.rationale}</span>
                                    </div>
                                    <div className="proposal-actions">
                                        <button type="button" className="btn-reject" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={() => onRejectProposal(proposal.id)}>
                                            <X size={13} /><span>거절</span>
                                        </button>
                                        <button type="button" className="btn-approve" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={() => onApproveProposal(proposal.id)}>
                                            <Check size={13} /><span>승인 및 반영</span>
                                        </button>
                                    </div>
                                </div>
                                {hunks.map(hunk => (
                                    <div key={`${proposal.id}-${hunk.index}`} className="diff-hunk">
                                        {hunk.segments.map((seg, idx) =>
                                            seg.kind === "delete" ? <span key={idx} className="diff-del">{seg.text}</span>
                                            : seg.kind === "insert" ? <span key={idx} className="diff-ins">{seg.text}</span>
                                            : <span key={idx}>{seg.text}</span>,
                                        )}
                                    </div>
                                ))}
                            </div>
                        );
                    })}

                    <div style={{transform: `scale(${zoom})`, transformOrigin: "top center"}}>
                        <div ref={mountRef} />
                    </div>
                </div>

                {/* Collapsible CRDT Token-Anchored Comments Drawer */}
                {!focusMode && commentsOpen && (
                    <aside className="doc-comments-pane no-print" aria-label="문서 코멘트">
                        <div className="doc-comments-header">
                            <span>코멘트 ({unresolvedCount})</span>
                            <button type="button" className="tool-btn" onClick={() => setCommentsOpen(false)}><X size={14} /></button>
                        </div>

                        <form className="comment-form" onSubmit={handleAddComment}>
                            <div style={{display: "flex", flexWrap: "wrap", gap: 4, marginBottom: 4}}>
                                {["@writer-agent", "@finance-agent", "@reviewer-agent"].map(tag => (
                                    <button
                                        key={tag}
                                        type="button"
                                        className="btn-xs"
                                        style={{fontSize: 10.5, fontFamily: "ui-monospace, Menlo, monospace"}}
                                        onClick={() => setCommentDraft(prev => (prev.includes(tag) ? prev : `${tag} ${prev}`))}
                                    >
                                        {tag}
                                    </button>
                                ))}
                                {workspace && (
                                    <button
                                        type="button"
                                        className="btn-xs"
                                        style={{fontSize: 10.5, marginLeft: "auto"}}
                                        title="현재 커서 아래에 라이브 시트 미니표(sheet-q4-rev!A1:D5) 임베드"
                                        onClick={() => {
                                            const firstSheet = workspace.listUnits().find(u => u.kind === "sheet");
                                            if (firstSheet) {
                                                editorRef.current?.insertSheetEmbed(firstSheet.id, "A1:D5", `${firstSheet.title} (라이브)`);
                                            }
                                        }}
                                    >
                                        ⚡ 시트 표 임베드
                                    </button>
                                )}
                            </div>
                            <textarea
                                className="comment-textarea"
                                value={commentDraft}
                                onChange={e => setCommentDraft(e.target.value)}
                                placeholder="텍스트 선택 후 코멘트 또는 @agent 핸드오프 요청..."
                            />
                            <button type="submit" className="btn-xs" style={{alignSelf: "flex-end", background: "#09090b", color: "#fff", borderColor: "#09090b"}}>
                                코멘트 등록
                            </button>
                        </form>

                        <div className="comment-list">
                            {comments.length === 0 ? (
                                <div className="doc-outline-empty">등록된 코멘트가 없습니다. 본문을 선택하고 코멘트를 남겨보세요.</div>
                            ) : (
                                comments.map(c => (
                                    <div key={c.id} className={`comment-card ${c.resolved ? "resolved" : ""}`} onClick={() => editorRef.current?.focusComment(c.id)}>
                                        <div className="comment-meta">
                                            <strong>{c.author}</strong>
                                            <span>{c.createdAt}</span>
                                        </div>
                                        <div className="comment-quote">“{c.quote}”</div>
                                        <div className="comment-text">{c.text}</div>
                                        <div className="comment-actions" onClick={e => e.stopPropagation()}>
                                            <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 3}} onClick={() => editorRef.current?.toggleResolveComment(c.id)}>
                                                <CheckCircle2 size={11} /> {c.resolved ? "다시 열기" : "해결"}
                                            </button>
                                            <button type="button" className="btn-xs" style={{color: "#dc2626"}} onClick={() => editorRef.current?.deleteComment(c.id)}>
                                                삭제
                                            </button>
                                        </div>
                                    </div>
                                ))
                            )}
                        </div>
                    </aside>
                )}
            </div>

            {/* Notion-style Block Gutter Handle (+ insert below & ⋮⋮ HTML5 drag/action menu) */}
            {hoveredBlock && editMode === "editing" && (
                <div
                    className={`doc-block-gutter no-print ${blockDrag ? "is-dragging" : ""}`}
                    style={{left: hoveredBlock.left, top: hoveredBlock.top}}
                >
                    <button
                        type="button"
                        className="doc-gutter-btn"
                        title="아래에 새 블록 추가"
                        aria-label="아래에 새 블록 추가"
                        onMouseDown={e => e.preventDefault()}
                        onClick={() => {
                            editorRef.current?.insertBlockBelow(hoveredBlock.index);
                            setBlockMenu(null);
                        }}
                    >
                        <Plus size={13} />
                    </button>
                    <button
                        type="button"
                        className="doc-gutter-btn doc-gutter-grip"
                        draggable
                        title="드래그하여 순서 변경 · 클릭하여 블록 메뉴 열기"
                        aria-label="블록 메뉴 및 드래그 순서 변경"
                        onDragStart={e => handleBlockDragStart(e, hoveredBlock.index)}
                        onDragEnd={handleBlockDragEnd}
                        onClick={e => handleBlockGripClick(e, hoveredBlock.index, hoveredBlock.type)}
                    >
                        <GripVertical size={13} />
                    </button>
                </div>
            )}

            {/* Drag-to-Reorder Drop Indicator Line (2px solid #09090b) */}
            {blockDrag && (
                <div
                    className="doc-drop-indicator doc-drop-indicator-mono no-print"
                    data-placement={blockDrag.placement}
                    style={{
                        left: blockDrag.lineLeft,
                        top: blockDrag.lineY,
                        width: blockDrag.lineWidth,
                    }}
                />
            )}

            {/* Block Action Menu Popover */}
            {blockMenu && (
                <div
                    className="doc-block-menu no-print"
                    style={{left: blockMenu.x, top: blockMenu.y}}
                    role="menu"
                    aria-label="블록 작업 메뉴"
                    onMouseDown={e => e.preventDefault()}
                >
                    <div className="popover-label">블록 전환</div>
                    <div className="doc-block-turn-grid">
                        {[
                            {type: "paragraph", label: "본문", icon: Pilcrow},
                            {type: "heading1", label: "제목 1", icon: Heading1},
                            {type: "heading2", label: "제목 2", icon: Heading2},
                            {type: "heading3", label: "제목 3", icon: Heading3},
                            {type: "task", label: "할 일", icon: ListTodo},
                            {type: "quote", label: "인용", icon: Quote},
                            {type: "code-block", label: "코드", icon: SquareCode},
                            {type: "callout", label: "콜아웃", icon: Sparkles},
                        ].map(item => {
                            const Icon = item.icon;
                            return (
                                <button
                                    key={item.type}
                                    type="button"
                                    className={`doc-block-turn-btn ${blockMenu.type === item.type ? "active" : ""}`}
                                    onClick={() => {
                                        editorRef.current?.convertBlockType(blockMenu.index, item.type);
                                        setBlockMenu(null);
                                    }}
                                >
                                    <Icon size={12} /> {item.label}
                                </button>
                            );
                        })}
                    </div>
                    <div className="doc-block-menu-sep" />
                    <button
                        type="button"
                        className="doc-block-menu-item"
                        onClick={() => {
                            editorRef.current?.moveBlock(blockMenu.index, blockMenu.index - 1);
                            setBlockMenu(null);
                        }}
                    >
                        <ArrowUp size={13} /> 위로 이동
                    </button>
                    <button
                        type="button"
                        className="doc-block-menu-item"
                        onClick={() => {
                            editorRef.current?.moveBlock(blockMenu.index, blockMenu.index + 1);
                            setBlockMenu(null);
                        }}
                    >
                        <ArrowDown size={13} /> 아래로 이동
                    </button>
                    <button
                        type="button"
                        className="doc-block-menu-item"
                        onClick={() => {
                            editorRef.current?.duplicateBlock(blockMenu.index);
                            setBlockMenu(null);
                        }}
                    >
                        <Copy size={13} /> 블록 복제
                    </button>
                    <button
                        type="button"
                        className="doc-block-menu-item danger"
                        onClick={() => {
                            editorRef.current?.deleteBlock(blockMenu.index);
                            setBlockMenu(null);
                            setHoveredBlock(null);
                        }}
                    >
                        <Trash2 size={13} /> 블록 삭제
                    </button>
                </div>
            )}

            {/* Inline Hyperlink Click-to-Inspect / Edit Popover */}
            {activeLink && (
                <div
                    className="doc-link-popover no-print"
                    style={{left: activeLink.x, top: activeLink.y}}
                    role="dialog"
                    aria-label="하이퍼링크 편집"
                >
                    <div className="binding-insp-head">
                        <span style={{display: "inline-flex", alignItems: "center", gap: 5, fontWeight: 700, fontSize: 12, color: "#1d4ed8"}}>
                            <Link2 size={13} /> 링크 편집
                        </span>
                        <div style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                            <a
                                href={activeLink.url}
                                target="_blank"
                                rel="noreferrer"
                                className="tool-btn"
                                style={{padding: 3, color: "#2563eb"}}
                                title="새 탭에서 열기"
                            >
                                <ExternalLink size={12} />
                            </a>
                            <button type="button" className="tool-btn" style={{padding: 2}} onClick={() => setActiveLink(null)}>
                                <X size={13} />
                            </button>
                        </div>
                    </div>
                    <form
                        className="doc-link-form"
                        onSubmit={e => {
                            e.preventDefault();
                            editorRef.current?.updateLinkSpan(activeLink.nodePath, activeLink.start, activeLink.end, activeLink.draftUrl);
                            setActiveLink(null);
                        }}
                    >
                        <input
                            className="doc-link-input"
                            value={activeLink.draftUrl}
                            onChange={e => setActiveLink(prev => (prev ? {...prev, draftUrl: e.target.value} : null))}
                            placeholder="https://example.com"
                            autoFocus
                        />
                        <div className="binding-insp-actions">
                            <button
                                type="button"
                                className="btn-xs"
                                style={{display: "inline-flex", alignItems: "center", gap: 4, color: "#dc2626"}}
                                onClick={() => {
                                    editorRef.current?.updateLinkSpan(activeLink.nodePath, activeLink.start, activeLink.end, "");
                                    setActiveLink(null);
                                }}
                            >
                                <Unlink size={11} /> 링크 해제
                            </button>
                            <button type="submit" className="btn-xs btn-accept">
                                저장
                            </button>
                        </div>
                    </form>
                </div>
            )}

            {/* Per-Hunk Track Changes Accept / Reject Popover */}
            {activeSuggestion && (
                <div
                    className="doc-suggestion-popover no-print"
                    style={{left: activeSuggestion.x, top: activeSuggestion.y}}
                    role="dialog"
                    aria-label="제안 변경 검토"
                >
                    <div className="binding-insp-head">
                        <span
                            className={`doc-sug-badge ${activeSuggestion.kind}`}
                        >
                            {activeSuggestion.kind === "insert" ? "제안된 삽입" : "제안된 삭제"}
                        </span>
                        <button type="button" className="tool-btn" style={{padding: 2}} onClick={() => setActiveSuggestion(null)}>
                            <X size={13} />
                        </button>
                    </div>
                    <div className="doc-sug-quote">“{activeSuggestion.text.slice(0, 80)}”</div>
                    <div className="binding-insp-actions">
                        <button
                            type="button"
                            className="btn-xs"
                            style={{display: "inline-flex", alignItems: "center", gap: 4, color: "#dc2626"}}
                            onClick={() => {
                                editorRef.current?.resolveSuggestionAt(activeSuggestion.nodePath, activeSuggestion.offset, "reject");
                                setActiveSuggestion(null);
                            }}
                        >
                            <X size={11} /> 거절
                        </button>
                        <button
                            type="button"
                            className="btn-xs btn-accept"
                            style={{display: "inline-flex", alignItems: "center", gap: 4}}
                            onClick={() => {
                                editorRef.current?.resolveSuggestionAt(activeSuggestion.nodePath, activeSuggestion.offset, "accept");
                                setActiveSuggestion(null);
                            }}
                        >
                            <Check size={11} /> 수락
                        </button>
                    </div>
                </div>
            )}

            {/* Live Binding Click-to-Inspect Popover */}
            {activeBinding && (
                <div
                    className="binding-inspector-popover no-print"
                    style={{left: activeBinding.x, top: activeBinding.y}}
                    role="dialog"
                    aria-label="실시간 시트 바인딩 정보"
                >
                    <div className="binding-insp-head">
                        <span style={{display: "inline-flex", alignItems: "center", gap: 5, fontWeight: 700, fontSize: 12, color: "var(--ds-primary)"}}>
                            <Database size={13} /> {activeBinding.sheetId}!{activeBinding.cellRef}
                        </span>
                        <button type="button" className="tool-btn" style={{padding: 2}} onClick={() => setActiveBinding(null)}><X size={13} /></button>
                    </div>
                    <div className="binding-insp-val">{activeBinding.value}</div>
                    {activeBinding.formula && (
                        <div className="binding-insp-formula">수식: <code>{activeBinding.formula}</code></div>
                    )}
                    <div className="binding-insp-actions">
                        {onSyncBindings && (
                            <button
                                type="button"
                                className="btn-xs"
                                style={{display: "inline-flex", alignItems: "center", gap: 4}}
                                onClick={() => {
                                    onSyncBindings();
                                    setActiveBinding(null);
                                }}
                            >
                                <RefreshCw size={11} /> 재동기화
                            </button>
                        )}
                        {onJumpToUnit && (
                            <button
                                type="button"
                                className="btn-xs btn-accept"
                                style={{display: "inline-flex", alignItems: "center", gap: 4}}
                                onClick={() => {
                                    setActiveBinding(null);
                                    onJumpToUnit("sheet", activeBinding.sheetId);
                                }}
                            >
                                시트로 이동 ↗
                            </button>
                        )}
                    </div>
                </div>
            )}

            {/* Floating Selection Bubble Toolbar (AI Space / Modern Editorial UX) */}
            {selectionBubble && !slashMenu && !bindingMenu && (
                <div
                    className="doc-selection-bubble no-print"
                    style={{left: selectionBubble.x, top: selectionBubble.y}}
                    role="toolbar"
                    aria-label="선택 텍스트 빠른 서식"
                    onMouseDown={e => {
                        if ((e.target as HTMLElement).tagName !== "INPUT") e.preventDefault();
                    }}
                >
                    {bubbleLinkMode ? (
                        <form
                            style={{display: "inline-flex", alignItems: "center", gap: 4}}
                            onSubmit={e => {
                                e.preventDefault();
                                const url = bubbleLinkUrl.trim();
                                if (url) {
                                    editorRef.current?.setMarkValue("link", /^https?:\/\//i.test(url) ? url : `https://${url}`);
                                }
                                setBubbleLinkMode(false);
                                setBubbleLinkUrl("");
                            }}
                        >
                            <input
                                className="bubble-link-input"
                                value={bubbleLinkUrl}
                                onChange={e => setBubbleLinkUrl(e.target.value)}
                                placeholder="https://..."
                                autoFocus
                            />
                            <button type="submit" className="bubble-btn active" title="링크 적용"><Check size={13} /></button>
                            <button type="button" className="bubble-btn" onClick={() => setBubbleLinkMode(false)} title="취소"><X size={13} /></button>
                        </form>
                    ) : (
                        <>
                            <button type="button" className={`bubble-btn ${activeMarks.bold ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("bold")} title="굵게 (⌘B)"><Bold size={13} /></button>
                            <button type="button" className={`bubble-btn ${activeMarks.italic ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("italic")} title="기울임 (⌘I)"><Italic size={13} /></button>
                            <button type="button" className={`bubble-btn ${activeMarks.underline ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("underline")} title="밑줄 (⌘U)"><Underline size={13} /></button>
                            <button type="button" className={`bubble-btn ${activeMarks.code ? "active" : ""}`} onClick={() => editorRef.current?.toggleMark("code")} title="코드 (⌘E)"><Code size={13} /></button>
                            <button
                                type="button"
                                className={`bubble-btn ${activeMarks.highlight ? "active" : ""}`}
                                onClick={() => editorRef.current?.setMarkValue("highlight", activeMarks.highlight ? "" : "#fef08a")}
                                title="형광펜 강조"
                            >
                                <Highlighter size={13} />
                            </button>
                            <button
                                type="button"
                                className={`bubble-btn ${activeMarks.link ? "active" : ""}`}
                                onClick={() => {
                                    setBubbleLinkUrl(typeof activeMarks.link === "string" ? activeMarks.link : "https://");
                                    setBubbleLinkMode(true);
                                }}
                                title="링크 추가/편집"
                            >
                                <Link2 size={13} />
                            </button>
                            <span className="bubble-sep" />
                            <button
                                type="button"
                                className="bubble-btn"
                                onClick={() => {
                                    setCommentsOpen(true);
                                    setSelectionBubble(null);
                                }}
                                title="선택 위치에 코멘트 추가"
                            >
                                <MessageSquarePlus size={13} />
                            </button>
                        </>
                    )}
                </div>
            )}

            {/* Slash (/) Command Floating Popover */}
            {slashMenu && slashItems.length > 0 && (
                <div
                    className="slash-menu no-print"
                    style={{left: Math.min(slashMenu.x, window.innerWidth - 250), top: Math.min(slashMenu.y, window.innerHeight - 280)}}
                    role="menu"
                >
                    <div className="popover-label">슬래시 명령 (/{slashMenu.query}) · ↑↓ 선택 · Enter 삽입</div>
                    {slashItems.map((item, idx) => {
                        const Icon = item.icon;
                        const active = idx === slashIdx % slashItems.length;
                        return (
                            <button
                                key={item.id}
                                type="button"
                                className={`slash-item ${active ? "active" : ""}`}
                                style={active ? {background: "#f1f5f9", color: "#0f172a", fontWeight: 600} : undefined}
                                onMouseEnter={() => setSlashIdx(idx)}
                                onMouseDown={e => {
                                    e.preventDefault();
                                    runSlashCommand(item.run);
                                }}
                            >
                                <Icon size={14} />
                                <span>{item.label}</span>
                            </button>
                        );
                    })}
                </div>
            )}

            {/* Real-Time [[WikiLink]] Autocomplete Popover */}
            {wikiMenu && wikiCandidates.length > 0 && (
                <div
                    className="slash-menu no-print"
                    style={{
                        left: Math.min(wikiMenu.x, window.innerWidth - 280),
                        top: Math.min(wikiMenu.y, window.innerHeight - 260),
                        minWidth: 256,
                    }}
                    role="listbox"
                    aria-label="위키 페이지 링크 자동완성"
                >
                    <div className="popover-label">[[위키링크]] 연결 · ↑↓ 선택 · Enter 삽입</div>
                    {wikiCandidates.map((cand, idx) => {
                        const active = idx === wikiMenuIdx % wikiCandidates.length;
                        return (
                            <button
                                key={cand.id}
                                type="button"
                                className={`slash-item ${active ? "active" : ""}`}
                                style={active ? {background: "#f1f5f9", color: "#0f172a", fontWeight: 600} : undefined}
                                onMouseEnter={() => setWikiMenuIdx(idx)}
                                onMouseDown={e => {
                                    e.preventDefault();
                                    applyWikiCandidate(cand);
                                }}
                            >
                                {cand.isNew ? <FilePlus2 size={14} color="var(--ds-primary)" /> : <BookOpen size={14} color="var(--ds-primary)" />}
                                <span style={{flex: 1, textAlign: "left"}}>
                                    {cand.isNew ? `"${cand.title}" 새 위키 페이지 생성` : cand.title}
                                </span>
                                {!cand.isNew && typeof cand.backlinks === "number" && (
                                    <span style={{fontSize: 10.5, color: "#94a3b8"}}>역링크 {cand.backlinks}</span>
                                )}
                            </button>
                        );
                    })}
                </div>
            )}

            {/* Real-Time {{Cross-Unit Binding}} Autocomplete Picker */}
            {bindingMenu && (
                <div
                    className="slash-menu no-print"
                    style={{
                        left: Math.max(16, Math.min(bindingMenu.x, window.innerWidth - 380)),
                        top: Math.max(56, Math.min(bindingMenu.y, window.innerHeight - 360)),
                        width: 364,
                        maxHeight: 340,
                        background: "#ffffff",
                        border: "1px solid #e4e4e7",
                        borderRadius: 10,
                        boxShadow: "0 12px 32px rgba(9, 9, 11, 0.12)",
                        padding: 8,
                        zIndex: 90,
                        overflow: "hidden",
                    }}
                    role="listbox"
                    aria-label="실시간 크로스 유닛 바인딩 선택"
                    onMouseDown={e => {
                        if ((e.target as HTMLElement).tagName !== "INPUT") e.preventDefault();
                    }}
                >
                    <div
                        style={{
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            padding: "2px 4px 6px",
                            borderBottom: "1px solid #e4e4e7",
                            marginBottom: 6,
                        }}
                    >
                        <span
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 5,
                                fontSize: 11,
                                fontWeight: 700,
                                color: "#09090b",
                                letterSpacing: "-0.01em",
                            }}
                        >
                            <Braces size={12} />
                            <span>{"{{ 실시간 바인딩"}</span>
                            {bindingMenu.mode === "inline" && bindingMenu.query && (
                                <code
                                    style={{
                                        fontSize: 10.5,
                                        background: "#fafafa",
                                        border: "1px solid #e4e4e7",
                                        borderRadius: 4,
                                        padding: "0 4px",
                                        color: "#52525b",
                                    }}
                                >
                                    {bindingMenu.query}
                                </code>
                            )}
                        </span>
                        <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                            <span style={{fontSize: 10, color: "#71717a"}}>↑↓ · Enter</span>
                            <button
                                type="button"
                                className="tool-btn"
                                style={{padding: 2, color: "#71717a"}}
                                onClick={() => setBindingMenu(null)}
                                title="닫기 (Esc)"
                            >
                                <X size={12} />
                            </button>
                        </div>
                    </div>

                    {bindingMenu.mode === "manual" && (
                        <div style={{marginBottom: 6}}>
                            <input
                                ref={bindingSearchRef}
                                type="text"
                                value={bindingMenu.query}
                                onChange={e =>
                                    setBindingMenu(prev => (prev ? {...prev, query: e.target.value} : null))
                                }
                                placeholder="시트 셀(예: B5, 매출) 또는 노트북 셀 검색..."
                                style={{
                                    width: "100%",
                                    boxSizing: "border-box",
                                    height: 28,
                                    padding: "0 8px",
                                    fontSize: 12,
                                    color: "#09090b",
                                    background: "#fafafa",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 6,
                                    outline: "none",
                                }}
                            />
                        </div>
                    )}

                    <div style={{overflowY: "auto", maxHeight: 248, display: "flex", flexDirection: "column", gap: 2}}>
                        {!workspace ? (
                            <div style={{padding: "14px 8px", fontSize: 11.5, color: "#71717a", textAlign: "center"}}>
                                연결된 워크스페이스가 없습니다.
                            </div>
                        ) : bindingCandidates.length === 0 ? (
                            <div style={{padding: "14px 8px", fontSize: 11.5, color: "#71717a", textAlign: "center"}}>
                                일치하는 시트 또는 노트북 바인딩 대상이 없습니다.
                            </div>
                        ) : (
                            bindingCandidates.map((cand, idx) => {
                                const active = idx === bindingMenuIdx % bindingCandidates.length;
                                return (
                                    <button
                                        key={cand.id}
                                        type="button"
                                        role="option"
                                        aria-selected={active}
                                        onMouseEnter={() => setBindingMenuIdx(idx)}
                                        onMouseDown={e => {
                                            e.preventDefault();
                                            applyBindingCandidate(cand);
                                        }}
                                        style={{
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            gap: 8,
                                            width: "100%",
                                            padding: "7px 8px",
                                            borderRadius: 7,
                                            border: active ? "1px solid #e4e4e7" : "1px solid transparent",
                                            background: active ? "#fafafa" : "#ffffff",
                                            color: "#09090b",
                                            cursor: "pointer",
                                            textAlign: "left",
                                        }}
                                    >
                                        <div style={{display: "flex", alignItems: "center", gap: 7, minWidth: 0, flex: 1}}>
                                            <span
                                                style={{
                                                    display: "inline-flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                    width: 22,
                                                    height: 22,
                                                    borderRadius: 5,
                                                    flexShrink: 0,
                                                    background: cand.kind === "notebook" ? "#09090b" : "#fafafa",
                                                    color: cand.kind === "notebook" ? "#ffffff" : "#09090b",
                                                    border: "1px solid #e4e4e7",
                                                }}
                                            >
                                                {cand.kind === "notebook" ? <Terminal size={11} /> : <Database size={11} />}
                                            </span>
                                            <div style={{minWidth: 0, flex: 1}}>
                                                <div
                                                    style={{
                                                        fontFamily: "ui-monospace, Menlo, monospace",
                                                        fontSize: 11.5,
                                                        fontWeight: 600,
                                                        color: "#09090b",
                                                        whiteSpace: "nowrap",
                                                        overflow: "hidden",
                                                        textOverflow: "ellipsis",
                                                    }}
                                                >
                                                    {cand.unitId}!{cand.ref}
                                                </div>
                                                <div
                                                    style={{
                                                        fontSize: 10.5,
                                                        color: "#71717a",
                                                        whiteSpace: "nowrap",
                                                        overflow: "hidden",
                                                        textOverflow: "ellipsis",
                                                    }}
                                                >
                                                    {cand.label}
                                                    {cand.hasFormula ? " · fx" : ""}
                                                </div>
                                            </div>
                                        </div>
                                        <span
                                            style={{
                                                flexShrink: 0,
                                                maxWidth: 118,
                                                overflow: "hidden",
                                                textOverflow: "ellipsis",
                                                whiteSpace: "nowrap",
                                                fontSize: 11,
                                                fontWeight: 600,
                                                fontFamily: "ui-monospace, Menlo, monospace",
                                                color: "#09090b",
                                                background: "#fafafa",
                                                border: "1px solid #e4e4e7",
                                                borderRadius: 5,
                                                padding: "2px 6px",
                                            }}
                                            title={cand.previewValue}
                                        >
                                            {cand.previewValue}
                                        </span>
                                    </button>
                                );
                            })
                        )}
                    </div>
                </div>
            )}

            {/* Scoped Swiss-minimal styles for Docs Pro v2 (Columns, Block DnD, Focus Mode, A4 Header/Footer) */}
            <style>{`
                .doc-columns-block {
                    display: grid !important;
                    grid-template-columns: repeat(2, minmax(0, 1fr));
                    gap: 16px;
                    margin: 12px 0;
                    white-space: normal;
                    align-items: stretch;
                }
                .doc-columns-block > div {
                    min-width: 0;
                    padding: 12px 14px;
                    border: 1px solid var(--ds-border);
                    border-radius: 8px;
                    background: var(--ds-bg-canvas);
                }
                .doc-columns-block > div:focus-within {
                    border-color: var(--ds-primary);
                    background: var(--ds-bg-surface);
                }

                /* Notion-style quiet borderless Block Gutter (+ ⋮⋮) positioned cleanly outside text */
                .doc-block-gutter {
                    background: transparent !important;
                    border: none !important;
                    box-shadow: none !important;
                    padding: 0 !important;
                    gap: 1px !important;
                    opacity: 0.78;
                    transition: opacity 0.14s ease;
                }
                .doc-block-gutter:hover {
                    opacity: 1;
                }
                .doc-block-gutter .doc-gutter-btn {
                    width: 22px !important;
                    height: 22px !important;
                    border-radius: 4px !important;
                    color: var(--ds-text-faint) !important;
                    background: transparent !important;
                }
                .doc-block-gutter .doc-gutter-btn:hover {
                    background: var(--ds-bg-hover) !important;
                    color: var(--ds-text) !important;
                }
                .doc-block-gutter:hover {
                    opacity: 1;
                    border-color: var(--ds-border-strong) !important;
                }
                .doc-block-gutter.is-dragging {
                    opacity: 0.4;
                }
                .doc-block-gutter .doc-gutter-btn {
                    color: var(--ds-text-muted);
                }
                .doc-block-gutter .doc-gutter-btn:hover {
                    background: var(--ds-bg-canvas) !important;
                    color: var(--ds-text) !important;
                }
                .doc-blk-dragging {
                    opacity: 0.42;
                }
                .doc-drop-indicator.doc-drop-indicator-mono {
                    height: 0 !important;
                    border-top: 2px solid var(--ds-primary) !important;
                    background: transparent !important;
                    box-shadow: none !important;
                    border-radius: 0 !important;
                    z-index: 740 !important;
                }
                .doc-drop-indicator.doc-drop-indicator-mono::before {
                    top: -4px !important;
                    left: -3px !important;
                    width: 6px !important;
                    height: 6px !important;
                    background: var(--ds-primary) !important;
                }

                /* Focus / Zen Mode (집중 모드) */
                .doc-focus-mode {
                    position: fixed !important;
                    inset: 0 !important;
                    z-index: 700 !important;
                    background: var(--ds-bg-canvas) !important;
                    display: flex !important;
                    flex-direction: column !important;
                }
                .doc-focus-mode .doc-workspace-body {
                    flex: 1 1 auto;
                    min-height: 0;
                    background: var(--ds-bg-canvas);
                }
                .doc-focus-mode .stage-scroll {
                    padding: 64px 32px 112px !important;
                    background: var(--ds-bg-canvas) !important;
                }
                .doc-focus-mode .doc-continuous-flow {
                    max-width: 740px !important;
                    margin: 0 auto !important;
                    background: var(--ds-bg-surface);
                    border: 1px solid var(--ds-border);
                    border-radius: 10px;
                    padding: 56px 64px !important;
                }
                .doc-focus-mode .doc-block-gutter {
                    z-index: 725 !important;
                }
                .doc-focus-mode .doc-block-menu,
                .doc-focus-mode .doc-selection-bubble,
                .doc-focus-mode .slash-menu,
                .doc-focus-mode .doc-link-popover,
                .doc-focus-mode .doc-suggestion-popover,
                .doc-focus-mode .binding-inspector-popover {
                    z-index: 735 !important;
                }
                .doc-focus-exit-pill {
                    position: fixed;
                    top: 18px;
                    right: 22px;
                    z-index: 730;
                    display: inline-flex;
                    align-items: center;
                    gap: 6px;
                    height: 32px;
                    padding: 0 13px;
                    border-radius: 999px;
                    background: var(--ds-bg-surface);
                    border: 1px solid var(--ds-border);
                    color: var(--ds-text);
                    font-size: 12px;
                    font-weight: 600;
                    letter-spacing: -0.01em;
                    cursor: pointer;
                    box-shadow: var(--ds-shadow-sm);
                    transition: background 0.12s ease, border-color 0.12s ease;
                }
                .doc-focus-exit-pill:hover {
                    background: var(--ds-primary);
                    border-color: var(--ds-primary);
                    color: var(--ds-primary-fg);
                }

                /* Clipboard Image Paste Feedback Toast */
                .doc-paste-toast {
                    position: fixed;
                    bottom: 24px;
                    right: 24px;
                    z-index: 750;
                    display: inline-flex;
                    align-items: center;
                    gap: 7px;
                    padding: 8px 13px;
                    border-radius: 8px;
                    background: var(--ds-primary);
                    color: var(--ds-primary-fg);
                    border: 1px solid var(--ds-primary);
                    font-size: 12px;
                    font-weight: 600;
                    box-shadow: var(--ds-shadow-popover);
                    pointer-events: none;
                }

                /* A4 Header / Footer & Page Numbers Swiss-minimal styling */
                .doc-a4-header {
                    color: var(--ds-text-muted) !important;
                    border-bottom-color: var(--ds-border) !important;
                    letter-spacing: -0.005em;
                }
                .doc-empty-header .doc-a4-header {
                    border-bottom-color: transparent !important;
                }
                .doc-a4-footer {
                    color: var(--ds-text-muted) !important;
                    border-top-color: var(--ds-border) !important;
                    font-variant-numeric: tabular-nums;
                }
                .doc-empty-footer .doc-a4-footer {
                    border-top-color: transparent !important;
                }
                .doc-hide-page-numbers .doc-a4-footer > span:last-child {
                    display: none !important;
                }
            `}</style>

            {!focusMode && (
                <div className="status-footer no-print">
                    <span>
                        {stats
                            ? `블록 ${stats.blocks} · 단어 ${stats.words} · 글자 ${stats.chars} · 약 ${Math.max(1, Math.ceil(stats.words / 200))}분 읽기 · ${
                                stats.layoutMode === "paged" ? `${paperSize.toUpperCase()} ${stats.pages}페이지` : "연속 스크롤"
                            } · "/" 명령 · "{{" 바인딩 · "[[" 위키링크 · "⌘V" 이미지`
                            : "준비 중..."}
                    </span>
                    <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                        <button type="button" className="tool-btn" style={{padding: "2px 4px"}} onClick={() => setZoom(z => Math.max(0.75, +(z - 0.1).toFixed(2)))} title="축소">
                            <ZoomOut size={12} />
                        </button>
                        <span style={{fontWeight: 700, minWidth: 36, textAlign: "center"}}>{Math.round(zoom * 100)}%</span>
                        <button type="button" className="tool-btn" style={{padding: "2px 4px"}} onClick={() => setZoom(z => Math.min(1.25, +(z + 0.1).toFixed(2)))} title="확대">
                            <ZoomIn size={12} />
                        </button>
                        <span style={{color: "#cbd5e1"}}>|</span>
                        <span>경로 [{(stats?.activeNodePath ?? [0]).join(", ")}]</span>
                    </div>
                </div>
            )}
        </div>
    );
}

export default DocStage;
