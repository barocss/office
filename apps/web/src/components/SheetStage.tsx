import {useCallback, useEffect, useMemo, useRef, useState} from "react";
import {
    AlignCenter,
    AlignLeft,
    AlignRight,
    ArrowDownZA,
    ArrowUpAZ,
    BarChart3,
    Bold,
    Check,
    Columns3,
    Combine,
    DollarSign,
    Download,
    Eraser,
    FileSpreadsheet,
    Flame,
    Hash,
    Italic,
    PaintBucket,
    Palette,
    PanelTop,
    Percent,
    Plus,
    Redo2,
    Rows3,
    Sigma,
    SlidersHorizontal,
    Sparkles,
    Trash2,
    Undo2,
    Upload,
    X,
} from "lucide-react";
import type {SparseCellPatch, StructuralSheetOp} from "@barocss/doc-sync";
import type {EditProposal} from "@doc-office/ai-harness";
import {
    SafeFormulaEvaluator,
    colIndexToLabel,
    formatCellValue,
    parseDelimitedGrid,
    sheetToCsv,
    sheetsToXlsxBytes,
    shiftFormulaReferences,
    xlsxBytesToCellPatches,
} from "@doc-office/view-sheet";
import type {CellCoord, NumberFormatPreset} from "@doc-office/view-sheet";
import {SheetUnit} from "@doc-office/workspace-core";

interface SheetStageProps {
    unit: SheetUnit;
    look?: "space" | "classic";
    serverConnected?: boolean;
    pendingProposals: EditProposal[];
    version: number;
    onApproveProposal: (id: string) => void;
    onRejectProposal: (id: string) => void;
    onSheetMutated: () => void;
}

interface SelectionRange {
    anchor: CellCoord;
    focus: CellCoord;
}

const VISIBLE_ROWS = 48;
const VISIBLE_COLS = 16;
const ROW_HEADER_W = 48;
const COL_HEADER_H = 28;
const DEFAULT_COL_W = 126;
const DEFAULT_ROW_H = 30;

const FILL_SWATCHES = ["", "#f8fafc", "#eff6ff", "#ecfdf5", "#fef3c7", "#fce7f3", "#ede9fe", "#fee2e2"];
const TEXT_SWATCHES = ["", "#0f172a", "#2563eb", "#059669", "#d97706", "#dc2626", "#7c3aed"];

function normalizeRange(sel: SelectionRange): {r0: number; r1: number; c0: number; c1: number} {
    return {
        r0: Math.min(sel.anchor.row, sel.focus.row),
        r1: Math.max(sel.anchor.row, sel.focus.row),
        c0: Math.min(sel.anchor.col, sel.focus.col),
        c1: Math.max(sel.anchor.col, sel.focus.col),
    };
}

function formatRangeRef(sel: SelectionRange): string {
    const {r0, r1, c0, c1} = normalizeRange(sel);
    const start = `${colIndexToLabel(c0)}${r0 + 1}`;
    if (r0 === r1 && c0 === c1) return start;
    return `${start}:${colIndexToLabel(c1)}${r1 + 1}`;
}

function triggerBinaryDownload(filename: string, content: string | Uint8Array, mime: string): void {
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

function heatScaleColor(ratio: number): string {
    const t = Math.max(0, Math.min(1, ratio));
    if (t < 0.5) {
        const u = t * 2;
        const r = Math.round(254 + (254 - 254) * u);
        const g = Math.round(226 + (243 - 226) * u);
        const b = Math.round(226 + (199 - 226) * u);
        return `rgb(${r}, ${g}, ${b})`;
    }
    const u = (t - 0.5) * 2;
    const r = Math.round(254 + (209 - 254) * u);
    const g = Math.round(243 + (250 - 243) * u);
    const b = Math.round(199 + (229 - 199) * u);
    return `rgb(${r}, ${g}, ${b})`;
}

/**
 * Univer-class Full-Viewport Canvas 2D Spreadsheet Grid:
 * - Multi-cell drag range selection & Shift+Arrow selection
 * - Drag Fill Handle (AutoFill with numeric series & relative formula shifting)
 * - Column/Row header drag resize
 * - Safe AST Formula Engine (25+ Excel functions) + Number/Currency/Percent formats
 * - TSV/CSV Clipboard Copy/Paste & CSV Import/Export
 * - Live SVG Bar/Column Chart panel + Live HTTP/SSE sync with apps/server
 */
export function SheetStage({
    unit: primaryUnit,
    look = "classic",
    serverConnected = false,
    pendingProposals,
    version,
    onApproveProposal,
    onRejectProposal,
    onSheetMutated,
}: SheetStageProps) {
    const canvasRef = useRef<HTMLCanvasElement | null>(null);
    const viewportRef = useRef<HTMLDivElement | null>(null);
    const csvInputRef = useRef<HTMLInputElement | null>(null);
    const xlsxInputRef = useRef<HTMLInputElement | null>(null);
    const syncedRemoteRef = useRef(false);

    // Multi-sheet workbook tabs
    const [tabs, setTabs] = useState<Array<{id: string; name: string; unit: SheetUnit}>>(() => [
        {id: primaryUnit.id, name: "Q4 매출 지표", unit: primaryUnit},
    ]);
    const [activeTabIdx, setActiveTabIdx] = useState(0);
    const [freezeTopRow, setFreezeTopRow] = useState(true);
    const [scrollTop, setScrollTop] = useState(0);

    // Sync primary tab when primaryUnit changes (e.g. live server handoff)
    useEffect(() => {
        setTabs(prev => {
            if (prev[0]?.unit === primaryUnit) return prev;
            return [{id: primaryUnit.id, name: prev[0]?.name ?? "Q4 매출 지표", unit: primaryUnit}, ...prev.slice(1)];
        });
    }, [primaryUnit]);

    const safeTabIdx = Math.min(activeTabIdx, Math.max(0, tabs.length - 1));
    const unit = tabs[safeTabIdx]?.unit ?? primaryUnit;

    const [colWidths, setColWidths] = useState<number[]>(() =>
        Array.from({length: VISIBLE_COLS}, (_, idx) => (idx === 0 ? 156 : idx === 2 ? 142 : DEFAULT_COL_W)),
    );
    const [rowHeights, setRowHeights] = useState<number[]>(() =>
        Array.from({length: VISIBLE_ROWS}, () => DEFAULT_ROW_H),
    );
    const [selection, setSelection] = useState<SelectionRange>({
        anchor: {row: 4, col: 1},
        focus: {row: 4, col: 1},
    });
    const [editing, setEditing] = useState(false);
    const [draft, setDraft] = useState("");
    const [formulaInput, setFormulaInput] = useState("");
    const [openPopover, setOpenPopover] = useState<"fill" | "text" | null>(null);
    const [chartOpen, setChartOpen] = useState(true);
    const [hoverCursor, setHoverCursor] = useState<"cell" | "col-resize" | "row-resize" | "crosshair">("cell");
    const [fillTarget, setFillTarget] = useState<{r0: number; r1: number; c0: number; c1: number} | null>(null);

    const dragStateRef = useRef<
        | {kind: "select"}
        | {kind: "fill"; base: {r0: number; r1: number; c0: number; c1: number}}
        | {kind: "resize-col"; col: number; startX: number; startW: number}
        | {kind: "resize-row"; row: number; startY: number; startH: number}
        | null
    >(null);

    const selected = selection.anchor;
    const normSel = useMemo(() => normalizeRange(selection), [selection]);
    const evaluator = useMemo(() => new SafeFormulaEvaluator(unit), [unit, version]);
    const selectedCell = unit.getCell(selected.row, selected.col);
    const selectedEval = evaluator.evaluateCell(selected.row, selected.col);

    // Cumulative coordinate helpers
    const colOffsets = useMemo(() => {
        const arr = [ROW_HEADER_W];
        for (let c = 0; c < VISIBLE_COLS; c++) arr.push(arr[c] + colWidths[c]);
        return arr;
    }, [colWidths]);

    const rowOffsets = useMemo(() => {
        const arr = [COL_HEADER_H];
        for (let r = 0; r < VISIBLE_ROWS; r++) arr.push(arr[r] + rowHeights[r]);
        return arr;
    }, [rowHeights]);

    const totalWidth = colOffsets[VISIBLE_COLS];
    const totalHeight = rowOffsets[VISIBLE_ROWS];

    const findColAt = useCallback(
        (x: number): number => {
            for (let c = 0; c < VISIBLE_COLS; c++) {
                if (x >= colOffsets[c] && x < colOffsets[c + 1]) return c;
            }
            return x < ROW_HEADER_W ? 0 : VISIBLE_COLS - 1;
        },
        [colOffsets],
    );

    const findRowAt = useCallback(
        (y: number): number => {
            for (let r = 0; r < VISIBLE_ROWS; r++) {
                if (y >= rowOffsets[r] && y < rowOffsets[r + 1]) return r;
            }
            return y < COL_HEADER_H ? 0 : VISIBLE_ROWS - 1;
        },
        [rowOffsets],
    );

    // ── Live HTTP/SSE Sync with apps/server (/api/sheets/:id/*) ──────────
    useEffect(() => {
        if (!serverConnected) return;
        syncedRemoteRef.current = false;
        const base = `/api/sheets/${encodeURIComponent(unit.id)}`;
        const es = new EventSource(`${base}/stream`);

        es.onmessage = ev => {
            try {
                const msg = JSON.parse(ev.data) as {type: "snapshot" | "ops"; ops?: StructuralSheetOp[]};
                if (msg.type === "snapshot") {
                    if (msg.ops && msg.ops.length > 0) {
                        unit.receive(msg.ops);
                        onSheetMutated();
                    } else {
                        // Push initial seeded local state once if server sheet is empty
                        const seededEntries = unit.readRange({row: 0, column: 0, rowCount: 30, columnCount: 16, limit: 500});
                        if (seededEntries.length > 0) {
                            const initOps: StructuralSheetOp[] = [];
                            for (const e of seededEntries) {
                                initOps.push(...unit.sheet.setCell(e.row, e.column, e.cell));
                            }
                            if (initOps.length > 0) {
                                void fetch(`${base}/ops`, {
                                    method: "POST",
                                    headers: {"content-type": "application/json"},
                                    body: JSON.stringify({ops: initOps}),
                                }).catch(() => {});
                            }
                        }
                    }
                    syncedRemoteRef.current = true;
                } else if (msg.type === "ops" && msg.ops?.length) {
                    unit.receive(msg.ops);
                    onSheetMutated();
                }
            } catch {
                // Ignore malformed SSE packets
            }
        };

        const unsubLocal = unit.subscribeLocalOps(ops => {
            if (!ops.length) return;
            void fetch(`${base}/ops`, {
                method: "POST",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({ops}),
            }).catch(() => {});
        });

        return () => {
            unsubLocal();
            es.close();
        };
    }, [unit, serverConnected]);

    useEffect(() => {
        const rawFormula = typeof selectedCell.formula === "string" && selectedCell.formula ? selectedCell.formula : null;
        const val = selectedCell.value;
        setFormulaInput(rawFormula ?? (val === null || val === undefined ? "" : String(val)));
    }, [selected.row, selected.col, version]);

    // Quick selection stats (SUM / AVG / COUNT)
    const rangeSummary = useMemo(() => {
        let count = 0;
        let numCount = 0;
        let sum = 0;
        for (let r = normSel.r0; r <= normSel.r1; r++) {
            for (let c = normSel.c0; c <= normSel.c1; c++) {
                const v = evaluator.evaluateCell(r, c);
                if (v !== null && v !== undefined && v !== "") count++;
                if (typeof v === "number") {
                    numCount++;
                    sum += v;
                }
            }
        }
        return {count, numCount, sum, avg: numCount > 0 ? sum / numCount : 0};
    }, [normSel, evaluator]);

    // Live SVG Chart Data (reads selected 2-col range if multi-row, otherwise defaults to A2:B4)
    const chartData = useMemo(() => {
        const useSelection = normSel.r1 > normSel.r0 && normSel.c1 >= normSel.c0;
        const rStart = useSelection ? normSel.r0 : 1;
        const rEnd = useSelection ? Math.min(normSel.r1, rStart + 12) : 3;
        const labelCol = useSelection ? (normSel.c1 > normSel.c0 ? normSel.c0 : 0) : 0;
        const valCol = useSelection ? normSel.c1 : 1;

        const items: Array<{label: string; value: number}> = [];
        for (let r = rStart; r <= rEnd; r++) {
            const rawLabel = evaluator.evaluateCell(r, labelCol);
            const rawVal = evaluator.evaluateCell(r, valCol);
            if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
                items.push({
                    label: rawLabel !== null && rawLabel !== "" ? String(rawLabel) : `행 ${r + 1}`,
                    value: rawVal,
                });
            }
        }
        return items;
    }, [normSel, evaluator]);

    const proposedCells = useMemo(() => {
        const map = new Map<string, string>();
        for (const prop of pendingProposals) {
            if (prop.preview.kind !== "sheet") continue;
            for (const ch of prop.preview.changes) {
                const v = ch.after.formula || ch.after.value;
                map.set(`${ch.row}:${ch.column}`, v === null || v === undefined ? "" : String(v));
            }
        }
        return map;
    }, [pendingProposals]);

    // ── Canvas 2D Render Pass ────────────────────────────────────────────
    useEffect(() => {
        const canvas = canvasRef.current;
        if (!canvas) return;
        const dpr = window.devicePixelRatio || 1;
        canvas.width = totalWidth * dpr;
        canvas.height = totalHeight * dpr;
        canvas.style.width = `${totalWidth}px`;
        canvas.style.height = `${totalHeight}px`;

        const ctx = canvas.getContext("2d");
        if (!ctx) return;
        ctx.scale(dpr, dpr);
        ctx.clearRect(0, 0, totalWidth, totalHeight);

        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, totalWidth, totalHeight);

        // Column & Row header backgrounds
        ctx.fillStyle = "#f8fafc";
        ctx.fillRect(0, 0, totalWidth, COL_HEADER_H);
        ctx.fillRect(0, 0, ROW_HEADER_W, totalHeight);

        // Selected header range highlights
        ctx.fillStyle = "#dbeafe";
        ctx.fillRect(colOffsets[normSel.c0], 0, colOffsets[normSel.c1 + 1] - colOffsets[normSel.c0], COL_HEADER_H);
        ctx.fillRect(0, rowOffsets[normSel.r0], ROW_HEADER_W, rowOffsets[normSel.r1 + 1] - rowOffsets[normSel.r0]);

        // Grid lines
        ctx.strokeStyle = "#e2e8f0";
        ctx.lineWidth = 1;
        for (let c = 0; c <= VISIBLE_COLS; c++) {
            const x = colOffsets[c] + 0.5;
            ctx.beginPath();
            ctx.moveTo(x, 0);
            ctx.lineTo(x, totalHeight);
            ctx.stroke();
        }
        for (let r = 0; r <= VISIBLE_ROWS; r++) {
            const y = rowOffsets[r] + 0.5;
            ctx.beginPath();
            ctx.moveTo(0, y);
            ctx.lineTo(totalWidth, y);
            ctx.stroke();
        }

        // Header labels
        ctx.font = "600 12px Inter, sans-serif";
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";
        for (let c = 0; c < VISIBLE_COLS; c++) {
            const active = c >= normSel.c0 && c <= normSel.c1;
            ctx.fillStyle = active ? "#1d4ed8" : "#475569";
            ctx.fillText(colIndexToLabel(c), colOffsets[c] + colWidths[c] / 2, COL_HEADER_H / 2);
        }
        for (let r = 0; r < VISIBLE_ROWS; r++) {
            const active = r >= normSel.r0 && r <= normSel.r1;
            ctx.fillStyle = active ? "#1d4ed8" : "#475569";
            ctx.fillText(String(r + 1), ROW_HEADER_W / 2, rowOffsets[r] + rowHeights[r] / 2);
        }

        // Stored & formula-evaluated cells (with Merged Cells + Conditional Formatting)
        const entries = unit.readRange({row: 0, column: 0, rowCount: VISIBLE_ROWS, columnCount: VISIBLE_COLS, limit: 2000});

        // Compute per-column min/max for conditional formatting (databar / heat scale)
        const colStats = new Map<number, {min: number; max: number}>();
        for (const entry of entries) {
            if (typeof entry.cell.mergedBy === "string" && entry.cell.mergedBy) continue;
            const ev = evaluator.evaluateCell(entry.row, entry.column);
            if (typeof ev === "number" && Number.isFinite(ev)) {
                const cur = colStats.get(entry.column);
                if (!cur) colStats.set(entry.column, {min: ev, max: ev});
                else {
                    cur.min = Math.min(cur.min, ev);
                    cur.max = Math.max(cur.max, ev);
                }
            }
        }

        const drawCellEntry = (entry: (typeof entries)[number], yOverride?: number) => {
            if (entry.row >= VISIBLE_ROWS || entry.column >= VISIBLE_COLS) return;
            if (typeof entry.cell.mergedBy === "string" && entry.cell.mergedBy) return;

            const mr = Math.max(1, Math.min(VISIBLE_ROWS - entry.row, Number(entry.cell.mergeRows ?? 1) || 1));
            const mc = Math.max(1, Math.min(VISIBLE_COLS - entry.column, Number(entry.cell.mergeCols ?? 1) || 1));
            const x = colOffsets[entry.column];
            const y = yOverride ?? rowOffsets[entry.row];
            const w = colOffsets[entry.column + mc] - x;
            const h = rowOffsets[entry.row + mr] - rowOffsets[entry.row];

            const fill = entry.cell.fill;
            if (mr > 1 || mc > 1) {
                // Paint over internal gridlines for merged cells
                ctx.fillStyle = typeof fill === "string" && fill ? fill : "#ffffff";
                ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
                ctx.strokeStyle = "#cbd5e1";
                ctx.lineWidth = 1;
                ctx.strokeRect(x + 0.5, y + 0.5, w - 1, h - 1);
            } else if (typeof fill === "string" && fill) {
                ctx.fillStyle = fill;
                ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
            } else if (yOverride !== undefined) {
                ctx.fillStyle = "#ffffff";
                ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
            }

            const evaluated = evaluator.evaluateCell(entry.row, entry.column);
            const condFmt = typeof entry.cell.condFormat === "string" ? entry.cell.condFormat : "";
            if (condFmt && typeof evaluated === "number" && Number.isFinite(evaluated)) {
                const st = colStats.get(entry.column);
                const span = st && st.max > st.min ? st.max - st.min : Math.max(1, Math.abs(evaluated));
                const ratio = st && st.max > st.min ? (evaluated - st.min) / span : 1;
                if (condFmt === "heat") {
                    ctx.fillStyle = heatScaleColor(ratio);
                    ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
                } else if (condFmt === "databar") {
                    const maxAbs = st ? Math.max(1, Math.abs(st.max), Math.abs(st.min)) : 1;
                    const barRatio = Math.max(0.06, Math.min(1, Math.abs(evaluated) / maxAbs));
                    const barW = Math.round((w - 6) * barRatio);
                    ctx.fillStyle = "rgba(16, 185, 129, 0.22)";
                    ctx.fillRect(x + 3, y + 4, barW, h - 8);
                    ctx.fillStyle = "#059669";
                    ctx.fillRect(x + 3, y + 4, 3, h - 8);
                }
            }

            if (evaluated !== null && evaluated !== undefined && evaluated !== "") {
                const isBold = entry.cell.bold === true;
                const isItalic = entry.cell.italic === true;
                const fontSize = typeof entry.cell.fontSize === "number" ? entry.cell.fontSize : 13;
                const isError = typeof evaluated === "string" && evaluated.startsWith("#");
                const customColor = typeof entry.cell.textColor === "string" && entry.cell.textColor ? entry.cell.textColor : "";
                ctx.fillStyle = isError ? "#dc2626" : customColor || "#0f172a";
                ctx.font = `${isItalic ? "italic " : ""}${isBold ? "700" : "400"} ${fontSize}px Inter, -apple-system, sans-serif`;

                const explicitAlign = typeof entry.cell.align === "string" ? entry.cell.align : "";
                const align: CanvasTextAlign =
                    explicitAlign === "center"
                        ? "center"
                        : explicitAlign === "right"
                          ? "right"
                          : explicitAlign === "left"
                            ? "left"
                            : typeof evaluated === "number"
                              ? "right"
                              : "left";
                ctx.textAlign = align;
                const numFmt = typeof entry.cell.numberFormat === "string" ? entry.cell.numberFormat : "";
                const text = formatCellValue(evaluated, numFmt);
                const drawX = align === "right" ? x + w - 9 : align === "center" ? x + w / 2 : x + 8;

                ctx.save();
                ctx.beginPath();
                ctx.rect(x + 2, y + 1, w - 4, h - 2);
                ctx.clip();
                ctx.fillText(text, drawX, y + h / 2);
                ctx.restore();
            }

            if (typeof entry.cell.note === "string" && entry.cell.note) {
                ctx.fillStyle = "#4f46e5";
                ctx.beginPath();
                ctx.moveTo(x + w - 8, y + 1);
                ctx.lineTo(x + w - 1, y + 1);
                ctx.lineTo(x + w - 1, y + 8);
                ctx.closePath();
                ctx.fill();
            }
        };

        for (const entry of entries) {
            drawCellEntry(entry);
        }

        // AI Proposal preview cells
        for (const [key, previewVal] of proposedCells) {
            const [rStr, cStr] = key.split(":");
            const r = Number(rStr);
            const c = Number(cStr);
            if (r >= VISIBLE_ROWS || c >= VISIBLE_COLS) continue;
            const x = colOffsets[c];
            const y = rowOffsets[r];
            const w = colWidths[c];
            const h = rowHeights[r];
            ctx.fillStyle = "rgba(79, 70, 229, 0.10)";
            ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
            ctx.strokeStyle = "#4f46e5";
            ctx.setLineDash([4, 2]);
            ctx.strokeRect(x + 1.5, y + 1.5, w - 3, h - 3);
            ctx.setLineDash([]);
            ctx.fillStyle = "#4f46e5";
            ctx.font = "600 12px Inter, sans-serif";
            ctx.textAlign = "left";
            ctx.fillText(previewVal, x + 8, y + h / 2, w - 14);
        }

        // Multi-cell Selection Rectangle
        const sx = colOffsets[normSel.c0];
        const sy = rowOffsets[normSel.r0];
        const sw = colOffsets[normSel.c1 + 1] - sx;
        const sh = rowOffsets[normSel.r1 + 1] - sy;
        if (normSel.r0 !== normSel.r1 || normSel.c0 !== normSel.c1) {
            ctx.fillStyle = "rgba(37, 99, 235, 0.10)";
            ctx.fillRect(sx + 1, sy + 1, sw - 2, sh - 2);
            // Keep anchor cell visually crisp white/clear
            ctx.strokeStyle = "rgba(37, 99, 235, 0.45)";
            ctx.lineWidth = 1;
            ctx.strokeRect(
                colOffsets[selected.col] + 1.5,
                rowOffsets[selected.row] + 1.5,
                colWidths[selected.col] - 3,
                rowHeights[selected.row] - 3,
            );
        }

        // Outer Selection Border + AutoFill Handle
        ctx.strokeStyle = "#2563eb";
        ctx.lineWidth = 2;
        ctx.strokeRect(sx + 1, sy + 1, sw - 2, sh - 2);
        ctx.fillStyle = "#2563eb";
        ctx.fillRect(sx + sw - 5, sy + sh - 5, 7, 7);
        ctx.strokeStyle = "#ffffff";
        ctx.lineWidth = 1;
        ctx.strokeRect(sx + sw - 5, sy + sh - 5, 7, 7);

        // AutoFill drag preview dashed rectangle
        if (fillTarget) {
            const fx = colOffsets[fillTarget.c0];
            const fy = rowOffsets[fillTarget.r0];
            const fw = colOffsets[fillTarget.c1 + 1] - fx;
            const fh = rowOffsets[fillTarget.r1 + 1] - fy;
            ctx.strokeStyle = "#059669";
            ctx.lineWidth = 2;
            ctx.setLineDash([5, 3]);
            ctx.strokeRect(fx + 1, fy + 1, fw - 2, fh - 2);
            ctx.setLineDash([]);
        }
        // Frozen Top Header Row overlay when scrolled + Freeze Panes divider line
        if (freezeTopRow) {
            const freezeY = Math.max(0, scrollTop);
            if (freezeY > 0) {
                // Re-paint sticky column header + row 1 at scrolled top
                ctx.fillStyle = "#f8fafc";
                ctx.fillRect(0, freezeY, totalWidth, COL_HEADER_H);
                ctx.fillStyle = "#ffffff";
                ctx.fillRect(ROW_HEADER_W, freezeY + COL_HEADER_H, totalWidth - ROW_HEADER_W, rowHeights[0]);
                ctx.fillStyle = "#f8fafc";
                ctx.fillRect(0, freezeY + COL_HEADER_H, ROW_HEADER_W, rowHeights[0]);

                ctx.strokeStyle = "#e2e8f0";
                ctx.lineWidth = 1;
                for (let c = 0; c <= VISIBLE_COLS; c++) {
                    ctx.beginPath();
                    ctx.moveTo(colOffsets[c] + 0.5, freezeY);
                    ctx.lineTo(colOffsets[c] + 0.5, freezeY + COL_HEADER_H + rowHeights[0]);
                    ctx.stroke();
                }
                ctx.font = "600 12px Inter, sans-serif";
                ctx.textAlign = "center";
                ctx.textBaseline = "middle";
                for (let c = 0; c < VISIBLE_COLS; c++) {
                    ctx.fillStyle = c >= normSel.c0 && c <= normSel.c1 ? "#1d4ed8" : "#475569";
                    ctx.fillText(colIndexToLabel(c), colOffsets[c] + colWidths[c] / 2, freezeY + COL_HEADER_H / 2);
                }
                ctx.fillStyle = "#475569";
                ctx.fillText("1", ROW_HEADER_W / 2, freezeY + COL_HEADER_H + rowHeights[0] / 2);

                for (const entry of entries) {
                    if (entry.row === 0) drawCellEntry(entry, freezeY + COL_HEADER_H);
                }
            }
            // Freeze divider accent line below Row 1
            const dividerY = freezeY + COL_HEADER_H + rowHeights[0];
            ctx.strokeStyle = "#94a3b8";
            ctx.lineWidth = 2;
            ctx.beginPath();
            ctx.moveTo(0, dividerY);
            ctx.lineTo(totalWidth, dividerY);
            ctx.stroke();
        }
    }, [unit, selection, normSel, selected, version, proposedCells, evaluator, colWidths, rowHeights, colOffsets, rowOffsets, totalWidth, totalHeight, fillTarget, freezeTopRow, scrollTop]);

    // ── Cell Mutations & Bulk Formatting ─────────────────────────────────
    const commitCell = useCallback(
        (raw: string, target = selected) => {
            const trimmed = raw.trim();
            if (trimmed.startsWith("=")) {
                unit.setCell(target.row, target.col, {formula: trimmed, value: null});
            } else if (trimmed === "") {
                unit.setCell(target.row, target.col, {formula: "", value: null});
            } else {
                const cleanedNum = trimmed.replace(/,/g, "");
                const num = cleanedNum !== "" && !Number.isNaN(Number(cleanedNum)) ? Number(cleanedNum) : null;
                unit.setCell(target.row, target.col, {formula: "", value: num ?? raw});
            }
            setEditing(false);
            onSheetMutated();
        },
        [unit, selected, onSheetMutated],
    );

    const applyPatchToSelection = useCallback(
        (patch: SparseCellPatch) => {
            for (let r = normSel.r0; r <= normSel.r1; r++) {
                for (let c = normSel.c0; c <= normSel.c1; c++) {
                    unit.setCell(r, c, patch);
                }
            }
            onSheetMutated();
        },
        [unit, normSel, onSheetMutated],
    );

    const clearSelectionValues = useCallback(() => {
        applyPatchToSelection({value: null, formula: ""});
    }, [applyPatchToSelection]);

    const applyAutoFill = useCallback(
        (base: {r0: number; r1: number; c0: number; c1: number}, target: {r0: number; r1: number; c0: number; c1: number}) => {
            const baseRows = base.r1 - base.r0 + 1;
            const baseCols = base.c1 - base.c0 + 1;
            for (let r = target.r0; r <= target.r1; r++) {
                for (let c = target.c0; c <= target.c1; c++) {
                    if (r >= base.r0 && r <= base.r1 && c >= base.c0 && c <= base.c1) continue;
                    const srcRow = base.r0 + (((r - base.r0) % baseRows) + baseRows) % baseRows;
                    const srcCol = base.c0 + (((c - base.c0) % baseCols) + baseCols) % baseCols;
                    const src = unit.getCell(srcRow, srcCol);
                    const dRow = r - srcRow;
                    const dCol = c - srcCol;
                    const stylePatch = {
                        bold: src.bold ?? false,
                        italic: src.italic ?? false,
                        fill: src.fill ?? "",
                        textColor: src.textColor ?? "",
                        align: src.align ?? "",
                        numberFormat: src.numberFormat ?? "",
                    };

                    if (typeof src.formula === "string" && src.formula.trim().startsWith("=")) {
                        unit.setCell(r, c, {
                            ...stylePatch,
                            formula: shiftFormulaReferences(src.formula, dRow, dCol),
                            value: null,
                        });
                    } else if (typeof src.value === "number" && baseRows >= 2 && c >= base.c0 && c <= base.c1) {
                        // Linear numeric series detection down columns
                        const v0 = unit.getCell(base.r0, c).value;
                        const v1 = unit.getCell(base.r0 + 1, c).value;
                        if (typeof v0 === "number" && typeof v1 === "number") {
                            const step = v1 - v0;
                            unit.setCell(r, c, {...stylePatch, formula: "", value: v0 + step * (r - base.r0)});
                        } else {
                            unit.setCell(r, c, {...stylePatch, formula: "", value: src.value});
                        }
                    } else {
                        unit.setCell(r, c, {...stylePatch, formula: "", value: src.value ?? null});
                    }
                }
            }
            setSelection({anchor: {row: target.r0, col: target.c0}, focus: {row: target.r1, col: target.c1}});
            onSheetMutated();
        },
        [unit, onSheetMutated],
    );

    const handleAutoSum = () => {
        if (normSel.r1 > normSel.r0) {
            const targetRow = Math.min(VISIBLE_ROWS - 1, normSel.r1 + 1);
            const colLabel = colIndexToLabel(normSel.c0);
            unit.setCell(targetRow, normSel.c0, {
                formula: `=SUM(${colLabel}${normSel.r0 + 1}:${colLabel}${normSel.r1 + 1})`,
                value: null,
                bold: true,
            });
            setSelection({anchor: {row: targetRow, col: normSel.c0}, focus: {row: targetRow, col: normSel.c0}});
            onSheetMutated();
            return;
        }
        // Scan upward from selected cell for contiguous numbers
        let startRow = selected.row - 1;
        while (startRow >= 0 && typeof evaluator.evaluateCell(startRow, selected.col) === "number") {
            startRow--;
        }
        startRow += 1;
        if (startRow < selected.row) {
            const colLabel = colIndexToLabel(selected.col);
            unit.setCell(selected.row, selected.col, {
                formula: `=SUM(${colLabel}${startRow + 1}:${colLabel}${selected.row})`,
                value: null,
                bold: true,
            });
            onSheetMutated();
        }
    };

    const handleSortColumn = (dir: "asc" | "desc") => {
        const col = selected.col;
        const entries = unit.readRange({row: 0, column: 0, rowCount: VISIBLE_ROWS, columnCount: VISIBLE_COLS, limit: 2000});
        let maxDataRow = 0;
        let maxDataCol = 0;
        for (const e of entries) {
            if (e.cell.value !== null && e.cell.value !== undefined && e.cell.value !== "" || e.cell.formula) {
                maxDataRow = Math.max(maxDataRow, e.row);
                maxDataCol = Math.max(maxDataCol, e.column);
            }
        }
        if (maxDataRow < 2) return;
        // Exclude summary rows containing =SUM/=AVERAGE formulas in sort range
        const sortableRows: number[] = [];
        for (let r = 1; r <= maxDataRow; r++) {
            let hasSummaryFormula = false;
            for (let c = 0; c <= maxDataCol; c++) {
                const f = String(unit.getCell(r, c).formula ?? "").toUpperCase();
                if (f.includes("SUM(") || f.includes("AVERAGE(")) hasSummaryFormula = true;
            }
            if (!hasSummaryFormula) sortableRows.push(r);
        }
        if (sortableRows.length < 2) return;

        const snapshots = sortableRows.map(r => ({
            origRow: r,
            key: evaluator.evaluateCell(r, col),
            cells: Array.from({length: maxDataCol + 1}, (_, c) => ({...unit.getCell(r, c)})),
        }));
        snapshots.sort((a, b) => {
            const av = a.key;
            const bv = b.key;
            let cmp = 0;
            if (typeof av === "number" && typeof bv === "number") cmp = av - bv;
            else cmp = String(av ?? "").localeCompare(String(bv ?? ""), "ko");
            return dir === "asc" ? cmp : -cmp;
        });

        sortableRows.forEach((rowIdx, i) => {
            const snap = snapshots[i];
            const dRow = rowIdx - snap.origRow;
            snap.cells.forEach((cellData, c) => {
                const shiftedFormula =
                    typeof cellData.formula === "string" && cellData.formula.trim().startsWith("=")
                        ? shiftFormulaReferences(cellData.formula, dRow, 0)
                        : cellData.formula ?? "";
                unit.setCell(rowIdx, c, {
                    value: cellData.value ?? null,
                    formula: shiftedFormula,
                    fill: cellData.fill ?? "",
                    textColor: cellData.textColor ?? "",
                    bold: cellData.bold ?? false,
                    italic: cellData.italic ?? false,
                    align: cellData.align ?? "",
                    numberFormat: cellData.numberFormat ?? "",
                    note: cellData.note ?? "",
                });
            });
        });
        onSheetMutated();
    };

    const handleCsvImportFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
            if (typeof reader.result !== "string") return;
            const grid = parseDelimitedGrid(reader.result, ",");
            grid.forEach((rowVals, r) => {
                rowVals.forEach((raw, c) => {
                    if (r >= VISIBLE_ROWS || c >= VISIBLE_COLS) return;
                    const trimmed = raw.trim();
                    if (trimmed.startsWith("=")) {
                        unit.setCell(r, c, {formula: trimmed, value: null});
                    } else if (trimmed !== "" && !Number.isNaN(Number(trimmed))) {
                        unit.setCell(r, c, {formula: "", value: Number(trimmed)});
                    } else {
                        unit.setCell(r, c, {formula: "", value: raw});
                    }
                });
            });
            onSheetMutated();
        };
        reader.readAsText(file, "utf-8");
        e.target.value = "";
    };

    const handleXlsxImportFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        void file.arrayBuffer().then(async buf => {
            const patches = await xlsxBytesToCellPatches(new Uint8Array(buf));
            for (const item of patches) {
                if (item.row < VISIBLE_ROWS && item.col < VISIBLE_COLS) {
                    unit.setCell(item.row, item.col, item.patch);
                }
            }
            onSheetMutated();
        });
        e.target.value = "";
    };

    const handleToggleMerge = () => {
        const anchorCell = unit.getCell(normSel.r0, normSel.c0);
        const curMr = Math.max(1, Number(anchorCell.mergeRows ?? 1) || 1);
        const curMc = Math.max(1, Number(anchorCell.mergeCols ?? 1) || 1);
        if (curMr > 1 || curMc > 1) {
            // Unmerge existing merged cell
            unit.setCell(normSel.r0, normSel.c0, {mergeRows: 1, mergeCols: 1, mergedBy: ""});
            for (let r = normSel.r0; r < normSel.r0 + curMr; r++) {
                for (let c = normSel.c0; c < normSel.c0 + curMc; c++) {
                    if (r === normSel.r0 && c === normSel.c0) continue;
                    unit.setCell(r, c, {mergedBy: ""});
                }
            }
            onSheetMutated();
            return;
        }
        if (normSel.r0 === normSel.r1 && normSel.c0 === normSel.c1) return;
        const mr = normSel.r1 - normSel.r0 + 1;
        const mc = normSel.c1 - normSel.c0 + 1;
        unit.setCell(normSel.r0, normSel.c0, {mergeRows: mr, mergeCols: mc, mergedBy: ""});
        for (let r = normSel.r0; r <= normSel.r1; r++) {
            for (let c = normSel.c0; c <= normSel.c1; c++) {
                if (r === normSel.r0 && c === normSel.c0) continue;
                unit.setCell(r, c, {mergedBy: `${normSel.r0}:${normSel.c0}`, value: null, formula: ""});
            }
        }
        setSelection({anchor: {row: normSel.r0, col: normSel.c0}, focus: {row: normSel.r0, col: normSel.c0}});
        onSheetMutated();
    };

    const handleAddSheetTab = () => {
        const nextNum = tabs.length + 1;
        const nextUnit = new SheetUnit({
            id: `${primaryUnit.id}-sheet-${nextNum}`,
            actor: primaryUnit.actor,
            rows: 1000,
            columns: 52,
        });
        nextUnit.setCell(0, 0, {value: "항목", bold: true, fill: "#f1f5f9"});
        nextUnit.setCell(0, 1, {value: "값", bold: true, fill: "#f1f5f9", align: "right"});
        setTabs(prev => [...prev, {id: nextUnit.id, name: `Sheet ${nextNum}`, unit: nextUnit}]);
        setActiveTabIdx(tabs.length);
        setSelection({anchor: {row: 1, col: 0}, focus: {row: 1, col: 0}});
        onSheetMutated();
    };

    // ── Canvas Pointer Interactions (Select, AutoFill, Header Resize) ────
    const getCanvasLocal = (e: React.PointerEvent<HTMLCanvasElement> | PointerEvent) => {
        const rect = canvasRef.current!.getBoundingClientRect();
        return {x: e.clientX - rect.left, y: e.clientY - rect.top};
    };

    const handleCanvasPointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
        if (e.button !== 0) return;
        viewportRef.current?.focus({preventScroll: true});
        setOpenPopover(null);
        const {x, y} = getCanvasLocal(e);

        // 1. Column header border resize?
        if (y <= COL_HEADER_H && x > ROW_HEADER_W) {
            for (let c = 0; c < VISIBLE_COLS; c++) {
                if (Math.abs(x - colOffsets[c + 1]) <= 5) {
                    dragStateRef.current = {kind: "resize-col", col: c, startX: e.clientX, startW: colWidths[c]};
                    e.currentTarget.setPointerCapture(e.pointerId);
                    return;
                }
            }
            // Select entire column
            const col = findColAt(x);
            setSelection({anchor: {row: 0, col}, focus: {row: VISIBLE_ROWS - 1, col}});
            setEditing(false);
            return;
        }

        // 2. Row header border resize?
        if (x <= ROW_HEADER_W && y > COL_HEADER_H) {
            for (let r = 0; r < VISIBLE_ROWS; r++) {
                if (Math.abs(y - rowOffsets[r + 1]) <= 5) {
                    dragStateRef.current = {kind: "resize-row", row: r, startY: e.clientY, startH: rowHeights[r]};
                    e.currentTarget.setPointerCapture(e.pointerId);
                    return;
                }
            }
            const row = findRowAt(y);
            setSelection({anchor: {row, col: 0}, focus: {row, col: VISIBLE_COLS - 1}});
            setEditing(false);
            return;
        }

        if (x <= ROW_HEADER_W || y <= COL_HEADER_H) return;

        // 3. AutoFill handle hit?
        const handleX = colOffsets[normSel.c1 + 1];
        const handleY = rowOffsets[normSel.r1 + 1];
        if (Math.abs(x - handleX) <= 8 && Math.abs(y - handleY) <= 8) {
            dragStateRef.current = {kind: "fill", base: {...normSel}};
            setFillTarget({...normSel});
            e.currentTarget.setPointerCapture(e.pointerId);
            return;
        }

        // 4. Cell selection / Shift-extend selection
        const col = findColAt(x);
        const row = findRowAt(y);
        setEditing(false);
        if (e.shiftKey) {
            setSelection(prev => ({anchor: prev.anchor, focus: {row, col}}));
        } else {
            setSelection({anchor: {row, col}, focus: {row, col}});
            dragStateRef.current = {kind: "select"};
            e.currentTarget.setPointerCapture(e.pointerId);
        }
    };

    const handleCanvasPointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
        const drag = dragStateRef.current;
        if (drag) {
            if (drag.kind === "resize-col") {
                const nextW = Math.max(54, Math.min(420, Math.round(drag.startW + (e.clientX - drag.startX))));
                setColWidths(prev => prev.map((w, idx) => (idx === drag.col ? nextW : w)));
                return;
            }
            if (drag.kind === "resize-row") {
                const nextH = Math.max(22, Math.min(120, Math.round(drag.startH + (e.clientY - drag.startY))));
                setRowHeights(prev => prev.map((h, idx) => (idx === drag.row ? nextH : h)));
                return;
            }
            const {x, y} = getCanvasLocal(e);
            const row = findRowAt(y);
            const col = findColAt(x);
            if (drag.kind === "select") {
                setSelection(prev =>
                    prev.focus.row === row && prev.focus.col === col ? prev : {anchor: prev.anchor, focus: {row, col}},
                );
            } else if (drag.kind === "fill") {
                const b = drag.base;
                const dRow = row > b.r1 ? row - b.r1 : row < b.r0 ? b.r0 - row : 0;
                const dCol = col > b.c1 ? col - b.c1 : col < b.c0 ? b.c0 - col : 0;
                if (dRow >= dCol) {
                    setFillTarget({r0: Math.min(b.r0, row), r1: Math.max(b.r1, row), c0: b.c0, c1: b.c1});
                } else {
                    setFillTarget({r0: b.r0, r1: b.r1, c0: Math.min(b.c0, col), c1: Math.max(b.c1, col)});
                }
            }
            return;
        }

        // Hover cursor hints
        const {x, y} = getCanvasLocal(e);
        if (y <= COL_HEADER_H && x > ROW_HEADER_W) {
            const onEdge = colOffsets.slice(1).some(edge => Math.abs(x - edge) <= 5);
            setHoverCursor(onEdge ? "col-resize" : "cell");
            return;
        }
        if (x <= ROW_HEADER_W && y > COL_HEADER_H) {
            const onEdge = rowOffsets.slice(1).some(edge => Math.abs(y - edge) <= 5);
            setHoverCursor(onEdge ? "row-resize" : "cell");
            return;
        }
        const handleX = colOffsets[normSel.c1 + 1];
        const handleY = rowOffsets[normSel.r1 + 1];
        if (Math.abs(x - handleX) <= 8 && Math.abs(y - handleY) <= 8) {
            setHoverCursor("crosshair");
            return;
        }
        setHoverCursor("cell");
    };

    const handleCanvasPointerUp = () => {
        const drag = dragStateRef.current;
        dragStateRef.current = null;
        if (drag?.kind === "fill" && fillTarget) {
            applyAutoFill(drag.base, fillTarget);
            setFillTarget(null);
        }
    };

    const handleCanvasDoubleClick = () => {
        const rawFormula = typeof selectedCell.formula === "string" && selectedCell.formula ? selectedCell.formula : null;
        const val = selectedCell.value;
        setDraft(rawFormula ?? (val === null || val === undefined ? "" : String(val)));
        setEditing(true);
    };

    // ── Grid Keyboard Navigation & TSV Copy/Paste ────────────────────────
    const handleGridKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
        if (editing) return;
        const mod = e.metaKey || e.ctrlKey;

        if (mod && e.key.toLowerCase() === "z") {
            e.preventDefault();
            if (e.shiftKey) unit.redo();
            else unit.undo();
            onSheetMutated();
            return;
        }
        if (mod && e.key.toLowerCase() === "b") {
            e.preventDefault();
            applyPatchToSelection({bold: !(selectedCell.bold === true)});
            return;
        }
        if (mod && e.key.toLowerCase() === "i") {
            e.preventDefault();
            applyPatchToSelection({italic: !(selectedCell.italic === true)});
            return;
        }
        if (mod && e.key.toLowerCase() === "c") {
            e.preventDefault();
            const rowsOut: string[] = [];
            for (let r = normSel.r0; r <= normSel.r1; r++) {
                const colsOut: string[] = [];
                for (let c = normSel.c0; c <= normSel.c1; c++) {
                    const cell = unit.getCell(r, c);
                    const raw = typeof cell.formula === "string" && cell.formula ? cell.formula : cell.value ?? "";
                    colsOut.push(String(raw));
                }
                rowsOut.push(colsOut.join("\t"));
            }
            void navigator.clipboard?.writeText(rowsOut.join("\n"));
            return;
        }

        if (e.key === "Delete" || e.key === "Backspace") {
            e.preventDefault();
            clearSelectionValues();
            return;
        }

        if (e.key === "Enter") {
            e.preventDefault();
            handleCanvasDoubleClick();
            return;
        }

        const move = (dr: number, dc: number) => {
            e.preventDefault();
            if (e.shiftKey) {
                setSelection(prev => ({
                    anchor: prev.anchor,
                    focus: {
                        row: Math.max(0, Math.min(VISIBLE_ROWS - 1, prev.focus.row + dr)),
                        col: Math.max(0, Math.min(VISIBLE_COLS - 1, prev.focus.col + dc)),
                    },
                }));
            } else {
                const nr = Math.max(0, Math.min(VISIBLE_ROWS - 1, selected.row + dr));
                const nc = Math.max(0, Math.min(VISIBLE_COLS - 1, selected.col + dc));
                setSelection({anchor: {row: nr, col: nc}, focus: {row: nr, col: nc}});
            }
        };

        if (e.key === "ArrowUp") return move(-1, 0);
        if (e.key === "ArrowDown") return move(1, 0);
        if (e.key === "ArrowLeft") return move(0, -1);
        if (e.key === "ArrowRight") return move(0, 1);
        if (e.key === "Tab") return move(0, e.shiftKey ? -1 : 1);

        // Instant type-to-edit on printable key
        if (!mod && !e.altKey && e.key.length === 1) {
            e.preventDefault();
            setDraft(e.key);
            setEditing(true);
        }
    };

    const handleGridPaste = (e: React.ClipboardEvent<HTMLDivElement>) => {
        if (editing) return;
        const text = e.clipboardData?.getData("text/plain");
        if (!text) return;
        e.preventDefault();
        const grid = parseDelimitedGrid(text);
        grid.forEach((rowVals, dr) => {
            rowVals.forEach((raw, dc) => {
                const r = selected.row + dr;
                const c = selected.col + dc;
                if (r >= VISIBLE_ROWS || c >= VISIBLE_COLS) return;
                const trimmed = raw.trim();
                if (trimmed.startsWith("=")) {
                    unit.setCell(r, c, {formula: trimmed, value: null});
                } else if (trimmed !== "" && !Number.isNaN(Number(trimmed.replace(/,/g, "")))) {
                    unit.setCell(r, c, {formula: "", value: Number(trimmed.replace(/,/g, ""))});
                } else {
                    unit.setCell(r, c, {formula: "", value: raw});
                }
            });
        });
        setSelection({
            anchor: selected,
            focus: {
                row: Math.min(VISIBLE_ROWS - 1, selected.row + grid.length - 1),
                col: Math.min(VISIBLE_COLS - 1, selected.col + Math.max(0, (grid[0]?.length ?? 1) - 1)),
            },
        });
        onSheetMutated();
    };

    const activeFmt = typeof selectedCell.numberFormat === "string" ? selectedCell.numberFormat : "";
    const activeAlign = typeof selectedCell.align === "string" ? selectedCell.align : "";
    const activeCond = typeof selectedCell.condFormat === "string" ? selectedCell.condFormat : "";
    const isMergedActive = (Number(selectedCell.mergeRows ?? 1) || 1) > 1 || (Number(selectedCell.mergeCols ?? 1) || 1) > 1;
    const maxChartVal = Math.max(1, ...chartData.map(d => Math.abs(d.value)));

    const selectionSummary = useMemo(() => {
        let count = 0;
        let numCount = 0;
        let sum = 0;
        for (let r = normSel.r0; r <= normSel.r1; r++) {
            for (let c = normSel.c0; c <= normSel.c1; c++) {
                const v = evaluator.evaluateCell(r, c);
                if (v !== null && v !== undefined && v !== "") count++;
                if (typeof v === "number" && Number.isFinite(v)) {
                    numCount++;
                    sum += v;
                }
            }
        }
        return {count, numCount, sum, avg: numCount > 0 ? sum / numCount : 0};
    }, [normSel, evaluator]);

    return (
        <div className={`sheet-full-stage ${look === "space" ? "look-space-stage" : "look-classic-stage"}`}>
            {/* AI Space Minimal Data Bar vs Classic Full Spreadsheet Ribbon */}
            {look === "space" ? (
                <div className="space-toolbar no-print">
                    <div className="space-toolbar-left">
                        <button type="button" className="space-icon-btn" onClick={() => { unit.undo(); onSheetMutated(); }} title="실행 취소 (⌘Z)">
                            <Undo2 size={14} />
                        </button>
                        <button type="button" className="space-icon-btn" onClick={() => { unit.redo(); onSheetMutated(); }} title="다시 실행 (⌘⇧Z)">
                            <Redo2 size={14} />
                        </button>
                        <div className="space-divider" />
                        <button
                            type="button"
                            className={`space-icon-btn ${activeFmt === "currency" ? "active" : ""}`}
                            onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "currency" ? "" : "currency") as NumberFormatPreset})}
                            title="통화 서식"
                        >
                            <DollarSign size={14} />
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${activeFmt === "percent" ? "active" : ""}`}
                            onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "percent" ? "" : "percent") as NumberFormatPreset})}
                            title="퍼센트 서식"
                        >
                            <Percent size={14} />
                        </button>
                        <button type="button" className="space-btn" onClick={handleAutoSum} title="선택 범위 합계 (=SUM)">
                            <Sigma size={13} /><span>합계</span>
                        </button>
                        <div className="space-divider" />
                        <button type="button" className="space-icon-btn" onClick={() => handleSortColumn("asc")} title="오름차순 정렬">
                            <ArrowUpAZ size={14} />
                        </button>
                        <button type="button" className="space-icon-btn" onClick={() => handleSortColumn("desc")} title="내림차순 정렬">
                            <ArrowDownZA size={14} />
                        </button>
                        <button
                            type="button"
                            className={`space-btn ${activeCond === "databar" ? "active" : ""}`}
                            onClick={() => applyPatchToSelection({condFormat: activeCond === "databar" ? "" : "databar"})}
                            title="데이터 막대"
                        >
                            <SlidersHorizontal size={13} /><span>막대</span>
                        </button>
                        <button
                            type="button"
                            className={`space-btn ${freezeTopRow ? "active" : ""}`}
                            onClick={() => setFreezeTopRow(f => !f)}
                            title="1행 틀 고정"
                        >
                            <PanelTop size={13} /><span>고정</span>
                        </button>
                        <button
                            type="button"
                            className={`space-btn ${chartOpen ? "active" : ""}`}
                            onClick={() => setChartOpen(o => !o)}
                            title="실시간 차트 토글"
                        >
                            <BarChart3 size={13} /><span>차트</span>
                        </button>
                    </div>

                    <div className="space-toolbar-right">
                        {selectionSummary.numCount > 0 && (
                            <span className="space-kpi-pill">
                                합계 <strong>{Math.round(selectionSummary.sum).toLocaleString()}</strong>
                                {selectionSummary.numCount > 1 && (
                                    <> · 평균 <strong>{Math.round(selectionSummary.avg).toLocaleString()}</strong></>
                                )}
                            </span>
                        )}
                        <button
                            type="button"
                            className="space-btn"
                            onClick={() =>
                                triggerBinaryDownload(
                                    `${primaryUnit.id}.xlsx`,
                                    sheetsToXlsxBytes(tabs.map(t => ({name: t.name, unit: t.unit}))),
                                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                )
                            }
                            title="Excel (.xlsx) 내보내기"
                        >
                            <FileSpreadsheet size={13} /><span>XLSX</span>
                        </button>
                        <button
                            type="button"
                            className="space-btn"
                            onClick={() => triggerBinaryDownload(`${unit.id}.csv`, sheetToCsv(unit, VISIBLE_ROWS, VISIBLE_COLS), "text/csv;charset=utf-8")}
                            title="CSV 내보내기"
                        >
                            <Download size={13} /><span>CSV</span>
                        </button>
                        <input ref={csvInputRef} type="file" accept=".csv,.tsv,.txt" style={{display: "none"}} onChange={handleCsvImportFile} />
                        <input ref={xlsxInputRef} type="file" accept=".xlsx" style={{display: "none"}} onChange={handleXlsxImportFile} />
                    </div>
                </div>
            ) : (
            <div className="ribbon no-print">
                <div className="ribbon-group">
                    <button type="button" className="tool-btn" onClick={() => { unit.undo(); onSheetMutated(); }} title="실행 취소 (⌘Z)">
                        <Undo2 size={15} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => { unit.redo(); onSheetMutated(); }} title="다시 실행 (⌘⇧Z)">
                        <Redo2 size={15} />
                    </button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <button
                        type="button"
                        className={`tool-btn ${selectedCell.bold ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({bold: !(selectedCell.bold === true)})}
                        title="굵게 (⌘B)"
                    >
                        <Bold size={15} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${selectedCell.italic ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({italic: !(selectedCell.italic === true)})}
                        title="기울임 (⌘I)"
                    >
                        <Italic size={15} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "text" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "text" ? null : "text"))}
                        title="글자 색상"
                    >
                        <Palette size={15} style={{color: typeof selectedCell.textColor === "string" && selectedCell.textColor ? selectedCell.textColor : undefined}} />
                    </button>
                    {openPopover === "text" && (
                        <div className="ribbon-popover" style={{left: 40}}>
                            <div className="popover-label">글자 색상</div>
                            <div className="swatch-row">
                                {TEXT_SWATCHES.map(c => (
                                    <button key={c || "def"} type="button" className="swatch" style={{background: c || "#ffffff"}} title={c || "기본"} onClick={() => { applyPatchToSelection({textColor: c}); setOpenPopover(null); }} />
                                ))}
                            </div>
                        </div>
                    )}
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "fill" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "fill" ? null : "fill"))}
                        title="셀 배경색"
                    >
                        <PaintBucket size={15} />
                    </button>
                    {openPopover === "fill" && (
                        <div className="ribbon-popover" style={{left: 72}}>
                            <div className="popover-label">셀 채우기 색상</div>
                            <div className="swatch-row">
                                {FILL_SWATCHES.map(c => (
                                    <button key={c || "none"} type="button" className="swatch" style={{background: c || "#ffffff"}} title={c || "없음"} onClick={() => { applyPatchToSelection({fill: c}); setOpenPopover(null); }} />
                                ))}
                            </div>
                        </div>
                    )}
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => applyPatchToSelection({bold: false, italic: false, fill: "", textColor: "", align: "", numberFormat: ""})}
                        title="선택 범위 서식 지우기"
                    >
                        <Eraser size={15} />
                    </button>
                </div>

                <div className="ribbon-group">
                    <button type="button" className={`tool-btn ${activeAlign === "left" ? "active" : ""}`} onClick={() => applyPatchToSelection({align: "left"})} title="왼쪽 정렬"><AlignLeft size={15} /></button>
                    <button type="button" className={`tool-btn ${activeAlign === "center" ? "active" : ""}`} onClick={() => applyPatchToSelection({align: "center"})} title="가운데 정렬"><AlignCenter size={15} /></button>
                    <button type="button" className={`tool-btn ${activeAlign === "right" ? "active" : ""}`} onClick={() => applyPatchToSelection({align: "right"})} title="오른쪽 정렬"><AlignRight size={15} /></button>
                </div>

                <div className="ribbon-group">
                    <button
                        type="button"
                        className={`tool-btn ${activeFmt === "currency" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "currency" ? "" : "currency") as NumberFormatPreset})}
                        title="원화 통화 서식 (₩#,##0)"
                    >
                        <span style={{fontWeight: 700, fontSize: 13}}>₩</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${activeFmt === "usd" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "usd" ? "" : "usd") as NumberFormatPreset})}
                        title="달러 통화 서식 ($#,##0.00)"
                    >
                        <DollarSign size={14} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${activeFmt === "percent" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "percent" ? "" : "percent") as NumberFormatPreset})}
                        title="퍼센트 서식 (0.0%)"
                    >
                        <Percent size={14} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${activeFmt === "number" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "number" ? "" : "number") as NumberFormatPreset})}
                        title="소수점 숫자 서식 (#,##0.00)"
                    >
                        <Hash size={14} />
                    </button>
                </div>

                <div className="ribbon-group">
                    <button type="button" className="tool-btn" onClick={handleAutoSum} title="선택 범위 또는 위쪽 숫자 자동 합계 (=SUM)">
                        <Sigma size={14} />
                        <span>자동 합계</span>
                    </button>
                    <button type="button" className="tool-btn" onClick={() => handleSortColumn("asc")} title="현재 열 오름차순 정렬">
                        <ArrowUpAZ size={15} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => handleSortColumn("desc")} title="현재 열 내림차순 정렬">
                        <ArrowDownZA size={15} />
                    </button>
                </div>

                <div className="ribbon-group">
                    <button type="button" className="tool-btn" onClick={() => { unit.insertRows(selected.row, 1); onSheetMutated(); }} title="위에 행 삽입">
                        <Rows3 size={14} />
                        <span>+행</span>
                    </button>
                    <button type="button" className="tool-btn" onClick={() => { unit.deleteRows(selected.row, 1); onSheetMutated(); }} title="현재 행 삭제">
                        <Trash2 size={13} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => { unit.insertColumns(selected.col, 1); onSheetMutated(); }} title="왼쪽에 열 삽입">
                        <Columns3 size={14} />
                        <span>+열</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${isMergedActive ? "active" : ""}`}
                        onClick={handleToggleMerge}
                        title="선택 셀 병합 / 병합 해제"
                    >
                        <Combine size={14} />
                        <span>병합</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${activeCond === "databar" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({condFormat: activeCond === "databar" ? "" : "databar"})}
                        title="조건부 서식: 데이터 막대"
                    >
                        <SlidersHorizontal size={14} />
                        <span>막대</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${activeCond === "heat" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({condFormat: activeCond === "heat" ? "" : "heat"})}
                        title="조건부 서식: 히트맵 색상 스케일"
                    >
                        <Flame size={14} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${freezeTopRow ? "active" : ""}`}
                        onClick={() => setFreezeTopRow(f => !f)}
                        title="1행 틀 고정 (Freeze Top Row)"
                    >
                        <PanelTop size={14} />
                        <span>틀 고정</span>
                    </button>
                </div>

                <div className="ribbon-group" style={{marginLeft: "auto"}}>
                    <button
                        type="button"
                        className={`tool-btn ${chartOpen ? "active" : ""}`}
                        onClick={() => setChartOpen(o => !o)}
                        title="실시간 인라인 차트 패널"
                    >
                        <BarChart3 size={15} />
                        <span>차트</span>
                    </button>
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => xlsxInputRef.current?.click()}
                        title="Excel (.xlsx) 가져오기"
                    >
                        <Upload size={14} />
                        <span>XLSX</span>
                    </button>
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() =>
                            triggerBinaryDownload(
                                `${primaryUnit.id}.xlsx`,
                                sheetsToXlsxBytes(tabs.map(t => ({name: t.name, unit: t.unit}))),
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            )
                        }
                        title="Excel (.xlsx) 멀티시트 내보내기"
                    >
                        <FileSpreadsheet size={14} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => csvInputRef.current?.click()} title="CSV 가져오기">
                        <Upload size={13} />
                        <span>CSV</span>
                    </button>
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => triggerBinaryDownload(`${unit.id}.csv`, sheetToCsv(unit, VISIBLE_ROWS, VISIBLE_COLS), "text/csv;charset=utf-8")}
                        title="CSV 내보내기"
                    >
                        <Download size={14} />
                    </button>
                    <input ref={csvInputRef} type="file" accept=".csv,.tsv,.txt" style={{display: "none"}} onChange={handleCsvImportFile} />
                    <input ref={xlsxInputRef} type="file" accept=".xlsx" style={{display: "none"}} onChange={handleXlsxImportFile} />
                </div>
            </div>
            )}

            {pendingProposals.map(proposal => {
                if (proposal.preview.kind !== "sheet") return null;
                return (
                    <div key={proposal.id} className="proposal-banner" style={{margin: "8px 16px"}}>
                        <div className="proposal-header" style={{marginBottom: 0}}>
                            <div className="proposal-title" style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                <Sparkles size={15} />
                                <span>AI Sheet Proposal ({proposal.id}) · {proposal.rationale}</span>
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
                    </div>
                );
            })}

            <div className="formula-bar">
                <span className="cell-ref">{formatRangeRef(selection)}</span>
                <span className="fx-badge">fx</span>
                <input
                    className="formula-input"
                    value={formulaInput}
                    onChange={e => setFormulaInput(e.target.value)}
                    onKeyDown={e => {
                        if (e.key === "Enter") {
                            commitCell(formulaInput);
                            viewportRef.current?.focus();
                        }
                    }}
                    placeholder={'값 또는 수식 입력 (예: =SUM(B2:B4), =SUMIF(B2:B4, ">=40000"), =VLOOKUP(...))'}
                />
                <button type="button" className="btn-xs" onClick={() => commitCell(formulaInput)}>
                    적용
                </button>
            </div>

            <div className="sheet-workspace-row">
                <div
                    ref={viewportRef}
                    className="sheet-canvas-viewport"
                    tabIndex={0}
                    onScroll={e => setScrollTop(e.currentTarget.scrollTop)}
                    onKeyDown={handleGridKeyDown}
                    onPaste={handleGridPaste}
                >
                    <canvas
                        ref={canvasRef}
                        style={{cursor: hoverCursor}}
                        onPointerDown={handleCanvasPointerDown}
                        onPointerMove={handleCanvasPointerMove}
                        onPointerUp={handleCanvasPointerUp}
                        onDoubleClick={handleCanvasDoubleClick}
                    />
                    {editing && (
                        <input
                            autoFocus
                            className="sheet-dom-overlay"
                            style={{
                                left: colOffsets[selected.col],
                                top: rowOffsets[selected.row],
                                width: colWidths[selected.col],
                                height: rowHeights[selected.row],
                            }}
                            value={draft}
                            onChange={e => setDraft(e.target.value)}
                            onBlur={() => commitCell(draft)}
                            onKeyDown={e => {
                                if (e.key === "Enter") {
                                    e.preventDefault();
                                    commitCell(draft);
                                    const nextRow = Math.min(VISIBLE_ROWS - 1, selected.row + 1);
                                    setSelection({anchor: {row: nextRow, col: selected.col}, focus: {row: nextRow, col: selected.col}});
                                    viewportRef.current?.focus();
                                } else if (e.key === "Tab") {
                                    e.preventDefault();
                                    commitCell(draft);
                                    const nextCol = Math.min(VISIBLE_COLS - 1, selected.col + 1);
                                    setSelection({anchor: {row: selected.row, col: nextCol}, focus: {row: selected.row, col: nextCol}});
                                    viewportRef.current?.focus();
                                } else if (e.key === "Escape") {
                                    setEditing(false);
                                    viewportRef.current?.focus();
                                }
                            }}
                        />
                    )}
                </div>

                {/* Live Interactive SVG Chart Panel */}
                {chartOpen && (
                    <aside className="sheet-chart-panel no-print">
                        <div className="sheet-chart-header">
                            <span style={{display: "inline-flex", alignItems: "center", gap: 6, fontWeight: 700, fontSize: 12, color: "#0f172a"}}>
                                <BarChart3 size={14} color="#059669" /> 실시간 데이터 차트
                            </span>
                            <button type="button" className="tool-btn" style={{padding: 2}} onClick={() => setChartOpen(false)} title="차트 닫기">
                                <X size={13} />
                            </button>
                        </div>
                        <div className="sheet-chart-sub">
                            {normSel.r1 > normSel.r0 ? `선택 범위 ${formatRangeRef(selection)} 연동` : "기본 매출 범위 A2:B4 실시간 연동"}
                        </div>
                        {chartData.length === 0 ? (
                            <div className="sheet-chart-empty">
                                숫자가 포함된 2개 열(예: A2:B4)을 드래그하면 실시간 막대 차트가 그려집니다.
                            </div>
                        ) : (
                            <div className="sheet-chart-bars">
                                {chartData.map((item, idx) => {
                                    const pct = Math.max(4, Math.round((Math.abs(item.value) / maxChartVal) * 100));
                                    const colors = ["#2563eb", "#059669", "#4f46e5", "#d97706", "#0891b2", "#db2777"];
                                    return (
                                        <div key={`${item.label}-${idx}`} className="chart-bar-row">
                                            <div className="chart-bar-meta">
                                                <span className="chart-bar-label">{item.label}</span>
                                                <span className="chart-bar-val">{item.value.toLocaleString("ko-KR")}</span>
                                            </div>
                                            <div className="chart-bar-track">
                                                <div
                                                    className="chart-bar-fill"
                                                    style={{width: `${pct}%`, background: colors[idx % colors.length]}}
                                                />
                                            </div>
                                        </div>
                                    );
                                })}
                            </div>
                        )}
                        <div className="sheet-chart-hint">
                            셀 값을 수정하거나 우하단 파란 핸들을 드래그해 자동 채우기(AutoFill)하면 차트가 즉시 갱신됩니다.
                        </div>
                    </aside>
                )}
            </div>

            <div className="sheet-tabs-bar">
                <div className="sheet-tabs-list">
                    {tabs.map((tab, idx) => (
                        <button
                            key={tab.id}
                            type="button"
                            className={`sheet-tab-pill ${idx === safeTabIdx ? "active" : "inactive"}`}
                            onClick={() => {
                                setActiveTabIdx(idx);
                                setEditing(false);
                                setSelection({anchor: {row: 1, col: 0}, focus: {row: 1, col: 0}});
                            }}
                            onDoubleClick={() => {
                                const nextName = window.prompt("시트 이름 변경", tab.name);
                                if (nextName && nextName.trim()) {
                                    setTabs(prev => prev.map((t, i) => (i === idx ? {...t, name: nextName.trim()} : t)));
                                }
                            }}
                            title="클릭하여 시트 전환 · 더블클릭하여 이름 변경"
                        >
                            {tab.name}
                        </button>
                    ))}
                    <button
                        type="button"
                        className="sheet-tab-add"
                        onClick={handleAddSheetTab}
                        title="새 시트 탭 추가"
                    >
                        <Plus size={13} />
                    </button>
                </div>
                <span style={{color: "#64748b", fontSize: 11}}>
                    {colIndexToLabel(selected.col)}{selected.row + 1} 계산값:{" "}
                    <strong>
                        {selectedEval === null || selectedEval === undefined
                            ? "-"
                            : formatCellValue(selectedEval, activeFmt)}
                    </strong>
                    {selectedCell.note ? ` · 노트: ${selectedCell.note}` : ""}
                </span>

                <div className="sheet-agg-bar">
                    <span>개수: <strong>{rangeSummary.count}</strong></span>
                    {rangeSummary.numCount > 0 && (
                        <>
                            <span>합계: <strong>{rangeSummary.sum.toLocaleString("ko-KR")}</strong></span>
                            <span>평균: <strong>{Number(rangeSummary.avg.toFixed(1)).toLocaleString("ko-KR")}</strong></span>
                        </>
                    )}
                </div>
            </div>
        </div>
    );
}
