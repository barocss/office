import type {NodeJSON} from "@barocss/doc-sync";
import {SafeFormulaEvaluator, formatCellValue, parseCellRef} from "@barocss/office-sheet";
import type {NumberFormatPreset} from "@barocss/office-sheet";
import {DocUnit, SheetUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {NotebookFacade} from "./notebook.js";
import type {NotebookChartOutput, NotebookTableOutput} from "./notebook.js";

function collectWorkspaceSheetsMap(workspace: Workspace): Record<string, SheetUnit> {
    const sheets: Record<string, SheetUnit> = {};
    for (const meta of workspace.listUnits()) {
        if (meta.kind === "sheet") {
            const u = workspace.openUnit(meta.id);
            if (u instanceof SheetUnit) {
                sheets[meta.id] = u;
                if (meta.title) sheets[meta.title] = u;
            }
        }
    }
    return sheets;
}

export interface LiveBindingEntry {
    targetUnitId: string;
    targetKind: "doc" | "slide" | "spec";
    location: string;
    sourceSheetId: string;
    cellRef: string;
    formatOverride?: string;
    previousValue: string | null;
    currentValue: string;
    stale: boolean;
    error?: string;
}

export interface BindingSyncReport {
    totalBindings: number;
    updatedCount: number;
    staleCount: number;
    errorCount: number;
    bindings: LiveBindingEntry[];
}

/**
 * Matches inline cross-unit data bindings:
 *   {{sheet-q4-rev!B5}}
 *   {{sheet-q4-rev!B5:currency}}
 *   {{sheet-q4-rev!B5 => ₩145,000,000}}
 *   {{sheet-q4-rev!B5:percent => 42.8%}}
 */
export const BINDING_TOKEN_RE =
    /\{\{([a-zA-Z0-9._-]+)!([A-Za-z0-9_-]{1,48})(?::([a-zA-Z]+))?(?:\s*=>\s*([^}]*))?\}\}/g;

/**
 * Formats text containing `{{sheet!A1 => value}}` tokens for clean presentation display
 * (stripping binding syntax so slides/SVG previews show the clean evaluated metric).
 */
export function formatBindingDisplay(text: string): string {
    return text.replace(BINDING_TOKEN_RE, (_m, sheetId: string, cellRef: string, _fmt: string | undefined, cached: string | undefined) => {
        const val = cached?.trim();
        return val ? val : `${sheetId}!${cellRef.toUpperCase()}`;
    });
}

/**
 * Evaluates a single `sheetId!CellRef` binding against a live Workspace.
 */
export function resolveSheetBinding(
    workspace: Workspace,
    sheetId: string,
    cellRef: string,
    formatOverride?: string,
): {value: string; error?: string} {
    const meta = workspace.getUnitMeta(sheetId);
    if (!meta) {
        return {value: "#REF!", error: `Source unit not found: ${sheetId}`};
    }
    // Support live Executable Notebook cell bindings (`{{nb-q4!total_rev}}`, v1.5.0)
    if (meta.kind === "notebook") {
        const unit = workspace.openUnit(sheetId);
        if (!(unit instanceof DocUnit)) {
            return {value: "#REF!", error: `Unit ${sheetId} is not a Notebook DocUnit`};
        }
        return new NotebookFacade(workspace, unit).readCellBindingValue(cellRef, formatOverride);
    }
    if (meta.kind !== "sheet") {
        return {value: "#REF!", error: `Sheet unit not found: ${sheetId}`};
    }
    const unit = workspace.openUnit(sheetId);
    if (!(unit instanceof SheetUnit)) {
        return {value: "#REF!", error: `Unit ${sheetId} is not a SheetUnit`};
    }
    const coord = parseCellRef(cellRef.toUpperCase());
    if (!coord) {
        return {value: "#REF!", error: `Invalid cell reference: ${cellRef}`};
    }
    const evaluator = new SafeFormulaEvaluator(unit, {sheets: collectWorkspaceSheetsMap(workspace)});
    const rawVal = evaluator.evaluateCell(coord.row, coord.col);
    const cell = unit.getCell(coord.row, coord.col);
    const fmt = (formatOverride || (typeof cell.numberFormat === "string" ? cell.numberFormat : "") || "general") as NumberFormatPreset;
    const formatted = formatCellValue(rawVal, fmt);
    if (typeof rawVal === "string" && /^#[A-Z0-9/]+[!?]$/.test(rawVal)) {
        return {value: rawVal, error: `Formula error in ${sheetId}!${cellRef}: ${rawVal}`};
    }
    return {value: formatted || String(rawVal ?? "")};
}

/**
 * Evaluates a 2-column A1 range (e.g. `A2:B4`) from a live SheetUnit into chart series data.
 * Column 0 of the range provides labels; column 1 (or the last column) provides numeric values.
 */
export function resolveSheetChartData(
    workspace: Workspace,
    sheetId: string,
    rangeRef: string,
): {data: Array<{label: string; value: number}>; error?: string} {
    const meta = workspace.getUnitMeta(sheetId);
    if (!meta) {
        return {data: [], error: `Source unit not found: ${sheetId}`};
    }
    if (meta.kind === "notebook") {
        const unit = workspace.openUnit(sheetId);
        if (!(unit instanceof DocUnit)) {
            return {data: [], error: `Unit ${sheetId} is not a Notebook DocUnit`};
        }
        const nb = new NotebookFacade(workspace, unit);
        const needle = rangeRef.trim();
        let spec = nb.getSpec();
        let cell =
            spec.cells.find(c => c.name === needle || c.id === needle) ??
            spec.cells.find(c => c.name.toLowerCase() === needle.toLowerCase() || c.id.toLowerCase() === needle.toLowerCase());
        if (!cell) {
            return {data: [], error: `Notebook cell not found: ${rangeRef}`};
        }
        if (cell.type !== "markdown" && cell.outputKind === "none" && !cell.outputJson) {
            nb.readCellBindingValue(cell.id);
            spec = nb.getSpec();
            cell = spec.cells.find(c => c.id === cell!.id) ?? cell;
        }
        if (cell.outputKind === "error") {
            return {data: [], error: `Notebook cell error in ${sheetId}!${cell.name || cell.id}`};
        }
        if (cell.outputKind === "chart" && cell.outputJson) {
            try {
                const parsed = JSON.parse(cell.outputJson) as NotebookChartOutput;
                if (parsed && Array.isArray(parsed.data)) {
                    return {
                        data: parsed.data.map((pt, i) => ({
                            label: pt.label !== undefined && pt.label !== null ? String(pt.label) : `Item ${i + 1}`,
                            value: typeof pt.value === "number" && Number.isFinite(pt.value) ? pt.value : Number(pt.value) || 0,
                        })),
                    };
                }
            } catch {
                return {data: [], error: `Invalid chart output in ${sheetId}!${rangeRef}`};
            }
        }
        if (cell.outputKind === "table" && cell.outputJson) {
            try {
                const parsed = JSON.parse(cell.outputJson) as NotebookTableOutput;
                if (parsed && Array.isArray(parsed.columns) && parsed.columns.length >= 1 && Array.isArray(parsed.rows)) {
                    const labelCol = parsed.columns[0];
                    const valCol = parsed.columns[parsed.columns.length > 1 ? parsed.columns.length - 1 : 0];
                    const data: Array<{label: string; value: number}> = [];
                    for (let i = 0; i < parsed.rows.length; i++) {
                        const row = parsed.rows[i];
                        const rawLabel = row[labelCol];
                        const rawVal = row[valCol];
                        const num = typeof rawVal === "number" ? rawVal : Number(String(rawVal ?? "").replace(/[₩$,%\s,]/g, ""));
                        if (Number.isFinite(num)) {
                            data.push({
                                label: rawLabel !== null && rawLabel !== undefined && String(rawLabel).trim() ? String(rawLabel) : `Row ${i + 1}`,
                                value: num,
                            });
                        }
                    }
                    return {data};
                }
            } catch {
                return {data: [], error: `Invalid table output in ${sheetId}!${rangeRef}`};
            }
        }
        return {data: [], error: `Notebook cell ${sheetId}!${rangeRef} does not produce chart or table series`};
    }
    if (meta.kind !== "sheet") {
        return {data: [], error: `Sheet unit not found: ${sheetId}`};
    }
    const unit = workspace.openUnit(sheetId);
    if (!(unit instanceof SheetUnit)) {
        return {data: [], error: `Unit ${sheetId} is not a SheetUnit`};
    }
    const parts = rangeRef.trim().toUpperCase().split(":");
    const start = parseCellRef(parts[0] ?? "");
    const end = parseCellRef(parts[1] ?? parts[0] ?? "");
    if (!start || !end) {
        return {data: [], error: `Invalid chart range: ${rangeRef}`};
    }
    const r0 = Math.min(start.row, end.row);
    const r1 = Math.max(start.row, end.row);
    const c0 = Math.min(start.col, end.col);
    const c1 = Math.max(start.col, end.col);
    const valCol = c1 > c0 ? c1 : c0;

    const evaluator = new SafeFormulaEvaluator(unit, {sheets: collectWorkspaceSheetsMap(workspace)});
    const data: Array<{label: string; value: number}> = [];
    for (let r = r0; r <= r1; r++) {
        const rawLabel = evaluator.evaluateCell(r, c0);
        const rawVal = evaluator.evaluateCell(r, valCol);
        const label = rawLabel === null || rawLabel === undefined || String(rawLabel).trim() === "" ? `Row ${r + 1}` : String(rawLabel);
        const num = typeof rawVal === "number" ? rawVal : Number(String(rawVal ?? "").replace(/[₩$,%\s,]/g, ""));
        if (Number.isFinite(num)) {
            data.push({label, value: num});
        }
    }
    return {data};
}

function rewriteTextBindings(
    workspace: Workspace,
    text: string,
    targetUnitId: string,
    targetKind: "doc" | "slide" | "spec",
    location: string,
    entries: LiveBindingEntry[],
): {nextText: string; changed: boolean} {
    let changed = false;
    const nextText = text.replace(
        BINDING_TOKEN_RE,
        (fullMatch, sheetId: string, cellRef: string, fmt: string | undefined, cached: string | undefined) => {
            const meta = workspace.getUnitMeta(sheetId);
            const normalizedRef = meta?.kind === "notebook" ? cellRef : cellRef.toUpperCase();
            const resolved = resolveSheetBinding(workspace, sheetId, normalizedRef, fmt);
            const prevVal = cached !== undefined ? cached.trim() : null;
            const stale = prevVal !== resolved.value;
            entries.push({
                targetUnitId,
                targetKind,
                location,
                sourceSheetId: sheetId,
                cellRef: normalizedRef,
                formatOverride: fmt,
                previousValue: prevVal,
                currentValue: resolved.value,
                stale,
                ...(resolved.error ? {error: resolved.error} : {}),
            });
            const fmtPart = fmt ? `:${fmt}` : "";
            const rebuilt = `{{${sheetId}!${normalizedRef}${fmtPart} => ${resolved.value}}}`;
            if (rebuilt !== fullMatch) changed = true;
            return rebuilt;
        },
    );
    return {nextText, changed};
}

function walkNodeTreeForBindings(
    workspace: Workspace,
    node: NodeJSON,
    targetUnitId: string,
    targetKind: "doc" | "slide" | "spec",
    pathLabel: string,
    entries: LiveBindingEntry[],
    mutate: boolean,
): boolean {
    let changed = false;

    // 1. Check inline text runs (Docs paragraphs/headings/table cells + Slide text-box paragraphs + Spec sections)
    //    AND native inline `binding` CRDT nodes stored inside `runs[]` (v1.4.0)
    if (Array.isArray(node.runs)) {
        for (let i = 0; i < node.runs.length; i++) {
            const run = node.runs[i] as Record<string, unknown> | undefined;
            if (!run) continue;
            if (run.type === "binding" && run.attrs && typeof run.attrs === "object") {
                const attrs = run.attrs as Record<string, unknown>;
                const sheetId = typeof attrs.unitId === "string" ? attrs.unitId : "";
                if (sheetId) {
                    const srcMeta = workspace.getUnitMeta(sheetId);
                    const rawRef = String(attrs.ref ?? "A1");
                    const cellRef = srcMeta?.kind === "notebook" ? rawRef : rawRef.toUpperCase();
                    const fmt = typeof attrs.format === "string" && attrs.format ? attrs.format : undefined;
                    const resolved = resolveSheetBinding(workspace, sheetId, cellRef, fmt);
                    const prevVal = typeof attrs.cachedValue === "string" && attrs.cachedValue ? attrs.cachedValue : null;
                    const stale = prevVal !== resolved.value;
                    entries.push({
                        targetUnitId,
                        targetKind,
                        location: `${pathLabel}.run[${i}].binding`,
                        sourceSheetId: sheetId,
                        cellRef,
                        formatOverride: fmt,
                        previousValue: prevVal,
                        currentValue: resolved.value,
                        stale,
                        ...(resolved.error ? {error: resolved.error} : {}),
                    });
                    if (stale) {
                        changed = true;
                        if (mutate) {
                            attrs.cachedValue = resolved.value;
                            attrs.syncedAt = new Date().toISOString();
                        }
                    }
                }
                continue;
            }
            if (!("text" in run) || typeof run.text !== "string") continue;
            if (!run.text.includes("{{")) continue;
            const res = rewriteTextBindings(workspace, run.text, targetUnitId, targetKind, `${pathLabel}.run[${i}]`, entries);
            if (res.changed) {
                changed = true;
                if (mutate) run.text = res.nextText;
            }
        }
    }

    // 2. Check Slide shape label attribute (e.g. KPI card shapes containing `{{sheet-q4-rev!B5}}`)
    if (node.attrs && typeof node.attrs.label === "string" && node.attrs.label.includes("{{")) {
        const res = rewriteTextBindings(workspace, node.attrs.label, targetUnitId, targetKind, `${pathLabel}.label`, entries);
        if (res.changed) {
            changed = true;
            if (mutate) node.attrs.label = res.nextText;
        }
    }

    // 2b. Native inline `binding` CRDT nodes inside Docs paragraphs (v1.4.0)
    if (node.type === "binding" && node.attrs && typeof node.attrs.unitId === "string" && node.attrs.unitId) {
        const sheetId = node.attrs.unitId;
        const srcMeta = workspace.getUnitMeta(sheetId);
        const rawRef = String(node.attrs.ref ?? "A1");
        const cellRef = srcMeta?.kind === "notebook" ? rawRef : rawRef.toUpperCase();
        const fmt = typeof node.attrs.format === "string" && node.attrs.format ? node.attrs.format : undefined;
        const resolved = resolveSheetBinding(workspace, sheetId, cellRef, fmt);
        const prevVal = typeof node.attrs.cachedValue === "string" && node.attrs.cachedValue ? node.attrs.cachedValue : null;
        const stale = prevVal !== resolved.value;
        entries.push({
            targetUnitId,
            targetKind,
            location: `${pathLabel}.binding`,
            sourceSheetId: sheetId,
            cellRef,
            formatOverride: fmt,
            previousValue: prevVal,
            currentValue: resolved.value,
            stale,
            ...(resolved.error ? {error: resolved.error} : {}),
        });
        if (stale) {
            changed = true;
            if (mutate) {
                node.attrs.cachedValue = resolved.value;
                node.attrs.syncedAt = new Date().toISOString();
            }
        }
    }

    // 2c. Live Sheet-bound Slide `chart` nodes (`sourceUnitId` + `sourceRange`, v1.4.0)
    if (
        node.type === "chart" &&
        node.attrs &&
        typeof node.attrs.sourceUnitId === "string" &&
        node.attrs.sourceUnitId.trim() &&
        typeof node.attrs.sourceRange === "string" &&
        node.attrs.sourceRange.trim()
    ) {
        const sheetId = node.attrs.sourceUnitId.trim();
        const srcMeta = workspace.getUnitMeta(sheetId);
        const rawRange = node.attrs.sourceRange.trim();
        const rangeRef = srcMeta?.kind === "notebook" ? rawRange : rawRange.toUpperCase();
        const resolved = resolveSheetChartData(workspace, sheetId, rangeRef);
        const nextJson = resolved.error ? String(node.attrs.dataJson ?? "[]") : JSON.stringify(resolved.data);
        const prevJson = typeof node.attrs.dataJson === "string" ? node.attrs.dataJson : "";
        const stale = !resolved.error && prevJson !== nextJson;
        entries.push({
            targetUnitId,
            targetKind,
            location: `${pathLabel}.chart`,
            sourceSheetId: sheetId,
            cellRef: rangeRef,
            previousValue: prevJson || null,
            currentValue: resolved.error ? "#REF!" : `${resolved.data.length} series points`,
            stale,
            ...(resolved.error ? {error: resolved.error} : {}),
        });
        if (stale) {
            changed = true;
            if (mutate) {
                node.attrs.dataJson = nextJson;
                node.attrs.lastSyncedAt = new Date().toISOString();
            }
        }
    }

    // 3. Recurse into children
    if (Array.isArray(node.children)) {
        for (let i = 0; i < node.children.length; i++) {
            const child = node.children[i];
            if (walkNodeTreeForBindings(workspace, child, targetUnitId, targetKind, `${pathLabel}/${child.type}[${i}]`, entries, mutate)) {
                changed = true;
            }
        }
    }

    return changed;
}

/**
 * Inspects all cross-unit `{{sheetId!CellRef}}` live bindings across Docs, Slides, and Specs without mutating.
 */
export function listCrossUnitBindings(workspace: Workspace, targetUnitId?: string): BindingSyncReport {
    const entries: LiveBindingEntry[] = [];
    for (const meta of workspace.listUnits()) {
        if (targetUnitId && meta.id !== targetUnitId) continue;
        if (meta.kind !== "doc" && meta.kind !== "slide" && meta.kind !== "spec") continue;
        const unit = workspace.openUnit(meta.id);
        if (!(unit instanceof DocUnit)) continue;
        const model = unit.readModel();
        walkNodeTreeForBindings(workspace, model, meta.id, meta.kind, meta.id, entries, false);
    }
    return {
        totalBindings: entries.length,
        updatedCount: 0,
        staleCount: entries.filter(e => e.stale).length,
        errorCount: entries.filter(e => Boolean(e.error)).length,
        bindings: entries,
    };
}

/**
 * Synchronizes all `{{sheetId!CellRef}}` live bindings in Docs, Slides, and Specs from live Sheet/Notebook results.
 */
export function syncCrossUnitBindings(workspace: Workspace, targetUnitId?: string): BindingSyncReport {
    const entries: LiveBindingEntry[] = [];
    let updatedCount = 0;

    for (const meta of workspace.listUnits()) {
        if (targetUnitId && meta.id !== targetUnitId) continue;
        if (meta.kind !== "doc" && meta.kind !== "slide" && meta.kind !== "spec") continue;
        const unit = workspace.openUnit(meta.id);
        if (!(unit instanceof DocUnit)) continue;

        const cloned = structuredClone(unit.readModel());
        const unitEntriesBefore = entries.length;
        const changed = walkNodeTreeForBindings(workspace, cloned, meta.id, meta.kind, meta.id, entries, true);
        if (changed) {
            const liveCount = unit.readModel().children?.length ?? 0;
            const nextChildren = cloned.children ?? [];
            unit.edit([
                ...(nextChildren.length > 0 ? [{op: "insert" as const, at: [0], content: nextChildren}] : []),
                ...(liveCount > 0 ? [{op: "delete" as const, at: [nextChildren.length], count: liveCount}] : []),
            ]);
            for (let i = unitEntriesBefore; i < entries.length; i++) {
                if (entries[i].stale) updatedCount++;
            }
        }
    }

    return {
        totalBindings: entries.length,
        updatedCount,
        staleCount: entries.filter(e => e.stale).length - updatedCount,
        errorCount: entries.filter(e => Boolean(e.error)).length,
        bindings: entries,
    };
}
