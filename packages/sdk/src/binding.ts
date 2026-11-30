import type {NodeJSON} from "@barocss/doc-sync";
import {SafeFormulaEvaluator, formatCellValue, parseCellRef} from "@barocss/office-sheet";
import type {NumberFormatPreset} from "@barocss/office-sheet";
import {DocUnit, SheetUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";

export interface LiveBindingEntry {
    targetUnitId: string;
    targetKind: "doc" | "slide";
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
    /\{\{([a-zA-Z0-9._-]+)!([A-Za-z]{1,3}\d{1,5})(?::([a-zA-Z]+))?(?:\s*=>\s*([^}]*))?\}\}/g;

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
    if (!meta || meta.kind !== "sheet") {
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
    const evaluator = new SafeFormulaEvaluator(unit);
    const rawVal = evaluator.evaluateCell(coord.row, coord.col);
    const cell = unit.getCell(coord.row, coord.col);
    const fmt = (formatOverride || (typeof cell.numberFormat === "string" ? cell.numberFormat : "") || "general") as NumberFormatPreset;
    const formatted = formatCellValue(rawVal, fmt);
    if (typeof rawVal === "string" && /^#[A-Z0-9/]+[!?]$/.test(rawVal)) {
        return {value: rawVal, error: `Formula error in ${sheetId}!${cellRef}: ${rawVal}`};
    }
    return {value: formatted || String(rawVal ?? "")};
}

function rewriteTextBindings(
    workspace: Workspace,
    text: string,
    targetUnitId: string,
    targetKind: "doc" | "slide",
    location: string,
    entries: LiveBindingEntry[],
): {nextText: string; changed: boolean} {
    let changed = false;
    const nextText = text.replace(
        BINDING_TOKEN_RE,
        (fullMatch, sheetId: string, cellRef: string, fmt: string | undefined, cached: string | undefined) => {
            const normalizedRef = cellRef.toUpperCase();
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
    targetKind: "doc" | "slide",
    pathLabel: string,
    entries: LiveBindingEntry[],
    mutate: boolean,
): boolean {
    let changed = false;

    // 1. Check inline text runs (Docs paragraphs/headings/table cells + Slide text-box paragraphs)
    if (Array.isArray(node.runs)) {
        for (let i = 0; i < node.runs.length; i++) {
            const run = node.runs[i];
            if (!run || !("text" in run) || typeof run.text !== "string") continue;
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
 * Inspects all cross-unit `{{sheetId!CellRef}}` live bindings across Docs and Slides without mutating.
 */
export function listCrossUnitBindings(workspace: Workspace, targetUnitId?: string): BindingSyncReport {
    const entries: LiveBindingEntry[] = [];
    for (const meta of workspace.listUnits()) {
        if (targetUnitId && meta.id !== targetUnitId) continue;
        if (meta.kind !== "doc" && meta.kind !== "slide") continue;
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
 * Synchronizes all `{{sheetId!CellRef}}` live bindings in Docs and Slides from live Sheet formula results.
 */
export function syncCrossUnitBindings(workspace: Workspace, targetUnitId?: string): BindingSyncReport {
    const entries: LiveBindingEntry[] = [];
    let updatedCount = 0;

    for (const meta of workspace.listUnits()) {
        if (targetUnitId && meta.id !== targetUnitId) continue;
        if (meta.kind !== "doc" && meta.kind !== "slide") continue;
        const unit = workspace.openUnit(meta.id);
        if (!(unit instanceof DocUnit)) continue;

        const cloned = structuredClone(unit.readModel());
        const unitEntriesBefore = entries.length;
        const changed = walkNodeTreeForBindings(workspace, cloned, meta.id, meta.kind, meta.id, entries, true);
        if (changed) {
            const liveCount = unit.readModel().children?.length ?? 0;
            const nextChildren = cloned.children ?? [];
            unit.edit([
                ...(liveCount > 0 ? [{op: "delete" as const, at: [0], count: liveCount}] : []),
                ...(nextChildren.length > 0 ? [{op: "insert" as const, at: [0], content: nextChildren}] : []),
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
