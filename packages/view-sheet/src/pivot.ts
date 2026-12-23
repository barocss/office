import type {SheetUnit} from "@barocss/office-core";
import {SafeFormulaEvaluator, colIndexToLabel} from "./formula.js";

export interface PivotGroupRow {
    groupKey: string;
    count: number;
    sum: number;
    average: number;
    min: number;
    max: number;
}

export interface PivotSummaryResult {
    groupByCol: number;
    groupByLabel: string;
    valueCol: number;
    valueLabel: string;
    groups: PivotGroupRow[];
    grandTotal: number;
    totalCount: number;
}

/**
 * Deterministic Pivot Table aggregation over a SheetUnit (groups rows by a categorical column
 * and aggregates a numeric value column via SUM / AVERAGE / COUNT / MIN / MAX).
 * Scans actual sparse populated bounds up to `unit.rows` instead of capping at 100 rows.
 */
export function computePivotSummary(
    unit: SheetUnit,
    options: {
        groupByCol: number;
        valueCol: number;
        startRow?: number;
        endRow?: number;
        evaluator?: SafeFormulaEvaluator;
    },
): PivotSummaryResult {
    const startRow = options.startRow ?? 1;
    let endRow = options.endRow;
    if (endRow === undefined) {
        const entries = unit.readRange({
            row: 0,
            column: 0,
            rowCount: unit.rows,
            columnCount: unit.columns,
            limit: 50_000,
        });
        let maxPopRow = 0;
        for (const e of entries) {
            if (e.row > maxPopRow) maxPopRow = e.row;
        }
        endRow = Math.min(unit.rows - 1, maxPopRow);
    } else {
        endRow = Math.min(unit.rows - 1, endRow);
    }

    const ev = options.evaluator ?? new SafeFormulaEvaluator(unit);

    const rawGroupHeader = ev.evaluateCell(0, options.groupByCol);
    const rawValueHeader = ev.evaluateCell(0, options.valueCol);
    const groupHeader =
        rawGroupHeader !== null && rawGroupHeader !== undefined && String(rawGroupHeader).trim() !== ""
            ? String(rawGroupHeader).trim()
            : colIndexToLabel(options.groupByCol);
    const valueHeader =
        rawValueHeader !== null && rawValueHeader !== undefined && String(rawValueHeader).trim() !== ""
            ? String(rawValueHeader).trim()
            : colIndexToLabel(options.valueCol);

    const buckets = new Map<string, number[]>();
    for (let r = startRow; r <= endRow; r++) {
        const rawGroup = ev.evaluateCell(r, options.groupByCol);
        const rawVal = ev.evaluateCell(r, options.valueCol);
        if (rawGroup === null || rawGroup === undefined || String(rawGroup).trim() === "") continue;
        if (typeof rawVal !== "number" || !Number.isFinite(rawVal)) continue;

        // Skip summary footer rows like "합계 (SUM)" or "평균 (AVG)" (JS \b doesn't match Hangul)
        const label = String(rawGroup).trim();
        const rawRow0 = String(ev.evaluateCell(r, 0) ?? "").trim();
        if (/^(합계|평균|총계|소계|total|average|sum)(\s|\(|$)/i.test(rawRow0)) continue;

        const list = buckets.get(label) ?? [];
        list.push(rawVal);
        buckets.set(label, list);
    }

    const groups: PivotGroupRow[] = [];
    let grandTotal = 0;
    let totalCount = 0;
    for (const [groupKey, nums] of buckets.entries()) {
        const sum = nums.reduce((a, b) => a + b, 0);
        grandTotal += sum;
        totalCount += nums.length;
        groups.push({
            groupKey,
            count: nums.length,
            sum,
            average: nums.length > 0 ? sum / nums.length : 0,
            min: Math.min(...nums),
            max: Math.max(...nums),
        });
    }
    groups.sort((a, b) => b.sum - a.sum);

    return {
        groupByCol: options.groupByCol,
        groupByLabel: groupHeader,
        valueCol: options.valueCol,
        valueLabel: valueHeader,
        groups,
        grandTotal,
        totalCount,
    };
}
