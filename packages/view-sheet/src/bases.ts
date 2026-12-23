import type {SheetUnit} from "@barocss/office-core";
import {colIndexToLabel, SafeFormulaEvaluator} from "./formula.js";
import type {EvalValue} from "./formula.js";
import {formatCellValue} from "./format.js";
import {parseValidationRule} from "./validation.js";
import type {SheetValidationRule} from "./validation.js";

export interface BaseColumnDef {
    col: number;
    label: string;
    header: string;
    validation: SheetValidationRule | null;
    role: "title" | "status" | "owner" | "start" | "end" | "metric" | "generic";
}

export interface BaseRecordField {
    col: number;
    header: string;
    rawValue: EvalValue;
    formula: string;
    formatted: string;
    validation: SheetValidationRule | null;
}

export interface BaseRecord {
    rowIndex: number;
    title: string;
    status: string;
    owner: string;
    startDate: string;
    endDate: string;
    durationDays: number;
    metricValue: number | null;
    note: string;
    fields: BaseRecordField[];
}

export interface BaseDataset {
    columns: BaseColumnDef[];
    statusCol: number;
    statusOptions: string[];
    startCol: number;
    endCol: number;
    records: BaseRecord[];
    timelineStart: string;
    timelineEnd: string;
    totalDays: number;
}

const ISO_DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

export function parseIsoDateUtc(s: string): number | null {
    const trimmed = s.trim();
    if (!ISO_DATE_RE.test(trimmed)) return null;
    const ms = Date.parse(`${trimmed}T00:00:00Z`);
    return Number.isNaN(ms) ? null : ms;
}

export function formatIsoDateUtc(ms: number): string {
    const d = new Date(ms);
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth() + 1).padStart(2, "0");
    const day = String(d.getUTCDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
}

export function addDaysIso(isoDate: string, deltaDays: number): string {
    const ms = parseIsoDateUtc(isoDate);
    if (ms === null) return isoDate;
    return formatIsoDateUtc(ms + deltaDays * 86_400_000);
}

export function diffDaysIso(startIso: string, endIso: string): number {
    const s = parseIsoDateUtc(startIso);
    const e = parseIsoDateUtc(endIso);
    if (s === null || e === null) return 1;
    return Math.max(1, Math.round((e - s) / 86_400_000) + 1);
}

function inferColumnRole(header: string, col: number, validation: SheetValidationRule | null): BaseColumnDef["role"] {
    const h = header.trim().toLowerCase();
    if (col === 0) return "title";
    if (validation?.type === "list" || /상태|status|단계|stage|목표/.test(h)) return "status";
    if (/담당|owner|assignee|작성자|책임/.test(h)) return "owner";
    if (/시작|start/.test(h)) return "start";
    if (/마감|종료|end|due|완료일/.test(h)) return "end";
    if (/시간|일수|days|hours|매출|금액|예산|원가|비중/.test(h)) return "metric";
    return "generic";
}

/**
 * Extracts structured Bases records (Grid / Kanban / Timeline Gantt) directly from a CRDT SheetUnit
 * without maintaining any secondary store. Evaluates formula-backed headers in row 0.
 */
export function extractBaseDataset(
    unit: SheetUnit,
    evaluator: SafeFormulaEvaluator = new SafeFormulaEvaluator(unit),
    maxRows?: number,
    maxCols = 16,
): BaseDataset {
    const safeMaxCols = Math.min(maxCols, unit.columns);
    let resolvedMaxRows = maxRows !== undefined ? Math.min(maxRows, unit.rows) : undefined;
    if (resolvedMaxRows === undefined) {
        const sparseEntries = unit.readRange({
            row: 0,
            column: 0,
            rowCount: unit.rows,
            columnCount: safeMaxCols,
            limit: 20_000,
        });
        let maxPopRow = 0;
        for (const e of sparseEntries) {
            if (e.row > maxPopRow) maxPopRow = e.row;
        }
        resolvedMaxRows = Math.min(unit.rows, Math.max(64, maxPopRow + 1));
    }

    const columns: BaseColumnDef[] = [];
    for (let c = 0; c < safeMaxCols; c++) {
        const headerCell = unit.getCell(0, c);
        const evalHeader =
            typeof headerCell.formula === "string" && headerCell.formula.trim() !== ""
                ? evaluator.evaluateCell(0, c)
                : headerCell.value;
        const rawHeader =
            evalHeader !== null && evalHeader !== undefined ? String(evalHeader).trim() : "";
        if (!rawHeader) {
            // Check if column has any populated data rows before skipping
            let anyVal = false;
            for (let r = 1; r < Math.min(resolvedMaxRows, 16); r++) {
                const cell = unit.getCell(r, c);
                if ((cell.value !== null && cell.value !== undefined && cell.value !== "") || cell.formula) {
                    anyVal = true;
                    break;
                }
            }
            if (!anyVal) continue;
        }
        // Inspect first populated row for column validation
        let colVal: SheetValidationRule | null = null;
        for (let r = 1; r < Math.min(resolvedMaxRows, 16); r++) {
            const parsed = parseValidationRule(unit.getCell(r, c).validation);
            if (parsed) {
                colVal = parsed;
                break;
            }
        }
        const header = rawHeader || colIndexToLabel(c);
        columns.push({
            col: c,
            label: colIndexToLabel(c),
            header,
            validation: colVal,
            role: inferColumnRole(header, c, colVal),
        });
    }

    const statusColDef = columns.find(c => c.role === "status") ?? columns[columns.length - 1];
    const ownerColDef = columns.find(c => c.role === "owner");
    const startColDef = columns.find(c => c.role === "start");
    const endColDef = columns.find(c => c.role === "end");
    const metricColDef = columns.find(c => c.role === "metric");

    const baseAnchorMs = Date.UTC(2026, 11, 1); // 2026-12-01 deterministic anchor when sheet has no explicit dates
    const records: BaseRecord[] = [];
    const seenStatuses = new Set<string>();

    if (statusColDef?.validation?.type === "list") {
        for (const opt of statusColDef.validation.options) seenStatuses.add(opt);
    }

    for (let r = 1; r < resolvedMaxRows; r++) {
        let hasAnyContent = false;
        let isSummaryRow = false;
        for (const colDef of columns) {
            const cell = unit.getCell(r, colDef.col);
            const f = typeof cell.formula === "string" ? cell.formula.trim().toUpperCase() : "";
            if (f.startsWith("=SUM(") || f.startsWith("=AVERAGE(") || f.startsWith("=ROUND(AVERAGE(") || f.startsWith("=SUMPRODUCT(")) {
                isSummaryRow = true;
            }
            if ((cell.value !== null && cell.value !== undefined && String(cell.value).trim() !== "") || f) {
                hasAnyContent = true;
            }
        }
        if (!hasAnyContent || isSummaryRow) continue;

        const fields: BaseRecordField[] = columns.map(colDef => {
            const cell = unit.getCell(r, colDef.col);
            const ev = evaluator.evaluateCell(r, colDef.col);
            const nf = typeof cell.numberFormat === "string" ? cell.numberFormat : "";
            return {
                col: colDef.col,
                header: colDef.header,
                rawValue: ev,
                formula: typeof cell.formula === "string" ? cell.formula : "",
                formatted: ev === null || ev === undefined ? "" : formatCellValue(ev, nf),
                validation: parseValidationRule(cell.validation) ?? colDef.validation,
            };
        });

        const getField = (col: number | undefined) => (col === undefined ? undefined : fields.find(f => f.col === col));
        const titleField = fields[0];
        const statusField = getField(statusColDef?.col);
        const ownerField = getField(ownerColDef?.col);
        const startField = getField(startColDef?.col);
        const endField = getField(endColDef?.col);
        const metricField = getField(metricColDef?.col);

        const title = titleField?.formatted || `항목 ${r}`;
        const status = statusField?.formatted || "미분류";
        if (status) seenStatuses.add(status);

        const owner = ownerField?.formatted || "";
        const metricNum = typeof metricField?.rawValue === "number" ? metricField.rawValue : null;

        let startDate = startField && parseIsoDateUtc(startField.formatted) !== null ? startField.formatted.trim() : "";
        let endDate = endField && parseIsoDateUtc(endField.formatted) !== null ? endField.formatted.trim() : "";

        if (!startDate) {
            const offsetDays = (records.length % 5) * 2;
            startDate = formatIsoDateUtc(baseAnchorMs + offsetDays * 86_400_000);
        }
        if (!endDate) {
            const estDays = metricNum !== null && metricNum > 0 && metricNum <= 24 ? Math.max(1, Math.round(metricNum / 2)) : 3;
            endDate = addDaysIso(startDate, estDays - 1);
        }
        if ((parseIsoDateUtc(endDate) ?? 0) < (parseIsoDateUtc(startDate) ?? 0)) {
            endDate = startDate;
        }

        const primaryCell = unit.getCell(r, 0);
        records.push({
            rowIndex: r,
            title,
            status,
            owner,
            startDate,
            endDate,
            durationDays: diffDaysIso(startDate, endDate),
            metricValue: metricNum,
            note: typeof primaryCell.note === "string" ? primaryCell.note : "",
            fields,
        });
    }

    let minMs = baseAnchorMs;
    let maxMs = baseAnchorMs + 13 * 86_400_000;
    if (records.length > 0) {
        const starts = records.map(r => parseIsoDateUtc(r.startDate) ?? baseAnchorMs);
        const ends = records.map(r => parseIsoDateUtc(r.endDate) ?? baseAnchorMs);
        minMs = Math.min(...starts);
        maxMs = Math.max(minMs + 11 * 86_400_000, ...ends);
    }
    const timelineStart = formatIsoDateUtc(minMs);
    const timelineEnd = formatIsoDateUtc(maxMs);

    return {
        columns,
        statusCol: statusColDef?.col ?? 0,
        statusOptions: [...seenStatuses],
        startCol: startColDef?.col ?? -1,
        endCol: endColDef?.col ?? -1,
        records,
        timelineStart,
        timelineEnd,
        totalDays: diffDaysIso(timelineStart, timelineEnd),
    };
}
