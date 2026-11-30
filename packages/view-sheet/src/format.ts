import type {SheetUnit} from "@barocss/office-core";
import {colIndexToLabel, colLabelToIndex, parseSparklineValue} from "./formula.js";
import type {EvalValue} from "./formula.js";

export type NumberFormatPreset = "" | "number" | "integer" | "currency" | "usd" | "percent";

/**
 * Formats an evaluated spreadsheet cell value according to its numberFormat preset.
 */
export function formatCellValue(value: EvalValue, numberFormat?: string): string {
    if (value === null || value === undefined || value === "") return "";
    if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
    if (typeof value === "string") {
        const spark = parseSparklineValue(value);
        if (spark) return `Sparkline (${spark.type}, ${spark.values.length}pts)`;
        return value;
    }

    const fmt = (numberFormat ?? "").toLowerCase().trim();
    if (fmt === "currency" || fmt === "krw") {
        return `₩${Math.round(value).toLocaleString("ko-KR")}`;
    }
    if (fmt === "usd") {
        return `$${value.toLocaleString("en-US", {minimumFractionDigits: 2, maximumFractionDigits: 2})}`;
    }
    if (fmt === "percent" || fmt === "%") {
        return `${(value * 100).toLocaleString("ko-KR", {minimumFractionDigits: 1, maximumFractionDigits: 1})}%`;
    }
    if (fmt === "number") {
        return value.toLocaleString("ko-KR", {minimumFractionDigits: 2, maximumFractionDigits: 2});
    }
    if (fmt === "integer") {
        return Math.round(value).toLocaleString("ko-KR");
    }
    return value.toLocaleString("ko-KR");
}

/**
 * Shifts relative A1 cell references in a formula by (dRow, dCol), respecting $ absolute anchors.
 * Example: shiftFormulaReferences("=SUM($B$2:B4)+C2", 1, 0) -> "=SUM($B$2:B5)+C3"
 */
export function shiftFormulaReferences(formula: string, dRow: number, dCol: number): string {
    if (!formula.trim().startsWith("=")) return formula;
    // Skip quoted string literals while shifting A1 refs
    let out = "";
    let i = 0;
    while (i < formula.length) {
        if (formula[i] === '"') {
            let j = i + 1;
            while (j < formula.length && formula[j] !== '"') j++;
            out += formula.slice(i, j + 1);
            i = j + 1;
            continue;
        }
        const rest = formula.slice(i);
        const m = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)(?![A-Za-z0-9_(])/.exec(rest);
        if (m) {
            const [full, absCol, colLetters, absRow, rowDigits] = m;
            const colIdx = colLabelToIndex(colLetters);
            const rowIdx = Number(rowDigits) - 1;
            if (colIdx >= 0 && rowIdx >= 0) {
                const nextCol = absCol ? colIdx : Math.max(0, colIdx + dCol);
                const nextRow = absRow ? rowIdx : Math.max(0, rowIdx + dRow);
                out += `${absCol}${colIndexToLabel(nextCol)}${absRow}${nextRow + 1}`;
                i += full.length;
                continue;
            }
        }
        out += formula[i];
        i++;
    }
    return out;
}

function escapeCsvCell(raw: string): string {
    if (/[",\r\n]/.test(raw)) return `"${raw.replace(/"/g, '""')}"`;
    return raw;
}

/**
 * Exports populated cells from a SheetUnit as RFC-4180 CSV text.
 */
export function sheetToCsv(unit: SheetUnit, maxRows = 200, maxCols = 52): string {
    const entries = unit.readRange({row: 0, column: 0, rowCount: maxRows, columnCount: maxCols, limit: 10_000});
    if (entries.length === 0) return "";
    let lastRow = 0;
    let lastCol = 0;
    const grid = new Map<string, string>();
    for (const e of entries) {
        const raw = typeof e.cell.formula === "string" && e.cell.formula
            ? e.cell.formula
            : e.cell.value === null || e.cell.value === undefined
              ? ""
              : String(e.cell.value);
        if (raw === "") continue;
        lastRow = Math.max(lastRow, e.row);
        lastCol = Math.max(lastCol, e.column);
        grid.set(`${e.row}:${e.column}`, raw);
    }
    const lines: string[] = [];
    for (let r = 0; r <= lastRow; r++) {
        const cols: string[] = [];
        for (let c = 0; c <= lastCol; c++) {
            cols.push(escapeCsvCell(grid.get(`${r}:${c}`) ?? ""));
        }
        lines.push(cols.join(","));
    }
    return lines.join("\n");
}

/**
 * Parses CSV or TSV clipboard/file text into a 2D array of string cells.
 */
export function parseDelimitedGrid(text: string, delimiter?: "," | "\t"): string[][] {
    const clean = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
    const sep = delimiter ?? (clean.includes("\t") ? "\t" : ",");
    const rows: string[][] = [];
    let row: string[] = [];
    let cell = "";
    let inQuotes = false;

    for (let i = 0; i < clean.length; i++) {
        const ch = clean[i];
        if (inQuotes) {
            if (ch === '"' && clean[i + 1] === '"') {
                cell += '"';
                i++;
            } else if (ch === '"') {
                inQuotes = false;
            } else {
                cell += ch;
            }
        } else if (ch === '"') {
            inQuotes = true;
        } else if (ch === sep) {
            row.push(cell);
            cell = "";
        } else if (ch === "\n") {
            row.push(cell);
            rows.push(row);
            row = [];
            cell = "";
        } else {
            cell += ch;
        }
    }
    if (cell.length > 0 || row.length > 0) {
        row.push(cell);
        rows.push(row);
    }
    return rows;
}
