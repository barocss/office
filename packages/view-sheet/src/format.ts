import type {SheetUnit} from "@barocss/office-core";
import {colIndexToLabel, colLabelToIndex, parseSparklineValue} from "./formula.js";
import type {EvalValue} from "./formula.js";

export type NumberFormatPreset = "" | "number" | "integer" | "currency" | "usd" | "percent";
export type SheetBorderPreset = "" | "all" | "outer" | "bottom" | "bottom-double" | "top-bottom";

function parseNumberFormatSpec(numberFormat?: string): {base: string; decimals: number | null} {
    const raw = (numberFormat ?? "").toLowerCase().trim();
    if (!raw) return {base: "", decimals: null};
    const [basePart, decPart] = raw.split(":");
    const parsedDec = decPart !== undefined && /^\d+$/.test(decPart) ? Math.max(0, Math.min(6, Number(decPart))) : null;
    return {base: basePart.trim(), decimals: parsedDec};
}

/**
 * Increments or decrements decimal precision on any cell numberFormat string
 * (e.g. "currency" -> "currency:1", "percent:1" -> "percent:2", "" -> "number:1").
 */
export function adjustNumberFormatDecimals(currentFormat: string | undefined, delta: 1 | -1): string {
    const {base, decimals} = parseNumberFormatSpec(currentFormat);
    const defaultDec =
        base === "currency" || base === "krw" || base === "integer"
            ? 0
            : base === "percent" || base === "%"
              ? 1
              : base === "usd" || base === "number"
                ? 2
                : 0;
    const cur = decimals ?? defaultDec;
    const next = Math.max(0, Math.min(6, cur + delta));
    const normBase = !base || base === "integer" ? "number" : base;
    return `${normBase}:${next}`;
}

/**
 * Formats an evaluated spreadsheet cell value according to its numberFormat preset (and optional :N decimal override).
 */
export function formatCellValue(value: EvalValue, numberFormat?: string): string {
    if (value === null || value === undefined || value === "") return "";
    if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
    if (typeof value === "string") {
        const spark = parseSparklineValue(value);
        if (spark) return `Sparkline (${spark.type}, ${spark.values.length}pts)`;
        return value;
    }

    const {base: fmt, decimals} = parseNumberFormatSpec(numberFormat);
    if (fmt === "currency" || fmt === "krw") {
        const d = decimals ?? 0;
        return `₩${value.toLocaleString("ko-KR", {minimumFractionDigits: d, maximumFractionDigits: d})}`;
    }
    if (fmt === "usd") {
        const d = decimals ?? 2;
        return `$${value.toLocaleString("en-US", {minimumFractionDigits: d, maximumFractionDigits: d})}`;
    }
    if (fmt === "percent" || fmt === "%") {
        const d = decimals ?? 1;
        return `${(value * 100).toLocaleString("ko-KR", {minimumFractionDigits: d, maximumFractionDigits: d})}%`;
    }
    if (fmt === "number") {
        const d = decimals ?? 2;
        return value.toLocaleString("ko-KR", {minimumFractionDigits: d, maximumFractionDigits: d});
    }
    if (fmt === "integer") {
        const d = decimals ?? 0;
        return value.toLocaleString("ko-KR", {minimumFractionDigits: d, maximumFractionDigits: d});
    }
    if (decimals !== null) {
        return value.toLocaleString("ko-KR", {minimumFractionDigits: decimals, maximumFractionDigits: decimals});
    }
    return value.toLocaleString("ko-KR");
}

/**
 * Shifts relative A1 cell references in a formula by (dRow, dCol), respecting $ absolute anchors,
 * double-quoted string literals, single-quoted sheet names (`'Q1'!B2`), unquoted sheet prefixes (`Sheet2!B2`),
 * and named-range identifiers (`TAX_A1`).
 * Example: shiftFormulaReferences("=SUM($B$2:B4)+C2", 1, 0) -> "=SUM($B$2:B5)+C3"
 */
export function shiftFormulaReferences(formula: string, dRow: number, dCol: number): string {
    if (!formula.trim().startsWith("=")) return formula;
    let out = "";
    let i = 0;
    while (i < formula.length) {
        // 1. Preserve double-quoted string literals (supporting Excel "" escaped quotes)
        if (formula[i] === '"') {
            let j = i + 1;
            while (j < formula.length) {
                if (formula[j] === '"') {
                    if (formula[j + 1] === '"') {
                        j += 2;
                        continue;
                    }
                    break;
                }
                j++;
            }
            out += formula.slice(i, Math.min(formula.length, j + 1));
            i = j + 1;
            continue;
        }
        // 2. Preserve single-quoted sheet names (e.g. 'Q1'!B2, 'Sales ''26'!C4)
        if (formula[i] === "'") {
            let j = i + 1;
            while (j < formula.length) {
                if (formula[j] === "'") {
                    if (formula[j + 1] === "'") {
                        j += 2;
                        continue;
                    }
                    break;
                }
                j++;
            }
            out += formula.slice(i, Math.min(formula.length, j + 1));
            i = j + 1;
            continue;
        }
        // 3. Do not match mid-identifier substrings (e.g. `eet2` inside `Sheet2!B2` or `A1` inside `TAX_A1`)
        const prevChar = i > 0 ? formula[i - 1] : "";
        if (!prevChar || !/[A-Za-z0-9_$]/.test(prevChar)) {
            const rest = formula.slice(i);
            const m = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)(?![A-Za-z0-9_(!])/.exec(rest);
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
 * Clamps safely to `unit.rows × unit.columns` and scans full sparse sheet bounds by default.
 */
export function sheetToCsv(unit: SheetUnit, maxRows?: number, maxCols?: number): string {
    const rowCount = Math.max(0, Math.min(unit.rows, maxRows ?? unit.rows));
    const columnCount = Math.max(0, Math.min(unit.columns, maxCols ?? unit.columns));
    if (rowCount === 0 || columnCount === 0) return "";
    const entries = unit.readRange({row: 0, column: 0, rowCount, columnCount, limit: 50_000});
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
    if (grid.size === 0) return "";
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
