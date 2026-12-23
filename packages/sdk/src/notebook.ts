import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {SafeFormulaEvaluator, formatCellValue} from "@barocss/office-sheet";
import {addChart, appendSlide, extractSlideDeck} from "@barocss/office-slide";
import {DatabaseFacade} from "./database.js";

export type NotebookCellType = "markdown" | "sql" | "js";
export type NotebookOutputKind = "none" | "scalar" | "table" | "chart" | "error";

export type NotebookScalarValue = string | number | boolean | null;
export type NotebookRow = Record<string, NotebookScalarValue>;

export interface NotebookTableOutput {
    columns: string[];
    rows: NotebookRow[];
}

export interface NotebookChartOutput {
    kind: "bar" | "line" | "pie";
    title?: string;
    data: Array<{label: string; value: number}>;
}

export interface NotebookCell {
    id: string;
    name: string;
    type: NotebookCellType;
    source: string;
    outputKind: NotebookOutputKind;
    outputJson: string;
    lastRunAt: string;
    durationMs: number;
}

export type NotebookParamKind = "slider" | "select" | "text";

export interface NotebookParam {
    id: string;
    name: string;
    label: string;
    kind: NotebookParamKind;
    value: string | number;
    min?: number;
    max?: number;
    step?: number;
    options?: string[];
}

export interface NotebookSpec {
    title: string;
    description: string;
    cells: NotebookCell[];
    params?: NotebookParam[];
}

export interface NotebookRunResult {
    cellId: string;
    name: string;
    type: NotebookCellType;
    outputKind: NotebookOutputKind;
    output: unknown;
    outputJson: string;
    lastRunAt: string;
    durationMs: number;
    error?: string;
}

export interface NotebookDataSourceInfo {
    id: string;
    title: string;
    kind: "sheet" | "database";
    rowCount: number;
    columns: string[];
}

const VALID_CELL_TYPES = new Set<NotebookCellType>(["markdown", "sql", "js"]);
const VALID_OUTPUT_KINDS = new Set<NotebookOutputKind>(["none", "scalar", "table", "chart", "error"]);
const VALID_PARAM_KINDS = new Set<NotebookParamKind>(["slider", "select", "text"]);
const PARAMS_META_CELL_ID = "__nb_params__";
const PARAMS_META_CELL_NAME = "__params__";

const CLEAN_NUMBER_RE = /^[+-]?(?:0|[1-9]\d{0,2}(?:,\d{3})+|[1-9]\d*)(?:\.\d+)?$/;

function coerceCellValue(val: unknown): NotebookScalarValue {
    if (val === null || val === undefined) return null;
    if (typeof val === "number") return Number.isFinite(val) ? val : null;
    if (typeof val === "boolean") return val;
    if (typeof val === "string") {
        const trimmed = val.trim();
        if (trimmed === "") return null;
        if (CLEAN_NUMBER_RE.test(trimmed)) {
            const parsed = Number(trimmed.replace(/,/g, ""));
            if (Number.isFinite(parsed)) return parsed;
        }
        return val;
    }
    if (Array.isArray(val)) {
        return val.map(v => (v === null || v === undefined ? "" : String(v))).filter(Boolean).join(", ");
    }
    return String(val);
}

function defaultNotebookSpec(title?: string): NotebookSpec {
    return {
        title: title || "Q4 매출 분석 노트북",
        description: "Sheets·Database 데이터를 SQL/JS로 분석하고 결과를 문서·슬라이드에 실시간 연동합니다.",
        cells: [
            {
                id: "cell-intro",
                name: "overview",
                type: "markdown",
                source: [
                    "### 분석 개요",
                    "실시간 `sheet-q4-rev` 시트 데이터를 SQL로 필터링하고, JavaScript 셀에서 제품군별 매출 합계와 차트를 산출합니다.",
                    "계산된 셀은 문서·슬라이드에서 `{{nb-q4-analysis!q4_products}}` 바인딩으로 즉시 참조할 수 있습니다.",
                ].join("\n"),
                outputKind: "none",
                outputJson: "",
                lastRunAt: "",
                durationMs: 0,
            },
            {
                id: "cell-q4-sql",
                name: "q4_products",
                type: "sql",
                source: [
                    "SELECT 제품군, `Q4 매출 (원)` AS 매출, `목표 대비` AS 상태",
                    "FROM sheet-q4-rev",
                    "WHERE `목표 대비` != '목표 달성' AND 제품군 != '평균 (AVG)'",
                    "ORDER BY 매출 DESC",
                ].join("\n"),
                outputKind: "none",
                outputJson: "",
                lastRunAt: "",
                durationMs: 0,
            },
            {
                id: "cell-q4-chart",
                name: "revenue_chart",
                type: "js",
                source: [
                    "const rows = cells.q4_products?.rows ?? [];",
                    "const total = sum(rows.map(r => Number(r['매출']) || 0));",
                    "const avgRev = round(avg(rows.map(r => Number(r['매출']) || 0)), 0);",
                    "return {",
                    "  kind: 'bar',",
                    "  title: `Q4 제품군별 매출 (총 ₩${total.toLocaleString('ko-KR')} · 평균 ₩${avgRev.toLocaleString('ko-KR')})`,",
                    "  data: rows.map(r => ({",
                    "    label: String(r['제품군'] ?? ''),",
                    "    value: round((Number(r['매출']) || 0) / 1_000_000, 1),",
                    "  })),",
                    "};",
                ].join("\n"),
                outputKind: "none",
                outputJson: "",
                lastRunAt: "",
                durationMs: 0,
            },
        ],
    };
}

function parseCellNode(node: NodeJSON, idx: number): NotebookCell {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    const rawType = typeof a.cellType === "string" && VALID_CELL_TYPES.has(a.cellType as NotebookCellType)
        ? (a.cellType as NotebookCellType)
        : "sql";
    const rawOutKind = typeof a.outputKind === "string" && VALID_OUTPUT_KINDS.has(a.outputKind as NotebookOutputKind)
        ? (a.outputKind as NotebookOutputKind)
        : "none";
    const id = typeof a.cellId === "string" && a.cellId ? a.cellId : `cell-${idx + 1}`;
    const name = typeof a.name === "string" ? a.name : "";
    const duration = typeof a.durationMs === "number" && Number.isFinite(a.durationMs)
        ? Math.max(0, Math.min(600000, Math.round(a.durationMs)))
        : 0;
    return {
        id,
        name,
        type: rawType,
        source: typeof a.source === "string" ? a.source : "",
        outputKind: rawOutKind,
        outputJson: typeof a.outputJson === "string" ? a.outputJson : "",
        lastRunAt: typeof a.lastRunAt === "string" ? a.lastRunAt : "",
        durationMs: duration,
    };
}

function notebookCellToNode(cell: NotebookCell): NodeJSON {
    return {
        type: "nb-cell",
        attrs: {
            cellId: cell.id,
            name: cell.name,
            cellType: cell.type,
            source: cell.source,
            outputJson: cell.outputJson,
            outputKind: cell.outputKind,
            lastRunAt: cell.lastRunAt,
            durationMs: Math.max(0, Math.min(600000, Math.round(cell.durationMs || 0))),
        },
    };
}

function normalizeNotebookParam(
    raw: Partial<NotebookParam> & {name: string; kind: NotebookParamKind},
    existing?: NotebookParam,
): NotebookParam {
    const cleanName = String(raw.name || existing?.name || "param").trim();
    const kind: NotebookParamKind = VALID_PARAM_KINDS.has(raw.kind)
        ? raw.kind
        : existing?.kind ?? "text";
    const slug =
        cleanName
            .toLowerCase()
            .replace(/[^a-z0-9_]+/g, "-")
            .replace(/^-+|-+$/g, "") || "param";
    const id =
        typeof raw.id === "string" && raw.id.trim()
            ? raw.id.trim()
            : existing?.id || `param-${slug}-${Math.random().toString(36).slice(2, 6)}`;
    const label =
        typeof raw.label === "string" && raw.label.trim()
            ? raw.label.trim()
            : existing?.label || cleanName;

    const min =
        typeof raw.min === "number" && Number.isFinite(raw.min)
            ? raw.min
            : kind === "slider"
              ? (existing?.min ?? 0)
              : undefined;
    const max =
        typeof raw.max === "number" && Number.isFinite(raw.max)
            ? raw.max
            : kind === "slider"
              ? (existing?.max ?? 100)
              : undefined;
    const step =
        typeof raw.step === "number" && Number.isFinite(raw.step) && raw.step > 0
            ? raw.step
            : kind === "slider"
              ? (existing?.step ?? 1)
              : undefined;
    const options = Array.isArray(raw.options)
        ? raw.options.map(o => String(o)).filter(o => o.length > 0)
        : kind === "select"
          ? (existing?.options ?? [])
          : undefined;

    let value: string | number;
    if (kind === "slider") {
        const candidate = raw.value !== undefined ? raw.value : existing?.value;
        const n = typeof candidate === "number" ? candidate : Number(candidate);
        value = Number.isFinite(n) ? n : (min ?? 0);
    } else if (kind === "select") {
        const candidate = raw.value !== undefined ? raw.value : existing?.value;
        if (typeof candidate === "number" && Number.isFinite(candidate)) {
            value = candidate;
        } else if (candidate !== undefined && candidate !== null && String(candidate) !== "") {
            value = String(candidate);
        } else {
            value = options && options.length > 0 ? options[0] : "";
        }
    } else {
        const candidate = raw.value !== undefined ? raw.value : existing?.value;
        if (typeof candidate === "number" && Number.isFinite(candidate)) {
            value = candidate;
        } else {
            value = candidate !== undefined && candidate !== null ? String(candidate) : "";
        }
    }

    return {
        id,
        name: cleanName,
        label,
        kind,
        value,
        ...(min !== undefined ? {min} : {}),
        ...(max !== undefined ? {max} : {}),
        ...(step !== undefined ? {step} : {}),
        ...(options !== undefined ? {options} : {}),
    };
}

function parseParamsFromNode(node: NodeJSON | undefined): NotebookParam[] {
    if (!node || !node.attrs) return [];
    const src = (node.attrs as Record<string, unknown>).source;
    if (typeof src !== "string" || !src.trim()) return [];
    try {
        const parsed = JSON.parse(src);
        if (!Array.isArray(parsed)) return [];
        const out: NotebookParam[] = [];
        for (const item of parsed) {
            if (!item || typeof item !== "object") continue;
            const rec = item as Record<string, unknown>;
            if (typeof rec.name !== "string" || !rec.name.trim()) continue;
            const kind = VALID_PARAM_KINDS.has(rec.kind as NotebookParamKind)
                ? (rec.kind as NotebookParamKind)
                : "text";
            out.push(
                normalizeNotebookParam({
                    id: typeof rec.id === "string" ? rec.id : undefined,
                    name: rec.name,
                    label: typeof rec.label === "string" ? rec.label : rec.name,
                    kind,
                    value:
                        typeof rec.value === "number" || typeof rec.value === "string"
                            ? rec.value
                            : kind === "slider"
                              ? 0
                              : "",
                    min: typeof rec.min === "number" ? rec.min : undefined,
                    max: typeof rec.max === "number" ? rec.max : undefined,
                    step: typeof rec.step === "number" ? rec.step : undefined,
                    options: Array.isArray(rec.options) ? rec.options.map(String) : undefined,
                }),
            );
        }
        return out;
    } catch {
        return [];
    }
}

function paramsToMetaNode(params: NotebookParam[]): NodeJSON {
    return {
        type: "nb-cell",
        attrs: {
            cellId: PARAMS_META_CELL_ID,
            name: PARAMS_META_CELL_NAME,
            cellType: "markdown",
            source: JSON.stringify(params),
            outputJson: "",
            outputKind: "none",
            lastRunAt: "",
            durationMs: 0,
        },
    };
}

function formatSqlParamLiteral(value: string | number, insideSingleQuotes: boolean): string {
    if (insideSingleQuotes) {
        return String(value).replace(/'/g, "''");
    }
    if (typeof value === "number" && Number.isFinite(value)) {
        return String(value);
    }
    return `'${String(value).replace(/'/g, "''")}'`;
}

function interpolateSqlParams(sql: string, params: NotebookParam[]): string {
    if (!sql.includes("{{")) return sql;
    const byName = new Map<string, NotebookParam>();
    for (const p of params) {
        if (p.name) byName.set(p.name, p);
    }

    let out = "";
    let i = 0;
    const n = sql.length;
    let inSingle = false;

    while (i < n) {
        const ch = sql[i];

        // Skip comments outside single-quoted strings
        if (!inSingle && ch === "-" && sql[i + 1] === "-") {
            const start = i;
            i += 2;
            while (i < n && sql[i] !== "\n") i++;
            out += sql.slice(start, i);
            continue;
        }
        if (!inSingle && ch === "/" && sql[i + 1] === "*") {
            const start = i;
            i += 2;
            while (i < n && !(sql[i] === "*" && sql[i + 1] === "/")) i++;
            if (i < n) i += 2;
            out += sql.slice(start, i);
            continue;
        }

        if (ch === "'") {
            if (inSingle && sql[i + 1] === "'") {
                out += "''";
                i += 2;
                continue;
            }
            inSingle = !inSingle;
            out += ch;
            i++;
            continue;
        }

        if (ch === "{" && sql[i + 1] === "{") {
            const end = sql.indexOf("}}", i + 2);
            if (end !== -1) {
                const rawName = sql.slice(i + 2, end).trim();
                if (rawName && !/[\s{}]/.test(rawName)) {
                    const param = byName.get(rawName);
                    if (!param) {
                        throw new Error(`Unknown notebook parameter: "${rawName}"`);
                    }
                    out += formatSqlParamLiteral(param.value, inSingle);
                    i = end + 2;
                    continue;
                }
            }
        }

        out += ch;
        i++;
    }

    return out;
}

function stripJsComments(source: string): string {
    let out = "";
    let i = 0;
    const n = source.length;
    let quote: "'" | '"' | "`" | null = null;

    while (i < n) {
        const ch = source[i];
        if (quote) {
            out += ch;
            if (ch === "\\" && i + 1 < n) {
                out += source[i + 1];
                i += 2;
                continue;
            }
            if (ch === quote) quote = null;
            i++;
            continue;
        }

        if (ch === "'" || ch === '"' || ch === "`") {
            quote = ch;
            out += ch;
            i++;
            continue;
        }

        if (ch === "/" && source[i + 1] === "/") {
            i += 2;
            while (i < n && source[i] !== "\n") i++;
            continue;
        }

        if (ch === "/" && source[i + 1] === "*") {
            i += 2;
            while (i < n && !(source[i] === "*" && source[i + 1] === "/")) i++;
            if (i < n) i += 2;
            out += " ";
            continue;
        }

        out += ch;
        i++;
    }

    return out;
}

function extractJsCellDependencies(source: string): string[] {
    if (!source || !source.includes("cells")) return [];
    const cleaned = stripJsComments(source);
    const deps = new Set<string>();

    // Dot access: cells.foo or cells?.foo
    const dotRe = /(?<![.\w$])cells\s*\??\.\s*([A-Za-z_$\p{L}][A-Za-z0-9_$\p{L}]*)/gu;
    let m: RegExpExecArray | null;
    while ((m = dotRe.exec(cleaned)) !== null) {
        if (m[1]) deps.add(m[1]);
    }

    // Bracket access: cells["foo"], cells['foo'], cells[`foo`], cells?.["foo"]
    const bracketRe = /(?<![.\w$])cells\s*(?:\?\.)?\[\s*(['"`])([^'"`]+)\1\s*\]/g;
    while ((m = bracketRe.exec(cleaned)) !== null) {
        if (m[2]) deps.add(m[2]);
    }

    // Destructuring: const { foo, bar: baz } = cells
    const destructRe = /(?:const|let|var)\s*\{([^}]+)\}\s*=\s*cells\b/g;
    while ((m = destructRe.exec(cleaned)) !== null) {
        const inner = m[1];
        for (const part of inner.split(",")) {
            const prop = part.trim().split(/[:=]/)[0]?.trim();
            if (prop && /^[A-Za-z_$\p{L}][A-Za-z0-9_$\p{L}]*$/u.test(prop)) {
                deps.add(prop);
            }
        }
    }

    return [...deps];
}

function writeNativeNotebookNodes(unit: DocUnit, spec: NotebookSpec): void {
    const title = spec.title || "새 데이터 노트북";
    const nodes: NodeJSON[] = [
        {
            type: "nb-header",
            attrs: {
                title,
                description: spec.description ?? "",
            },
            runs: [{text: title, marks: {}}],
        },
        ...(spec.params && spec.params.length > 0 ? [paramsToMetaNode(spec.params)] : []),
        ...spec.cells.map(notebookCellToNode),
    ];
    const currentLen = unit.readModel().children?.length ?? 0;
    const ops: Array<{op: "insert"; at: [number]; content: NodeJSON[]} | {op: "delete"; at: [number]; count: number}> = [
        {op: "insert", at: [0], content: nodes},
    ];
    if (currentLen > 0) {
        ops.push({op: "delete", at: [nodes.length], count: currentLen});
    }
    unit.client.edit(ops as never);
}

/* -------------------------------------------------------------------------- */
/* Workspace Table Extraction (SheetUnit & OFFICE_DATABASE_SCHEMA DocUnit)    */
/* -------------------------------------------------------------------------- */

interface ExtractedWorkspaceTable extends NotebookTableOutput {
    colIdToName?: Map<string, string>;
}

function readSheetTable(sheet: SheetUnit, sheetsMap?: Record<string, SheetUnit>): ExtractedWorkspaceTable {
    const rowCount = Math.max(0, Math.min(sheet.rows, 2000));
    const columnCount = Math.max(0, Math.min(sheet.columns, 100));
    if (rowCount === 0 || columnCount === 0) return {columns: [], rows: []};
    const entries = sheet.readRange({row: 0, column: 0, rowCount, columnCount, limit: 50_000});
    if (entries.length === 0) return {columns: [], rows: []};

    const evaluator = new SafeFormulaEvaluator(sheet, sheetsMap ? {sheets: sheetsMap} : undefined);
    let maxCol = -1;
    const populatedRows = new Set<number>();

    for (const entry of entries) {
        const hasVal =
            (entry.cell.formula !== undefined && entry.cell.formula !== "") ||
            (entry.cell.value !== undefined && entry.cell.value !== null && entry.cell.value !== "");
        if (!hasVal) continue;
        if (entry.column > maxCol) maxCol = entry.column;
        if (entry.row > 0) populatedRows.add(entry.row);
    }

    if (maxCol < 0) return {columns: [], rows: []};

    const usedNames = new Map<string, number>();
    const columns: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
        const rawHeader = evaluator.evaluateCell(0, c);
        let baseName =
            rawHeader !== null && rawHeader !== undefined && String(rawHeader).trim() !== ""
                ? String(rawHeader).trim()
                : `col_${c + 1}`;
        const seen = usedNames.get(baseName) ?? 0;
        usedNames.set(baseName, seen + 1);
        if (seen > 0) baseName = `${baseName}_${seen + 1}`;
        columns.push(baseName);
    }

    const sortedRows = [...populatedRows].sort((a, b) => a - b);
    const rows: NotebookRow[] = [];
    for (const r of sortedRows) {
        const rowObj: NotebookRow = {};
        let hasAny = false;
        for (let c = 0; c <= maxCol; c++) {
            const evaluated = evaluator.evaluateCell(r, c);
            const coerced = coerceCellValue(evaluated);
            if (coerced !== null && coerced !== "") hasAny = true;
            rowObj[columns[c]] = coerced;
        }
        if (hasAny) rows.push(rowObj);
    }

    return {columns, rows};
}

function readDatabaseTable(workspace: Workspace, docUnit: DocUnit): ExtractedWorkspaceTable {
    const children = docUnit.readModel().children ?? [];
    const colNodes = children.filter(c => c.type === "db-column");
    const recNodes = children.filter(c => c.type === "db-record");

    if (colNodes.length > 0) {
        const db = new DatabaseFacade(workspace, docUnit);
        const spec = db.getSpec();
        const usedNames = new Map<string, number>();
        const colIdToName = new Map<string, string>();
        const resolvedCols = spec.columns.map(col => {
            let name = col.name.trim() || col.id;
            const seen = usedNames.get(name) ?? 0;
            usedNames.set(name, seen + 1);
            if (seen > 0) name = `${name}_${seen + 1}`;
            colIdToName.set(col.id, name);
            return {col, name};
        });
        const columns = resolvedCols.map(c => c.name);
        const rows: NotebookRow[] = spec.records.map(rec => {
            const row: NotebookRow = {};
            for (const {col, name} of resolvedCols) {
                if (col.type === "rollup") {
                    const rolled = db.resolveRollupValue(rec, col);
                    row[name] = typeof rolled === "number" ? rolled : coerceCellValue(rolled);
                    continue;
                }
                const raw = rec.values[col.id] !== undefined ? rec.values[col.id] : rec.values[col.name];
                if (col.type === "number" || col.type === "rating") {
                    if (raw === null || raw === undefined || raw === "") {
                        row[name] = null;
                    } else {
                        const n = typeof raw === "number" ? raw : Number(String(raw).replace(/,/g, ""));
                        row[name] = Number.isFinite(n) ? n : coerceCellValue(raw);
                    }
                } else if (col.type === "checkbox") {
                    row[name] = Boolean(raw);
                } else {
                    row[name] = coerceCellValue(raw);
                }
            }
            return row;
        });
        return {columns, rows, colIdToName};
    }

    interface ColMeta {
        colId: string;
        name: string;
        colType: string;
    }

    const usedNames = new Map<string, number>();
    const colMetas: ColMeta[] = [];
    const colIdToName = new Map<string, string>();

    for (let i = 0; i < colNodes.length; i++) {
        const a = (colNodes[i].attrs ?? {}) as Record<string, unknown>;
        const colId = typeof a.colId === "string" && a.colId ? a.colId : `col-${i + 1}`;
        let name = typeof a.name === "string" && a.name.trim() ? a.name.trim() : colId;
        const seen = usedNames.get(name) ?? 0;
        usedNames.set(name, seen + 1);
        if (seen > 0) name = `${name}_${seen + 1}`;
        const colType = typeof a.colType === "string" ? a.colType : "text";
        colMetas.push({colId, name, colType});
        colIdToName.set(colId, name);
    }

    const parsedRecords: Array<Record<string, unknown>> = [];
    for (const rec of recNodes) {
        const a = (rec.attrs ?? {}) as Record<string, unknown>;
        let values: Record<string, unknown> = {};
        if (typeof a.valuesJson === "string" && a.valuesJson.trim()) {
            try {
                const parsed = JSON.parse(a.valuesJson);
                if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
                    values = parsed as Record<string, unknown>;
                }
            } catch {
                values = {};
            }
        }
        parsedRecords.push(values);
    }

    // If no db-column nodes exist, infer columns from record keys
    if (colMetas.length === 0 && parsedRecords.length > 0) {
        const inferred = new Set<string>();
        for (const rec of parsedRecords) {
            for (const k of Object.keys(rec)) inferred.add(k);
        }
        for (const k of inferred) {
            colMetas.push({colId: k, name: k, colType: "text"});
            colIdToName.set(k, k);
        }
    }

    const columns = colMetas.map(c => c.name);
    const rows: NotebookRow[] = parsedRecords.map(values => {
        const row: NotebookRow = {};
        for (const col of colMetas) {
            const raw = values[col.colId] !== undefined ? values[col.colId] : values[col.name];
            if (col.colType === "number" || col.colType === "rating") {
                if (raw === null || raw === undefined || raw === "") {
                    row[col.name] = null;
                } else {
                    const n = typeof raw === "number" ? raw : Number(String(raw).replace(/,/g, ""));
                    row[col.name] = Number.isFinite(n) ? n : coerceCellValue(raw);
                }
            } else if (col.colType === "checkbox") {
                row[col.name] = Boolean(raw);
            } else {
                row[col.name] = coerceCellValue(raw);
            }
        }
        return row;
    });

    return {columns, rows, colIdToName};
}

function collectWorkspaceTables(workspace: Workspace): Map<string, ExtractedWorkspaceTable> {
    const sheetsMap: Record<string, SheetUnit> = {};
    const metas = workspace.listUnits();
    for (const meta of metas) {
        if (meta.kind === "sheet") {
            const unit = workspace.openUnit(meta.id);
            if (unit instanceof SheetUnit) {
                sheetsMap[meta.id] = unit;
                if (meta.title) sheetsMap[meta.title] = unit;
            }
        }
    }

    const map = new Map<string, ExtractedWorkspaceTable>();
    for (const meta of metas) {
        if (meta.kind === "sheet") {
            const unit = workspace.openUnit(meta.id);
            if (unit instanceof SheetUnit) {
                map.set(meta.id, readSheetTable(unit, sheetsMap));
            }
        } else if (meta.kind === "database") {
            const unit = workspace.openUnit(meta.id);
            if (unit instanceof DocUnit) {
                map.set(meta.id, readDatabaseTable(workspace, unit));
            }
        }
    }
    return map;
}

/* -------------------------------------------------------------------------- */
/* Zero-Dependency SQL-over-Workspace Engine                                  */
/* -------------------------------------------------------------------------- */

type SqlTokenKind = "ident" | "quoted_ident" | "string" | "double_string" | "number" | "op" | "punct" | "eof";

interface SqlToken {
    kind: SqlTokenKind;
    value: string;
    upper: string;
    pos: number;
}

function tokenizeSql(input: string): SqlToken[] {
    const tokens: SqlToken[] = [];
    let i = 0;
    const n = input.length;

    while (i < n) {
        const ch = input[i];

        // Whitespace
        if (/\s/.test(ch)) {
            i++;
            continue;
        }

        // Line comment --
        if (ch === "-" && input[i + 1] === "-") {
            i += 2;
            while (i < n && input[i] !== "\n") i++;
            continue;
        }

        // Block comment /* ... */
        if (ch === "/" && input[i + 1] === "*") {
            i += 2;
            while (i < n && !(input[i] === "*" && input[i + 1] === "/")) i++;
            i += 2;
            continue;
        }

        // Single-quoted string literal '...'
        if (ch === "'") {
            const start = i++;
            let str = "";
            let closed = false;
            while (i < n) {
                if (input[i] === "'") {
                    if (input[i + 1] === "'") {
                        str += "'";
                        i += 2;
                    } else {
                        i++;
                        closed = true;
                        break;
                    }
                } else {
                    str += input[i++];
                }
            }
            if (!closed) throw new Error(`Unterminated string literal at position ${start}`);
            tokens.push({kind: "string", value: str, upper: str.toUpperCase(), pos: start});
            continue;
        }

        // Backtick-quoted identifier `...`
        if (ch === "`") {
            const start = i++;
            let str = "";
            let closed = false;
            while (i < n) {
                if (input[i] === "`") {
                    if (input[i + 1] === "`") {
                        str += "`";
                        i += 2;
                    } else {
                        i++;
                        closed = true;
                        break;
                    }
                } else {
                    str += input[i++];
                }
            }
            if (!closed) throw new Error(`Unterminated backtick identifier at position ${start}`);
            tokens.push({kind: "quoted_ident", value: str, upper: str.toUpperCase(), pos: start});
            continue;
        }

        // Bracket-quoted identifier [...]
        if (ch === "[") {
            const start = i++;
            let str = "";
            let closed = false;
            while (i < n) {
                if (input[i] === "]") {
                    i++;
                    closed = true;
                    break;
                }
                str += input[i++];
            }
            if (!closed) throw new Error(`Unterminated bracket identifier at position ${start}`);
            tokens.push({kind: "quoted_ident", value: str, upper: str.toUpperCase(), pos: start});
            continue;
        }

        // Double-quoted identifier or string "..."
        if (ch === '"') {
            const start = i++;
            let str = "";
            let closed = false;
            while (i < n) {
                if (input[i] === '"') {
                    if (input[i + 1] === '"') {
                        str += '"';
                        i += 2;
                    } else {
                        i++;
                        closed = true;
                        break;
                    }
                } else {
                    str += input[i++];
                }
            }
            if (!closed) throw new Error(`Unterminated double-quoted literal at position ${start}`);
            tokens.push({kind: "double_string", value: str, upper: str.toUpperCase(), pos: start});
            continue;
        }

        // Multi-char operators
        const two = input.slice(i, i + 2);
        if (two === ">=" || two === "<=" || two === "!=" || two === "<>") {
            tokens.push({kind: "op", value: two, upper: two, pos: i});
            i += 2;
            continue;
        }

        // Single-char operators
        if (ch === "=" || ch === ">" || ch === "<") {
            tokens.push({kind: "op", value: ch, upper: ch, pos: i});
            i++;
            continue;
        }

        // Punctuation
        if (ch === "," || ch === "(" || ch === ")" || ch === "*" || ch === ";" || ch === ".") {
            tokens.push({kind: "punct", value: ch, upper: ch, pos: i});
            i++;
            continue;
        }

        // Number (including negative numbers)
        if (/[0-9]/.test(ch) || (ch === "-" && i + 1 < n && /[0-9]/.test(input[i + 1]))) {
            const start = i;
            if (ch === "-") i++;
            while (i < n && /[0-9]/.test(input[i])) i++;
            if (i < n && input[i] === "." && i + 1 < n && /[0-9]/.test(input[i + 1])) {
                i++;
                while (i < n && /[0-9]/.test(input[i])) i++;
            }
            const raw = input.slice(start, i);
            tokens.push({kind: "number", value: raw, upper: raw, pos: start});
            continue;
        }

        // Bare identifier (supports Unicode/Korean, digits, _, -, ., $)
        if (/[\p{L}_$]/u.test(ch)) {
            const start = i++;
            while (i < n && /[\p{L}\p{N}_\-.$]/u.test(input[i])) i++;
            const raw = input.slice(start, i);
            tokens.push({kind: "ident", value: raw, upper: raw.toUpperCase(), pos: start});
            continue;
        }

        throw new Error(`Unexpected character "${ch}" in SQL at position ${i}`);
    }

    tokens.push({kind: "eof", value: "", upper: "", pos: n});
    return tokens;
}

type SqlAggFn = "SUM" | "AVG" | "COUNT" | "MIN" | "MAX";

interface SqlSelectItem {
    wildcard?: boolean;
    wildcardPrefix?: string;
    agg?: SqlAggFn;
    column: string; // "*" for COUNT(*) or wildcard
    alias?: string;
}

interface SqlJoinClause {
    type: "INNER" | "LEFT";
    table: string;
    alias?: string;
    onLeft: string;
    onRight: string;
}

type SqlWhereExpr =
    | {kind: "and"; left: SqlWhereExpr; right: SqlWhereExpr}
    | {kind: "or"; left: SqlWhereExpr; right: SqlWhereExpr}
    | {kind: "null_check"; column: string; negate: boolean}
    | {kind: "compare"; column: string; op: "=" | "!=" | ">" | ">=" | "<" | "<=" | "CONTAINS" | "NOT_CONTAINS" | "LIKE"; value: NotebookScalarValue};

interface SqlOrderByItem {
    column: string;
    dir: "ASC" | "DESC";
}

interface ParsedSqlQuery {
    distinct: boolean;
    selectItems: SqlSelectItem[];
    fromTable: string;
    tableAlias?: string;
    joins: SqlJoinClause[];
    where?: SqlWhereExpr;
    groupBy: string[];
    having?: SqlWhereExpr;
    orderBy: SqlOrderByItem[];
    limit?: number;
    offset: number;
}

const SQL_CLAUSE_KEYWORDS = new Set([
    "FROM",
    "WHERE",
    "GROUP",
    "ORDER",
    "LIMIT",
    "OFFSET",
    "HAVING",
    "JOIN",
    "INNER",
    "LEFT",
    "RIGHT",
    "FULL",
    "CROSS",
    "OUTER",
    "ON",
]);
const SQL_AGG_FNS = new Set<SqlAggFn>(["SUM", "AVG", "COUNT", "MIN", "MAX"]);

class SqlParser {
    private readonly tokens: SqlToken[];
    private idx = 0;

    constructor(tokens: SqlToken[]) {
        this.tokens = tokens;
    }

    private peek(offset = 0): SqlToken {
        return this.tokens[Math.min(this.idx + offset, this.tokens.length - 1)];
    }

    private advance(): SqlToken {
        const tok = this.peek();
        if (this.idx < this.tokens.length - 1) this.idx++;
        return tok;
    }

    private isKeyword(word: string, offset = 0): boolean {
        const tok = this.peek(offset);
        return tok.kind === "ident" && tok.upper === word;
    }

    private expectKeyword(word: string): void {
        if (!this.isKeyword(word)) {
            const tok = this.peek();
            throw new Error(`Expected SQL keyword "${word}", got "${tok.value || "EOF"}" at position ${tok.pos}`);
        }
        this.advance();
    }

    private expectPunct(ch: string): void {
        const tok = this.peek();
        if (tok.kind !== "punct" || tok.value !== ch) {
            throw new Error(`Expected "${ch}", got "${tok.value || "EOF"}" at position ${tok.pos}`);
        }
        this.advance();
    }

    private parseIdent(context: string): string {
        const tok = this.peek();
        if (tok.kind === "ident" || tok.kind === "quoted_ident" || tok.kind === "double_string") {
            this.advance();
            let val = tok.value;
            // Support qualified backtick/quoted column like `a.` + `` `Q4 매출` ``
            if (tok.kind === "ident" && val.endsWith(".")) {
                const next = this.peek();
                if (next.kind === "quoted_ident" || next.kind === "double_string" || next.kind === "ident") {
                    this.advance();
                    val = val + next.value;
                }
            } else if (this.peek().kind === "punct" && this.peek().value === ".") {
                // Support `` `sheet-1`.`Q4 매출` `` or `` `sheet-1`.col ``
                const afterDot = this.peek(1);
                if (afterDot.kind === "ident" || afterDot.kind === "quoted_ident" || afterDot.kind === "double_string") {
                    this.advance(); // "."
                    this.advance(); // column ident
                    val = `${val}.${afterDot.value}`;
                }
            }
            return val;
        }
        throw new Error(`Expected ${context}, got "${tok.value || "EOF"}" at position ${tok.pos}`);
    }

    private parseOptionalAlias(): string | undefined {
        if (this.isKeyword("AS")) {
            this.advance();
            return this.parseIdent("alias");
        }
        const tok = this.peek();
        if (
            (tok.kind === "ident" && !SQL_CLAUSE_KEYWORDS.has(tok.upper)) ||
            tok.kind === "quoted_ident" ||
            tok.kind === "double_string"
        ) {
            this.advance();
            return tok.value;
        }
        return undefined;
    }

    private parseOptionalTableAlias(): string | undefined {
        if (this.isKeyword("AS")) {
            this.advance();
            return this.parseIdent("table alias");
        }
        const tok = this.peek();
        if (
            tok.kind === "ident" &&
            !SQL_CLAUSE_KEYWORDS.has(tok.upper) &&
            tok.upper !== "AND" &&
            tok.upper !== "OR"
        ) {
            return this.advance().value;
        }
        return undefined;
    }

    parse(): ParsedSqlQuery {
        this.expectKeyword("SELECT");
        let distinct = false;
        if (this.isKeyword("DISTINCT")) {
            distinct = true;
            this.advance();
        }

        const selectItems: SqlSelectItem[] = [];
        while (true) {
            selectItems.push(this.parseSelectItem());
            if (this.peek().kind === "punct" && this.peek().value === ",") {
                this.advance();
                continue;
            }
            break;
        }

        this.expectKeyword("FROM");
        const fromTable = this.parseIdent("table unit ID");
        const tableAlias = this.parseOptionalTableAlias();

        // Zero or more INNER JOIN / JOIN / LEFT [OUTER] JOIN clauses
        const joins: SqlJoinClause[] = [];
        while (this.isKeyword("INNER") || this.isKeyword("LEFT") || this.isKeyword("JOIN")) {
            let joinType: "INNER" | "LEFT" = "INNER";
            if (this.isKeyword("INNER")) {
                this.advance();
                this.expectKeyword("JOIN");
            } else if (this.isKeyword("LEFT")) {
                joinType = "LEFT";
                this.advance();
                if (this.isKeyword("OUTER")) this.advance();
                this.expectKeyword("JOIN");
            } else {
                this.advance(); // bare JOIN -> INNER JOIN
            }
            const joinTable = this.parseIdent("JOIN table unit ID");
            const joinAlias = this.parseOptionalTableAlias();
            this.expectKeyword("ON");
            let hasParen = false;
            if (this.peek().kind === "punct" && this.peek().value === "(") {
                hasParen = true;
                this.advance();
            }
            const onLeft = this.parseIdent("JOIN ON left column");
            const eqTok = this.peek();
            if (eqTok.kind !== "op" || eqTok.value !== "=") {
                throw new Error(`Expected "=" in JOIN ON clause, got "${eqTok.value || "EOF"}" at position ${eqTok.pos}`);
            }
            this.advance();
            const onRight = this.parseIdent("JOIN ON right column");
            if (hasParen) this.expectPunct(")");
            joins.push({type: joinType, table: joinTable, alias: joinAlias, onLeft, onRight});
        }

        let where: SqlWhereExpr | undefined;
        if (this.isKeyword("WHERE")) {
            this.advance();
            where = this.parseWhereOr();
        }

        const groupBy: string[] = [];
        if (this.isKeyword("GROUP")) {
            this.advance();
            this.expectKeyword("BY");
            while (true) {
                groupBy.push(this.parseIdent("GROUP BY column"));
                if (this.peek().kind === "punct" && this.peek().value === ",") {
                    this.advance();
                    continue;
                }
                break;
            }
        }

        let having: SqlWhereExpr | undefined;
        if (this.isKeyword("HAVING")) {
            this.advance();
            having = this.parseWhereOr(true);
        }

        const orderBy: SqlOrderByItem[] = [];
        if (this.isKeyword("ORDER")) {
            this.advance();
            this.expectKeyword("BY");
            while (true) {
                const column = this.parseIdent("ORDER BY column");
                let dir: "ASC" | "DESC" = "ASC";
                if (this.isKeyword("ASC")) {
                    dir = "ASC";
                    this.advance();
                } else if (this.isKeyword("DESC")) {
                    dir = "DESC";
                    this.advance();
                }
                orderBy.push({column, dir});
                if (this.peek().kind === "punct" && this.peek().value === ",") {
                    this.advance();
                    continue;
                }
                break;
            }
        }

        let limit: number | undefined;
        if (this.isKeyword("LIMIT")) {
            this.advance();
            const numTok = this.peek();
            if (numTok.kind !== "number") {
                throw new Error(`Expected numeric LIMIT value, got "${numTok.value || "EOF"}"`);
            }
            this.advance();
            limit = Math.max(0, Math.floor(Number(numTok.value)));
        }

        let offset = 0;
        if (this.isKeyword("OFFSET")) {
            this.advance();
            const numTok = this.peek();
            if (numTok.kind !== "number") {
                throw new Error(`Expected numeric OFFSET value, got "${numTok.value || "EOF"}"`);
            }
            this.advance();
            offset = Math.max(0, Math.floor(Number(numTok.value)));
        }

        while (this.peek().kind === "punct" && this.peek().value === ";") {
            this.advance();
        }

        if (this.peek().kind !== "eof") {
            throw new Error(`Unexpected SQL token "${this.peek().value}" at position ${this.peek().pos}`);
        }

        return {distinct, selectItems, fromTable, tableAlias, joins, where, groupBy, having, orderBy, limit, offset};
    }

    private parseSelectItem(): SqlSelectItem {
        const tok = this.peek();
        if (tok.kind === "punct" && tok.value === "*") {
            this.advance();
            return {wildcard: true, column: "*"};
        }
        // Qualified wildcard: a.* or `sheet-1`.*
        if (
            tok.kind === "ident" &&
            tok.value.endsWith(".") &&
            this.peek(1).kind === "punct" &&
            this.peek(1).value === "*"
        ) {
            const prefix = tok.value.slice(0, -1);
            this.advance();
            this.advance();
            return {wildcard: true, wildcardPrefix: prefix, column: "*"};
        }
        if (
            (tok.kind === "quoted_ident" || tok.kind === "double_string") &&
            this.peek(1).kind === "punct" &&
            this.peek(1).value === "." &&
            this.peek(2).kind === "punct" &&
            this.peek(2).value === "*"
        ) {
            const prefix = tok.value;
            this.advance();
            this.advance();
            this.advance();
            return {wildcard: true, wildcardPrefix: prefix, column: "*"};
        }

        // Aggregate function: SUM(col), AVG(col), COUNT(*), MIN(col), MAX(col)
        if (
            tok.kind === "ident" &&
            SQL_AGG_FNS.has(tok.upper as SqlAggFn) &&
            this.peek(1).kind === "punct" &&
            this.peek(1).value === "("
        ) {
            const agg = tok.upper as SqlAggFn;
            this.advance(); // fn name
            this.advance(); // (
            let col: string;
            if (this.peek().kind === "punct" && this.peek().value === "*") {
                if (agg !== "COUNT") {
                    throw new Error(`Wildcard "*" is only supported in COUNT(*), not ${agg}(*)`);
                }
                this.advance();
                col = "*";
            } else {
                col = this.parseIdent(`${agg} argument column`);
            }
            this.expectPunct(")");
            const alias = this.parseOptionalAlias();
            return {agg, column: col, alias};
        }

        const column = this.parseIdent("column name");
        const alias = this.parseOptionalAlias();
        return {column, alias};
    }

    private parseWhereOr(allowAgg = false): SqlWhereExpr {
        let left = this.parseWhereAnd(allowAgg);
        while (this.isKeyword("OR")) {
            this.advance();
            const right = this.parseWhereAnd(allowAgg);
            left = {kind: "or", left, right};
        }
        return left;
    }

    private parseWhereAnd(allowAgg = false): SqlWhereExpr {
        let left = this.parseWhereAtom(allowAgg);
        while (this.isKeyword("AND")) {
            this.advance();
            const right = this.parseWhereAtom(allowAgg);
            left = {kind: "and", left, right};
        }
        return left;
    }

    private parseWhereAtom(allowAgg = false): SqlWhereExpr {
        if (this.peek().kind === "punct" && this.peek().value === "(") {
            this.advance();
            const inner = this.parseWhereOr(allowAgg);
            this.expectPunct(")");
            return inner;
        }

        let column: string;
        const tok = this.peek();
        if (
            allowAgg &&
            tok.kind === "ident" &&
            SQL_AGG_FNS.has(tok.upper as SqlAggFn) &&
            this.peek(1).kind === "punct" &&
            this.peek(1).value === "("
        ) {
            const agg = tok.upper as SqlAggFn;
            this.advance();
            this.advance();
            let argCol: string;
            if (this.peek().kind === "punct" && this.peek().value === "*") {
                if (agg !== "COUNT") {
                    throw new Error(`Wildcard "*" is only supported in COUNT(*), not ${agg}(*)`);
                }
                this.advance();
                argCol = "*";
            } else {
                argCol = this.parseIdent(`${agg} argument column`);
            }
            this.expectPunct(")");
            column = `__AGG__:${agg}:${argCol}`;
        } else {
            column = this.parseIdent(allowAgg ? "HAVING column" : "WHERE column");
        }

        // IS [NOT] NULL
        if (this.isKeyword("IS")) {
            this.advance();
            let negate = false;
            if (this.isKeyword("NOT")) {
                negate = true;
                this.advance();
            }
            this.expectKeyword("NULL");
            return {kind: "null_check", column, negate};
        }

        // NOT CONTAINS
        if (this.isKeyword("NOT") && this.isKeyword("CONTAINS", 1)) {
            this.advance();
            this.advance();
            const value = this.parseLiteral();
            return {kind: "compare", column, op: "NOT_CONTAINS", value};
        }

        // CONTAINS / LIKE
        if (this.isKeyword("CONTAINS")) {
            this.advance();
            const value = this.parseLiteral();
            return {kind: "compare", column, op: "CONTAINS", value};
        }
        if (this.isKeyword("LIKE")) {
            this.advance();
            const value = this.parseLiteral();
            return {kind: "compare", column, op: "LIKE", value};
        }

        const opTok = this.peek();
        if (opTok.kind !== "op") {
            throw new Error(`Expected comparison operator (=, !=, >, >=, <, <=, CONTAINS), got "${opTok.value || "EOF"}"`);
        }
        this.advance();
        const op = (opTok.value === "<>" ? "!=" : opTok.value) as "=" | "!=" | ">" | ">=" | "<" | "<=";
        const value = this.parseLiteral();
        return {kind: "compare", column, op, value};
    }

    private parseLiteral(): NotebookScalarValue {
        const tok = this.peek();
        if (tok.kind === "string" || tok.kind === "double_string") {
            this.advance();
            return tok.value;
        }
        if (tok.kind === "number") {
            this.advance();
            return Number(tok.value);
        }
        if (tok.kind === "ident") {
            if (tok.upper === "TRUE") {
                this.advance();
                return true;
            }
            if (tok.upper === "FALSE") {
                this.advance();
                return false;
            }
            if (tok.upper === "NULL") {
                this.advance();
                return null;
            }
        }
        throw new Error(`Expected literal value in WHERE clause, got "${tok.value || "EOF"}" at position ${tok.pos}`);
    }
}

function resolveColumnName(
    ref: string,
    columns: string[],
    tableAlias?: string,
    colIdToName?: Map<string, string>,
): string {
    const candidates = [ref];
    if (tableAlias && ref.startsWith(`${tableAlias}.`)) {
        candidates.push(ref.slice(tableAlias.length + 1));
    } else if (ref.includes(".")) {
        candidates.push(ref.slice(ref.indexOf(".") + 1));
    }

    for (const c of candidates) {
        if (columns.includes(c)) return c;
    }
    for (const c of candidates) {
        const lower = c.toLowerCase();
        const found = columns.find(col => col.toLowerCase() === lower);
        if (found !== undefined) return found;
    }
    if (colIdToName) {
        for (const c of candidates) {
            const mapped = colIdToName.get(c);
            if (mapped !== undefined && columns.includes(mapped)) return mapped;
        }
    }
    throw new Error(`Column not found: "${ref}". Available columns: ${columns.length ? columns.join(", ") : "(none)"}`);
}

interface JoinedTableMeta {
    tableId: string;
    alias?: string;
    prefix: string;
    columns: string[];
    colIdToName?: Map<string, string>;
}

interface JoinedDataset {
    columns: string[];
    allKeys: string[];
    keyToBaseName: Map<string, string>;
    rows: NotebookRow[];
    tableMetas: JoinedTableMeta[];
    colFrequency: Map<string, number>;
}

function matchColumnInMeta(colRef: string, meta: JoinedTableMeta): string | null {
    if (meta.columns.includes(colRef)) return colRef;
    const lower = colRef.toLowerCase();
    const ci = meta.columns.find(c => c.toLowerCase() === lower);
    if (ci !== undefined) return ci;
    if (meta.colIdToName) {
        const mapped = meta.colIdToName.get(colRef);
        if (mapped !== undefined && meta.columns.includes(mapped)) return mapped;
    }
    return null;
}

function tryResolveRefInTableMeta(ref: string, meta: JoinedTableMeta): string | null {
    const refLower = ref.toLowerCase();
    if (meta.alias) {
        const aliasPrefix = `${meta.alias.toLowerCase()}.`;
        if (refLower.startsWith(aliasPrefix)) {
            return matchColumnInMeta(ref.slice(meta.alias.length + 1), meta);
        }
    }
    const tablePrefix = `${meta.tableId.toLowerCase()}.`;
    if (refLower.startsWith(tablePrefix)) {
        return matchColumnInMeta(ref.slice(meta.tableId.length + 1), meta);
    }
    if (!ref.includes(".")) {
        return matchColumnInMeta(ref, meta);
    }
    return null;
}

function executeJoinedTables(
    fromTableId: string,
    fromAlias: string | undefined,
    baseTable: ExtractedWorkspaceTable,
    joins: SqlJoinClause[],
    workspaceTables: Map<string, ExtractedWorkspaceTable>,
): JoinedDataset {
    const tableMetas: JoinedTableMeta[] = [
        {
            tableId: fromTableId,
            alias: fromAlias,
            prefix: fromAlias || fromTableId,
            columns: baseTable.columns,
            colIdToName: baseTable.colIdToName,
        },
    ];

    // Each combined row stores one source row per tableMeta (null when unmatched in LEFT JOIN)
    let combinedRows: Array<Array<NotebookRow | null>> = baseTable.rows.map(r => [r]);

    const findInLeft = (ref: string): {metaIdx: number; colName: string} | null => {
        const matches: Array<{metaIdx: number; colName: string}> = [];
        for (let i = 0; i < tableMetas.length; i++) {
            const colName = tryResolveRefInTableMeta(ref, tableMetas[i]);
            if (colName !== null) matches.push({metaIdx: i, colName});
        }
        return matches.length === 1 ? matches[0] : matches.length > 1 && ref.includes(".") ? matches[0] : null;
    };

    for (const join of joins) {
        const rightTable = workspaceTables.get(join.table);
        if (!rightTable) {
            const available = [...workspaceTables.keys()];
            throw new Error(
                `Table not found: "${join.table}". Available tables: ${available.length ? available.join(", ") : "(none)"}`,
            );
        }

        const rightMeta: JoinedTableMeta = {
            tableId: join.table,
            alias: join.alias,
            prefix: join.alias || join.table,
            columns: rightTable.columns,
            colIdToName: rightTable.colIdToName,
        };

        const leftForward = findInLeft(join.onLeft);
        const rightForward = tryResolveRefInTableMeta(join.onRight, rightMeta);
        const leftReverse = findInLeft(join.onRight);
        const rightReverse = tryResolveRefInTableMeta(join.onLeft, rightMeta);

        let leftKey: {metaIdx: number; colName: string};
        let rightKeyCol: string;

        if (leftForward && rightForward !== null) {
            leftKey = leftForward;
            rightKeyCol = rightForward;
        } else if (leftReverse && rightReverse !== null) {
            leftKey = leftReverse;
            rightKeyCol = rightReverse;
        } else {
            throw new Error(
                `Cannot resolve JOIN ON condition "${join.onLeft} = ${join.onRight}" between left tables [${tableMetas.map(m => m.prefix).join(", ")}] and "${rightMeta.prefix}".`,
            );
        }

        const nextRows: Array<Array<NotebookRow | null>> = [];
        for (const lTuple of combinedRows) {
            const leftSrcRow = lTuple[leftKey.metaIdx];
            const lVal = leftSrcRow ? (leftSrcRow[leftKey.colName] ?? null) : null;
            let matchedAny = false;

            if (lVal !== null) {
                for (const rRow of rightTable.rows) {
                    const rVal = rRow[rightKeyCol] ?? null;
                    if (rVal !== null && valuesEqual(lVal, rVal)) {
                        nextRows.push([...lTuple, rRow]);
                        matchedAny = true;
                    }
                }
            }

            if (!matchedAny && join.type === "LEFT") {
                nextRows.push([...lTuple, null]);
            }
        }

        tableMetas.push(rightMeta);
        combinedRows = nextRows;
    }

    // Count column name frequencies across joined tables to expose unambiguous unqualified names
    const colFrequency = new Map<string, number>();
    for (const meta of tableMetas) {
        const seenInMeta = new Set<string>();
        for (const col of meta.columns) {
            const low = col.toLowerCase();
            if (!seenInMeta.has(low)) {
                seenInMeta.add(low);
                colFrequency.set(low, (colFrequency.get(low) ?? 0) + 1);
            }
        }
    }

    const columns: string[] = [];
    const allKeySet = new Set<string>();
    const keyToBaseName = new Map<string, string>();

    for (const meta of tableMetas) {
        for (const col of meta.columns) {
            const isUnambiguous = (colFrequency.get(col.toLowerCase()) ?? 0) === 1;
            const displayKey = isUnambiguous ? col : `${meta.prefix}.${col}`;
            columns.push(displayKey);

            const tableKey = `${meta.tableId}.${col}`;
            allKeySet.add(tableKey);
            keyToBaseName.set(tableKey, col);

            if (meta.alias) {
                const aliasKey = `${meta.alias}.${col}`;
                allKeySet.add(aliasKey);
                keyToBaseName.set(aliasKey, col);
            }

            if (isUnambiguous) {
                allKeySet.add(col);
                keyToBaseName.set(col, col);
            }
        }
    }

    const rows: NotebookRow[] = combinedRows.map(tuple => {
        const flat: NotebookRow = {};
        for (let t = 0; t < tableMetas.length; t++) {
            const meta = tableMetas[t];
            const srcRow = tuple[t];
            for (const col of meta.columns) {
                const val = srcRow ? (srcRow[col] ?? null) : null;
                flat[`${meta.tableId}.${col}`] = val;
                if (meta.alias) {
                    flat[`${meta.alias}.${col}`] = val;
                }
                if ((colFrequency.get(col.toLowerCase()) ?? 0) === 1) {
                    flat[col] = val;
                }
            }
        }
        return flat;
    });

    return {
        columns,
        allKeys: [...allKeySet],
        keyToBaseName,
        rows,
        tableMetas,
        colFrequency,
    };
}

function resolveJoinedColumnName(ref: string, dataset: JoinedDataset): string {
    if (dataset.allKeys.includes(ref)) return ref;

    const lower = ref.toLowerCase();
    const ci = dataset.allKeys.find(k => k.toLowerCase() === lower);
    if (ci !== undefined) return ci;

    // Try colIdToName mapping (qualified or unambiguous unqualified)
    for (const meta of dataset.tableMetas) {
        const resolvedCol = tryResolveRefInTableMeta(ref, meta);
        if (resolvedCol !== null) {
            const key = `${meta.prefix}.${resolvedCol}`;
            if (dataset.allKeys.includes(key)) return key;
        }
    }

    if (!ref.includes(".") && (dataset.colFrequency.get(lower) ?? 0) > 1) {
        const suggestions = dataset.tableMetas
            .filter(m => m.columns.some(c => c.toLowerCase() === lower))
            .map(m => `${m.prefix}.${ref}`);
        throw new Error(
            `Ambiguous column "${ref}" in JOIN query. Qualify with table or alias (e.g., ${suggestions.join(", ")}).`,
        );
    }

    throw new Error(
        `Column not found: "${ref}". Available columns: ${dataset.columns.length ? dataset.columns.join(", ") : "(none)"}`,
    );
}

function toFiniteNumber(val: NotebookScalarValue): number | null {
    if (typeof val === "number") return Number.isFinite(val) ? val : null;
    if (typeof val === "string") {
        const trimmed = val.trim();
        if (trimmed && CLEAN_NUMBER_RE.test(trimmed)) {
            const n = Number(trimmed.replace(/,/g, ""));
            return Number.isFinite(n) ? n : null;
        }
    }
    return null;
}

function valuesEqual(left: NotebookScalarValue, right: NotebookScalarValue): boolean {
    if (left === null && right === null) return true;
    if (left === null || right === null) return false;
    if (typeof left === "boolean" || typeof right === "boolean") {
        return String(left).toLowerCase() === String(right).toLowerCase();
    }
    const ln = toFiniteNumber(left);
    const rn = toFiniteNumber(right);
    if (ln !== null && rn !== null) return ln === rn;
    return String(left) === String(right);
}

function evalWhereExpr(
    expr: SqlWhereExpr,
    row: NotebookRow,
    resolveCol: (ref: string) => string,
): boolean {
    if (expr.kind === "and") {
        return evalWhereExpr(expr.left, row, resolveCol) && evalWhereExpr(expr.right, row, resolveCol);
    }
    if (expr.kind === "or") {
        return evalWhereExpr(expr.left, row, resolveCol) || evalWhereExpr(expr.right, row, resolveCol);
    }
    const colName = resolveCol(expr.column);
    const left = row[colName] ?? null;

    if (expr.kind === "null_check") {
        const isNull = left === null || left === "";
        return expr.negate ? !isNull : isNull;
    }

    const right = expr.value;
    switch (expr.op) {
        case "=":
            return valuesEqual(left, right);
        case "!=":
            return !valuesEqual(left, right);
        case ">":
        case ">=":
        case "<":
        case "<=": {
            if (left === null || right === null) return false;
            const ln = toFiniteNumber(left);
            const rn = toFiniteNumber(right);
            if (ln !== null && rn !== null) {
                if (expr.op === ">") return ln > rn;
                if (expr.op === ">=") return ln >= rn;
                if (expr.op === "<") return ln < rn;
                return ln <= rn;
            }
            const ls = String(left);
            const rs = String(right);
            if (expr.op === ">") return ls > rs;
            if (expr.op === ">=") return ls >= rs;
            if (expr.op === "<") return ls < rs;
            return ls <= rs;
        }
        case "CONTAINS": {
            if (left === null) return false;
            return String(left).toLowerCase().includes(String(right ?? "").toLowerCase());
        }
        case "NOT_CONTAINS": {
            if (left === null) return true;
            return !String(left).toLowerCase().includes(String(right ?? "").toLowerCase());
        }
        case "LIKE": {
            if (left === null) return false;
            const escaped = String(right ?? "").replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/%/g, ".*").replace(/_/g, ".");
            return new RegExp(`^${escaped}$`, "i").test(String(left));
        }
    }
}

function computeAggregate(
    agg: SqlAggFn,
    colRef: string,
    groupRows: NotebookRow[],
    resolveCol: (ref: string) => string,
): NotebookScalarValue {
    if (agg === "COUNT") {
        if (colRef === "*") return groupRows.length;
        const resolved = resolveCol(colRef);
        return groupRows.filter(r => r[resolved] !== null && r[resolved] !== undefined && r[resolved] !== "").length;
    }

    const resolved = resolveCol(colRef);
    const nonNull = groupRows.map(r => r[resolved]).filter((v): v is string | number | boolean => v !== null && v !== undefined && v !== "");
    if (nonNull.length === 0) return null;

    if (agg === "SUM" || agg === "AVG") {
        const nums = nonNull.map(toFiniteNumber).filter((n): n is number => n !== null);
        if (nums.length === 0) return null;
        const total = nums.reduce((a, b) => a + b, 0);
        return agg === "SUM" ? total : total / nums.length;
    }

    if (agg === "MIN" || agg === "MAX") {
        const nums = nonNull.map(toFiniteNumber);
        if (nums.every((n): n is number => n !== null)) {
            return agg === "MIN" ? Math.min(...nums) : Math.max(...nums);
        }
        const strs = nonNull.map(String).sort((a, b) => a.localeCompare(b));
        return agg === "MIN" ? strs[0] : strs[strs.length - 1];
    }

    return null;
}

function compareScalarValues(a: NotebookScalarValue, b: NotebookScalarValue): number {
    if (a === null && b === null) return 0;
    if (a === null) return 1;
    if (b === null) return -1;
    const an = toFiniteNumber(a);
    const bn = toFiniteNumber(b);
    if (an !== null && bn !== null) return an - bn;
    return String(a).localeCompare(String(b));
}

function executeSqlQuery(
    source: string,
    workspaceTables: Map<string, ExtractedWorkspaceTable>,
): {outputKind: "scalar" | "table"; output: NotebookScalarValue | NotebookTableOutput} {
    const trimmed = source.trim();
    if (!trimmed) {
        throw new Error("SQL query is empty.");
    }
    const tokens = tokenizeSql(trimmed);
    const parsed = new SqlParser(tokens).parse();

    const baseTable = workspaceTables.get(parsed.fromTable);
    if (!baseTable) {
        const available = [...workspaceTables.keys()];
        throw new Error(
            `Table not found: "${parsed.fromTable}". Available tables: ${available.length ? available.join(", ") : "(none)"}`,
        );
    }

    const joinedDataset =
        parsed.joins.length > 0
            ? executeJoinedTables(parsed.fromTable, parsed.tableAlias, baseTable, parsed.joins, workspaceTables)
            : null;

    const columns = joinedDataset ? joinedDataset.columns : baseTable.columns;
    const rows = joinedDataset ? joinedDataset.rows : baseTable.rows;
    const resolveCol = (ref: string): string =>
        joinedDataset
            ? resolveJoinedColumnName(ref, joinedDataset)
            : resolveColumnName(ref, baseTable.columns, parsed.tableAlias, baseTable.colIdToName);

    // 1. WHERE filter
    const filtered = parsed.where
        ? rows.filter(row => evalWhereExpr(parsed.where!, row, resolveCol))
        : rows;

    const hasAggregate = parsed.selectItems.some(item => item.agg !== undefined);
    const hasGroupBy = parsed.groupBy.length > 0;

    // Resolve output column names for SELECT items
    interface ResolvedSelect {
        outputName: string;
        item: SqlSelectItem;
        resolvedCol?: string;
        autoBaseName?: string;
    }

    const resolvedSelects: ResolvedSelect[] = [];
    for (const item of parsed.selectItems) {
        if (item.wildcard) {
            if (joinedDataset && item.wildcardPrefix) {
                const pLow = item.wildcardPrefix.toLowerCase();
                const targetMeta = joinedDataset.tableMetas.find(
                    m => m.alias?.toLowerCase() === pLow || m.tableId.toLowerCase() === pLow,
                );
                if (!targetMeta) {
                    throw new Error(`Unknown table or alias in "${item.wildcardPrefix}.*"`);
                }
                for (const c of targetMeta.columns) {
                    const key = `${targetMeta.prefix}.${c}`;
                    resolvedSelects.push({
                        outputName: c,
                        item: {column: key},
                        resolvedCol: key,
                        autoBaseName: c,
                    });
                }
            } else {
                for (const c of columns) {
                    resolvedSelects.push({outputName: c, item: {column: c}, resolvedCol: c});
                }
            }
        } else if (item.agg) {
            const colLabel = item.column === "*" ? "*" : resolveCol(item.column);
            const displayLabel =
                colLabel === "*" ? "*" : joinedDataset ? (joinedDataset.keyToBaseName.get(colLabel) ?? colLabel) : colLabel;
            const outputName = item.alias || `${item.agg}(${displayLabel})`;
            resolvedSelects.push({outputName, item, resolvedCol: colLabel});
        } else {
            const resolvedCol = resolveCol(item.column);
            if (item.alias) {
                resolvedSelects.push({outputName: item.alias, item, resolvedCol});
            } else if (joinedDataset) {
                const baseName = joinedDataset.keyToBaseName.get(resolvedCol) ?? resolvedCol;
                resolvedSelects.push({outputName: baseName, item, resolvedCol, autoBaseName: baseName});
            } else {
                resolvedSelects.push({outputName: resolvedCol, item, resolvedCol});
            }
        }
    }

    // Disambiguate colliding unaliased output column names in JOIN queries (e.g., SELECT a.id, b.id)
    if (joinedDataset) {
        const nameCounts = new Map<string, number>();
        for (const sel of resolvedSelects) {
            const key = sel.outputName.toLowerCase();
            nameCounts.set(key, (nameCounts.get(key) ?? 0) + 1);
        }
        for (const sel of resolvedSelects) {
            if (sel.autoBaseName && sel.resolvedCol && (nameCounts.get(sel.outputName.toLowerCase()) ?? 0) > 1) {
                sel.outputName = sel.resolvedCol;
            }
        }
    }

    // 2. Projection / Grouping / Aggregation
    interface ProjectedEntry {
        outRow: NotebookRow;
        sourceRow: NotebookRow;
        groupRows: NotebookRow[];
    }

    let projected: ProjectedEntry[] = [];

    if (hasGroupBy) {
        const groupCols = parsed.groupBy.map(c => resolveCol(c));
        const groups = new Map<string, NotebookRow[]>();
        for (const row of filtered) {
            const key = JSON.stringify(groupCols.map(c => row[c] ?? null));
            const bucket = groups.get(key);
            if (bucket) bucket.push(row);
            else groups.set(key, [row]);
        }
        for (const groupRows of groups.values()) {
            const outRow: NotebookRow = {};
            for (const sel of resolvedSelects) {
                if (sel.item.agg) {
                    outRow[sel.outputName] = computeAggregate(sel.item.agg, sel.item.column, groupRows, resolveCol);
                } else {
                    outRow[sel.outputName] = groupRows[0][sel.resolvedCol!] ?? null;
                }
            }
            projected.push({outRow, sourceRow: groupRows[0], groupRows});
        }
    } else if (hasAggregate) {
        const outRow: NotebookRow = {};
        for (const sel of resolvedSelects) {
            if (sel.item.agg) {
                outRow[sel.outputName] = computeAggregate(sel.item.agg, sel.item.column, filtered, resolveCol);
            } else {
                outRow[sel.outputName] = filtered.length > 0 ? (filtered[0][sel.resolvedCol!] ?? null) : null;
            }
        }
        projected.push({outRow, sourceRow: filtered[0] ?? {}, groupRows: filtered});
    } else {
        projected = filtered.map(row => {
            const outRow: NotebookRow = {};
            for (const sel of resolvedSelects) {
                outRow[sel.outputName] = row[sel.resolvedCol!] ?? null;
            }
            return {outRow, sourceRow: row, groupRows: [row]};
        });
    }

    const outColumns = resolvedSelects.map(s => s.outputName);

    // 2b. HAVING filter (supports output aliases, aggregate expressions like COUNT(*) / SUM(col), and grouped columns)
    if (parsed.having) {
        projected = projected.filter(entry => {
            const havingRow: NotebookRow = {...entry.sourceRow, ...entry.outRow};
            const resolveHavingCol = (ref: string): string => {
                if (ref.startsWith("__AGG__:")) {
                    const firstColon = ref.indexOf(":", "__AGG__:".length);
                    const agg = ref.slice("__AGG__:".length, firstColon) as SqlAggFn;
                    const argCol = ref.slice(firstColon + 1);
                    havingRow[ref] = computeAggregate(agg, argCol, entry.groupRows, resolveCol);
                    return ref;
                }
                const exactOut = outColumns.find(c => c === ref);
                if (exactOut) return exactOut;
                const low = ref.toLowerCase();
                const ciOut = outColumns.find(c => c.toLowerCase() === low);
                if (ciOut) return ciOut;
                return resolveCol(ref);
            };
            return evalWhereExpr(parsed.having!, havingRow, resolveHavingCol);
        });
    }

    // 3. DISTINCT
    if (parsed.distinct) {
        const seen = new Set<string>();
        projected = projected.filter(entry => {
            const sig = JSON.stringify(outColumns.map(c => entry.outRow[c] ?? null));
            if (seen.has(sig)) return false;
            seen.add(sig);
            return true;
        });
    }

    // 4. ORDER BY
    if (parsed.orderBy.length > 0) {
        const orderResolvers = parsed.orderBy.map(o => {
            // Check output columns / aliases first (exact then case-insensitive)
            let outMatch = outColumns.find(c => c === o.column);
            if (!outMatch) {
                const low = o.column.toLowerCase();
                outMatch = outColumns.find(c => c.toLowerCase() === low);
            }
            if (outMatch) {
                return {dir: o.dir, getValue: (e: ProjectedEntry) => e.outRow[outMatch!] ?? null};
            }
            // Fallback to source table column (supports qualified alias.col and table.col)
            const srcCol = resolveCol(o.column);
            return {dir: o.dir, getValue: (e: ProjectedEntry) => e.sourceRow[srcCol] ?? null};
        });

        projected.sort((a, b) => {
            for (const ord of orderResolvers) {
                const cmp = compareScalarValues(ord.getValue(a), ord.getValue(b));
                if (cmp !== 0) return ord.dir === "DESC" ? -cmp : cmp;
            }
            return 0;
        });
    }

    // 5. LIMIT / OFFSET
    if (parsed.offset > 0 || parsed.limit !== undefined) {
        const start = parsed.offset;
        const end = parsed.limit !== undefined ? start + parsed.limit : undefined;
        projected = projected.slice(start, end);
    }

    const finalRows = projected.map(e => e.outRow);

    // 6. Scalar classification for single 1x1 aggregate queries (e.g., SELECT SUM(매출) FROM sheet-q4-rev)
    const isSingleAggregate =
        hasAggregate && !hasGroupBy && outColumns.length === 1 && finalRows.length === 1;
    if (isSingleAggregate) {
        return {
            outputKind: "scalar",
            output: finalRows[0][outColumns[0]] ?? null,
        };
    }

    return {
        outputKind: "table",
        output: {
            columns: outColumns,
            rows: finalRows,
        },
    };
}

/* -------------------------------------------------------------------------- */
/* Safe Sandboxed JavaScript Compute Engine                                   */
/* -------------------------------------------------------------------------- */

function deepFreezeSnapshot<T>(value: T): T {
    if (value === null || typeof value !== "object") return value;
    if (Array.isArray(value)) {
        for (const item of value) deepFreezeSnapshot(item);
        return Object.freeze(value);
    }
    for (const val of Object.values(value as Record<string, unknown>)) {
        deepFreezeSnapshot(val);
    }
    return Object.freeze(value);
}

function buildReadOnlyTablesProxy(
    workspaceTables: Map<string, ExtractedWorkspaceTable>,
): Record<string, ReadonlyArray<Readonly<NotebookRow>> & {readonly rows: ReadonlyArray<Readonly<NotebookRow>>; readonly columns: ReadonlyArray<string>}> {
    const out: Record<
        string,
        ReadonlyArray<Readonly<NotebookRow>> & {readonly rows: ReadonlyArray<Readonly<NotebookRow>>; readonly columns: ReadonlyArray<string>}
    > = {};

    for (const [unitId, tbl] of workspaceTables.entries()) {
        const frozenRows = tbl.rows.map(r => Object.freeze({...r}));
        const frozenCols = Object.freeze([...tbl.columns]);
        Object.defineProperty(frozenRows, "rows", {value: frozenRows, enumerable: false, configurable: false});
        Object.defineProperty(frozenRows, "columns", {value: frozenCols, enumerable: false, configurable: false});
        out[unitId] = Object.freeze(frozenRows) as ReadonlyArray<Readonly<NotebookRow>> & {
            readonly rows: ReadonlyArray<Readonly<NotebookRow>>;
            readonly columns: ReadonlyArray<string>;
        };
    }

    return Object.freeze(out);
}

function isChartCandidate(val: unknown): val is {kind: "bar" | "line" | "pie"; title?: string; data: Array<{label?: unknown; value?: unknown}>} {
    if (!val || typeof val !== "object" || Array.isArray(val)) return false;
    const obj = val as Record<string, unknown>;
    return (obj.kind === "bar" || obj.kind === "line" || obj.kind === "pie") && Array.isArray(obj.data);
}

function normalizeChartOutput(raw: {kind: "bar" | "line" | "pie"; title?: unknown; data: Array<{label?: unknown; value?: unknown}>}): NotebookChartOutput {
    return {
        kind: raw.kind,
        ...(typeof raw.title === "string" && raw.title.trim() ? {title: raw.title} : {}),
        data: raw.data.map((pt, idx) => {
            const p = pt && typeof pt === "object" ? (pt as Record<string, unknown>) : {};
            const num = typeof p.value === "number" ? p.value : Number(p.value);
            return {
                label: p.label !== undefined && p.label !== null ? String(p.label) : `#${idx + 1}`,
                value: Number.isFinite(num) ? num : 0,
            };
        }),
    };
}

function classifyJsOutput(val: unknown): {outputKind: NotebookOutputKind; output: unknown} {
    if (val === undefined) {
        return {outputKind: "none", output: null};
    }
    if (val === null || typeof val === "string" || typeof val === "number" || typeof val === "boolean") {
        if (typeof val === "number" && !Number.isFinite(val)) {
            return {outputKind: "scalar", output: String(val)};
        }
        return {outputKind: "scalar", output: val};
    }

    // Direct chart object: {kind: "bar"|"line", data: [...]}
    if (isChartCandidate(val)) {
        return {outputKind: "chart", output: normalizeChartOutput(val)};
    }

    // Wrapped chart object: {chart: {kind: "bar"|"line", data: [...]}}
    if (typeof val === "object" && !Array.isArray(val) && "chart" in (val as Record<string, unknown>)) {
        const inner = (val as Record<string, unknown>).chart;
        if (isChartCandidate(inner)) {
            return {outputKind: "chart", output: normalizeChartOutput(inner)};
        }
    }

    // Explicit NotebookTableOutput: {columns: string[], rows: object[]}
    if (
        typeof val === "object" &&
        !Array.isArray(val) &&
        Array.isArray((val as Record<string, unknown>).columns) &&
        Array.isArray((val as Record<string, unknown>).rows)
    ) {
        const cols = ((val as Record<string, unknown>).columns as unknown[]).map(String);
        const rows = ((val as Record<string, unknown>).rows as unknown[]).map(item => {
            const rec = item && typeof item === "object" && !Array.isArray(item) ? (item as Record<string, unknown>) : {};
            const row: NotebookRow = {};
            for (const c of cols) row[c] = coerceCellValue(rec[c]);
            return row;
        });
        return {outputKind: "table", output: {columns: cols, rows}};
    }

    // Array of objects -> table
    if (Array.isArray(val)) {
        if (val.length === 0) {
            return {outputKind: "table", output: {columns: [], rows: []}};
        }
        const allObjects = val.every(item => item !== null && typeof item === "object" && !Array.isArray(item));
        if (allObjects) {
            const colSet = new Set<string>();
            for (const item of val as Array<Record<string, unknown>>) {
                for (const k of Object.keys(item)) colSet.add(k);
            }
            const columns = [...colSet];
            const rows: NotebookRow[] = (val as Array<Record<string, unknown>>).map(item => {
                const row: NotebookRow = {};
                for (const c of columns) row[c] = coerceCellValue(item[c]);
                return row;
            });
            return {outputKind: "table", output: {columns, rows}};
        }
        const rows: NotebookRow[] = val.map(v => ({value: coerceCellValue(v)}));
        return {outputKind: "table", output: {columns: ["value"], rows}};
    }

    // Plain object -> single-row table
    const obj = val as Record<string, unknown>;
    const columns = Object.keys(obj);
    if (columns.length > 0) {
        const row: NotebookRow = {};
        for (const c of columns) row[c] = coerceCellValue(obj[c]);
        return {outputKind: "table", output: {columns, rows: [row]}};
    }

    return {outputKind: "scalar", output: JSON.stringify(val)};
}

function executeJsCell(
    source: string,
    workspaceTables: Map<string, ExtractedWorkspaceTable>,
    priorCells: Record<string, unknown>,
    notebookParams: NotebookParam[] = [],
): {outputKind: NotebookOutputKind; output: unknown} {
    const tables = buildReadOnlyTablesProxy(workspaceTables);
    const cells = deepFreezeSnapshot(structuredClone(priorCells));
    const paramsObj: Record<string, string | number> = {};
    for (const p of notebookParams) {
        if (p.name) paramsObj[p.name] = p.value;
    }
    const params = Object.freeze(paramsObj);

    const sum = (values: unknown, key?: string): number => {
        if (!Array.isArray(values)) return 0;
        let total = 0;
        for (const item of values) {
            const raw = key !== undefined && item && typeof item === "object" ? (item as Record<string, unknown>)[key] : item;
            const n = typeof raw === "number" ? raw : Number(raw);
            if (Number.isFinite(n)) total += n;
        }
        return total;
    };

    const avg = (values: unknown, key?: string): number => {
        if (!Array.isArray(values) || values.length === 0) return 0;
        let total = 0;
        let count = 0;
        for (const item of values) {
            const raw = key !== undefined && item && typeof item === "object" ? (item as Record<string, unknown>)[key] : item;
            const n = typeof raw === "number" ? raw : Number(raw);
            if (Number.isFinite(n)) {
                total += n;
                count++;
            }
        }
        return count === 0 ? 0 : total / count;
    };

    const min = (values: unknown, key?: string): number => {
        if (!Array.isArray(values) || values.length === 0) return 0;
        let best = Infinity;
        for (const item of values) {
            const raw = key !== undefined && item && typeof item === "object" ? (item as Record<string, unknown>)[key] : item;
            const n = typeof raw === "number" ? raw : Number(raw);
            if (Number.isFinite(n) && n < best) best = n;
        }
        return best === Infinity ? 0 : best;
    };

    const max = (values: unknown, key?: string): number => {
        if (!Array.isArray(values) || values.length === 0) return 0;
        let best = -Infinity;
        for (const item of values) {
            const raw = key !== undefined && item && typeof item === "object" ? (item as Record<string, unknown>)[key] : item;
            const n = typeof raw === "number" ? raw : Number(raw);
            if (Number.isFinite(n) && n > best) best = n;
        }
        return best === -Infinity ? 0 : best;
    };

    const round = (value: number, decimals = 0): number => {
        const n = Number(value);
        if (!Number.isFinite(n)) return 0;
        const factor = 10 ** Math.max(0, Math.min(10, Math.trunc(decimals)));
        return Math.round(n * factor) / factor;
    };

    const fn = new Function("tables", "cells", "params", "sum", "avg", "min", "max", "round", '"use strict";\n' + source);
    const result = fn(tables, cells, params, sum, avg, min, max, round);
    return classifyJsOutput(result);
}

function parseCellOutput(cell: NotebookCell): unknown {
    if (!cell.outputJson || cell.outputKind === "none") return null;
    try {
        return JSON.parse(cell.outputJson);
    } catch {
        return cell.outputJson;
    }
}

/* -------------------------------------------------------------------------- */
/* NotebookFacade                                                             */
/* -------------------------------------------------------------------------- */

/**
 * High-level semantic Facade for BaroCSS Office Executable Notebooks (`OFFICE_NOTEBOOK_SCHEMA`).
 * Combines Markdown narrative, zero-dependency SQL over live Workspace Sheets & Databases,
 * and sandboxed JavaScript compute cells persisted as native CRDT `nb-cell` nodes.
 */
export class NotebookFacade {
    readonly workspace: Workspace;
    readonly unit: DocUnit;

    constructor(workspace: Workspace, unit: DocUnit) {
        this.workspace = workspace;
        this.unit = unit;
    }

    get id(): string {
        return this.unit.id;
    }

    private isMaterialized(): boolean {
        const children = this.unit.readModel().children ?? [];
        const headerNode = children.find(c => c.type === "nb-header");
        const cellNodes = children.filter(c => c.type === "nb-cell");
        if (cellNodes.length > 0) return true;
        if (headerNode && Array.isArray(headerNode.runs) && headerNode.runs.length > 0) return true;
        return false;
    }

    private ensureMaterialized(): NotebookSpec {
        const spec = this.getSpec();
        if (!this.isMaterialized()) {
            writeNativeNotebookNodes(this.unit, spec);
        }
        return spec;
    }

    getSpec(): NotebookSpec {
        const meta = this.workspace.getUnitMeta(this.unit.id);
        const children = this.unit.readModel().children ?? [];
        const headerNode = children.find(c => c.type === "nb-header");
        const allCellNodes = children.filter(c => c.type === "nb-cell");
        const paramsNode = allCellNodes.find(c => c.attrs?.cellId === PARAMS_META_CELL_ID);
        const cellNodes = allCellNodes.filter(c => c.attrs?.cellId !== PARAMS_META_CELL_ID);

        if (this.isMaterialized() && headerNode) {
            const a = (headerNode.attrs ?? {}) as Record<string, unknown>;
            const title = typeof a.title === "string" && a.title ? a.title : meta?.title ?? "새 데이터 노트북";
            const description = typeof a.description === "string" ? a.description : "";
            const params = parseParamsFromNode(paramsNode);
            return {
                title,
                description,
                cells: cellNodes.map((n, idx) => parseCellNode(n, idx)),
                params,
            };
        }

        return {
            ...defaultNotebookSpec(meta?.title),
            params: [],
        };
    }

    getParams(): NotebookParam[] {
        const children = this.unit.readModel().children ?? [];
        const paramsNode = children.find(c => c.type === "nb-cell" && c.attrs?.cellId === PARAMS_META_CELL_ID);
        return parseParamsFromNode(paramsNode);
    }

    private persistParams(params: NotebookParam[]): void {
        this.ensureMaterialized();
        const children = this.unit.readModel().children ?? [];
        const nodeIdx = children.findIndex(c => c.type === "nb-cell" && c.attrs?.cellId === PARAMS_META_CELL_ID);
        if (params.length === 0) {
            if (nodeIdx >= 0) {
                this.unit.client.edit([{op: "delete", at: [nodeIdx], count: 1}] as never);
            }
            return;
        }
        const metaNode = paramsToMetaNode(params);
        if (nodeIdx >= 0) {
            this.unit.client.edit([{op: "update", at: [nodeIdx], attrs: metaNode.attrs ?? {}}] as never);
        } else {
            const headerIdx = children.findIndex(c => c.type === "nb-header");
            const insertAt = headerIdx >= 0 ? headerIdx + 1 : 0;
            this.unit.client.edit([{op: "insert", at: [insertAt], content: [metaNode]}] as never);
        }
    }

    upsertParam(param: Omit<NotebookParam, "id"> & {id?: string}): NotebookParam {
        this.ensureMaterialized();
        const cleanName = String(param.name || "").trim();
        if (!cleanName) {
            throw new Error("Notebook parameter name is required.");
        }
        const current = this.getParams();
        const existingIdx = current.findIndex(
            p => (param.id && p.id === param.id) || p.name === cleanName,
        );
        const existing = existingIdx >= 0 ? current[existingIdx] : undefined;
        const normalized = normalizeNotebookParam({...param, name: cleanName}, existing);
        const next = [...current];
        if (existingIdx >= 0) {
            next[existingIdx] = normalized;
        } else {
            next.push(normalized);
        }
        this.persistParams(next);
        return normalized;
    }

    setParamValue(nameOrId: string, value: string | number, autoRunAll?: boolean): NotebookRunResult[] {
        this.ensureMaterialized();
        const current = this.getParams();
        const idx = current.findIndex(p => p.id === nameOrId || p.name === nameOrId);
        if (idx < 0) {
            throw new Error(`Notebook parameter not found: ${nameOrId}`);
        }
        const target = current[idx];
        let nextVal: string | number = value;
        if (target.kind === "slider") {
            const n = typeof value === "number" ? value : Number(value);
            nextVal = Number.isFinite(n) ? n : (target.min ?? 0);
        }
        const next = current.map((p, i) => (i === idx ? {...p, value: nextVal} : p));
        this.persistParams(next);
        if (autoRunAll) {
            return this.runAll();
        }
        return [];
    }

    removeParam(nameOrId: string): NotebookParam[] {
        this.ensureMaterialized();
        const current = this.getParams();
        const next = current.filter(p => p.id !== nameOrId && p.name !== nameOrId);
        this.persistParams(next);
        return next;
    }

    setHeader(patch: {title?: string; description?: string}): NotebookSpec {
        const current = this.getSpec();
        const next: NotebookSpec = {
            title: patch.title !== undefined ? patch.title : current.title,
            description: patch.description !== undefined ? patch.description : current.description,
            cells: current.cells,
            params: current.params,
        };
        writeNativeNotebookNodes(this.unit, next);
        if (patch.title && this.workspace.getUnitMeta(this.unit.id)) {
            this.workspace.renameUnit(this.unit.id, patch.title);
        }
        return next;
    }

    addCell(cell: {id?: string; name?: string; type: NotebookCellType; source: string}): NotebookCell {
        const spec = this.ensureMaterialized();
        const id = cell.id || `cell-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`;
        const name = cell.name !== undefined ? cell.name : `cell_${spec.cells.length + 1}`;
        const created: NotebookCell = {
            id,
            name,
            type: VALID_CELL_TYPES.has(cell.type) ? cell.type : "sql",
            source: cell.source ?? "",
            outputKind: "none",
            outputJson: "",
            lastRunAt: "",
            durationMs: 0,
        };
        const children = this.unit.readModel().children ?? [];
        this.unit.client.edit([{op: "insert", at: [children.length], content: [notebookCellToNode(created)]}] as never);
        return created;
    }

    updateCell(cellId: string, patch: {name?: string; type?: NotebookCellType; source?: string}): NotebookSpec {
        if (cellId === PARAMS_META_CELL_ID) return this.getSpec();
        this.ensureMaterialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "nb-cell" && c.attrs?.cellId === cellId);
        if (idx >= 0) {
            const existing = parseCellNode(children[idx], idx);
            const merged: NotebookCell = {
                ...existing,
                ...(patch.name !== undefined ? {name: patch.name} : {}),
                ...(patch.type !== undefined && VALID_CELL_TYPES.has(patch.type) ? {type: patch.type} : {}),
                ...(patch.source !== undefined ? {source: patch.source} : {}),
            };
            const attrs = notebookCellToNode(merged).attrs ?? {};
            this.unit.client.edit([{op: "update", at: [idx], attrs}] as never);
        }
        return this.getSpec();
    }

    removeCell(cellId: string): NotebookSpec {
        if (cellId === PARAMS_META_CELL_ID) return this.getSpec();
        this.ensureMaterialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "nb-cell" && c.attrs?.cellId === cellId);
        if (idx >= 0 && children.length > 1) {
            this.unit.client.edit([{op: "delete", at: [idx], count: 1}] as never);
        }
        return this.getSpec();
    }

    moveCell(fromIndex: number, toIndex: number): NotebookSpec {
        const spec = this.ensureMaterialized();
        if (fromIndex < 0 || fromIndex >= spec.cells.length || toIndex < 0 || toIndex >= spec.cells.length) {
            return spec;
        }
        if (fromIndex === toIndex) return spec;
        const nextCells = [...spec.cells];
        const [item] = nextCells.splice(fromIndex, 1);
        nextCells.splice(toIndex, 0, item);
        const nextSpec: NotebookSpec = {...spec, cells: nextCells};
        writeNativeNotebookNodes(this.unit, nextSpec);
        return nextSpec;
    }

    listDataSources(): NotebookDataSourceInfo[] {
        const tables = collectWorkspaceTables(this.workspace);
        const out: NotebookDataSourceInfo[] = [];
        for (const meta of this.workspace.listUnits()) {
            if (meta.kind === "sheet" || meta.kind === "database") {
                const tbl = tables.get(meta.id);
                out.push({
                    id: meta.id,
                    title: meta.title,
                    kind: meta.kind,
                    rowCount: tbl?.rows.length ?? 0,
                    columns: tbl?.columns ?? [],
                });
            }
        }
        return out;
    }

    runCell(cellId: string): NotebookRunResult {
        const spec = this.ensureMaterialized();
        const cellIdx = spec.cells.findIndex(c => c.id === cellId || (c.name && c.name === cellId));
        if (cellIdx < 0) {
            throw new Error(`Notebook cell not found: ${cellId}`);
        }
        const cell = spec.cells[cellIdx];
        const started = performance.now();
        const lastRunAt = new Date().toISOString();

        let outputKind: NotebookOutputKind = "none";
        let output: unknown = null;
        let outputJson = "";
        let error: string | undefined;

        if (cell.type === "markdown") {
            outputKind = "none";
            output = null;
            outputJson = "";
        } else {
            try {
                const workspaceTables = collectWorkspaceTables(this.workspace);
                const notebookParams = spec.params ?? [];
                if (cell.type === "sql") {
                    const resolvedSql = interpolateSqlParams(cell.source, notebookParams);
                    const res = executeSqlQuery(resolvedSql, workspaceTables);
                    outputKind = res.outputKind;
                    output = res.output;
                    outputJson = JSON.stringify(res.output);
                } else {
                    // Build read-only outputs of prior/other evaluated cells
                    const priorCells: Record<string, unknown> = {};
                    for (let i = 0; i < spec.cells.length; i++) {
                        if (i === cellIdx) continue;
                        const other = spec.cells[i];
                        if (other.outputKind === "none" || other.outputKind === "error") continue;
                        const val = parseCellOutput(other);
                        if (other.name) priorCells[other.name] = val;
                        priorCells[other.id] = val;
                    }
                    const res = executeJsCell(cell.source, workspaceTables, priorCells, notebookParams);
                    outputKind = res.outputKind;
                    output = res.output;
                    outputJson = res.outputKind === "none" ? "" : JSON.stringify(res.output);
                }
            } catch (err) {
                const msg = err instanceof Error ? err.message : String(err);
                outputKind = "error";
                output = msg;
                outputJson = JSON.stringify(msg);
                error = msg;
            }
        }

        const durationMs = Math.max(0, Math.min(600000, Math.round(performance.now() - started)));

        // Persist execution result directly onto the CRDT nb-cell node
        const children = this.unit.readModel().children ?? [];
        const nodeIdx = children.findIndex(c => c.type === "nb-cell" && c.attrs?.cellId === cell.id);
        if (nodeIdx >= 0) {
            const updated: NotebookCell = {
                ...cell,
                outputKind,
                outputJson,
                lastRunAt,
                durationMs,
            };
            const attrs = notebookCellToNode(updated).attrs ?? {};
            this.unit.client.edit([{op: "update", at: [nodeIdx], attrs}] as never);
        }

        return {
            cellId: cell.id,
            name: cell.name,
            type: cell.type,
            outputKind,
            output,
            outputJson,
            lastRunAt,
            durationMs,
            ...(error ? {error} : {}),
        };
    }

    private buildDownstreamGraph(cells: NotebookCell[]): Map<string, Set<string>> {
        const adj = new Map<string, Set<string>>();
        for (const c of cells) adj.set(c.id, new Set<string>());

        for (let j = 0; j < cells.length; j++) {
            const target = cells[j];
            if (target.type !== "js") continue;
            const refs = extractJsCellDependencies(target.source);
            if (refs.length === 0) continue;

            for (const ref of refs) {
                // Match the nearest preceding executable cell whose name or id matches `ref`
                let matched: NotebookCell | undefined;
                for (let i = j - 1; i >= 0; i--) {
                    const candidate = cells[i];
                    if (candidate.type === "markdown") continue;
                    if ((candidate.name && candidate.name === ref) || candidate.id === ref) {
                        matched = candidate;
                        break;
                    }
                }
                if (matched) {
                    adj.get(matched.id)!.add(target.id);
                }
            }
        }
        return adj;
    }

    getDownstreamCellIds(cellId: string): string[] {
        const spec = this.getSpec();
        const startCell = spec.cells.find(c => c.id === cellId || (c.name && c.name === cellId));
        if (!startCell) return [];

        const adj = this.buildDownstreamGraph(spec.cells);
        const indexById = new Map(spec.cells.map((c, idx) => [c.id, idx]));

        // BFS to collect all direct and transitive downstream cells
        const reachable = new Set<string>();
        const queue: string[] = [startCell.id];
        while (queue.length > 0) {
            const curr = queue.shift()!;
            for (const nxt of adj.get(curr) ?? []) {
                if (nxt !== startCell.id && !reachable.has(nxt)) {
                    reachable.add(nxt);
                    queue.push(nxt);
                }
            }
        }

        if (reachable.size === 0) return [];

        // Kahn's topological sort over the reachable subgraph, breaking ties by cell index
        const inDegree = new Map<string, number>();
        for (const id of reachable) inDegree.set(id, 0);
        for (const u of reachable) {
            for (const v of adj.get(u) ?? []) {
                if (reachable.has(v)) {
                    inDegree.set(v, (inDegree.get(v) ?? 0) + 1);
                }
            }
        }

        const ready = [...reachable]
            .filter(id => (inDegree.get(id) ?? 0) === 0)
            .sort((a, b) => (indexById.get(a) ?? 0) - (indexById.get(b) ?? 0));

        const ordered: string[] = [];
        while (ready.length > 0) {
            const u = ready.shift()!;
            ordered.push(u);
            for (const v of adj.get(u) ?? []) {
                if (!reachable.has(v)) continue;
                const deg = (inDegree.get(v) ?? 0) - 1;
                inDegree.set(v, deg);
                if (deg === 0) {
                    ready.push(v);
                    ready.sort((a, b) => (indexById.get(a) ?? 0) - (indexById.get(b) ?? 0));
                }
            }
        }

        return ordered;
    }

    runCellWithDownstream(cellId: string): NotebookRunResult[] {
        const first = this.runCell(cellId);
        const downstreamIds = this.getDownstreamCellIds(first.cellId);
        const results: NotebookRunResult[] = [first];
        for (const depId of downstreamIds) {
            results.push(this.runCell(depId));
        }
        return results;
    }

    runAll(): NotebookRunResult[] {
        const spec = this.ensureMaterialized();
        const results: NotebookRunResult[] = [];
        for (const cell of spec.cells) {
            results.push(this.runCell(cell.id));
        }
        return results;
    }

    readCellBindingValue(cellNameOrId: string, formatOverride?: string): {value: string; error?: string} {
        const spec = this.getSpec();
        const needle = cellNameOrId.trim();
        let fieldKey = "";
        let cell = spec.cells.find(c => c.name === needle || c.id === needle);
        if (!cell) {
            const lower = needle.toLowerCase();
            cell = spec.cells.find(c => c.name.toLowerCase() === lower || c.id.toLowerCase() === lower);
        }
        if (!cell && needle.includes(".")) {
            const dotIdx = needle.indexOf(".");
            const cellPart = needle.slice(0, dotIdx).trim();
            fieldKey = needle.slice(dotIdx + 1).trim();
            cell =
                spec.cells.find(c => c.name === cellPart || c.id === cellPart) ??
                spec.cells.find(c => c.name.toLowerCase() === cellPart.toLowerCase() || c.id.toLowerCase() === cellPart.toLowerCase());
        }
        if (!cell) {
            return {value: "#REF!", error: `Notebook cell not found: ${cellNameOrId}`};
        }

        if (cell.type === "markdown") {
            const firstLine = cell.source
                .split("\n")
                .map(l => l.replace(/^#+\s*/, "").trim())
                .find(Boolean);
            return {value: firstLine ?? ""};
        }

        // Auto-evaluate (including any un-evaluated upstream executable cells) if not run yet
        if (cell.outputKind === "none" && !cell.outputJson) {
            cell = this.resolveAndEvaluateCell(cell.id);
        }

        if (cell.outputKind === "error") {
            const parsedErr = parseCellOutput(cell);
            const msg = typeof parsedErr === "string" ? parsedErr : "Notebook cell error";
            return {value: "#ERROR!", error: msg};
        }

        if (cell.outputKind === "scalar") {
            const parsed = parseCellOutput(cell);
            if (fieldKey && parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
                const rec = parsed as Record<string, unknown>;
                const key =
                    Object.keys(rec).find(k => k === fieldKey) ??
                    Object.keys(rec).find(k => k.toLowerCase() === fieldKey.toLowerCase());
                if (!key) {
                    return {value: "#REF!", error: `Notebook field not found: ${cellNameOrId}`};
                }
                return {value: formatScalarForBinding(rec[key], formatOverride)};
            }
            return {value: formatScalarForBinding(parsed, formatOverride)};
        }

        if (cell.outputKind === "table") {
            const parsed = parseCellOutput(cell) as NotebookTableOutput | null;
            if (!parsed || !Array.isArray(parsed.rows)) return {value: "0 rows"};
            if (fieldKey) {
                if (parsed.rows.length === 0) return {value: ""};
                const matchedCol =
                    parsed.columns.find(c => c === fieldKey) ??
                    parsed.columns.find(c => c.toLowerCase() === fieldKey.toLowerCase()) ??
                    Object.keys(parsed.rows[0] ?? {}).find(k => k.toLowerCase() === fieldKey.toLowerCase());
                if (!matchedCol) {
                    return {value: "#REF!", error: `Notebook column not found: ${cellNameOrId}`};
                }
                return {value: formatScalarForBinding(parsed.rows[0][matchedCol], formatOverride)};
            }
            if (parsed.columns.length === 1 && parsed.rows.length === 1) {
                const onlyVal = parsed.rows[0][parsed.columns[0]];
                return {value: formatScalarForBinding(onlyVal, formatOverride)};
            }
            return {value: `${parsed.rows.length} rows`};
        }

        if (cell.outputKind === "chart") {
            const parsed = parseCellOutput(cell) as NotebookChartOutput | null;
            if (!parsed || !Array.isArray(parsed.data)) return {value: "0 series points"};
            return {
                value: parsed.title
                    ? `${parsed.title} (${parsed.data.length} pts)`
                    : `${parsed.data.length} series points`,
            };
        }

        return {value: ""};
    }

    private resolveAndEvaluateCell(cellIdOrName: string): NotebookCell {
        const spec = this.getSpec();
        const needle = cellIdOrName.trim();
        let idx = spec.cells.findIndex(c => c.id === needle || (c.name && c.name === needle));
        if (idx < 0) {
            const lower = needle.toLowerCase();
            idx = spec.cells.findIndex(c => c.id.toLowerCase() === lower || (c.name && c.name.toLowerCase() === lower));
        }
        if (idx < 0) {
            throw new Error(`Notebook cell not found: ${cellIdOrName}`);
        }
        let cell = spec.cells[idx];
        if (cell.type !== "markdown" && cell.outputKind === "none" && !cell.outputJson) {
            // Ensure upstream un-evaluated executable cells are evaluated first
            for (let i = 0; i < idx; i++) {
                const upstream = spec.cells[i];
                if (upstream.type !== "markdown" && upstream.outputKind === "none" && !upstream.outputJson) {
                    this.runCell(upstream.id);
                }
            }
            const ran = this.runCell(cell.id);
            cell = {
                ...cell,
                outputKind: ran.outputKind,
                outputJson: ran.outputJson,
                lastRunAt: ran.lastRunAt,
                durationMs: ran.durationMs,
            };
        }
        return cell;
    }

    exportTableToSheet(
        cellIdOrName: string,
        targetSheetId?: string,
        title?: string,
    ): {sheetId: string; rowCount: number; colCount: number} {
        const cell = this.resolveAndEvaluateCell(cellIdOrName);
        if (cell.outputKind === "error") {
            const errMsg = parseCellOutput(cell);
            throw new Error(`Cannot export cell "${cellIdOrName}" with error: ${String(errMsg)}`);
        }
        if (cell.outputKind !== "table") {
            throw new Error(`Cell "${cellIdOrName}" output kind is "${cell.outputKind}", expected "table".`);
        }

        const table = parseCellOutput(cell) as NotebookTableOutput | null;
        if (!table || !Array.isArray(table.columns) || !Array.isArray(table.rows)) {
            throw new Error(`Cell "${cellIdOrName}" does not contain valid table output.`);
        }

        const sheetTitle = (title && title.trim()) || `${cell.name || cell.id} (Export)`;
        let sheet: SheetUnit;

        if (targetSheetId && targetSheetId.trim()) {
            const cleanId = targetSheetId.trim();
            const existingMeta = this.workspace.getUnitMeta(cleanId);
            if (existingMeta) {
                const opened = this.workspace.openUnit(cleanId);
                if (!(opened instanceof SheetUnit)) {
                    throw new Error(`Target unit "${cleanId}" is not a sheet unit (kind: ${existingMeta.kind}).`);
                }
                sheet = opened;
                // Clear existing populated cells before writing fresh export
                const existingEntries = sheet.readRange({
                    row: 0,
                    column: 0,
                    rowCount: Math.min(sheet.rows, 2000),
                    columnCount: Math.min(sheet.columns, 100),
                    limit: 50_000,
                });
                for (const entry of existingEntries) {
                    sheet.setCell(entry.row, entry.column, {value: null, formula: ""});
                }
                if (title && title.trim()) {
                    this.workspace.renameUnit(sheet.id, sheetTitle);
                }
            } else {
                sheet = this.workspace.createUnit({id: cleanId, kind: "sheet", title: sheetTitle}) as SheetUnit;
            }
        } else {
            const rawSlug = (cell.name || cell.id)
                .toLowerCase()
                .replace(/[^a-z0-9]+/g, "-")
                .replace(/^-+|-+$/g, "") || "table";
            let candidateId = `sheet-nb-${rawSlug}`;
            let suffix = 2;
            while (this.workspace.getUnitMeta(candidateId)) {
                candidateId = `sheet-nb-${rawSlug}-${suffix++}`;
            }
            sheet = this.workspace.createUnit({id: candidateId, kind: "sheet", title: sheetTitle}) as SheetUnit;
        }

        // Write styled header row (row 0)
        for (let c = 0; c < table.columns.length; c++) {
            sheet.setCell(0, c, {
                value: table.columns[c],
                formula: "",
                bold: true,
                fill: "#f4f4f5",
                textColor: "#09090b",
            });
        }

        // Write typed data rows (rows 1..N)
        for (let r = 0; r < table.rows.length; r++) {
            const row = table.rows[r];
            for (let c = 0; c < table.columns.length; c++) {
                const val = row[table.columns[c]] ?? null;
                sheet.setCell(r + 1, c, {
                    value: val,
                    formula: "",
                    ...(typeof val === "number" ? {align: "right"} : {}),
                });
            }
        }

        return {
            sheetId: sheet.id,
            rowCount: table.rows.length,
            colCount: table.columns.length,
        };
    }

    insertChartToSlide(
        cellIdOrName: string,
        slideUnitId: string,
        slideIndex?: number,
    ): {slideUnitId: string; slideIndex: number; chartPoints: number} {
        const cell = this.resolveAndEvaluateCell(cellIdOrName);
        if (cell.outputKind === "error") {
            const errMsg = parseCellOutput(cell);
            throw new Error(`Cannot insert chart from cell "${cellIdOrName}" with error: ${String(errMsg)}`);
        }
        if (cell.outputKind !== "chart") {
            throw new Error(`Cell "${cellIdOrName}" output kind is "${cell.outputKind}", expected "chart".`);
        }

        const chart = parseCellOutput(cell) as NotebookChartOutput | null;
        if (!chart || !Array.isArray(chart.data)) {
            throw new Error(`Cell "${cellIdOrName}" does not contain valid chart output.`);
        }

        const meta = this.workspace.getUnitMeta(slideUnitId);
        if (!meta || meta.kind !== "slide") {
            throw new Error(`Slide unit not found: ${slideUnitId}`);
        }
        const slideUnit = this.workspace.openUnit(slideUnitId);
        if (!(slideUnit instanceof DocUnit)) {
            throw new Error(`Unit "${slideUnitId}" is not a slide document unit.`);
        }

        let deck = extractSlideDeck(slideUnit);
        if (deck.length === 0) {
            appendSlide(slideUnit, {
                title: chart.title || cell.name || "Notebook Chart",
                background: "#ffffff",
            });
            deck = extractSlideDeck(slideUnit);
        }

        const targetIdx = slideIndex !== undefined ? slideIndex : 0;
        const slide = deck[targetIdx];
        if (!slide) {
            throw new Error(`Slide index out of range: ${targetIdx} (deck has ${deck.length} slides)`);
        }

        addChart(slideUnit, slide.rootIndex, {
            kind: chart.kind,
            title: chart.title || cell.name || cell.id,
            data: chart.data.map(pt => ({label: pt.label, value: pt.value})),
            accentColor: "#18181b",
            sourceUnitId: this.unit.id,
            sourceRange: cell.name || cell.id,
            frame: {
                x: 160,
                y: 180,
                width: 560,
                height: 340,
                z: slide.objects.length + 6,
            },
        });

        return {
            slideUnitId: slideUnit.id,
            slideIndex: targetIdx,
            chartPoints: chart.data.length,
        };
    }
}

function formatScalarForBinding(val: unknown, formatOverride?: string): string {
    if (val === null || val === undefined) return "";
    if (typeof val === "number") {
        if (!Number.isFinite(val)) return String(val);
        if (formatOverride) {
            return formatCellValue(val, formatOverride);
        }
        return formatCellValue(val, "");
    }
    if (typeof val === "boolean") return val ? "TRUE" : "FALSE";
    return String(val);
}
