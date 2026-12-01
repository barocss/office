import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {SafeFormulaEvaluator, formatCellValue} from "@barocss/office-sheet";

export type NotebookCellType = "markdown" | "sql" | "js";
export type NotebookOutputKind = "none" | "scalar" | "table" | "chart" | "error";

export type NotebookScalarValue = string | number | boolean | null;
export type NotebookRow = Record<string, NotebookScalarValue>;

export interface NotebookTableOutput {
    columns: string[];
    rows: NotebookRow[];
}

export interface NotebookChartOutput {
    kind: "bar" | "line";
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

export interface NotebookSpec {
    title: string;
    description: string;
    cells: NotebookCell[];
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

function readSheetTable(sheet: SheetUnit): ExtractedWorkspaceTable {
    const rowCount = Math.max(0, Math.min(sheet.rows, 2000));
    const columnCount = Math.max(0, Math.min(sheet.columns, 100));
    if (rowCount === 0 || columnCount === 0) return {columns: [], rows: []};
    const entries = sheet.readRange({row: 0, column: 0, rowCount, columnCount, limit: 50_000});
    if (entries.length === 0) return {columns: [], rows: []};

    const evaluator = new SafeFormulaEvaluator(sheet);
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

function readDatabaseTable(docUnit: DocUnit): ExtractedWorkspaceTable {
    const children = docUnit.readModel().children ?? [];
    const colNodes = children.filter(c => c.type === "db-column");
    const recNodes = children.filter(c => c.type === "db-record");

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
    const map = new Map<string, ExtractedWorkspaceTable>();
    for (const meta of workspace.listUnits()) {
        if (meta.kind === "sheet") {
            const unit = workspace.openUnit(meta.id);
            if (unit instanceof SheetUnit) {
                map.set(meta.id, readSheetTable(unit));
            }
        } else if (meta.kind === "database") {
            const unit = workspace.openUnit(meta.id);
            if (unit instanceof DocUnit) {
                map.set(meta.id, readDatabaseTable(unit));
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
        if (ch === "," || ch === "(" || ch === ")" || ch === "*" || ch === ";") {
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
    agg?: SqlAggFn;
    column: string; // "*" for COUNT(*) or wildcard
    alias?: string;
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
    where?: SqlWhereExpr;
    groupBy: string[];
    orderBy: SqlOrderByItem[];
    limit?: number;
    offset: number;
}

const SQL_CLAUSE_KEYWORDS = new Set(["FROM", "WHERE", "GROUP", "ORDER", "LIMIT", "OFFSET", "HAVING"]);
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
            return tok.value;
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
        let tableAlias: string | undefined;
        if (this.isKeyword("AS")) {
            this.advance();
            tableAlias = this.parseIdent("table alias");
        } else if (
            this.peek().kind === "ident" &&
            !SQL_CLAUSE_KEYWORDS.has(this.peek().upper) &&
            this.peek().upper !== "AND" &&
            this.peek().upper !== "OR"
        ) {
            tableAlias = this.advance().value;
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

        return {distinct, selectItems, fromTable, tableAlias, where, groupBy, orderBy, limit, offset};
    }

    private parseSelectItem(): SqlSelectItem {
        const tok = this.peek();
        if (tok.kind === "punct" && tok.value === "*") {
            this.advance();
            return {wildcard: true, column: "*"};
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

    private parseWhereOr(): SqlWhereExpr {
        let left = this.parseWhereAnd();
        while (this.isKeyword("OR")) {
            this.advance();
            const right = this.parseWhereAnd();
            left = {kind: "or", left, right};
        }
        return left;
    }

    private parseWhereAnd(): SqlWhereExpr {
        let left = this.parseWhereAtom();
        while (this.isKeyword("AND")) {
            this.advance();
            const right = this.parseWhereAtom();
            left = {kind: "and", left, right};
        }
        return left;
    }

    private parseWhereAtom(): SqlWhereExpr {
        if (this.peek().kind === "punct" && this.peek().value === "(") {
            this.advance();
            const inner = this.parseWhereOr();
            this.expectPunct(")");
            return inner;
        }

        const column = this.parseIdent("WHERE column");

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
    columns: string[],
    tableAlias?: string,
    colIdToName?: Map<string, string>,
): boolean {
    if (expr.kind === "and") {
        return (
            evalWhereExpr(expr.left, row, columns, tableAlias, colIdToName) &&
            evalWhereExpr(expr.right, row, columns, tableAlias, colIdToName)
        );
    }
    if (expr.kind === "or") {
        return (
            evalWhereExpr(expr.left, row, columns, tableAlias, colIdToName) ||
            evalWhereExpr(expr.right, row, columns, tableAlias, colIdToName)
        );
    }
    const colName = resolveColumnName(expr.column, columns, tableAlias, colIdToName);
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
    columns: string[],
    tableAlias?: string,
    colIdToName?: Map<string, string>,
): NotebookScalarValue {
    if (agg === "COUNT") {
        if (colRef === "*") return groupRows.length;
        const resolved = resolveColumnName(colRef, columns, tableAlias, colIdToName);
        return groupRows.filter(r => r[resolved] !== null && r[resolved] !== undefined && r[resolved] !== "").length;
    }

    const resolved = resolveColumnName(colRef, columns, tableAlias, colIdToName);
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

    const table = workspaceTables.get(parsed.fromTable);
    if (!table) {
        const available = [...workspaceTables.keys()];
        throw new Error(
            `Table not found: "${parsed.fromTable}". Available tables: ${available.length ? available.join(", ") : "(none)"}`,
        );
    }

    const {columns, rows, colIdToName} = table;

    // 1. WHERE filter
    const filtered = parsed.where
        ? rows.filter(row => evalWhereExpr(parsed.where!, row, columns, parsed.tableAlias, colIdToName))
        : rows;

    const hasAggregate = parsed.selectItems.some(item => item.agg !== undefined);
    const hasGroupBy = parsed.groupBy.length > 0;

    // Resolve output column names for SELECT items
    interface ResolvedSelect {
        outputName: string;
        item: SqlSelectItem;
        resolvedCol?: string;
    }

    const resolvedSelects: ResolvedSelect[] = [];
    for (const item of parsed.selectItems) {
        if (item.wildcard) {
            for (const c of columns) {
                resolvedSelects.push({outputName: c, item: {column: c}, resolvedCol: c});
            }
        } else if (item.agg) {
            const colLabel = item.column === "*" ? "*" : resolveColumnName(item.column, columns, parsed.tableAlias, colIdToName);
            const outputName = item.alias || `${item.agg}(${colLabel})`;
            resolvedSelects.push({outputName, item, resolvedCol: colLabel});
        } else {
            const resolvedCol = resolveColumnName(item.column, columns, parsed.tableAlias, colIdToName);
            const outputName = item.alias || resolvedCol;
            resolvedSelects.push({outputName, item, resolvedCol});
        }
    }

    // 2. Projection / Grouping / Aggregation
    interface ProjectedEntry {
        outRow: NotebookRow;
        sourceRow: NotebookRow;
    }

    let projected: ProjectedEntry[] = [];

    if (hasGroupBy) {
        const groupCols = parsed.groupBy.map(c => resolveColumnName(c, columns, parsed.tableAlias, colIdToName));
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
                    outRow[sel.outputName] = computeAggregate(
                        sel.item.agg,
                        sel.item.column,
                        groupRows,
                        columns,
                        parsed.tableAlias,
                        colIdToName,
                    );
                } else {
                    outRow[sel.outputName] = groupRows[0][sel.resolvedCol!] ?? null;
                }
            }
            projected.push({outRow, sourceRow: groupRows[0]});
        }
    } else if (hasAggregate) {
        const outRow: NotebookRow = {};
        for (const sel of resolvedSelects) {
            if (sel.item.agg) {
                outRow[sel.outputName] = computeAggregate(
                    sel.item.agg,
                    sel.item.column,
                    filtered,
                    columns,
                    parsed.tableAlias,
                    colIdToName,
                );
            } else {
                outRow[sel.outputName] = filtered.length > 0 ? (filtered[0][sel.resolvedCol!] ?? null) : null;
            }
        }
        projected.push({outRow, sourceRow: filtered[0] ?? {}});
    } else {
        projected = filtered.map(row => {
            const outRow: NotebookRow = {};
            for (const sel of resolvedSelects) {
                outRow[sel.outputName] = row[sel.resolvedCol!] ?? null;
            }
            return {outRow, sourceRow: row};
        });
    }

    const outColumns = resolvedSelects.map(s => s.outputName);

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
            // Fallback to source table column
            const srcCol = resolveColumnName(o.column, columns, parsed.tableAlias, colIdToName);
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

function isChartCandidate(val: unknown): val is {kind: "bar" | "line"; title?: string; data: Array<{label?: unknown; value?: unknown}>} {
    if (!val || typeof val !== "object" || Array.isArray(val)) return false;
    const obj = val as Record<string, unknown>;
    return (obj.kind === "bar" || obj.kind === "line") && Array.isArray(obj.data);
}

function normalizeChartOutput(raw: {kind: "bar" | "line"; title?: unknown; data: Array<{label?: unknown; value?: unknown}>}): NotebookChartOutput {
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
): {outputKind: NotebookOutputKind; output: unknown} {
    const tables = buildReadOnlyTablesProxy(workspaceTables);
    const cells = deepFreezeSnapshot(structuredClone(priorCells));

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

    const round = (value: number, decimals = 0): number => {
        const n = Number(value);
        if (!Number.isFinite(n)) return 0;
        const factor = 10 ** Math.max(0, Math.min(10, Math.trunc(decimals)));
        return Math.round(n * factor) / factor;
    };

    const fn = new Function("tables", "cells", "sum", "avg", "round", '"use strict";\n' + source);
    const result = fn(tables, cells, sum, avg, round);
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
        const cellNodes = children.filter(c => c.type === "nb-cell");

        if (this.isMaterialized() && headerNode) {
            const a = (headerNode.attrs ?? {}) as Record<string, unknown>;
            const title = typeof a.title === "string" && a.title ? a.title : meta?.title ?? "새 데이터 노트북";
            const description = typeof a.description === "string" ? a.description : "";
            return {
                title,
                description,
                cells: cellNodes.map((n, idx) => parseCellNode(n, idx)),
            };
        }

        return defaultNotebookSpec(meta?.title);
    }

    setHeader(patch: {title?: string; description?: string}): NotebookSpec {
        const current = this.getSpec();
        const next: NotebookSpec = {
            title: patch.title !== undefined ? patch.title : current.title,
            description: patch.description !== undefined ? patch.description : current.description,
            cells: current.cells,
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
                if (cell.type === "sql") {
                    const res = executeSqlQuery(cell.source, workspaceTables);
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
                    const res = executeJsCell(cell.source, workspaceTables, priorCells);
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
        let cell = spec.cells.find(c => c.name === needle || c.id === needle);
        if (!cell) {
            const lower = needle.toLowerCase();
            cell = spec.cells.find(c => c.name.toLowerCase() === lower || c.id.toLowerCase() === lower);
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

        // Auto-evaluate if the executable cell has not been run yet
        if (cell.outputKind === "none" && !cell.outputJson) {
            const ran = this.runCell(cell.id);
            cell = {
                ...cell,
                outputKind: ran.outputKind,
                outputJson: ran.outputJson,
                lastRunAt: ran.lastRunAt,
                durationMs: ran.durationMs,
            };
        }

        if (cell.outputKind === "error") {
            const parsedErr = parseCellOutput(cell);
            const msg = typeof parsedErr === "string" ? parsedErr : "Notebook cell error";
            return {value: "#ERROR!", error: msg};
        }

        if (cell.outputKind === "scalar") {
            const parsed = parseCellOutput(cell);
            return {value: formatScalarForBinding(parsed, formatOverride)};
        }

        if (cell.outputKind === "table") {
            const parsed = parseCellOutput(cell) as NotebookTableOutput | null;
            if (!parsed || !Array.isArray(parsed.rows)) return {value: "0 rows"};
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
