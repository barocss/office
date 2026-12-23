import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit, Workspace} from "@barocss/office-core";

export type DatabaseColumnType =
    | "text"
    | "number"
    | "select"
    | "multi_select"
    | "date"
    | "checkbox"
    | "person"
    | "url"
    | "rating"
    | "relation"
    | "rollup";

export type DatabaseRollupAgg = "count" | "sum" | "avg";

export type DatabaseViewType = "table" | "kanban" | "timeline" | "calendar" | "gallery";

export interface DatabaseColumn {
    id: string;
    name: string;
    type: DatabaseColumnType;
    options?: string[];
    width?: number;
    required?: boolean;
    relationUnitId?: string;
    rollupRelationColId?: string;
    rollupTargetColId?: string;
    rollupAgg?: DatabaseRollupAgg;
}

export interface DatabaseColumnSummary {
    colId: string;
    type: DatabaseColumnType;
    count: number;
    nonEmpty: number;
    sum: number | null;
    avg: number | null;
    checkedPct: number | null;
    donePct: number | null;
}

export interface DatabaseWhereClause {
    colId: string;
    op: "equals" | "contains" | "gt" | "lt";
    value: string | number | boolean;
}

export interface DatabaseSortSpec {
    colId: string;
    dir: "asc" | "desc";
}

export interface DatabaseView {
    id: string;
    name: string;
    type: DatabaseViewType;
    groupByColId?: string;
    dateColId?: string;
    endDateColId?: string;
    filters?: DatabaseWhereClause[];
    sorts?: DatabaseSortSpec[];
}

export interface DatabaseRecord {
    id: string;
    values: Record<string, unknown>;
    createdAt: string;
    updatedAt: string;
    updatedBy: string;
}

export interface DatabaseSpec {
    title: string;
    description: string;
    icon: string;
    columns: DatabaseColumn[];
    views: DatabaseView[];
    records: DatabaseRecord[];
}

export interface DatabaseQueryOptions {
    search?: string;
    where?: Array<{
        colId: string;
        op: "equals" | "contains" | "gt" | "lt";
        value: string | number | boolean;
    }>;
    sortBy?: {
        colId: string;
        dir: "asc" | "desc";
    };
    limit?: number;
}

const VALID_COLUMN_TYPES = new Set<DatabaseColumnType>([
    "text",
    "number",
    "select",
    "multi_select",
    "date",
    "checkbox",
    "person",
    "url",
    "rating",
    "relation",
    "rollup",
]);

const SCHEMA_COLUMN_TYPES = new Set<string>([
    "text",
    "number",
    "select",
    "multi_select",
    "date",
    "checkbox",
    "person",
    "url",
    "rating",
]);

const VALID_ROLLUP_AGGS = new Set<DatabaseRollupAgg>(["count", "sum", "avg"]);

function normalizeRollupAgg(raw: unknown): DatabaseRollupAgg {
    if (typeof raw === "string" && VALID_ROLLUP_AGGS.has(raw as DatabaseRollupAgg)) {
        return raw as DatabaseRollupAgg;
    }
    return "count";
}

const VALID_VIEW_TYPES = new Set<DatabaseViewType>(["table", "kanban", "timeline", "calendar", "gallery"]);

const DEFAULT_DESCRIPTION = "타입이 지정된 레코드를 Table · Kanban · Timeline · Calendar 뷰로 관리합니다.";

function clampWidth(width: number | undefined): number {
    if (typeof width !== "number" || !Number.isFinite(width)) return 160;
    return Math.max(60, Math.min(600, Math.round(width)));
}

function normalizeColumnType(raw: unknown): DatabaseColumnType {
    if (typeof raw === "string" && VALID_COLUMN_TYPES.has(raw as DatabaseColumnType)) {
        return raw as DatabaseColumnType;
    }
    return "text";
}

function normalizeViewType(raw: unknown): DatabaseViewType {
    if (typeof raw === "string" && VALID_VIEW_TYPES.has(raw as DatabaseViewType)) {
        return raw as DatabaseViewType;
    }
    return "table";
}

function safeParseJson<T>(raw: unknown, fallback: T): T {
    if (typeof raw !== "string" || !raw.trim()) return fallback;
    try {
        return JSON.parse(raw) as T;
    } catch {
        return fallback;
    }
}

function defaultColumns(): DatabaseColumn[] {
    return [
        {id: "c-title", name: "제목", type: "text", width: 240, required: true},
        {
            id: "c-status",
            name: "상태",
            type: "select",
            options: ["대기", "진행 중", "검토", "완료"],
            width: 130,
            required: false,
        },
        {id: "c-owner", name: "담당자", type: "person", width: 130, required: false},
        {id: "c-start", name: "시작일", type: "date", width: 135, required: false},
        {id: "c-due", name: "마감일", type: "date", width: 135, required: false},
        {id: "c-priority", name: "우선순위", type: "rating", width: 130, required: false},
        {id: "c-budget", name: "예산", type: "number", width: 130, required: false},
    ];
}

function defaultViews(columns: DatabaseColumn[]): DatabaseView[] {
    const firstSelect = columns.find(c => c.type === "select")?.id ?? "c-status";
    const dateCols = columns.filter(c => c.type === "date");
    const startCol = dateCols[0]?.id ?? "c-start";
    const endCol = dateCols[1]?.id ?? dateCols[0]?.id ?? "c-due";
    return [
        {id: "v-table", name: "전체 표", type: "table"},
        {id: "v-kanban", name: "칸반 보드", type: "kanban", groupByColId: firstSelect},
        {id: "v-timeline", name: "타임라인", type: "timeline", dateColId: startCol, endDateColId: endCol},
        {id: "v-calendar", name: "캘린더", type: "calendar", dateColId: endCol, endDateColId: startCol},
    ];
}

function defaultDatabaseSpec(title?: string, description?: string, icon?: string): DatabaseSpec {
    const columns = defaultColumns();
    return {
        title: title?.trim() || "제품 로드맵 & CRM",
        description: description !== undefined ? description : DEFAULT_DESCRIPTION,
        icon: icon?.trim() || "database",
        columns,
        views: defaultViews(columns),
        records: [],
    };
}

function headerToNode(title: string, description: string, icon: string): NodeJSON {
    return {
        type: "db-header",
        attrs: {
            title,
            description,
            icon: icon || "database",
        },
        runs: [{text: title, marks: {}}],
    };
}

function columnToNode(col: DatabaseColumn): NodeJSON {
    const type = normalizeColumnType(col.type);
    const schemaColType = SCHEMA_COLUMN_TYPES.has(type) ? type : "text";

    let optionsJson: string;
    if (type === "relation") {
        optionsJson = JSON.stringify({
            __colType: "relation",
            relationUnitId: col.relationUnitId ?? "",
        });
    } else if (type === "rollup") {
        optionsJson = JSON.stringify({
            __colType: "rollup",
            rollupRelationColId: col.rollupRelationColId ?? "",
            rollupTargetColId: col.rollupTargetColId ?? "",
            rollupAgg: normalizeRollupAgg(col.rollupAgg),
        });
    } else {
        const options =
            type === "select" || type === "multi_select"
                ? col.options && col.options.length > 0
                    ? col.options
                    : ["옵션 1", "옵션 2"]
                : col.options ?? [];
        optionsJson = JSON.stringify(options);
    }

    return {
        type: "db-column",
        attrs: {
            colId: col.id,
            name: col.name,
            colType: schemaColType,
            optionsJson,
            width: clampWidth(col.width),
            required: Boolean(col.required),
        },
    };
}

function viewToNode(view: DatabaseView): NodeJSON {
    return {
        type: "db-view",
        attrs: {
            viewId: view.id,
            name: view.name,
            viewType: normalizeViewType(view.type),
            groupByColId: view.groupByColId ?? "",
            dateColId: view.dateColId ?? "",
            endDateColId: view.endDateColId ?? "",
            filterJson: JSON.stringify(view.filters ?? []),
            sortJson: JSON.stringify(view.sorts ?? []),
        },
    };
}

function recordToNode(record: DatabaseRecord): NodeJSON {
    return {
        type: "db-record",
        attrs: {
            recordId: record.id,
            valuesJson: JSON.stringify(record.values ?? {}),
            createdAt: record.createdAt,
            updatedAt: record.updatedAt,
            updatedBy: record.updatedBy,
        },
    };
}

function parseColumnNode(node: NodeJSON, idx: number): DatabaseColumn {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    const rawParsed = safeParseJson<unknown>(a.optionsJson, []);
    const baseId = typeof a.colId === "string" && a.colId ? a.colId : `col-${idx + 1}`;
    const baseName = typeof a.name === "string" && a.name ? a.name : `컬럼 ${idx + 1}`;
    const width = clampWidth(typeof a.width === "number" ? a.width : Number(a.width));
    const required = a.required === true;

    if (rawParsed && typeof rawParsed === "object" && !Array.isArray(rawParsed)) {
        const cfg = rawParsed as Record<string, unknown>;
        const extType = cfg.__colType ?? cfg.colType ?? a.colType;
        if (extType === "relation") {
            const relationUnitId = typeof cfg.relationUnitId === "string" && cfg.relationUnitId.trim() ? cfg.relationUnitId.trim() : undefined;
            return {
                id: baseId,
                name: baseName,
                type: "relation",
                ...(relationUnitId ? {relationUnitId} : {}),
                width,
                required,
            };
        }
        if (extType === "rollup") {
            const rollupRelationColId =
                typeof cfg.rollupRelationColId === "string" && cfg.rollupRelationColId.trim()
                    ? cfg.rollupRelationColId.trim()
                    : undefined;
            const rollupTargetColId =
                typeof cfg.rollupTargetColId === "string" && cfg.rollupTargetColId.trim()
                    ? cfg.rollupTargetColId.trim()
                    : undefined;
            return {
                id: baseId,
                name: baseName,
                type: "rollup",
                ...(rollupRelationColId ? {rollupRelationColId} : {}),
                ...(rollupTargetColId ? {rollupTargetColId} : {}),
                rollupAgg: normalizeRollupAgg(cfg.rollupAgg),
                width,
                required,
            };
        }
    }

    const type = normalizeColumnType(a.colType);
    const parsedOptions = Array.isArray(rawParsed) ? rawParsed : [];
    const options =
        parsedOptions.length > 0
            ? parsedOptions.map(String)
            : type === "select" || type === "multi_select"
              ? ["옵션 1", "옵션 2"]
              : undefined;
    return {
        id: baseId,
        name: baseName,
        type,
        ...(options ? {options} : {}),
        width,
        required,
    };
}

function parseViewNode(node: NodeJSON, idx: number): DatabaseView {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    const filters = safeParseJson<DatabaseWhereClause[]>(a.filterJson, []);
    const sorts = safeParseJson<DatabaseSortSpec[]>(a.sortJson, []);
    return {
        id: typeof a.viewId === "string" && a.viewId ? a.viewId : `view-${idx + 1}`,
        name: typeof a.name === "string" && a.name ? a.name : `뷰 ${idx + 1}`,
        type: normalizeViewType(a.viewType),
        ...(typeof a.groupByColId === "string" && a.groupByColId ? {groupByColId: a.groupByColId} : {}),
        ...(typeof a.dateColId === "string" && a.dateColId ? {dateColId: a.dateColId} : {}),
        ...(typeof a.endDateColId === "string" && a.endDateColId ? {endDateColId: a.endDateColId} : {}),
        ...(Array.isArray(filters) && filters.length > 0 ? {filters} : {}),
        ...(Array.isArray(sorts) && sorts.length > 0 ? {sorts} : {}),
    };
}

function parseRecordNode(node: NodeJSON, idx: number): DatabaseRecord {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    const values = safeParseJson<Record<string, unknown>>(a.valuesJson, {});
    return {
        id: typeof a.recordId === "string" && a.recordId ? a.recordId : `rec-${idx + 1}`,
        values: values && typeof values === "object" && !Array.isArray(values) ? values : {},
        createdAt: typeof a.createdAt === "string" ? a.createdAt : "",
        updatedAt: typeof a.updatedAt === "string" ? a.updatedAt : "",
        updatedBy: typeof a.updatedBy === "string" ? a.updatedBy : "",
    };
}

function coerceValueForColumn(col: DatabaseColumn | undefined, raw: unknown): unknown {
    if (raw === undefined || raw === null) return raw === undefined ? null : null;
    if (!col) return raw;
    if (col.type === "number") {
        if (raw === "") return null;
        if (typeof raw === "number") return Number.isFinite(raw) ? raw : null;
        if (typeof raw === "string") {
            const parsed = parseCsvNumber(raw);
            if (parsed !== null) return parsed;
        }
        const n = Number(raw);
        return Number.isFinite(n) ? n : raw;
    }
    if (col.type === "rating") {
        if (raw === "") return 0;
        const n = Number(raw);
        if (Number.isFinite(n)) return Math.max(0, Math.min(5, Math.round(n)));
        return 0;
    }
    if (col.type === "checkbox") {
        if (typeof raw === "boolean") return raw;
        if (typeof raw === "string") {
            const low = raw.trim().toLowerCase();
            return low === "true" || low === "yes" || low === "1";
        }
        return Boolean(raw);
    }
    if (col.type === "multi_select") {
        if (Array.isArray(raw)) return raw.map(v => String(v).trim()).filter(Boolean);
        if (typeof raw === "string") {
            return raw
                .split(",")
                .map(s => s.trim())
                .filter(Boolean);
        }
        return [String(raw)];
    }
    if (col.type === "relation") {
        if (Array.isArray(raw)) return raw.map(v => String(v).trim()).filter(Boolean);
        if (typeof raw === "string") return raw.trim();
        return String(raw);
    }
    return raw;
}

function coerceRecordValues(columns: DatabaseColumn[], values: Record<string, unknown>): Record<string, unknown> {
    const colById = new Map(columns.map(c => [c.id, c]));
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(values)) {
        if (v === undefined) continue;
        out[k] = coerceValueForColumn(colById.get(k), v);
    }
    return out;
}

function resolveColId(columns: DatabaseColumn[], colIdOrName: string): string {
    if (columns.some(c => c.id === colIdOrName)) return colIdOrName;
    const byName = columns.find(c => c.name === colIdOrName);
    return byName ? byName.id : colIdOrName;
}

const CSV_BOOL_VALUES = new Set(["true", "false", "yes", "no", "1", "0"]);

function parseCsvNumber(raw: string): number | null {
    const trimmed = raw.trim();
    if (!trimmed) return null;
    // Allow optional sign and optional currency symbol before/after sign, plus thousand commas
    const cleaned = trimmed
        .replace(/^([+-]?)\s*[$₩€£¥]\s*/, "$1")
        .replace(/^[$₩€£¥]\s*([+-]?)\s*/, "$1")
        .replace(/,/g, "")
        .trim();
    if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(cleaned)) return null;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : null;
}

function isIsoDateString(raw: string): boolean {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(raw.trim());
    if (!m) return false;
    const month = Number(m[2]);
    const day = Number(m[3]);
    return month >= 1 && month <= 12 && day >= 1 && day <= 31;
}

function parseCsvRows(csvText: string): string[][] {
    const text = csvText.replace(/^\uFEFF/, "");
    if (!text.trim()) return [];

    const rows: string[][] = [];
    let row: string[] = [];
    let field = "";
    let inQuotes = false;

    for (let i = 0; i < text.length; i++) {
        const ch = text[i];
        if (inQuotes) {
            if (ch === '"') {
                if (i + 1 < text.length && text[i + 1] === '"') {
                    field += '"';
                    i += 1;
                } else {
                    inQuotes = false;
                }
            } else {
                field += ch;
            }
        } else {
            if (ch === '"' && field.length === 0) {
                inQuotes = true;
            } else if (ch === ",") {
                row.push(field);
                field = "";
            } else if (ch === "\r" || ch === "\n") {
                if (ch === "\r" && i + 1 < text.length && text[i + 1] === "\n") {
                    i += 1;
                }
                row.push(field);
                field = "";
                if (row.some(cell => cell.trim() !== "")) {
                    rows.push(row);
                }
                row = [];
            } else {
                field += ch;
            }
        }
    }

    if (field.length > 0 || row.length > 0) {
        row.push(field);
        if (row.some(cell => cell.trim() !== "")) {
            rows.push(row);
        }
    }

    return rows;
}

function inferCsvColumnDef(
    rawValues: string[],
    rowCount: number,
): {type: DatabaseColumnType; options?: string[]} {
    const nonEmpty = rawValues.map(v => v.trim()).filter(v => v.length > 0);
    if (nonEmpty.length === 0) {
        return {type: "text"};
    }

    if (nonEmpty.every(v => isIsoDateString(v))) {
        return {type: "date"};
    }

    if (nonEmpty.every(v => CSV_BOOL_VALUES.has(v.toLowerCase()))) {
        return {type: "checkbox"};
    }

    if (nonEmpty.every(v => parseCsvNumber(v) !== null)) {
        return {type: "number"};
    }

    const distinct: string[] = [];
    const seen = new Set<string>();
    for (const v of nonEmpty) {
        if (!seen.has(v)) {
            seen.add(v);
            distinct.push(v);
        }
    }
    if (rowCount >= 3 && distinct.length <= 6) {
        return {type: "select", options: distinct};
    }

    return {type: "text"};
}

function currentMonthPrefix(): string {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, "0");
    return `${y}-${m}`;
}

/**
 * High-level semantic Facade for BaroCSS Office Relational Database (Bases v2, v1.5.0).
 * Reads and writes native `OFFICE_DATABASE_SCHEMA` CRDT nodes (`db-header`, `db-column`,
 * `db-view`, `db-record`) directly on a `DocUnit` so concurrent human/agent edits on
 * different columns or records never conflict on positional indexes.
 */
export class DatabaseFacade {
    readonly workspace: Workspace;
    readonly unit: DocUnit;

    constructor(workspace: Workspace, unit: DocUnit) {
        this.workspace = workspace;
        this.unit = unit;
    }

    get id(): string {
        return this.unit.id;
    }

    get isNativeDatabaseSchema(): boolean {
        return this.unit.kind === "database";
    }

    ensureInitialized(): void {
        const children = this.unit.readModel().children ?? [];
        const hasColumns = children.some(c => c.type === "db-column");
        if (hasColumns) return;

        const meta = this.workspace.getUnitMeta(this.unit.id);
        const existingHeader = children.find(c => c.type === "db-header");
        const ha = (existingHeader?.attrs ?? {}) as Record<string, unknown>;
        const existingTitle =
            typeof ha.title === "string" && ha.title.trim() && ha.title !== "새 데이터베이스"
                ? ha.title
                : meta?.title;
        const existingDesc = typeof ha.description === "string" ? ha.description : undefined;
        const existingIcon = typeof ha.icon === "string" && ha.icon ? ha.icon : undefined;

        const defaults = defaultDatabaseSpec(existingTitle, existingDesc, existingIcon);
        const existingRecordNodes = children.filter(c => c.type === "db-record");

        const nodes: NodeJSON[] = [
            headerToNode(defaults.title, defaults.description, defaults.icon),
            ...defaults.columns.map(columnToNode),
            ...defaults.views.map(viewToNode),
            ...existingRecordNodes,
        ];

        // CRDT invariant: insert before delete so the root container is never empty.
        const ops: Array<{op: "insert"; at: [number]; content: NodeJSON[]} | {op: "delete"; at: [number]; count: number}> = [
            {op: "insert", at: [0], content: nodes},
        ];
        if (children.length > 0) {
            ops.push({op: "delete", at: [nodes.length], count: children.length});
        }
        this.unit.client.edit(ops as never);
    }

    getSpec(): DatabaseSpec {
        const meta = this.workspace.getUnitMeta(this.unit.id);
        const children = this.unit.readModel().children ?? [];
        const headerNode = children.find(c => c.type === "db-header");
        const columnNodes = children.filter(c => c.type === "db-column");
        const viewNodes = children.filter(c => c.type === "db-view");
        const recordNodes = children.filter(c => c.type === "db-record");

        const ha = (headerNode?.attrs ?? {}) as Record<string, unknown>;
        const headerTitle =
            typeof ha.title === "string" && ha.title.trim() && ha.title !== "새 데이터베이스"
                ? ha.title
                : meta?.title || (typeof ha.title === "string" && ha.title.trim() ? ha.title : "제품 로드맵 & CRM");
        const headerDescription = typeof ha.description === "string" ? ha.description : DEFAULT_DESCRIPTION;
        const headerIcon = typeof ha.icon === "string" && ha.icon ? ha.icon : "database";

        const records = recordNodes.map((n, idx) => parseRecordNode(n, idx));

        if (columnNodes.length === 0) {
            const defaults = defaultDatabaseSpec(headerTitle, headerDescription, headerIcon);
            return {
                ...defaults,
                records,
            };
        }

        const columns = columnNodes.map((n, idx) => parseColumnNode(n, idx));
        const views = viewNodes.length > 0 ? viewNodes.map((n, idx) => parseViewNode(n, idx)) : defaultViews(columns);

        return {
            title: headerTitle,
            description: headerDescription,
            icon: headerIcon,
            columns,
            views,
            records,
        };
    }

    setHeader(patch: {title?: string; description?: string; icon?: string}): DatabaseSpec {
        this.ensureInitialized();
        const current = this.getSpec();
        const nextTitle = patch.title !== undefined ? patch.title : current.title;
        const nextDescription = patch.description !== undefined ? patch.description : current.description;
        const nextIcon = patch.icon !== undefined ? patch.icon : current.icon;

        const children = this.unit.readModel().children ?? [];
        const headerIdx = children.findIndex(c => c.type === "db-header");
        if (headerIdx >= 0) {
            this.unit.client.edit([
                {
                    op: "update",
                    at: [headerIdx],
                    attrs: {
                        title: nextTitle,
                        description: nextDescription,
                        icon: nextIcon || "database",
                    },
                },
            ] as never);
        } else {
            this.unit.client.edit([
                {
                    op: "insert",
                    at: [0],
                    content: [headerToNode(nextTitle, nextDescription, nextIcon || "database")],
                },
            ] as never);
        }

        if (patch.title !== undefined && patch.title.trim() && this.workspace.getUnitMeta(this.unit.id)) {
            this.workspace.renameUnit(this.unit.id, patch.title);
        }
        return this.getSpec();
    }

    addColumn(col: Omit<DatabaseColumn, "id"> & {id?: string}): DatabaseColumn {
        this.ensureInitialized();
        const type = normalizeColumnType(col.type);
        const created: DatabaseColumn = {
            id: col.id?.trim() || `col-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
            name: col.name.trim() || "새 컬럼",
            type,
            ...(type === "select" || type === "multi_select"
                ? {options: col.options && col.options.length > 0 ? [...col.options] : ["옵션 1", "옵션 2"]}
                : type === "relation"
                  ? {
                        ...(col.relationUnitId?.trim() ? {relationUnitId: col.relationUnitId.trim()} : {}),
                    }
                  : type === "rollup"
                    ? {
                          ...(col.rollupRelationColId?.trim()
                              ? {rollupRelationColId: col.rollupRelationColId.trim()}
                              : {}),
                          ...(col.rollupTargetColId?.trim() ? {rollupTargetColId: col.rollupTargetColId.trim()} : {}),
                          rollupAgg: normalizeRollupAgg(col.rollupAgg),
                      }
                    : col.options
                      ? {options: [...col.options]}
                      : {}),
            width: clampWidth(col.width),
            required: Boolean(col.required),
        };

        const children = this.unit.readModel().children ?? [];
        let insertAt = children.length;
        let lastColIdx = -1;
        for (let i = 0; i < children.length; i++) {
            if (children[i].type === "db-column") lastColIdx = i;
        }
        if (lastColIdx >= 0) {
            insertAt = lastColIdx + 1;
        } else {
            const headerIdx = children.findIndex(c => c.type === "db-header");
            if (headerIdx >= 0) insertAt = headerIdx + 1;
        }

        this.unit.client.edit([{op: "insert", at: [insertAt], content: [columnToNode(created)]}] as never);
        return created;
    }

    updateColumn(colId: string, patch: Partial<Omit<DatabaseColumn, "id">>): DatabaseSpec {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "db-column" && c.attrs?.colId === colId);
        if (idx < 0) return this.getSpec();

        const existing = parseColumnNode(children[idx], idx);
        const nextType = patch.type !== undefined ? normalizeColumnType(patch.type) : existing.type;
        const merged: DatabaseColumn = {
            ...existing,
            ...patch,
            id: colId,
            type: nextType,
            width: clampWidth(patch.width !== undefined ? patch.width : existing.width),
            required: patch.required !== undefined ? Boolean(patch.required) : existing.required,
            ...(nextType === "rollup"
                ? {rollupAgg: normalizeRollupAgg(patch.rollupAgg !== undefined ? patch.rollupAgg : existing.rollupAgg)}
                : {}),
        };
        const attrs = columnToNode(merged).attrs ?? {};
        this.unit.client.edit([{op: "update", at: [idx], attrs}] as never);
        return this.getSpec();
    }

    removeColumn(colId: string): DatabaseSpec {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "db-column" && c.attrs?.colId === colId);
        const colCount = children.filter(c => c.type === "db-column").length;
        if (idx < 0 || colCount <= 1) return this.getSpec();

        const ops: Array<
            | {op: "update"; at: [number]; attrs: Record<string, unknown>}
            | {op: "delete"; at: [number]; count: number}
        > = [];

        for (let i = 0; i < children.length; i++) {
            if (i === idx) continue;
            const node = children[i];
            if (node.type === "db-column") {
                const parsedCol = parseColumnNode(node, i);
                if (parsedCol.type === "rollup" && parsedCol.rollupRelationColId === colId) {
                    const cleanedCol: DatabaseColumn = {...parsedCol};
                    delete cleanedCol.rollupRelationColId;
                    delete cleanedCol.rollupTargetColId;
                    ops.push({op: "update", at: [i], attrs: columnToNode(cleanedCol).attrs ?? {}});
                }
            } else if (node.type === "db-view") {
                const parsedView = parseViewNode(node, i);
                let dirty = false;
                const nextView: DatabaseView = {...parsedView};
                if (nextView.groupByColId === colId) {
                    delete nextView.groupByColId;
                    dirty = true;
                }
                if (nextView.dateColId === colId) {
                    delete nextView.dateColId;
                    dirty = true;
                }
                if (nextView.endDateColId === colId) {
                    delete nextView.endDateColId;
                    dirty = true;
                }
                if (nextView.filters?.some(f => f.colId === colId)) {
                    const kept = nextView.filters.filter(f => f.colId !== colId);
                    if (kept.length > 0) nextView.filters = kept;
                    else delete nextView.filters;
                    dirty = true;
                }
                if (nextView.sorts?.some(s => s.colId === colId)) {
                    const kept = nextView.sorts.filter(s => s.colId !== colId);
                    if (kept.length > 0) nextView.sorts = kept;
                    else delete nextView.sorts;
                    dirty = true;
                }
                if (dirty) {
                    ops.push({op: "update", at: [i], attrs: viewToNode(nextView).attrs ?? {}});
                }
            }
        }

        ops.push({op: "delete", at: [idx], count: 1});
        this.unit.client.edit(ops as never);
        return this.getSpec();
    }

    addView(view: Omit<DatabaseView, "id"> & {id?: string}): DatabaseView {
        this.ensureInitialized();
        const created: DatabaseView = {
            id: view.id?.trim() || `view-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
            name: view.name.trim() || "새 뷰",
            type: normalizeViewType(view.type),
            ...(view.groupByColId ? {groupByColId: view.groupByColId} : {}),
            ...(view.dateColId ? {dateColId: view.dateColId} : {}),
            ...(view.endDateColId ? {endDateColId: view.endDateColId} : {}),
            ...(view.filters && view.filters.length > 0 ? {filters: view.filters.map(f => ({...f}))} : {}),
            ...(view.sorts && view.sorts.length > 0 ? {sorts: view.sorts.map(s => ({...s}))} : {}),
        };

        const children = this.unit.readModel().children ?? [];
        let insertAt = children.length;
        let lastViewIdx = -1;
        let lastColIdx = -1;
        for (let i = 0; i < children.length; i++) {
            if (children[i].type === "db-view") lastViewIdx = i;
            if (children[i].type === "db-column") lastColIdx = i;
        }
        if (lastViewIdx >= 0) {
            insertAt = lastViewIdx + 1;
        } else if (lastColIdx >= 0) {
            insertAt = lastColIdx + 1;
        } else {
            const headerIdx = children.findIndex(c => c.type === "db-header");
            if (headerIdx >= 0) insertAt = headerIdx + 1;
        }

        this.unit.client.edit([{op: "insert", at: [insertAt], content: [viewToNode(created)]}] as never);
        return created;
    }

    updateView(viewId: string, patch: Partial<Omit<DatabaseView, "id">>): DatabaseSpec {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "db-view" && c.attrs?.viewId === viewId);
        if (idx < 0) return this.getSpec();

        const existing = parseViewNode(children[idx], idx);
        const merged: DatabaseView = {
            ...existing,
            ...patch,
            id: viewId,
            name: patch.name !== undefined ? patch.name.trim() || existing.name : existing.name,
            type: patch.type !== undefined ? normalizeViewType(patch.type) : existing.type,
        };
        const attrs = viewToNode(merged).attrs ?? {};
        this.unit.client.edit([{op: "update", at: [idx], attrs}] as never);
        return this.getSpec();
    }

    deleteView(viewId: string): DatabaseSpec {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "db-view" && c.attrs?.viewId === viewId);
        if (idx < 0) return this.getSpec();
        if (children.length > 1) {
            this.unit.client.edit([{op: "delete", at: [idx], count: 1}] as never);
        }
        return this.getSpec();
    }

    resolveRelationTargets(col: DatabaseColumn): Array<{id: string; label: string}> {
        if (col.type !== "relation" || !col.relationUnitId) return [];
        const meta = this.workspace.getUnitMeta(col.relationUnitId);
        if (!meta || meta.kind !== "database") return [];
        const targetUnit = this.workspace.requireDocUnit(col.relationUnitId);
        const targetDb = new DatabaseFacade(this.workspace, targetUnit);
        const targetSpec = targetDb.getSpec();
        const titleCol = targetSpec.columns.find(c => c.type === "text") ?? targetSpec.columns[0];
        return targetSpec.records.map(rec => {
            const rawLabel = titleCol ? rec.values[titleCol.id] : undefined;
            const label = rawLabel !== undefined && rawLabel !== null && String(rawLabel).trim() ? String(rawLabel) : rec.id;
            return {id: rec.id, label};
        });
    }

    resolveRollupValue(record: DatabaseRecord, col: DatabaseColumn): number | string | null {
        if (col.type !== "rollup" || !col.rollupRelationColId) return null;
        const spec = this.getSpec();
        const relCol = spec.columns.find(c => c.id === col.rollupRelationColId);
        if (!relCol || !relCol.relationUnitId) return null;

        const rawLinks = record.values[relCol.id];
        let linkedIds: string[] = [];
        if (Array.isArray(rawLinks)) {
            linkedIds = rawLinks.map(v => String(v).trim()).filter(Boolean);
        } else if (typeof rawLinks === "string" && rawLinks.trim()) {
            linkedIds = rawLinks
                .split(",")
                .map(s => s.trim())
                .filter(Boolean);
        }

        const agg = normalizeRollupAgg(col.rollupAgg);
        const meta = this.workspace.getUnitMeta(relCol.relationUnitId);
        if (!meta || meta.kind !== "database") {
            return agg === "count" ? 0 : null;
        }
        const targetUnit = this.workspace.requireDocUnit(relCol.relationUnitId);
        const targetSpec = new DatabaseFacade(this.workspace, targetUnit).getSpec();
        const byId = new Map(targetSpec.records.map(r => [r.id, r]));
        const linkedRecords = linkedIds
            .map(id => byId.get(id))
            .filter((r): r is DatabaseRecord => Boolean(r));

        if (agg === "count") {
            return linkedRecords.length;
        }

        if (!col.rollupTargetColId) return agg === "sum" ? 0 : null;
        const targetColId = resolveColId(targetSpec.columns, col.rollupTargetColId);
        const nums: number[] = [];
        for (const linked of linkedRecords) {
            const v = linked.values[targetColId];
            if (v === null || v === undefined || v === "" || typeof v === "boolean") continue;
            const n = typeof v === "number" ? v : Number(v);
            if (Number.isFinite(n)) nums.push(n);
        }

        if (agg === "sum") {
            const total = nums.reduce((acc, n) => acc + n, 0);
            return Math.round(total * 10000) / 10000;
        }
        if (agg === "avg") {
            if (nums.length === 0) return null;
            const total = nums.reduce((acc, n) => acc + n, 0);
            return Math.round((total / nums.length) * 100) / 100;
        }
        return null;
    }

    computeColumnSummaries(records?: DatabaseRecord[]): Record<string, DatabaseColumnSummary> {
        const spec = this.getSpec();
        const rows = records ?? spec.records;
        const summaries: Record<string, DatabaseColumnSummary> = {};

        for (const col of spec.columns) {
            const count = rows.length;
            let nonEmpty = 0;
            const nums: number[] = [];
            let checkedCount = 0;
            let doneCount = 0;

            for (const rec of rows) {
                const val = col.type === "rollup" ? this.resolveRollupValue(rec, col) : rec.values[col.id];
                const isFilled =
                    val !== null &&
                    val !== undefined &&
                    val !== "" &&
                    (!Array.isArray(val) || val.length > 0);
                if (isFilled) nonEmpty += 1;

                if (col.type === "number" || col.type === "rating" || col.type === "rollup") {
                    if (val !== null && val !== undefined && val !== "" && typeof val !== "boolean") {
                        const n = typeof val === "number" ? val : Number(val);
                        if (Number.isFinite(n)) nums.push(n);
                    }
                } else if (col.type === "checkbox") {
                    if (Boolean(val)) checkedCount += 1;
                } else if (col.type === "select") {
                    const s = String(val ?? "").trim().toLowerCase();
                    if (s === "완료" || s === "done" || s === "completed") {
                        doneCount += 1;
                    }
                }
            }

            const isNumeric = col.type === "number" || col.type === "rating" || col.type === "rollup";
            const sum = isNumeric
                ? nums.length > 0
                    ? Math.round(nums.reduce((a, b) => a + b, 0) * 10000) / 10000
                    : 0
                : null;
            const avg = isNumeric
                ? nums.length > 0
                    ? Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 100) / 100
                    : 0
                : null;
            const checkedPct = col.type === "checkbox" ? (count > 0 ? Math.round((checkedCount / count) * 100) : 0) : null;
            const donePct =
                col.type === "select"
                    ? count > 0
                        ? Math.round((doneCount / count) * 100)
                        : 0
                    : col.type === "checkbox"
                      ? checkedPct
                      : null;

            summaries[col.id] = {
                colId: col.id,
                type: col.type,
                count,
                nonEmpty,
                sum,
                avg,
                checkedPct,
                donePct,
            };
        }

        return summaries;
    }

    addRecord(values: Record<string, unknown>, options?: {id?: string; updatedBy?: string}): DatabaseRecord {
        this.ensureInitialized();
        const spec = this.getSpec();
        const now = new Date().toISOString();
        const id = options?.id?.trim() || `rec-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
        const record: DatabaseRecord = {
            id,
            values: coerceRecordValues(spec.columns, values),
            createdAt: now,
            updatedAt: now,
            updatedBy: options?.updatedBy ?? this.workspace.actor ?? "user",
        };
        const children = this.unit.readModel().children ?? [];
        this.unit.client.edit([{op: "insert", at: [children.length], content: [recordToNode(record)]}] as never);
        return record;
    }

    updateRecord(recordId: string, patch: Record<string, unknown>, updatedBy?: string): DatabaseRecord {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "db-record" && c.attrs?.recordId === recordId);
        if (idx < 0) {
            throw new Error(`Record not found: ${recordId}`);
        }
        const spec = this.getSpec();
        const existing = parseRecordNode(children[idx], idx);
        const coercedPatch = coerceRecordValues(spec.columns, patch);
        const mergedValues: Record<string, unknown> = {...existing.values, ...coercedPatch};
        const now = new Date().toISOString();
        const updated: DatabaseRecord = {
            id: existing.id,
            values: mergedValues,
            createdAt: existing.createdAt || now,
            updatedAt: now,
            updatedBy: updatedBy ?? this.workspace.actor ?? existing.updatedBy ?? "user",
        };
        const attrs = recordToNode(updated).attrs ?? {};
        this.unit.client.edit([{op: "update", at: [idx], attrs}] as never);
        return updated;
    }

    upsertRecord(input: {id?: string; values: Record<string, unknown>; updatedBy?: string}): DatabaseRecord {
        this.ensureInitialized();
        if (input.id) {
            const children = this.unit.readModel().children ?? [];
            const exists = children.some(c => c.type === "db-record" && c.attrs?.recordId === input.id);
            if (exists) {
                return this.updateRecord(input.id, input.values, input.updatedBy);
            }
        }
        return this.addRecord(input.values, {id: input.id, updatedBy: input.updatedBy});
    }

    deleteRecord(recordId: string): boolean {
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "db-record" && c.attrs?.recordId === recordId);
        if (idx < 0) return false;
        if (children.length <= 1) {
            // Preserve non-empty root invariant
            this.ensureInitialized();
            const refreshed = this.unit.readModel().children ?? [];
            const nextIdx = refreshed.findIndex(c => c.type === "db-record" && c.attrs?.recordId === recordId);
            if (nextIdx < 0) return false;
            this.unit.client.edit([{op: "delete", at: [nextIdx], count: 1}] as never);
            return true;
        }
        this.unit.client.edit([{op: "delete", at: [idx], count: 1}] as never);
        return true;
    }

    queryRecords(options?: DatabaseQueryOptions): DatabaseRecord[] {
        const spec = this.getSpec();
        let rows = [...spec.records];

        const search = options?.search?.trim().toLowerCase();
        if (search) {
            rows = rows.filter(rec => {
                if (rec.id.toLowerCase().includes(search)) return true;
                if (rec.updatedBy.toLowerCase().includes(search)) return true;
                for (const val of Object.values(rec.values)) {
                    if (val === null || val === undefined) continue;
                    const text = Array.isArray(val) ? val.join(" ") : String(val);
                    if (text.toLowerCase().includes(search)) return true;
                }
                return false;
            });
        }

        if (options?.where && options.where.length > 0) {
            for (const clause of options.where) {
                const colId = resolveColId(spec.columns, clause.colId);
                const colDef = spec.columns.find(c => c.id === colId);
                rows = rows.filter(rec => {
                    const raw = colDef?.type === "rollup" ? this.resolveRollupValue(rec, colDef) : rec.values[colId];
                    if (clause.op === "equals") {
                        if (Array.isArray(raw)) {
                            return raw.some(item => String(item) === String(clause.value));
                        }
                        if (typeof clause.value === "boolean") {
                            return Boolean(raw) === clause.value;
                        }
                        if (typeof clause.value === "number") {
                            if (raw === null || raw === undefined || raw === "") return false;
                            return Number(raw) === clause.value;
                        }
                        return String(raw ?? "") === String(clause.value);
                    }
                    if (clause.op === "contains") {
                        const needle = String(clause.value).toLowerCase();
                        if (Array.isArray(raw)) {
                            return raw.some(item => String(item).toLowerCase().includes(needle));
                        }
                        return String(raw ?? "").toLowerCase().includes(needle);
                    }
                    if (clause.op === "gt" || clause.op === "lt") {
                        if (raw === null || raw === undefined || raw === "") return false;
                        const numLeft = typeof raw === "number" ? raw : Number(raw);
                        const numRight = typeof clause.value === "number" ? clause.value : Number(clause.value);
                        if (
                            typeof raw !== "boolean" &&
                            typeof clause.value !== "boolean" &&
                            Number.isFinite(numLeft) &&
                            Number.isFinite(numRight)
                        ) {
                            return clause.op === "gt" ? numLeft > numRight : numLeft < numRight;
                        }
                        const strLeft = String(raw);
                        const strRight = String(clause.value);
                        return clause.op === "gt" ? strLeft > strRight : strLeft < strRight;
                    }
                    return true;
                });
            }
        }

        if (options?.sortBy) {
            const colId = resolveColId(spec.columns, options.sortBy.colId);
            const col = spec.columns.find(c => c.id === colId);
            const dir = options.sortBy.dir === "desc" ? -1 : 1;

            rows.sort((a, b) => {
                const va = col?.type === "rollup" ? this.resolveRollupValue(a, col) : a.values[colId];
                const vb = col?.type === "rollup" ? this.resolveRollupValue(b, col) : b.values[colId];
                const aEmpty = va === null || va === undefined || va === "";
                const bEmpty = vb === null || vb === undefined || vb === "";
                if (aEmpty && bEmpty) return 0;
                if (aEmpty) return 1;
                if (bEmpty) return -1;

                if (col?.type === "number" || col?.type === "rating" || col?.type === "rollup") {
                    const na = Number(va);
                    const nb = Number(vb);
                    if (Number.isFinite(na) && Number.isFinite(nb)) {
                        return (na - nb) * dir;
                    }
                }
                if (col?.type === "checkbox") {
                    return (Number(Boolean(va)) - Number(Boolean(vb))) * dir;
                }
                const sa = Array.isArray(va) ? va.join(", ") : String(va);
                const sb = Array.isArray(vb) ? vb.join(", ") : String(vb);
                return sa.localeCompare(sb, undefined, {numeric: true, sensitivity: "base"}) * dir;
            });
        }

        if (typeof options?.limit === "number" && options.limit >= 0) {
            rows = rows.slice(0, options.limit);
        }

        return rows;
    }

    exportCsv(): string {
        const spec = this.getSpec();
        const escapeCsv = (val: unknown): string => {
            if (val === null || val === undefined) return "";
            const str = Array.isArray(val) ? val.join("; ") : String(val);
            return /[",\n\r]/.test(str) ? `"${str.replace(/"/g, '""')}"` : str;
        };
        const header = spec.columns.map(c => escapeCsv(c.name)).join(",");
        const lines = spec.records.map(rec =>
            spec.columns
                .map(c => escapeCsv(c.type === "rollup" ? this.resolveRollupValue(rec, c) : rec.values[c.id]))
                .join(","),
        );
        return [header, ...lines].join("\n");
    }

    importCsv(
        csvText: string,
        options?: {replace?: boolean},
    ): {addedColumns: number; importedRecords: number; columns: DatabaseColumn[]} {
        this.ensureInitialized();
        const parsedRows = parseCsvRows(csvText);
        if (parsedRows.length === 0) {
            return {addedColumns: 0, importedRecords: 0, columns: this.getSpec().columns};
        }

        const headerRow = parsedRows[0];
        const dataRows = parsedRows.slice(1);

        const initialSpec = this.getSpec();
        const colByLowerName = new Map<string, DatabaseColumn>();
        for (const col of initialSpec.columns) {
            colByLowerName.set(col.name.trim().toLowerCase(), col);
        }

        let addedColumns = 0;
        const mappedCols: Array<{index: number; col: DatabaseColumn}> = [];

        for (let i = 0; i < headerRow.length; i++) {
            const rawHeader = (headerRow[i] ?? "").trim();
            const colValues = dataRows.map(r => r[i] ?? "");
            if (!rawHeader && colValues.every(v => !v.trim())) {
                continue;
            }
            const headerName = rawHeader || `컬럼 ${i + 1}`;
            const key = headerName.toLowerCase();
            let col = colByLowerName.get(key);

            if (!col) {
                const inferred = inferCsvColumnDef(colValues, dataRows.length);
                col = this.addColumn({
                    name: headerName,
                    type: inferred.type,
                    ...(inferred.options ? {options: inferred.options} : {}),
                });
                colByLowerName.set(key, col);
                addedColumns += 1;
            } else if (col.type === "select") {
                const existingOpts = col.options ?? [];
                const optSet = new Set(existingOpts);
                const newOpts: string[] = [];
                for (const rawVal of colValues) {
                    const trimmed = rawVal.trim();
                    if (trimmed && !optSet.has(trimmed)) {
                        optSet.add(trimmed);
                        newOpts.push(trimmed);
                    }
                }
                if (newOpts.length > 0) {
                    const updatedOptions = [...existingOpts, ...newOpts];
                    this.updateColumn(col.id, {options: updatedOptions});
                    col = {...col, options: updatedOptions};
                    colByLowerName.set(key, col);
                }
            }

            mappedCols.push({index: i, col});
        }

        if (options?.replace) {
            const children = this.unit.readModel().children ?? [];
            const recordIndices: number[] = [];
            for (let i = 0; i < children.length; i++) {
                if (children[i].type === "db-record") recordIndices.push(i);
            }
            if (recordIndices.length > 0) {
                // Delete from highest index down so earlier indices remain valid
                const deleteOps = recordIndices
                    .reverse()
                    .map(idx => ({op: "delete" as const, at: [idx] as [number], count: 1}));
                this.unit.client.edit(deleteOps as never);
            }
        }

        const now = new Date().toISOString();
        const actor = this.workspace.actor ?? "user";
        const baseTs = Date.now().toString(36);
        const recordNodes: NodeJSON[] = [];

        for (let rIdx = 0; rIdx < dataRows.length; rIdx++) {
            const row = dataRows[rIdx];
            const values: Record<string, unknown> = {};

            for (const {index, col} of mappedCols) {
                if (col.type === "rollup") continue;
                const raw = row[index] ?? "";
                const trimmed = raw.trim();

                if (col.type === "number") {
                    values[col.id] = trimmed === "" ? null : (parseCsvNumber(trimmed) ?? coerceValueForColumn(col, trimmed));
                } else if (col.type === "checkbox") {
                    const low = trimmed.toLowerCase();
                    values[col.id] = low === "true" || low === "yes" || low === "1";
                } else if (col.type === "rating") {
                    if (trimmed === "") {
                        values[col.id] = 0;
                    } else {
                        const n = parseCsvNumber(trimmed);
                        values[col.id] = n !== null ? Math.max(0, Math.min(5, Math.round(n))) : 0;
                    }
                } else if (col.type === "multi_select") {
                    values[col.id] = trimmed
                        ? trimmed
                              .split(/[;,]/)
                              .map(s => s.trim())
                              .filter(Boolean)
                        : [];
                } else if (col.type === "relation") {
                    values[col.id] = trimmed
                        ? trimmed
                              .split(/[;,]/)
                              .map(s => s.trim())
                              .filter(Boolean)
                        : [];
                } else if (col.type === "text") {
                    values[col.id] = raw;
                } else {
                    values[col.id] = trimmed;
                }
            }

            const record: DatabaseRecord = {
                id: `rec-csv-${baseTs}-${rIdx}-${Math.random().toString(36).slice(2, 6)}`,
                values,
                createdAt: now,
                updatedAt: now,
                updatedBy: actor,
            };
            recordNodes.push(recordToNode(record));
        }

        if (recordNodes.length > 0) {
            const children = this.unit.readModel().children ?? [];
            this.unit.client.edit([{op: "insert", at: [children.length], content: recordNodes}] as never);
        }

        return {
            addedColumns,
            importedRecords: recordNodes.length,
            columns: this.getSpec().columns,
        };
    }

    seedSampleRecords(): void {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        if (children.some(c => c.type === "db-record")) return;

        const ym = currentMonthPrefix();
        const now = new Date().toISOString();
        const actor = this.workspace.actor || "system";
        const samples: Array<{id: string; values: Record<string, unknown>}> = [
            {
                id: "rec-roadmap-1",
                values: {
                    "c-title": "BaroCSS v1.5 Relational Database (Bases v2)",
                    "c-status": "진행 중",
                    "c-owner": "김서연",
                    "c-start": `${ym}-02`,
                    "c-due": `${ym}-12`,
                    "c-priority": 5,
                    "c-budget": 18500,
                },
            },
            {
                id: "rec-roadmap-2",
                values: {
                    "c-title": "CRDT 멀티 에이전트 동시 편집 충돌 검증",
                    "c-status": "검토",
                    "c-owner": "이준호",
                    "c-start": `${ym}-05`,
                    "c-due": `${ym}-15`,
                    "c-priority": 5,
                    "c-budget": 12000,
                },
            },
            {
                id: "rec-roadmap-3",
                values: {
                    "c-title": "엔터프라이즈 SSO & 감사 로그 대시보드",
                    "c-status": "대기",
                    "c-owner": "박민지",
                    "c-start": `${ym}-10`,
                    "c-due": `${ym}-22`,
                    "c-priority": 4,
                    "c-budget": 24000,
                },
            },
            {
                id: "rec-roadmap-4",
                values: {
                    "c-title": "PPTX / XLSX 양방향 라운드트립 최적화",
                    "c-status": "완료",
                    "c-owner": "최현우",
                    "c-start": `${ym}-01`,
                    "c-due": `${ym}-08`,
                    "c-priority": 4,
                    "c-budget": 9500,
                },
            },
            {
                id: "rec-roadmap-5",
                values: {
                    "c-title": "AI 리서치 노트북 인터랙티브 차트 위젯",
                    "c-status": "진행 중",
                    "c-owner": "정수빈",
                    "c-start": `${ym}-08`,
                    "c-due": `${ym}-19`,
                    "c-priority": 3,
                    "c-budget": 14200,
                },
            },
            {
                id: "rec-roadmap-6",
                values: {
                    "c-title": "모바일 반응형 캔버스 제스처 & 키보드 단축키",
                    "c-status": "대기",
                    "c-owner": "한도윤",
                    "c-start": `${ym}-16`,
                    "c-due": `${ym}-26`,
                    "c-priority": 3,
                    "c-budget": 7800,
                },
            },
        ];

        const nodes: NodeJSON[] = samples.map(sample =>
            recordToNode({
                id: sample.id,
                values: sample.values,
                createdAt: now,
                updatedAt: now,
                updatedBy: actor,
            }),
        );

        this.unit.client.edit([{op: "insert", at: [children.length], content: nodes}] as never);
    }
}
