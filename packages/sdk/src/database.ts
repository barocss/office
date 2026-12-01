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
    | "rating";

export type DatabaseViewType = "table" | "kanban" | "timeline" | "calendar" | "gallery";

export interface DatabaseColumn {
    id: string;
    name: string;
    type: DatabaseColumnType;
    options?: string[];
    width?: number;
    required?: boolean;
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
]);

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
    const options =
        type === "select" || type === "multi_select"
            ? col.options && col.options.length > 0
                ? col.options
                : ["옵션 1", "옵션 2"]
            : col.options ?? [];
    return {
        type: "db-column",
        attrs: {
            colId: col.id,
            name: col.name,
            colType: type,
            optionsJson: JSON.stringify(options),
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
    const type = normalizeColumnType(a.colType);
    const parsedOptions = safeParseJson<unknown[]>(a.optionsJson, []);
    const options =
        Array.isArray(parsedOptions) && parsedOptions.length > 0
            ? parsedOptions.map(String)
            : type === "select" || type === "multi_select"
              ? ["옵션 1", "옵션 2"]
              : undefined;
    return {
        id: typeof a.colId === "string" && a.colId ? a.colId : `col-${idx + 1}`,
        name: typeof a.name === "string" && a.name ? a.name : `컬럼 ${idx + 1}`,
        type,
        ...(options ? {options} : {}),
        width: clampWidth(typeof a.width === "number" ? a.width : Number(a.width)),
        required: a.required === true,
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
        if (typeof raw === "string") return raw.toLowerCase() === "true" || raw === "1";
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
        const merged: DatabaseColumn = {
            ...existing,
            ...patch,
            id: colId,
            type: patch.type !== undefined ? normalizeColumnType(patch.type) : existing.type,
            width: clampWidth(patch.width !== undefined ? patch.width : existing.width),
            required: patch.required !== undefined ? Boolean(patch.required) : existing.required,
        };
        const attrs = columnToNode(merged).attrs ?? {};
        this.unit.client.edit([{op: "update", at: [idx], attrs}] as never);
        return this.getSpec();
    }

    removeColumn(colId: string): DatabaseSpec {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "db-column" && c.attrs?.colId === colId);
        if (idx < 0) return this.getSpec();
        if (children.length > 1) {
            this.unit.client.edit([{op: "delete", at: [idx], count: 1}] as never);
        }
        return this.getSpec();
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
                rows = rows.filter(rec => {
                    const raw = rec.values[colId];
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
                const va = a.values[colId];
                const vb = b.values[colId];
                const aEmpty = va === null || va === undefined || va === "";
                const bEmpty = vb === null || vb === undefined || vb === "";
                if (aEmpty && bEmpty) return 0;
                if (aEmpty) return 1;
                if (bEmpty) return -1;

                if (col?.type === "number" || col?.type === "rating") {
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
            spec.columns.map(c => escapeCsv(rec.values[c.id])).join(","),
        );
        return [header, ...lines].join("\n");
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
