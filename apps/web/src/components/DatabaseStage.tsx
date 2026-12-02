import {Fragment, useEffect, useMemo, useRef, useState} from "react";
import {
    ArrowUpDown,
    Bookmark,
    Calendar,
    ChevronDown,
    ChevronLeft,
    ChevronRight,
    Clock,
    Columns3,
    Database,
    Download,
    ExternalLink,
    Filter,
    Kanban,
    LayoutGrid,
    Link2,
    Plus,
    Search,
    Sigma,
    Sparkles,
    Star,
    Table2,
    Trash2,
    Upload,
    User,
    X,
} from "lucide-react";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {DatabaseFacade} from "@barocss/office-sdk";
import type {
    DatabaseColumn,
    DatabaseColumnType,
    DatabaseRecord,
    DatabaseView,
    DatabaseViewType,
    DatabaseWhereClause,
} from "@barocss/office-sdk";
import {useLocale} from "../lib/i18n.ts";

export interface DatabaseStageProps {
    workspace: Workspace;
    unit: DocUnit;
    onMutated?: () => void;
}

type ActiveView = Extract<DatabaseViewType, "table" | "kanban" | "timeline" | "calendar" | "gallery">;
type SummaryMetric = "count" | "sum" | "avg" | "donePct" | "none";
type FilterOp = DatabaseWhereClause["op"];

const BUILTIN_VIEW_IDS = new Set(["v-table", "v-kanban", "v-timeline", "v-calendar", "v-gallery"]);

const COLUMN_TYPES: Array<{type: DatabaseColumnType; labelKo: string; labelEn: string}> = [
    {type: "text", labelKo: "텍스트", labelEn: "Text"},
    {type: "number", labelKo: "숫자", labelEn: "Number"},
    {type: "select", labelKo: "단일 선택", labelEn: "Select"},
    {type: "multi_select", labelKo: "다중 선택", labelEn: "Multi-select"},
    {type: "date", labelKo: "날짜", labelEn: "Date"},
    {type: "checkbox", labelKo: "체크박스", labelEn: "Checkbox"},
    {type: "person", labelKo: "담당자", labelEn: "Person"},
    {type: "url", labelKo: "URL 링크", labelEn: "URL"},
    {type: "rating", labelKo: "중요도 (1-5)", labelEn: "Rating (1-5)"},
    {type: "relation", labelKo: "관계 (Relation)", labelEn: "Relation"},
    {type: "rollup", labelKo: "롤업 (Rollup)", labelEn: "Rollup"},
];

const FILTER_OPS: Array<{op: FilterOp; labelKo: string; labelEn: string}> = [
    {op: "equals", labelKo: "같음 (=)", labelEn: "equals (=)"},
    {op: "contains", labelKo: "포함", labelEn: "contains"},
    {op: "gt", labelKo: "초과 (>)", labelEn: "greater (>)"},
    {op: "lt", labelKo: "미만 (<)", labelEn: "less (<)"},
];

const MONO_FONT = "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace";

function formatIsoDate(d: Date): string {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
}

function parseIsoDate(raw: unknown): Date | null {
    if (typeof raw !== "string") return null;
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(raw.trim());
    if (!m) return null;
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return Number.isNaN(d.getTime()) ? null : d;
}

function shiftIsoDate(raw: unknown, deltaDays: number): string {
    const base = parseIsoDate(raw) ?? new Date();
    const next = new Date(base.getFullYear(), base.getMonth(), base.getDate() + deltaDays);
    return formatIsoDate(next);
}

function diffDays(a: Date, b: Date): number {
    const utcA = Date.UTC(a.getFullYear(), a.getMonth(), a.getDate());
    const utcB = Date.UTC(b.getFullYear(), b.getMonth(), b.getDate());
    return Math.round((utcB - utcA) / 86_400_000);
}

function statusPillStyle(value: string): {background: string; color: string; borderColor: string; dot: string} {
    const v = value.trim();
    if (v === "완료" || v.toLowerCase() === "done") {
        return {background: "#ecfdf5", color: "#065f46", borderColor: "#a7f3d0", dot: "#10b981"};
    }
    if (v === "진행 중" || v.toLowerCase() === "in progress") {
        return {background: "#eff6ff", color: "#1e40af", borderColor: "#bfdbfe", dot: "#3b82f6"};
    }
    if (v === "검토" || v.toLowerCase() === "review") {
        return {background: "#fffbeb", color: "#92400e", borderColor: "#fde68a", dot: "#f59e0b"};
    }
    return {background: "#f4f4f5", color: "#3f3f46", borderColor: "#e4e4e7", dot: "#71717a"};
}

function timelineBarColor(status: string): string {
    const v = status.trim();
    if (v === "완료" || v.toLowerCase() === "done") return "#059669";
    if (v === "진행 중" || v.toLowerCase() === "in progress") return "#18181b";
    if (v === "검토" || v.toLowerCase() === "review") return "#52525b";
    return "#71717a";
}

function personInitial(name: unknown): string {
    const s = String(name ?? "").trim();
    return s ? s.slice(0, 1).toUpperCase() : "?";
}

export default function DatabaseStage({workspace, unit, onMutated}: DatabaseStageProps) {
    const {locale, t} = useLocale();
    const [rev, setRev] = useState(0);
    const [activeView, setActiveView] = useState<ActiveView>("table");
    const [activeSavedViewId, setActiveSavedViewId] = useState<string | null>(null);
    const [search, setSearch] = useState("");
    const [sortColId, setSortColId] = useState<string>("");
    const [sortDir, setSortDir] = useState<"asc" | "desc">("asc");
    const [filters, setFilters] = useState<DatabaseWhereClause[]>([]);
    const [filterOpen, setFilterOpen] = useState(false);
    const [draftFilterColId, setDraftFilterColId] = useState("");
    const [draftFilterOp, setDraftFilterOp] = useState<FilterOp>("contains");
    const [draftFilterVal, setDraftFilterVal] = useState("");
    const [saveViewOpen, setSaveViewOpen] = useState(false);
    const [newViewName, setNewViewName] = useState("");
    const [summaryModes, setSummaryModes] = useState<Record<string, SummaryMetric>>({});
    const [selectedRecordId, setSelectedRecordId] = useState<string | null>(null);
    const [focusedCellKey, setFocusedCellKey] = useState<string | null>(null);
    const [addColOpen, setAddColOpen] = useState(false);
    const [newColName, setNewColName] = useState("");
    const [newColType, setNewColType] = useState<DatabaseColumnType>("text");
    const [newColOptions, setNewColOptions] = useState("");
    const [newColRelationUnitId, setNewColRelationUnitId] = useState("");
    const [newColRollupRelColId, setNewColRollupRelColId] = useState("");
    const [newColRollupTargetColId, setNewColRollupTargetColId] = useState("");
    const [newColRollupAgg, setNewColRollupAgg] = useState<"count" | "sum" | "avg">("count");
    const [draggingRecordId, setDraggingRecordId] = useState<string | null>(null);
    const [dragOverLane, setDragOverLane] = useState<string | null>(null);
    const [timelineDrag, setTimelineDrag] = useState<{
        recordId: string;
        mode: "move" | "resize-start" | "resize-end";
        startX: number;
        trackWidth: number;
        origStartIso: string;
        origEndIso: string;
        deltaDays: number;
    } | null>(null);
    const [calMonth, setCalMonth] = useState<{year: number; month: number}>(() => {
        const now = new Date();
        return {year: now.getFullYear(), month: now.getMonth()};
    });
    const [tableGroupByColId, setTableGroupByColId] = useState<string>("");
    const [collapsedGroups, setCollapsedGroups] = useState<Record<string, boolean>>({});
    const [colResize, setColResize] = useState<{
        colId: string;
        startX: number;
        startWidth: number;
        currentWidth: number;
    } | null>(null);
    const [importNotice, setImportNotice] = useState<{records: number; columns: number} | null>(null);

    const autoSeededRef = useRef<Set<string>>(new Set());
    const csvInputRef = useRef<HTMLInputElement | null>(null);
    const importNoticeTimerRef = useRef<number | null>(null);

    const db = useMemo(() => new DatabaseFacade(workspace, unit), [workspace, unit]);

    // Auto-seed sample records once on brand-new uninitialized units so all 4 views are immediately rich.
    useEffect(() => {
        if (autoSeededRef.current.has(unit.id)) return;
        const children = unit.readModel().children ?? [];
        const hasColumns = children.some(c => c.type === "db-column");
        const hasRecords = children.some(c => c.type === "db-record");
        autoSeededRef.current.add(unit.id);
        if (!hasColumns && !hasRecords) {
            db.seedSampleRecords();
            setRev(r => r + 1);
            onMutated?.();
        }
    }, [db, unit, onMutated]);

    // Keep state in sync with CRDT changes from peers/agents.
    useEffect(() => {
        const unsub = unit.client.subscribe({
            update: () => setRev(r => r + 1),
        });
        return () => unsub();
    }, [unit]);

    const spec = useMemo(() => db.getSpec(), [db, rev]);

    const records = useMemo(
        () =>
            db.queryRecords({
                search: search.trim() || undefined,
                where: filters.length > 0 ? filters : undefined,
                sortBy: sortColId ? {colId: sortColId, dir: sortDir} : undefined,
            }),
        [db, rev, search, filters, sortColId, sortDir],
    );

    const columnSummaries = useMemo(() => db.computeColumnSummaries(records), [db, rev, records]);

    const customViews = useMemo(
        () => spec.views.filter(v => !BUILTIN_VIEW_IDS.has(v.id)),
        [spec.views],
    );

    const workspaceDatabases = useMemo(
        () => workspace.listUnits().filter(u => u.kind === "database"),
        [workspace, rev],
    );

    const relationColumns = useMemo(
        () => spec.columns.filter(c => c.type === "relation"),
        [spec.columns],
    );

    const relationTargetsByColId = useMemo(() => {
        const map = new Map<string, Array<{id: string; label: string}>>();
        for (const col of spec.columns) {
            if (col.type === "relation") {
                map.set(col.id, db.resolveRelationTargets(col));
            }
        }
        return map;
    }, [db, spec.columns, rev]);

    const selectedRollupTargetCols = useMemo(() => {
        const relColId = newColRollupRelColId || relationColumns[0]?.id;
        const relCol = relationColumns.find(c => c.id === relColId);
        if (!relCol?.relationUnitId) return [];
        const meta = workspace.getUnitMeta(relCol.relationUnitId);
        if (!meta || meta.kind !== "database") return [];
        const targetUnit = workspace.requireDocUnit(relCol.relationUnitId);
        return new DatabaseFacade(workspace, targetUnit).getSpec().columns;
    }, [workspace, relationColumns, newColRollupRelColId, rev]);

    const refresh = () => {
        setRev(r => r + 1);
        onMutated?.();
    };

    const titleCol = useMemo(
        () => spec.columns.find(c => c.type === "text") ?? spec.columns[0],
        [spec.columns],
    );
    const selectCol = useMemo(
        () => spec.columns.find(c => c.type === "select"),
        [spec.columns],
    );
    const personCol = useMemo(
        () => spec.columns.find(c => c.type === "person"),
        [spec.columns],
    );
    const ratingCol = useMemo(
        () => spec.columns.find(c => c.type === "rating"),
        [spec.columns],
    );
    const numberCol = useMemo(
        () => spec.columns.find(c => c.type === "number"),
        [spec.columns],
    );
    const dateCols = useMemo(
        () => spec.columns.filter(c => c.type === "date"),
        [spec.columns],
    );
    const startDateCol = dateCols[0];
    const endDateCol = dateCols[1] ?? dateCols[0];

    const selectedRecord = useMemo(
        () => spec.records.find(r => r.id === selectedRecordId) ?? null,
        [spec.records, selectedRecordId],
    );

    const handleAddRecord = (preset?: Record<string, unknown>) => {
        const today = formatIsoDate(new Date());
        const nextWeek = shiftIsoDate(today, 7);
        const values: Record<string, unknown> = {};
        if (titleCol) values[titleCol.id] = t("새 항목", "Untitled item");
        if (selectCol && selectCol.options?.length) values[selectCol.id] = selectCol.options[0];
        if (startDateCol) values[startDateCol.id] = today;
        if (endDateCol && endDateCol.id !== startDateCol?.id) values[endDateCol.id] = nextWeek;
        if (ratingCol) values[ratingCol.id] = 3;
        Object.assign(values, preset ?? {});

        const created = db.addRecord(values);
        setSelectedRecordId(created.id);
        refresh();
    };

    const handleUpdateCell = (recordId: string, colId: string, value: unknown) => {
        db.updateRecord(recordId, {[colId]: value});
        refresh();
    };

    const handleDeleteRecord = (recordId: string) => {
        db.deleteRecord(recordId);
        if (selectedRecordId === recordId) setSelectedRecordId(null);
        refresh();
    };

    const handleAddColumnSubmit = (e: React.FormEvent) => {
        e.preventDefault();
        const name = newColName.trim();
        if (!name) return;
        const options =
            newColType === "select" || newColType === "multi_select"
                ? newColOptions
                      .split(",")
                      .map(s => s.trim())
                      .filter(Boolean)
                : undefined;
        const chosenRelUnitId =
            newColRelationUnitId ||
            workspaceDatabases.find(d => d.id !== unit.id)?.id ||
            workspaceDatabases[0]?.id ||
            "";
        const chosenRollupRelColId = newColRollupRelColId || relationColumns[0]?.id || "";
        const chosenRollupTargetColId =
            newColRollupTargetColId ||
            selectedRollupTargetCols.find(c => c.type === "number")?.id ||
            selectedRollupTargetCols[0]?.id ||
            "";
        db.addColumn({
            name,
            type: newColType,
            options: options && options.length > 0 ? options : undefined,
            ...(newColType === "relation" ? {relationUnitId: chosenRelUnitId} : {}),
            ...(newColType === "rollup"
                ? {
                      rollupRelationColId: chosenRollupRelColId,
                      rollupTargetColId: chosenRollupTargetColId,
                      rollupAgg: newColRollupAgg,
                  }
                : {}),
        });
        setNewColName("");
        setNewColType("text");
        setNewColOptions("");
        setNewColRelationUnitId("");
        setNewColRollupRelColId("");
        setNewColRollupTargetColId("");
        setNewColRollupAgg("count");
        setAddColOpen(false);
        refresh();
    };

    const handleAddFilter = (e: React.FormEvent) => {
        e.preventDefault();
        const colId = draftFilterColId || spec.columns[0]?.id;
        const rawVal = draftFilterVal.trim();
        if (!colId || !rawVal) return;
        const col = spec.columns.find(c => c.id === colId);
        let typedVal: string | number | boolean = rawVal;
        if (col?.type === "number" || col?.type === "rating" || col?.type === "rollup") {
            const n = Number(rawVal);
            if (Number.isFinite(n)) typedVal = n;
        } else if (col?.type === "checkbox") {
            typedVal = rawVal.toLowerCase() === "true" || rawVal === "1" || rawVal === "예";
        }
        setFilters(prev => [...prev, {colId, op: draftFilterOp, value: typedVal}]);
        setDraftFilterVal("");
    };

    const handleRemoveFilter = (idx: number) => {
        setFilters(prev => prev.filter((_, i) => i !== idx));
    };

    const handleSaveCurrentView = (e: React.FormEvent) => {
        e.preventDefault();
        const name = newViewName.trim();
        if (!name) return;
        const saved = db.addView({
            name,
            type: activeView,
            groupByColId:
                activeView === "kanban"
                    ? selectCol?.id
                    : activeView === "table" && tableGroupByColId
                      ? tableGroupByColId
                      : undefined,
            dateColId: activeView === "timeline" || activeView === "calendar" ? startDateCol?.id : undefined,
            endDateColId: activeView === "timeline" || activeView === "calendar" ? endDateCol?.id : undefined,
            filters: filters.length > 0 ? filters : undefined,
            sorts: sortColId ? [{colId: sortColId, dir: sortDir}] : undefined,
        });
        setActiveSavedViewId(saved.id);
        setNewViewName("");
        setSaveViewOpen(false);
        refresh();
    };

    const handleSelectSavedView = (view: DatabaseView) => {
        const nextType: ActiveView =
            view.type === "kanban" || view.type === "timeline" || view.type === "calendar" || view.type === "gallery"
                ? view.type
                : "table";
        setActiveView(nextType);
        setActiveSavedViewId(view.id);
        setFilters(view.filters ? [...view.filters] : []);
        if (nextType === "table") {
            setTableGroupByColId(view.groupByColId ?? "");
        }
        if (view.sorts && view.sorts.length > 0) {
            setSortColId(view.sorts[0].colId);
            setSortDir(view.sorts[0].dir);
        } else {
            setSortColId("");
            setSortDir("asc");
        }
        if (view.filters && view.filters.length > 0) {
            setFilterOpen(true);
        }
    };

    const handleDeleteSavedView = (viewId: string) => {
        db.deleteView(viewId);
        if (activeSavedViewId === viewId) {
            setActiveSavedViewId(null);
        }
        refresh();
    };

    const defaultSummaryMetric = (col: DatabaseColumn): SummaryMetric => {
        if (col.id === titleCol?.id) return "count";
        if (col.type === "number") return "sum";
        if (col.type === "rating") return "avg";
        if (col.type === "select" || col.type === "checkbox") return "donePct";
        if (col.type === "rollup") return col.rollupAgg === "avg" ? "avg" : "sum";
        return "none";
    };

    const handleExportCsv = () => {
        const csv = db.exportCsv();
        const blob = new Blob([`\uFEFF${csv}`], {type: "text/csv;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${unit.id}.csv`;
        a.click();
        URL.revokeObjectURL(url);
    };

    const handleImportCsvFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        e.target.value = "";
        if (!file) return;
        try {
            const text = await file.text();
            const res = db.importCsv(text);
            refresh();
            setImportNotice({records: res.importedRecords, columns: res.addedColumns});
            if (importNoticeTimerRef.current !== null) {
                window.clearTimeout(importNoticeTimerRef.current);
            }
            importNoticeTimerRef.current = window.setTimeout(() => {
                setImportNotice(null);
                importNoticeTimerRef.current = null;
            }, 5000);
        } catch {
            // Ignore malformed/unreadable file silently
        }
    };

    useEffect(() => {
        return () => {
            if (importNoticeTimerRef.current !== null) {
                window.clearTimeout(importNoticeTimerRef.current);
            }
        };
    }, []);

    const handleShiftTimeline = (rec: DatabaseRecord, deltaDays: number) => {
        if (!startDateCol) return;
        const patch: Record<string, unknown> = {};
        const curStart = rec.values[startDateCol.id];
        patch[startDateCol.id] = shiftIsoDate(curStart, deltaDays);
        if (endDateCol && endDateCol.id !== startDateCol.id) {
            const curEnd = rec.values[endDateCol.id] ?? curStart;
            patch[endDateCol.id] = shiftIsoDate(curEnd, deltaDays);
        }
        db.updateRecord(rec.id, patch);
        refresh();
    };

    // Timeline span calculation
    const timelineRange = useMemo(() => {
        const dates: Date[] = [];
        for (const rec of records) {
            const s = startDateCol ? parseIsoDate(rec.values[startDateCol.id]) : null;
            const e = endDateCol ? parseIsoDate(rec.values[endDateCol.id]) : null;
            if (s) dates.push(s);
            if (e) dates.push(e);
        }
        const now = new Date();
        const minBase =
            dates.length > 0
                ? new Date(Math.min(...dates.map(d => d.getTime())))
                : new Date(now.getFullYear(), now.getMonth(), 1);
        const maxBase =
            dates.length > 0
                ? new Date(Math.max(...dates.map(d => d.getTime())))
                : new Date(now.getFullYear(), now.getMonth(), 28);

        const start = new Date(minBase.getFullYear(), minBase.getMonth(), minBase.getDate() - 2);
        const end = new Date(maxBase.getFullYear(), maxBase.getMonth(), maxBase.getDate() + 3);
        const totalDays = Math.max(14, diffDays(start, end) + 1);
        const ticks: Date[] = [];
        for (let i = 0; i < totalDays; i++) {
            ticks.push(new Date(start.getFullYear(), start.getMonth(), start.getDate() + i));
        }
        return {start, totalDays, ticks};
    }, [records, startDateCol, endDateCol]);

    const computeTimelineDraggedDates = (
        drag: NonNullable<typeof timelineDrag>,
    ): {startIso: string; endIso: string} => {
        const origStart = parseIsoDate(drag.origStartIso) ?? new Date();
        const origEnd = parseIsoDate(drag.origEndIso) ?? origStart;
        if (drag.mode === "move") {
            return {
                startIso: shiftIsoDate(drag.origStartIso, drag.deltaDays),
                endIso: shiftIsoDate(drag.origEndIso, drag.deltaDays),
            };
        }
        if (drag.mode === "resize-start") {
            const candidate = parseIsoDate(shiftIsoDate(drag.origStartIso, drag.deltaDays)) ?? origStart;
            const clamped = candidate > origEnd ? origEnd : candidate;
            return {startIso: formatIsoDate(clamped), endIso: drag.origEndIso};
        }
        const candidate = parseIsoDate(shiftIsoDate(drag.origEndIso, drag.deltaDays)) ?? origEnd;
        const clamped = candidate < origStart ? origStart : candidate;
        return {startIso: drag.origStartIso, endIso: formatIsoDate(clamped)};
    };

    const timelineDragActive = timelineDrag !== null;
    const timelineDragRef = useRef(timelineDrag);
    timelineDragRef.current = timelineDrag;

    useEffect(() => {
        if (!timelineDragActive) return;
        const onPointerMove = (ev: PointerEvent) => {
            const current = timelineDragRef.current;
            if (!current) return;
            const pxPerDay = Math.max(4, current.trackWidth / timelineRange.totalDays);
            const deltaDays = Math.round((ev.clientX - current.startX) / pxPerDay);
            if (deltaDays !== current.deltaDays) {
                setTimelineDrag(prev => (prev ? {...prev, deltaDays} : null));
            }
        };
        const onPointerUp = () => {
            const current = timelineDragRef.current;
            setTimelineDrag(null);
            if (!current || current.deltaDays === 0 || !startDateCol) return;
            const {startIso, endIso} = computeTimelineDraggedDates(current);
            const patch: Record<string, unknown> = {[startDateCol.id]: startIso};
            if (endDateCol && endDateCol.id !== startDateCol.id) {
                patch[endDateCol.id] = endIso;
            }
            db.updateRecord(current.recordId, patch);
            refresh();
        };
        window.addEventListener("pointermove", onPointerMove);
        window.addEventListener("pointerup", onPointerUp);
        return () => {
            window.removeEventListener("pointermove", onPointerMove);
            window.removeEventListener("pointerup", onPointerUp);
        };
    }, [timelineDragActive, timelineRange.totalDays, startDateCol, endDateCol, db]);

    const colResizeActive = colResize !== null;
    const colResizeRef = useRef(colResize);
    colResizeRef.current = colResize;

    useEffect(() => {
        if (!colResizeActive) return;
        const onPointerMove = (ev: PointerEvent) => {
            const current = colResizeRef.current;
            if (!current) return;
            const nextWidth = Math.max(60, Math.min(600, Math.round(current.startWidth + (ev.clientX - current.startX))));
            if (nextWidth !== current.currentWidth) {
                setColResize(prev => (prev ? {...prev, currentWidth: nextWidth} : null));
            }
        };
        const onPointerUp = () => {
            const current = colResizeRef.current;
            setColResize(null);
            if (!current || current.currentWidth === current.startWidth) return;
            db.updateColumn(current.colId, {width: current.currentWidth});
            refresh();
        };
        window.addEventListener("pointermove", onPointerMove);
        window.addEventListener("pointerup", onPointerUp);
        return () => {
            window.removeEventListener("pointermove", onPointerMove);
            window.removeEventListener("pointerup", onPointerUp);
        };
    }, [colResizeActive, db]);

    const getColWidth = (col: DatabaseColumn): number => {
        if (colResize && colResize.colId === col.id) return colResize.currentWidth;
        return col.width ?? 160;
    };

    const groupableCols = useMemo(
        () => spec.columns.filter(c => c.type === "select" || c.type === "person"),
        [spec.columns],
    );

    const activeTableGroupCol = useMemo(
        () => groupableCols.find(c => c.id === tableGroupByColId) ?? null,
        [groupableCols, tableGroupByColId],
    );

    const tableGroups = useMemo(() => {
        if (!activeTableGroupCol) return null;
        const map = new Map<string, DatabaseRecord[]>();
        if (activeTableGroupCol.type === "select" && activeTableGroupCol.options?.length) {
            for (const opt of activeTableGroupCol.options) {
                map.set(opt, []);
            }
        }
        const unassigned: DatabaseRecord[] = [];
        for (const rec of records) {
            const raw = String(rec.values[activeTableGroupCol.id] ?? "").trim();
            if (!raw) {
                unassigned.push(rec);
            } else {
                const list = map.get(raw) ?? [];
                list.push(rec);
                map.set(raw, list);
            }
        }
        const groups: Array<{key: string; label: string; items: DatabaseRecord[]; isUnassigned?: boolean}> = [];
        for (const [label, items] of map.entries()) {
            if (items.length > 0) {
                groups.push({key: `val:${label}`, label, items});
            }
        }
        if (unassigned.length > 0) {
            groups.push({
                key: "__unassigned__",
                label: t("미분류", "Unassigned"),
                items: unassigned,
                isUnassigned: true,
            });
        }
        return groups;
    }, [activeTableGroupCol, records, t]);

    // Calendar grid calculation
    const calendarCells = useMemo(() => {
        const firstDay = new Date(calMonth.year, calMonth.month, 1);
        const startOffset = firstDay.getDay();
        const daysInMonth = new Date(calMonth.year, calMonth.month + 1, 0).getDate();
        const totalCells = Math.ceil((startOffset + daysInMonth) / 7) * 7;
        const cells: Array<{date: Date; iso: string; inMonth: boolean}> = [];
        for (let i = 0; i < totalCells; i++) {
            const d = new Date(calMonth.year, calMonth.month, 1 - startOffset + i);
            cells.push({
                date: d,
                iso: formatIsoDate(d),
                inMonth: d.getMonth() === calMonth.month,
            });
        }
        return cells;
    }, [calMonth]);

    const recordsByDate = useMemo(() => {
        const map = new Map<string, DatabaseRecord[]>();
        for (const rec of records) {
            const dueVal = endDateCol ? rec.values[endDateCol.id] : undefined;
            const startVal = startDateCol ? rec.values[startDateCol.id] : undefined;
            const parsed = parseIsoDate(dueVal) ?? parseIsoDate(startVal);
            if (!parsed) continue;
            const key = formatIsoDate(parsed);
            const list = map.get(key) ?? [];
            list.push(rec);
            map.set(key, list);
        }
        return map;
    }, [records, startDateCol, endDateCol]);

    const kanbanLanes = useMemo(() => {
        const baseStages = selectCol?.options?.length
            ? [...selectCol.options]
            : ["대기", "진행 중", "검토", "완료"];
        const laneMap = new Map<string, DatabaseRecord[]>();
        for (const stage of baseStages) laneMap.set(stage, []);
        const unassigned: DatabaseRecord[] = [];

        for (const rec of records) {
            const val = selectCol ? String(rec.values[selectCol.id] ?? "").trim() : "";
            if (val && laneMap.has(val)) {
                laneMap.get(val)!.push(rec);
            } else if (val) {
                if (!laneMap.has(val)) laneMap.set(val, []);
                laneMap.get(val)!.push(rec);
            } else {
                unassigned.push(rec);
            }
        }
        const lanes: Array<{stage: string; items: DatabaseRecord[]; isUnassigned?: boolean}> = [
            ...laneMap.entries(),
        ].map(([stage, items]) => ({stage, items}));
        if (unassigned.length > 0) {
            lanes.push({stage: t("미분류", "Unassigned"), items: unassigned, isUnassigned: true});
        }
        return lanes;
    }, [records, selectCol, t]);

    const renderInlineCell = (rec: DatabaseRecord, col: DatabaseColumn) => {
        const val = rec.values[col.id];
        const baseInputStyle: React.CSSProperties = {
            width: "100%",
            height: 28,
            padding: "0 6px",
            border: "1px solid transparent",
            borderRadius: 4,
            background: "transparent",
            color: "#09090b",
            fontSize: 12.5,
            outline: "none",
            boxSizing: "border-box",
        };

        if (col.type === "checkbox") {
            return (
                <div
                    style={{display: "flex", alignItems: "center", justifyContent: "center", height: 28}}
                    onClick={e => e.stopPropagation()}
                >
                    <input
                        type="checkbox"
                        checked={Boolean(val)}
                        onChange={e => handleUpdateCell(rec.id, col.id, e.target.checked)}
                        style={{width: 14, height: 14, accentColor: "#09090b", cursor: "pointer"}}
                    />
                </div>
            );
        }

        if (col.type === "rating") {
            const score = typeof val === "number" ? val : Number(val) || 0;
            return (
                <div
                    style={{display: "flex", alignItems: "center", gap: 2, height: 28, paddingLeft: 4}}
                    onClick={e => e.stopPropagation()}
                >
                    {[1, 2, 3, 4, 5].map(n => (
                        <button
                            key={n}
                            type="button"
                            onClick={() => handleUpdateCell(rec.id, col.id, score === n ? 0 : n)}
                            style={{
                                border: "none",
                                background: "transparent",
                                padding: 1,
                                cursor: "pointer",
                                color: n <= score ? "#09090b" : "#d4d4d8",
                                display: "inline-flex",
                                alignItems: "center",
                            }}
                            title={`${n}/5`}
                        >
                            <Star size={12} fill={n <= score ? "#09090b" : "none"} />
                        </button>
                    ))}
                </div>
            );
        }

        if (col.type === "select") {
            const strVal = String(val ?? "");
            const pill = statusPillStyle(strVal);
            return (
                <div style={{display: "flex", alignItems: "center", height: 28}} onClick={e => e.stopPropagation()}>
                    <div style={{position: "relative", display: "inline-flex", alignItems: "center", maxWidth: "100%"}}>
                        <span
                            style={{
                                position: "absolute",
                                left: 8,
                                width: 6,
                                height: 6,
                                borderRadius: 999,
                                background: pill.dot,
                                pointerEvents: "none",
                            }}
                        />
                        <select
                            value={strVal}
                            onChange={e => handleUpdateCell(rec.id, col.id, e.target.value)}
                            style={{
                                appearance: "none",
                                WebkitAppearance: "none",
                                height: 24,
                                padding: "0 22px 0 19px",
                                borderRadius: 999,
                                border: `1px solid ${pill.borderColor}`,
                                background: pill.background,
                                color: pill.color,
                                fontSize: 11.5,
                                fontWeight: 600,
                                cursor: "pointer",
                                maxWidth: "100%",
                            }}
                        >
                            <option value="" style={{background: "#ffffff", color: "#52525b"}}>{t("선택", "None")}</option>
                            {(col.options ?? []).map(opt => (
                                <option key={opt} value={opt} style={{background: "#ffffff", color: "#09090b"}}>
                                    {opt}
                                </option>
                            ))}
                        </select>
                        <ChevronDown
                            size={11}
                            color={pill.color}
                            style={{position: "absolute", right: 7, pointerEvents: "none", opacity: 0.75}}
                        />
                    </div>
                </div>
            );
        }

        if (col.type === "multi_select") {
            const arr = Array.isArray(val) ? val.map(String) : val ? [String(val)] : [];
            return (
                <div
                    style={{display: "flex", flexWrap: "wrap", gap: 4, alignItems: "center", minHeight: 28, padding: "2px 4px"}}
                    onClick={e => e.stopPropagation()}
                >
                    {arr.map(tag => (
                        <span
                            key={tag}
                            style={{
                                fontSize: 11,
                                padding: "1px 6px",
                                borderRadius: 4,
                                background: "#f4f4f5",
                                border: "1px solid #e4e4e7",
                                color: "#09090b",
                            }}
                        >
                            {tag}
                        </span>
                    ))}
                    <select
                        value=""
                        onChange={e => {
                            const nextTag = e.target.value;
                            if (!nextTag) return;
                            const next = arr.includes(nextTag) ? arr.filter(x => x !== nextTag) : [...arr, nextTag];
                            handleUpdateCell(rec.id, col.id, next);
                        }}
                        style={{
                            height: 20,
                            fontSize: 11,
                            border: "1px dashed #d4d4d8",
                            borderRadius: 4,
                            background: "#ffffff",
                            color: "#52525b",
                            cursor: "pointer",
                        }}
                    >
                        <option value="">+</option>
                        {(col.options ?? []).map(opt => (
                            <option key={opt} value={opt}>
                                {arr.includes(opt) ? `✓ ${opt}` : opt}
                            </option>
                        ))}
                    </select>
                </div>
            );
        }

        if (col.type === "number") {
            const cellKey = `${rec.id}:${col.id}`;
            const isEditing = focusedCellKey === cellKey;
            const numVal = typeof val === "number" ? val : val !== null && val !== undefined && val !== "" ? Number(val) : null;
            if (!isEditing) {
                return (
                    <div
                        tabIndex={0}
                        onClick={e => {
                            e.stopPropagation();
                            setFocusedCellKey(cellKey);
                        }}
                        onFocus={() => setFocusedCellKey(cellKey)}
                        style={{
                            ...baseInputStyle,
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "flex-end",
                            fontFamily: MONO_FONT,
                            fontVariantNumeric: "tabular-nums",
                            color: numVal === null || !Number.isFinite(numVal) ? "#a1a1aa" : "#18181b",
                            cursor: "text",
                        }}
                    >
                        {numVal === null || !Number.isFinite(numVal) ? "—" : numVal.toLocaleString("ko-KR")}
                    </div>
                );
            }
            return (
                <input
                    type="number"
                    autoFocus
                    value={val === null || val === undefined ? "" : String(val)}
                    onClick={e => e.stopPropagation()}
                    onBlur={() => setFocusedCellKey(null)}
                    onChange={e => handleUpdateCell(rec.id, col.id, e.target.value === "" ? null : Number(e.target.value))}
                    style={{
                        ...baseInputStyle,
                        textAlign: "right",
                        fontFamily: MONO_FONT,
                        background: "#ffffff",
                        borderColor: "#a1a1aa",
                    }}
                    placeholder="0"
                />
            );
        }

        if (col.type === "date") {
            const cellKey = `${rec.id}:${col.id}`;
            const isEditing = focusedCellKey === cellKey;
            const iso = typeof val === "string" ? val.slice(0, 10) : "";
            if (!isEditing) {
                return (
                    <div
                        tabIndex={0}
                        onClick={e => {
                            e.stopPropagation();
                            setFocusedCellKey(cellKey);
                        }}
                        onFocus={() => setFocusedCellKey(cellKey)}
                        style={{
                            ...baseInputStyle,
                            display: "flex",
                            alignItems: "center",
                            fontFamily: MONO_FONT,
                            fontSize: 11.5,
                            fontVariantNumeric: "tabular-nums",
                            color: iso ? "#3f3f46" : "#a1a1aa",
                            cursor: "pointer",
                        }}
                    >
                        {iso || "—"}
                    </div>
                );
            }
            return (
                <input
                    type="date"
                    autoFocus
                    value={iso}
                    onClick={e => e.stopPropagation()}
                    onBlur={() => setFocusedCellKey(null)}
                    onChange={e => handleUpdateCell(rec.id, col.id, e.target.value)}
                    style={{
                        ...baseInputStyle,
                        fontFamily: MONO_FONT,
                        fontSize: 11.5,
                        background: "#ffffff",
                        borderColor: "#a1a1aa",
                    }}
                />
            );
        }

        if (col.type === "person") {
            const name = String(val ?? "");
            return (
                <div style={{display: "flex", alignItems: "center", gap: 6, height: 28}} onClick={e => e.stopPropagation()}>
                    <span
                        style={{
                            width: 20,
                            height: 20,
                            borderRadius: 999,
                            background: name ? "#09090b" : "#f4f4f5",
                            color: name ? "#ffffff" : "#71717a",
                            border: "1px solid #e4e4e7",
                            fontSize: 10,
                            fontWeight: 600,
                            display: "inline-flex",
                            alignItems: "center",
                            justifyContent: "center",
                            flexShrink: 0,
                        }}
                    >
                        {name ? personInitial(name) : <User size={10} />}
                    </span>
                    <input
                        type="text"
                        value={name}
                        onChange={e => handleUpdateCell(rec.id, col.id, e.target.value)}
                        style={{...baseInputStyle, padding: "0 4px"}}
                        placeholder={t("담당자", "Assignee")}
                    />
                </div>
            );
        }

        if (col.type === "url") {
            const href = String(val ?? "");
            const validHref = /^https?:\/\//i.test(href);
            return (
                <div style={{display: "flex", alignItems: "center", gap: 4, height: 28}} onClick={e => e.stopPropagation()}>
                    <input
                        type="url"
                        value={href}
                        onChange={e => handleUpdateCell(rec.id, col.id, e.target.value)}
                        style={{...baseInputStyle, fontFamily: MONO_FONT, fontSize: 11.5}}
                        placeholder="https://..."
                    />
                    {validHref && (
                        <a
                            href={href}
                            target="_blank"
                            rel="noreferrer"
                            style={{color: "#52525b", display: "inline-flex", padding: 3}}
                            title={href}
                        >
                            <ExternalLink size={12} />
                        </a>
                    )}
                </div>
            );
        }

        if (col.type === "relation") {
            const targets = relationTargetsByColId.get(col.id) ?? [];
            const targetLabelById = new Map(targets.map(item => [item.id, item.label]));
            const linkedIds = Array.isArray(val)
                ? val.map(String).filter(Boolean)
                : typeof val === "string" && val.trim()
                  ? val
                        .split(",")
                        .map(s => s.trim())
                        .filter(Boolean)
                  : [];
            return (
                <div
                    style={{display: "flex", flexWrap: "wrap", gap: 4, alignItems: "center", minHeight: 28, padding: "2px 4px"}}
                    onClick={e => e.stopPropagation()}
                >
                    {linkedIds.map(id => (
                        <span
                            key={id}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 4,
                                fontSize: 11,
                                fontWeight: 500,
                                padding: "1px 6px",
                                borderRadius: 4,
                                background: "#f4f4f5",
                                border: "1px solid #e4e4e7",
                                color: "#09090b",
                                maxWidth: "100%",
                            }}
                        >
                            <Link2 size={10} color="#52525b" />
                            <span style={{overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap"}}>
                                {targetLabelById.get(id) ?? id}
                            </span>
                            <button
                                type="button"
                                onClick={() => {
                                    const next = linkedIds.filter(x => x !== id);
                                    handleUpdateCell(rec.id, col.id, next);
                                }}
                                style={{
                                    border: "none",
                                    background: "transparent",
                                    padding: 0,
                                    color: "#71717a",
                                    cursor: "pointer",
                                    display: "inline-flex",
                                }}
                                title={t("연결 해제", "Unlink")}
                            >
                                <X size={10} />
                            </button>
                        </span>
                    ))}
                    <div style={{position: "relative", display: "inline-flex", alignItems: "center"}}>
                        <select
                            value=""
                            onChange={e => {
                                const nextId = e.target.value;
                                if (!nextId) return;
                                const next = linkedIds.includes(nextId)
                                    ? linkedIds.filter(x => x !== nextId)
                                    : [...linkedIds, nextId];
                                handleUpdateCell(rec.id, col.id, next);
                            }}
                            aria-label={t("연결 레코드 선택", "Link record")}
                            style={{
                                appearance: "none",
                                WebkitAppearance: "none",
                                height: 22,
                                padding: "0 18px 0 7px",
                                fontSize: 11,
                                border: "1px dashed #d4d4d8",
                                borderRadius: 4,
                                background: "#ffffff",
                                color: "#52525b",
                                cursor: "pointer",
                            }}
                        >
                            <option value="">{t("연결", "Link")}</option>
                            {targets.map(item => (
                                <option key={item.id} value={item.id}>
                                    {linkedIds.includes(item.id) ? `✓ ${item.label}` : item.label}
                                </option>
                            ))}
                        </select>
                        <ChevronDown
                            size={10}
                            color="#71717a"
                            style={{position: "absolute", right: 5, pointerEvents: "none"}}
                        />
                    </div>
                </div>
            );
        }

        if (col.type === "rollup") {
            const computed = db.resolveRollupValue(rec, col);
            const aggTag = col.rollupAgg === "sum" ? "Σ" : col.rollupAgg === "avg" ? "μ" : "#";
            const display =
                computed === null || computed === undefined
                    ? "—"
                    : typeof computed === "number"
                      ? computed.toLocaleString("ko-KR")
                      : String(computed);
            return (
                <div
                    style={{display: "flex", alignItems: "center", justifyContent: "flex-end", height: 28, padding: "0 4px"}}
                    onClick={e => e.stopPropagation()}
                >
                    <span
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 22,
                            padding: "0 8px",
                            borderRadius: 4,
                            background: "#fafafa",
                            border: "1px solid #e4e4e7",
                            color: computed === null ? "#a1a1aa" : "#09090b",
                            fontFamily: MONO_FONT,
                            fontSize: 11.5,
                            fontWeight: 600,
                            fontVariantNumeric: "tabular-nums",
                        }}
                        title={`Rollup (${col.rollupAgg ?? "count"})`}
                    >
                        <span style={{color: "#71717a", fontWeight: 500, fontSize: 10.5}}>{aggTag}</span>
                        <span>{display}</span>
                    </span>
                </div>
            );
        }

        // Default text input
        return (
            <input
                type="text"
                value={String(val ?? "")}
                onClick={e => e.stopPropagation()}
                onChange={e => handleUpdateCell(rec.id, col.id, e.target.value)}
                style={{
                    ...baseInputStyle,
                    fontWeight: col.id === titleCol?.id ? 600 : 400,
                }}
                placeholder={col.name}
            />
        );
    };

    const todayIso = formatIsoDate(new Date());
    const weekdays = locale === "en" ? ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"] : ["일", "월", "화", "수", "목", "금", "토"];

    return (
        <div
            style={{
                flex: 1,
                minHeight: 0,
                display: "flex",
                flexDirection: "column",
                background: "#fafafa",
                color: "#09090b",
                position: "relative",
                overflow: "hidden",
            }}
        >
            {/* Monochrome Sub-header Bar */}
            <div
                style={{
                    minHeight: 46,
                    padding: "6px 18px",
                    background: "#ffffff",
                    borderBottom: "1px solid #e4e4e7",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 12,
                    flexWrap: "wrap",
                    flexShrink: 0,
                }}
            >
                {/* Left: 5 View Switch Tabs + Custom Saved Views */}
                <div style={{display: "flex", alignItems: "center", gap: 4, flexWrap: "wrap"}} role="tablist">
                    {(
                        [
                            {id: "table", labelKo: "표", labelEn: "Table", Icon: Table2},
                            {id: "kanban", labelKo: "칸반", labelEn: "Kanban", Icon: Kanban},
                            {id: "timeline", labelKo: "타임라인", labelEn: "Timeline", Icon: Clock},
                            {id: "calendar", labelKo: "캘린더", labelEn: "Calendar", Icon: Calendar},
                            {id: "gallery", labelKo: "갤러리", labelEn: "Gallery", Icon: LayoutGrid},
                        ] as const
                    ).map(({id, labelKo, labelEn, Icon}) => {
                        const active = activeView === id && !activeSavedViewId;
                        return (
                            <button
                                key={id}
                                type="button"
                                role="tab"
                                aria-selected={active}
                                onClick={() => {
                                    setActiveSavedViewId(null);
                                    setActiveView(id);
                                }}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 6,
                                    height: 30,
                                    padding: "0 11px",
                                    borderRadius: 6,
                                    border: active ? "1px solid #e4e4e7" : "1px solid transparent",
                                    background: active ? "#f4f4f5" : "transparent",
                                    color: active ? "#09090b" : "#52525b",
                                    fontSize: 12.5,
                                    fontWeight: active ? 600 : 500,
                                    cursor: "pointer",
                                }}
                            >
                                <Icon size={13} />
                                <span>{locale === "en" ? labelEn : labelKo}</span>
                            </button>
                        );
                    })}
                    {customViews.map(view => {
                        const active = activeSavedViewId === view.id;
                        return (
                            <div
                                key={view.id}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    height: 30,
                                    borderRadius: 6,
                                    border: active ? "1px solid #09090b" : "1px solid #e4e4e7",
                                    background: active ? "#09090b" : "#ffffff",
                                    color: active ? "#ffffff" : "#27272a",
                                    overflow: "hidden",
                                }}
                            >
                                <button
                                    type="button"
                                    role="tab"
                                    aria-selected={active}
                                    onClick={() => handleSelectSavedView(view)}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 5,
                                        height: "100%",
                                        padding: "0 8px",
                                        border: "none",
                                        background: "transparent",
                                        color: "inherit",
                                        fontSize: 12,
                                        fontWeight: active ? 600 : 500,
                                        cursor: "pointer",
                                    }}
                                    title={`${view.name} (${view.type})`}
                                >
                                    <Bookmark size={11} />
                                    <span>{view.name}</span>
                                </button>
                                <button
                                    type="button"
                                    onClick={e => {
                                        e.stopPropagation();
                                        handleDeleteSavedView(view.id);
                                    }}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        height: "100%",
                                        padding: "0 6px 0 2px",
                                        border: "none",
                                        background: "transparent",
                                        color: active ? "#d4d4d8" : "#a1a1aa",
                                        cursor: "pointer",
                                    }}
                                    title={t("저장된 뷰 삭제", "Delete saved view")}
                                >
                                    <X size={11} />
                                </button>
                            </div>
                        );
                    })}
                    <span
                        style={{
                            marginLeft: 6,
                            fontSize: 11,
                            fontFamily: MONO_FONT,
                            padding: "2px 7px",
                            borderRadius: 999,
                            border: "1px solid #e4e4e7",
                            background: "#fafafa",
                            color: "#52525b",
                        }}
                    >
                        {records.length}/{spec.records.length}
                    </span>
                </div>

                {/* Right: Search, Sort, CSV, +Column, +Record */}
                <div style={{display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                    {/* Search Input */}
                    <div
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 6,
                            height: 28,
                            padding: "0 8px",
                            border: "1px solid #e4e4e7",
                            borderRadius: 6,
                            background: "#ffffff",
                        }}
                    >
                        <Search size={12} color="#71717a" />
                        <input
                            type="text"
                            value={search}
                            onChange={e => setSearch(e.target.value)}
                            placeholder={t("레코드 검색...", "Search records...")}
                            style={{
                                border: "none",
                                outline: "none",
                                background: "transparent",
                                fontSize: 12,
                                width: 130,
                                color: "#09090b",
                            }}
                        />
                        {search && (
                            <button
                                type="button"
                                onClick={() => setSearch("")}
                                style={{border: "none", background: "transparent", padding: 0, cursor: "pointer", color: "#71717a"}}
                            >
                                <X size={11} />
                            </button>
                        )}
                    </div>

                    {/* Sort Dropdown */}
                    <div style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                        <div style={{position: "relative", display: "inline-flex", alignItems: "center"}}>
                            <select
                                value={sortColId}
                                onChange={e => setSortColId(e.target.value)}
                                aria-label={t("정렬 기준", "Sort by")}
                                style={{
                                    appearance: "none",
                                    WebkitAppearance: "none",
                                    height: 28,
                                    padding: "0 24px 0 9px",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 6,
                                    background: "#ffffff",
                                    color: "#27272a",
                                    fontSize: 12,
                                    cursor: "pointer",
                                }}
                            >
                                <option value="">{t("정렬: 기본", "Sort: Default")}</option>
                                {spec.columns.map(c => (
                                    <option key={c.id} value={c.id}>
                                        {t(`정렬: ${c.name}`, `Sort: ${c.name}`)}
                                    </option>
                                ))}
                            </select>
                            <ChevronDown
                                size={12}
                                color="#71717a"
                                style={{position: "absolute", right: 7, pointerEvents: "none"}}
                            />
                        </div>
                        {sortColId && (
                            <button
                                type="button"
                                onClick={() => setSortDir(d => (d === "asc" ? "desc" : "asc"))}
                                title={sortDir === "asc" ? t("오름차순", "Ascending") : t("내림차순", "Descending")}
                                style={{
                                    height: 28,
                                    padding: "0 7px",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 6,
                                    background: "#ffffff",
                                    color: "#09090b",
                                    fontSize: 11,
                                    fontFamily: MONO_FONT,
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                    cursor: "pointer",
                                }}
                            >
                                <ArrowUpDown size={11} />
                                {sortDir.toUpperCase()}
                            </button>
                        )}
                    </div>

                    {/* Table Group By Dropdown */}
                    {activeView === "table" && groupableCols.length > 0 && (
                        <div style={{position: "relative", display: "inline-flex", alignItems: "center"}}>
                            <select
                                value={activeTableGroupCol ? activeTableGroupCol.id : ""}
                                onChange={e => {
                                    setTableGroupByColId(e.target.value);
                                    setCollapsedGroups({});
                                }}
                                aria-label={t("그룹 기준", "Group by")}
                                style={{
                                    appearance: "none",
                                    WebkitAppearance: "none",
                                    height: 28,
                                    padding: "0 24px 0 9px",
                                    border: activeTableGroupCol ? "1px solid #09090b" : "1px solid #e4e4e7",
                                    borderRadius: 6,
                                    background: activeTableGroupCol ? "#f4f4f5" : "#ffffff",
                                    color: "#09090b",
                                    fontSize: 12,
                                    fontWeight: activeTableGroupCol ? 600 : 400,
                                    cursor: "pointer",
                                }}
                            >
                                <option value="">{t("그룹: 없음", "Group: None")}</option>
                                {groupableCols.map(c => (
                                    <option key={c.id} value={c.id}>
                                        {t(`그룹: ${c.name}`, `Group: ${c.name}`)}
                                    </option>
                                ))}
                            </select>
                            <ChevronDown
                                size={12}
                                color="#71717a"
                                style={{position: "absolute", right: 7, pointerEvents: "none"}}
                            />
                        </div>
                    )}

                    {/* Filter Toggle Button */}
                    <button
                        type="button"
                        onClick={() => setFilterOpen(v => !v)}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 10px",
                            border: filterOpen || filters.length > 0 ? "1px solid #09090b" : "1px solid #e4e4e7",
                            borderRadius: 6,
                            background: filterOpen || filters.length > 0 ? "#f4f4f5" : "#ffffff",
                            color: "#09090b",
                            fontSize: 12,
                            fontWeight: filterOpen || filters.length > 0 ? 600 : 500,
                            cursor: "pointer",
                        }}
                    >
                        <Filter size={12} />
                        <span>{t("필터", "Filter")}</span>
                        {filters.length > 0 && (
                            <span
                                style={{
                                    fontSize: 10.5,
                                    fontFamily: MONO_FONT,
                                    padding: "0 5px",
                                    borderRadius: 999,
                                    background: "#09090b",
                                    color: "#ffffff",
                                    lineHeight: "16px",
                                }}
                            >
                                {filters.length}
                            </span>
                        )}
                    </button>

                    {/* CSV Download */}
                    <button
                        type="button"
                        onClick={handleExportCsv}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 10px",
                            border: "1px solid #e4e4e7",
                            borderRadius: 6,
                            background: "#ffffff",
                            color: "#09090b",
                            fontSize: 12,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                        title={t("UTF-8 BOM CSV 내보내기", "Export CSV (UTF-8 BOM)")}
                    >
                        <Download size={12} />
                        <span>CSV</span>
                    </button>

                    {/* CSV Import */}
                    <input
                        ref={csvInputRef}
                        type="file"
                        accept=".csv,text/csv"
                        onChange={handleImportCsvFile}
                        style={{display: "none"}}
                    />
                    <button
                        type="button"
                        onClick={() => csvInputRef.current?.click()}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 10px",
                            border: "1px solid #e4e4e7",
                            borderRadius: 6,
                            background: "#ffffff",
                            color: "#09090b",
                            fontSize: 12,
                            fontWeight: 500,
                            cursor: "pointer",
                        }}
                        title={t("CSV 파일에서 컬럼 및 레코드 가져오기", "Import columns and records from CSV")}
                    >
                        <Upload size={12} />
                        <span>{t("CSV 가져오기", "Import CSV")}</span>
                    </button>

                    {/* + Add Column Popover Trigger */}
                    <div style={{position: "relative"}}>
                        <button
                            type="button"
                            onClick={() => setAddColOpen(v => !v)}
                            style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 5,
                                height: 28,
                                padding: "0 10px",
                                border: addColOpen ? "1px solid #09090b" : "1px solid #e4e4e7",
                                borderRadius: 6,
                                background: "#ffffff",
                                color: "#09090b",
                                fontSize: 12,
                                fontWeight: 500,
                                cursor: "pointer",
                            }}
                        >
                            <Columns3 size={12} />
                            <span>{t("컬럼 추가", "Add Column")}</span>
                        </button>

                        {addColOpen && (
                            <form
                                onSubmit={handleAddColumnSubmit}
                                style={{
                                    position: "absolute",
                                    top: 34,
                                    right: 0,
                                    width: 270,
                                    padding: 14,
                                    background: "#ffffff",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 8,
                                    boxShadow: "0 10px 30px rgba(9, 9, 11, 0.08)",
                                    zIndex: 40,
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 10,
                                }}
                            >
                                <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                    <span style={{fontSize: 12.5, fontWeight: 600, color: "#09090b"}}>
                                        {t("새 컬럼 추가", "Add Column")}
                                    </span>
                                    <button
                                        type="button"
                                        onClick={() => setAddColOpen(false)}
                                        style={{border: "none", background: "transparent", cursor: "pointer", color: "#71717a"}}
                                    >
                                        <X size={13} />
                                    </button>
                                </div>
                                <input
                                    type="text"
                                    value={newColName}
                                    onChange={e => setNewColName(e.target.value)}
                                    placeholder={t("컬럼 이름 (예: 고객사)", "Column name")}
                                    required
                                    style={{
                                        height: 30,
                                        padding: "0 8px",
                                        border: "1px solid #e4e4e7",
                                        borderRadius: 6,
                                        fontSize: 12.5,
                                        color: "#09090b",
                                    }}
                                />
                                <select
                                    value={newColType}
                                    onChange={e => setNewColType(e.target.value as DatabaseColumnType)}
                                    style={{
                                        height: 30,
                                        padding: "0 8px",
                                        border: "1px solid #e4e4e7",
                                        borderRadius: 6,
                                        fontSize: 12.5,
                                        background: "#ffffff",
                                        color: "#09090b",
                                    }}
                                >
                                    {COLUMN_TYPES.map(ct => (
                                        <option key={ct.type} value={ct.type}>
                                            {locale === "en" ? ct.labelEn : ct.labelKo}
                                        </option>
                                    ))}
                                </select>
                                {(newColType === "select" || newColType === "multi_select") && (
                                    <input
                                        type="text"
                                        value={newColOptions}
                                        onChange={e => setNewColOptions(e.target.value)}
                                        placeholder={t("옵션 (쉼표 구분: 높음, 보통, 낮음)", "Options (comma-separated)")}
                                        style={{
                                            height: 30,
                                            padding: "0 8px",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 6,
                                            fontSize: 12,
                                            color: "#09090b",
                                        }}
                                    />
                                )}
                                {newColType === "relation" && (
                                    <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                                        <span style={{fontSize: 11, color: "#71717a", fontWeight: 500}}>
                                            {t("연결할 데이터베이스", "Target Database")}
                                        </span>
                                        <select
                                            value={
                                                newColRelationUnitId ||
                                                workspaceDatabases.find(d => d.id !== unit.id)?.id ||
                                                workspaceDatabases[0]?.id ||
                                                ""
                                            }
                                            onChange={e => setNewColRelationUnitId(e.target.value)}
                                            style={{
                                                height: 30,
                                                padding: "0 8px",
                                                border: "1px solid #e4e4e7",
                                                borderRadius: 6,
                                                fontSize: 12,
                                                background: "#ffffff",
                                                color: "#09090b",
                                            }}
                                        >
                                            {workspaceDatabases.map(d => (
                                                <option key={d.id} value={d.id}>
                                                    {d.title} ({d.id})
                                                </option>
                                            ))}
                                        </select>
                                    </div>
                                )}
                                {newColType === "rollup" && (
                                    <div style={{display: "flex", flexDirection: "column", gap: 8}}>
                                        {relationColumns.length === 0 ? (
                                            <span style={{fontSize: 11.5, color: "#71717a"}}>
                                                {t(
                                                    "먼저 Relation 컬럼을 하나 이상 추가해 주세요.",
                                                    "Add a Relation column first to configure a Rollup.",
                                                )}
                                            </span>
                                        ) : (
                                            <>
                                                <div style={{display: "flex", flexDirection: "column", gap: 3}}>
                                                    <span style={{fontSize: 11, color: "#71717a", fontWeight: 500}}>
                                                        {t("기준 Relation 컬럼", "Relation Column")}
                                                    </span>
                                                    <select
                                                        value={newColRollupRelColId || relationColumns[0]?.id || ""}
                                                        onChange={e => {
                                                            setNewColRollupRelColId(e.target.value);
                                                            setNewColRollupTargetColId("");
                                                        }}
                                                        style={{
                                                            height: 30,
                                                            padding: "0 8px",
                                                            border: "1px solid #e4e4e7",
                                                            borderRadius: 6,
                                                            fontSize: 12,
                                                            background: "#ffffff",
                                                            color: "#09090b",
                                                        }}
                                                    >
                                                        {relationColumns.map(rc => (
                                                            <option key={rc.id} value={rc.id}>
                                                                {rc.name}
                                                            </option>
                                                        ))}
                                                    </select>
                                                </div>
                                                <div style={{display: "flex", flexDirection: "column", gap: 3}}>
                                                    <span style={{fontSize: 11, color: "#71717a", fontWeight: 500}}>
                                                        {t("집계 대상 컬럼", "Target Column")}
                                                    </span>
                                                    <select
                                                        value={
                                                            newColRollupTargetColId ||
                                                            selectedRollupTargetCols.find(c => c.type === "number")?.id ||
                                                            selectedRollupTargetCols[0]?.id ||
                                                            ""
                                                        }
                                                        onChange={e => setNewColRollupTargetColId(e.target.value)}
                                                        style={{
                                                            height: 30,
                                                            padding: "0 8px",
                                                            border: "1px solid #e4e4e7",
                                                            borderRadius: 6,
                                                            fontSize: 12,
                                                            background: "#ffffff",
                                                            color: "#09090b",
                                                        }}
                                                    >
                                                        {selectedRollupTargetCols.map(tc => (
                                                            <option key={tc.id} value={tc.id}>
                                                                {tc.name} ({tc.type})
                                                            </option>
                                                        ))}
                                                    </select>
                                                </div>
                                                <div style={{display: "flex", flexDirection: "column", gap: 3}}>
                                                    <span style={{fontSize: 11, color: "#71717a", fontWeight: 500}}>
                                                        {t("집계 방식", "Aggregation")}
                                                    </span>
                                                    <select
                                                        value={newColRollupAgg}
                                                        onChange={e =>
                                                            setNewColRollupAgg(e.target.value as "count" | "sum" | "avg")
                                                        }
                                                        style={{
                                                            height: 30,
                                                            padding: "0 8px",
                                                            border: "1px solid #e4e4e7",
                                                            borderRadius: 6,
                                                            fontSize: 12,
                                                            background: "#ffffff",
                                                            color: "#09090b",
                                                        }}
                                                    >
                                                        <option value="count">{t("건수 (count)", "Count")}</option>
                                                        <option value="sum">{t("합계 (sum)", "Sum")}</option>
                                                        <option value="avg">{t("평균 (avg)", "Average")}</option>
                                                    </select>
                                                </div>
                                            </>
                                        )}
                                    </div>
                                )}
                                <button
                                    type="submit"
                                    style={{
                                        height: 30,
                                        border: "1px solid #09090b",
                                        borderRadius: 6,
                                        background: "#09090b",
                                        color: "#ffffff",
                                        fontSize: 12,
                                        fontWeight: 600,
                                        cursor: "pointer",
                                    }}
                                >
                                    {t("컬럼 생성", "Create Column")}
                                </button>
                            </form>
                        )}
                    </div>

                    {/* + Add Record Primary Button */}
                    <button
                        type="button"
                        onClick={() => handleAddRecord()}
                        style={{
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 5,
                            height: 28,
                            padding: "0 11px",
                            border: "1px solid #09090b",
                            borderRadius: 6,
                            background: "#09090b",
                            color: "#ffffff",
                            fontSize: 12,
                            fontWeight: 600,
                            cursor: "pointer",
                        }}
                    >
                        <Plus size={12} />
                        <span>{t("레코드 추가", "New Record")}</span>
                    </button>
                </div>
            </div>

            {/* Visual Filter Builder & Saved View Bar */}
            {(filterOpen || filters.length > 0 || saveViewOpen) && (
                <div
                    style={{
                        padding: "8px 18px",
                        background: "#fafafa",
                        borderBottom: "1px solid #e4e4e7",
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 10,
                        flexWrap: "wrap",
                        flexShrink: 0,
                    }}
                >
                    <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                        {filters.map((f, idx) => {
                            const col = spec.columns.find(c => c.id === f.colId);
                            const opMeta = FILTER_OPS.find(o => o.op === f.op);
                            return (
                                <span
                                    key={`${f.colId}-${f.op}-${idx}`}
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 5,
                                        height: 24,
                                        padding: "0 8px",
                                        borderRadius: 999,
                                        border: "1px solid #e4e4e7",
                                        background: "#ffffff",
                                        color: "#09090b",
                                        fontSize: 11.5,
                                    }}
                                >
                                    <span style={{fontWeight: 600}}>{col?.name ?? f.colId}</span>
                                    <span style={{color: "#71717a", fontFamily: MONO_FONT, fontSize: 10.5}}>
                                        {locale === "en" ? opMeta?.labelEn ?? f.op : opMeta?.labelKo ?? f.op}
                                    </span>
                                    <span style={{fontFamily: MONO_FONT}}>{String(f.value)}</span>
                                    <button
                                        type="button"
                                        onClick={() => handleRemoveFilter(idx)}
                                        style={{
                                            border: "none",
                                            background: "transparent",
                                            padding: 0,
                                            cursor: "pointer",
                                            color: "#71717a",
                                            display: "inline-flex",
                                        }}
                                        title={t("필터 제거", "Remove filter")}
                                    >
                                        <X size={11} />
                                    </button>
                                </span>
                            );
                        })}

                        {filterOpen && (
                            <form
                                onSubmit={handleAddFilter}
                                style={{display: "inline-flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}
                            >
                                <div style={{position: "relative", display: "inline-flex", alignItems: "center"}}>
                                    <select
                                        value={draftFilterColId || spec.columns[0]?.id || ""}
                                        onChange={e => setDraftFilterColId(e.target.value)}
                                        aria-label={t("필터 컬럼", "Filter column")}
                                        style={{
                                            appearance: "none",
                                            WebkitAppearance: "none",
                                            height: 26,
                                            padding: "0 22px 0 8px",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 6,
                                            background: "#ffffff",
                                            color: "#09090b",
                                            fontSize: 11.5,
                                            cursor: "pointer",
                                        }}
                                    >
                                        {spec.columns.map(c => (
                                            <option key={c.id} value={c.id}>
                                                {c.name}
                                            </option>
                                        ))}
                                    </select>
                                    <ChevronDown
                                        size={11}
                                        color="#71717a"
                                        style={{position: "absolute", right: 6, pointerEvents: "none"}}
                                    />
                                </div>
                                <div style={{position: "relative", display: "inline-flex", alignItems: "center"}}>
                                    <select
                                        value={draftFilterOp}
                                        onChange={e => setDraftFilterOp(e.target.value as FilterOp)}
                                        aria-label={t("필터 연산자", "Filter operator")}
                                        style={{
                                            appearance: "none",
                                            WebkitAppearance: "none",
                                            height: 26,
                                            padding: "0 22px 0 8px",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 6,
                                            background: "#ffffff",
                                            color: "#09090b",
                                            fontSize: 11.5,
                                            cursor: "pointer",
                                        }}
                                    >
                                        {FILTER_OPS.map(o => (
                                            <option key={o.op} value={o.op}>
                                                {locale === "en" ? o.labelEn : o.labelKo}
                                            </option>
                                        ))}
                                    </select>
                                    <ChevronDown
                                        size={11}
                                        color="#71717a"
                                        style={{position: "absolute", right: 6, pointerEvents: "none"}}
                                    />
                                </div>
                                <input
                                    type="text"
                                    value={draftFilterVal}
                                    onChange={e => setDraftFilterVal(e.target.value)}
                                    placeholder={t("비교 값...", "Value...")}
                                    style={{
                                        height: 26,
                                        width: 120,
                                        padding: "0 8px",
                                        border: "1px solid #e4e4e7",
                                        borderRadius: 6,
                                        background: "#ffffff",
                                        color: "#09090b",
                                        fontSize: 11.5,
                                        outline: "none",
                                    }}
                                />
                                <button
                                    type="submit"
                                    style={{
                                        display: "inline-flex",
                                        alignItems: "center",
                                        gap: 4,
                                        height: 26,
                                        padding: "0 9px",
                                        border: "1px solid #e4e4e7",
                                        borderRadius: 6,
                                        background: "#ffffff",
                                        color: "#09090b",
                                        fontSize: 11.5,
                                        fontWeight: 600,
                                        cursor: "pointer",
                                    }}
                                >
                                    <Plus size={11} />
                                    <span>{t("필터 추가", "Add Filter")}</span>
                                </button>
                                {filters.length > 0 && (
                                    <button
                                        type="button"
                                        onClick={() => setFilters([])}
                                        style={{
                                            height: 26,
                                            padding: "0 8px",
                                            border: "none",
                                            background: "transparent",
                                            color: "#71717a",
                                            fontSize: 11.5,
                                            cursor: "pointer",
                                        }}
                                    >
                                        {t("초기화", "Clear")}
                                    </button>
                                )}
                            </form>
                        )}
                    </div>

                    {/* Save Current View Controls */}
                    <div style={{display: "flex", alignItems: "center", gap: 6}}>
                        {saveViewOpen ? (
                            <form
                                onSubmit={handleSaveCurrentView}
                                style={{display: "inline-flex", alignItems: "center", gap: 6}}
                            >
                                <input
                                    type="text"
                                    autoFocus
                                    value={newViewName}
                                    onChange={e => setNewViewName(e.target.value)}
                                    placeholder={t("뷰 이름 (예: 진행 중 과제)", "View name...")}
                                    style={{
                                        height: 26,
                                        width: 150,
                                        padding: "0 8px",
                                        border: "1px solid #09090b",
                                        borderRadius: 6,
                                        background: "#ffffff",
                                        color: "#09090b",
                                        fontSize: 11.5,
                                        outline: "none",
                                    }}
                                />
                                <button
                                    type="submit"
                                    style={{
                                        height: 26,
                                        padding: "0 10px",
                                        border: "1px solid #09090b",
                                        borderRadius: 6,
                                        background: "#09090b",
                                        color: "#ffffff",
                                        fontSize: 11.5,
                                        fontWeight: 600,
                                        cursor: "pointer",
                                    }}
                                >
                                    {t("저장", "Save")}
                                </button>
                                <button
                                    type="button"
                                    onClick={() => setSaveViewOpen(false)}
                                    style={{
                                        border: "none",
                                        background: "transparent",
                                        color: "#71717a",
                                        cursor: "pointer",
                                        padding: 2,
                                        display: "inline-flex",
                                    }}
                                >
                                    <X size={13} />
                                </button>
                            </form>
                        ) : (
                            <button
                                type="button"
                                onClick={() => setSaveViewOpen(true)}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    height: 26,
                                    padding: "0 9px",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 6,
                                    background: "#ffffff",
                                    color: "#09090b",
                                    fontSize: 11.5,
                                    fontWeight: 600,
                                    cursor: "pointer",
                                }}
                            >
                                <Bookmark size={11} />
                                <span>{t("현재 뷰 저장", "Save View")}</span>
                            </button>
                        )}
                    </div>
                </div>
            )}

            {/* CSV Import Summary Banner */}
            {importNotice && (
                <div
                    role="status"
                    style={{
                        padding: "7px 18px",
                        background: "#fafafa",
                        borderBottom: "1px solid #e4e4e7",
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 10,
                        flexShrink: 0,
                    }}
                >
                    <div style={{display: "inline-flex", alignItems: "center", gap: 8, fontSize: 12, color: "#09090b"}}>
                        <span
                            style={{
                                width: 6,
                                height: 6,
                                borderRadius: 999,
                                background: "#10b981",
                                flexShrink: 0,
                            }}
                        />
                        <span style={{fontWeight: 600}}>
                            {t(
                                `${importNotice.records}개 레코드 · ${importNotice.columns}개 컬럼 가져옴`,
                                `Imported ${importNotice.records} records · ${importNotice.columns} columns`,
                            )}
                        </span>
                    </div>
                    <button
                        type="button"
                        onClick={() => setImportNotice(null)}
                        style={{
                            border: "none",
                            background: "transparent",
                            color: "#71717a",
                            cursor: "pointer",
                            padding: 2,
                            display: "inline-flex",
                        }}
                        title={t("닫기", "Dismiss")}
                    >
                        <X size={12} />
                    </button>
                </div>
            )}

            {/* Main Viewport + Optional Side Drawer */}
            <div style={{flex: 1, minHeight: 0, display: "flex", overflow: "hidden", background: "#ffffff"}}>
                <div style={{flex: 1, minWidth: 0, overflow: "auto", padding: "22px 24px 40px"}}>
                    {/* Compact Borderless Editorial Heading */}
                    <div
                        style={{
                            display: "flex",
                            alignItems: "flex-end",
                            justifyContent: "space-between",
                            gap: 16,
                            marginBottom: 16,
                        }}
                    >
                        <div style={{minWidth: 0, flex: 1}}>
                            <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                <Database size={16} color="#52525b" style={{flexShrink: 0}} />
                                <input
                                    type="text"
                                    value={spec.title}
                                    onChange={e => {
                                        db.setHeader({title: e.target.value});
                                        refresh();
                                    }}
                                    style={{
                                        width: "100%",
                                        maxWidth: 480,
                                        border: "none",
                                        outline: "none",
                                        background: "transparent",
                                        fontSize: 20,
                                        fontWeight: 700,
                                        letterSpacing: "-0.02em",
                                        color: "#09090b",
                                        padding: 0,
                                    }}
                                />
                            </div>
                            <input
                                type="text"
                                value={spec.description}
                                onChange={e => {
                                    db.setHeader({description: e.target.value});
                                    refresh();
                                }}
                                style={{
                                    width: "100%",
                                    maxWidth: 640,
                                    border: "none",
                                    outline: "none",
                                    background: "transparent",
                                    fontSize: 12.5,
                                    color: "#71717a",
                                    padding: 0,
                                    marginTop: 4,
                                    display: "block",
                                }}
                            />
                        </div>
                        <span
                            style={{
                                fontSize: 10.5,
                                fontFamily: MONO_FONT,
                                padding: "3px 8px",
                                borderRadius: 999,
                                border: "1px solid #e4e4e7",
                                background: "#fafafa",
                                color: "#71717a",
                                flexShrink: 0,
                            }}
                        >
                            CRDT Bases v2
                        </span>
                    </div>
                    {/* Empty state helper when 0 records exist */}
                    {spec.records.length === 0 && (
                        <div
                            style={{
                                marginBottom: 14,
                                padding: "14px 16px",
                                borderRadius: 8,
                                border: "1px dashed #d4d4d8",
                                background: "#ffffff",
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "space-between",
                                gap: 12,
                            }}
                        >
                            <span style={{fontSize: 12.5, color: "#52525b"}}>
                                {t(
                                    "아직 레코드가 없습니다. 직접 추가하거나 샘플 로드맵 데이터를 채울 수 있습니다.",
                                    "No records yet. Add one manually or populate sample roadmap records.",
                                )}
                            </span>
                            <button
                                type="button"
                                onClick={() => {
                                    db.seedSampleRecords();
                                    refresh();
                                }}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 5,
                                    height: 28,
                                    padding: "0 10px",
                                    borderRadius: 6,
                                    border: "1px solid #e4e4e7",
                                    background: "#fafafa",
                                    color: "#09090b",
                                    fontSize: 12,
                                    fontWeight: 600,
                                    cursor: "pointer",
                                }}
                            >
                                <Sparkles size={12} />
                                <span>{t("샘플 6건 채우기", "Seed 6 Samples")}</span>
                            </button>
                        </div>
                    )}

                    {/* ── 1. TABLE VIEW ── */}
                    {activeView === "table" && (() => {
                        const renderTableRow = (rec: DatabaseRecord, rowIdx: number) => {
                            const selected = rec.id === selectedRecordId;
                            return (
                                <tr
                                    key={rec.id}
                                    onClick={() => setSelectedRecordId(rec.id)}
                                    style={{
                                        borderBottom: "1px solid #e4e4e7",
                                        background: selected ? "#f4f4f5" : "#ffffff",
                                        cursor: "pointer",
                                    }}
                                >
                                    <td
                                        style={{
                                            padding: "4px 6px",
                                            textAlign: "center",
                                            fontSize: 11,
                                            fontFamily: MONO_FONT,
                                            color: selected ? "#09090b" : "#a1a1aa",
                                            borderRight: "1px solid #e4e4e7",
                                            fontWeight: selected ? 700 : 500,
                                        }}
                                        title={t("클릭하여 레코드 상세 열기", "Click to open record drawer")}
                                    >
                                        {rowIdx + 1}
                                    </td>
                                    {spec.columns.map(col => (
                                        <td
                                            key={col.id}
                                            style={{
                                                padding: "4px 6px",
                                                borderRight: "1px solid #e4e4e7",
                                                verticalAlign: "middle",
                                            }}
                                        >
                                            {renderInlineCell(rec, col)}
                                        </td>
                                    ))}
                                    <td
                                        style={{padding: "4px 6px", textAlign: "center"}}
                                        onClick={e => e.stopPropagation()}
                                    >
                                        <button
                                            type="button"
                                            onClick={() => handleDeleteRecord(rec.id)}
                                            title={t("레코드 삭제", "Delete record")}
                                            style={{
                                                border: "none",
                                                background: "transparent",
                                                color: "#a1a1aa",
                                                cursor: "pointer",
                                                padding: 4,
                                                display: "inline-flex",
                                            }}
                                        >
                                            <Trash2 size={13} />
                                        </button>
                                    </td>
                                </tr>
                            );
                        };

                        return (
                        <div
                            style={{
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                borderRadius: 8,
                                overflowX: "auto",
                                userSelect: colResize ? "none" : undefined,
                            }}
                        >
                            <table
                                style={{
                                    width: "100%",
                                    borderCollapse: "collapse",
                                    tableLayout: "fixed",
                                    minWidth: Math.max(680, spec.columns.reduce((sum, c) => sum + getColWidth(c), 92)),
                                }}
                            >
                                <thead>
                                    <tr style={{background: "#fafafa", borderBottom: "1px solid #e4e4e7"}}>
                                        <th
                                            style={{
                                                width: 44,
                                                padding: "8px 6px",
                                                textAlign: "center",
                                                fontSize: 11,
                                                fontFamily: MONO_FONT,
                                                color: "#71717a",
                                                borderRight: "1px solid #e4e4e7",
                                                fontWeight: 600,
                                            }}
                                        >
                                            #
                                        </th>
                                        {spec.columns.map(col => {
                                            const isResizingThis = colResize?.colId === col.id;
                                            return (
                                                <th
                                                    key={col.id}
                                                    style={{
                                                        position: "relative",
                                                        width: getColWidth(col),
                                                        padding: "8px 10px",
                                                        textAlign: col.type === "number" ? "right" : "left",
                                                        fontSize: 12,
                                                        fontWeight: 600,
                                                        color: "#3f3f46",
                                                        borderRight: "1px solid #e4e4e7",
                                                    }}
                                                >
                                                    <div
                                                        style={{
                                                            display: "flex",
                                                            flexDirection: col.type === "number" ? "row-reverse" : "row",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            gap: 6,
                                                        }}
                                                    >
                                                        <span style={{overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap"}}>
                                                            {col.name}
                                                        </span>
                                                        <span
                                                            style={{
                                                                fontSize: 10,
                                                                fontFamily: MONO_FONT,
                                                                color: "#a1a1aa",
                                                                fontWeight: 500,
                                                                flexShrink: 0,
                                                            }}
                                                        >
                                                            {col.type}
                                                        </span>
                                                    </div>
                                                    {/* 5px right-edge drag-resize handle */}
                                                    <div
                                                        role="separator"
                                                        aria-orientation="vertical"
                                                        aria-label={t(`${col.name} 컬럼 너비 조절`, `Resize ${col.name} column`)}
                                                        onPointerDown={e => {
                                                            e.stopPropagation();
                                                            e.preventDefault();
                                                            const startWidth = col.width ?? 160;
                                                            setColResize({
                                                                colId: col.id,
                                                                startX: e.clientX,
                                                                startWidth,
                                                                currentWidth: startWidth,
                                                            });
                                                        }}
                                                        style={{
                                                            position: "absolute",
                                                            top: 0,
                                                            right: 0,
                                                            bottom: 0,
                                                            width: 5,
                                                            cursor: "col-resize",
                                                            userSelect: "none",
                                                            touchAction: "none",
                                                            background: isResizingThis ? "#09090b" : "transparent",
                                                            transition: "background-color 0.12s ease",
                                                        }}
                                                    />
                                                </th>
                                            );
                                        })}
                                        <th
                                            style={{
                                                width: 48,
                                                padding: "8px 6px",
                                                textAlign: "center",
                                                fontSize: 11,
                                                color: "#71717a",
                                            }}
                                        />
                                    </tr>
                                </thead>
                                <tbody>
                                    {tableGroups && activeTableGroupCol
                                        ? tableGroups.map(group => {
                                              const isCollapsed = Boolean(collapsedGroups[group.key]);
                                              const pill =
                                                  activeTableGroupCol.type === "select" && !group.isUnassigned
                                                      ? statusPillStyle(group.label)
                                                      : null;
                                              return (
                                                  <Fragment key={group.key}>
                                                      <tr
                                                          onClick={() =>
                                                              setCollapsedGroups(prev => ({
                                                                  ...prev,
                                                                  [group.key]: !prev[group.key],
                                                              }))
                                                          }
                                                          style={{
                                                              background: "#fafafa",
                                                              borderBottom: "1px solid #e4e4e7",
                                                              cursor: "pointer",
                                                              userSelect: "none",
                                                          }}
                                                      >
                                                          <td colSpan={spec.columns.length + 2} style={{padding: "7px 12px"}}>
                                                              <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                                                  {isCollapsed ? (
                                                                      <ChevronRight size={13} color="#52525b" />
                                                                  ) : (
                                                                      <ChevronDown size={13} color="#52525b" />
                                                                  )}
                                                                  {pill ? (
                                                                      <span
                                                                          style={{
                                                                              display: "inline-flex",
                                                                              alignItems: "center",
                                                                              gap: 5,
                                                                              fontSize: 11.5,
                                                                              fontWeight: 600,
                                                                              padding: "2px 9px",
                                                                              borderRadius: 999,
                                                                              border: `1px solid ${pill.borderColor}`,
                                                                              background: pill.background,
                                                                              color: pill.color,
                                                                          }}
                                                                      >
                                                                          <span
                                                                              style={{
                                                                                  width: 6,
                                                                                  height: 6,
                                                                                  borderRadius: 999,
                                                                                  background: pill.dot,
                                                                              }}
                                                                          />
                                                                          {group.label}
                                                                      </span>
                                                                  ) : activeTableGroupCol.type === "person" && !group.isUnassigned ? (
                                                                      <span
                                                                          style={{
                                                                              display: "inline-flex",
                                                                              alignItems: "center",
                                                                              gap: 6,
                                                                              fontSize: 12,
                                                                              fontWeight: 600,
                                                                              color: "#09090b",
                                                                          }}
                                                                      >
                                                                          <span
                                                                              style={{
                                                                                  width: 18,
                                                                                  height: 18,
                                                                                  borderRadius: 999,
                                                                                  background: "#09090b",
                                                                                  color: "#ffffff",
                                                                                  fontSize: 9.5,
                                                                                  fontWeight: 600,
                                                                                  display: "inline-flex",
                                                                                  alignItems: "center",
                                                                                  justifyContent: "center",
                                                                              }}
                                                                          >
                                                                              {personInitial(group.label)}
                                                                          </span>
                                                                          {group.label}
                                                                      </span>
                                                                  ) : (
                                                                      <span
                                                                          style={{
                                                                              fontSize: 12,
                                                                              fontWeight: 600,
                                                                              color: "#71717a",
                                                                          }}
                                                                      >
                                                                          {group.label}
                                                                      </span>
                                                                  )}
                                                                  <span
                                                                      style={{
                                                                          fontSize: 11,
                                                                          fontFamily: MONO_FONT,
                                                                          padding: "1px 7px",
                                                                          borderRadius: 999,
                                                                          border: "1px solid #e4e4e7",
                                                                          background: "#ffffff",
                                                                          color: "#52525b",
                                                                      }}
                                                                  >
                                                                      {group.items.length}
                                                                  </span>
                                                              </div>
                                                          </td>
                                                      </tr>
                                                      {!isCollapsed &&
                                                          group.items.map((rec, idx) => renderTableRow(rec, idx))}
                                                  </Fragment>
                                              );
                                          })
                                        : records.map((rec, rowIdx) => renderTableRow(rec, rowIdx))}
                                </tbody>
                                <tfoot>
                                    <tr style={{background: "#fafafa", borderTop: "1px solid #e4e4e7"}}>
                                        <td
                                            style={{
                                                padding: "6px 6px",
                                                textAlign: "center",
                                                color: "#71717a",
                                                borderRight: "1px solid #e4e4e7",
                                            }}
                                            title={t("컬럼 요약", "Column Summary")}
                                        >
                                            <Sigma size={12} />
                                        </td>
                                        {spec.columns.map(col => {
                                            const mode = summaryModes[col.id] ?? defaultSummaryMetric(col);
                                            const stat = columnSummaries[col.id];
                                            let formatted = "—";
                                            if (stat && mode === "count") {
                                                formatted =
                                                    col.id === titleCol?.id
                                                        ? t(`${stat.count}건`, `${stat.count}`)
                                                        : t(`${stat.nonEmpty}건`, `${stat.nonEmpty}`);
                                            } else if (stat && mode === "sum") {
                                                formatted = stat.sum !== null ? stat.sum.toLocaleString("ko-KR") : "—";
                                            } else if (stat && mode === "avg") {
                                                formatted = stat.avg !== null ? stat.avg.toLocaleString("ko-KR") : "—";
                                            } else if (stat && mode === "donePct") {
                                                const pct = col.type === "checkbox" ? stat.checkedPct : stat.donePct;
                                                formatted = pct !== null ? `${pct}%` : "—";
                                            }

                                            const isNumericCol =
                                                col.type === "number" || col.type === "rating" || col.type === "rollup";
                                            const isStatusCol = col.type === "select" || col.type === "checkbox";

                                            return (
                                                <td
                                                    key={col.id}
                                                    style={{
                                                        padding: "6px 8px",
                                                        borderRight: "1px solid #e4e4e7",
                                                        verticalAlign: "middle",
                                                    }}
                                                >
                                                    <div
                                                        style={{
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "space-between",
                                                            gap: 6,
                                                        }}
                                                    >
                                                        <div style={{position: "relative", display: "inline-flex", alignItems: "center"}}>
                                                            <select
                                                                value={mode}
                                                                onChange={e =>
                                                                    setSummaryModes(prev => ({
                                                                        ...prev,
                                                                        [col.id]: e.target.value as SummaryMetric,
                                                                    }))
                                                                }
                                                                aria-label={t(`${col.name} 요약 지표`, `${col.name} summary metric`)}
                                                                style={{
                                                                    appearance: "none",
                                                                    WebkitAppearance: "none",
                                                                    height: 20,
                                                                    padding: "0 16px 0 4px",
                                                                    border: "1px solid transparent",
                                                                    borderRadius: 4,
                                                                    background: "transparent",
                                                                    color: "#71717a",
                                                                    fontSize: 10.5,
                                                                    fontWeight: 500,
                                                                    cursor: "pointer",
                                                                }}
                                                            >
                                                                <option value="none">{t("요약", "None")}</option>
                                                                <option value="count">{t("건수", "Count")}</option>
                                                                {isNumericCol && <option value="sum">{t("합계", "Sum")}</option>}
                                                                {isNumericCol && <option value="avg">{t("평균", "Avg")}</option>}
                                                                {isStatusCol && <option value="donePct">{t("완료율", "Done %")}</option>}
                                                            </select>
                                                            <ChevronDown
                                                                size={10}
                                                                color="#a1a1aa"
                                                                style={{position: "absolute", right: 3, pointerEvents: "none"}}
                                                            />
                                                        </div>
                                                        <span
                                                            style={{
                                                                fontFamily: MONO_FONT,
                                                                fontSize: 11.5,
                                                                fontWeight: mode === "none" ? 400 : 600,
                                                                fontVariantNumeric: "tabular-nums",
                                                                color: mode === "none" ? "#a1a1aa" : "#09090b",
                                                                whiteSpace: "nowrap",
                                                            }}
                                                        >
                                                            {mode === "none" ? "—" : formatted}
                                                        </span>
                                                    </div>
                                                </td>
                                            );
                                        })}
                                        <td style={{padding: "6px 6px"}} />
                                    </tr>
                                </tfoot>
                            </table>

                            <button
                                type="button"
                                onClick={() => handleAddRecord()}
                                style={{
                                    width: "100%",
                                    height: 36,
                                    padding: "0 14px",
                                    border: "none",
                                    background: "#fafafa",
                                    color: "#52525b",
                                    fontSize: 12,
                                    fontWeight: 500,
                                    display: "flex",
                                    alignItems: "center",
                                    gap: 6,
                                    cursor: "pointer",
                                }}
                            >
                                <Plus size={13} />
                                <span>{t("새 레코드 추가", "New record")}</span>
                            </button>
                        </div>
                        );
                    })()}

                    {/* ── 2. KANBAN VIEW ── */}
                    {activeView === "kanban" && (
                        <div
                            style={{
                                display: "grid",
                                gridTemplateColumns: `repeat(${Math.max(1, kanbanLanes.length)}, minmax(240px, 1fr))`,
                                gap: 12,
                                alignItems: "start",
                            }}
                        >
                            {kanbanLanes.map(lane => {
                                const pill = statusPillStyle(lane.stage);
                                const isKnownStage = selectCol?.options?.includes(lane.stage) ?? false;
                                const isDropTarget = dragOverLane === lane.stage && Boolean(draggingRecordId);
                                return (
                                    <div
                                        key={lane.stage}
                                        onDragOver={e => {
                                            if (!selectCol) return;
                                            e.preventDefault();
                                            e.dataTransfer.dropEffect = "move";
                                            if (dragOverLane !== lane.stage) setDragOverLane(lane.stage);
                                        }}
                                        onDragLeave={e => {
                                            if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
                                                setDragOverLane(prev => (prev === lane.stage ? null : prev));
                                            }
                                        }}
                                        onDrop={e => {
                                            e.preventDefault();
                                            const recId = e.dataTransfer.getData("text/plain") || draggingRecordId;
                                            setDragOverLane(null);
                                            setDraggingRecordId(null);
                                            if (!recId || !selectCol) return;
                                            handleUpdateCell(recId, selectCol.id, lane.isUnassigned ? "" : lane.stage);
                                        }}
                                        style={{
                                            background: isDropTarget ? "#f4f4f5" : "#fafafa",
                                            border: isDropTarget ? "1.5px dashed #09090b" : "1px solid #e4e4e7",
                                            borderRadius: 10,
                                            padding: 10,
                                            display: "flex",
                                            flexDirection: "column",
                                            gap: 8,
                                            transition: "border-color 0.12s ease, background-color 0.12s ease",
                                        }}
                                    >
                                        <div
                                            style={{
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "space-between",
                                                padding: "2px 4px 6px",
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                <span
                                                    style={{
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        gap: 5,
                                                        fontSize: 11.5,
                                                        fontWeight: 600,
                                                        padding: "2px 8px",
                                                        borderRadius: 999,
                                                        border: `1px solid ${pill.borderColor}`,
                                                        background: pill.background,
                                                        color: pill.color,
                                                    }}
                                                >
                                                    <span
                                                        style={{
                                                            width: 6,
                                                            height: 6,
                                                            borderRadius: 999,
                                                            background: pill.dot,
                                                        }}
                                                    />
                                                    {lane.stage}
                                                </span>
                                                <span style={{fontSize: 11, fontFamily: MONO_FONT, color: "#71717a"}}>
                                                    {lane.items.length}
                                                </span>
                                            </div>
                                            {selectCol && isKnownStage && (
                                                <button
                                                    type="button"
                                                    onClick={() => handleAddRecord({[selectCol.id]: lane.stage})}
                                                    title={t("이 단계에 카드 추가", "Add card to stage")}
                                                    style={{
                                                        border: "1px solid #e4e4e7",
                                                        borderRadius: 4,
                                                        background: "#fafafa",
                                                        color: "#09090b",
                                                        width: 22,
                                                        height: 22,
                                                        display: "inline-flex",
                                                        alignItems: "center",
                                                        justifyContent: "center",
                                                        cursor: "pointer",
                                                    }}
                                                >
                                                    <Plus size={12} />
                                                </button>
                                            )}
                                        </div>

                                        {lane.items.map(rec => {
                                            const title = titleCol ? String(rec.values[titleCol.id] ?? "") : rec.id;
                                            const owner = personCol ? String(rec.values[personCol.id] ?? "") : "";
                                            const sDate = startDateCol ? String(rec.values[startDateCol.id] ?? "") : "";
                                            const eDate = endDateCol ? String(rec.values[endDateCol.id] ?? "") : "";
                                            const score = ratingCol ? Number(rec.values[ratingCol.id] ?? 0) : 0;
                                            const budget = numberCol ? rec.values[numberCol.id] : undefined;
                                            const selected = rec.id === selectedRecordId;
                                            const isDragging = draggingRecordId === rec.id;
                                            return (
                                                <div
                                                    key={rec.id}
                                                    draggable={Boolean(selectCol)}
                                                    onDragStart={e => {
                                                        e.dataTransfer.setData("text/plain", rec.id);
                                                        e.dataTransfer.effectAllowed = "move";
                                                        setDraggingRecordId(rec.id);
                                                    }}
                                                    onDragEnd={() => {
                                                        setDraggingRecordId(null);
                                                        setDragOverLane(null);
                                                    }}
                                                    onClick={() => setSelectedRecordId(rec.id)}
                                                    style={{
                                                        padding: 10,
                                                        borderRadius: 6,
                                                        border: selected ? "1px solid #09090b" : "1px solid #e4e4e7",
                                                        background: selected ? "#fafafa" : "#ffffff",
                                                        opacity: isDragging ? 0.45 : 1,
                                                        cursor: selectCol ? "grab" : "pointer",
                                                        display: "flex",
                                                        flexDirection: "column",
                                                        gap: 8,
                                                    }}
                                                >
                                                    <div style={{fontSize: 13, fontWeight: 600, color: "#09090b", lineHeight: 1.4}}>
                                                        {title || t("(제목 없음)", "(Untitled)")}
                                                    </div>

                                                    <div style={{display: "flex", flexWrap: "wrap", gap: 6, alignItems: "center", fontSize: 11.5, color: "#52525b"}}>
                                                        {owner && (
                                                            <span style={{display: "inline-flex", alignItems: "center", gap: 4}}>
                                                                <span
                                                                    style={{
                                                                        width: 18,
                                                                        height: 18,
                                                                        borderRadius: 999,
                                                                        background: "#09090b",
                                                                        color: "#ffffff",
                                                                        fontSize: 9.5,
                                                                        fontWeight: 600,
                                                                        display: "inline-flex",
                                                                        alignItems: "center",
                                                                        justifyContent: "center",
                                                                    }}
                                                                >
                                                                    {personInitial(owner)}
                                                                </span>
                                                                {owner}
                                                            </span>
                                                        )}
                                                        {(sDate || eDate) && (
                                                            <span style={{fontFamily: MONO_FONT, fontSize: 11, color: "#71717a"}}>
                                                                {sDate && eDate && sDate !== eDate ? `${sDate.slice(5)} → ${eDate.slice(5)}` : (eDate || sDate)}
                                                            </span>
                                                        )}
                                                    </div>

                                                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6}}>
                                                        <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                                            {ratingCol && (
                                                                <span style={{display: "inline-flex", gap: 1, color: "#09090b"}}>
                                                                    {[1, 2, 3, 4, 5].map(n => (
                                                                        <Star
                                                                            key={n}
                                                                            size={10}
                                                                            color={n <= score ? "#09090b" : "#d4d4d8"}
                                                                            fill={n <= score ? "#09090b" : "none"}
                                                                        />
                                                                    ))}
                                                                </span>
                                                            )}
                                                            {budget !== undefined && budget !== null && budget !== "" && (
                                                                <span style={{fontFamily: MONO_FONT, fontSize: 11, color: "#52525b"}}>
                                                                    {Number(budget).toLocaleString()}
                                                                </span>
                                                            )}
                                                        </div>

                                                        {selectCol && (
                                                            <div
                                                                style={{position: "relative", display: "inline-flex", alignItems: "center"}}
                                                                onClick={e => e.stopPropagation()}
                                                            >
                                                                <select
                                                                    value={String(rec.values[selectCol.id] ?? "")}
                                                                    onChange={e => handleUpdateCell(rec.id, selectCol.id, e.target.value)}
                                                                    aria-label={t("단계 이동", "Move stage")}
                                                                    style={{
                                                                        appearance: "none",
                                                                        WebkitAppearance: "none",
                                                                        height: 22,
                                                                        padding: "0 20px 0 8px",
                                                                        border: "1px solid #e4e4e7",
                                                                        borderRadius: 5,
                                                                        background: "#fafafa",
                                                                        color: "#3f3f46",
                                                                        fontSize: 11,
                                                                        fontWeight: 500,
                                                                        cursor: "pointer",
                                                                    }}
                                                                >
                                                                    {(selectCol.options ?? []).map(opt => (
                                                                        <option key={opt} value={opt}>
                                                                            {opt}
                                                                        </option>
                                                                    ))}
                                                                </select>
                                                                <ChevronDown
                                                                    size={10}
                                                                    color="#71717a"
                                                                    style={{position: "absolute", right: 6, pointerEvents: "none"}}
                                                                />
                                                            </div>
                                                        )}
                                                    </div>
                                                </div>
                                            );
                                        })}

                                        {selectCol && isKnownStage && (
                                            <button
                                                type="button"
                                                onClick={() => handleAddRecord({[selectCol.id]: lane.stage})}
                                                style={{
                                                    height: 30,
                                                    border: "1px dashed #d4d4d8",
                                                    borderRadius: 6,
                                                    background: "#ffffff",
                                                    color: "#52525b",
                                                    fontSize: 12,
                                                    fontWeight: 500,
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "center",
                                                    gap: 5,
                                                    cursor: "pointer",
                                                }}
                                            >
                                                <Plus size={12} />
                                                <span>{t("카드 추가", "Add card")}</span>
                                            </button>
                                        )}
                                    </div>
                                );
                            })}
                        </div>
                    )}

                    {/* ── 3. TIMELINE VIEW ── */}
                    {activeView === "timeline" && (
                        <div
                            style={{
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                borderRadius: 8,
                                overflow: "hidden",
                            }}
                        >
                            {/* Timeline Header Ruler */}
                            <div
                                style={{
                                    display: "grid",
                                    gridTemplateColumns: "260px 1fr 96px",
                                    borderBottom: "1px solid #e4e4e7",
                                    background: "#fafafa",
                                    fontSize: 11.5,
                                    fontWeight: 600,
                                    color: "#52525b",
                                }}
                            >
                                <div style={{padding: "9px 12px", borderRight: "1px solid #e4e4e7"}}>
                                    {t("항목", "Item")} ({startDateCol?.name ?? t("시작일", "Start")} → {endDateCol?.name ?? t("마감일", "End")})
                                </div>
                                <div style={{display: "flex", alignItems: "center", overflow: "hidden", padding: "0 8px"}}>
                                    {timelineRange.ticks
                                        .filter((_, i) => i % Math.max(1, Math.floor(timelineRange.totalDays / 8)) === 0)
                                        .map(tick => (
                                            <div
                                                key={tick.toISOString()}
                                                style={{
                                                    flex: 1,
                                                    fontFamily: MONO_FONT,
                                                    fontSize: 10.5,
                                                    color: "#71717a",
                                                    whiteSpace: "nowrap",
                                                }}
                                            >
                                                {formatIsoDate(tick).slice(5)}
                                            </div>
                                        ))}
                                </div>
                                <div style={{padding: "9px 8px", borderLeft: "1px solid #e4e4e7", textAlign: "center"}}>
                                    {t("일정 이동", "Shift")}
                                </div>
                            </div>

                            {records.map(rec => {
                                const title = titleCol ? String(rec.values[titleCol.id] ?? "") : rec.id;
                                const status = selectCol ? String(rec.values[selectCol.id] ?? "") : "";
                                const sDate = startDateCol ? parseIsoDate(rec.values[startDateCol.id]) : null;
                                const eDate = endDateCol ? parseIsoDate(rec.values[endDateCol.id]) : null;
                                const baseStart = sDate ?? eDate;
                                const baseEnd = eDate ?? sDate;
                                const isDraggingThis = timelineDrag?.recordId === rec.id;
                                let effectiveStart = baseStart;
                                let effectiveEnd = baseEnd;
                                if (isDraggingThis && timelineDrag) {
                                    const preview = computeTimelineDraggedDates(timelineDrag);
                                    effectiveStart = parseIsoDate(preview.startIso) ?? baseStart;
                                    effectiveEnd = parseIsoDate(preview.endIso) ?? baseEnd;
                                }
                                const selected = rec.id === selectedRecordId;

                                let leftPct = 0;
                                let widthPct = 0;
                                if (effectiveStart && effectiveEnd) {
                                    const lo = effectiveStart <= effectiveEnd ? effectiveStart : effectiveEnd;
                                    const hi = effectiveStart <= effectiveEnd ? effectiveEnd : effectiveStart;
                                    const startIdx = Math.max(0, diffDays(timelineRange.start, lo));
                                    const spanDays = Math.max(1, diffDays(lo, hi) + 1);
                                    leftPct = (startIdx / timelineRange.totalDays) * 100;
                                    widthPct = Math.max(4, Math.min(100 - leftPct, (spanDays / timelineRange.totalDays) * 100));
                                }

                                const startBarDrag = (
                                    e: React.PointerEvent<HTMLDivElement>,
                                    mode: "move" | "resize-start" | "resize-end",
                                ) => {
                                    if (!baseStart || !baseEnd || !startDateCol) return;
                                    e.stopPropagation();
                                    e.preventDefault();
                                    const trackEl = e.currentTarget.closest("[data-timeline-track='1']");
                                    const trackWidth = trackEl ? trackEl.getBoundingClientRect().width : 480;
                                    const lo = baseStart <= baseEnd ? baseStart : baseEnd;
                                    const hi = baseStart <= baseEnd ? baseEnd : baseStart;
                                    setTimelineDrag({
                                        recordId: rec.id,
                                        mode,
                                        startX: e.clientX,
                                        trackWidth,
                                        origStartIso: formatIsoDate(lo),
                                        origEndIso: formatIsoDate(hi),
                                        deltaDays: 0,
                                    });
                                };

                                return (
                                    <div
                                        key={rec.id}
                                        onClick={() => setSelectedRecordId(rec.id)}
                                        style={{
                                            display: "grid",
                                            gridTemplateColumns: "260px 1fr 96px",
                                            borderBottom: "1px solid #e4e4e7",
                                            background: selected ? "#f4f4f5" : "#ffffff",
                                            cursor: "pointer",
                                            alignItems: "center",
                                            minHeight: 44,
                                        }}
                                    >
                                        <div
                                            style={{
                                                padding: "8px 12px",
                                                borderRight: "1px solid #e4e4e7",
                                                overflow: "hidden",
                                            }}
                                        >
                                            <div
                                                style={{
                                                    fontSize: 12.5,
                                                    fontWeight: 600,
                                                    color: "#09090b",
                                                    whiteSpace: "nowrap",
                                                    overflow: "hidden",
                                                    textOverflow: "ellipsis",
                                                }}
                                            >
                                                {title || t("(제목 없음)", "(Untitled)")}
                                            </div>
                                            <div style={{fontSize: 10.5, fontFamily: MONO_FONT, color: "#71717a", marginTop: 2}}>
                                                {effectiveStart ? formatIsoDate(effectiveStart) : "—"} →{" "}
                                                {effectiveEnd ? formatIsoDate(effectiveEnd) : "—"}
                                                {status ? ` · ${status}` : ""}
                                            </div>
                                        </div>

                                        <div data-timeline-track="1" style={{position: "relative", height: 34, margin: "0 8px", userSelect: "none"}}>
                                            {/* Subtle vertical reference gridlines */}
                                            {[20, 40, 60, 80].map(pct => (
                                                <div
                                                    key={pct}
                                                    style={{
                                                        position: "absolute",
                                                        top: 0,
                                                        bottom: 0,
                                                        left: `${pct}%`,
                                                        width: 1,
                                                        background: "#f4f4f5",
                                                        pointerEvents: "none",
                                                    }}
                                                />
                                            ))}
                                            {effectiveStart && effectiveEnd ? (
                                                <div
                                                    onPointerDown={e => startBarDrag(e, "move")}
                                                    onClick={e => e.stopPropagation()}
                                                    style={{
                                                        position: "absolute",
                                                        top: 5,
                                                        left: `${leftPct}%`,
                                                        width: `${widthPct}%`,
                                                        height: 24,
                                                        borderRadius: 6,
                                                        background: timelineBarColor(status),
                                                        color: "#ffffff",
                                                        fontSize: 11,
                                                        fontWeight: 550,
                                                        padding: "0 12px",
                                                        display: "flex",
                                                        alignItems: "center",
                                                        overflow: "hidden",
                                                        whiteSpace: "nowrap",
                                                        textOverflow: "ellipsis",
                                                        boxSizing: "border-box",
                                                        cursor: isDraggingThis ? "grabbing" : "grab",
                                                        boxShadow: isDraggingThis ? "0 0 0 2px #09090b" : "none",
                                                        touchAction: "none",
                                                    }}
                                                    title={`${title} (${formatIsoDate(effectiveStart)} ~ ${formatIsoDate(effectiveEnd)}) — ${t("드래그하여 일정 이동 또는 양 끝 크기 조절", "Drag bar to shift dates or drag handles to resize")}`}
                                                >
                                                    {/* Left resize handle (adjust start date) */}
                                                    <div
                                                        onPointerDown={e => startBarDrag(e, "resize-start")}
                                                        title={t("시작일 조절", "Adjust start date")}
                                                        style={{
                                                            position: "absolute",
                                                            left: 0,
                                                            top: 0,
                                                            bottom: 0,
                                                            width: 8,
                                                            cursor: "ew-resize",
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "center",
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                width: 2,
                                                                height: 10,
                                                                borderRadius: 1,
                                                                background: "rgba(255,255,255,0.55)",
                                                            }}
                                                        />
                                                    </div>
                                                    <span style={{overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap"}}>
                                                        {title}
                                                    </span>
                                                    {/* Right resize handle (adjust end date) */}
                                                    <div
                                                        onPointerDown={e => startBarDrag(e, "resize-end")}
                                                        title={t("마감일 조절", "Adjust end date")}
                                                        style={{
                                                            position: "absolute",
                                                            right: 0,
                                                            top: 0,
                                                            bottom: 0,
                                                            width: 8,
                                                            cursor: "ew-resize",
                                                            display: "flex",
                                                            alignItems: "center",
                                                            justifyContent: "center",
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                width: 2,
                                                                height: 10,
                                                                borderRadius: 1,
                                                                background: "rgba(255,255,255,0.55)",
                                                            }}
                                                        />
                                                    </div>
                                                </div>
                                            ) : (
                                                <span style={{fontSize: 11, color: "#a1a1aa", lineHeight: "34px"}}>
                                                    {t("날짜 미지정", "No dates set")}
                                                </span>
                                            )}
                                        </div>

                                        <div
                                            style={{
                                                padding: "0 8px",
                                                borderLeft: "1px solid #e4e4e7",
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "center",
                                                gap: 4,
                                            }}
                                            onClick={e => e.stopPropagation()}
                                        >
                                            <button
                                                type="button"
                                                onClick={() => handleShiftTimeline(rec, -1)}
                                                style={{
                                                    height: 24,
                                                    padding: "0 6px",
                                                    border: "1px solid #e4e4e7",
                                                    borderRadius: 4,
                                                    background: "#ffffff",
                                                    color: "#09090b",
                                                    fontSize: 11,
                                                    fontFamily: MONO_FONT,
                                                    cursor: "pointer",
                                                }}
                                                title={t("1일 앞당기기", "Shift -1 day")}
                                            >
                                                -1d
                                            </button>
                                            <button
                                                type="button"
                                                onClick={() => handleShiftTimeline(rec, 1)}
                                                style={{
                                                    height: 24,
                                                    padding: "0 6px",
                                                    border: "1px solid #e4e4e7",
                                                    borderRadius: 4,
                                                    background: "#ffffff",
                                                    color: "#09090b",
                                                    fontSize: 11,
                                                    fontFamily: MONO_FONT,
                                                    cursor: "pointer",
                                                }}
                                                title={t("1일 미루기", "Shift +1 day")}
                                            >
                                                +1d
                                            </button>
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    )}

                    {/* ── 4. CALENDAR VIEW ── */}
                    {activeView === "calendar" && (
                        <div
                            style={{
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                borderRadius: 8,
                                overflow: "hidden",
                            }}
                        >
                            {/* Calendar Month Header */}
                            <div
                                style={{
                                    padding: "10px 14px",
                                    borderBottom: "1px solid #e4e4e7",
                                    background: "#fafafa",
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                }}
                            >
                                <div style={{fontSize: 14, fontWeight: 700, fontFamily: MONO_FONT, color: "#09090b"}}>
                                    {calMonth.year}-{String(calMonth.month + 1).padStart(2, "0")}
                                </div>
                                <div style={{display: "flex", alignItems: "center", gap: 6}}>
                                    <button
                                        type="button"
                                        onClick={() =>
                                            setCalMonth(prev => {
                                                const d = new Date(prev.year, prev.month - 1, 1);
                                                return {year: d.getFullYear(), month: d.getMonth()};
                                            })
                                        }
                                        style={{
                                            height: 26,
                                            padding: "0 8px",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 6,
                                            background: "#ffffff",
                                            color: "#09090b",
                                            fontSize: 12,
                                            display: "inline-flex",
                                            alignItems: "center",
                                            gap: 4,
                                            cursor: "pointer",
                                        }}
                                    >
                                        <ChevronLeft size={13} />
                                        <span>{t("이전 달", "Prev Month")}</span>
                                    </button>
                                    <button
                                        type="button"
                                        onClick={() => {
                                            const now = new Date();
                                            setCalMonth({year: now.getFullYear(), month: now.getMonth()});
                                        }}
                                        style={{
                                            height: 26,
                                            padding: "0 9px",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 6,
                                            background: "#ffffff",
                                            color: "#09090b",
                                            fontSize: 12,
                                            cursor: "pointer",
                                        }}
                                    >
                                        {t("오늘", "Today")}
                                    </button>
                                    <button
                                        type="button"
                                        onClick={() =>
                                            setCalMonth(prev => {
                                                const d = new Date(prev.year, prev.month + 1, 1);
                                                return {year: d.getFullYear(), month: d.getMonth()};
                                            })
                                        }
                                        style={{
                                            height: 26,
                                            padding: "0 8px",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 6,
                                            background: "#ffffff",
                                            color: "#09090b",
                                            fontSize: 12,
                                            display: "inline-flex",
                                            alignItems: "center",
                                            gap: 4,
                                            cursor: "pointer",
                                        }}
                                    >
                                        <span>{t("다음 달", "Next Month")}</span>
                                        <ChevronRight size={13} />
                                    </button>
                                </div>
                            </div>

                            {/* Weekday Header */}
                            <div
                                style={{
                                    display: "grid",
                                    gridTemplateColumns: "repeat(7, 1fr)",
                                    borderBottom: "1px solid #e4e4e7",
                                    background: "#fafafa",
                                }}
                            >
                                {weekdays.map(w => (
                                    <div
                                        key={w}
                                        style={{
                                            padding: "6px 8px",
                                            fontSize: 11,
                                            fontWeight: 600,
                                            color: "#71717a",
                                            textAlign: "center",
                                            borderRight: "1px solid #e4e4e7",
                                        }}
                                    >
                                        {w}
                                    </div>
                                ))}
                            </div>

                            {/* Days Grid */}
                            <div style={{display: "grid", gridTemplateColumns: "repeat(7, 1fr)"}}>
                                {calendarCells.map(cell => {
                                    const dayRecords = recordsByDate.get(cell.iso) ?? [];
                                    const isToday = cell.iso === todayIso;
                                    return (
                                        <div
                                            key={cell.iso}
                                            style={{
                                                minHeight: 96,
                                                padding: 6,
                                                borderRight: "1px solid #e4e4e7",
                                                borderBottom: "1px solid #e4e4e7",
                                                background: cell.inMonth ? "#ffffff" : "#fafafa",
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 4,
                                            }}
                                        >
                                            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                                <span
                                                    style={{
                                                        fontSize: 11,
                                                        fontFamily: MONO_FONT,
                                                        fontWeight: isToday ? 700 : 500,
                                                        padding: isToday ? "1px 6px" : "1px 2px",
                                                        borderRadius: 999,
                                                        background: isToday ? "#09090b" : "transparent",
                                                        color: isToday ? "#ffffff" : cell.inMonth ? "#09090b" : "#a1a1aa",
                                                    }}
                                                >
                                                    {cell.date.getDate()}
                                                </span>
                                                <button
                                                    type="button"
                                                    onClick={() => {
                                                        const preset: Record<string, unknown> = {};
                                                        if (startDateCol) preset[startDateCol.id] = cell.iso;
                                                        if (endDateCol) preset[endDateCol.id] = cell.iso;
                                                        handleAddRecord(preset);
                                                    }}
                                                    title={t(`${cell.iso}에 레코드 추가`, `Add record on ${cell.iso}`)}
                                                    style={{
                                                        border: "none",
                                                        background: "transparent",
                                                        color: "#a1a1aa",
                                                        cursor: "pointer",
                                                        padding: 2,
                                                        display: "inline-flex",
                                                    }}
                                                >
                                                    <Plus size={11} />
                                                </button>
                                            </div>
                                            {dayRecords.map(rec => {
                                                const title = titleCol ? String(rec.values[titleCol.id] ?? "") : rec.id;
                                                const selected = rec.id === selectedRecordId;
                                                return (
                                                    <button
                                                        key={rec.id}
                                                        type="button"
                                                        onClick={() => setSelectedRecordId(rec.id)}
                                                        style={{
                                                            width: "100%",
                                                            textAlign: "left",
                                                            padding: "3px 6px",
                                                            borderRadius: 4,
                                                            border: selected ? "1px solid #09090b" : "1px solid #e4e4e7",
                                                            background: selected ? "#09090b" : "#fafafa",
                                                            color: selected ? "#ffffff" : "#09090b",
                                                            fontSize: 11,
                                                            fontWeight: 500,
                                                            whiteSpace: "nowrap",
                                                            overflow: "hidden",
                                                            textOverflow: "ellipsis",
                                                            cursor: "pointer",
                                                        }}
                                                        title={title}
                                                    >
                                                        {title || t("(제목 없음)", "(Untitled)")}
                                                    </button>
                                                );
                                            })}
                                        </div>
                                    );
                                })}
                            </div>
                        </div>
                    )}

                    {/* ── 5. GALLERY CARD VIEW ── */}
                    {activeView === "gallery" && (() => {
                        const multiSelectCols = spec.columns.filter(c => c.type === "multi_select");
                        const relCols = spec.columns.filter(c => c.type === "relation");
                        return (
                            <div
                                style={{
                                    display: "grid",
                                    gridTemplateColumns: "repeat(auto-fill, minmax(260px, 1fr))",
                                    gap: 14,
                                    alignItems: "stretch",
                                }}
                            >
                                {records.map(rec => {
                                    const title = titleCol ? String(rec.values[titleCol.id] ?? "") : rec.id;
                                    const status = selectCol ? String(rec.values[selectCol.id] ?? "").trim() : "";
                                    const pill = statusPillStyle(status);
                                    const owner = personCol ? String(rec.values[personCol.id] ?? "").trim() : "";
                                    const sDate = startDateCol ? String(rec.values[startDateCol.id] ?? "").trim() : "";
                                    const eDate = endDateCol ? String(rec.values[endDateCol.id] ?? "").trim() : "";
                                    const score = ratingCol ? Number(rec.values[ratingCol.id] ?? 0) : 0;
                                    const rawBudget = numberCol ? rec.values[numberCol.id] : undefined;
                                    const numBudget =
                                        typeof rawBudget === "number"
                                            ? rawBudget
                                            : rawBudget !== null && rawBudget !== undefined && rawBudget !== ""
                                              ? Number(rawBudget)
                                              : null;
                                    const selected = rec.id === selectedRecordId;

                                    const tags: string[] = [];
                                    for (const mcol of multiSelectCols) {
                                        const mv = rec.values[mcol.id];
                                        if (Array.isArray(mv)) {
                                            for (const item of mv) {
                                                const s = String(item).trim();
                                                if (s) tags.push(s);
                                            }
                                        }
                                    }

                                    const relationChips: Array<{key: string; label: string}> = [];
                                    for (const rcol of relCols) {
                                        const targets = relationTargetsByColId.get(rcol.id) ?? [];
                                        const labelMap = new Map(targets.map(item => [item.id, item.label]));
                                        const rv = rec.values[rcol.id];
                                        const ids = Array.isArray(rv)
                                            ? rv.map(String).filter(Boolean)
                                            : typeof rv === "string" && rv.trim()
                                              ? rv
                                                    .split(",")
                                                    .map(s => s.trim())
                                                    .filter(Boolean)
                                              : [];
                                        for (const id of ids) {
                                            relationChips.push({
                                                key: `${rcol.id}:${id}`,
                                                label: labelMap.get(id) ?? id,
                                            });
                                        }
                                    }

                                    const dateRangeLabel =
                                        sDate && eDate && sDate !== eDate
                                            ? `${sDate} → ${eDate}`
                                            : eDate || sDate || "";

                                    return (
                                        <div
                                            key={rec.id}
                                            role="button"
                                            tabIndex={0}
                                            onClick={() => setSelectedRecordId(rec.id)}
                                            onKeyDown={e => {
                                                if (e.key === "Enter" || e.key === " ") {
                                                    e.preventDefault();
                                                    setSelectedRecordId(rec.id);
                                                }
                                            }}
                                            style={{
                                                background: "#ffffff",
                                                border: selected ? "1px solid #09090b" : "1px solid #e4e4e7",
                                                borderRadius: 10,
                                                overflow: "hidden",
                                                display: "flex",
                                                flexDirection: "column",
                                                cursor: "pointer",
                                                boxShadow: selected ? "0 0 0 1px #09090b" : "none",
                                                transition: "border-color 0.12s ease",
                                            }}
                                        >
                                            {/* Top Accent Strip */}
                                            <div
                                                style={{
                                                    height: 3,
                                                    background: status ? pill.dot : "#e4e4e7",
                                                    flexShrink: 0,
                                                }}
                                            />

                                            {/* Card Header: Status Pill + Priority Stars */}
                                            <div
                                                style={{
                                                    padding: "10px 14px",
                                                    background: "#fafafa",
                                                    borderBottom: "1px solid #e4e4e7",
                                                    display: "flex",
                                                    alignItems: "center",
                                                    justifyContent: "space-between",
                                                    gap: 8,
                                                    minHeight: 38,
                                                    boxSizing: "border-box",
                                                }}
                                            >
                                                {status ? (
                                                    <span
                                                        style={{
                                                            display: "inline-flex",
                                                            alignItems: "center",
                                                            gap: 5,
                                                            fontSize: 11,
                                                            fontWeight: 600,
                                                            padding: "2px 8px",
                                                            borderRadius: 999,
                                                            border: `1px solid ${pill.borderColor}`,
                                                            background: pill.background,
                                                            color: pill.color,
                                                        }}
                                                    >
                                                        <span
                                                            style={{
                                                                width: 6,
                                                                height: 6,
                                                                borderRadius: 999,
                                                                background: pill.dot,
                                                            }}
                                                        />
                                                        {status}
                                                    </span>
                                                ) : (
                                                    <span
                                                        style={{
                                                            fontSize: 11,
                                                            fontFamily: MONO_FONT,
                                                            color: "#a1a1aa",
                                                        }}
                                                    >
                                                        {t("상태 없음", "No status")}
                                                    </span>
                                                )}

                                                {ratingCol && (
                                                    <span
                                                        style={{display: "inline-flex", alignItems: "center", gap: 2}}
                                                        title={`${ratingCol.name}: ${score}/5`}
                                                    >
                                                        {[1, 2, 3, 4, 5].map(n => (
                                                            <Star
                                                                key={n}
                                                                size={11}
                                                                color={n <= score ? "#09090b" : "#d4d4d8"}
                                                                fill={n <= score ? "#09090b" : "none"}
                                                            />
                                                        ))}
                                                    </span>
                                                )}
                                            </div>

                                            {/* Card Body */}
                                            <div
                                                style={{
                                                    padding: "12px 14px 14px",
                                                    display: "flex",
                                                    flexDirection: "column",
                                                    gap: 10,
                                                    flex: 1,
                                                }}
                                            >
                                                {/* Bold Title */}
                                                <div
                                                    style={{
                                                        fontSize: 14,
                                                        fontWeight: 700,
                                                        color: "#09090b",
                                                        lineHeight: 1.4,
                                                        letterSpacing: "-0.01em",
                                                        wordBreak: "break-word",
                                                    }}
                                                >
                                                    {title || t("(제목 없음)", "(Untitled)")}
                                                </div>

                                                {/* Owner Avatar Pill */}
                                                {owner && (
                                                    <div style={{display: "flex", alignItems: "center"}}>
                                                        <span
                                                            style={{
                                                                display: "inline-flex",
                                                                alignItems: "center",
                                                                gap: 6,
                                                                padding: "2px 9px 2px 3px",
                                                                borderRadius: 999,
                                                                border: "1px solid #e4e4e7",
                                                                background: "#fafafa",
                                                                fontSize: 11.5,
                                                                fontWeight: 500,
                                                                color: "#27272a",
                                                            }}
                                                        >
                                                            <span
                                                                style={{
                                                                    width: 18,
                                                                    height: 18,
                                                                    borderRadius: 999,
                                                                    background: "#09090b",
                                                                    color: "#ffffff",
                                                                    fontSize: 9.5,
                                                                    fontWeight: 600,
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    justifyContent: "center",
                                                                }}
                                                            >
                                                                {personInitial(owner)}
                                                            </span>
                                                            <span>{owner}</span>
                                                        </span>
                                                    </div>
                                                )}

                                                {/* Key Metadata Rows (Date Range & Budget) */}
                                                {(dateRangeLabel || (numBudget !== null && Number.isFinite(numBudget))) && (
                                                    <div
                                                        style={{
                                                            marginTop: "auto",
                                                            paddingTop: 8,
                                                            borderTop: "1px solid #f4f4f5",
                                                            display: "flex",
                                                            flexDirection: "column",
                                                            gap: 5,
                                                        }}
                                                    >
                                                        {dateRangeLabel && (
                                                            <div
                                                                style={{
                                                                    display: "flex",
                                                                    alignItems: "center",
                                                                    justifyContent: "space-between",
                                                                    gap: 8,
                                                                    fontSize: 11.5,
                                                                }}
                                                            >
                                                                <span style={{color: "#71717a"}}>
                                                                    {t("일정", "Schedule")}
                                                                </span>
                                                                <span
                                                                    style={{
                                                                        fontFamily: MONO_FONT,
                                                                        fontVariantNumeric: "tabular-nums",
                                                                        color: "#27272a",
                                                                    }}
                                                                >
                                                                    {dateRangeLabel}
                                                                </span>
                                                            </div>
                                                        )}
                                                        {numBudget !== null && Number.isFinite(numBudget) && numberCol && (
                                                            <div
                                                                style={{
                                                                    display: "flex",
                                                                    alignItems: "center",
                                                                    justifyContent: "space-between",
                                                                    gap: 8,
                                                                    fontSize: 11.5,
                                                                }}
                                                            >
                                                                <span style={{color: "#71717a"}}>{numberCol.name}</span>
                                                                <span
                                                                    style={{
                                                                        fontFamily: MONO_FONT,
                                                                        fontWeight: 600,
                                                                        fontVariantNumeric: "tabular-nums",
                                                                        color: "#09090b",
                                                                    }}
                                                                >
                                                                    {numBudget.toLocaleString("ko-KR")}
                                                                </span>
                                                            </div>
                                                        )}
                                                    </div>
                                                )}

                                                {/* Tags & Relation Chips */}
                                                {(tags.length > 0 || relationChips.length > 0) && (
                                                    <div style={{display: "flex", flexWrap: "wrap", gap: 5}}>
                                                        {tags.map(tag => (
                                                            <span
                                                                key={`tag:${tag}`}
                                                                style={{
                                                                    fontSize: 11,
                                                                    padding: "1px 7px",
                                                                    borderRadius: 4,
                                                                    background: "#f4f4f5",
                                                                    border: "1px solid #e4e4e7",
                                                                    color: "#27272a",
                                                                }}
                                                            >
                                                                {tag}
                                                            </span>
                                                        ))}
                                                        {relationChips.map(chip => (
                                                            <span
                                                                key={chip.key}
                                                                style={{
                                                                    display: "inline-flex",
                                                                    alignItems: "center",
                                                                    gap: 4,
                                                                    fontSize: 11,
                                                                    padding: "1px 7px",
                                                                    borderRadius: 4,
                                                                    background: "#fafafa",
                                                                    border: "1px solid #e4e4e7",
                                                                    color: "#09090b",
                                                                    fontWeight: 500,
                                                                }}
                                                            >
                                                                <Link2 size={10} color="#52525b" />
                                                                <span>{chip.label}</span>
                                                            </span>
                                                        ))}
                                                    </div>
                                                )}
                                            </div>
                                        </div>
                                    );
                                })}

                                {/* Subtle + New Card tile at the end */}
                                <button
                                    type="button"
                                    onClick={() => handleAddRecord()}
                                    style={{
                                        minHeight: 168,
                                        borderRadius: 10,
                                        border: "1px dashed #d4d4d8",
                                        background: "#fafafa",
                                        color: "#52525b",
                                        display: "flex",
                                        flexDirection: "column",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        gap: 6,
                                        fontSize: 12.5,
                                        fontWeight: 600,
                                        cursor: "pointer",
                                    }}
                                >
                                    <Plus size={16} />
                                    <span>{t("새 카드", "New Card")}</span>
                                </button>
                            </div>
                        );
                    })()}
                </div>

                {/* ── RECORD DETAIL SIDE DRAWER ── */}
                {selectedRecord && (
                    <aside
                        style={{
                            width: 360,
                            flexShrink: 0,
                            background: "#ffffff",
                            borderLeft: "1px solid #e4e4e7",
                            display: "flex",
                            flexDirection: "column",
                            overflow: "hidden",
                        }}
                    >
                        <div
                            style={{
                                padding: "12px 16px",
                                borderBottom: "1px solid #e4e4e7",
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "space-between",
                                background: "#fafafa",
                            }}
                        >
                            <div>
                                <div style={{fontSize: 13, fontWeight: 700, color: "#09090b"}}>
                                    {t("레코드 상세", "Record Details")}
                                </div>
                                <div style={{fontSize: 10.5, fontFamily: MONO_FONT, color: "#71717a", marginTop: 2}}>
                                    {selectedRecord.id}
                                </div>
                            </div>
                            <button
                                type="button"
                                onClick={() => setSelectedRecordId(null)}
                                style={{
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 6,
                                    background: "#ffffff",
                                    width: 26,
                                    height: 26,
                                    display: "inline-flex",
                                    alignItems: "center",
                                    justifyContent: "center",
                                    cursor: "pointer",
                                    color: "#09090b",
                                }}
                                title={t("닫기", "Close")}
                            >
                                <X size={13} />
                            </button>
                        </div>

                        <div
                            style={{
                                flex: 1,
                                overflowY: "auto",
                                padding: 16,
                                display: "flex",
                                flexDirection: "column",
                                gap: 14,
                            }}
                        >
                            {spec.columns.map(col => (
                                <div key={col.id} style={{display: "flex", flexDirection: "column", gap: 5}}>
                                    <div style={{display: "flex", alignItems: "center", justifyContent: "space-between"}}>
                                        <label style={{fontSize: 11.5, fontWeight: 600, color: "#52525b"}}>
                                            {col.name}
                                        </label>
                                        <span style={{fontSize: 10, fontFamily: MONO_FONT, color: "#a1a1aa"}}>
                                            {col.type}
                                        </span>
                                    </div>
                                    <div
                                        style={{
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 6,
                                            padding: "3px 6px",
                                            background: "#fafafa",
                                        }}
                                    >
                                        {renderInlineCell(selectedRecord, col)}
                                    </div>
                                </div>
                            ))}

                            <div
                                style={{
                                    marginTop: 8,
                                    paddingTop: 12,
                                    borderTop: "1px solid #e4e4e7",
                                    fontSize: 11,
                                    fontFamily: MONO_FONT,
                                    color: "#71717a",
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 4,
                                }}
                            >
                                <div>
                                    {t("수정자", "Updated by")}: {selectedRecord.updatedBy || "—"}
                                </div>
                                <div>
                                    {t("수정 시각", "Updated at")}: {selectedRecord.updatedAt ? selectedRecord.updatedAt.slice(0, 19).replace("T", " ") : "—"}
                                </div>
                            </div>
                        </div>

                        <div
                            style={{
                                padding: "10px 16px",
                                borderTop: "1px solid #e4e4e7",
                                background: "#fafafa",
                                display: "flex",
                                justifyContent: "flex-end",
                            }}
                        >
                            <button
                                type="button"
                                onClick={() => handleDeleteRecord(selectedRecord.id)}
                                style={{
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 6,
                                    height: 30,
                                    padding: "0 12px",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 6,
                                    background: "#ffffff",
                                    color: "#09090b",
                                    fontSize: 12,
                                    fontWeight: 600,
                                    cursor: "pointer",
                                }}
                            >
                                <Trash2 size={12} />
                                <span>{t("레코드 삭제", "Delete Record")}</span>
                            </button>
                        </div>
                    </aside>
                )}
            </div>
        </div>
    );
}
