import type {NodeJSON, SparseCellPatch} from "@barocss/doc-sync";
import {computeProposalDiff} from "@barocss/office-doc";
import type {OfficeUnitKind} from "@barocss/office-schemas";
import {SafeFormulaEvaluator, colIndexToLabel} from "@barocss/office-sheet";
import {extractSlideDeck} from "@barocss/office-slide";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import {OfficeSDK} from "./facade.js";
import type {WorkspaceLintReport} from "./lint.js";

export interface WorktreeUnitDiff {
    unitId: string;
    kind: OfficeUnitKind;
    summary: string;
    changeCount: number;
    details: string[];
    beforeSvg?: string;
    afterSvg?: string;
}

const CORE_STRUCTURED_WORKTREE_KINDS = new Set<OfficeUnitKind>([
    "form",
    "board",
    "database",
    "notebook",
    "spec",
]);

const NON_DOC_WORKTREE_KINDS = new Set<OfficeUnitKind>([
    "workflow",
    "flags",
    "api",
    "timeline",
    "diagram",
    "dashboard",
    "design",
    "issue",
    "schedule",
]);

export interface WorktreeConflict {
    unitId: string;
    kind: OfficeUnitKind;
    reason: string;
    baseFingerprint: string;
    liveFingerprint: string;
}

export interface WorktreeDiffReport {
    worktreeId: string;
    title: string;
    author: string;
    createdAt: string;
    unitDiffs: WorktreeUnitDiff[];
    lint: WorkspaceLintReport;
}

export interface WorktreeMergeOptions {
    /** Allow overwriting live units even if they changed since the worktree branched. */
    force?: boolean;
    /** Optional subset of unitIds to merge selectively. */
    unitIds?: string[];
}

export class WorktreeConflictError extends Error {
    readonly worktreeId: string;
    readonly conflicts: WorktreeConflict[];

    constructor(worktreeId: string, conflicts: WorktreeConflict[]) {
        super(
            `Worktree ${worktreeId} has ${conflicts.length} conflict(s) with live workspace: ${conflicts
                .map(c => `${c.unitId} (${c.reason})`)
                .join(", ")}`,
        );
        this.name = "WorktreeConflictError";
        this.worktreeId = worktreeId;
        this.conflicts = conflicts;
    }
}

interface SheetCellSnapshot {
    row: number;
    col: number;
    raw: string;
    evalStr: string;
    serialized: string;
}

const EMPTY_CELL_CLEAR_PATCH: SparseCellPatch = {
    value: null,
    formula: "",
    bold: false,
    italic: false,
    fill: "",
    textColor: "",
    numberFormat: "",
    align: "",
    condFormat: "",
    note: "",
    mergeRows: 1,
    mergeCols: 1,
    mergedBy: "",
};

function djb2Hash(input: string): string {
    let h = 5381;
    for (let i = 0; i < input.length; i++) {
        h = ((h << 5) + h) ^ input.charCodeAt(i);
    }
    return (h >>> 0).toString(16).padStart(8, "0");
}

function readAllSheetEntries(sheet: SheetUnit) {
    const rowCount = sheet.rows;
    const columnCount = sheet.columns;
    return sheet.readRange({row: 0, column: 0, rowCount, columnCount, limit: 50_000});
}

function isCellEffectivelyEmpty(cell: Record<string, unknown>): boolean {
    const hasFormula = typeof cell.formula === "string" && cell.formula.trim().length > 0;
    const hasValue = cell.value !== null && cell.value !== undefined && cell.value !== "";
    const hasStyle =
        Boolean(cell.bold) ||
        Boolean(cell.italic) ||
        Boolean(cell.fill) ||
        Boolean(cell.textColor) ||
        Boolean(cell.numberFormat) ||
        Boolean(cell.condFormat) ||
        Boolean(cell.note);
    return !hasFormula && !hasValue && !hasStyle;
}

function serializeCell(cell: Record<string, unknown>): string {
    const sorted: Record<string, unknown> = {};
    for (const k of Object.keys(cell).sort()) {
        const v = cell[k];
        if (v !== undefined && v !== null && v !== "" && v !== false) {
            sorted[k] = v;
        }
    }
    return JSON.stringify(sorted);
}

function fingerprintSheet(sheet: SheetUnit): string {
    const entries = readAllSheetEntries(sheet)
        .filter(e => !isCellEffectivelyEmpty(e.cell))
        .sort((a, b) => (a.row !== b.row ? a.row - b.row : a.column - b.column));
    return djb2Hash(entries.map(e => `${e.row}:${e.column}=${serializeCell(e.cell)}`).join("|"));
}

function fingerprintDoc(doc: DocUnit): string {
    return djb2Hash(JSON.stringify(doc.readModel()));
}

/**
 * Isolated Office Worktree (Git Worktree pattern for all 8 Core Office Apps & studios).
 * - Snapshots base fingerprints for 3-way staleness / conflict detection.
 * - Tracks Sheet cell additions, updates, AND deletions across full grid bounds.
 * - Captures before/after SVG previews for structured domain units (form, board, database, notebook, spec, studios).
 */
export class OfficeWorktree {
    readonly id: string;
    readonly title: string;
    readonly author: string;
    readonly createdAt: string;
    readonly shadowWorkspace: Workspace;
    readonly sdk: OfficeSDK;

    private readonly baseDocModels = new Map<string, NodeJSON>();
    private readonly baseSheetValues = new Map<string, Map<string, SheetCellSnapshot>>();
    private readonly baseSlideCounts = new Map<string, number>();
    private readonly baseFingerprints = new Map<string, string>();
    private readonly baseSvgs = new Map<string, string>();
    private merged = false;
    private discarded = false;

    constructor(source: Workspace, options: {id?: string; title: string; author?: string}) {
        this.id = options.id ?? `wt-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
        this.title = options.title;
        this.author = options.author ?? "ai-agent";
        this.createdAt = new Date().toISOString();

        // doc-sync actor regex allows /^[\w~-]+$/ (no dots or colons)
        const safeActor = `${this.author}_${this.id}`.replace(/[^a-zA-Z0-9_-]/g, "_");
        this.shadowWorkspace = new Workspace({actor: safeActor});
        const sourceSdk = new OfficeSDK(source);

        for (const meta of source.listUnits()) {
            const liveUnit = source.openUnit(meta.id);
            if (liveUnit instanceof SheetUnit) {
                const shadowSheet = this.shadowWorkspace.createUnit({
                    id: meta.id,
                    kind: "sheet",
                    title: meta.title,
                }) as SheetUnit;
                const entries = readAllSheetEntries(liveUnit);
                const ev = new SafeFormulaEvaluator(liveUnit);
                const snap = new Map<string, SheetCellSnapshot>();
                for (const e of entries) {
                    if (isCellEffectivelyEmpty(e.cell)) continue;
                    shadowSheet.setCell(e.row, e.column, {...e.cell});
                    const raw =
                        typeof e.cell.formula === "string" && e.cell.formula
                            ? e.cell.formula
                            : String(e.cell.value ?? "");
                    snap.set(`${e.row}:${e.column}`, {
                        row: e.row,
                        col: e.column,
                        raw,
                        evalStr: String(ev.evaluateCell(e.row, e.column) ?? ""),
                        serialized: serializeCell(e.cell),
                    });
                }
                this.baseSheetValues.set(meta.id, snap);
                this.baseFingerprints.set(meta.id, fingerprintSheet(liveUnit));
            } else if (liveUnit instanceof DocUnit) {
                const shadowDoc = this.shadowWorkspace.createUnit({
                    id: meta.id,
                    kind: meta.kind,
                    title: meta.title,
                }) as DocUnit;
                const baseModel = structuredClone(liveUnit.readModel());
                this.baseDocModels.set(meta.id, baseModel);
                this.baseFingerprints.set(meta.id, fingerprintDoc(liveUnit));
                const children = baseModel.children ?? [];
                if (children.length > 0) {
                    const curLen = shadowDoc.readModel().children?.length ?? 0;
                    shadowDoc.edit([
                        {op: "insert", at: [0], content: structuredClone(children)},
                        ...(curLen > 0 ? [{op: "delete" as const, at: [children.length], count: curLen}] : []),
                    ]);
                }
                if (meta.kind === "slide") {
                    this.baseSlideCounts.set(meta.id, extractSlideDeck(liveUnit).length);
                }
                if (
                    NON_DOC_WORKTREE_KINDS.has(meta.kind) ||
                    CORE_STRUCTURED_WORKTREE_KINDS.has(meta.kind) ||
                    meta.id.startsWith("board-")
                ) {
                    try {
                        const baseSvg = sourceSdk.renderPreview(meta.id, {showLintOverlay: false}).svg;
                        this.baseSvgs.set(meta.id, baseSvg);
                    } catch {
                        // Best-effort base preview capture
                    }
                }
            }
        }

        for (const proj of source.listProjects()) {
            this.shadowWorkspace.createProject({
                id: proj.id,
                key: proj.key,
                name: proj.name,
                description: proj.description,
                status: proj.status,
                owner: proj.owner,
                targetRelease: proj.targetRelease,
                color: proj.color,
                primarySpecId: proj.primarySpecId,
                defaultDbUnitId: proj.defaultDbUnitId,
                defaultSheetUnitId: proj.defaultSheetUnitId,
                defaultSlideUnitId: proj.defaultSlideUnitId,
                defaultBoardUnitId: proj.defaultBoardUnitId,
                linkedUnitIds: [...proj.linkedUnitIds],
            });
        }

        this.sdk = new OfficeSDK(this.shadowWorkspace);
    }

    diff(): WorktreeDiffReport {
        const unitDiffs: WorktreeUnitDiff[] = [];

        for (const meta of this.shadowWorkspace.listUnits()) {
            const u = this.shadowWorkspace.openUnit(meta.id);
            if (u instanceof SheetUnit) {
                const baseMap = this.baseSheetValues.get(meta.id) ?? new Map<string, SheetCellSnapshot>();
                const entries = readAllSheetEntries(u);
                const ev = new SafeFormulaEvaluator(u);
                const seenKeys = new Set<string>();
                const details: string[] = [];

                for (const e of entries) {
                    if (isCellEffectivelyEmpty(e.cell)) continue;
                    const key = `${e.row}:${e.column}`;
                    seenKeys.add(key);
                    const afterSer = serializeCell(e.cell);
                    const before = baseMap.get(key);
                    if (!before || afterSer !== before.serialized) {
                        const afterRaw =
                            typeof e.cell.formula === "string" && e.cell.formula
                                ? e.cell.formula
                                : String(e.cell.value ?? "");
                        const ref = `${colIndexToLabel(e.column)}${e.row + 1}`;
                        const afterEval = String(ev.evaluateCell(e.row, e.column) ?? "");
                        details.push(`${ref}: "${before?.raw || "(빈 셀)"}" → "${afterRaw}" (계산값: ${afterEval})`);
                    }
                }

                // Detect deleted/cleared cells that existed in base snapshot
                for (const [key, before] of baseMap.entries()) {
                    if (!seenKeys.has(key)) {
                        const ref = `${colIndexToLabel(before.col)}${before.row + 1}`;
                        details.push(`${ref}: "${before.raw}" → (삭제됨)`);
                    }
                }

                if (details.length > 0) {
                    unitDiffs.push({
                        unitId: meta.id,
                        kind: "sheet",
                        summary: `셀 ${details.length}개 변경`,
                        changeCount: details.length,
                        details: details.slice(0, 12),
                    });
                }
            } else if (u instanceof DocUnit && meta.kind === "doc") {
                const before = this.baseDocModels.get(meta.id);
                const after = u.readModel();
                if (before) {
                    const hunks = computeProposalDiff(before, after);
                    if (hunks.length > 0) {
                        unitDiffs.push({
                            unitId: meta.id,
                            kind: "doc",
                            summary: `블록 ${hunks.length}개 변경`,
                            changeCount: hunks.length,
                            details: hunks.slice(0, 8).map(h => {
                                const bt = h.afterType ?? h.beforeType ?? "block";
                                if (h.kind === "added") return `+ [${bt}] ${h.afterText.slice(0, 60)}`;
                                if (h.kind === "removed") return `- [${bt}] ${h.beforeText.slice(0, 60)}`;
                                return `~ [${bt}] ${h.beforeText.slice(0, 28)} → ${h.afterText.slice(0, 36)}`;
                            }),
                        });
                    }
                }
            } else if (u instanceof DocUnit && meta.kind === "slide" && !meta.id.startsWith("board-")) {
                const before = this.baseDocModels.get(meta.id);
                const after = u.readModel();
                if (before && JSON.stringify(before) !== JSON.stringify(after)) {
                    const beforeSlides = this.baseSlideCounts.get(meta.id) ?? 0;
                    const afterDeck = extractSlideDeck(u);
                    const delta = afterDeck.length - beforeSlides;
                    const details = afterDeck.map(
                        s => `슬라이드 ${s.slideNumber}: "${s.title || "(제목 없음)"}" (오브젝트 ${s.objects.length}개)`,
                    );
                    unitDiffs.push({
                        unitId: meta.id,
                        kind: "slide",
                        summary:
                            delta > 0
                                ? `슬라이드 +${delta}장 추가 (총 ${afterDeck.length}장)`
                                : delta < 0
                                  ? `슬라이드 ${Math.abs(delta)}장 삭제 (총 ${afterDeck.length}장)`
                                  : `슬라이드 레이아웃 수정 (${afterDeck.length}장)`,
                        changeCount: Math.max(1, Math.abs(delta)),
                        details: details.slice(0, 8),
                    });
                }
            } else if (
                u instanceof DocUnit &&
                (CORE_STRUCTURED_WORKTREE_KINDS.has(meta.kind) || (meta.kind === "slide" && meta.id.startsWith("board-")))
            ) {
                const before = this.baseDocModels.get(meta.id);
                const after = u.readModel();
                const isNew = !before;
                if (isNew || JSON.stringify(before) !== JSON.stringify(after)) {
                    const beforeChildren = before?.children ?? [];
                    const afterChildren = after.children ?? [];
                    const maxLen = Math.max(beforeChildren.length, afterChildren.length);
                    let nodeDiffs = 0;
                    for (let i = 0; i < maxLen; i++) {
                        if (JSON.stringify(beforeChildren[i]) !== JSON.stringify(afterChildren[i])) {
                            nodeDiffs++;
                        }
                    }
                    const changeCount = Math.max(1, nodeDiffs);
                    let summary = "";
                    const details: string[] = [];

                    if (meta.kind === "form") {
                        const beforeFields = beforeChildren.filter(c => c.type === "form-field").length;
                        const afterFields = afterChildren.filter(c => c.type === "form-field");
                        const delta = afterFields.length - beforeFields;
                        summary = isNew
                            ? `폼 생성 (필드 ${afterFields.length}개)`
                            : delta !== 0
                              ? `폼 필드 ${delta > 0 ? `+${delta}` : delta}개 변경 (총 ${afterFields.length}개)`
                              : `폼 구성 수정 (필드 ${afterFields.length}개)`;
                        for (const f of afterFields.slice(0, 8)) {
                            const lbl = String(f.attrs?.label ?? f.attrs?.fieldId ?? "필드");
                            const fType = String(f.attrs?.fieldType ?? "text");
                            details.push(`[${fType}] ${lbl}`);
                        }
                    } else if (meta.kind === "database") {
                        const beforeRecs = beforeChildren.filter(c => c.type === "db-record").length;
                        const afterCols = afterChildren.filter(c => c.type === "db-column");
                        const afterRecs = afterChildren.filter(c => c.type === "db-record");
                        const delta = afterRecs.length - beforeRecs;
                        summary = isNew
                            ? `데이터베이스 생성 (컬럼 ${afterCols.length}개, 레코드 ${afterRecs.length}개)`
                            : delta !== 0
                              ? `레코드 ${delta > 0 ? `+${delta}` : delta}건 변경 (총 ${afterRecs.length}건)`
                              : `데이터베이스 수정 (컬럼 ${afterCols.length}개, 레코드 ${afterRecs.length}건)`;
                        for (const r of afterRecs.slice(0, 8)) {
                            const recId = String(r.attrs?.recordId ?? "record");
                            details.push(`record:${recId}`);
                        }
                    } else if (meta.kind === "notebook") {
                        const beforeCells = beforeChildren.filter(c => c.type === "nb-cell").length;
                        const afterCells = afterChildren.filter(c => c.type === "nb-cell");
                        const delta = afterCells.length - beforeCells;
                        summary = isNew
                            ? `노트북 생성 (셀 ${afterCells.length}개)`
                            : delta !== 0
                              ? `노트북 셀 ${delta > 0 ? `+${delta}` : delta}개 변경 (총 ${afterCells.length}개)`
                              : `노트북 셀 수정 (총 ${afterCells.length}개)`;
                        for (const cell of afterCells.slice(0, 8)) {
                            const cType = String(cell.attrs?.cellType ?? "sql");
                            const cName = String(cell.attrs?.name ?? cell.attrs?.cellId ?? "cell");
                            details.push(`[${cType}] ${cName}`);
                        }
                    } else if (meta.kind === "spec") {
                        const beforeReqs = beforeChildren.filter(c => c.type === "spec-req").length;
                        const afterSections = afterChildren.filter(c => c.type === "spec-section");
                        const afterReqs = afterChildren.filter(c => c.type === "spec-req");
                        const afterDecisions = afterChildren.filter(c => c.type === "spec-decision");
                        const reqDelta = afterReqs.length - beforeReqs;
                        summary = isNew
                            ? `기획서 생성 (섹션 ${afterSections.length}개, 요구사항 ${afterReqs.length}건)`
                            : reqDelta !== 0
                              ? `기획서 수정 (요구사항 ${reqDelta > 0 ? `+${reqDelta}` : reqDelta}건 · 총 ${afterReqs.length}건)`
                              : `기획서 수정 (섹션 ${afterSections.length}개, 요구사항 ${afterReqs.length}건)`;
                        for (const req of afterReqs.slice(0, 4)) {
                            const rid = String(req.attrs?.reqId ?? "REQ");
                            const rTitle = String(req.attrs?.title ?? "");
                            details.push(`[${rid}] ${rTitle}`);
                        }
                        for (const sec of afterSections.slice(0, 3)) {
                            details.push(`[섹션] ${String(sec.attrs?.title ?? sec.attrs?.sectionKey ?? "section")}`);
                        }
                        for (const dec of afterDecisions.slice(0, 2)) {
                            details.push(`[${String(dec.attrs?.decisionId ?? "DEC")}] ${String(dec.attrs?.title ?? "")}`);
                        }
                    } else {
                        const afterDeck = extractSlideDeck(u);
                        const objCount = afterDeck[0]?.objects.length ?? afterChildren.length;
                        summary = isNew ? `보드 생성 (오브젝트 ${objCount}개)` : `보드 수정 (오브젝트 ${objCount}개)`;
                        for (const obj of (afterDeck[0]?.objects ?? []).slice(0, 8)) {
                            details.push(`[${obj.shapeKind ?? obj.type}] ${(obj.label || obj.text || obj.id).slice(0, 36)}`);
                        }
                    }

                    let afterSvg: string | undefined;
                    try {
                        afterSvg = this.sdk.renderPreview(meta.id, {showLintOverlay: false}).svg;
                    } catch {
                        afterSvg = undefined;
                    }

                    unitDiffs.push({
                        unitId: meta.id,
                        kind: meta.kind,
                        summary,
                        changeCount,
                        details,
                        beforeSvg: this.baseSvgs.get(meta.id),
                        afterSvg,
                    });
                }
            } else if (u instanceof DocUnit && NON_DOC_WORKTREE_KINDS.has(meta.kind)) {
                const before = this.baseDocModels.get(meta.id);
                const after = u.readModel();
                const isNew = !before;
                if (isNew || JSON.stringify(before) !== JSON.stringify(after)) {
                    const beforeChildren = before?.children ?? [];
                    const afterChildren = after.children ?? [];
                    const details: string[] = [];

                    const summarizeByAttr = (nodeType: string, keyAttr: string, labelFn: (attrs: Record<string, unknown>) => string) => {
                        const bMap = new Map<string, Record<string, unknown>>();
                        for (const c of beforeChildren) {
                            if (c.type === nodeType && c.attrs) {
                                const k = String((c.attrs as Record<string, unknown>)[keyAttr] ?? "");
                                if (k) bMap.set(k, c.attrs as Record<string, unknown>);
                            }
                        }
                        const aMap = new Map<string, Record<string, unknown>>();
                        for (const c of afterChildren) {
                            if (c.type === nodeType && c.attrs) {
                                const k = String((c.attrs as Record<string, unknown>)[keyAttr] ?? "");
                                if (k) aMap.set(k, c.attrs as Record<string, unknown>);
                            }
                        }
                        for (const [k, a] of aMap.entries()) {
                            const b = bMap.get(k);
                            if (!b) details.push(`+ ${labelFn(a)}`);
                            else if (JSON.stringify(b) !== JSON.stringify(a)) details.push(`~ ${labelFn(b)} → ${labelFn(a)}`);
                        }
                        for (const [k, b] of bMap.entries()) {
                            if (!aMap.has(k)) details.push(`- ${labelFn(b)}`);
                        }
                    };

                    if (meta.kind === "workflow") {
                        summarizeByAttr("wf-node", "nodeId", a => `[node] ${String(a.label ?? a.nodeId)} (${String(a.nodeType ?? "action")})`);
                        summarizeByAttr("wf-edge", "edgeId", a => `[edge] ${String(a.fromNodeId)} -> ${String(a.toNodeId)}`);
                    } else if (meta.kind === "flags") {
                        summarizeByAttr("flag-entry", "key", a => `[flag] ${String(a.key)} (${a.enabled ? "ON" : "OFF"} · ${String(a.rolloutPct ?? 0)}%)`);
                    } else if (meta.kind === "api") {
                        summarizeByAttr("api-endpoint", "endpointId", a => `[${String(a.method ?? "GET")}] ${String(a.path ?? "/")}`);
                        summarizeByAttr("api-schema", "name", a => `[schema] ${String(a.name)}`);
                    } else if (meta.kind === "timeline") {
                        summarizeByAttr("tl-clip", "clipId", a => `[clip] ${String(a.text || a.label || a.clipId)}`);
                        summarizeByAttr("tl-marker", "markerId", a => `[marker] ${String(a.label ?? a.timeMs)}`);
                    } else if (meta.kind === "diagram") {
                        summarizeByAttr("diag-node", "nodeId", a => `[node] ${String(a.label ?? a.nodeId)}`);
                        summarizeByAttr("diag-edge", "edgeId", a => `[edge] ${String(a.fromNodeId)} -> ${String(a.toNodeId)}`);
                    } else if (meta.kind === "dashboard") {
                        summarizeByAttr("dash-widget", "widgetId", a => `[widget] ${String(a.title ?? a.widgetId)}: ${String(a.value ?? "")}`);
                    } else if (meta.kind === "design") {
                        summarizeByAttr("design-frame", "frameId", a => `[frame] ${String(a.name ?? a.frameId)}`);
                        summarizeByAttr("design-layer", "layerId", a => `[layer] ${String(a.text || a.name || a.layerId)}`);
                        summarizeByAttr("design-token", "name", a => `[token] ${String(a.name)}: ${String(a.value)}`);
                    } else if (meta.kind === "issue") {
                        summarizeByAttr("issue-item", "issueId", a => `[${String(a.key ?? a.issueId)}] ${String(a.title ?? "")} (${String(a.status ?? "todo")})`);
                    } else if (meta.kind === "schedule") {
                        summarizeByAttr("schedule-item", "itemId", a => `[${String(a.kind ?? "task")}] ${String(a.title ?? a.itemId)} (${String(a.startDate ?? "")}..${String(a.endDate ?? "")})`);
                    }

                    const changeCount = Math.max(1, details.length);
                    const summary = isNew
                        ? `${meta.kind} 생성 (${changeCount}개 항목)`
                        : `${meta.kind} ${changeCount}개 항목 변경`;

                    let afterSvg: string | undefined;
                    try {
                        afterSvg = this.sdk.renderPreview(meta.id, {showLintOverlay: false}).svg;
                    } catch {
                        afterSvg = undefined;
                    }

                    unitDiffs.push({
                        unitId: meta.id,
                        kind: meta.kind,
                        summary,
                        changeCount,
                        details: (details.length > 0 ? details : [`~ ${meta.kind} 헤더/속성 수정`]).slice(0, 12),
                        beforeSvg: this.baseSvgs.get(meta.id),
                        afterSvg,
                    });
                }
            }
        }

        return {
            worktreeId: this.id,
            title: this.title,
            author: this.author,
            createdAt: this.createdAt,
            unitDiffs,
            lint: this.sdk.lintAll(),
        };
    }

    /**
     * 3-way staleness / conflict check: compares each modified unit's live fingerprint
     * against the base fingerprint captured when this Worktree branched.
     */
    detectConflicts(target: Workspace, unitIds?: string[]): WorktreeConflict[] {
        const report = this.diff();
        const allow = unitIds ? new Set(unitIds) : null;
        const conflicts: WorktreeConflict[] = [];

        for (const uDiff of report.unitDiffs) {
            if (allow && !allow.has(uDiff.unitId)) continue;
            const baseFp = this.baseFingerprints.get(uDiff.unitId);
            if (!baseFp) continue;

            const liveMeta = target.getUnitMeta(uDiff.unitId);
            if (!liveMeta) {
                conflicts.push({
                    unitId: uDiff.unitId,
                    kind: uDiff.kind,
                    reason: "라이브 워크스페이스에서 대상 유닛이 삭제되었습니다.",
                    baseFingerprint: baseFp,
                    liveFingerprint: "missing",
                });
                continue;
            }

            const liveUnit = target.openUnit(uDiff.unitId);
            if (liveUnit instanceof SheetUnit && uDiff.kind === "sheet") {
                // Cell-level 3-way conflict detection: disjoint cells auto-merge cleanly across parallel agents!
                const shadowUnit = this.shadowWorkspace.openUnit(uDiff.unitId) as SheetUnit;
                const baseMap = this.baseSheetValues.get(uDiff.unitId) ?? new Map<string, SheetCellSnapshot>();
                const shadowMap = new Map<string, string>();
                for (const e of readAllSheetEntries(shadowUnit)) {
                    if (!isCellEffectivelyEmpty(e.cell)) shadowMap.set(`${e.row}:${e.column}`, serializeCell(e.cell));
                }
                const liveMap = new Map<string, string>();
                for (const e of readAllSheetEntries(liveUnit)) {
                    if (!isCellEffectivelyEmpty(e.cell)) liveMap.set(`${e.row}:${e.column}`, serializeCell(e.cell));
                }
                const touchedKeys = new Set<string>();
                for (const [k, ser] of shadowMap.entries()) {
                    if (baseMap.get(k)?.serialized !== ser) touchedKeys.add(k);
                }
                for (const k of baseMap.keys()) {
                    if (!shadowMap.has(k)) touchedKeys.add(k);
                }
                const collidingRefs: string[] = [];
                for (const k of touchedKeys) {
                    const baseSer = baseMap.get(k)?.serialized;
                    const liveSer = liveMap.get(k);
                    if (liveSer !== baseSer && liveSer !== shadowMap.get(k)) {
                        const [r, c] = k.split(":").map(Number);
                        collidingRefs.push(`${colIndexToLabel(c)}${r + 1}`);
                    }
                }
                if (collidingRefs.length > 0) {
                    conflicts.push({
                        unitId: uDiff.unitId,
                        kind: "sheet",
                        reason: `동일 셀(${collidingRefs.slice(0, 4).join(", ")})이 다른 편집자에 의해 동시 수정되었습니다.`,
                        baseFingerprint: baseFp,
                        liveFingerprint: fingerprintSheet(liveUnit),
                    });
                }
                continue;
            }

            const liveFp =
                liveUnit instanceof DocUnit
                    ? fingerprintDoc(liveUnit)
                    : "";

            if (liveFp && liveFp !== baseFp) {
                conflicts.push({
                    unitId: uDiff.unitId,
                    kind: uDiff.kind,
                    reason: "Worktree 분기 이후 라이브 문서가 다른 편집자에 의해 수정되었습니다.",
                    baseFingerprint: baseFp,
                    liveFingerprint: liveFp,
                });
            }
        }

        return conflicts;
    }

    /**
     * Merges modified units from this isolated Worktree into the target live Workspace.
     * Preflights 3-way conflicts before applying any mutation unless `options.force` is true.
     */
    mergeInto(target: Workspace, options: WorktreeMergeOptions = {}): {mergedUnits: string[]; conflicts: WorktreeConflict[]} {
        if (this.merged || this.discarded) {
            throw new Error(`Worktree ${this.id} is already finalized`);
        }

        const conflicts = this.detectConflicts(target, options.unitIds);
        if (conflicts.length > 0 && !options.force) {
            throw new WorktreeConflictError(this.id, conflicts);
        }

        const report = this.diff();
        const allow = options.unitIds ? new Set(options.unitIds) : null;
        const mergedUnits: string[] = [];

        for (const uDiff of report.unitDiffs) {
            if (allow && !allow.has(uDiff.unitId)) continue;
            const shadowUnit = this.shadowWorkspace.openUnit(uDiff.unitId);
            const liveUnit = target.getUnitMeta(uDiff.unitId)
                ? target.openUnit(uDiff.unitId)
                : target.createUnit({
                      id: uDiff.unitId,
                      kind: uDiff.kind,
                      title: this.shadowWorkspace.getUnitMeta(uDiff.unitId)?.title ?? uDiff.unitId,
                  });

            if (uDiff.kind === "sheet" && shadowUnit instanceof SheetUnit && liveUnit instanceof SheetUnit) {
                const baseMap = this.baseSheetValues.get(uDiff.unitId) ?? new Map<string, SheetCellSnapshot>();
                const entries = readAllSheetEntries(shadowUnit);
                const seenKeys = new Set<string>();

                for (const e of entries) {
                    if (isCellEffectivelyEmpty(e.cell)) continue;
                    const key = `${e.row}:${e.column}`;
                    seenKeys.add(key);
                    const before = baseMap.get(key);
                    if (!before || serializeCell(e.cell) !== before.serialized) {
                        liveUnit.setCell(e.row, e.column, {...e.cell});
                    }
                }
                // Apply deletions for cells cleared inside the Worktree
                for (const [key, before] of baseMap.entries()) {
                    if (!seenKeys.has(key)) {
                        liveUnit.setCell(before.row, before.col, {...EMPTY_CELL_CLEAR_PATCH});
                    }
                }
                mergedUnits.push(uDiff.unitId);
            } else if (shadowUnit instanceof DocUnit && liveUnit instanceof DocUnit) {
                const shadowChildren = structuredClone(shadowUnit.readModel().children ?? []);
                const liveCount = liveUnit.readModel().children?.length ?? 0;
                liveUnit.edit([
                    ...(shadowChildren.length > 0 ? [{op: "insert" as const, at: [0], content: shadowChildren}] : []),
                    ...(liveCount > 0 ? [{op: "delete" as const, at: [shadowChildren.length], count: liveCount}] : []),
                ]);
                mergedUnits.push(uDiff.unitId);
            }
        }

        if (!allow || mergedUnits.length === report.unitDiffs.length) {
            this.merged = true;
            this.dispose();
        }
        return {mergedUnits, conflicts};
    }

    discard(): void {
        this.discarded = true;
        this.dispose();
    }

    dispose(): void {
        try {
            this.shadowWorkspace.dispose({discardHistory: true});
        } catch {
            // Safe cleanup
        }
    }
}

export function createOfficeWorktree(
    source: Workspace,
    options: {id?: string; title: string; author?: string},
): OfficeWorktree {
    return new OfficeWorktree(source, options);
}
