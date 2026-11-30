import type {NodeJSON} from "@barocss/doc-sync";
import {computeProposalDiff} from "@doc-office/view-doc";
import {SafeFormulaEvaluator, colIndexToLabel} from "@doc-office/view-sheet";
import {extractSlideDeck} from "@doc-office/view-slide";
import {DocUnit, SheetUnit, Workspace} from "@doc-office/workspace-core";
import {OfficeSDK} from "./facade.js";
import type {WorkspaceLintReport} from "./lint.js";

export interface WorktreeUnitDiff {
    unitId: string;
    kind: "doc" | "sheet" | "slide";
    summary: string;
    changeCount: number;
    details: string[];
}

export interface WorktreeDiffReport {
    worktreeId: string;
    title: string;
    author: string;
    createdAt: string;
    unitDiffs: WorktreeUnitDiff[];
    lint: WorkspaceLintReport;
}

/**
 * Isolated Office Worktree (Git Worktree pattern for Docs, Sheets, and Slides).
 * AI agents edit inside an isolated shadow workspace, run lint() until clean, generate
 * a cross-unit visual diff, and only mutate live units upon human merge approval.
 */
export class OfficeWorktree {
    readonly id: string;
    readonly title: string;
    readonly author: string;
    readonly createdAt: string;
    readonly shadowWorkspace: Workspace;
    readonly sdk: OfficeSDK;

    private readonly baseDocModels = new Map<string, NodeJSON>();
    private readonly baseSheetValues = new Map<string, Map<string, {raw: string; evalStr: string}>>();
    private readonly baseSlideCounts = new Map<string, number>();
    private merged = false;
    private discarded = false;

    constructor(source: Workspace, options: {id?: string; title: string; author?: string}) {
        this.id = options.id ?? `wt-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
        this.title = options.title;
        this.author = options.author ?? "ai-agent";
        this.createdAt = new Date().toISOString();

        this.shadowWorkspace = new Workspace({actor: `${this.author}-${this.id}`.replace(/[^a-zA-Z0-9._-]/g, "-")});

        for (const meta of source.listUnits()) {
            const liveUnit = source.openUnit(meta.id);
            if (liveUnit instanceof SheetUnit) {
                const shadowSheet = this.shadowWorkspace.createUnit({
                    id: meta.id,
                    kind: "sheet",
                    title: meta.title,
                }) as SheetUnit;
                const entries = liveUnit.readRange({row: 0, column: 0, rowCount: 200, columnCount: 52, limit: 10_000});
                const ev = new SafeFormulaEvaluator(liveUnit);
                const snap = new Map<string, {raw: string; evalStr: string}>();
                for (const e of entries) {
                    shadowSheet.setCell(e.row, e.column, {...e.cell});
                    const raw = typeof e.cell.formula === "string" && e.cell.formula
                        ? e.cell.formula
                        : String(e.cell.value ?? "");
                    snap.set(`${e.row}:${e.column}`, {raw, evalStr: String(ev.evaluateCell(e.row, e.column) ?? "")});
                }
                this.baseSheetValues.set(meta.id, snap);
            } else if (liveUnit instanceof DocUnit && (meta.kind === "doc" || meta.kind === "slide")) {
                const shadowDoc = this.shadowWorkspace.createUnit({
                    id: meta.id,
                    kind: meta.kind,
                    title: meta.title,
                }) as DocUnit;
                const baseModel = structuredClone(liveUnit.readModel());
                this.baseDocModels.set(meta.id, baseModel);
                const children = baseModel.children ?? [];
                if (children.length > 0) {
                    shadowDoc.edit([
                        {op: "delete", at: [0], count: shadowDoc.readModel().children?.length ?? 1},
                        {op: "insert", at: [0], content: structuredClone(children)},
                    ]);
                }
                if (meta.kind === "slide") {
                    this.baseSlideCounts.set(meta.id, extractSlideDeck(liveUnit).length);
                }
            }
        }

        this.sdk = new OfficeSDK(this.shadowWorkspace);
    }

    diff(): WorktreeDiffReport {
        const unitDiffs: WorktreeUnitDiff[] = [];

        for (const meta of this.shadowWorkspace.listUnits()) {
            const u = this.shadowWorkspace.openUnit(meta.id);
            if (u instanceof SheetUnit) {
                const baseMap = this.baseSheetValues.get(meta.id) ?? new Map();
                const entries = u.readRange({row: 0, column: 0, rowCount: 200, columnCount: 52, limit: 10_000});
                const ev = new SafeFormulaEvaluator(u);
                const details: string[] = [];
                for (const e of entries) {
                    const key = `${e.row}:${e.column}`;
                    const afterRaw = typeof e.cell.formula === "string" && e.cell.formula
                        ? e.cell.formula
                        : String(e.cell.value ?? "");
                    const beforeRaw = baseMap.get(key)?.raw ?? "";
                    if (afterRaw !== beforeRaw) {
                        const ref = `${colIndexToLabel(e.column)}${e.row + 1}`;
                        const afterEval = String(ev.evaluateCell(e.row, e.column) ?? "");
                        details.push(`${ref}: "${beforeRaw || "(빈 셀)"}" → "${afterRaw}" (계산값: ${afterEval})`);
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
            } else if (u instanceof DocUnit && meta.kind === "slide") {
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
                        summary: delta > 0 ? `슬라이드 +${delta}장 추가 (총 ${afterDeck.length}장)` : `슬라이드 레이아웃 수정 (${afterDeck.length}장)`,
                        changeCount: Math.max(1, Math.abs(delta)),
                        details: details.slice(0, 8),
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
     * Merges all modified units from this isolated Worktree into the target live Workspace.
     */
    mergeInto(target: Workspace): {mergedUnits: string[]} {
        if (this.merged || this.discarded) {
            throw new Error(`Worktree ${this.id} is already finalized`);
        }
        const report = this.diff();
        const mergedUnits: string[] = [];

        for (const uDiff of report.unitDiffs) {
            const shadowUnit = this.shadowWorkspace.openUnit(uDiff.unitId);
            const liveUnit = target.openUnit(uDiff.unitId);

            if (shadowUnit instanceof SheetUnit && liveUnit instanceof SheetUnit) {
                const baseMap = this.baseSheetValues.get(uDiff.unitId) ?? new Map();
                const entries = shadowUnit.readRange({row: 0, column: 0, rowCount: 200, columnCount: 52, limit: 10_000});
                for (const e of entries) {
                    const key = `${e.row}:${e.column}`;
                    const afterRaw = typeof e.cell.formula === "string" && e.cell.formula
                        ? e.cell.formula
                        : String(e.cell.value ?? "");
                    const beforeRaw = baseMap.get(key)?.raw ?? "";
                    if (afterRaw !== beforeRaw) {
                        liveUnit.setCell(e.row, e.column, {...e.cell});
                    }
                }
                mergedUnits.push(uDiff.unitId);
            } else if (shadowUnit instanceof DocUnit && liveUnit instanceof DocUnit) {
                const shadowChildren = structuredClone(shadowUnit.readModel().children ?? []);
                const liveCount = liveUnit.readModel().children?.length ?? 0;
                liveUnit.edit([
                    ...(liveCount > 0 ? [{op: "delete" as const, at: [0], count: liveCount}] : []),
                    ...(shadowChildren.length > 0 ? [{op: "insert" as const, at: [0], content: shadowChildren}] : []),
                ]);
                mergedUnits.push(uDiff.unitId);
            }
        }

        this.merged = true;
        this.dispose();
        return {mergedUnits};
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
