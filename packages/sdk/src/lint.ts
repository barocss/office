import type {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import type {OfficeUnitKind} from "@barocss/office-schemas";
import {extractNodeText, extractOutline} from "@barocss/office-doc";
import {SafeFormulaEvaluator, colIndexToLabel, parseValidationRule, validateCellValue} from "@barocss/office-sheet";
import type {FormulaEvaluatorOptions} from "@barocss/office-sheet";
import {extractSlideDeck} from "@barocss/office-slide";
import type {SlideObjectView} from "@barocss/office-slide";
import {DatabaseFacade} from "./database.js";
import {FormFacade} from "./form.js";
import {NotebookFacade} from "./notebook.js";
import {SpecFacade} from "./spec.js";

export type LintSeverity = "error" | "warning";

export interface LintIssue {
    unitId: string;
    kind: OfficeUnitKind;
    severity: LintSeverity;
    code: string;
    message: string;
    location: string;
    autoFixable?: boolean;
}

export interface UnitLintReport {
    unitId: string;
    kind: OfficeUnitKind;
    ok: boolean;
    errorCount: number;
    warningCount: number;
    issues: LintIssue[];
}

export interface WorkspaceLintReport {
    ok: boolean;
    totalErrors: number;
    totalWarnings: number;
    reports: UnitLintReport[];
}

function summarizeReport(unitId: string, kind: OfficeUnitKind, issues: LintIssue[]): UnitLintReport {
    const errorCount = issues.filter(i => i.severity === "error").length;
    const warningCount = issues.filter(i => i.severity === "warning").length;
    return {unitId, kind, ok: errorCount === 0, errorCount, warningCount, issues};
}

/**
 * Structural & semantic linter for DocOffice Docs units.
 * Catches empty headings, invalid links, empty documents, and pending Track Changes suggestions.
 */
export function lintDocUnit(unit: DocUnit): UnitLintReport {
    const model = unit.readModel();
    const children = model.children ?? [];
    const issues: LintIssue[] = [];

    const allText = children.map(c => extractNodeText(c).trim()).join("");
    if (!allText) {
        issues.push({
            unitId: unit.id,
            kind: "doc",
            severity: "warning",
            code: "DOC_EMPTY",
            message: "문서가 비어 있습니다.",
            location: "block[0]",
        });
    }

    let pendingSuggestions = 0;
    children.forEach((node, idx) => {
        if ((node.type === "heading1" || node.type === "heading2" || node.type === "heading3") && !extractNodeText(node).trim()) {
            issues.push({
                unitId: unit.id,
                kind: "doc",
                severity: "warning",
                code: "DOC_EMPTY_HEADING",
                message: `빈 제목 블록(${node.type})이 있습니다.`,
                location: `block[${idx}]`,
            });
        }
        if (node.runs) {
            for (const run of node.runs) {
                if (!("text" in run)) continue;
                if (run.marks?.suggestion === "insert" || run.marks?.suggestion === "delete") {
                    pendingSuggestions += 1;
                }
                if (typeof run.marks?.link === "string" && run.marks.link && !/^https?:\/\/\S+$/.test(run.marks.link)) {
                    issues.push({
                        unitId: unit.id,
                        kind: "doc",
                        severity: "error",
                        code: "DOC_INVALID_LINK",
                        message: `유효하지 않은 링크 URL: ${run.marks.link}`,
                        location: `block[${idx}]`,
                    });
                }
            }
        }
    });

    if (pendingSuggestions > 0) {
        issues.push({
            unitId: unit.id,
            kind: "doc",
            severity: "warning",
            code: "DOC_PENDING_SUGGESTIONS",
            message: `검토 대기 중인 Track Changes 제안이 ${pendingSuggestions}건 남아 있습니다.`,
            location: "document",
        });
    }

    const outline = extractOutline(model);
    if (children.length >= 6 && outline.length === 0) {
        issues.push({
            unitId: unit.id,
            kind: "doc",
            severity: "warning",
            code: "DOC_NO_HEADINGS",
            message: "긴 문서에 제목(H1~H3)이 없어 목차 구조가 비어 있습니다.",
            location: "document",
        });
    }

    return summarizeReport(unit.id, "doc", issues);
}

/**
 * Formula & data integrity linter for DocOffice Sheets units.
 * Evaluates all populated cells and catches #DIV/0!, #REF!, #CYCLE!, #NAME?, #VALUE!, #ERROR!.
 */
export function lintSheetUnit(
    unit: SheetUnit,
    maxRows = 200,
    maxCols = 52,
    evaluatorOptions?: FormulaEvaluatorOptions,
): UnitLintReport {
    const entries = unit.readRange({row: 0, column: 0, rowCount: Math.min(maxRows, unit.rows), columnCount: Math.min(maxCols, unit.columns), limit: 10_000});
    const evaluator = new SafeFormulaEvaluator(unit, evaluatorOptions);
    const issues: LintIssue[] = [];

    const headerCols = new Set<number>();
    const dataCols = new Set<number>();

    for (const entry of entries) {
        if (typeof entry.cell.mergedBy === "string" && entry.cell.mergedBy) continue;
        const ref = `${colIndexToLabel(entry.column)}${entry.row + 1}`;
        const val = evaluator.evaluateCell(entry.row, entry.column);

        if (entry.row === 0 && val !== null && val !== undefined && val !== "") {
            headerCols.add(entry.column);
        } else if (entry.row > 0 && val !== null && val !== undefined && val !== "") {
            dataCols.add(entry.column);
        }

        if (typeof val === "string" && /^#[A-Z0-9/]+[!?]$/.test(val)) {
            issues.push({
                unitId: unit.id,
                kind: "sheet",
                severity: "error",
                code: "SHEET_FORMULA_ERROR",
                message: `셀 ${ref} 수식 오류(${val}): ${String(entry.cell.formula ?? "")}`,
                location: ref,
            });
        }

        const rule = parseValidationRule(entry.cell.validation);
        if (rule) {
            const check = validateCellValue(val, rule);
            if (!check.valid) {
                issues.push({
                    unitId: unit.id,
                    kind: "sheet",
                    severity: "warning",
                    code: "SHEET_VALIDATION_VIOLATION",
                    message: `셀 ${ref} 데이터 유효성 위반: ${check.message ?? "규칙에 맞지 않는 값입니다."}`,
                    location: ref,
                });
            }
        }
    }

    for (const col of dataCols) {
        if (!headerCols.has(col)) {
            const colLabel = colIndexToLabel(col);
            issues.push({
                unitId: unit.id,
                kind: "sheet",
                severity: "warning",
                code: "SHEET_MISSING_HEADER",
                message: `${colLabel}열에 데이터가 있지만 1행 헤더가 비어 있습니다.`,
                location: `${colLabel}1`,
            });
        }
    }

    return summarizeReport(unit.id, "sheet", issues);
}

function rectsOverlapArea(a: SlideObjectView["frame"], b: SlideObjectView["frame"]): number {
    const xOverlap = Math.max(0, Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x));
    const yOverlap = Math.max(0, Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y));
    return xOverlap * yOverlap;
}

function isContainedIn(inner: SlideObjectView["frame"], outer: SlideObjectView["frame"]): boolean {
    return (
        inner.x >= outer.x - 4 &&
        inner.y >= outer.y - 4 &&
        inner.x + inner.width <= outer.x + outer.width + 4 &&
        inner.y + inner.height <= outer.y + outer.height + 4
    );
}

function isOverlayShapeKind(kind?: string): boolean {
    return kind === "line" || kind === "arrow" || kind === "frame" || kind === "freehand";
}

/**
 * Geometric & visual layout linter for DocOffice Slides & Boards units.
 * Detects out-of-canvas frames, colliding sibling objects, text overflow estimates, and contrast issues,
 * while ignoring non-colliding smart connectors (`arrow`, `line`), section `frame`s, and `freehand` strokes.
 */
export function lintSlideUnit(unit: DocUnit): UnitLintReport {
    const isInfiniteBoard = unit.id.startsWith("board-") || unit.kind === "board";
    const reportKind: OfficeUnitKind = unit.kind === "board" ? "board" : "slide";
    const deck = extractSlideDeck(unit);
    const issues: LintIssue[] = [];

    if (deck.length === 0) {
        issues.push({
            unitId: unit.id,
            kind: reportKind,
            severity: "error",
            code: "SLIDE_EMPTY_DECK",
            message: "슬라이드가 1장도 없습니다.",
            location: "deck",
        });
        return summarizeReport(unit.id, reportKind, issues);
    }

    for (const slide of deck) {
        const visible = slide.objects.filter(o => !o.hidden);
        const {width: cw, height: ch, background} = slide.canvas;

        if (visible.length === 0) {
            issues.push({
                unitId: unit.id,
                kind: reportKind,
                severity: "warning",
                code: "SLIDE_EMPTY",
                message: `슬라이드 ${slide.slideNumber}이(가) 비어 있습니다.`,
                location: `slide[${slide.slideNumber}]`,
            });
            continue;
        }

        for (const obj of visible) {
            const f = obj.frame;
            // 1. Out of canvas bounds (skip for infinite whiteboard/board units)
            if (!isInfiniteBoard && (f.x < 0 || f.y < 0 || f.x + f.width > cw || f.y + f.height > ch)) {
                issues.push({
                    unitId: unit.id,
                    kind: reportKind,
                    severity: "error",
                    code: "SLIDE_OUT_OF_BOUNDS",
                    message: `슬라이드 ${slide.slideNumber}의 오브젝트(${obj.id})가 캔버스(${cw}×${ch}) 경계를 벗어났습니다.`,
                    location: `slide[${slide.slideNumber}].${obj.id}`,
                    autoFixable: true,
                });
            }

            // 2. Text overflow estimate
            const txt = obj.type === "text-box" ? (obj.text ?? "") : (obj.label ?? "");
            if (txt.length > 0 && !isOverlayShapeKind(obj.shapeKind)) {
                const fontSize = obj.fontSize ?? (f.y < 180 && f.width > 500 ? 40 : 22);
                const charsPerLine = Math.max(4, Math.floor((f.width - 24) / (fontSize * 0.62)));
                const lines = txt.split("\n").reduce((acc, l) => acc + Math.max(1, Math.ceil(l.length / charsPerLine)), 0);
                const estHeight = lines * fontSize * 1.38 + 16;
                if (estHeight > f.height + 14) {
                    issues.push({
                        unitId: unit.id,
                        kind: reportKind,
                        severity: "warning",
                        code: "SLIDE_TEXT_OVERFLOW",
                        message: `슬라이드 ${slide.slideNumber}의 텍스트("${txt.slice(0, 16)}...")가 박스 높이(${f.height}px)를 초과할 수 있습니다 (예상 ${Math.round(estHeight)}px).`,
                        location: `slide[${slide.slideNumber}].${obj.id}`,
                        autoFixable: true,
                    });
                }
            }

            // 3. Low contrast text check
            if (obj.type === "text-box" && obj.textColor) {
                if (obj.textColor.toLowerCase() === background.toLowerCase()) {
                    issues.push({
                        unitId: unit.id,
                        kind: reportKind,
                        severity: "error",
                        code: "SLIDE_LOW_CONTRAST",
                        message: `슬라이드 ${slide.slideNumber}의 텍스트 색상(${obj.textColor})이 배경색과 동일합니다.`,
                        location: `slide[${slide.slideNumber}].${obj.id}`,
                    });
                }
            }
        }

        // 4. Pairwise overlap detection (ignoring connectors, frames, freehands, and card -> contained text-box pairings)
        for (let i = 0; i < visible.length; i++) {
            for (let j = i + 1; j < visible.length; j++) {
                const a = visible[i];
                const b = visible[j];
                if (isOverlayShapeKind(a.shapeKind) || isOverlayShapeKind(b.shapeKind)) continue;
                if (a.type === "shape" && b.type === "text-box" && isContainedIn(b.frame, a.frame)) continue;
                if (b.type === "shape" && a.type === "text-box" && isContainedIn(a.frame, b.frame)) continue;

                const area = rectsOverlapArea(a.frame, b.frame);
                const minArea = Math.min(a.frame.width * a.frame.height, b.frame.width * b.frame.height);
                if (minArea > 0 && area / minArea > 0.18) {
                    issues.push({
                        unitId: unit.id,
                        kind: reportKind,
                        severity: "warning",
                        code: "SLIDE_OBJECT_OVERLAP",
                        message: `슬라이드 ${slide.slideNumber}의 두 오브젝트(${a.id}, ${b.id})가 겹쳐 있습니다.`,
                        location: `slide[${slide.slideNumber}].${a.id}`,
                        autoFixable: true,
                    });
                }
            }
        }
    }

    return summarizeReport(unit.id, reportKind, issues);
}

/**
 * Semantic linter for DocOffice Forms units.
 * Validates input field presence, select options, regex patterns, conditional field references, and target sheet/database bindings.
 */
export function lintFormUnit(workspace: Workspace, unit: DocUnit): UnitLintReport {
    const form = new FormFacade(workspace, unit);
    const spec = form.getSpec();
    const issues: LintIssue[] = [];

    const inputFields = spec.fields.filter(f => f.type !== "page_break");
    if (inputFields.length === 0) {
        issues.push({
            unitId: unit.id,
            kind: "form",
            severity: "warning",
            code: "FORM_NO_INPUT_FIELDS",
            message: "폼에 응답을 수집할 입력 필드가 없습니다.",
            location: "fields",
        });
    }

    const fieldIndexById = new Map<string, number>();
    spec.fields.forEach((f, idx) => fieldIndexById.set(f.id, idx));

    spec.fields.forEach((field, idx) => {
        if (field.type === "select" && (!field.options || field.options.filter(o => o.trim() !== "").length === 0)) {
            issues.push({
                unitId: unit.id,
                kind: "form",
                severity: "error",
                code: "FORM_EMPTY_SELECT_OPTIONS",
                message: `선택형 필드("${field.label}")에 선택 옵션이 정의되지 않았습니다.`,
                location: `fields[${idx}] (${field.id})`,
            });
        }

        if (field.pattern) {
            try {
                new RegExp(field.pattern);
            } catch {
                issues.push({
                    unitId: unit.id,
                    kind: "form",
                    severity: "error",
                    code: "FORM_INVALID_PATTERN",
                    message: `필드("${field.label}")의 정규식 패턴(${field.pattern})이 유효하지 않습니다.`,
                    location: `fields[${idx}] (${field.id})`,
                });
            }
        }

        if (field.conditionFieldId) {
            const targetIdx = fieldIndexById.get(field.conditionFieldId);
            if (targetIdx === undefined) {
                issues.push({
                    unitId: unit.id,
                    kind: "form",
                    severity: "error",
                    code: "FORM_BROKEN_CONDITION_REF",
                    message: `필드("${field.label}")의 조건 참조 대상(${field.conditionFieldId})이 존재하지 않습니다.`,
                    location: `fields[${idx}] (${field.id})`,
                });
            } else if (targetIdx >= idx) {
                issues.push({
                    unitId: unit.id,
                    kind: "form",
                    severity: "warning",
                    code: "FORM_FORWARD_CONDITION_REF",
                    message: `필드("${field.label}")가 뒤쪽 또는 자기 자신 필드(${field.conditionFieldId})를 조건으로 참조합니다.`,
                    location: `fields[${idx}] (${field.id})`,
                });
            }
        }
    });

    if (spec.targetDatabaseId) {
        const dbMeta = workspace.getUnitMeta(spec.targetDatabaseId);
        if (dbMeta && dbMeta.kind !== "database") {
            issues.push({
                unitId: unit.id,
                kind: "form",
                severity: "error",
                code: "FORM_INVALID_TARGET_DATABASE",
                message: `응답 대상(${spec.targetDatabaseId})이 데이터베이스 유닛이 아닙니다 (${dbMeta.kind}).`,
                location: "targetDatabaseId",
            });
        }
    } else if (spec.targetSheetId) {
        const targetMeta = workspace.getUnitMeta(spec.targetSheetId);
        if (targetMeta && targetMeta.kind !== "sheet" && targetMeta.kind !== "database") {
            issues.push({
                unitId: unit.id,
                kind: "form",
                severity: "error",
                code: "FORM_INVALID_TARGET_SHEET",
                message: `응답 대상(${spec.targetSheetId})이 시트/데이터베이스 유닛이 아닙니다 (${targetMeta.kind}).`,
                location: "targetSheetId",
            });
        }
    }

    return summarizeReport(unit.id, "form", issues);
}

/**
 * Semantic linter for DocOffice Database units.
 * Validates schema columns, select options, relation unit links, rollup target configurations, and view column references.
 */
export function lintDatabaseUnit(workspace: Workspace, unit: DocUnit): UnitLintReport {
    const db = new DatabaseFacade(workspace, unit);
    const spec = db.getSpec();
    const issues: LintIssue[] = [];

    if (spec.columns.length === 0) {
        issues.push({
            unitId: unit.id,
            kind: "database",
            severity: "error",
            code: "DB_NO_COLUMNS",
            message: "데이터베이스에 컬럼이 하나도 정의되어 있지 않습니다.",
            location: "columns",
        });
        return summarizeReport(unit.id, "database", issues);
    }

    const colById = new Map(spec.columns.map(c => [c.id, c]));

    for (const col of spec.columns) {
        if ((col.type === "select" || col.type === "multi_select") && (!col.options || col.options.length === 0)) {
            issues.push({
                unitId: unit.id,
                kind: "database",
                severity: "warning",
                code: "DB_SELECT_NO_OPTIONS",
                message: `선택형 컬럼("${col.name}")에 옵션 목록이 비어 있습니다.`,
                location: `column:${col.id}`,
            });
        }

        if (col.type === "relation") {
            if (!col.relationUnitId) {
                issues.push({
                    unitId: unit.id,
                    kind: "database",
                    severity: "error",
                    code: "DB_RELATION_MISSING_TARGET",
                    message: `Relation 컬럼("${col.name}")에 대상 데이터베이스 ID가 설정되지 않았습니다.`,
                    location: `column:${col.id}`,
                });
            } else {
                const targetMeta = workspace.getUnitMeta(col.relationUnitId);
                if (!targetMeta || targetMeta.kind !== "database") {
                    issues.push({
                        unitId: unit.id,
                        kind: "database",
                        severity: "error",
                        code: "DB_RELATION_BROKEN_TARGET",
                        message: `Relation 컬럼("${col.name}")의 대상 데이터베이스(${col.relationUnitId})를 찾을 수 없습니다.`,
                        location: `column:${col.id}`,
                    });
                }
            }
        }

        if (col.type === "rollup") {
            const relCol = col.rollupRelationColId ? colById.get(col.rollupRelationColId) : undefined;
            if (!relCol || relCol.type !== "relation") {
                issues.push({
                    unitId: unit.id,
                    kind: "database",
                    severity: "error",
                    code: "DB_ROLLUP_INVALID_RELATION",
                    message: `Rollup 컬럼("${col.name}")이 유효한 Relation 컬럼을 참조하지 않습니다.`,
                    location: `column:${col.id}`,
                });
            } else if ((col.rollupAgg === "sum" || col.rollupAgg === "avg") && !col.rollupTargetColId) {
                issues.push({
                    unitId: unit.id,
                    kind: "database",
                    severity: "error",
                    code: "DB_ROLLUP_MISSING_TARGET_COL",
                    message: `Rollup 컬럼("${col.name}", ${col.rollupAgg})에 집계 대상 컬럼이 지정되지 않았습니다.`,
                    location: `column:${col.id}`,
                });
            }
        }
    }

    for (const view of spec.views) {
        if (view.groupByColId && !colById.has(view.groupByColId)) {
            issues.push({
                unitId: unit.id,
                kind: "database",
                severity: "warning",
                code: "DB_VIEW_BROKEN_GROUP_COL",
                message: `뷰("${view.name}")의 그룹 기준 컬럼(${view.groupByColId})이 존재하지 않습니다.`,
                location: `view:${view.id}`,
            });
        }
        if (view.dateColId && !colById.has(view.dateColId)) {
            issues.push({
                unitId: unit.id,
                kind: "database",
                severity: "warning",
                code: "DB_VIEW_BROKEN_DATE_COL",
                message: `뷰("${view.name}")의 날짜 기준 컬럼(${view.dateColId})이 존재하지 않습니다.`,
                location: `view:${view.id}`,
            });
        }
    }

    return summarizeReport(unit.id, "database", issues);
}

/**
 * Semantic linter for DocOffice Notebook units.
 * Catches cell execution errors, duplicate cell names, empty SQL/JS code cells, and out-of-range parameters.
 */
export function lintNotebookUnit(workspace: Workspace, unit: DocUnit): UnitLintReport {
    const nb = new NotebookFacade(workspace, unit);
    const spec = nb.getSpec();
    const issues: LintIssue[] = [];

    if (spec.cells.length === 0) {
        issues.push({
            unitId: unit.id,
            kind: "notebook",
            severity: "warning",
            code: "NB_EMPTY",
            message: "노트북에 셀이 하나도 없습니다.",
            location: "cells",
        });
    }

    const seenNames = new Set<string>();
    spec.cells.forEach((cell, idx) => {
        const cleanName = cell.name.trim();
        if (cleanName) {
            if (seenNames.has(cleanName)) {
                issues.push({
                    unitId: unit.id,
                    kind: "notebook",
                    severity: "error",
                    code: "NB_DUPLICATE_CELL_NAME",
                    message: `노트북 셀 이름("${cleanName}")이 중복되어 바인딩 참조가 모호합니다.`,
                    location: `cells[${idx}] (${cell.id})`,
                });
            }
            seenNames.add(cleanName);
        }

        if ((cell.type === "sql" || cell.type === "js") && !cell.source.trim()) {
            issues.push({
                unitId: unit.id,
                kind: "notebook",
                severity: "warning",
                code: "NB_EMPTY_CODE_CELL",
                message: `${cell.type.toUpperCase()} 셀("${cell.name || cell.id}")의 소스 코드가 비어 있습니다.`,
                location: `cells[${idx}] (${cell.id})`,
            });
        }

        if (cell.outputKind === "error") {
            let errDetail = "실행 오류";
            try {
                const parsed = JSON.parse(cell.outputJson) as {error?: string; message?: string};
                errDetail = parsed.error ?? parsed.message ?? errDetail;
            } catch {
                if (cell.outputJson) errDetail = cell.outputJson.slice(0, 80);
            }
            issues.push({
                unitId: unit.id,
                kind: "notebook",
                severity: "error",
                code: "NB_CELL_RUNTIME_ERROR",
                message: `셀("${cell.name || cell.id}") 실행 오류: ${errDetail}`,
                location: `cells[${idx}] (${cell.id})`,
            });
        }
    });

    for (const param of spec.params ?? []) {
        if (param.kind === "slider" && typeof param.min === "number" && typeof param.max === "number") {
            const numVal = Number(param.value);
            if (!Number.isFinite(numVal) || numVal < param.min || numVal > param.max) {
                issues.push({
                    unitId: unit.id,
                    kind: "notebook",
                    severity: "warning",
                    code: "NB_PARAM_OUT_OF_RANGE",
                    message: `파라미터("${param.name}") 값(${param.value})이 범위(${param.min}~${param.max})를 벗어났습니다.`,
                    location: `param:${param.id}`,
                });
            }
        }
    }

    return summarizeReport(unit.id, "notebook", issues);
}

/**
 * Semantic linter bridge for Spec Studio (`spec`) units, normalizing `SpecFacade.lint()` into `UnitLintReport`.
 */
export function lintSpecUnit(workspace: Workspace, unit: DocUnit): UnitLintReport {
    const specFacade = new SpecFacade(workspace, unit);
    const report = specFacade.lint();
    const issues: LintIssue[] = report.issues
        .filter(i => i.severity === "error" || i.severity === "warning")
        .map(i => ({
            unitId: unit.id,
            kind: "spec",
            severity: i.severity === "error" ? "error" : "warning",
            code: i.code,
            message: i.message,
            location: i.location,
            autoFixable: i.autoFixable,
        }));
    return summarizeReport(unit.id, "spec", issues);
}
