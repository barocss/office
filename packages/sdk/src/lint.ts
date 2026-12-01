import type {DocUnit, SheetUnit} from "@barocss/office-core";
import {extractNodeText, extractOutline} from "@barocss/office-doc";
import {SafeFormulaEvaluator, colIndexToLabel, parseValidationRule, validateCellValue} from "@barocss/office-sheet";
import type {FormulaEvaluatorOptions} from "@barocss/office-sheet";
import {extractSlideDeck} from "@barocss/office-slide";
import type {SlideObjectView} from "@barocss/office-slide";

export type LintSeverity = "error" | "warning";

export interface LintIssue {
    unitId: string;
    kind: "doc" | "sheet" | "slide";
    severity: LintSeverity;
    code: string;
    message: string;
    location: string;
    autoFixable?: boolean;
}

export interface UnitLintReport {
    unitId: string;
    kind: "doc" | "sheet" | "slide";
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

function summarizeReport(unitId: string, kind: "doc" | "sheet" | "slide", issues: LintIssue[]): UnitLintReport {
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
    const entries = unit.readRange({row: 0, column: 0, rowCount: maxRows, columnCount: maxCols, limit: 10_000});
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

/**
 * Geometric & visual layout linter for DocOffice Slides units.
 * Detects out-of-canvas frames, colliding sibling objects, text overflow estimates, and contrast issues.
 */
export function lintSlideUnit(unit: DocUnit): UnitLintReport {
    const isInfiniteBoard = unit.id.startsWith("board-") || unit.kind === "board";
    const deck = extractSlideDeck(unit);
    const issues: LintIssue[] = [];

    if (deck.length === 0) {
        issues.push({
            unitId: unit.id,
            kind: "slide",
            severity: "error",
            code: "SLIDE_EMPTY_DECK",
            message: "슬라이드가 1장도 없습니다.",
            location: "deck",
        });
        return summarizeReport(unit.id, "slide", issues);
    }

    for (const slide of deck) {
        const visible = slide.objects.filter(o => !o.hidden);
        const {width: cw, height: ch, background} = slide.canvas;

        if (visible.length === 0) {
            issues.push({
                unitId: unit.id,
                kind: "slide",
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
                    kind: "slide",
                    severity: "error",
                    code: "SLIDE_OUT_OF_BOUNDS",
                    message: `슬라이드 ${slide.slideNumber}의 오브젝트(${obj.id})가 캔버스(${cw}×${ch}) 경계를 벗어났습니다.`,
                    location: `slide[${slide.slideNumber}].${obj.id}`,
                    autoFixable: true,
                });
            }

            // 2. Text overflow estimate
            const txt = obj.type === "text-box" ? (obj.text ?? "") : (obj.label ?? "");
            if (txt.length > 0 && obj.shapeKind !== "line" && obj.shapeKind !== "arrow") {
                const fontSize = obj.fontSize ?? (f.y < 180 && f.width > 500 ? 40 : 22);
                const charsPerLine = Math.max(4, Math.floor((f.width - 24) / (fontSize * 0.62)));
                const lines = txt.split("\n").reduce((acc, l) => acc + Math.max(1, Math.ceil(l.length / charsPerLine)), 0);
                const estHeight = lines * fontSize * 1.38 + 16;
                if (estHeight > f.height + 14) {
                    issues.push({
                        unitId: unit.id,
                        kind: "slide",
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
                        kind: "slide",
                        severity: "error",
                        code: "SLIDE_LOW_CONTRAST",
                        message: `슬라이드 ${slide.slideNumber}의 텍스트 색상(${obj.textColor})이 배경색과 동일합니다.`,
                        location: `slide[${slide.slideNumber}].${obj.id}`,
                    });
                }
            }
        }

        // 4. Pairwise overlap detection (ignoring intentional background card -> contained text-box pairings)
        for (let i = 0; i < visible.length; i++) {
            for (let j = i + 1; j < visible.length; j++) {
                const a = visible[i];
                const b = visible[j];
                if (a.shapeKind === "line" || b.shapeKind === "line") continue;
                // Intentional design pattern: a shape card containing a text-box label on top
                if (a.type === "shape" && b.type === "text-box" && isContainedIn(b.frame, a.frame)) continue;
                if (b.type === "shape" && a.type === "text-box" && isContainedIn(a.frame, b.frame)) continue;

                const area = rectsOverlapArea(a.frame, b.frame);
                const minArea = Math.min(a.frame.width * a.frame.height, b.frame.width * b.frame.height);
                if (minArea > 0 && area / minArea > 0.18) {
                    issues.push({
                        unitId: unit.id,
                        kind: "slide",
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

    return summarizeReport(unit.id, "slide", issues);
}
