import type {NodeJSON} from "@barocss/doc-sync";
import {extractNodeText, extractOutline} from "@barocss/office-doc";
import {SafeFormulaEvaluator, colIndexToLabel, formatCellValue} from "@barocss/office-sheet";
import type {NumberFormatPreset} from "@barocss/office-sheet";
import {appendSlide, createShapeNode, createTextBoxNode, extractSlideDeck} from "@barocss/office-slide";
import {DocUnit, SheetUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {BINDING_TOKEN_RE, formatBindingDisplay, listCrossUnitBindings} from "./binding.js";
import {lintDocUnit, lintSheetUnit, lintSlideUnit} from "./lint.js";

export interface WorkspaceSearchHit {
    unitId: string;
    kind: "doc" | "sheet" | "slide";
    location: string;
    snippet: string;
    score: number;
}

export interface WorkspaceSearchResult {
    query: string;
    totalHits: number;
    hits: WorkspaceSearchHit[];
}

export interface WorkspaceContextPack {
    unitCount: number;
    docs: Array<{
        unitId: string;
        title: string;
        blockCount: number;
        outline: Array<{level: number; text: string}>;
        excerpt: string;
        lintOk: boolean;
    }>;
    sheets: Array<{
        unitId: string;
        title: string;
        headers: string[];
        rowCount: number;
        formulaCount: number;
        previewRows: string[][];
        lintOk: boolean;
    }>;
    slides: Array<{
        unitId: string;
        title: string;
        slideCount: number;
        slides: Array<{slideNumber: number; title: string; objectCount: number; notes: string}>;
        lintOk: boolean;
    }>;
    bindings: {total: number; stale: number; errors: number};
}

export interface GenerateDeckFromDocOptions {
    docUnitId: string;
    slideUnitId: string;
    /** Replace existing slides in the target deck (default false = append). */
    replace?: boolean;
    /** Design theme preset applied to generated slides. */
    theme?: "clean-paper" | "executive-navy" | "warm-editorial" | "tech-violet";
}

export interface GenerateDeckResult {
    docUnitId: string;
    slideUnitId: string;
    slidesGenerated: number;
    totalSlides: number;
    lintOk: boolean;
}

const DECK_THEME_PALETTES = {
    "clean-paper": {
        bg: "#ffffff",
        accentBar: "#2563eb",
        cards: [
            {fill: "#eff6ff", stroke: "#2563eb"},
            {fill: "#ecfdf5", stroke: "#059669"},
            {fill: "#ede9fe", stroke: "#7c3aed"},
        ],
    },
    "executive-navy": {
        bg: "#0f172a",
        accentBar: "#38bdf8",
        cards: [
            {fill: "#1e293b", stroke: "#38bdf8"},
            {fill: "#1e293b", stroke: "#34d399"},
            {fill: "#1e293b", stroke: "#a78bfa"},
        ],
    },
    "warm-editorial": {
        bg: "#faf7f2",
        accentBar: "#d97706",
        cards: [
            {fill: "#fef3c7", stroke: "#d97706"},
            {fill: "#ffedd5", stroke: "#ea580c"},
            {fill: "#f5f5f4", stroke: "#78716c"},
        ],
    },
    "tech-violet": {
        bg: "#f5f3ff",
        accentBar: "#6366f1",
        cards: [
            {fill: "#ffffff", stroke: "#6366f1"},
            {fill: "#eef2ff", stroke: "#4f46e5"},
            {fill: "#fdf4ff", stroke: "#a855f7"},
        ],
    },
} as const;

/**
 * Unified semantic search across ALL Docs, Sheets (formulas + evaluated values), and Slides (text, labels, notes).
 */
export function searchWorkspace(workspace: Workspace, query: string, limit = 30): WorkspaceSearchResult {
    const q = query.trim().toLowerCase();
    if (!q) return {query, totalHits: 0, hits: []};

    const hits: WorkspaceSearchHit[] = [];

    for (const meta of workspace.listUnits()) {
        const unit = workspace.openUnit(meta.id);

        if (meta.kind === "doc" && unit instanceof DocUnit) {
            const children = unit.readModel().children ?? [];
            children.forEach((node, idx) => {
                const raw = formatBindingDisplay(extractNodeText(node).trim());
                const lower = raw.toLowerCase();
                const pos = lower.indexOf(q);
                if (pos >= 0) {
                    const isHeading = node.type.startsWith("heading");
                    hits.push({
                        unitId: meta.id,
                        kind: "doc",
                        location: `block[${idx}] (${node.type})`,
                        snippet: raw.slice(Math.max(0, pos - 24), pos + 80),
                        score: (isHeading ? 3 : 1) + (lower.startsWith(q) ? 1 : 0),
                    });
                }
            });
        } else if (meta.kind === "sheet" && unit instanceof SheetUnit) {
            const entries = unit.readRange({
                row: 0,
                column: 0,
                rowCount: Math.max(200, unit.rows),
                columnCount: Math.max(52, unit.columns),
                limit: 10_000,
            });
            const ev = new SafeFormulaEvaluator(unit);
            for (const e of entries) {
                const formula = typeof e.cell.formula === "string" ? e.cell.formula : "";
                const evalVal = ev.evaluateCell(e.row, e.column);
                const fmt = (typeof e.cell.numberFormat === "string" ? e.cell.numberFormat : "general") as NumberFormatPreset;
                const formatted = formatCellValue(evalVal, fmt);
                const combined = `${formula} ${formatted} ${e.cell.note ?? ""}`.trim();
                if (combined.toLowerCase().includes(q)) {
                    const ref = `${colIndexToLabel(e.column)}${e.row + 1}`;
                    hits.push({
                        unitId: meta.id,
                        kind: "sheet",
                        location: ref,
                        snippet: formula ? `${formula} → ${formatted}` : formatted,
                        score: e.row === 0 ? 3 : 2,
                    });
                }
            }
        } else if (meta.kind === "slide" && unit instanceof DocUnit) {
            const deck = extractSlideDeck(unit);
            for (const slide of deck) {
                if (slide.title.toLowerCase().includes(q) || slide.notes.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "slide",
                        location: `slide[${slide.slideNumber}]`,
                        snippet: slide.title.toLowerCase().includes(q) ? slide.title : `노트: ${slide.notes.slice(0, 80)}`,
                        score: 3,
                    });
                }
                for (const obj of slide.objects) {
                    const text = formatBindingDisplay((obj.text ?? obj.label ?? "").trim());
                    if (text && text.toLowerCase().includes(q)) {
                        hits.push({
                            unitId: meta.id,
                            kind: "slide",
                            location: `slide[${slide.slideNumber}].${obj.id}`,
                            snippet: text.slice(0, 90),
                            score: 2,
                        });
                    }
                }
            }
        }
    }

    hits.sort((a, b) => b.score - a.score);
    return {query, totalHits: hits.length, hits: hits.slice(0, limit)};
}

/**
 * Generates a token-efficient structured AI Context Pack summarizing the entire multi-unit office workspace.
 */
export function summarizeWorkspace(workspace: Workspace): WorkspaceContextPack {
    const docs: WorkspaceContextPack["docs"] = [];
    const sheets: WorkspaceContextPack["sheets"] = [];
    const slides: WorkspaceContextPack["slides"] = [];

    for (const meta of workspace.listUnits()) {
        const unit = workspace.openUnit(meta.id);
        if (meta.kind === "doc" && unit instanceof DocUnit) {
            const model = unit.readModel();
            const children = model.children ?? [];
            const excerpt = children
                .slice(0, 4)
                .map(c => formatBindingDisplay(extractNodeText(c).trim()))
                .filter(Boolean)
                .join(" · ")
                .slice(0, 220);
            docs.push({
                unitId: meta.id,
                title: meta.title,
                blockCount: children.length,
                outline: extractOutline(model).map(o => ({level: o.level, text: o.text})),
                excerpt,
                lintOk: lintDocUnit(unit).ok,
            });
        } else if (meta.kind === "sheet" && unit instanceof SheetUnit) {
            const entries = unit.readRange({row: 0, column: 0, rowCount: 50, columnCount: 16, limit: 2000});
            const ev = new SafeFormulaEvaluator(unit);
            let maxR = 0;
            let maxC = 0;
            let formulaCount = 0;
            for (const e of entries) {
                if (e.row > maxR) maxR = e.row;
                if (e.column > maxC) maxC = e.column;
                if (e.cell.formula) formulaCount++;
            }
            const previewRows: string[][] = [];
            for (let r = 0; r <= Math.min(maxR, 8); r++) {
                const rowArr: string[] = [];
                for (let c = 0; c <= Math.min(maxC, 6); c++) {
                    const cell = unit.getCell(r, c);
                    const fmt = (typeof cell.numberFormat === "string" ? cell.numberFormat : "general") as NumberFormatPreset;
                    rowArr.push(formatCellValue(ev.evaluateCell(r, c), fmt));
                }
                if (rowArr.some(Boolean)) previewRows.push(rowArr);
            }
            sheets.push({
                unitId: meta.id,
                title: meta.title,
                headers: previewRows[0] ?? [],
                rowCount: maxR + 1,
                formulaCount,
                previewRows,
                lintOk: lintSheetUnit(unit).ok,
            });
        } else if (meta.kind === "slide" && unit instanceof DocUnit) {
            const deck = extractSlideDeck(unit);
            slides.push({
                unitId: meta.id,
                title: meta.title,
                slideCount: deck.length,
                slides: deck.map(s => ({
                    slideNumber: s.slideNumber,
                    title: s.title,
                    objectCount: s.objects.length,
                    notes: s.notes.slice(0, 100),
                })),
                lintOk: lintSlideUnit(unit).ok,
            });
        }
    }

    const b = listCrossUnitBindings(workspace);
    return {
        unitCount: docs.length + sheets.length + slides.length,
        docs,
        sheets,
        slides,
        bindings: {total: b.totalBindings, stale: b.staleCount, errors: b.errorCount},
    };
}

/**
 * Automatically synthesizes a clean, Lint-verified executive Slide Deck directly from a Docs unit
 * (preserving live {{sheet!Cell}} KPI bindings into structured KPI cards!).
 */
export function generateDeckFromDoc(workspace: Workspace, options: GenerateDeckFromDocOptions): GenerateDeckResult {
    const docUnit = workspace.openUnit(options.docUnitId);
    const slideUnit = workspace.openUnit(options.slideUnitId);
    if (!(docUnit instanceof DocUnit) || docUnit.kind !== "doc") {
        throw new Error(`Source ${options.docUnitId} is not a DocUnit("doc")`);
    }
    if (!(slideUnit instanceof DocUnit) || slideUnit.kind !== "slide") {
        throw new Error(`Target ${options.slideUnitId} is not a Slide DocUnit("slide")`);
    }

    const palette = DECK_THEME_PALETTES[options.theme ?? "clean-paper"];
    const children = docUnit.readModel().children ?? [];

    let deckTitle = workspace.getUnitMeta(options.docUnitId)?.title ?? "Executive Deck";
    let subtitle = "";
    const sections: Array<{heading: string; points: string[]}> = [];
    const discoveredBindings: Array<{token: string; label: string}> = [];

    let currentSec: {heading: string; points: string[]} | null = null;
    for (const node of children) {
        const raw = extractNodeText(node).trim();
        if (!raw) continue;

        // Collect live {{sheet!...}} bindings for a dedicated KPI slide
        for (const m of raw.matchAll(BINDING_TOKEN_RE)) {
            discoveredBindings.push({
                token: m[0],
                label: `${m[1]} · ${m[2].toUpperCase()}`,
            });
        }

        if (node.type === "heading1") {
            deckTitle = formatBindingDisplay(raw);
            continue;
        }
        if (node.type === "heading2" || node.type === "heading3") {
            currentSec = {heading: formatBindingDisplay(raw), points: []};
            sections.push(currentSec);
            continue;
        }
        if (!currentSec && !subtitle && node.type === "paragraph") {
            subtitle = formatBindingDisplay(raw).slice(0, 140);
            continue;
        }
        if (currentSec) {
            if (node.type === "table" && Array.isArray(node.children)) {
                const rows = node.children.slice(1, 5);
                for (const r of rows) {
                    const cells = (r.children ?? []).map(c => formatBindingDisplay(extractNodeText(c).trim())).filter(Boolean);
                    if (cells.length > 0) currentSec.points.push(cells.join(" — "));
                }
            } else {
                const clean = formatBindingDisplay(raw).slice(0, 110);
                if (clean) currentSec.points.push(clean);
            }
        }
    }

    if (options.replace) {
        const existingCount = slideUnit.readModel().children?.length ?? 0;
        if (existingCount > 0) {
            slideUnit.edit([{op: "delete", at: [0], count: existingCount}]);
        }
    }

    let created = 0;

    // 1. Cover Slide
    appendSlide(slideUnit, {
        title: deckTitle,
        background: palette.bg,
        notes: `Docs(${options.docUnitId})에서 자동 생성된 표지 슬라이드`,
        objects: [
            createShapeNode({
                kind: "rectangle",
                frame: {x: 80, y: 72, width: 1120, height: 14, z: 1},
                fill: palette.accentBar,
                stroke: palette.accentBar,
            }),
            createTextBoxNode({
                text: deckTitle,
                frame: {x: 80, y: 180, width: 1120, height: 110, z: 10},
                bold: true,
            }),
            createTextBoxNode({
                text: subtitle || `${sections.length}개 핵심 섹션 요약 · DocOffice AI Harness`,
                frame: {x: 80, y: 316, width: 1080, height: 120, z: 11},
            }),
        ],
    });
    created++;

    // 2. Section Slides (up to 4 structured cards/points slides)
    for (const sec of sections.slice(0, 4)) {
        const pts = sec.points.slice(0, 3);
        const objects: NodeJSON[] = [
            createTextBoxNode({
                text: sec.heading,
                frame: {x: 80, y: 64, width: 1120, height: 84, z: 10},
                bold: true,
            }),
        ];
        if (pts.length > 0) {
            const gap = 24;
            const totalW = 1120 - gap * (pts.length - 1);
            const cardW = Math.floor(totalW / pts.length);
            pts.forEach((pt, idx) => {
                const c = palette.cards[idx % palette.cards.length];
                objects.push({
                    type: "shape",
                    attrs: {
                        kind: "rectangle",
                        x: 80 + idx * (cardW + gap),
                        y: 204,
                        width: cardW,
                        height: 320,
                        rotation: 0,
                        z: 2 + idx,
                        fill: c.fill,
                        stroke: c.stroke,
                        strokeWidth: 2,
                        radius: 14,
                        label: pt,
                    },
                });
            });
        }
        appendSlide(slideUnit, {
            title: sec.heading,
            background: palette.bg,
            notes: `섹션 "${sec.heading}" 요약 (${pts.length}개 핵심 포인트)`,
            objects,
        });
        created++;
    }

    // 3. Dedicated Live KPI Slide if any {{sheet!...}} bindings were found in the Doc!
    if (discoveredBindings.length > 0) {
        const unique = discoveredBindings.slice(0, 3);
        const gap = 28;
        const cardW = Math.floor((1120 - gap * (unique.length - 1)) / unique.length);
        const objects: NodeJSON[] = [
            createTextBoxNode({
                text: "실시간 시트 연동 핵심 KPI",
                frame: {x: 80, y: 64, width: 1120, height: 84, z: 10},
                bold: true,
            }),
            ...unique.map((b, idx) => {
                const c = palette.cards[idx % palette.cards.length];
                return {
                    type: "shape",
                    attrs: {
                        kind: "rectangle",
                        x: 80 + idx * (cardW + gap),
                        y: 210,
                        width: cardW,
                        height: 290,
                        rotation: 0,
                        z: 2 + idx,
                        fill: c.fill,
                        stroke: c.stroke,
                        strokeWidth: 2,
                        radius: 16,
                        label: `${b.token}\n${b.label}`,
                    },
                } satisfies NodeJSON;
            }),
        ];
        appendSlide(slideUnit, {
            title: "실시간 시트 KPI",
            background: palette.bg,
            notes: "Sheets 셀에 실시간 바인딩된 KPI 카드 슬라이드",
            objects,
        });
        created++;
    }

    const finalLint = lintSlideUnit(slideUnit);
    return {
        docUnitId: options.docUnitId,
        slideUnitId: options.slideUnitId,
        slidesGenerated: created,
        totalSlides: extractSlideDeck(slideUnit).length,
        lintOk: finalLint.ok,
    };
}
