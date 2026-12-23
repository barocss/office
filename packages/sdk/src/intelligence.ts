import type {NodeJSON} from "@barocss/doc-sync";
import {extractNodeText, extractOutline} from "@barocss/office-doc";
import type {OfficeUnitKind} from "@barocss/office-schemas";
import {SafeFormulaEvaluator, colIndexToLabel, formatCellValue} from "@barocss/office-sheet";
import type {NumberFormatPreset} from "@barocss/office-sheet";
import {appendSlide, createShapeNode, createTextBoxNode, extractSlideDeck} from "@barocss/office-slide";
import {DocUnit, SheetUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {BINDING_TOKEN_RE, formatBindingDisplay, getWorkspaceNamedRangesMap, listCrossUnitBindings} from "./binding.js";
import {DatabaseFacade} from "./database.js";
import {FormFacade} from "./form.js";
import {
    lintDatabaseUnit,
    lintDocUnit,
    lintFormUnit,
    lintNotebookUnit,
    lintSheetUnit,
    lintSlideUnit,
    lintSpecUnit,
} from "./lint.js";
import {NotebookFacade} from "./notebook.js";
import {SpecFacade} from "./spec.js";

export interface WorkspaceSearchHit {
    unitId: string;
    kind: OfficeUnitKind;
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
    boards?: Array<{
        unitId: string;
        title: string;
        nodeCount: number;
        connectorCount: number;
        lintOk: boolean;
    }>;
    databases?: Array<{
        unitId: string;
        title: string;
        columnCount: number;
        recordCount: number;
        viewCount: number;
        columns: string[];
        lintOk: boolean;
    }>;
    notebooks?: Array<{
        unitId: string;
        title: string;
        cellCount: number;
        paramCount: number;
        cells: Array<{name: string; type: string; outputKind: string}>;
        lintOk: boolean;
    }>;
    specs?: Array<{
        unitId: string;
        title: string;
        specKey: string;
        status: string;
        readinessScore: number;
        sectionCount: number;
        requirementCount: number;
        lintOk: boolean;
    }>;
    forms?: Array<{
        unitId: string;
        title: string;
        fieldCount: number;
        responseCount: number;
        targetId: string;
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

function collectWorkspaceSheetsMap(workspace: Workspace): Record<string, SheetUnit> {
    const sheets: Record<string, SheetUnit> = {};
    for (const m of workspace.listUnits()) {
        if (m.kind === "sheet") {
            const s = workspace.openUnit(m.id);
            if (s instanceof SheetUnit) {
                sheets[m.id] = s;
                if (m.title) sheets[m.title] = s;
            }
        }
    }
    return sheets;
}

function extractNodeTextWithInlineBindings(node: NodeJSON): string {
    const chunks: string[] = [];
    const visitRuns = (runs: NonNullable<NodeJSON["runs"]>) => {
        for (const r of runs) {
            if ("text" in r) {
                chunks.push(r.text);
            } else if (r.type === "binding") {
                const u = String(r.attrs?.unitId ?? "");
                const ref = String(r.attrs?.ref ?? "");
                const cached = String(r.attrs?.cachedValue ?? "");
                chunks.push(cached ? `${cached} (${u}!${ref})` : `${u}!${ref}`);
            } else if (r.type === "mention") {
                chunks.push(String(r.attrs?.label ?? r.attrs?.id ?? ""));
            } else if (Array.isArray(r.runs)) {
                visitRuns(r.runs);
            }
        }
    };
    const visit = (cur: NodeJSON) => {
        if (Array.isArray(cur.runs) && cur.runs.length > 0) {
            visitRuns(cur.runs);
        }
        if (Array.isArray(cur.children)) {
            for (const c of cur.children) {
                visit(c);
                chunks.push(" ");
            }
        }
    };
    visit(node);
    const joined = chunks.join("").trim();
    return joined || extractNodeText(node).trim();
}

function collectInlineBindingNodes(node: NodeJSON, out: Array<{token: string; label: string}>): void {
    if (Array.isArray(node.runs)) {
        for (const r of node.runs) {
            if (!("text" in r) && r.type === "binding") {
                const unitId = String(r.attrs?.unitId ?? "").trim();
                const ref = String(r.attrs?.ref ?? "").trim();
                const fmt = String(r.attrs?.format ?? "").trim();
                const cached = String(r.attrs?.cachedValue ?? "").trim();
                if (unitId && ref) {
                    const fmtPart = fmt ? `:${fmt}` : "";
                    const valPart = cached ? `=${cached}` : "";
                    out.push({
                        token: `{{${unitId}!${ref}${fmtPart}${valPart}}}`,
                        label: `${unitId} · ${ref.toUpperCase()}`,
                    });
                }
            } else if (!("text" in r) && Array.isArray(r.runs)) {
                collectInlineBindingNodes({type: "span", runs: r.runs}, out);
            }
        }
    }
    if (Array.isArray(node.children)) {
        for (const child of node.children) {
            collectInlineBindingNodes(child, out);
        }
    }
}

/**
 * Unified semantic search across ALL 8 Core Office Apps:
 * Docs (text + inline binding CRDT runs), Sheets (formulas + cross-sheet evaluated values),
 * Slides & Boards (titles, notes, shapes, tables, chart series), Databases, Notebooks, Specs, and Forms.
 */
export function searchWorkspace(workspace: Workspace, query: string, limit = 30): WorkspaceSearchResult {
    const q = query.trim().toLowerCase();
    if (!q) return {query, totalHits: 0, hits: []};

    const hits: WorkspaceSearchHit[] = [];
    const sheetsMap = collectWorkspaceSheetsMap(workspace);

    for (const meta of workspace.listUnits()) {
        const unit = workspace.openUnit(meta.id);
        if (meta.title && meta.title.toLowerCase().includes(q)) {
            hits.push({
                unitId: meta.id,
                kind: meta.kind,
                location: "unit.title",
                snippet: meta.title,
                score: 4,
            });
        }

        if (meta.kind === "doc" && unit instanceof DocUnit) {
            const children = unit.readModel().children ?? [];
            children.forEach((node, idx) => {
                const raw = formatBindingDisplay(extractNodeTextWithInlineBindings(node));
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
                rowCount: unit.rows,
                columnCount: unit.columns,
                limit: 10_000,
            });
            const ev = new SafeFormulaEvaluator(unit, {sheets: sheetsMap, namedRanges: getWorkspaceNamedRangesMap(workspace)});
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
        } else if ((meta.kind === "slide" || meta.kind === "board") && unit instanceof DocUnit) {
            const hitKind: OfficeUnitKind = meta.kind === "board" || meta.id.startsWith("board-") ? "board" : "slide";
            const deck = extractSlideDeck(unit);
            for (const slide of deck) {
                if (slide.title.toLowerCase().includes(q) || slide.notes.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: hitKind,
                        location: `slide[${slide.slideNumber}]`,
                        snippet: slide.title.toLowerCase().includes(q) ? slide.title : `노트: ${slide.notes.slice(0, 80)}`,
                        score: 3,
                    });
                }
                for (const obj of slide.objects) {
                    const textParts: string[] = [formatBindingDisplay((obj.text ?? obj.label ?? "").trim())];
                    if (obj.tableRows?.length) {
                        textParts.push(obj.tableRows.map(r => r.join(" ")).join(" | "));
                    }
                    if (obj.chartTitle) textParts.push(obj.chartTitle);
                    if (obj.chartData?.length) {
                        textParts.push(obj.chartData.map(d => `${d.label}:${d.value}`).join(", "));
                    }
                    const combined = textParts.filter(Boolean).join(" · ").trim();
                    if (combined && combined.toLowerCase().includes(q)) {
                        hits.push({
                            unitId: meta.id,
                            kind: hitKind,
                            location: `slide[${slide.slideNumber}].${obj.id}`,
                            snippet: combined.slice(0, 96),
                            score: 2,
                        });
                    }
                }
            }
        } else if (meta.kind === "database" && unit instanceof DocUnit) {
            const db = new DatabaseFacade(workspace, unit);
            const spec = db.getSpec();
            for (const col of spec.columns) {
                const colStr = `${col.name} ${col.type} ${(col.options ?? []).join(" ")}`.trim();
                if (colStr.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "database",
                        location: `column:${col.id}`,
                        snippet: `[${col.type}] ${col.name}`,
                        score: 3,
                    });
                }
            }
            for (const rec of spec.records) {
                const fieldPairs = spec.columns.map(col => {
                    const val = col.type === "rollup" ? db.resolveRollupValue(rec, col) : rec.values[col.id];
                    const str = Array.isArray(val) ? val.join(", ") : val === null || val === undefined ? "" : String(val);
                    return str ? `${col.name}: ${str}` : "";
                });
                const combined = fieldPairs.filter(Boolean).join(" · ");
                if (combined.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "database",
                        location: `record:${rec.id}`,
                        snippet: combined.slice(0, 100),
                        score: 2,
                    });
                }
            }
        } else if (meta.kind === "notebook" && unit instanceof DocUnit) {
            const nb = new NotebookFacade(workspace, unit);
            const spec = nb.getSpec();
            for (const cell of spec.cells) {
                const combined = `${cell.name} ${cell.source} ${cell.outputJson}`.trim();
                if (combined.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "notebook",
                        location: `cell:${cell.name || cell.id}`,
                        snippet: `[${cell.type}] ${cell.name}: ${cell.source.replace(/\s+/g, " ").slice(0, 72)}`,
                        score: 2,
                    });
                }
            }
        } else if (meta.kind === "spec" && unit instanceof DocUnit) {
            const specFacade = new SpecFacade(workspace, unit);
            const doc = specFacade.getSpec();
            const hdrText = `${doc.header.specKey} ${doc.header.title} ${doc.header.summary} ${doc.header.owner}`.trim();
            if (hdrText.toLowerCase().includes(q)) {
                hits.push({
                    unitId: meta.id,
                    kind: "spec",
                    location: `header (${doc.header.specKey})`,
                    snippet: `${doc.header.specKey}: ${doc.header.title}`,
                    score: 3,
                });
            }
            for (const sec of doc.sections) {
                const secText = `${sec.title} ${sec.body}`.trim();
                if (secText.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "spec",
                        location: `section:${sec.sectionKey}`,
                        snippet: `${sec.title} — ${sec.body.replace(/\s+/g, " ").slice(0, 76)}`,
                        score: 2,
                    });
                }
            }
            for (const req of doc.requirements) {
                const acText = req.acceptanceCriteria.map(a => a.text).join(" ");
                const reqText = `${req.reqId} ${req.title} ${req.userStory} ${acText}`.trim();
                if (reqText.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "spec",
                        location: req.reqId,
                        snippet: `[${req.reqId}] ${req.title}`,
                        score: 3,
                    });
                }
            }
            for (const dec of doc.decisions) {
                const decText = `${dec.decisionId} ${dec.title} ${dec.decision} ${dec.context}`.trim();
                if (decText.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "spec",
                        location: dec.decisionId,
                        snippet: `[${dec.decisionId}] ${dec.title}: ${dec.decision.slice(0, 64)}`,
                        score: 2,
                    });
                }
            }
        } else if (meta.kind === "form" && unit instanceof DocUnit) {
            const form = new FormFacade(workspace, unit);
            const spec = form.getSpec();
            for (const field of spec.fields) {
                const fText = `${field.label} ${(field.options ?? []).join(" ")} ${field.placeholder ?? ""}`.trim();
                if (fText.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "form",
                        location: `field:${field.id}`,
                        snippet: `[${field.type}] ${field.label}`,
                        score: 2,
                    });
                }
            }
            for (const resp of form.listResponses()) {
                const ansStr = Object.entries(resp.answers)
                    .map(([k, v]) => `${k}=${String(v ?? "")}`)
                    .join(" · ");
                if (ansStr.toLowerCase().includes(q)) {
                    hits.push({
                        unitId: meta.id,
                        kind: "form",
                        location: `response[${resp.rowIndex}]`,
                        snippet: ansStr.slice(0, 96),
                        score: 2,
                    });
                }
            }
        }
    }

    hits.sort((a, b) => b.score - a.score);
    return {query, totalHits: hits.length, hits: hits.slice(0, limit)};
}

/**
 * Generates a token-efficient structured AI Context Pack summarizing the entire multi-unit office workspace
 * across all 8 Core Office Apps.
 */
export function summarizeWorkspace(workspace: Workspace): WorkspaceContextPack {
    const docs: WorkspaceContextPack["docs"] = [];
    const sheets: WorkspaceContextPack["sheets"] = [];
    const slides: WorkspaceContextPack["slides"] = [];
    const boards: NonNullable<WorkspaceContextPack["boards"]> = [];
    const databases: NonNullable<WorkspaceContextPack["databases"]> = [];
    const notebooks: NonNullable<WorkspaceContextPack["notebooks"]> = [];
    const specs: NonNullable<WorkspaceContextPack["specs"]> = [];
    const forms: NonNullable<WorkspaceContextPack["forms"]> = [];
    const sheetsMap = collectWorkspaceSheetsMap(workspace);
    const allUnits = workspace.listUnits();

    for (const meta of allUnits) {
        const unit = workspace.openUnit(meta.id);
        if (meta.kind === "doc" && unit instanceof DocUnit) {
            const model = unit.readModel();
            const children = model.children ?? [];
            const excerpt = children
                .slice(0, 4)
                .map(c => formatBindingDisplay(extractNodeTextWithInlineBindings(c)))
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
            const entries = unit.readRange({row: 0, column: 0, rowCount: Math.min(50, unit.rows), columnCount: Math.min(16, unit.columns), limit: 2000});
            const ev = new SafeFormulaEvaluator(unit, {sheets: sheetsMap, namedRanges: getWorkspaceNamedRangesMap(workspace)});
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
                lintOk: lintSheetUnit(unit, Math.max(200, unit.rows), Math.max(52, unit.columns), {sheets: sheetsMap, namedRanges: getWorkspaceNamedRangesMap(workspace)}).ok,
            });
        } else if ((meta.kind === "board" || (meta.kind === "slide" && meta.id.startsWith("board-"))) && unit instanceof DocUnit) {
            const deck = extractSlideDeck(unit);
            const objs = deck[0]?.objects ?? [];
            const connectors = objs.filter(o => o.type === "shape" && (o.shapeKind === "arrow" || o.shapeKind === "line"));
            boards.push({
                unitId: meta.id,
                title: meta.title,
                nodeCount: objs.length - connectors.length,
                connectorCount: connectors.length,
                lintOk: lintSlideUnit(unit).ok,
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
        } else if (meta.kind === "database" && unit instanceof DocUnit) {
            const db = new DatabaseFacade(workspace, unit);
            const spec = db.getSpec();
            databases.push({
                unitId: meta.id,
                title: meta.title || spec.title,
                columnCount: spec.columns.length,
                recordCount: spec.records.length,
                viewCount: spec.views.length,
                columns: spec.columns.map(c => `${c.name} (${c.type})`),
                lintOk: lintDatabaseUnit(workspace, unit).ok,
            });
        } else if (meta.kind === "notebook" && unit instanceof DocUnit) {
            const nb = new NotebookFacade(workspace, unit);
            const spec = nb.getSpec();
            notebooks.push({
                unitId: meta.id,
                title: meta.title || spec.title,
                cellCount: spec.cells.length,
                paramCount: (spec.params ?? []).length,
                cells: spec.cells.map(c => ({name: c.name, type: c.type, outputKind: c.outputKind})),
                lintOk: lintNotebookUnit(workspace, unit).ok,
            });
        } else if (meta.kind === "spec" && unit instanceof DocUnit) {
            const specFacade = new SpecFacade(workspace, unit);
            const doc = specFacade.getSpec();
            const specLint = specFacade.lint();
            specs.push({
                unitId: meta.id,
                title: meta.title || doc.header.title,
                specKey: doc.header.specKey,
                status: doc.header.status,
                readinessScore: specLint.readinessScore,
                sectionCount: doc.sections.length,
                requirementCount: doc.requirements.length,
                lintOk: lintSpecUnit(workspace, unit).ok,
            });
        } else if (meta.kind === "form" && unit instanceof DocUnit) {
            const form = new FormFacade(workspace, unit);
            const spec = form.getSpec();
            forms.push({
                unitId: meta.id,
                title: meta.title || spec.title,
                fieldCount: spec.fields.filter(f => f.type !== "page_break").length,
                responseCount: form.listResponses().length,
                targetId: spec.targetDatabaseId || spec.targetSheetId || "auto",
                lintOk: lintFormUnit(workspace, unit).ok,
            });
        }
    }

    const b = listCrossUnitBindings(workspace);
    return {
        unitCount: allUnits.length,
        docs,
        sheets,
        slides,
        boards,
        databases,
        notebooks,
        specs,
        forms,
        bindings: {total: b.totalBindings, stale: b.staleCount, errors: b.errorCount},
    };
}

/**
 * Automatically synthesizes a clean, Lint-verified executive Slide Deck directly from a Docs unit
 * (preserving both `{{unit!ref}}` tokens and native inline `binding` CRDT runs into structured KPI cards,
 * and replacing existing slides safely without transiently emptying the slide container).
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
        collectInlineBindingNodes(node, discoveredBindings);
        const raw = extractNodeTextWithInlineBindings(node);
        if (!raw) continue;

        // Collect live {{sheet!...}} / {{nb!...}} bindings for a dedicated KPI slide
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

    const existingCount = options.replace ? (slideUnit.readModel().children?.length ?? 0) : 0;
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

    // 3. Dedicated Live KPI Slide if any {{sheet!...}} / {{nb!...}} or native inline binding CRDT runs were found!
    if (discoveredBindings.length > 0) {
        const seenTokens = new Set<string>();
        const unique = discoveredBindings.filter(b => {
            if (seenTokens.has(b.token)) return false;
            seenTokens.add(b.token);
            return true;
        }).slice(0, 3);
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
            notes: "Sheets·Notebook 셀에 실시간 바인딩된 KPI 카드 슬라이드",
            objects,
        });
        created++;
    }

    // Boundary-safe replace: remove old slides AFTER new slides are appended
    if (options.replace && existingCount > 0) {
        slideUnit.edit([{op: "delete", at: [0], count: existingCount}]);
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
