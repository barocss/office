import type {EditOp, NodeJSON, SparseCellPatch} from "@barocss/doc-sync";
import {ApiSpecFacade} from "./api-spec.js";
import {DashboardFacade} from "./dashboard.js";
import {DesignFacade} from "./design.js";
import {DiagramFacade} from "./diagram.js";
import {IssueTrackerFacade} from "./issue.js";
import {ScheduleFacade} from "./schedule.js";
import {TimelineFacade} from "./timeline.js";
import {DatabaseFacade} from "./database.js";
import {FlagsFacade} from "./flags.js";
import {FormFacade} from "./form.js";
import {MultiAgentCoordinator} from "./multi-agent.js";
import {NotebookFacade} from "./notebook.js";
import {SpecFacade, buildTraceabilityGraph} from "./spec.js";
import {WorkflowFacade} from "./workflow.js";
import type {TraceabilityGraph} from "./spec.js";
import {WorkspaceAutomationEngine, getAutomationEngine} from "./automations.js";
import {
    documentToDocxBytes,
    docxBytesToDocumentNodes,
    documentToHtml,
    documentToMarkdown,
    extractNodeText,
    extractOutline,
    findTextMatches,
    htmlToDocumentNodes,
    markdownToDocumentNodes,
} from "@barocss/office-doc";
import {
    SafeFormulaEvaluator,
    colIndexToLabel,
    computePivotSummary,
    extractBaseDataset,
    formatCellValue,
    parseCellRef,
    serializeValidationRule,
    sheetToCsv,
    sheetsToXlsxBytes,
} from "@barocss/office-sheet";
import type {BaseDataset, CustomFormulaFn, EvalValue, PivotSummaryResult, SheetValidationRule} from "@barocss/office-sheet";
import {
    addChart,
    addShape,
    addTable,
    addTextBox,
    appendSlide,
    appendSlideFromTemplate,
    connectSlideObjects,
    createShapeNode,
    createTextBoxNode,
    deleteSlideObjects,
    extractSlideDeck,
    pptxBytesToSlideNodes,
    slidesToPptxBytes,
    syncSlideConnectors,
    updateObjectFrame,
    updateShapeStyle,
    updateSlideBackground,
    updateTextBoxContent,
    updateTextBoxStyle,
} from "@barocss/office-slide";
import type {SlideChartDatum, SlideChartKind, SlideTemplateId, SlideView} from "@barocss/office-slide";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import type {CreateProjectInput} from "@barocss/office-core";
import type {ProjectRecord, ProjectStatus} from "@barocss/office-schemas";
import {getWorkspaceNamedRangesMap, listCrossUnitBindings, resolveSheetChartData, syncCrossUnitBindings} from "./binding.js";
import type {BindingSyncReport} from "./binding.js";
import {generateDeckFromDoc, searchWorkspace, summarizeWorkspace} from "./intelligence.js";
import type {GenerateDeckFromDocOptions, GenerateDeckResult, WorkspaceContextPack, WorkspaceSearchResult} from "./intelligence.js";
import {
    lintDatabaseUnit,
    lintDocUnit,
    lintFormUnit,
    lintNotebookUnit,
    lintSheetUnit,
    lintSlideUnit,
    lintSpecUnit,
} from "./lint.js";
import type {LintIssue, UnitLintReport, WorkspaceLintReport} from "./lint.js";
import type {
    OfficePlugin,
    OfficePluginLintRule,
    OfficePluginSummary,
    OfficePluginTool,
    OfficePluginToolDescriptor,
} from "./plugin.js";
import {renderDocUnitSvg, renderSheetUnitSvg, renderSlideUnitSvg, renderUnitPreview} from "./render.js";
import type {RenderPreviewOptions, UnitVisualPreview} from "./render.js";
import {buildWikiGraph} from "./wiki.js";
import type {WikiGraphReport} from "./wiki.js";

/**
 * High-level semantic Facade for DocOffice Docs units.
 * Designed so AI agents and scripts edit by meaning rather than fragile numeric CRDT paths.
 */
export class DocFacade {
    readonly unit: DocUnit;

    constructor(unit: DocUnit) {
        this.unit = unit;
    }

    get id(): string {
        return this.unit.id;
    }

    readText(): string {
        return (this.unit.readModel().children ?? []).map(c => extractNodeText(c)).join("\n");
    }

    readOutline() {
        return extractOutline(this.unit.readModel());
    }

    readBlocks(): Array<{index: number; type: string; text: string}> {
        return (this.unit.readModel().children ?? []).map((node, index) => ({
            index,
            type: node.type,
            text: extractNodeText(node),
        }));
    }

    appendSection(input: {
        heading?: string;
        level?: 1 | 2 | 3;
        body?: string;
        bullets?: string[];
        callout?: {tone?: "info" | "warning" | "success" | "ai"; text: string};
    }): this {
        const nodes: NodeJSON[] = [];
        if (input.heading) {
            const hType = input.level === 1 ? "heading1" : input.level === 3 ? "heading3" : "heading2";
            nodes.push({type: hType, runs: [{text: input.heading, marks: {}}]});
        }
        if (input.body) {
            for (const para of input.body.split(/\n+/).filter(Boolean)) {
                nodes.push({type: "paragraph", runs: [{text: para, marks: {}}]});
            }
        }
        if (input.bullets?.length) {
            nodes.push({
                type: "list",
                children: input.bullets.map(b => ({
                    type: "list-item",
                    attrs: {listType: "bullet", level: 0},
                    runs: [{text: b, marks: {}}],
                })),
            });
        }
        if (input.callout) {
            nodes.push({
                type: "callout",
                attrs: {tone: input.callout.tone ?? "ai", icon: "sparkle"},
                children: [{type: "paragraph", runs: [{text: input.callout.text, marks: {}}]}],
            });
        }
        if (nodes.length > 0) {
            const insertAt = this.unit.readModel().children?.length ?? 0;
            this.unit.edit([{op: "insert", at: [insertAt], content: nodes}]);
        }
        return this;
    }

    insertTableFromData(headers: readonly string[], rows: readonly (readonly string[])[]): this {
        if (headers.length === 0) return this;
        const makeCell = (text: string, bold = false): NodeJSON => ({
            type: "cell",
            children: [{type: "cell-body", children: [{type: "paragraph", runs: text ? [{text, marks: bold ? {bold: true} : {}}] : []}]}],
        });
        const tableNode: NodeJSON = {
            type: "table",
            attrs: {header: true},
            children: [
                {type: "row", children: headers.map(h => makeCell(h, true))},
                ...rows.map(r => ({
                    type: "row",
                    children: headers.map((_, c) => makeCell(r[c] ?? "")),
                })),
            ],
        };
        const insertAt = this.unit.readModel().children?.length ?? 0;
        this.unit.edit([{op: "insert", at: [insertAt], content: [tableNode]}]);
        return this;
    }

    replaceText(find: string, replacement: string): number {
        const q = find.trim().toLowerCase();
        if (!q) return 0;
        const model = this.unit.readModel();
        const leafMatches: Array<{path: number[]; crdtStart: number; crdtCount: number}> = [];

        const scanRunsText = (runs: readonly Record<string, unknown>[] | undefined): {text: string; offsets: number[]} => {
            let text = "";
            const offsets: number[] = [];
            let cur = 0;
            for (const run of runs ?? []) {
                if ("text" in run && typeof run.text === "string") {
                    for (let k = 0; k < run.text.length; k++) {
                        text += run.text[k];
                        offsets.push(cur + k);
                    }
                    cur += run.text.length;
                } else if ("runs" in run && Array.isArray(run.runs)) {
                    const sub = scanRunsText(run.runs as readonly Record<string, unknown>[]);
                    for (let k = 0; k < sub.text.length; k++) {
                        text += sub.text[k];
                        offsets.push(cur + sub.offsets[k]);
                    }
                    cur += sub.offsets.length;
                } else {
                    // Inline atom (mention, binding, footnote, inline-image) occupies 1 CRDT slot
                    text += "\uFFFC";
                    offsets.push(cur);
                    cur += 1;
                }
            }
            return {text, offsets};
        };

        const visit = (node: NodeJSON, path: number[]) => {
            if (node.type === "divider" || node.type === "page-break" || node.type === "image-block") return;
            if (Array.isArray(node.runs) && node.runs.length > 0) {
                const {text, offsets} = scanRunsText(node.runs as unknown as readonly Record<string, unknown>[]);
                const lower = text.toLowerCase();
                let pos = 0;
                while (pos <= lower.length - q.length) {
                    const idx = lower.indexOf(q, pos);
                    if (idx < 0) break;
                    const crdtStart = offsets[idx];
                    const crdtEnd = offsets[idx + q.length - 1] + 1;
                    leafMatches.push({path, crdtStart, crdtCount: crdtEnd - crdtStart});
                    pos = idx + q.length;
                }
            }
            if (Array.isArray(node.children)) {
                for (let i = 0; i < node.children.length; i++) {
                    visit(node.children[i], [...path, i]);
                }
            }
        };

        const topChildren = model.children ?? [];
        for (let i = 0; i < topChildren.length; i++) {
            visit(topChildren[i], [i]);
        }
        if (leafMatches.length === 0) return 0;

        const edits: EditOp[] = [];
        for (let i = leafMatches.length - 1; i >= 0; i--) {
            const m = leafMatches[i];
            edits.push({op: "delete", at: [...m.path, m.crdtStart], count: m.crdtCount});
            if (replacement) {
                edits.push({op: "insert", at: [...m.path, m.crdtStart], content: replacement});
            }
        }
        this.unit.edit(edits);
        return leafMatches.length;
    }

    importMarkdown(markdown: string, options: {replace?: boolean} = {}): number {
        const imported = markdownToDocumentNodes(markdown);
        if (imported.length === 0) return 0;
        const oldCount = (this.unit.readModel().children ?? []).length;
        this.unit.edit([{op: "insert", at: [oldCount], content: imported}]);
        if (options.replace && oldCount > 0) {
            this.unit.edit([{op: "delete", at: [0], count: oldCount}]);
        }
        return imported.length;
    }

    importHtml(html: string, options: {replace?: boolean} = {}): number {
        const imported = htmlToDocumentNodes(html);
        if (imported.length === 0) return 0;
        const oldCount = (this.unit.readModel().children ?? []).length;
        this.unit.edit([{op: "insert", at: [oldCount], content: imported}]);
        if (options.replace && oldCount > 0) {
            this.unit.edit([{op: "delete", at: [0], count: oldCount}]);
        }
        return imported.length;
    }

    exportMarkdown(): string {
        return documentToMarkdown(this.unit.readModel());
    }

    appendSheetEmbed(sheetUnitId: string, range = "A1:D6", title = ""): void {
        const len = this.unit.readModel().children?.length ?? 0;
        this.unit.edit([
            {
                op: "insert",
                at: [len],
                content: [
                    {
                        type: "embed",
                        attrs: {
                            kind: "sheet",
                            unitId: sheetUnitId,
                            range: range.toUpperCase(),
                            title: title || `${sheetUnitId}!${range.toUpperCase()}`,
                            src: "",
                        },
                    },
                ],
            },
        ]);
    }

    appendColumns(columns: string[][]): void {
        const count = columns.length >= 3 ? 3 : 2;
        const len = this.unit.readModel().children?.length ?? 0;
        this.unit.edit([
            {
                op: "insert",
                at: [len],
                content: [
                    {
                        type: "columns",
                        attrs: {count},
                        children: columns.slice(0, count).map(colLines => ({
                            type: "column",
                            children: (colLines.length > 0 ? colLines : [""]).map(text => ({
                                type: "paragraph",
                                runs: [{text, marks: {}}],
                            })),
                        })),
                    },
                ],
            },
        ]);
    }

    exportHtml(title = this.unit.id): string {
        return documentToHtml(this.unit.readModel(), title);
    }

    exportDocxBytes(): Uint8Array {
        return documentToDocxBytes(this.unit.readModel());
    }

    async importDocxBytes(bytes: Uint8Array, options: {replace?: boolean} = {}): Promise<number> {
        const imported = await docxBytesToDocumentNodes(bytes);
        if (imported.length === 0) return 0;
        const oldCount = (this.unit.readModel().children ?? []).length;
        this.unit.edit([{op: "insert", at: [oldCount], content: imported}]);
        if (options.replace && oldCount > 0) {
            this.unit.edit([{op: "delete", at: [0], count: oldCount}]);
        }
        return imported.length;
    }

    lint(): UnitLintReport {
        return lintDocUnit(this.unit);
    }
}

/**
 * Univer-style fluent Range Facade for batch cell mutations, formatting, and Data Validation.
 */
export class SheetRangeFacade {
    private readonly facade: SheetFacade;
    readonly r0: number;
    readonly r1: number;
    readonly c0: number;
    readonly c1: number;

    constructor(facade: SheetFacade, rangeRef: string) {
        const [a, b] = rangeRef.split(":");
        const s = parseCellRef(a);
        const e = parseCellRef(b ?? a);
        if (!s || !e) throw new Error(`Invalid range reference: ${rangeRef}`);
        this.facade = facade;
        this.r0 = Math.min(s.row, e.row);
        this.r1 = Math.max(s.row, e.row);
        this.c0 = Math.min(s.col, e.col);
        this.c1 = Math.max(s.col, e.col);
    }

    setValues(values: readonly (readonly (string | number | boolean | null)[])[]): this {
        for (let dr = 0; dr < values.length && this.r0 + dr <= this.r1; dr++) {
            const row = values[dr];
            for (let dc = 0; dc < row.length && this.c0 + dc <= this.c1; dc++) {
                const val = row[dc];
                if (typeof val === "string" && val.trim().startsWith("=")) {
                    this.facade.unit.setCell(this.r0 + dr, this.c0 + dc, {formula: val.trim(), value: null});
                } else {
                    this.facade.unit.setCell(this.r0 + dr, this.c0 + dc, {formula: "", value: val});
                }
            }
        }
        return this;
    }

    setStyle(
        patch: Partial<
            Pick<
                SparseCellPatch,
                | "bold"
                | "italic"
                | "underline"
                | "strike"
                | "fill"
                | "textColor"
                | "align"
                | "valign"
                | "fontFamily"
                | "fontSize"
                | "hyperlink"
                | "updatedBy"
                | "provenance"
            >
        >,
    ): this {
        for (let r = this.r0; r <= this.r1; r++) {
            for (let c = this.c0; c <= this.c1; c++) {
                this.facade.unit.setCell(r, c, patch);
            }
        }
        return this;
    }

    setNumberFormat(numberFormat: string): this {
        for (let r = this.r0; r <= this.r1; r++) {
            for (let c = this.c0; c <= this.c1; c++) {
                this.facade.unit.setCell(r, c, {numberFormat});
            }
        }
        return this;
    }

    setConditionalFormat(condFormat: string): this {
        for (let r = this.r0; r <= this.r1; r++) {
            for (let c = this.c0; c <= this.c1; c++) {
                this.facade.unit.setCell(r, c, {condFormat});
            }
        }
        return this;
    }

    setValidation(rule: SheetValidationRule | null): this {
        const serialized = serializeValidationRule(rule);
        for (let r = this.r0; r <= this.r1; r++) {
            for (let c = this.c0; c <= this.c1; c++) {
                this.facade.unit.setCell(r, c, {validation: serialized});
            }
        }
        return this;
    }

    clear(): this {
        for (let r = this.r0; r <= this.r1; r++) {
            for (let c = this.c0; c <= this.c1; c++) {
                this.facade.unit.setCell(r, c, {formula: "", value: null});
            }
        }
        return this;
    }

    getValues(): EvalValue[][] {
        const ev = this.facade.createEvaluator();
        const out: EvalValue[][] = [];
        for (let r = this.r0; r <= this.r1; r++) {
            const row: EvalValue[] = [];
            for (let c = this.c0; c <= this.c1; c++) {
                row.push(ev.evaluateCell(r, c));
            }
            out.push(row);
        }
        return out;
    }
}

/**
 * High-level semantic Facade for DocOffice Sheets units (A1 notation, RangeFacade, Named Ranges, Data Validation, safe evaluation, lint).
 */
const UNIT_NAMED_RANGES_STORE = new WeakMap<SheetUnit, Record<string, string>>();

function getUnitFallbackNamedRanges(unit: SheetUnit): Record<string, string> {
    let map = UNIT_NAMED_RANGES_STORE.get(unit);
    if (!map) {
        map = {};
        UNIT_NAMED_RANGES_STORE.set(unit, map);
    }
    return map;
}

export class SheetFacade {
    readonly unit: SheetUnit;
    private readonly sheets?: Record<string, SheetUnit>;
    private readonly customFunctions?: Record<string, CustomFormulaFn>;
    private readonly namedRanges: Record<string, string>;

    constructor(
        unit: SheetUnit,
        sheets?: Record<string, SheetUnit>,
        customFunctions?: Record<string, CustomFormulaFn>,
        namedRanges?: Record<string, string>,
    ) {
        this.unit = unit;
        this.sheets = sheets;
        this.customFunctions = customFunctions;
        this.namedRanges = namedRanges ?? getUnitFallbackNamedRanges(unit);
    }

    get id(): string {
        return this.unit.id;
    }

    range(rangeRef: string): SheetRangeFacade {
        return new SheetRangeFacade(this, rangeRef);
    }

    defineNamedRange(name: string, targetRef: string): this {
        const clean = name.trim().toUpperCase();
        if (!/^[A-Z_][A-Z0-9_]*$/.test(clean)) {
            throw new Error(`Invalid named range identifier: ${name}`);
        }
        this.namedRanges[clean] = targetRef.trim();
        return this;
    }

    getNamedRanges(): Record<string, string> {
        return {...this.namedRanges};
    }

    createEvaluator(): SafeFormulaEvaluator {
        return new SafeFormulaEvaluator(this.unit, {
            sheets: this.sheets,
            namedRanges: this.namedRanges,
            customFunctions: this.customFunctions,
        });
    }

    setCell(ref: string, valueOrFormula: string | number | boolean | null, style: SparseCellPatch = {}): this {
        const coord = parseCellRef(ref);
        if (!coord) throw new Error(`Invalid cell reference: ${ref}`);
        if (typeof valueOrFormula === "string" && valueOrFormula.trim().startsWith("=")) {
            this.unit.setCell(coord.row, coord.col, {...style, formula: valueOrFormula.trim(), value: null});
        } else {
            this.unit.setCell(coord.row, coord.col, {...style, formula: "", value: valueOrFormula});
        }
        return this;
    }

    evaluateCell(ref: string): EvalValue {
        const coord = parseCellRef(ref);
        if (!coord) throw new Error(`Invalid cell reference: ${ref}`);
        return this.createEvaluator().evaluateCell(coord.row, coord.col);
    }

    setTable(
        startRef: string,
        headers: readonly string[],
        rows: readonly (readonly (string | number | boolean | null)[])[],
        options: {numberFormatCols?: Record<number, string>; dataBarCols?: number[]} = {},
    ): this {
        const start = parseCellRef(startRef);
        if (!start) throw new Error(`Invalid start reference: ${startRef}`);
        headers.forEach((h, c) => {
            this.unit.setCell(start.row, start.col + c, {value: h, formula: "", bold: true, fill: "#f1f5f9"});
        });
        rows.forEach((row, r) => {
            row.forEach((val, c) => {
                const nf = options.numberFormatCols?.[c] ?? "";
                const cf = options.dataBarCols?.includes(c) ? "databar" : "";
                const style: SparseCellPatch = {
                    ...(nf ? {numberFormat: nf} : {}),
                    ...(cf ? {condFormat: cf} : {}),
                };
                if (typeof val === "string" && val.trim().startsWith("=")) {
                    this.unit.setCell(start.row + 1 + r, start.col + c, {...style, formula: val.trim(), value: null});
                } else {
                    this.unit.setCell(start.row + 1 + r, start.col + c, {...style, formula: "", value: val});
                }
            });
        });
        return this;
    }

    readRangeEvaluated(rangeRef: string): Array<Array<{ref: string; value: EvalValue; formatted: string; formula: string}>> {
        const [a, b] = rangeRef.split(":");
        const s = parseCellRef(a);
        const e = parseCellRef(b ?? a);
        if (!s || !e) throw new Error(`Invalid range reference: ${rangeRef}`);
        const r0 = Math.min(s.row, e.row);
        const r1 = Math.max(s.row, e.row);
        const c0 = Math.min(s.col, e.col);
        const c1 = Math.max(s.col, e.col);
        const ev = this.createEvaluator();
        const grid: Array<Array<{ref: string; value: EvalValue; formatted: string; formula: string}>> = [];
        for (let r = r0; r <= r1; r++) {
            const rowOut: Array<{ref: string; value: EvalValue; formatted: string; formula: string}> = [];
            for (let c = c0; c <= c1; c++) {
                const cell = this.unit.getCell(r, c);
                const val = ev.evaluateCell(r, c);
                const nf = typeof cell.numberFormat === "string" ? cell.numberFormat : "";
                rowOut.push({
                    ref: `${colIndexToLabel(c)}${r + 1}`,
                    value: val,
                    formatted: formatCellValue(val, nf),
                    formula: typeof cell.formula === "string" ? cell.formula : "",
                });
            }
            grid.push(rowOut);
        }
        return grid;
    }

    exportCsv(): string {
        return sheetToCsv(this.unit);
    }

    exportXlsxBytes(sheetName = "Sheet 1"): Uint8Array {
        return sheetsToXlsxBytes([{name: sheetName, unit: this.unit}]);
    }

    lint(): UnitLintReport {
        return lintSheetUnit(this.unit, Math.max(200, this.unit.rows), Math.max(52, this.unit.columns), {
            sheets: this.sheets,
            namedRanges: this.namedRanges,
            customFunctions: this.customFunctions,
        });
    }

    pivot(groupByCol: number, valueCol: number): PivotSummaryResult {
        return computePivotSummary(this.unit, {
            groupByCol,
            valueCol,
            evaluator: this.createEvaluator(),
        });
    }
}

/**
 * High-level semantic Facade for DocOffice Slides units (templates, KPI slides, layout auto-fix, lint, PPTX).
 */
export class SlideFacade {
    readonly unit: DocUnit;
    private readonly workspace?: Workspace;

    constructor(unit: DocUnit, workspace?: Workspace) {
        this.unit = unit;
        this.workspace = workspace;
    }

    get id(): string {
        return this.unit.id;
    }

    listSlides(): SlideView[] {
        return extractSlideDeck(this.unit);
    }

    addSlideFromTemplate(template: SlideTemplateId): number {
        return appendSlideFromTemplate(this.unit, template, this.listSlides().length + 1);
    }

    addKpiSlide(input: {
        title: string;
        cards: Array<{metric: string; label: string; fill?: string; stroke?: string}>;
        notes?: string;
        background?: string;
    }): number {
        const cards = input.cards.slice(0, 4);
        const count = Math.max(1, cards.length);
        const margin = 80;
        const gap = 28;
        const totalW = 1280 - margin * 2 - gap * (count - 1);
        const cardW = Math.floor(totalW / count);
        const palette = [
            {fill: "#eff6ff", stroke: "#2563eb"},
            {fill: "#ecfdf5", stroke: "#059669"},
            {fill: "#ede9fe", stroke: "#7c3aed"},
            {fill: "#fef3c7", stroke: "#d97706"},
        ];
        const objects: NodeJSON[] = [
            createTextBoxNode({text: input.title, frame: {x: margin, y: 64, width: 1120, height: 84, z: 10}, bold: true}),
            ...cards.map((card, i) => {
                const pal = palette[i % palette.length];
                return {
                    type: "shape",
                    attrs: {
                        kind: "rectangle",
                        frame: {x: margin + i * (cardW + gap), y: 200, width: cardW, height: 340, rotation: 0, z: i + 2},
                        fill: card.fill ?? pal.fill,
                        stroke: card.stroke ?? pal.stroke,
                        label: `${card.metric}\n${card.label}`,
                        shadow: true,
                    },
                };
            }),
        ];
        return appendSlide(this.unit, {
            title: input.title,
            background: input.background ?? "#ffffff",
            notes: input.notes ?? "",
            objects,
        });
    }

    addShapeWithLabel(slideIndex: number, options: {
        kind?: "rectangle" | "ellipse" | "diamond" | "triangle";
        label: string;
        x: number;
        y: number;
        width: number;
        height: number;
        fill?: string;
        stroke?: string;
    }): number[] {
        const slide = this.listSlides()[slideIndex];
        if (!slide) throw new Error(`Slide index out of range: ${slideIndex}`);
        const path = addShape(this.unit, slide.rootIndex, {
            kind: options.kind ?? "rectangle",
            frame: {x: options.x, y: options.y, width: options.width, height: options.height, z: slide.objects.length + 2},
            fill: options.fill ?? "#eff6ff",
            stroke: options.stroke ?? "#2563eb",
        });
        updateShapeStyle(this.unit, path, {label: options.label, shadow: true});
        return path;
    }

    addText(slideIndex: number, text: string, frame: {x: number; y: number; width?: number; height?: number}): number[] {
        const slide = this.listSlides()[slideIndex];
        if (!slide) throw new Error(`Slide index out of range: ${slideIndex}`);
        return addTextBox(this.unit, slide.rootIndex, {
            text,
            frame: {x: frame.x, y: frame.y, width: frame.width ?? 480, height: frame.height ?? 90, z: slide.objects.length + 10},
        });
    }

    addTable(
        slideIndex: number,
        options: {rows: string[][]; headerFill?: string; accentColor?: string; x?: number; y?: number; width?: number; height?: number},
    ): number[] {
        const slide = this.listSlides()[slideIndex];
        if (!slide) throw new Error(`Slide index out of range: ${slideIndex}`);
        return addTable(this.unit, slide.rootIndex, {
            rows: options.rows,
            headerFill: options.headerFill,
            accentColor: options.accentColor,
            frame: {
                x: options.x ?? 120,
                y: options.y ?? 220,
                width: options.width ?? 560,
                height: options.height ?? 240,
                z: slide.objects.length + 6,
            },
        });
    }

    addChart(
        slideIndex: number,
        options: {
            kind?: SlideChartKind;
            title?: string;
            data?: SlideChartDatum[];
            accentColor?: string;
            sourceUnitId?: string;
            sourceRange?: string;
            x?: number;
            y?: number;
            width?: number;
            height?: number;
        },
    ): number[] {
        const slide = this.listSlides()[slideIndex];
        if (!slide) throw new Error(`Slide index out of range: ${slideIndex}`);
        let resolvedData = options.data;
        if ((!resolvedData || resolvedData.length === 0) && options.sourceUnitId && options.sourceRange && this.workspace) {
            const live = resolveSheetChartData(this.workspace, options.sourceUnitId, options.sourceRange);
            if (!live.error && live.data.length > 0) {
                resolvedData = live.data;
            }
        }
        return addChart(this.unit, slide.rootIndex, {
            kind: options.kind ?? "bar",
            title: options.title,
            data: resolvedData ?? [],
            accentColor: options.accentColor,
            sourceUnitId: options.sourceUnitId,
            sourceRange: options.sourceRange,
            frame: {
                x: options.x ?? 720,
                y: options.y ?? 210,
                width: options.width ?? 460,
                height: options.height ?? 270,
                z: slide.objects.length + 6,
            },
        });
    }

    updateTextByMatch(slideIndex: number, matchText: string, nextText: string): boolean {
        const slide = this.listSlides()[slideIndex];
        if (!slide) return false;
        const target = slide.objects.find(
            o => (o.type === "text-box" && (o.text ?? "").includes(matchText)) || (o.type === "shape" && (o.label ?? "").includes(matchText)),
        );
        if (!target) return false;
        if (target.type === "text-box") updateTextBoxContent(this.unit, target.path, nextText);
        else updateShapeStyle(this.unit, target.path, {label: nextText});
        return true;
    }

    /**
     * Self-correction helper for AI agents: clamps out-of-bounds objects inside the 1280×720 canvas
     * and nudges overlapping sibling objects apart cleanly (ignoring smart connectors, frames, and freehands).
     */
    autoFixLayout(slideIndex?: number): number {
        const deck = this.listSlides();
        const targets = slideIndex !== undefined ? [deck[slideIndex]].filter(Boolean) : deck;
        let fixes = 0;
        const isOverlay = (kind?: string) => kind === "line" || kind === "arrow" || kind === "frame" || kind === "freehand";

        for (const slide of targets) {
            const {width: cw, height: ch} = slide.canvas;
            const visible = slide.objects.filter(o => !o.hidden && !o.locked);
            const boxes = visible.map(o => ({obj: o, f: {...o.frame}}));

            // 1. Clamp inside canvas + expand height if text overflows
            for (const item of boxes) {
                if (isOverlay(item.obj.shapeKind)) continue;
                let dirty = false;
                const txt = item.obj.type === "text-box" ? (item.obj.text ?? "") : (item.obj.label ?? "");
                if (txt.length > 0) {
                    const fontSize = item.obj.fontSize ?? (item.f.y < 180 && item.f.width > 500 ? 40 : 22);
                    const charsPerLine = Math.max(4, Math.floor((item.f.width - 24) / (fontSize * 0.62)));
                    const lines = txt.split("\n").reduce((acc, l) => acc + Math.max(1, Math.ceil(l.length / charsPerLine)), 0);
                    const estH = Math.ceil(lines * fontSize * 1.38 + 20);
                    if (estH > item.f.height + 14) {
                        item.f.height = Math.min(ch - 32, estH);
                        dirty = true;
                    }
                }
                if (item.f.x < 16) { item.f.x = 16; dirty = true; }
                if (item.f.y < 16) { item.f.y = 16; dirty = true; }
                if (item.f.x + item.f.width > cw - 16) {
                    item.f.x = Math.max(16, cw - 16 - item.f.width);
                    dirty = true;
                }
                if (item.f.y + item.f.height > ch - 16) {
                    item.f.y = Math.max(16, ch - 16 - item.f.height);
                    dirty = true;
                }
                if (dirty) {
                    updateObjectFrame(this.unit, item.obj.path, item.f);
                    fixes++;
                }
            }

            // 2. Push colliding non-container sibling objects apart vertically/horizontally
            for (let i = 0; i < boxes.length; i++) {
                for (let j = i + 1; j < boxes.length; j++) {
                    const a = boxes[i];
                    const b = boxes[j];
                    if (isOverlay(a.obj.shapeKind) || isOverlay(b.obj.shapeKind)) continue;
                    // Skip intentional shape card containing a text-box
                    const aContainsB =
                        b.f.x >= a.f.x - 4 && b.f.y >= a.f.y - 4 && b.f.x + b.f.width <= a.f.x + a.f.width + 4 && b.f.y + b.f.height <= a.f.y + a.f.height + 4;
                    const bContainsA =
                        a.f.x >= b.f.x - 4 && a.f.y >= b.f.y - 4 && a.f.x + a.f.width <= b.f.x + b.f.width + 4 && a.f.y + a.f.height <= b.f.y + b.f.height + 4;
                    if ((a.obj.type === "shape" && b.obj.type === "text-box" && aContainsB) || (b.obj.type === "shape" && a.obj.type === "text-box" && bContainsA)) {
                        continue;
                    }
                    const ox = Math.max(0, Math.min(a.f.x + a.f.width, b.f.x + b.f.width) - Math.max(a.f.x, b.f.x));
                    const oy = Math.max(0, Math.min(a.f.y + a.f.height, b.f.y + b.f.height) - Math.max(a.f.y, b.f.y));
                    const minArea = Math.min(a.f.width * a.f.height, b.f.width * b.f.height);
                    if (minArea > 0 && (ox * oy) / minArea > 0.18) {
                        const nextY = Math.min(ch - 16 - b.f.height, a.f.y + a.f.height + 18);
                        if (nextY !== b.f.y) {
                            b.f.y = Math.max(16, nextY);
                            updateObjectFrame(this.unit, b.obj.path, {y: b.f.y});
                            fixes++;
                        }
                    }
                }
            }
            const latestSlide = extractSlideDeck(this.unit)[slide.slideNumber - 1];
            if (fixes > 0 && latestSlide) {
                syncSlideConnectors(this.unit, latestSlide);
            }
        }
        return fixes;
    }

    applyTheme(
        themeId: "clean-paper" | "executive-navy" | "warm-editorial" | "tech-violet",
        slideIndex?: number,
    ): number {
        const themes: Record<
            "clean-paper" | "executive-navy" | "warm-editorial" | "tech-violet",
            {background: string; textColor: string; cardFill: string; cardStroke: string}
        > = {
            "clean-paper": {background: "#ffffff", textColor: "#0f172a", cardFill: "#f8fafc", cardStroke: "#2563eb"},
            "executive-navy": {background: "#0f172a", textColor: "#f8fafc", cardFill: "#1e293b", cardStroke: "#38bdf8"},
            "warm-editorial": {background: "#fafaf9", textColor: "#1c1917", cardFill: "#fef3c7", cardStroke: "#d97706"},
            "tech-violet": {background: "#1e1b4b", textColor: "#eef2ff", cardFill: "#312e81", cardStroke: "#a78bfa"},
        };
        const t = themes[themeId] ?? themes["clean-paper"];
        const deck = this.listSlides();
        const targets = slideIndex !== undefined ? (deck[slideIndex] ? [deck[slideIndex]] : []) : deck;
        for (const s of targets) {
            updateSlideBackground(this.unit, s.rootIndex, t.background);
            for (const obj of s.objects) {
                if (obj.type === "text-box") {
                    updateTextBoxStyle(this.unit, obj.path, {textColor: t.textColor});
                } else if (obj.type === "shape" && obj.shapeKind !== "line" && obj.shapeKind !== "arrow") {
                    updateShapeStyle(this.unit, obj.path, {fill: t.cardFill, stroke: t.cardStroke});
                }
            }
        }
        return targets.length;
    }

    exportPptxBytes(): Uint8Array {
        return slidesToPptxBytes(this.listSlides());
    }

    async importPptxBytes(bytes: Uint8Array, options: {replace?: boolean} = {}): Promise<number> {
        const imported = await pptxBytesToSlideNodes(bytes);
        if (imported.length === 0) return 0;
        const oldCount = (this.unit.readModel().children ?? []).length;
        this.unit.edit([{op: "insert", at: [oldCount], content: imported}]);
        if (options.replace && oldCount > 0) {
            this.unit.edit([{op: "delete", at: [0], count: oldCount}]);
        }
        return imported.length;
    }

    lint(): UnitLintReport {
        return lintSlideUnit(this.unit);
    }

    renderSvg(options: RenderPreviewOptions = {}): UnitVisualPreview {
        return renderSlideUnitSvg(this.unit, options);
    }
}

/**
 * High-level semantic Facade for Univer Boards-style CRDT Infinite Whiteboards & Mindmaps.
 * Backed by DocUnit("board" | "slide") so Boards share full CRDT sync, Worktree, and SVG Preview support.
 */
export class BoardFacade {
    readonly unit: DocUnit;

    constructor(unit: DocUnit) {
        this.unit = unit;
    }

    get id(): string {
        return this.unit.id;
    }

    private get isGraphicCanvas(): boolean {
        return this.unit.readModel().type === "canvas";
    }

    private static normalizeGraphicHex(raw: string | undefined, fallback: string): string {
        return typeof raw === "string" && /^#[0-9a-fA-F]{6}(?:[0-9a-fA-F]{2})?$/.test(raw.trim()) ? raw.trim() : fallback;
    }

    private nextGraphicEntityId(prefix: string): string {
        return `${prefix}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
    }

    private ensureCanvasSlide() {
        let deck = extractSlideDeck(this.unit);
        if (deck.length === 0) {
            appendSlide(this.unit, {title: "Board", background: "#f8fafc"});
            deck = extractSlideDeck(this.unit);
        }
        return deck[0];
    }

    listCards() {
        const slide = this.ensureCanvasSlide();
        return slide.objects
            .filter(
                o =>
                    o.type === "shape" &&
                    o.shapeKind !== "arrow" &&
                    o.shapeKind !== "line" &&
                    o.shapeKind !== "frame" &&
                    o.shapeKind !== "freehand",
            )
            .map(o => ({
                id: o.id,
                label: o.label ?? "",
                x: o.frame.x,
                y: o.frame.y,
                width: o.frame.width,
                height: o.frame.height,
                fill: o.fill ?? "#fef08a",
                stroke: o.stroke ?? "#eab308",
                isMindmap: (o.radius ?? 12) >= 20,
            }));
    }

    addStickyNote(options: {
        label: string;
        x?: number;
        y?: number;
        width?: number;
        height?: number;
        fill?: string;
        stroke?: string;
    }): {id: string; path: number[]} {
        const slide = this.ensureCanvasSlide();
        const x = options.x ?? 120 + slide.objects.length * 24;
        const y = options.y ?? 120 + slide.objects.length * 18;
        const width = options.width ?? 220;
        const height = options.height ?? 140;
        if (this.isGraphicCanvas) {
            const id = this.nextGraphicEntityId("n");
            const fill = BoardFacade.normalizeGraphicHex(options.fill, "#fef08a");
            const stroke = BoardFacade.normalizeGraphicHex(options.stroke, "#eab308");
            const insertAt = this.unit.readModel().children?.length ?? 0;
            this.unit.edit([
                {
                    op: "insert",
                    at: [insertAt],
                    content: [
                        {
                            type: "object-group",
                            attrs: {
                                name: `card:${id}:sticky`,
                                transform: {a: 1, b: 0, c: 0, d: 1, e: Math.round(x), f: Math.round(y)},
                                size: {width, height},
                            },
                            children: [
                                {
                                    type: "rectangle",
                                    attrs: {size: {width, height}, cornerRadius: 10},
                                    children: [
                                        {type: "paint", attrs: {kind: "solid", color: fill}},
                                        {type: "stroke", attrs: {kind: "solid", color: stroke, width: 2}},
                                    ],
                                },
                                {
                                    type: "label",
                                    attrs: {size: {width, height}, fontSize: 13},
                                    runs: options.label ? [{text: options.label, marks: {}}] : [],
                                },
                            ],
                        },
                    ],
                },
            ]);
            return {id, path: [insertAt]};
        }
        const path = addShape(this.unit, slide.rootIndex, {
            kind: "rectangle",
            label: options.label,
            fill: options.fill ?? "#fef08a",
            stroke: options.stroke ?? "#eab308",
            strokeWidth: 2,
            radius: 10,
            shadow: true,
            frame: {
                x,
                y,
                width,
                height,
                z: slide.objects.length + 5,
            },
        });
        return {id: path.join("."), path};
    }

    addMindmapNode(options: {
        label: string;
        parentId?: string;
        x?: number;
        y?: number;
        fill?: string;
        stroke?: string;
    }): {id: string; path: number[]; connectorPath?: number[]} {
        const slide = this.ensureCanvasSlide();
        const parent = options.parentId ? slide.objects.find(o => o.id === options.parentId) : undefined;
        const x = options.x ?? (parent ? parent.frame.x + parent.frame.width + 110 : 120);
        const y = options.y ?? (parent ? parent.frame.y : 200);
        const stroke = options.stroke ?? "#4f46e5";
        if (this.isGraphicCanvas) {
            const id = this.nextGraphicEntityId("m");
            const fillHex = BoardFacade.normalizeGraphicHex(options.fill, "#eef2ff");
            const strokeHex = BoardFacade.normalizeGraphicHex(stroke, "#4f46e5");
            const insertAt = this.unit.readModel().children?.length ?? 0;
            this.unit.edit([
                {
                    op: "insert",
                    at: [insertAt],
                    content: [
                        {
                            type: "object-group",
                            attrs: {
                                name: `card:${id}:mindmap`,
                                transform: {a: 1, b: 0, c: 0, d: 1, e: Math.round(x), f: Math.round(y)},
                                size: {width: 220, height: 76},
                            },
                            children: [
                                {
                                    type: "rectangle",
                                    attrs: {size: {width: 220, height: 76}, cornerRadius: 24},
                                    children: [
                                        {type: "paint", attrs: {kind: "solid", color: fillHex}},
                                        {type: "stroke", attrs: {kind: "solid", color: strokeHex, width: 2}},
                                    ],
                                },
                                {
                                    type: "label",
                                    attrs: {size: {width: 220, height: 76}, fontSize: 13},
                                    runs: options.label ? [{text: options.label, marks: {}}] : [],
                                },
                            ],
                        },
                    ],
                },
            ]);
            let connectorPath: number[] | undefined;
            if (parent) {
                connectorPath = this.connectNodes(parent.id, id, strokeHex);
            }
            return {id, path: [insertAt], connectorPath};
        }
        const path = addShape(this.unit, slide.rootIndex, {
            kind: "rectangle",
            label: options.label,
            fill: options.fill ?? "#eef2ff",
            stroke,
            strokeWidth: 2,
            radius: 24,
            shadow: true,
            frame: {x, y, width: 220, height: 76, z: slide.objects.length + 6},
        });
        const id = path.join(".");
        let connectorPath: number[] | undefined;
        if (parent) {
            const latest = extractSlideDeck(this.unit)[0];
            const child = latest?.objects.find(o => o.id === id);
            if (child) {
                connectorPath = connectSlideObjects(this.unit, slide.rootIndex, parent, child, stroke);
            }
        }
        return {id, path, connectorPath};
    }

    connectNodes(fromId: string, toId: string, stroke = "#4f46e5"): number[] {
        const slide = this.ensureCanvasSlide();
        const src = slide.objects.find(o => o.id === fromId);
        const dst = slide.objects.find(o => o.id === toId);
        if (!src || !dst) throw new Error(`Board node not found: ${!src ? fromId : toId}`);
        if (this.isGraphicCanvas) {
            const connId = this.nextGraphicEntityId("c");
            const strokeHex = BoardFacade.normalizeGraphicHex(stroke, "#4f46e5");
            const minX = Math.min(src.frame.x, dst.frame.x);
            const minY = Math.min(src.frame.y, dst.frame.y);
            const width = Math.max(24, Math.max(src.frame.x + src.frame.width, dst.frame.x + dst.frame.width) - minX);
            const height = Math.max(24, Math.max(src.frame.y + src.frame.height, dst.frame.y + dst.frame.height) - minY);
            const insertAt = this.unit.readModel().children?.length ?? 0;
            this.unit.edit([
                {
                    op: "insert",
                    at: [insertAt],
                    content: [
                        {
                            type: "object-group",
                            attrs: {
                                name: `conn:${connId}:${fromId}->${toId}:curved:0`,
                                transform: {a: 1, b: 0, c: 0, d: 1, e: Math.round(minX), f: Math.round(minY)},
                                size: {width, height},
                            },
                            children: [
                                {
                                    type: "path",
                                    attrs: {size: {width, height}},
                                    children: [{type: "stroke", attrs: {kind: "solid", color: strokeHex, width: 2}}],
                                },
                                {
                                    type: "label",
                                    attrs: {size: {width, height}, fontSize: 11},
                                    runs: [],
                                },
                            ],
                        },
                    ],
                },
            ]);
            return [insertAt];
        }
        return connectSlideObjects(this.unit, slide.rootIndex, src, dst, stroke);
    }

    addFrame(options: {
        label: string;
        x?: number;
        y?: number;
        width?: number;
        height?: number;
        fill?: string;
        stroke?: string;
    }): {id: string; path: number[]} {
        const slide = this.ensureCanvasSlide();
        const x = options.x ?? 60;
        const y = options.y ?? 60;
        const width = options.width ?? 520;
        const height = options.height ?? 340;
        if (this.isGraphicCanvas) {
            const id = this.nextGraphicEntityId("fr");
            const fillHex = BoardFacade.normalizeGraphicHex(options.fill, "#f4f4f5");
            const strokeHex = BoardFacade.normalizeGraphicHex(options.stroke, "#a1a1aa");
            const insertAt = this.unit.readModel().children?.length ?? 0;
            this.unit.edit([
                {
                    op: "insert",
                    at: [insertAt],
                    content: [
                        {
                            type: "frame",
                            attrs: {
                                name: `frame:${id}`,
                                transform: {a: 1, b: 0, c: 0, d: 1, e: Math.round(x), f: Math.round(y)},
                                size: {width, height},
                            },
                            children: [
                                {type: "paint", attrs: {kind: "solid", color: fillHex, opacity: 0.65}},
                                {type: "stroke", attrs: {kind: "solid", color: strokeHex, width: 1.5}},
                                {type: "label", attrs: {size: {width, height}, fontSize: 12}, runs: options.label ? [{text: options.label, marks: {}}] : []},
                            ],
                        },
                    ],
                },
            ]);
            return {id, path: [insertAt]};
        }
        const path = addShape(this.unit, slide.rootIndex, {
            kind: "frame",
            label: options.label,
            fill: options.fill ?? "#f4f4f5",
            stroke: options.stroke ?? "#a1a1aa",
            strokeWidth: 1.5,
            dashed: true,
            radius: 14,
            shadow: false,
            frame: {x, y, width, height, z: 0},
        });
        return {id: path.join("."), path};
    }

    addTextLabel(options: {
        label: string;
        x?: number;
        y?: number;
        width?: number;
        height?: number;
        stroke?: string;
    }): {id: string; path: number[]} {
        const slide = this.ensureCanvasSlide();
        const x = options.x ?? 160;
        const y = options.y ?? 120;
        const width = options.width ?? 220;
        const height = options.height ?? 44;
        if (this.isGraphicCanvas) {
            const id = this.nextGraphicEntityId("txt");
            const insertAt = this.unit.readModel().children?.length ?? 0;
            this.unit.edit([
                {
                    op: "insert",
                    at: [insertAt],
                    content: [
                        {
                            type: "label",
                            attrs: {
                                name: `text:${id}`,
                                transform: {a: 1, b: 0, c: 0, d: 1, e: Math.round(x), f: Math.round(y)},
                                size: {width, height},
                                fontSize: 15,
                            },
                            runs: options.label ? [{text: options.label, marks: {}}] : [],
                        },
                    ],
                },
            ]);
            return {id, path: [insertAt]};
        }
        const path = addShape(this.unit, slide.rootIndex, {
            kind: "text",
            label: options.label,
            fill: "#ffffff",
            stroke: options.stroke ?? "#09090b",
            strokeWidth: 0,
            radius: 6,
            shadow: false,
            frame: {x, y, width, height, z: slide.objects.length + 12},
        });
        return {id: path.join("."), path};
    }

    addFreehand(options: {
        points: Array<{x: number; y: number}>;
        stroke?: string;
        strokeWidth?: number;
    }): {id: string; path: number[]} {
        const slide = this.ensureCanvasSlide();
        const pts = options.points.length >= 2 ? options.points : [{x: 0, y: 0}, {x: 80, y: 20}];
        const minX = Math.min(...pts.map(p => p.x));
        const minY = Math.min(...pts.map(p => p.y));
        const maxX = Math.max(...pts.map(p => p.x));
        const maxY = Math.max(...pts.map(p => p.y));
        const rel = pts.map(p => `${Math.round(p.x - minX)},${Math.round(p.y - minY)}`).join(" ");
        const width = Math.max(24, Math.round(maxX - minX));
        const height = Math.max(24, Math.round(maxY - minY));
        if (this.isGraphicCanvas) {
            const id = this.nextGraphicEntityId("fh");
            const strokeHex = BoardFacade.normalizeGraphicHex(options.stroke, "#18181b");
            const insertAt = this.unit.readModel().children?.length ?? 0;
            this.unit.edit([
                {
                    op: "insert",
                    at: [insertAt],
                    content: [
                        {
                            type: "object-group",
                            attrs: {
                                name: `freehand:${id}:${rel}`.slice(0, 250),
                                transform: {a: 1, b: 0, c: 0, d: 1, e: Math.round(minX), f: Math.round(minY)},
                                size: {width, height},
                            },
                            children: [
                                {
                                    type: "path",
                                    attrs: {size: {width, height}},
                                    children: [
                                        {
                                            type: "stroke",
                                            attrs: {kind: "solid", color: strokeHex, width: options.strokeWidth ?? 3},
                                        },
                                    ],
                                },
                            ],
                        },
                    ],
                },
            ]);
            return {id, path: [insertAt]};
        }
        const path = addShape(this.unit, slide.rootIndex, {
            kind: "freehand",
            points: rel,
            fill: "#ffffff",
            stroke: options.stroke ?? "#18181b",
            strokeWidth: options.strokeWidth ?? 3,
            radius: 0,
            shadow: false,
            frame: {
                x: Math.round(minX),
                y: Math.round(minY),
                width,
                height,
                z: slide.objects.length + 14,
            },
        });
        return {id: path.join("."), path};
    }

    updateConnector(
        connectorId: string,
        patch: {label?: string; dashed?: boolean; connectorStyle?: "curved" | "straight" | "elbow"; stroke?: string},
    ): void {
        const slide = this.ensureCanvasSlide();
        const conn = slide.objects.find(o => o.id === connectorId && (o.shapeKind === "arrow" || o.shapeKind === "line"));
        if (!conn) throw new Error(`Board connector not found: ${connectorId}`);
        if (this.isGraphicCanvas) {
            const idx = conn.path[0];
            const style = patch.connectorStyle ?? conn.connectorStyle ?? "curved";
            const dashed = (patch.dashed ?? conn.dashed) ? "1" : "0";
            this.unit.edit([
                {
                    op: "update",
                    at: [idx],
                    attrs: {name: `conn:${conn.id}:${conn.fromId ?? ""}->${conn.toId ?? ""}:${style}:${dashed}`},
                },
            ]);
            if (patch.stroke) {
                const strokeHex = BoardFacade.normalizeGraphicHex(patch.stroke, "#4f46e5");
                this.unit.edit([{op: "update", at: [idx, 0, 0], attrs: {color: strokeHex}}]);
            }
            if (patch.label !== undefined) {
                const curLen = extractNodeText((this.unit.readModel().children?.[idx]?.children?.[1] ?? {type: "label"})).length;
                const edits: EditOp[] = [];
                if (curLen > 0) edits.push({op: "delete", at: [idx, 1, 0], count: curLen});
                if (patch.label) edits.push({op: "insert", at: [idx, 1, 0], content: patch.label});
                if (edits.length > 0) this.unit.edit(edits);
            }
            return;
        }
        updateShapeStyle(this.unit, conn.path, patch);
    }

    removeNode(nodeId: string): boolean {
        const slide = this.ensureCanvasSlide();
        const target = slide.objects.find(o => o.id === nodeId);
        if (!target) return false;
        if (this.isGraphicCanvas) {
            const toDeleteIndices = slide.objects
                .filter(o => o.id === nodeId || o.fromId === nodeId || o.toId === nodeId)
                .map(o => o.path[0])
                .sort((a, b) => b - a);
            const uniqueDesc = [...new Set(toDeleteIndices)];
            this.unit.edit(uniqueDesc.map(i => ({op: "delete" as const, at: [i], count: 1})));
            return true;
        }
        deleteSlideObjects(this.unit, [target.path]);
        return true;
    }

    /**
     * Automatically arranges mindmap trees left-to-right with balanced vertical spacing
     * and places standalone sticky notes neatly without overlaps.
     */
    autoLayout(options: {horizontalGap?: number; verticalGap?: number; startX?: number; startY?: number} = {}): number {
        const slide = this.ensureCanvasSlide();
        const hGap = options.horizontalGap ?? 110;
        const vGap = options.verticalGap ?? 28;
        const startX = options.startX ?? 80;
        const startY = options.startY ?? 72;

        const cards = slide.objects.filter(
            o =>
                o.type === "shape" &&
                o.shapeKind !== "arrow" &&
                o.shapeKind !== "line" &&
                o.shapeKind !== "frame" &&
                o.shapeKind !== "freehand" &&
                !o.hidden,
        );
        if (cards.length === 0) return 0;

        const cardById = new Map(cards.map(c => [c.id, c]));
        const childrenMap = new Map<string, string[]>();
        const hasParent = new Set<string>();
        const connectedIds = new Set<string>();

        for (const obj of slide.objects) {
            if (obj.type !== "shape" || (obj.shapeKind !== "arrow" && obj.shapeKind !== "line")) continue;
            if (!obj.fromId || !obj.toId) continue;
            if (!cardById.has(obj.fromId) || !cardById.has(obj.toId) || obj.fromId === obj.toId) continue;
            connectedIds.add(obj.fromId);
            connectedIds.add(obj.toId);
            hasParent.add(obj.toId);
            const list = childrenMap.get(obj.fromId) ?? [];
            if (!list.includes(obj.toId)) list.push(obj.toId);
            childrenMap.set(obj.fromId, list);
        }

        const roots = cards.filter(c => connectedIds.has(c.id) && !hasParent.has(c.id));
        const standalone = cards.filter(c => !connectedIds.has(c.id));
        const targets = new Map<string, {x: number; y: number}>();
        const visited = new Set<string>();

        const measureHeight = (id: string, stack = new Set<string>()): number => {
            if (stack.has(id)) return cardById.get(id)?.frame.height ?? 76;
            stack.add(id);
            const card = cardById.get(id);
            const ownH = card?.frame.height ?? 76;
            const kids = (childrenMap.get(id) ?? []).filter(k => !stack.has(k));
            if (kids.length === 0) return ownH;
            const totalKidsH = kids.reduce((acc, k) => acc + measureHeight(k, new Set(stack)), 0) + vGap * (kids.length - 1);
            return Math.max(ownH, totalKidsH);
        };

        const placeSubtree = (id: string, x: number, topY: number) => {
            if (visited.has(id)) return;
            visited.add(id);
            const card = cardById.get(id);
            if (!card) return;
            const blockH = measureHeight(id);
            const y = Math.round(topY + (blockH - card.frame.height) / 2);
            targets.set(id, {x: Math.round(x), y});
            const kids = (childrenMap.get(id) ?? []).filter(k => !visited.has(k));
            let curY = topY;
            for (const kid of kids) {
                const kh = measureHeight(kid);
                placeSubtree(kid, x + card.frame.width + hGap, curY);
                curY += kh + vGap;
            }
        };

        let nextTreeY = startY;
        for (const root of roots) {
            const h = measureHeight(root.id);
            placeSubtree(root.id, startX, nextTreeY);
            nextTreeY += h + vGap * 2;
        }

        // Place any cyclic connected nodes not yet visited
        for (const c of cards) {
            if (connectedIds.has(c.id) && !visited.has(c.id)) {
                placeSubtree(c.id, startX, nextTreeY);
                nextTreeY += c.frame.height + vGap;
            }
        }

        // Place standalone sticky notes cleanly below the mindmap tree in a neat row
        if (standalone.length > 0) {
            let sx = startX;
            const sy = Math.max(startY, nextTreeY + 12);
            for (const st of standalone) {
                targets.set(st.id, {x: Math.round(sx), y: Math.round(sy)});
                sx += st.frame.width + 24;
            }
        }

        let moved = 0;
        for (const card of cards) {
            const pos = targets.get(card.id);
            if (!pos) continue;
            if (card.frame.x !== pos.x || card.frame.y !== pos.y) {
                if (this.isGraphicCanvas) {
                    this.unit.edit([
                        {
                            op: "update",
                            at: card.path,
                            attrs: {transform: {a: 1, b: 0, c: 0, d: 1, e: pos.x, f: pos.y}},
                        },
                    ]);
                } else {
                    updateObjectFrame(this.unit, card.path, {x: pos.x, y: pos.y});
                }
                moved++;
            }
        }
        if (!this.isGraphicCanvas) {
            const latest = extractSlideDeck(this.unit)[0];
            if (latest) syncSlideConnectors(this.unit, latest);
        }
        return moved;
    }

    /**
     * Exports the entire infinite whiteboard/mindmap (frames, cards, shapes, freehand strokes, connectors + labels) as a standalone SVG.
     */
    exportSvg(): string {
        const slide = this.ensureCanvasSlide();
        const frames = slide.objects.filter(o => o.type === "shape" && o.shapeKind === "frame" && !o.hidden);
        const freehands = slide.objects.filter(o => o.type === "shape" && o.shapeKind === "freehand" && !o.hidden);
        const cards = slide.objects.filter(
            o =>
                o.type === "shape" &&
                o.shapeKind !== "arrow" &&
                o.shapeKind !== "line" &&
                o.shapeKind !== "frame" &&
                o.shapeKind !== "freehand" &&
                !o.hidden,
        );
        const connectors = slide.objects.filter(
            o => o.type === "shape" && (o.shapeKind === "arrow" || o.shapeKind === "line") && !o.hidden,
        );
        const cardById = new Map(cards.map(c => [c.id, c]));
        const allBounds = [...frames, ...cards, ...freehands];

        let minX = 0;
        let minY = 0;
        let maxX = 960;
        let maxY = 560;
        if (allBounds.length > 0) {
            minX = Math.min(...allBounds.map(c => c.frame.x)) - 48;
            minY = Math.min(...allBounds.map(c => c.frame.y)) - 48;
            maxX = Math.max(...allBounds.map(c => c.frame.x + c.frame.width)) + 48;
            maxY = Math.max(...allBounds.map(c => c.frame.y + c.frame.height)) + 48;
        }
        const width = Math.max(320, Math.round(maxX - minX));
        const height = Math.max(240, Math.round(maxY - minY));

        const esc = (s: string) =>
            s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

        const frameSvg = frames
            .map(fr => {
                const x = fr.frame.x - minX;
                const y = fr.frame.y - minY;
                return `<g>
    <rect x="${x}" y="${y}" width="${fr.frame.width}" height="${fr.frame.height}" rx="14" fill="${esc(fr.fill || "#f4f4f5")}" fill-opacity="0.65" stroke="${esc(fr.stroke || "#a1a1aa")}" stroke-width="1.5" stroke-dasharray="6 4"/>
    <text x="${x + 14}" y="${y + 22}" font-family="Inter, -apple-system, sans-serif" font-size="12" font-weight="700" fill="#52525b">${esc(fr.label || "섹션")}</text>
  </g>`;
            })
            .join("\n  ");

        const edgeSvg = connectors
            .map(conn => {
                const src = conn.fromId ? cardById.get(conn.fromId) : undefined;
                const dst = conn.toId ? cardById.get(conn.toId) : undefined;
                if (!src || !dst) return "";
                const sf = src.frame;
                const df = dst.frame;
                const sCx = sf.x + sf.width / 2 - minX;
                const sCy = sf.y + sf.height / 2 - minY;
                const dCx = df.x + df.width / 2 - minX;
                const dCy = df.y + df.height / 2 - minY;
                const horizontal = Math.abs(dCx - sCx) >= Math.abs(dCy - sCy);
                const x1 = horizontal ? (dCx >= sCx ? sf.x + sf.width - minX : sf.x - minX) : sCx;
                const y1 = horizontal ? sCy : dCy >= sCy ? sf.y + sf.height - minY : sf.y - minY;
                const x2 = horizontal ? (dCx >= sCx ? df.x - minX : df.x + df.width - minX) : dCx;
                const y2 = horizontal ? dCy : dCy >= sCy ? df.y - minY : df.y + df.height - minY;
                const dx = Math.max(48, Math.abs(x2 - x1) * 0.45);
                const dy = Math.max(48, Math.abs(y2 - y1) * 0.45);
                let d: string;
                if (conn.connectorStyle === "straight") {
                    d = `M ${x1} ${y1} L ${x2} ${y2}`;
                } else if (conn.connectorStyle === "elbow") {
                    const mx = (x1 + x2) / 2;
                    d = horizontal ? `M ${x1} ${y1} L ${mx} ${y1} L ${mx} ${y2} L ${x2} ${y2}` : `M ${x1} ${y1} L ${x1} ${(y1 + y2) / 2} L ${x2} ${(y1 + y2) / 2} L ${x2} ${y2}`;
                } else {
                    d = horizontal
                        ? `M ${x1} ${y1} C ${x1 + (x2 >= x1 ? dx : -dx)} ${y1}, ${x2 + (x2 >= x1 ? -dx : dx)} ${y2}, ${x2} ${y2}`
                        : `M ${x1} ${y1} C ${x1} ${y1 + (y2 >= y1 ? dy : -dy)}, ${x2} ${y2 + (y2 >= y1 ? -dy : dy)}, ${x2} ${y2}`;
                }
                const dashAttr = conn.dashed ? ' stroke-dasharray="7 5"' : "";
                const midX = Math.round((x1 + x2) / 2);
                const midY = Math.round((y1 + y2) / 2);
                const labelSvg = conn.label
                    ? `<g><rect x="${midX - Math.max(24, conn.label.length * 5 + 10)}" y="${midY - 11}" width="${Math.max(48, conn.label.length * 10 + 20)}" height="22" rx="11" fill="#ffffff" stroke="${esc(conn.stroke || "#4f46e5")}" stroke-width="1"/><text x="${midX}" y="${midY + 4}" font-family="Inter, -apple-system, sans-serif" font-size="11" font-weight="600" fill="#18181b" text-anchor="middle">${esc(conn.label)}</text></g>`
                    : "";
                return `<g><path d="${d}" fill="none" stroke="${esc(conn.stroke || "#4f46e5")}" stroke-width="2.2" stroke-linecap="round"${dashAttr} marker-end="url(#b-arr)"/>${labelSvg}</g>`;
            })
            .join("\n  ");

        const cardSvg = cards
            .map(c => {
                const x = c.frame.x - minX;
                const y = c.frame.y - minY;
                const w = c.frame.width;
                const h = c.frame.height;
                const lines = (c.label || "").split("\n");
                const lineH = 19;
                const startTextY = y + h / 2 - ((lines.length - 1) * lineH) / 2 + 5;
                const tspans = lines
                    .map((line, idx) => `<tspan x="${x + w / 2}" y="${Math.round(startTextY + idx * lineH)}">${esc(line)}</tspan>`)
                    .join("");
                if (c.shapeKind === "text") {
                    return `<g><text font-family="Inter, -apple-system, sans-serif" font-size="15" font-weight="700" fill="${esc(c.stroke || "#09090b")}" text-anchor="middle">${tspans}</text></g>`;
                }
                let shapeEl: string;
                if (c.shapeKind === "ellipse") {
                    shapeEl = `<ellipse cx="${x + w / 2}" cy="${y + h / 2}" rx="${w / 2}" ry="${h / 2}" fill="${esc(c.fill || "#eff6ff")}" stroke="${esc(c.stroke || "#2563eb")}" stroke-width="2"/>`;
                } else if (c.shapeKind === "diamond") {
                    const pts = `${x + w / 2},${y} ${x + w},${y + h / 2} ${x + w / 2},${y + h} ${x},${y + h / 2}`;
                    shapeEl = `<polygon points="${pts}" fill="${esc(c.fill || "#fef3c7")}" stroke="${esc(c.stroke || "#d97706")}" stroke-width="2"/>`;
                } else {
                    const rx = (c.radius ?? 12) >= 20 ? 22 : 10;
                    shapeEl = `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${rx}" fill="${esc(c.fill || "#fef08a")}" stroke="${esc(c.stroke || "#cbd5e1")}" stroke-width="2"/>`;
                }
                return `<g>
    ${shapeEl}
    <text font-family="Inter, -apple-system, sans-serif" font-size="13" font-weight="600" fill="#09090b" text-anchor="middle">${tspans}</text>
  </g>`;
            })
            .join("\n  ");

        const freehandSvg = freehands
            .map(fh => {
                if (!fh.points) return "";
                const ox = fh.frame.x - minX;
                const oy = fh.frame.y - minY;
                const absPts = fh.points
                    .split(/\s+/)
                    .map(pair => {
                        const [px, py] = pair.split(",").map(Number);
                        if (Number.isNaN(px) || Number.isNaN(py)) return "";
                        return `${Math.round(ox + px)},${Math.round(oy + py)}`;
                    })
                    .filter(Boolean)
                    .join(" ");
                return `<polyline points="${absPts}" fill="none" stroke="${esc(fh.stroke || "#18181b")}" stroke-width="${fh.strokeWidth ?? 3}" stroke-linecap="round" stroke-linejoin="round"/>`;
            })
            .join("\n  ");

        return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">
  <defs>
    <pattern id="b-dots" width="24" height="24" patternUnits="userSpaceOnUse">
      <circle cx="2" cy="2" r="1.1" fill="#d4d4d8"/>
    </pattern>
    <marker id="b-arr" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto">
      <path d="M 1 1 L 9 5 L 1 9 z" fill="#6366f1"/>
    </marker>
  </defs>
  <rect width="${width}" height="${height}" fill="#f8fafc"/>
  <rect width="${width}" height="${height}" fill="url(#b-dots)"/>
  ${frameSvg}
  ${edgeSvg}
  ${cardSvg}
  ${freehandSvg}
</svg>`;
    }

    lint(): UnitLintReport {
        return lintSlideUnit(this.unit);
    }
}

interface WorkspacePluginRegistry {
    plugins: Map<string, OfficePlugin>;
    customFormulas: Record<string, CustomFormulaFn>;
    pluginLintRules: OfficePluginLintRule[];
    pluginTools: Map<string, {plugin: string; tool: OfficePluginTool}>;
}

const PLUGIN_STORE_SYM = Symbol.for("barocss.office.plugins.store.v1");
const PLUGIN_STORE: WeakMap<Workspace, WorkspacePluginRegistry> = (() => {
    const g = globalThis as Record<symbol, unknown>;
    let store = g[PLUGIN_STORE_SYM] as WeakMap<Workspace, WorkspacePluginRegistry> | undefined;
    if (!store) {
        store = new WeakMap<Workspace, WorkspacePluginRegistry>();
        g[PLUGIN_STORE_SYM] = store;
    }
    return store;
})();

function getWorkspacePluginRegistry(workspace: Workspace): WorkspacePluginRegistry {
    let reg = PLUGIN_STORE.get(workspace);
    if (!reg) {
        reg = {
            plugins: new Map(),
            customFormulas: {},
            pluginLintRules: [],
            pluginTools: new Map(),
        };
        PLUGIN_STORE.set(workspace, reg);
    }
    return reg;
}

/**
 * Isomorphic OfficeSDK Facade: identical API in Browser, Node.js, CLI, and AI Agents.
 */
export class OfficeSDK {
    readonly workspace: Workspace;
    private readonly plugins: Map<string, OfficePlugin>;
    private readonly customFormulas: Record<string, CustomFormulaFn>;
    private readonly pluginLintRules: OfficePluginLintRule[];
    private readonly pluginTools: Map<string, {plugin: string; tool: OfficePluginTool}>;

    constructor(workspace: Workspace) {
        this.workspace = workspace;
        const reg = getWorkspacePluginRegistry(workspace);
        this.plugins = reg.plugins;
        this.customFormulas = reg.customFormulas;
        this.pluginLintRules = reg.pluginLintRules;
        this.pluginTools = reg.pluginTools;
    }

    /**
     * Registers an extension plugin (custom formulas, lint rules, domain tools, and setup hook).
     * Re-registering the same plugin name is a safe no-op.
     */
    use(plugin: OfficePlugin): this {
        if (!plugin.name.trim()) throw new Error("Plugin name must be non-empty");
        if (this.plugins.has(plugin.name)) return this;
        this.plugins.set(plugin.name, plugin);

        if (plugin.formulas) {
            for (const [fnName, fn] of Object.entries(plugin.formulas)) {
                this.customFormulas[fnName.trim().toUpperCase()] = fn;
            }
        }
        if (plugin.lintRules?.length) {
            this.pluginLintRules.push(...plugin.lintRules);
        }
        if (plugin.tools?.length) {
            for (const tool of plugin.tools) {
                this.pluginTools.set(tool.name, {plugin: plugin.name, tool});
            }
        }
        plugin.setup?.(this);
        return this;
    }

    listPlugins(): OfficePluginSummary[] {
        return [...this.plugins.values()].map(p => ({
            name: p.name,
            version: p.version ?? "1.0.0",
            description: p.description ?? "",
            formulaCount: p.formulas ? Object.keys(p.formulas).length : 0,
            lintRuleCount: p.lintRules?.length ?? 0,
            toolCount: p.tools?.length ?? 0,
        }));
    }

    getCustomFormulas(): Record<string, CustomFormulaFn> {
        return {...this.customFormulas};
    }

    listPluginTools(): OfficePluginToolDescriptor[] {
        return [...this.pluginTools.values()].map(({plugin, tool}) => ({
            name: tool.name,
            description: tool.description,
            inputSchema: tool.inputSchema,
            plugin,
        }));
    }

    async invokePluginTool(name: string, args: Record<string, unknown> = {}): Promise<unknown> {
        const entry = this.pluginTools.get(name);
        if (!entry) throw new Error(`Unknown plugin tool: ${name}`);
        return await entry.tool.execute(args, this);
    }

    private collectSheetUnitsMap(): Record<string, SheetUnit> {
        const sheets: Record<string, SheetUnit> = {};
        for (const meta of this.workspace.listUnits()) {
            if (meta.kind === "sheet") {
                const s = this.workspace.openUnit(meta.id);
                if (s instanceof SheetUnit) {
                    sheets[meta.id] = s;
                    if (meta.title) sheets[meta.title] = s;
                }
            }
        }
        return sheets;
    }

    listUnits() {
        return this.workspace.listUnits();
    }

    doc(unitId: string): DocFacade {
        const u = this.workspace.openUnit(unitId);
        if (!(u instanceof DocUnit) || u.kind !== "doc") {
            throw new Error(`Unit ${unitId} is not a DocUnit("doc")`);
        }
        return new DocFacade(u);
    }

    sheet(unitId: string): SheetFacade {
        const u = this.workspace.openUnit(unitId);
        if (!(u instanceof SheetUnit)) {
            throw new Error(`Unit ${unitId} is not a SheetUnit`);
        }
        return new SheetFacade(
            u,
            this.collectSheetUnitsMap(),
            this.customFormulas,
            getWorkspaceNamedRangesMap(this.workspace),
        );
    }

    slide(unitId: string): SlideFacade {
        const u = this.workspace.openUnit(unitId);
        if (!(u instanceof DocUnit) || u.kind !== "slide") {
            throw new Error(`Unit ${unitId} is not a Slide DocUnit("slide")`);
        }
        return new SlideFacade(u, this.workspace);
    }

    board(unitId: string): BoardFacade {
        if (!this.workspace.getUnitMeta(unitId)) {
            this.workspace.createUnit({id: unitId, kind: "slide", title: unitId});
        }
        const u = this.workspace.openUnit(unitId);
        if (!(u instanceof DocUnit) || (u.kind !== "slide" && u.kind !== "board")) {
            throw new Error(`Unit ${unitId} is not a Board/Slide DocUnit("board" | "slide")`);
        }
        return new BoardFacade(u);
    }

    form(unitId: string): FormFacade {
        if (!this.workspace.getUnitMeta(unitId)) {
            this.workspace.createUnit({id: unitId, kind: "form", title: unitId});
        }
        const u = this.workspace.openUnit(unitId);
        if (!(u instanceof DocUnit) || (u.kind !== "form" && u.kind !== "doc")) {
            throw new Error(`Unit ${unitId} is not a Form DocUnit("form" | "doc")`);
        }
        return new FormFacade(this.workspace, u);
    }

    db(unitId: string): DatabaseFacade {
        if (!this.workspace.getUnitMeta(unitId)) {
            this.workspace.createUnit({id: unitId, kind: "database", title: unitId});
        }
        const u = this.workspace.openUnit(unitId);
        if (!(u instanceof DocUnit) || u.kind !== "database") {
            throw new Error(`Unit ${unitId} is not a Database DocUnit("database")`);
        }
        return new DatabaseFacade(this.workspace, u);
    }

    notebook(unitId: string): NotebookFacade {
        if (!this.workspace.getUnitMeta(unitId)) {
            this.workspace.createUnit({id: unitId, kind: "notebook", title: unitId});
        }
        const u = this.workspace.openUnit(unitId);
        if (!(u instanceof DocUnit) || u.kind !== "notebook") {
            throw new Error(`Unit ${unitId} is not a Notebook DocUnit("notebook")`);
        }
        return new NotebookFacade(this.workspace, u);
    }

    spec(unitId: string): SpecFacade {
        if (!this.workspace.getUnitMeta(unitId)) {
            this.workspace.createUnit({id: unitId, kind: "spec", title: unitId});
        }
        const u = this.workspace.openUnit(unitId);
        if (!(u instanceof DocUnit) || u.kind !== "spec") {
            throw new Error(`Unit ${unitId} is not a Spec DocUnit("spec")`);
        }
        return new SpecFacade(this.workspace, u);
    }

    workflow(unitId: string): WorkflowFacade {
        return new WorkflowFacade(this.workspace, unitId);
    }

    flags(unitId: string): FlagsFacade {
        return new FlagsFacade(this.workspace, unitId);
    }

    api(unitId: string): ApiSpecFacade {
        return new ApiSpecFacade(this.workspace, unitId);
    }

    timeline(unitId: string): TimelineFacade {
        return new TimelineFacade(this.workspace, unitId);
    }

    diagram(unitId: string): DiagramFacade {
        return new DiagramFacade(this.workspace, unitId);
    }

    dashboard(unitId: string): DashboardFacade {
        return new DashboardFacade(this.workspace, unitId);
    }

    design(unitId: string): DesignFacade {
        return new DesignFacade(this.workspace, unitId);
    }

    issue(unitId: string): IssueTrackerFacade {
        return new IssueTrackerFacade(this.workspace, unitId);
    }

    schedule(unitId: string): ScheduleFacade {
        return new ScheduleFacade(this.workspace, unitId);
    }

    listProjects(status?: ProjectStatus): ProjectRecord[] {
        return this.workspace.listProjects(status);
    }

    createProject(input: CreateProjectInput): ProjectRecord {
        return this.workspace.createProject(input);
    }

    traceabilityGraph(): TraceabilityGraph {
        return buildTraceabilityGraph(this.workspace);
    }

    get collab(): MultiAgentCoordinator {
        return new MultiAgentCoordinator(this.workspace);
    }

    get automations(): WorkspaceAutomationEngine {
        return getAutomationEngine(this.workspace);
    }

    lintUnit(unitId: string): UnitLintReport {
        const u = this.workspace.openUnit(unitId);
        const base: UnitLintReport =
            u instanceof SheetUnit
                ? lintSheetUnit(u, Math.max(200, u.rows), Math.max(52, u.columns), {
                      sheets: this.collectSheetUnitsMap(),
                      namedRanges: getWorkspaceNamedRangesMap(this.workspace),
                      customFunctions: this.customFormulas,
                  })
                : u.kind === "slide" || u.kind === "board"
                  ? lintSlideUnit(u)
                  : u.kind === "form"
                    ? lintFormUnit(this.workspace, u)
                    : u.kind === "database"
                      ? lintDatabaseUnit(this.workspace, u)
                      : u.kind === "notebook"
                        ? lintNotebookUnit(this.workspace, u)
                        : u.kind === "spec"
                          ? lintSpecUnit(this.workspace, u)
                          : u.kind === "workflow"
                            ? this.workflow(unitId).lint()
                            : u.kind === "flags"
                              ? this.flags(unitId).lint()
                              : u.kind === "api"
                                ? this.api(unitId).lint()
                                : u.kind === "timeline"
                                  ? this.timeline(unitId).lint()
                                  : u.kind === "diagram"
                                    ? this.diagram(unitId).lint()
                                    : u.kind === "dashboard"
                                      ? this.dashboard(unitId).lint()
                                      : u.kind === "design"
                                        ? this.design(unitId).lint()
                                        : u.kind === "issue"
                                          ? this.issue(unitId).lint()
                                          : u.kind === "schedule"
                                            ? this.schedule(unitId).lint()
                                            : lintDocUnit(u);

        if (this.pluginLintRules.length === 0) return base;
        const extraIssues: LintIssue[] = [];
        for (const rule of this.pluginLintRules) {
            const found = rule({unit: u, unitId: u.id, kind: base.kind, office: this});
            if (Array.isArray(found) && found.length > 0) extraIssues.push(...found);
        }
        if (extraIssues.length === 0) return base;
        const issues = [...base.issues, ...extraIssues];
        const errorCount = issues.filter(i => i.severity === "error").length;
        const warningCount = issues.filter(i => i.severity === "warning").length;
        return {
            ...base,
            ok: errorCount === 0,
            errorCount,
            warningCount,
            issues,
        };
    }

    lintAll(): WorkspaceLintReport {
        const reports: UnitLintReport[] = [];
        for (const meta of this.workspace.listUnits()) {
            try {
                reports.push(this.lintUnit(meta.id));
            } catch {
                // Skip uninitialized or unsupported unit kinds
            }
        }
        const totalErrors = reports.reduce((acc, r) => acc + r.errorCount, 0);
        const totalWarnings = reports.reduce((acc, r) => acc + r.warningCount, 0);
        return {ok: totalErrors === 0, totalErrors, totalWarnings, reports};
    }

    renderPreview(unitId: string, options: RenderPreviewOptions = {}): UnitVisualPreview {
        return renderUnitPreview(this.workspace, unitId, options);
    }

    listBindings(targetUnitId?: string): BindingSyncReport {
        return listCrossUnitBindings(this.workspace, targetUnitId);
    }

    syncBindings(targetUnitId?: string): BindingSyncReport {
        return syncCrossUnitBindings(this.workspace, targetUnitId);
    }

    search(query: string, limit = 30): WorkspaceSearchResult {
        return searchWorkspace(this.workspace, query, limit);
    }

    contextPack(): WorkspaceContextPack {
        return summarizeWorkspace(this.workspace);
    }

    wikiGraph(): WikiGraphReport {
        return buildWikiGraph(this.workspace);
    }

    bases(sheetUnitId: string): BaseDataset {
        const sheet = this.sheet(sheetUnitId);
        return extractBaseDataset(sheet.unit, sheet.createEvaluator());
    }

    generateDeckFromDoc(options: GenerateDeckFromDocOptions): GenerateDeckResult {
        const res = generateDeckFromDoc(this.workspace, options);
        this.slide(options.slideUnitId).autoFixLayout();
        this.syncBindings(options.slideUnitId);
        return {
            ...res,
            lintOk: this.slide(options.slideUnitId).lint().ok,
        };
    }
}

export {renderDocUnitSvg, renderSheetUnitSvg, renderSlideUnitSvg, renderUnitPreview};

export function createOffice(workspace: Workspace): OfficeSDK {
    return new OfficeSDK(workspace);
}

export {createShapeNode, createTextBoxNode};
