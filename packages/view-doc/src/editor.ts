import type {EditOp, Marks, ModelPath, NodeJSON, Run} from "@barocss/doc-sync";
import type {DocUnit} from "@barocss/office-core";
import {
    buildConvertBlockTypeEdits,
    buildDeleteBlockEdits,
    buildDuplicateBlockEdits,
    buildMoveBlockEdits,
    buildResolveSuggestionSpanEdits,
    findContiguousLinkSpan,
    findContiguousSuggestionSpan,
} from "./block-ops.js";
import type {LinkSpanInfo, SuggestionSpanInfo} from "./block-ops.js";
import {extractNodeText} from "./diff.js";
import {documentToDocxBytes, docxBytesToDocumentNodes} from "./docx.js";
import {extractOutline, findTextMatches, markdownToDocumentNodes} from "./export.js";
import type {FindMatch, OutlineItem} from "./export.js";
import {A4_PAGE_CONFIG, paginateBlocks} from "./pagination.js";
import type {DocLayoutMode, PageConfig} from "./pagination.js";
import {formatLatexDisplay, htmlToDocumentNodes} from "./rich-paste.js";
import {
    blockTextLength,
    clampCursor,
    cursorToPath,
    extractRangeText,
    isCollapsed,
    moveCursorHorizontal,
    moveCursorVertical,
    orderedRange,
    pathToCursor,
} from "./selection.js";
import type {TextCursor, TextRange} from "./selection.js";

export type ParagraphAlign = "left" | "center" | "right" | "justify";
export type DocEditMode = "editing" | "suggesting" | "viewing";

export interface ParagraphStyleState {
    align: ParagraphAlign;
    spacing: number;
    indent: number;
}

export interface TableContextState {
    tableIndex: number;
    rowIndex: number;
    colIndex: number;
    rows: number;
    cols: number;
    colspan: number;
    rowspan: number;
    canMergeRight: boolean;
    canMergeDown: boolean;
    canSplit: boolean;
    cellBackground: string;
}

export interface DocComment {
    id: string;
    author: string;
    text: string;
    quote: string;
    createdAt: string;
    anchorKey: string | null;
    focusKey: string | null;
    resolved: boolean;
}

export interface SlashMenuState {
    open: boolean;
    query: string;
    blockIndex: number;
    slashOffset: number;
    x: number;
    y: number;
}

export interface WikiLinkMenuState {
    open: boolean;
    query: string;
    blockIndex: number;
    triggerOffset: number;
    x: number;
    y: number;
}

export type MarkdownInputRuleMatch =
    | {action: "block"; blockType: "heading1" | "heading2" | "heading3" | "task" | "quote" | "code-block"; triggerLength: number}
    | {action: "list"; listStyle: "bullet" | "numbered"; triggerLength: number}
    | {action: "divider"; triggerLength: number};

/**
 * Pure Markdown instant input rule matcher (triggered when Space is pressed after a prefix at line start).
 */
export function matchMarkdownInputRule(textBeforeCaret: string): MarkdownInputRuleMatch | null {
    switch (textBeforeCaret) {
        case "#":
            return {action: "block", blockType: "heading1", triggerLength: 1};
        case "##":
            return {action: "block", blockType: "heading2", triggerLength: 2};
        case "###":
            return {action: "block", blockType: "heading3", triggerLength: 3};
        case "-":
        case "*":
            return {action: "list", listStyle: "bullet", triggerLength: 1};
        case "1.":
            return {action: "list", listStyle: "numbered", triggerLength: 2};
        case "[]":
            return {action: "block", blockType: "task", triggerLength: 2};
        case "[ ]":
            return {action: "block", blockType: "task", triggerLength: 3};
        case ">":
            return {action: "block", blockType: "quote", triggerLength: 1};
        case "```":
            return {action: "block", blockType: "code-block", triggerLength: 3};
        case "---":
            return {action: "divider", triggerLength: 3};
        default:
            return null;
    }
}

export interface DocEditorStats {
    blocks: number;
    words: number;
    chars: number;
    pages: number;
    layoutMode: DocLayoutMode;
    editMode: DocEditMode;
    suggestionCount: number;
    formatPainterActive: boolean;
    activeBlockType: string;
    activeMarks: Marks;
    activeStyle: ParagraphStyleState;
    activeNodePath: number[];
    activeTable: TableContextState | null;
    outline: OutlineItem[];
    comments: DocComment[];
    findMatchCount: number;
    activeFindIndex: number;
    cursor: TextCursor;
    selectionCollapsed: boolean;
}

export interface NativeDocEditorOptions {
    unit: DocUnit;
    container: HTMLElement;
    layoutMode?: DocLayoutMode;
    pageConfig?: Partial<PageConfig>;
    userProfile?: {name: string; color: string};
    onStateChange?: (stats: DocEditorStats) => void;
    onRequestFind?: () => void;
    onSlashMenuChange?: (state: SlashMenuState | null) => void;
    onWikiLinkMenuChange?: (state: WikiLinkMenuState | null) => void;
    onReadSheetEmbed?: (unitId: string, range: string) => {headers: string[]; rows: string[][]} | null;
}

const BLOCK_TAGS: Record<string, string> = {
    paragraph: "p",
    heading1: "h1",
    heading2: "h2",
    heading3: "h3",
    quote: "blockquote",
    "code-block": "pre",
    task: "div",
    "slide-title": "h2",
};

function nodeAtPath(model: NodeJSON, path: number[]): NodeJSON | null {
    let cur: NodeJSON | undefined = model;
    for (const idx of path) {
        cur = cur?.children?.[idx];
        if (!cur) return null;
    }
    return cur ?? null;
}

function textLengthAtPath(model: NodeJSON, path: number[]): number {
    const node = nodeAtPath(model, path);
    return node ? extractNodeText(node).length : 0;
}

function marksAtNode(node: NodeJSON | null, offset: number): Marks {
    if (!node?.runs?.length) return {};
    let pos = 0;
    const probe = Math.max(0, offset - 1);
    const flat: Array<{len: number; marks: Marks}> = [];
    const visit = (runs: NonNullable<NodeJSON["runs"]>, inherited: Marks = {}) => {
        for (const run of runs) {
            if ("text" in run) {
                flat.push({len: run.text.length, marks: {...inherited, ...(run.marks ?? {})}});
            } else if (run.type === "link" && Array.isArray(run.runs)) {
                const url = typeof run.attrs?.url === "string" ? run.attrs.url : "";
                visit(run.runs, {...inherited, ...(url ? {link: url} : {})});
            } else {
                flat.push({len: 1, marks: {}});
            }
        }
    };
    visit(node.runs);
    for (const seg of flat) {
        if (probe >= pos && probe < pos + seg.len) {
            return {...seg.marks};
        }
        pos += seg.len;
    }
    return {};
}

function styleOfNode(node: NodeJSON | null): ParagraphStyleState {
    const raw = node?.attrs?.style as Partial<ParagraphStyleState> | undefined;
    return {
        align: raw?.align ?? "left",
        spacing: typeof raw?.spacing === "number" ? raw.spacing : 1,
        indent: typeof raw?.indent === "number" ? raw.indent : 0,
    };
}

function encodePath(path: number[]): string {
    return path.join(".");
}

function decodePath(raw: string | undefined): number[] | null {
    if (!raw) return null;
    const parts = raw.split(".").map(Number);
    return parts.every(n => Number.isInteger(n) && n >= 0) ? parts : null;
}

function samePath(a: number[], b: number[]): boolean {
    return a.length === b.length && a.every((v, i) => v === b[i]);
}

function makeEmptyCell(text = ""): NodeJSON {
    return {
        type: "cell",
        children: [
            {
                type: "cell-body",
                children: [
                    {
                        type: "paragraph",
                        runs: text ? [{text, marks: {}}] : [],
                    },
                ],
            },
        ],
    };
}

function buildRangeDeleteEdits(model: NodeJSON, range: TextRange): {edits: EditOp[]; nextCursor: TextCursor} {
    const {start, end} = orderedRange(range);
    if (start.blockIndex === end.blockIndex) {
        const count = end.offset - start.offset;
        if (count <= 0) return {edits: [], nextCursor: start};
        return {
            edits: [{op: "delete", at: [start.blockIndex, start.offset], count}],
            nextCursor: start,
        };
    }

    const edits: EditOp[] = [];
    const startLen = blockTextLength(model, start.blockIndex);
    if (startLen > start.offset) {
        edits.push({op: "delete", at: [start.blockIndex, start.offset], count: startLen - start.offset});
    }
    for (let b = end.blockIndex - 1; b > start.blockIndex; b--) {
        edits.push({op: "delete", at: [b], count: 1});
    }
    const shiftedEndIndex = start.blockIndex + 1;
    if (end.offset > 0) {
        edits.push({op: "delete", at: [shiftedEndIndex, 0], count: end.offset});
    }
    edits.push({op: "merge", at: [shiftedEndIndex]});

    return {edits, nextCursor: start};
}

function countSuggestionsInNode(node: NodeJSON): number {
    let total = 0;
    if (node.runs) {
        for (const run of node.runs) {
            if ("text" in run && (run.marks?.suggestion === "insert" || run.marks?.suggestion === "delete")) {
                total += 1;
            }
        }
    }
    if (node.children) {
        for (const child of node.children) {
            total += countSuggestionsInNode(child);
        }
    }
    return total;
}

function collectSuggestionResolutionEdits(
    node: NodeJSON,
    path: number[],
    action: "accept" | "reject",
    out: EditOp[],
): void {
    if (node.runs?.length) {
        const spans: Array<{start: number; len: number; kind: "insert" | "delete"}> = [];
        let offset = 0;
        for (const run of node.runs) {
            const len = "text" in run ? run.text.length : 1;
            if ("text" in run && (run.marks?.suggestion === "insert" || run.marks?.suggestion === "delete")) {
                spans.push({start: offset, len, kind: run.marks.suggestion});
            }
            offset += len;
        }
        // Apply in reverse offset order so deletions never shift earlier positions
        for (let i = spans.length - 1; i >= 0; i--) {
            const sp = spans[i];
            const shouldDelete = (action === "accept" && sp.kind === "delete") || (action === "reject" && sp.kind === "insert");
            if (shouldDelete) {
                out.push({op: "delete", at: [...path, sp.start], count: sp.len});
            } else {
                out.push({op: "update", at: [...path, sp.start], length: sp.len, attrs: {suggestion: ""}});
            }
        }
    }
    if (node.children?.length) {
        for (let i = 0; i < node.children.length; i++) {
            collectSuggestionResolutionEdits(node.children[i], [...path, i], action, out);
        }
    }
}

function parseColWidths(raw: unknown, cols: number): number[] | null {
    if (typeof raw !== "string" || !raw.trim()) return null;
    const nums = raw
        .split(",")
        .map(s => Number.parseInt(s.trim(), 10))
        .filter(n => Number.isFinite(n) && n >= 40 && n <= 800);
    if (nums.length !== cols) return null;
    return nums;
}

/**
 * ProseMirror-free, doc-sync-native DOM Word Editor (v2).
 *
 * - Zero contenteditable: renders doc-sync NodeJSON directly to semantic DOM.
 * - Hidden positioned <textarea> handles Korean/CJK IME & clipboard cleanly.
 * - Full Word features: paragraphs, headings, quotes, code, tasks, bullet/numbered lists,
 *   callouts, dividers, color/highlight/link marks, table cell Tab-navigation & row/col editing,
 *   Find & Replace highlights, Outline navigation, A4 pagination, and editable header/footer.
 */
export class NativeDocEditor {
    readonly unit: DocUnit;
    private readonly container: HTMLElement;
    private readonly surface: HTMLElement;
    private readonly input: HTMLTextAreaElement;
    private pageConfig: PageConfig;
    private readonly userProfile: {name: string; color: string};
    private readonly onStateChange?: (stats: DocEditorStats) => void;
    private readonly onRequestFind?: () => void;
    private readonly onSlashMenuChange?: (state: SlashMenuState | null) => void;
    private readonly onWikiLinkMenuChange?: (state: WikiLinkMenuState | null) => void;
    private readonly onReadSheetEmbed?: (unitId: string, range: string) => {headers: string[]; rows: string[][]} | null;

    private layoutMode: DocLayoutMode;
    private editMode: DocEditMode = "editing";
    private formatPainterMarks: Marks | null = null;
    private resizingCol: {
        tableIndex: number;
        colIndex: number;
        startX: number;
        startWidths: number[];
        currentWidths: number[];
    } | null = null;
    private resizingFigure: {
        blockIndex: number;
        startX: number;
        startWidth: number;
        currentWidth: number;
    } | null = null;
    private anchorKey: string | null = null;
    private focusKey: string | null = null;
    private cursor: TextCursor = {blockIndex: 0, offset: 0};
    private focusCursor: TextCursor = {blockIndex: 0, offset: 0};
    private activeNodePath: number[] = [0];
    private activeOffset = 0;
    private typingMarks: Marks | null = null;
    private composingText = "";
    private isComposing = false;
    private isFocused = false;
    private dragging = false;
    private measuredHeights = new Map<number, number>();
    private findQuery = "";
    private findMatches: FindMatch[] = [];
    private activeFindIndex = -1;
    private comments: DocComment[] = [];
    private slashMenu: SlashMenuState | null = null;
    private wikiLinkMenu: WikiLinkMenuState | null = null;
    private selectedFigureIndex: number | null = null;
    private footnoteCounter = 0;
    private currentPageFootnotes: Array<{number: number; content: string}> = [];
    private unsubClient: (() => void) | null = null;
    private disposed = false;

    constructor(options: NativeDocEditorOptions) {
        this.unit = options.unit;
        this.container = options.container;
        this.layoutMode = options.layoutMode ?? "continuous";
        this.pageConfig = {...A4_PAGE_CONFIG, ...options.pageConfig};
        this.userProfile = options.userProfile ?? {name: options.unit.actor, color: "#2563eb"};
        this.onStateChange = options.onStateChange;
        this.onRequestFind = options.onRequestFind;
        this.onSlashMenuChange = options.onSlashMenuChange;
        this.onWikiLinkMenuChange = options.onWikiLinkMenuChange;
        this.onReadSheetEmbed = options.onReadSheetEmbed;

        this.container.innerHTML = "";
        this.container.classList.add("doc-native-root");
        this.container.style.position = "relative";

        this.surface = document.createElement("div");
        this.surface.className = "doc-native-surface";
        this.container.appendChild(this.surface);

        this.input = document.createElement("textarea");
        this.input.className = "doc-native-ime-input";
        this.input.setAttribute("aria-label", "Document editor input");
        this.input.setAttribute("autocapitalize", "off");
        this.input.setAttribute("autocomplete", "off");
        this.input.setAttribute("spellcheck", "false");
        this.container.appendChild(this.input);

        this.syncCursorToAnchors();
        this.bindEvents();
        this.unsubClient = this.unit.client.subscribe({
            update: () => {
                if (this.disposed) return;
                this.resolveAnchorsToCursor();
                this.render();
            },
        });
        this.render();
    }

    private isNestedActive(): boolean {
        return this.activeNodePath.length > 1;
    }

    private getTableContext(model: NodeJSON): TableContextState | null {
        if (this.activeNodePath.length !== 5) return null;
        const [tableIndex, rowIndex, colIndex] = this.activeNodePath;
        const tableNode = model.children?.[tableIndex];
        if (tableNode?.type !== "table") return null;
        const rows = tableNode.children?.length ?? 0;
        const cols = tableNode.children?.[rowIndex]?.children?.length ?? 0;
        const cell = tableNode.children?.[rowIndex]?.children?.[colIndex];
        const colspan = Math.max(1, Number(cell?.attrs?.colspan ?? 1) || 1);
        const rowspan = Math.max(1, Number(cell?.attrs?.rowspan ?? 1) || 1);
        const rightCell = tableNode.children?.[rowIndex]?.children?.[colIndex + colspan];
        const belowCell = tableNode.children?.[rowIndex + rowspan]?.children?.[colIndex];
        const canMergeRight = Boolean(rightCell && !rightCell.attrs?.spanned && (Number(rightCell.attrs?.rowspan ?? 1) || 1) === rowspan);
        const canMergeDown = Boolean(belowCell && !belowCell.attrs?.spanned && (Number(belowCell.attrs?.colspan ?? 1) || 1) === colspan);
        const canSplit = colspan > 1 || rowspan > 1;
        const cellBackground = typeof cell?.attrs?.backgroundColor === "string" ? cell.attrs.backgroundColor : "";
        return {
            tableIndex,
            rowIndex,
            colIndex,
            rows,
            cols,
            colspan,
            rowspan,
            canMergeRight,
            canMergeDown,
            canSplit,
            cellBackground,
        };
    }

    private bindEvents(): void {
        this.surface.addEventListener("pointerdown", this.handlePointerDown);
        window.addEventListener("pointermove", this.handlePointerMove);
        window.addEventListener("pointerup", this.handlePointerUp);

        this.input.addEventListener("focus", this.handleFocus);
        this.input.addEventListener("blur", this.handleBlur);
        this.input.addEventListener("keydown", this.handleKeyDown);
        this.input.addEventListener("compositionstart", this.handleCompositionStart);
        this.input.addEventListener("compositionupdate", this.handleCompositionUpdate);
        this.input.addEventListener("compositionend", this.handleCompositionEnd);
        this.input.addEventListener("input", this.handleInput);
        this.input.addEventListener("copy", this.handleCopy);
        this.input.addEventListener("cut", this.handleCut);
        this.input.addEventListener("paste", this.handlePaste);
    }

    private syncCursorToAnchors(): void {
        const model = this.unit.readModel();
        if (this.isNestedActive()) {
            const node = nodeAtPath(model, this.activeNodePath);
            if (!node) {
                this.activeNodePath = [0];
                this.activeOffset = 0;
            } else {
                const maxLen = extractNodeText(node).length;
                this.activeOffset = Math.max(0, Math.min(this.activeOffset, maxLen));
                const fullPath: ModelPath = [...this.activeNodePath, this.activeOffset];
                this.anchorKey = this.unit.client.captureAnchor(fullPath);
                this.focusKey = this.anchorKey;
                this.cursor = {blockIndex: this.activeNodePath[0] ?? 0, offset: this.activeOffset};
                this.focusCursor = {...this.cursor};
                if (this.unit.mode === "sync") {
                    this.unit.setPresence({
                        name: this.userProfile.name,
                        color: this.userProfile.color,
                        anchor: this.anchorKey,
                        focus: this.focusKey,
                    });
                }
                return;
            }
        }

        this.cursor = clampCursor(model, this.cursor);
        this.focusCursor = clampCursor(model, this.focusCursor);
        this.activeNodePath = [this.cursor.blockIndex];
        this.activeOffset = this.focusCursor.offset;
        this.anchorKey = this.unit.client.captureAnchor(cursorToPath(this.cursor));
        this.focusKey = this.unit.client.captureAnchor(cursorToPath(this.focusCursor));
        if (this.unit.mode === "sync") {
            this.unit.setPresence({
                name: this.userProfile.name,
                color: this.userProfile.color,
                anchor: this.anchorKey,
                focus: this.focusKey,
            });
        }
    }

    private resolveAnchorsToCursor(): void {
        const model = this.unit.readModel();
        if (this.anchorKey) {
            const p = this.unit.client.locateAnchor(this.anchorKey);
            if (p && p.length >= 2) {
                const nodePath = p.slice(0, -1);
                const off = p[p.length - 1];
                if (nodeAtPath(model, nodePath)) {
                    this.activeNodePath = nodePath;
                    this.activeOffset = Math.max(0, Math.min(off, textLengthAtPath(model, nodePath)));
                    this.cursor = {blockIndex: nodePath[0], offset: this.activeOffset};
                    if (nodePath.length > 1) {
                        this.focusCursor = {...this.cursor};
                        return;
                    }
                }
            } else {
                this.cursor = clampCursor(model, this.cursor);
                this.activeNodePath = [this.cursor.blockIndex];
                this.activeOffset = this.cursor.offset;
            }
        }
        if (this.focusKey && !this.isNestedActive()) {
            const p = this.unit.client.locateAnchor(this.focusKey);
            if (p && p.length === 2) {
                this.focusCursor = pathToCursor(p, model);
                this.activeOffset = this.focusCursor.offset;
            } else {
                this.focusCursor = clampCursor(model, this.focusCursor);
            }
        } else {
            this.focusCursor = {...this.cursor};
        }
    }

    private setSelection(anchor: TextCursor, focus: TextCursor = anchor): void {
        const model = this.unit.readModel();
        this.cursor = clampCursor(model, anchor);
        this.focusCursor = clampCursor(model, focus);
        this.activeNodePath = [this.focusCursor.blockIndex];
        this.activeOffset = this.focusCursor.offset;
        this.typingMarks = null;
        this.syncCursorToAnchors();
        this.render();
    }

    private setNestedCaret(nodePath: number[], offset: number): void {
        const model = this.unit.readModel();
        const maxLen = textLengthAtPath(model, nodePath);
        const clamped = Math.max(0, Math.min(offset, maxLen));
        this.activeNodePath = [...nodePath];
        this.activeOffset = clamped;
        this.cursor = {blockIndex: nodePath[0] ?? 0, offset: clamped};
        this.focusCursor = {...this.cursor};
        this.typingMarks = null;
        this.syncCursorToAnchors();
        this.render();
    }

    private currentRange(): TextRange {
        return {anchor: this.cursor, focus: this.focusCursor};
    }

    insertText(text: string): void {
        if (!text || this.editMode === "viewing") return;
        const model = this.unit.readModel();
        const isSuggesting = this.editMode === "suggesting";

        if (this.isNestedActive()) {
            const clean = text.replace(/\r?\n/g, " ");
            const node = nodeAtPath(model, this.activeNodePath);
            const baseMarks = this.typingMarks ?? marksAtNode(node, this.activeOffset);
            const activeMarks: Marks = isSuggesting ? {...baseMarks, suggestion: "insert"} : baseMarks;
            const hasMarks = Object.values(activeMarks).some(v => v !== undefined && v !== false && v !== "");
            const content: string | Run[] = hasMarks ? [{text: clean, marks: activeMarks}] : clean;
            this.unit.edit([{op: "insert", at: [...this.activeNodePath, this.activeOffset], content}]);
            this.setNestedCaret(this.activeNodePath, this.activeOffset + clean.length);
            return;
        }

        const range = this.currentRange();
        if (text === " " && isCollapsed(range) && !isSuggesting) {
            const curBlock = model.children?.[this.cursor.blockIndex];
            if (curBlock && curBlock.type === "paragraph") {
                const before = extractNodeText(curBlock).slice(0, this.cursor.offset);
                const rule = matchMarkdownInputRule(before);
                if (rule) {
                    this.unit.edit([{op: "delete", at: [this.cursor.blockIndex, 0], count: rule.triggerLength}]);
                    this.setSelection({blockIndex: this.cursor.blockIndex, offset: 0});
                    if (rule.action === "block") {
                        this.setBlockType(rule.blockType);
                    } else if (rule.action === "list") {
                        this.toggleList(rule.listStyle);
                    } else if (rule.action === "divider") {
                        this.insertDivider();
                    }
                    this.closeSlashMenu();
                    this.closeWikiLinkMenu();
                    return;
                }
            }
        }
        const edits: EditOp[] = [];
        let target = this.cursor;

        if (!isCollapsed(range)) {
            if (isSuggesting) {
                const {start, end} = orderedRange(range);
                for (let b = start.blockIndex; b <= end.blockIndex; b++) {
                    const bLen = blockTextLength(model, b);
                    const s = b === start.blockIndex ? start.offset : 0;
                    const e = b === end.blockIndex ? end.offset : bLen;
                    if (e > s) edits.push({op: "update", at: [b, s], length: e - s, attrs: {suggestion: "delete"}});
                }
                target = end;
            } else {
                const del = buildRangeDeleteEdits(model, range);
                edits.push(...del.edits);
                target = del.nextCursor;
            }
        }

        const baseMarks = this.typingMarks ?? marksAtNode(model.children?.[target.blockIndex] ?? null, target.offset);
        const activeMarks: Marks = isSuggesting ? {...baseMarks, suggestion: "insert"} : baseMarks;
        const lines = text.replace(/\r\n/g, "\n").split("\n");
        const hasMarks = Object.values(activeMarks).some(v => v !== undefined && v !== false && v !== "");

        for (let i = 0; i < lines.length; i++) {
            const line = lines[i];
            if (line.length > 0) {
                const content: string | Run[] = hasMarks ? [{text: line, marks: activeMarks}] : line;
                edits.push({op: "insert", at: [target.blockIndex, target.offset], content});
                target = {blockIndex: target.blockIndex, offset: target.offset + line.length};
            }
            if (i < lines.length - 1) {
                edits.push({op: "split", at: [target.blockIndex, target.offset]});
                target = {blockIndex: target.blockIndex + 1, offset: 0};
            }
        }

        if (edits.length > 0) {
            this.unit.edit(edits);
            this.setSelection(target);
            this.detectSlashTrigger();
            this.detectWikiLinkTrigger();
        }
    }

    private detectWikiLinkTrigger(): void {
        if (this.isNestedActive() || !isCollapsed(this.currentRange())) {
            this.closeWikiLinkMenu();
            return;
        }
        const model = this.unit.readModel();
        const block = model.children?.[this.cursor.blockIndex];
        if (!block) {
            this.closeWikiLinkMenu();
            return;
        }
        const beforeCaret = extractNodeText(block).slice(0, this.cursor.offset);
        const m = /(\[\[[^[\]\n]{0,40})$/.exec(beforeCaret);
        if (!m) {
            this.closeWikiLinkMenu();
            return;
        }
        const token = m[1];
        const triggerOffset = this.cursor.offset - token.length;
        const caret = this.surface.querySelector<HTMLElement>("[data-active-caret='1']");
        const rect = caret?.getBoundingClientRect();
        this.wikiLinkMenu = {
            open: true,
            query: token.slice(2),
            blockIndex: this.cursor.blockIndex,
            triggerOffset,
            x: rect ? rect.left : 220,
            y: rect ? rect.bottom + 6 : 220,
        };
        this.onWikiLinkMenuChange?.({...this.wikiLinkMenu});
    }

    closeWikiLinkMenu(): void {
        if (!this.wikiLinkMenu) return;
        this.wikiLinkMenu = null;
        this.onWikiLinkMenuChange?.(null);
    }

    /** Replaces the typed `[[query` token with `[[pageTitle]] ` cleanly in CRDT. */
    completeWikiLink(pageTitle: string): void {
        if (!this.wikiLinkMenu) return;
        const {blockIndex, triggerOffset} = this.wikiLinkMenu;
        const count = Math.max(0, this.cursor.offset - triggerOffset);
        this.closeWikiLinkMenu();
        const replacement = `[[${pageTitle.trim()}]] `;
        const edits: EditOp[] = [];
        if (count > 0) edits.push({op: "delete", at: [blockIndex, triggerOffset], count});
        edits.push({op: "insert", at: [blockIndex, triggerOffset], content: replacement});
        this.unit.edit(edits);
        this.setSelection({blockIndex, offset: triggerOffset + replacement.length});
    }

    private detectSlashTrigger(): void {
        if (this.isNestedActive() || !isCollapsed(this.currentRange())) {
            this.closeSlashMenu();
            return;
        }
        const model = this.unit.readModel();
        const block = model.children?.[this.cursor.blockIndex];
        if (!block) {
            this.closeSlashMenu();
            return;
        }
        const beforeCaret = extractNodeText(block).slice(0, this.cursor.offset);
        const m = /(?:^|\s)(\/[^\s/]{0,20})$/.exec(beforeCaret);
        if (!m) {
            this.closeSlashMenu();
            return;
        }
        const token = m[1];
        const slashOffset = this.cursor.offset - token.length;
        const caret = this.surface.querySelector<HTMLElement>("[data-active-caret='1']");
        const rect = caret?.getBoundingClientRect();
        this.slashMenu = {
            open: true,
            query: token.slice(1),
            blockIndex: this.cursor.blockIndex,
            slashOffset,
            x: rect ? rect.left : 200,
            y: rect ? rect.bottom + 6 : 200,
        };
        this.onSlashMenuChange?.({...this.slashMenu});
    }

    closeSlashMenu(): void {
        if (!this.slashMenu) return;
        this.slashMenu = null;
        this.onSlashMenuChange?.(null);
    }

    /** Deletes the typed `/query` text right before running a slash command. */
    consumeSlashCommand(): void {
        if (!this.slashMenu) return;
        const {blockIndex, slashOffset} = this.slashMenu;
        const count = Math.max(0, this.cursor.offset - slashOffset);
        this.closeSlashMenu();
        if (count > 0) {
            this.unit.edit([{op: "delete", at: [blockIndex, slashOffset], count}]);
            this.setSelection({blockIndex, offset: slashOffset});
        }
    }

    private handleFocus = (): void => {
        this.isFocused = true;
        this.render();
    };

    private handleBlur = (): void => {
        this.isFocused = false;
        this.render();
    };

    private handleCompositionStart = (): void => {
        this.isComposing = true;
        this.composingText = "";
        this.render();
    };

    private handleCompositionUpdate = (e: CompositionEvent): void => {
        this.composingText = e.data ?? "";
        this.render();
    };

    private handleCompositionEnd = (e: CompositionEvent): void => {
        this.isComposing = false;
        const committed = e.data ?? this.input.value;
        this.composingText = "";
        this.input.value = "";
        if (committed) this.insertText(committed);
        else this.render();
    };

    private handleInput = (): void => {
        if (this.isComposing) return;
        const value = this.input.value;
        this.input.value = "";
        if (value) this.insertText(value);
    };

    private handleCopy = (e: ClipboardEvent): void => {
        if (this.isNestedActive()) return;
        const range = this.currentRange();
        if (isCollapsed(range)) return;
        const text = extractRangeText(this.unit.readModel(), range);
        if (e.clipboardData) {
            e.clipboardData.setData("text/plain", text);
            e.preventDefault();
        }
    };

    private handleCut = (e: ClipboardEvent): void => {
        if (this.editMode === "viewing" || this.isNestedActive()) return;
        const range = this.currentRange();
        if (isCollapsed(range)) return;
        const model = this.unit.readModel();
        const text = extractRangeText(model, range);
        if (e.clipboardData) {
            e.clipboardData.setData("text/plain", text);
            e.preventDefault();
        }
        if (this.editMode === "suggesting") {
            const {start, end} = orderedRange(range);
            const edits: EditOp[] = [];
            for (let b = start.blockIndex; b <= end.blockIndex; b++) {
                const bLen = blockTextLength(model, b);
                const s = b === start.blockIndex ? start.offset : 0;
                const eOff = b === end.blockIndex ? end.offset : bLen;
                if (eOff > s) edits.push({op: "update", at: [b, s], length: eOff - s, attrs: {suggestion: "delete"}});
            }
            if (edits.length > 0) this.unit.edit(edits);
            this.setSelection(start);
            return;
        }
        const del = buildRangeDeleteEdits(model, range);
        if (del.edits.length > 0) {
            this.unit.edit(del.edits);
            this.setSelection(del.nextCursor);
        }
    };

    private handlePaste = (e: ClipboardEvent): void => {
        if (this.editMode === "viewing") {
            e.preventDefault();
            return;
        }
        const html = e.clipboardData?.getData("text/html") ?? "";
        const plain = e.clipboardData?.getData("text/plain") ?? "";
        const hasRichTags = /<(?:h[1-6]|strong|b|em|i|u|s|del|code|sup|sub|ul|ol|table|blockquote|pre|a\s|span[^>]+style=)/i.test(html);
        if (html && hasRichTags && !this.isNestedActive() && this.editMode === "editing") {
            const nodes = htmlToDocumentNodes(html);
            if (nodes.length > 0) {
                e.preventDefault();
                this.input.value = "";
                const model = this.unit.readModel();
                const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
                this.unit.edit([{op: "insert", at: [insertAt], content: nodes}]);
                this.setSelection({blockIndex: insertAt, offset: 0});
                return;
            }
        }
        if (plain) {
            e.preventDefault();
            this.input.value = "";
            this.insertText(plain);
        }
    };

    private handleKeyDown = (e: KeyboardEvent): void => {
        if (this.isComposing || e.isComposing || e.keyCode === 229) return;
        if (this.slashMenu && e.key === "Escape") {
            e.preventDefault();
            this.closeSlashMenu();
            return;
        }
        if (this.wikiLinkMenu && e.key === "Escape") {
            e.preventDefault();
            this.closeWikiLinkMenu();
            return;
        }
        const mod = e.metaKey || e.ctrlKey;
        const model = this.unit.readModel();

        if (mod && e.key === "Enter") {
            e.preventDefault();
            this.insertPageBreak();
            return;
        }
        if (mod && e.key.toLowerCase() === "f") {
            e.preventDefault();
            this.onRequestFind?.();
            return;
        }
        if (mod && e.key.toLowerCase() === "z") {
            e.preventDefault();
            if (e.shiftKey) this.redo();
            else this.undo();
            return;
        }
        if (mod && e.key.toLowerCase() === "y") {
            e.preventDefault();
            this.redo();
            return;
        }
        if (mod && e.key.toLowerCase() === "b") {
            e.preventDefault();
            this.toggleMark("bold");
            return;
        }
        if (mod && e.key.toLowerCase() === "i") {
            e.preventDefault();
            this.toggleMark("italic");
            return;
        }
        if (mod && e.key.toLowerCase() === "u") {
            e.preventDefault();
            this.toggleMark("underline");
            return;
        }
        if (mod && e.key.toLowerCase() === "e") {
            e.preventDefault();
            this.toggleMark("code");
            return;
        }

        if (e.key === "Tab") {
            e.preventDefault();
            const tbl = this.getTableContext(model);
            if (tbl) {
                // Move to next/previous cell inside table!
                const total = tbl.rows * tbl.cols;
                const flat = tbl.rowIndex * tbl.cols + tbl.colIndex + (e.shiftKey ? -1 : 1);
                if (flat >= 0 && flat < total) {
                    const nextR = Math.floor(flat / tbl.cols);
                    const nextC = flat % tbl.cols;
                    const nextPath = [tbl.tableIndex, nextR, nextC, 0, 0];
                    this.setNestedCaret(nextPath, textLengthAtPath(model, nextPath));
                }
                return;
            }
            if (!this.isNestedActive()) {
                this.adjustIndent(e.shiftKey ? -1 : 1);
            } else if (this.activeNodePath.length === 2) {
                const parent = model.children?.[this.activeNodePath[0]];
                const item = parent?.children?.[this.activeNodePath[1]];
                if (parent?.type === "list" && item?.type === "list-item") {
                    const curLevel = Math.max(0, Number(item.attrs?.level ?? 0) || 0);
                    const nextLevel = Math.max(0, Math.min(6, curLevel + (e.shiftKey ? -1 : 1)));
                    if (nextLevel !== curLevel) {
                        this.unit.edit([{op: "update", at: [...this.activeNodePath], attrs: {level: nextLevel}}]);
                        this.render();
                    }
                }
            }
            return;
        }

        // Nested editing (list item / callout paragraph / table cell)
        if (this.isNestedActive()) {
            if (e.key === "ArrowLeft") {
                e.preventDefault();
                this.setNestedCaret(this.activeNodePath, Math.max(0, this.activeOffset - 1));
                return;
            }
            if (e.key === "ArrowRight") {
                e.preventDefault();
                this.setNestedCaret(this.activeNodePath, this.activeOffset + 1);
                return;
            }
            if (e.key === "Backspace") {
                e.preventDefault();
                if (this.activeOffset > 0) {
                    const nextOff = this.activeOffset - 1;
                    this.unit.edit([{op: "delete", at: [...this.activeNodePath, nextOff], count: 1}]);
                    this.setNestedCaret(this.activeNodePath, nextOff);
                }
                return;
            }
            if (e.key === "Delete") {
                e.preventDefault();
                const len = textLengthAtPath(model, this.activeNodePath);
                if (this.activeOffset < len) {
                    this.unit.edit([{op: "delete", at: [...this.activeNodePath, this.activeOffset], count: 1}]);
                    this.setNestedCaret(this.activeNodePath, this.activeOffset);
                }
                return;
            }
            if (e.key === "Enter" && this.activeNodePath.length === 2) {
                e.preventDefault();
                this.unit.edit([{op: "split", at: [...this.activeNodePath, this.activeOffset]}]);
                this.setNestedCaret([this.activeNodePath[0], this.activeNodePath[1] + 1], 0);
                return;
            }
            return;
        }

        if (mod && e.key.toLowerCase() === "a") {
            e.preventDefault();
            const count = model.children?.length ?? 1;
            const lastBlock = Math.max(0, count - 1);
            this.setSelection({blockIndex: 0, offset: 0}, {blockIndex: lastBlock, offset: blockTextLength(model, lastBlock)});
            return;
        }

        if (e.key === "ArrowLeft" || e.key === "ArrowRight") {
            e.preventDefault();
            const delta = e.key === "ArrowLeft" ? -1 : 1;
            const next = moveCursorHorizontal(model, this.focusCursor, delta);
            if (e.shiftKey) this.setSelection(this.cursor, next);
            else if (!isCollapsed(this.currentRange())) {
                const {start, end} = orderedRange(this.currentRange());
                this.setSelection(delta < 0 ? start : end);
            } else {
                this.setSelection(next);
            }
            return;
        }

        if (e.key === "ArrowUp" || e.key === "ArrowDown") {
            e.preventDefault();
            const delta = e.key === "ArrowUp" ? -1 : 1;
            if (e.altKey && !mod && this.editMode === "editing") {
                this.moveActiveBlock(delta);
                return;
            }
            const next = moveCursorVertical(model, this.focusCursor, delta);
            if (e.shiftKey) this.setSelection(this.cursor, next);
            else this.setSelection(next);
            return;
        }

        if (e.key === "Home" || e.key === "End") {
            e.preventDefault();
            const target: TextCursor = {
                blockIndex: this.focusCursor.blockIndex,
                offset: e.key === "Home" ? 0 : blockTextLength(model, this.focusCursor.blockIndex),
            };
            if (e.shiftKey) this.setSelection(this.cursor, target);
            else this.setSelection(target);
            return;
        }

        if (e.key === "Enter") {
            e.preventDefault();
            if (this.editMode === "viewing") return;
            const range = this.currentRange();
            const edits: EditOp[] = [];
            let target = this.cursor;
            if (!isCollapsed(range)) {
                const del = buildRangeDeleteEdits(model, range);
                edits.push(...del.edits);
                target = del.nextCursor;
            }
            edits.push({op: "split", at: [target.blockIndex, target.offset]});
            this.unit.edit(edits);
            this.setSelection({blockIndex: target.blockIndex + 1, offset: 0});
            return;
        }

        if (e.key === "Backspace") {
            e.preventDefault();
            if (this.editMode === "viewing") return;
            const range = this.currentRange();
            if (!isCollapsed(range)) {
                if (this.editMode === "suggesting") {
                    const {start, end} = orderedRange(range);
                    const edits: EditOp[] = [];
                    for (let b = start.blockIndex; b <= end.blockIndex; b++) {
                        const bLen = blockTextLength(model, b);
                        const s = b === start.blockIndex ? start.offset : 0;
                        const eOff = b === end.blockIndex ? end.offset : bLen;
                        if (eOff > s) edits.push({op: "update", at: [b, s], length: eOff - s, attrs: {suggestion: "delete"}});
                    }
                    if (edits.length > 0) this.unit.edit(edits);
                    this.setSelection(start);
                    return;
                }
                const del = buildRangeDeleteEdits(model, range);
                if (del.edits.length > 0) {
                    this.unit.edit(del.edits);
                    this.setSelection(del.nextCursor);
                }
                return;
            }
            if (this.cursor.offset > 0) {
                const nextOffset = this.cursor.offset - 1;
                if (this.editMode === "suggesting") {
                    const node = model.children?.[this.cursor.blockIndex] ?? null;
                    const prevMarks = marksAtNode(node, this.cursor.offset);
                    if (prevMarks.suggestion === "insert") {
                        this.unit.edit([{op: "delete", at: [this.cursor.blockIndex, nextOffset], count: 1}]);
                    } else {
                        this.unit.edit([
                            {op: "update", at: [this.cursor.blockIndex, nextOffset], length: 1, attrs: {suggestion: "delete"}},
                        ]);
                    }
                    this.setSelection({blockIndex: this.cursor.blockIndex, offset: nextOffset});
                    return;
                }
                this.unit.edit([{op: "delete", at: [this.cursor.blockIndex, nextOffset], count: 1}]);
                this.setSelection({blockIndex: this.cursor.blockIndex, offset: nextOffset});
            } else if (this.cursor.blockIndex > 0 && this.editMode === "editing") {
                const prevBlock = this.cursor.blockIndex - 1;
                const prevLen = blockTextLength(model, prevBlock);
                this.unit.edit([{op: "merge", at: [this.cursor.blockIndex]}]);
                this.setSelection({blockIndex: prevBlock, offset: prevLen});
            }
            return;
        }

        if (e.key === "Delete") {
            e.preventDefault();
            if (this.editMode === "viewing") return;
            const range = this.currentRange();
            if (!isCollapsed(range)) {
                if (this.editMode === "suggesting") {
                    const {start, end} = orderedRange(range);
                    const edits: EditOp[] = [];
                    for (let b = start.blockIndex; b <= end.blockIndex; b++) {
                        const bLen = blockTextLength(model, b);
                        const s = b === start.blockIndex ? start.offset : 0;
                        const eOff = b === end.blockIndex ? end.offset : bLen;
                        if (eOff > s) edits.push({op: "update", at: [b, s], length: eOff - s, attrs: {suggestion: "delete"}});
                    }
                    if (edits.length > 0) this.unit.edit(edits);
                    this.setSelection(start);
                    return;
                }
                const del = buildRangeDeleteEdits(model, range);
                if (del.edits.length > 0) {
                    this.unit.edit(del.edits);
                    this.setSelection(del.nextCursor);
                }
                return;
            }
            const len = blockTextLength(model, this.cursor.blockIndex);
            const count = model.children?.length ?? 0;
            if (this.cursor.offset < len) {
                if (this.editMode === "suggesting") {
                    this.unit.edit([
                        {op: "update", at: [this.cursor.blockIndex, this.cursor.offset], length: 1, attrs: {suggestion: "delete"}},
                    ]);
                    this.setSelection({blockIndex: this.cursor.blockIndex, offset: this.cursor.offset + 1});
                    return;
                }
                this.unit.edit([{op: "delete", at: [this.cursor.blockIndex, this.cursor.offset], count: 1}]);
                this.setSelection(this.cursor);
            } else if (this.cursor.blockIndex < count - 1 && this.editMode === "editing") {
                this.unit.edit([{op: "merge", at: [this.cursor.blockIndex + 1]}]);
                this.setSelection(this.cursor);
            }
        }
    };

    private hitTestPoint(clientX: number, clientY: number): {nodePath: number[]; offset: number} | null {
        const docWithCaret = document as Document & {
            caretPositionFromPoint?: (x: number, y: number) => {offsetNode: Node; offset: number} | null;
            caretRangeFromPoint?: (x: number, y: number) => Range | null;
        };

        let targetNode: Node | null = null;
        let domOffset = 0;

        if (typeof docWithCaret.caretPositionFromPoint === "function") {
            const pos = docWithCaret.caretPositionFromPoint(clientX, clientY);
            if (pos) {
                targetNode = pos.offsetNode;
                domOffset = pos.offset;
            }
        } else if (typeof docWithCaret.caretRangeFromPoint === "function") {
            const r = docWithCaret.caretRangeFromPoint(clientX, clientY);
            if (r) {
                targetNode = r.startContainer;
                domOffset = r.startOffset;
            }
        }

        const el = targetNode
            ? targetNode.nodeType === Node.ELEMENT_NODE
                ? (targetNode as HTMLElement)
                : targetNode.parentElement
            : (document.elementFromPoint(clientX, clientY) as HTMLElement | null);

        const runEl = el?.closest<HTMLElement>("[data-run-start]");
        if (runEl) {
            const nodePath = decodePath(runEl.dataset.nodePath);
            if (nodePath) {
                const runStart = Number(runEl.dataset.runStart ?? "0");
                const runEnd = Number(runEl.dataset.runEnd ?? String(runStart));
                return {nodePath, offset: Math.min(runEnd, runStart + domOffset)};
            }
        }

        const editableEl = el?.closest<HTMLElement>("[data-node-path]");
        if (editableEl) {
            const nodePath = decodePath(editableEl.dataset.nodePath);
            if (nodePath) {
                const rect = editableEl.getBoundingClientRect();
                const offset = clientX - rect.left < 16 ? 0 : textLengthAtPath(this.unit.readModel(), nodePath);
                return {nodePath, offset};
            }
        }

        return null;
    }

    private handlePointerDown = (e: PointerEvent): void => {
        if (e.button !== 0) return;
        const target = e.target as HTMLElement | null;
        if (target?.dataset.colResize !== undefined) {
            e.preventDefault();
            e.stopPropagation();
            const tableIndex = Number(target.dataset.tableIndex ?? "0");
            const colIndex = Number(target.dataset.colResize ?? "0");
            const tableEl = target.closest("table");
            if (tableEl) {
                const cols = Array.from(tableEl.querySelectorAll<HTMLElement>("colgroup col"));
                const firstRowCells = Array.from(tableEl.querySelectorAll<HTMLElement>("tr:first-child > th, tr:first-child > td"));
                const startWidths = cols.length > 0
                    ? cols.map((c, idx) => Math.round(c.getBoundingClientRect().width || firstRowCells[idx]?.getBoundingClientRect().width || 160))
                    : firstRowCells.map(c => Math.round(c.getBoundingClientRect().width || 160));
                if (startWidths.length > 0) {
                    this.resizingCol = {
                        tableIndex,
                        colIndex,
                        startX: e.clientX,
                        startWidths,
                        currentWidths: [...startWidths],
                    };
                }
            }
            return;
        }
        if (target?.dataset.figureResize !== undefined) {
            e.preventDefault();
            const blockIndex = Number(target.dataset.figureBlock ?? "0");
            const width = Number(target.dataset.figureResize);
            this.updateFigureImageWidth(blockIndex, width);
            return;
        }
        if (target?.dataset.figureDrag !== undefined) {
            e.preventDefault();
            e.stopPropagation();
            const blockIndex = Number(target.dataset.figureDrag ?? "0");
            const figEl = target.closest<HTMLElement>("[data-figure-block]");
            const imgEl = figEl?.querySelector<HTMLImageElement>(".doc-figure-img");
            const startWidth = Math.round(imgEl?.getBoundingClientRect().width || 440);
            this.selectedFigureIndex = blockIndex;
            this.resizingFigure = {
                blockIndex,
                startX: e.clientX,
                startWidth,
                currentWidth: startWidth,
            };
            return;
        }
        if (target?.dataset.tableAddRow !== undefined) {
            e.preventDefault();
            e.stopPropagation();
            this.appendTableRow(Number(target.dataset.tableAddRow));
            return;
        }
        if (target?.dataset.tableAddCol !== undefined) {
            e.preventDefault();
            e.stopPropagation();
            this.appendTableColumn(Number(target.dataset.tableAddCol));
            return;
        }
        if (target?.dataset.codeCopyBlock !== undefined) {
            e.preventDefault();
            e.stopPropagation();
            const idx = Number(target.dataset.codeCopyBlock);
            const node = this.unit.readModel().children?.[idx];
            const text = node ? extractNodeText(node) : "";
            if (typeof navigator !== "undefined" && navigator.clipboard?.writeText) {
                void navigator.clipboard.writeText(text);
            }
            const orig = target.textContent ?? "복사";
            target.textContent = "복사됨 ✓";
            target.classList.add("copied");
            window.setTimeout(() => {
                if (target.isConnected) {
                    target.textContent = orig;
                    target.classList.remove("copied");
                }
            }, 1400);
            return;
        }
        if (target?.closest("[data-code-lang-select]")) {
            return; // Let native select dropdown open cleanly
        }
        if (target?.dataset.figureDelete !== undefined) {
            e.preventDefault();
            const blockIndex = Number(target.dataset.figureDelete);
            this.unit.edit([{op: "delete", at: [blockIndex], count: 1}]);
            this.selectedFigureIndex = null;
            this.setSelection({blockIndex: Math.max(0, blockIndex - 1), offset: 0});
            return;
        }
        const figEl = target?.closest<HTMLElement>("[data-figure-block]");
        if (figEl && !target?.closest("[data-node-path]")) {
            e.preventDefault();
            this.selectedFigureIndex = Number(figEl.dataset.figureBlock ?? "0");
            this.closeSlashMenu();
            this.render();
            return;
        }
        if (this.selectedFigureIndex !== null) {
            this.selectedFigureIndex = null;
        }
        this.closeSlashMenu();
        if (target?.dataset.taskToggle !== undefined) {
            e.preventDefault();
            const blockIndex = Number(target.dataset.taskToggle);
            const node = this.unit.readModel().children?.[blockIndex];
            const nextChecked = !(node?.attrs?.checked === true);
            this.unit.edit([{op: "update", at: [blockIndex], attrs: {checked: nextChecked}}]);
            this.render();
            return;
        }
        if (target?.dataset.toggleCollapse !== undefined) {
            e.preventDefault();
            const blockIndex = Number(target.dataset.toggleCollapse);
            const node = this.unit.readModel().children?.[blockIndex];
            const nextCollapsed = !(node?.attrs?.collapsed === true);
            this.unit.edit([{op: "update", at: [blockIndex], attrs: {collapsed: nextCollapsed}}]);
            this.render();
            return;
        }
        if (target?.dataset.tocTarget !== undefined) {
            e.preventDefault();
            this.scrollToBlock(Number(target.dataset.tocTarget));
            return;
        }
        if (target?.dataset.equationBlock !== undefined) {
            e.preventDefault();
            const blockIndex = Number(target.dataset.equationBlock);
            const node = this.unit.readModel().children?.[blockIndex];
            const curLatex = typeof node?.attrs?.latex === "string" ? node.attrs.latex : "E = mc^2";
            const next = typeof window !== "undefined" ? window.prompt("수식 (LaTeX) 편집", curLatex) : null;
            if (next !== null && next.trim()) {
                this.unit.edit([{op: "update", at: [blockIndex], attrs: {latex: next.trim()}}]);
                this.render();
            }
            return;
        }
        if (target?.closest("a.doc-link") && (e.metaKey || e.ctrlKey)) {
            return; // Allow Cmd/Ctrl+Click to follow link
        }

        const hit = this.hitTestPoint(e.clientX, e.clientY);
        this.focus();
        if (!hit) return;
        e.preventDefault();
        if (hit.nodePath.length > 1) {
            this.dragging = false;
            this.setNestedCaret(hit.nodePath, hit.offset);
            return;
        }
        this.dragging = true;
        const nextCursor: TextCursor = {blockIndex: hit.nodePath[0], offset: hit.offset};
        if (e.shiftKey) this.setSelection(this.cursor, nextCursor);
        else this.setSelection(nextCursor);
    };

    private handlePointerMove = (e: PointerEvent): void => {
        if (this.resizingFigure) {
            const dx = e.clientX - this.resizingFigure.startX;
            const nextWidth = Math.max(120, Math.min(680, Math.round(this.resizingFigure.startWidth + dx)));
            this.resizingFigure.currentWidth = nextWidth;
            const figEl = this.surface.querySelector<HTMLElement>(
                `[data-figure-block="${this.resizingFigure.blockIndex}"]`,
            );
            const imgEl = figEl?.querySelector<HTMLImageElement>(".doc-figure-img");
            if (imgEl) imgEl.style.width = `${nextWidth}px`;
            const pill = figEl?.querySelector<HTMLElement>(".doc-figure-size-pill");
            if (pill) pill.textContent = `${nextWidth}px`;
            return;
        }
        if (this.resizingCol) {
            const dx = e.clientX - this.resizingCol.startX;
            const idx = this.resizingCol.colIndex;
            const nextWidth = Math.max(64, Math.min(540, Math.round(this.resizingCol.startWidths[idx] + dx)));
            this.resizingCol.currentWidths[idx] = nextWidth;
            const tableEl = this.surface.querySelector<HTMLElement>(
                `[data-block-index="${this.resizingCol.tableIndex}"] table`,
            );
            const colEl = tableEl?.querySelectorAll<HTMLElement>("colgroup col")[idx];
            if (colEl) colEl.style.width = `${nextWidth}px`;
            return;
        }
        if (!this.dragging) return;
        const hit = this.hitTestPoint(e.clientX, e.clientY);
        if (hit && hit.nodePath.length === 1) {
            this.setSelection(this.cursor, {blockIndex: hit.nodePath[0], offset: hit.offset});
        }
    };

    private handlePointerUp = (): void => {
        if (this.resizingFigure) {
            const {blockIndex, currentWidth} = this.resizingFigure;
            this.resizingFigure = null;
            this.updateFigureImageWidth(blockIndex, currentWidth);
            return;
        }
        if (this.resizingCol) {
            const {tableIndex, currentWidths} = this.resizingCol;
            this.resizingCol = null;
            this.setTableColumnWidths(tableIndex, currentWidths);
            return;
        }
        const wasDragging = this.dragging;
        this.dragging = false;
        if (wasDragging && this.formatPainterMarks) {
            this.applyFormatPainterToSelection();
        }
    };

    // ── Public Word-Processor Formatting, Marks & Structure Commands ──────

    focus(): void {
        this.input.focus({preventScroll: true});
    }

    setLayoutMode(mode: DocLayoutMode): void {
        if (this.layoutMode === mode) return;
        this.layoutMode = mode;
        this.render();
    }

    setEditMode(mode: DocEditMode): void {
        if (this.editMode === mode) return;
        this.editMode = mode;
        this.render();
        this.focus();
    }

    setColumns(columns: 1 | 2 | 3): void {
        this.setPageConfig({columns});
    }

    acceptAllSuggestions(): number {
        const model = this.unit.readModel();
        const edits: EditOp[] = [];
        collectSuggestionResolutionEdits(model, [], "accept", edits);
        if (edits.length > 0) {
            this.unit.edit(edits);
            this.resolveAnchorsToCursor();
            this.render();
        }
        this.focus();
        return edits.length;
    }

    rejectAllSuggestions(): number {
        const model = this.unit.readModel();
        const edits: EditOp[] = [];
        collectSuggestionResolutionEdits(model, [], "reject", edits);
        if (edits.length > 0) {
            this.unit.edit(edits);
            this.resolveAnchorsToCursor();
            this.render();
        }
        this.focus();
        return edits.length;
    }

    clearFormatting(): void {
        if (this.editMode === "viewing") return;
        const resetMarks: Marks = {
            bold: false,
            italic: false,
            underline: false,
            strike: false,
            code: false,
            superscript: false,
            subscript: false,
            color: "",
            highlight: "",
            fontFamily: "",
            fontSize: 15,
            link: "",
        };
        const model = this.unit.readModel();
        if (this.isNestedActive() || isCollapsed(this.currentRange())) {
            this.typingMarks = {...resetMarks};
            this.emitStats(model, 1);
            this.focus();
            return;
        }
        const {start, end} = orderedRange(this.currentRange());
        const edits: EditOp[] = [];
        for (let b = start.blockIndex; b <= end.blockIndex; b++) {
            const bLen = blockTextLength(model, b);
            const s = b === start.blockIndex ? start.offset : 0;
            const eOff = b === end.blockIndex ? end.offset : bLen;
            if (eOff > s) edits.push({op: "update", at: [b, s], length: eOff - s, attrs: {...resetMarks}});
        }
        if (edits.length > 0) {
            this.unit.edit(edits);
            this.resolveAnchorsToCursor();
            this.render();
        }
        this.focus();
    }

    toggleFormatPainter(): void {
        if (this.formatPainterMarks) {
            this.formatPainterMarks = null;
            this.surface.classList.remove("doc-format-painter-cursor");
            this.render();
            return;
        }
        const model = this.unit.readModel();
        const node = nodeAtPath(model, this.activeNodePath);
        const cur = this.typingMarks ?? marksAtNode(node, this.activeOffset);
        this.formatPainterMarks = {
            bold: Boolean(cur.bold),
            italic: Boolean(cur.italic),
            underline: Boolean(cur.underline),
            strike: Boolean(cur.strike),
            code: Boolean(cur.code),
            superscript: Boolean(cur.superscript),
            subscript: Boolean(cur.subscript),
            color: typeof cur.color === "string" ? cur.color : "",
            highlight: typeof cur.highlight === "string" ? cur.highlight : "",
            fontFamily: typeof cur.fontFamily === "string" ? cur.fontFamily : "",
            fontSize: typeof cur.fontSize === "number" ? cur.fontSize : 15,
        };
        this.surface.classList.add("doc-format-painter-cursor");
        this.render();
    }

    private applyFormatPainterToSelection(): void {
        const marks = this.formatPainterMarks;
        if (!marks) return;
        this.formatPainterMarks = null;
        this.surface.classList.remove("doc-format-painter-cursor");
        if (this.editMode === "viewing") {
            this.render();
            return;
        }
        const model = this.unit.readModel();
        if (this.isNestedActive() || isCollapsed(this.currentRange())) {
            this.typingMarks = {...marks};
            this.render();
            return;
        }
        const {start, end} = orderedRange(this.currentRange());
        const edits: EditOp[] = [];
        for (let b = start.blockIndex; b <= end.blockIndex; b++) {
            const bLen = blockTextLength(model, b);
            const s = b === start.blockIndex ? start.offset : 0;
            const eOff = b === end.blockIndex ? end.offset : bLen;
            if (eOff > s) edits.push({op: "update", at: [b, s], length: eOff - s, attrs: {...marks}});
        }
        if (edits.length > 0) {
            this.unit.edit(edits);
            this.resolveAnchorsToCursor();
        }
        this.render();
    }

    setPageConfig(next: Partial<PageConfig>): void {
        this.pageConfig = {...this.pageConfig, ...next};
        this.measuredHeights.clear();
        this.render();
    }

    setHeaderFooter(headerText: string, footerText: string): void {
        this.setPageConfig({headerText, footerText});
    }

    insertFigureImage(src: string, alt = "Inserted image", caption = "이미지 설명을 입력하세요", width = 440): void {
        const model = this.unit.readModel();
        const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
        const figure: NodeJSON = {
            type: "figure",
            attrs: {alt},
            children: [
                {
                    type: "image-block",
                    runs: [{type: "inline-image", attrs: {src, alt, width, height: Math.round(width * 0.56)}}],
                },
                {
                    type: "caption",
                    runs: caption ? [{text: caption, marks: {}}] : [],
                },
            ],
        };
        this.unit.edit([{op: "insert", at: [insertAt], content: [figure]}]);
        this.selectedFigureIndex = insertAt;
        this.setNestedCaret([insertAt, 1], caption.length);
        this.focus();
    }

    updateFigureImageWidth(blockIndex: number, width: number): void {
        const clamped = Math.max(120, Math.min(680, Math.round(width)));
        this.unit.edit([
            {
                op: "update",
                at: [blockIndex, 0, 0],
                attrs: {width: clamped, height: Math.round(clamped * 0.56)},
            },
        ]);
        this.render();
    }

    addComment(text: string, author = this.userProfile.name): DocComment {
        const model = this.unit.readModel();
        const range = this.currentRange();
        const quote = !this.isNestedActive() && !isCollapsed(range)
            ? extractRangeText(model, range).slice(0, 80)
            : extractNodeText(model.children?.[this.cursor.blockIndex] ?? {type: "paragraph"}).slice(0, 60);
        const comment: DocComment = {
            id: `cmt-${crypto.randomUUID().slice(0, 8)}`,
            author,
            text: text.trim(),
            quote: quote || "(빈 블록)",
            createdAt: new Date().toLocaleTimeString("ko-KR", {hour: "2-digit", minute: "2-digit"}),
            anchorKey: this.anchorKey,
            focusKey: this.focusKey,
            resolved: false,
        };
        // Anchor inline selection with CRDT `commentId` mark (v1.4.0) so comment survives block shifts
        if (!this.isNestedActive() && !isCollapsed(range)) {
            const {start, end} = orderedRange(range);
            const edits: EditOp[] = [];
            for (let b = start.blockIndex; b <= end.blockIndex; b++) {
                const from = b === start.blockIndex ? start.offset : 0;
                const to = b === end.blockIndex ? end.offset : blockTextLength(model, b);
                if (to > from) {
                    edits.push({op: "update", at: [b, from], length: to - from, attrs: {commentId: comment.id}});
                }
            }
            if (edits.length > 0) {
                this.unit.edit(edits);
            }
        }
        this.comments = [comment, ...this.comments];
        this.render();
        return comment;
    }

    toggleResolveComment(id: string): void {
        this.comments = this.comments.map(c => (c.id === id ? {...c, resolved: !c.resolved} : c));
        this.render();
    }

    deleteComment(id: string): void {
        this.comments = this.comments.filter(c => c.id !== id);
        this.render();
    }

    focusComment(id: string): void {
        const c = this.comments.find(item => item.id === id);
        if (!c?.anchorKey) return;
        const p = this.unit.client.locateAnchor(c.anchorKey);
        if (!p || p.length === 0) return;
        const blockIndex = p[0];
        this.scrollToBlock(blockIndex);
    }

    getPageConfig(): PageConfig {
        return {...this.pageConfig};
    }

    scrollToBlock(blockIndex: number): void {
        const el = this.surface.querySelector<HTMLElement>(`[data-block-index="${blockIndex}"]`);
        el?.scrollIntoView({behavior: "smooth", block: "center"});
        this.setSelection({blockIndex, offset: 0});
        this.focus();
    }

    toggleMark(mark: keyof Marks & string): void {
        const model = this.unit.readModel();
        if (this.isNestedActive() || isCollapsed(this.currentRange())) {
            const node = nodeAtPath(model, this.activeNodePath);
            const base = this.typingMarks ?? marksAtNode(node, this.activeOffset);
            this.typingMarks = {...base, [mark]: !base[mark]};
            this.emitStats(model, 1);
            this.focus();
            return;
        }

        const {start, end} = orderedRange(this.currentRange());
        const currentVal = Boolean(marksAtNode(model.children?.[start.blockIndex] ?? null, start.offset + 1)[mark]);
        const nextVal = !currentVal;
        const edits: EditOp[] = [];

        for (let b = start.blockIndex; b <= end.blockIndex; b++) {
            const from = b === start.blockIndex ? start.offset : 0;
            const to = b === end.blockIndex ? end.offset : blockTextLength(model, b);
            if (to > from) {
                edits.push({op: "update", at: [b, from], length: to - from, attrs: {[mark]: nextVal}});
            }
        }
        if (edits.length > 0) {
            this.unit.edit(edits);
            this.resolveAnchorsToCursor();
            this.render();
        }
        this.focus();
    }

    /**
     * Moves any top-level block from `fromIndex` to `toIndex` in CRDT document order.
     */
    moveBlock(fromIndex: number, toIndex: number): boolean {
        if (this.editMode !== "editing") return false;
        const model = this.unit.readModel();
        const edits = buildMoveBlockEdits(model, fromIndex, toIndex);
        if (edits.length === 0) return false;
        this.unit.edit(edits);
        const clampedTo = Math.max(0, Math.min((model.children?.length ?? 1) - 1, toIndex));
        this.setSelection({blockIndex: clampedTo, offset: 0});
        return true;
    }

    /**
     * Moves the active top-level block up (-1) or down (+1) in CRDT document order (Alt+ArrowUp / Alt+ArrowDown).
     */
    moveActiveBlock(delta: -1 | 1): boolean {
        if (this.editMode !== "editing" || this.isNestedActive()) return false;
        const idx = this.cursor.blockIndex;
        const prevOff = this.cursor.offset;
        const ok = this.moveBlock(idx, idx + delta);
        if (ok) this.setSelection({blockIndex: idx + delta, offset: prevOff});
        return ok;
    }

    duplicateBlock(blockIndex: number): boolean {
        if (this.editMode !== "editing") return false;
        const model = this.unit.readModel();
        const edits = buildDuplicateBlockEdits(model, blockIndex);
        if (edits.length === 0) return false;
        this.unit.edit(edits);
        this.setSelection({blockIndex: blockIndex + 1, offset: 0});
        this.focus();
        return true;
    }

    deleteBlock(blockIndex: number): boolean {
        if (this.editMode !== "editing") return false;
        const model = this.unit.readModel();
        const edits = buildDeleteBlockEdits(model, blockIndex);
        if (edits.length === 0) return false;
        this.unit.edit(edits);
        const nextIdx = Math.max(0, Math.min(blockIndex, (model.children?.length ?? 1) - 2));
        this.setSelection({blockIndex: nextIdx, offset: 0});
        this.focus();
        return true;
    }

    insertBlockBelow(blockIndex: number, type = "paragraph"): number {
        const model = this.unit.readModel();
        const insertAt = Math.max(0, Math.min(model.children?.length ?? 0, blockIndex + 1));
        const node: NodeJSON = type === "code-block"
            ? {type: "code-block", attrs: {language: "typescript"}, runs: []}
            : {type, runs: []};
        this.unit.edit([{op: "insert", at: [insertAt], content: [node]}]);
        this.setSelection({blockIndex: insertAt, offset: 0});
        this.focus();
        return insertAt;
    }

    convertBlockType(blockIndex: number, targetType: string): boolean {
        if (this.editMode === "viewing") return false;
        const model = this.unit.readModel();
        const edits = buildConvertBlockTypeEdits(model, blockIndex, targetType);
        if (edits.length === 0) return false;
        this.unit.edit(edits);
        if (targetType === "callout" || targetType === "toggle") {
            const afterModel = this.unit.readModel();
            const actualIdx = afterModel.children?.[blockIndex]?.type === targetType
                ? blockIndex
                : (afterModel.children?.[blockIndex + 1]?.type === targetType ? blockIndex + 1 : blockIndex);
            this.setNestedCaret([actualIdx, 0], 0);
        } else {
            this.setSelection({blockIndex, offset: 0});
        }
        this.focus();
        return true;
    }

    getBlockType(blockIndex: number): string {
        return this.unit.readModel().children?.[blockIndex]?.type ?? "paragraph";
    }

    setCodeBlockLanguage(blockIndex: number, language: string): void {
        const model = this.unit.readModel();
        const node = model.children?.[blockIndex];
        if (node?.type !== "code-block") return;
        this.unit.edit([{op: "update", at: [blockIndex], attrs: {language: language || "text"}}]);
        this.render();
    }

    getSuggestionSpanAt(nodePath: number[], offset: number): SuggestionSpanInfo | null {
        const node = nodeAtPath(this.unit.readModel(), nodePath);
        return findContiguousSuggestionSpan(node, offset);
    }

    resolveSuggestionAt(nodePath: number[], offset: number, decision: "accept" | "reject"): boolean {
        const model = this.unit.readModel();
        const res = buildResolveSuggestionSpanEdits(model, nodePath, offset, decision);
        if (!res || res.edits.length === 0) return false;
        this.unit.edit(res.edits);
        this.resolveAnchorsToCursor();
        this.render();
        this.focus();
        return true;
    }

    getLinkSpanAt(nodePath: number[], offset: number): LinkSpanInfo | null {
        const node = nodeAtPath(this.unit.readModel(), nodePath);
        return findContiguousLinkSpan(node, offset);
    }

    updateLinkSpan(nodePath: number[], start: number, end: number, nextUrl: string): boolean {
        if (this.editMode === "viewing" || end <= start) return false;
        this.unit.edit([{op: "update", at: [...nodePath, start], length: end - start, attrs: {link: nextUrl.trim()}}]);
        this.resolveAnchorsToCursor();
        this.render();
        this.focus();
        return true;
    }

    /**
     * Applies value marks (color, highlight, link, fontFamily, fontSize).
     */
    setMarkValue(mark: "color" | "highlight" | "link" | "fontFamily" | "fontSize" | "commentId", value: string | number): void {
        const model = this.unit.readModel();
        if (this.isNestedActive() || isCollapsed(this.currentRange())) {
            const node = nodeAtPath(model, this.activeNodePath);
            const base = this.typingMarks ?? marksAtNode(node, this.activeOffset);
            this.typingMarks = {...base, [mark]: value};
            this.emitStats(model, 1);
            this.focus();
            return;
        }

        const {start, end} = orderedRange(this.currentRange());
        const edits: EditOp[] = [];
        for (let b = start.blockIndex; b <= end.blockIndex; b++) {
            const from = b === start.blockIndex ? start.offset : 0;
            const to = b === end.blockIndex ? end.offset : blockTextLength(model, b);
            if (to > from) {
                edits.push({op: "update", at: [b, from], length: to - from, attrs: {[mark]: value}});
            }
        }
        if (edits.length > 0) {
            this.unit.edit(edits);
            this.resolveAnchorsToCursor();
            this.render();
        }
        this.focus();
    }

    setBlockType(type: string): void {
        if (this.isNestedActive()) return;
        const {start, end} = orderedRange(this.currentRange());
        const edits: EditOp[] = [];
        for (let b = start.blockIndex; b <= end.blockIndex; b++) {
            edits.push({op: "update", at: [b], attrs: {type}});
        }
        if (edits.length > 0) {
            this.unit.edit(edits);
            this.resolveAnchorsToCursor();
            this.render();
        }
        this.focus();
    }

    toggleList(listType: "bullet" | "numbered"): void {
        if (this.isNestedActive()) {
            this.unit.edit([{op: "update", at: [...this.activeNodePath], attrs: {type: "paragraph"}}]);
            this.resolveAnchorsToCursor();
            this.render();
            this.focus();
            return;
        }
        const b = this.cursor.blockIndex;
        this.unit.edit([{op: "update", at: [b], attrs: {type: "list-item", listType}}]);
        this.resolveAnchorsToCursor();
        this.render();
        this.focus();
    }

    setAlign(align: ParagraphAlign): void {
        if (this.isNestedActive()) return;
        const b = this.cursor.blockIndex;
        const node = this.unit.readModel().children?.[b];
        if (node?.type !== "paragraph") {
            this.unit.edit([
                {op: "update", at: [b], attrs: {type: "paragraph"}},
                {op: "update", at: [b], attrs: {style: {align}}},
            ]);
        } else {
            this.unit.edit([{op: "update", at: [b], attrs: {style: {align}}}]);
        }
        this.render();
        this.focus();
    }

    setSpacing(spacing: number): void {
        if (this.isNestedActive()) return;
        const b = this.cursor.blockIndex;
        const node = this.unit.readModel().children?.[b];
        if (node?.type !== "paragraph") return;
        this.unit.edit([{op: "update", at: [b], attrs: {style: {spacing}}}]);
        this.render();
        this.focus();
    }

    adjustIndent(delta: -1 | 1): void {
        if (this.isNestedActive()) return;
        const b = this.cursor.blockIndex;
        const node = this.unit.readModel().children?.[b];
        if (node?.type !== "paragraph") return;
        const cur = styleOfNode(node).indent;
        const next = Math.max(0, Math.min(8, cur + delta));
        if (next === cur) return;
        this.unit.edit([{op: "update", at: [b], attrs: {style: {indent: next}}}]);
        this.render();
        this.focus();
    }

    insertCallout(tone: "info" | "warning" | "success" | "ai" = "info", text = "핵심 안내 사항을 입력하세요."): void {
        const model = this.unit.readModel();
        const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
        const callout: NodeJSON = {
            type: "callout",
            attrs: {tone, icon: "sparkle"},
            children: [{type: "paragraph", runs: [{text, marks: {}}]}],
        };
        this.unit.edit([{op: "insert", at: [insertAt], content: [callout]}]);
        this.setNestedCaret([insertAt, 0], text.length);
        this.focus();
    }

    insertSheetEmbed(sheetUnitId: string, range = "A1:D5", title?: string): void {
        const insertAt = Math.min(this.cursor.blockIndex + 1, this.unit.readModel().children?.length ?? 0);
        this.unit.edit([
            {
                op: "insert",
                at: [insertAt],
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
        this.render();
    }

    insertDivider(): void {
        const model = this.unit.readModel();
        const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
        this.unit.edit([{op: "insert", at: [insertAt], content: [{type: "divider"}]}]);
        this.render();
        this.focus();
    }

    insertPageBreak(): void {
        const model = this.unit.readModel();
        const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
        this.unit.edit([
            {
                op: "insert",
                at: [insertAt],
                content: [{type: "page-break"}, {type: "paragraph", runs: []}],
            },
        ]);
        this.setSelection({blockIndex: insertAt + 1, offset: 0});
        this.focus();
    }

    insertToc(title = "목차"): void {
        const model = this.unit.readModel();
        const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
        this.unit.edit([{op: "insert", at: [insertAt], content: [{type: "toc", attrs: {title}}]}]);
        this.render();
        this.focus();
    }

    insertEquation(latex = "E = mc^2"): void {
        const model = this.unit.readModel();
        const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
        this.unit.edit([{op: "insert", at: [insertAt], content: [{type: "equation", attrs: {latex}}]}]);
        this.render();
        this.focus();
    }

    insertToggle(title = "세부 내용 펼치기", body = "여기에 접이식 세부 내용을 작성하세요."): void {
        const model = this.unit.readModel();
        const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
        this.unit.edit([
            {
                op: "insert",
                at: [insertAt],
                content: [
                    {
                        type: "toggle",
                        attrs: {title, collapsed: false},
                        children: [{type: "paragraph", runs: [{text: body, marks: {}}]}],
                    },
                ],
            },
        ]);
        this.setNestedCaret([insertAt, 0], body.length);
        this.focus();
    }

    insertFootnote(content: string): void {
        if (!content.trim() || this.isNestedActive()) return;
        const model = this.unit.readModel();
        const block = model.children?.[this.cursor.blockIndex];
        if (block?.type !== "paragraph") return;
        this.unit.edit([
            {
                op: "insert",
                at: [this.cursor.blockIndex, this.cursor.offset],
                content: [{type: "footnote", attrs: {content: content.trim()}}],
            },
        ]);
        this.setSelection({blockIndex: this.cursor.blockIndex, offset: this.cursor.offset + 1});
        this.focus();
    }

    importMarkdown(markdown: string): void {
        const nodes = markdownToDocumentNodes(markdown);
        const model = this.unit.readModel();
        const insertAt = model.children?.length ?? 0;
        this.unit.edit([{op: "insert", at: [insertAt], content: nodes}]);
        this.setSelection({blockIndex: insertAt, offset: 0});
        this.focus();
    }

    async importDocxBytes(bytes: Uint8Array): Promise<void> {
        const nodes = await docxBytesToDocumentNodes(bytes);
        const model = this.unit.readModel();
        const insertAt = model.children?.length ?? 0;
        this.unit.edit([{op: "insert", at: [insertAt], content: nodes}]);
        this.setSelection({blockIndex: insertAt, offset: 0});
        this.focus();
    }

    exportDocxBytes(): Uint8Array {
        return documentToDocxBytes(this.unit.readModel());
    }

    insertMention(kind: "user" | "agent" | "unit" | "date", label: string, id = ""): void {
        if (!label.trim() || this.editMode === "viewing" || this.isNestedActive()) return;
        const model = this.unit.readModel();
        const block = model.children?.[this.cursor.blockIndex];
        if (block?.type !== "paragraph") return;
        this.unit.edit([
            {
                op: "insert",
                at: [this.cursor.blockIndex, this.cursor.offset],
                content: [{type: "mention", attrs: {kind, id: id || label.trim().toLowerCase(), label: label.trim()}}],
            },
        ]);
        this.setSelection({blockIndex: this.cursor.blockIndex, offset: this.cursor.offset + 1});
        this.focus();
    }

    // ── Table Structure Commands ──────────────────────────────────────────

    insertTable(rows = 3, cols = 3): void {
        const model = this.unit.readModel();
        const insertAt = Math.min(model.children?.length ?? 0, this.cursor.blockIndex + 1);
        const tableNode: NodeJSON = {
            type: "table",
            attrs: {header: true},
            children: Array.from({length: rows}, (_, r) => ({
                type: "row",
                children: Array.from({length: cols}, (_, c) => makeEmptyCell(r === 0 ? `열 ${c + 1}` : "")),
            })),
        };
        this.unit.edit([{op: "insert", at: [insertAt], content: [tableNode]}]);
        this.setNestedCaret([insertAt, 0, 0, 0, 0], 3);
        this.focus();
    }

    insertTableRowAfter(): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl) return;
        const newRow: NodeJSON = {
            type: "row",
            children: Array.from({length: tbl.cols}, () => makeEmptyCell("")),
        };
        this.unit.edit([{op: "insert", at: [tbl.tableIndex, tbl.rowIndex + 1], content: [newRow]}]);
        this.setNestedCaret([tbl.tableIndex, tbl.rowIndex + 1, tbl.colIndex, 0, 0], 0);
        this.focus();
    }

    deleteTableRow(): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl) return;
        if (tbl.rows <= 1) {
            this.deleteActiveTable();
            return;
        }
        this.unit.edit([{op: "delete", at: [tbl.tableIndex, tbl.rowIndex], count: 1}]);
        const nextRow = Math.max(0, tbl.rowIndex - 1);
        this.setNestedCaret([tbl.tableIndex, nextRow, tbl.colIndex, 0, 0], 0);
        this.focus();
    }

    insertTableColumnAfter(): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl) return;
        const edits: EditOp[] = [];
        for (let r = 0; r < tbl.rows; r++) {
            edits.push({
                op: "insert",
                at: [tbl.tableIndex, r, tbl.colIndex + 1],
                content: [makeEmptyCell(r === 0 ? `열 ${tbl.cols + 1}` : "")],
            });
        }
        this.unit.edit(edits);
        this.setNestedCaret([tbl.tableIndex, tbl.rowIndex, tbl.colIndex + 1, 0, 0], 0);
        this.focus();
    }

    deleteTableColumn(): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl) return;
        if (tbl.cols <= 1) {
            this.deleteActiveTable();
            return;
        }
        const edits: EditOp[] = [];
        for (let r = 0; r < tbl.rows; r++) {
            edits.push({op: "delete", at: [tbl.tableIndex, r, tbl.colIndex], count: 1});
        }
        this.unit.edit(edits);
        const nextCol = Math.max(0, tbl.colIndex - 1);
        this.setNestedCaret([tbl.tableIndex, tbl.rowIndex, nextCol, 0, 0], 0);
        this.focus();
    }

    setTableCellBackground(color: string): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl) return;
        this.unit.edit([{op: "update", at: [tbl.tableIndex, tbl.rowIndex, tbl.colIndex], attrs: {backgroundColor: color}}]);
        this.render();
        this.focus();
    }

    mergeTableCellRight(): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl || !tbl.canMergeRight) return;
        const tableNode = model.children?.[tbl.tableIndex];
        const rightCell = tableNode?.children?.[tbl.rowIndex]?.children?.[tbl.colIndex + tbl.colspan];
        const rightColspan = Math.max(1, Number(rightCell?.attrs?.colspan ?? 1) || 1);
        this.unit.edit([
            {
                op: "update",
                at: [tbl.tableIndex, tbl.rowIndex, tbl.colIndex],
                attrs: {colspan: tbl.colspan + rightColspan, rowspan: tbl.rowspan},
            },
        ]);
        this.render();
        this.focus();
    }

    mergeTableCellDown(): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl || !tbl.canMergeDown) return;
        const tableNode = model.children?.[tbl.tableIndex];
        const belowCell = tableNode?.children?.[tbl.rowIndex + tbl.rowspan]?.children?.[tbl.colIndex];
        const belowRowspan = Math.max(1, Number(belowCell?.attrs?.rowspan ?? 1) || 1);
        this.unit.edit([
            {
                op: "update",
                at: [tbl.tableIndex, tbl.rowIndex, tbl.colIndex],
                attrs: {colspan: tbl.colspan, rowspan: tbl.rowspan + belowRowspan},
            },
        ]);
        this.render();
        this.focus();
    }

    splitTableCell(): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl || !tbl.canSplit) return;
        this.unit.edit([
            {
                op: "update",
                at: [tbl.tableIndex, tbl.rowIndex, tbl.colIndex],
                attrs: {colspan: 1, rowspan: 1},
            },
        ]);
        this.render();
        this.focus();
    }

    setTableColumnWidths(tableIndex: number, widths: number[]): void {
        const clean = widths.map(w => Math.max(64, Math.min(540, Math.round(w)))).join(",");
        this.unit.edit([{op: "update", at: [tableIndex], attrs: {colWidths: clean}}]);
        this.render();
    }

    appendTableRow(tableIndex: number): void {
        const model = this.unit.readModel();
        const tableNode = model.children?.[tableIndex];
        if (tableNode?.type !== "table") return;
        const rows = tableNode.children?.length ?? 0;
        const cols = Math.max(1, tableNode.children?.[0]?.children?.length ?? 1);
        const newRow: NodeJSON = {
            type: "row",
            children: Array.from({length: cols}, () => makeEmptyCell("")),
        };
        this.unit.edit([{op: "insert", at: [tableIndex, rows], content: [newRow]}]);
        this.setNestedCaret([tableIndex, rows, 0, 0, 0], 0);
        this.focus();
    }

    appendTableColumn(tableIndex: number): void {
        const model = this.unit.readModel();
        const tableNode = model.children?.[tableIndex];
        if (tableNode?.type !== "table") return;
        const rows = tableNode.children?.length ?? 0;
        const cols = tableNode.children?.[0]?.children?.length ?? 0;
        if (rows === 0) return;
        const edits: EditOp[] = [];
        for (let r = 0; r < rows; r++) {
            edits.push({
                op: "insert",
                at: [tableIndex, r, cols],
                content: [makeEmptyCell(r === 0 ? `열 ${cols + 1}` : "")],
            });
        }
        this.unit.edit(edits);
        this.setNestedCaret([tableIndex, 0, cols, 0, 0], 0);
        this.focus();
    }

    deleteActiveTable(): void {
        const model = this.unit.readModel();
        const tbl = this.getTableContext(model);
        if (!tbl) return;
        this.unit.edit([{op: "delete", at: [tbl.tableIndex], count: 1}]);
        this.setSelection({blockIndex: Math.max(0, tbl.tableIndex - 1), offset: 0});
        this.focus();
    }

    // ── Find & Replace Engine ─────────────────────────────────────────────

    setFindQuery(query: string): {count: number; activeIndex: number} {
        this.findQuery = query;
        const model = this.unit.readModel();
        this.findMatches = findTextMatches(model, query);
        this.activeFindIndex = this.findMatches.length > 0 ? 0 : -1;
        this.render();
        this.scrollActiveFindIntoView();
        return {count: this.findMatches.length, activeIndex: this.activeFindIndex};
    }

    stepFindMatch(delta: -1 | 1): {count: number; activeIndex: number} {
        if (this.findMatches.length === 0) return {count: 0, activeIndex: -1};
        this.activeFindIndex = (this.activeFindIndex + delta + this.findMatches.length) % this.findMatches.length;
        this.render();
        this.scrollActiveFindIntoView();
        return {count: this.findMatches.length, activeIndex: this.activeFindIndex};
    }

    replaceCurrentMatch(replacement: string): number {
        if (this.activeFindIndex < 0 || !this.findMatches[this.activeFindIndex]) return 0;
        const m = this.findMatches[this.activeFindIndex];
        const edits: EditOp[] = [
            {op: "delete", at: [m.blockIndex, m.start], count: m.end - m.start},
            ...(replacement ? [{op: "insert" as const, at: [m.blockIndex, m.start], content: replacement}] : []),
        ];
        this.unit.edit(edits);
        this.setFindQuery(this.findQuery);
        return 1;
    }

    replaceAllMatches(replacement: string): number {
        const model = this.unit.readModel();
        const matches = findTextMatches(model, this.findQuery);
        if (matches.length === 0) return 0;
        // Apply from end to start so earlier offsets remain valid
        const edits: EditOp[] = [];
        for (let i = matches.length - 1; i >= 0; i--) {
            const m = matches[i];
            edits.push({op: "delete", at: [m.blockIndex, m.start], count: m.end - m.start});
            if (replacement) {
                edits.push({op: "insert", at: [m.blockIndex, m.start], content: replacement});
            }
        }
        this.unit.edit(edits);
        this.setFindQuery(this.findQuery);
        return matches.length;
    }

    private scrollActiveFindIntoView(): void {
        const active = this.surface.querySelector<HTMLElement>(".doc-find-active");
        active?.scrollIntoView({behavior: "smooth", block: "center"});
    }

    undo(): void {
        const restoredAnchor = this.unit.undo();
        if (restoredAnchor) {
            this.anchorKey = restoredAnchor;
            this.focusKey = restoredAnchor;
        }
        this.resolveAnchorsToCursor();
        this.render();
        this.focus();
    }

    redo(): void {
        const restoredAnchor = this.unit.redo();
        if (restoredAnchor) {
            this.anchorKey = restoredAnchor;
            this.focusKey = restoredAnchor;
        }
        this.resolveAnchorsToCursor();
        this.render();
        this.focus();
    }

    getStats(): DocEditorStats {
        const model = this.unit.readModel();
        const pageCount = this.layoutMode === "paged"
            ? paginateBlocks(model, this.pageConfig, this.measuredHeights).length
            : 1;
        return this.computeStats(model, pageCount);
    }

    private computeStats(model: NodeJSON, pages: number): DocEditorStats {
        const children = model.children ?? [];
        let chars = 0;
        let words = 0;
        for (const child of children) {
            const t = extractNodeText(child);
            chars += t.length;
            const trimmed = t.trim();
            if (trimmed) words += trimmed.split(/\s+/).length;
        }
        const activeNode = nodeAtPath(model, this.activeNodePath);
        return {
            blocks: children.length,
            words,
            chars,
            pages,
            layoutMode: this.layoutMode,
            editMode: this.editMode,
            suggestionCount: countSuggestionsInNode(model),
            formatPainterActive: this.formatPainterMarks !== null,
            activeBlockType: activeNode?.type ?? "paragraph",
            activeMarks: this.typingMarks ?? marksAtNode(activeNode, this.activeOffset),
            activeStyle: styleOfNode(activeNode),
            activeNodePath: [...this.activeNodePath],
            activeTable: this.getTableContext(model),
            outline: extractOutline(model),
            comments: [...this.comments],
            findMatchCount: this.findMatches.length,
            activeFindIndex: this.activeFindIndex,
            cursor: {...this.cursor},
            selectionCollapsed: this.isNestedActive() || isCollapsed(this.currentRange()),
        };
    }

    private emitStats(model: NodeJSON, pages: number): void {
        this.onStateChange?.(this.computeStats(model, pages));
    }

    // ── Inline Text Rendering ─────────────────────────────────────────────

    private renderTextContent(
        el: HTMLElement,
        node: NodeJSON,
        nodePath: number[],
        selStart: number,
        selEnd: number,
        remoteCarets: Array<{offset: number; name: string; color: string; badge?: string}>,
        blockMatches: Array<{start: number; end: number; isActive: boolean}> = [],
    ): void {
        const hasCaret = samePath(this.activeNodePath, nodePath);
        const caretOff = this.activeOffset;
        const isComposingHere = hasCaret && this.isComposing && this.composingText.length > 0;
        const encoded = encodePath(nodePath);

        const fullText = extractNodeText(node);
        const runs: Array<
            | {kind: "text"; text: string; marks: Marks}
            | {kind: "footnote"; content: string}
            | {kind: "mention"; mentionKind: string; label: string}
            | {kind: "binding"; unitId: string; ref: string; cachedValue: string}
        > = [];
        if (node.runs?.length) {
            const pushRuns = (list: NonNullable<NodeJSON["runs"]>, inherited: Marks = {}) => {
                for (const run of list) {
                    if ("text" in run) {
                        runs.push({kind: "text", text: run.text, marks: {...inherited, ...(run.marks ?? {})}});
                    } else if (run.type === "link" && Array.isArray(run.runs)) {
                        const url = typeof run.attrs?.url === "string" ? run.attrs.url : "";
                        pushRuns(run.runs, {...inherited, ...(url ? {link: url} : {})});
                    } else if (run.type === "footnote") {
                        runs.push({
                            kind: "footnote",
                            content: typeof run.attrs?.content === "string" ? run.attrs.content : "",
                        });
                    } else if (run.type === "mention") {
                        runs.push({
                            kind: "mention",
                            mentionKind: typeof run.attrs?.kind === "string" ? run.attrs.kind : "user",
                            label: typeof run.attrs?.label === "string" ? run.attrs.label : "mention",
                        });
                    } else if (run.type === "binding") {
                        runs.push({
                            kind: "binding",
                            unitId: typeof run.attrs?.unitId === "string" ? run.attrs.unitId : "",
                            ref: typeof run.attrs?.ref === "string" ? run.attrs.ref : "A1",
                            cachedValue: typeof run.attrs?.cachedValue === "string" ? run.attrs.cachedValue : "",
                        });
                    }
                }
            };
            pushRuns(node.runs);
        } else if (fullText.length > 0) {
            runs.push({kind: "text", text: fullText, marks: {}});
        }

        const appendCaret = () => {
            const caret = document.createElement("span");
            caret.className = this.isFocused ? "doc-caret doc-caret-active" : "doc-caret";
            caret.dataset.activeCaret = "1";
            el.appendChild(caret);
            if (isComposingHere) {
                const comp = document.createElement("span");
                comp.className = "doc-composing";
                comp.textContent = this.composingText;
                el.appendChild(comp);
            }
        };

        const appendRemoteCaretsAt = (pos: number) => {
            for (const rc of remoteCarets) {
                if (rc.offset !== pos) continue;
                const marker = document.createElement("span");
                marker.className = "doc-remote-caret";
                marker.style.borderColor = rc.color;
                const tagEl = document.createElement("span");
                tagEl.className = "doc-remote-tag";
                tagEl.style.backgroundColor = rc.color;
                tagEl.textContent = rc.badge ? `${rc.badge} ${rc.name}` : rc.name;
                marker.appendChild(tagEl);
                el.appendChild(marker);
            }
        };

        if (runs.length === 0) {
            if (hasCaret) appendCaret();
            appendRemoteCaretsAt(0);
            const placeholder = document.createElement("span");
            placeholder.className = "doc-empty-line";
            placeholder.dataset.nodePath = encoded;
            placeholder.dataset.runStart = "0";
            placeholder.dataset.runEnd = "0";
            placeholder.textContent = "\u200B";
            el.appendChild(placeholder);
            return;
        }

        let offset = 0;
        let caretInserted = false;
        for (const run of runs) {
            if (run.kind === "binding") {
                if (hasCaret && !caretInserted && offset === caretOff) {
                    appendCaret();
                    caretInserted = true;
                }
                const chip = document.createElement("span");
                chip.className = "doc-binding-chip";
                const ref = `${run.unitId}!${run.ref}`;
                chip.dataset.bindingRef = ref;
                chip.title = `네이티브 CRDT 바인딩: ${ref}`;
                chip.textContent = run.cachedValue || ref;
                el.appendChild(chip);
                offset += 1;
                continue;
            }
            if (run.kind === "mention") {
                if (hasCaret && !caretInserted && offset === caretOff) {
                    appendCaret();
                    caretInserted = true;
                }
                const chip = document.createElement("span");
                chip.className = `doc-mention-chip kind-${run.mentionKind}`;
                const prefix = run.mentionKind === "date" ? "📅 " : run.mentionKind === "agent" ? "✦ @" : run.mentionKind === "unit" ? "📄 " : "@";
                chip.textContent = `${prefix}${run.label}`;
                chip.title = `스마트 칩 (${run.mentionKind})`;
                el.appendChild(chip);
                offset += 1;
                continue;
            }
            if (run.kind === "footnote") {
                if (hasCaret && !caretInserted && offset === caretOff) {
                    appendCaret();
                    caretInserted = true;
                }
                const fnIndex = ++this.footnoteCounter;
                this.currentPageFootnotes.push({number: fnIndex, content: run.content});
                const sup = document.createElement("sup");
                sup.className = "doc-footnote-ref";
                sup.title = run.content;
                sup.textContent = `[${fnIndex}]`;
                el.appendChild(sup);
                offset += 1;
                continue;
            }
            const runStart = offset;
            const runEnd = offset + run.text.length;
            const cuts = new Set<number>([runStart, runEnd]);
            const bindingSpans: Array<{start: number; end: number; ref: string; display: string}> = [];
            const wikiSpans: Array<{start: number; end: number; target: string}> = [];
            if (run.text.includes("{{")) {
                const re = /\{\{([a-zA-Z0-9._-]+)!([A-Za-z]{1,3}\d{1,5})(?::([a-zA-Z]+))?(?:\s*=>\s*([^}]*))?\}\}/g;
                for (const m of run.text.matchAll(re)) {
                    const s = runStart + (m.index ?? 0);
                    const ePos = s + m[0].length;
                    const ref = `${m[1]}!${m[2].toUpperCase()}`;
                    const display = m[4]?.trim() || ref;
                    bindingSpans.push({start: s, end: ePos, ref, display});
                    cuts.add(s);
                    cuts.add(ePos);
                }
            }
            if (run.text.includes("[[")) {
                const wre = /\[\[([^[\]\n]+?)\]\]/g;
                for (const m of run.text.matchAll(wre)) {
                    const s = runStart + (m.index ?? 0);
                    const ePos = s + m[0].length;
                    const target = m[1].trim();
                    if (!target) continue;
                    wikiSpans.push({start: s, end: ePos, target});
                    cuts.add(s);
                    cuts.add(ePos);
                }
            }
            if (hasCaret && caretOff >= runStart && caretOff <= runEnd) cuts.add(caretOff);
            if (selStart >= runStart && selStart <= runEnd) cuts.add(selStart);
            if (selEnd >= runStart && selEnd <= runEnd) cuts.add(selEnd);
            for (const rc of remoteCarets) {
                if (rc.offset >= runStart && rc.offset <= runEnd) cuts.add(rc.offset);
            }
            for (const fm of blockMatches) {
                if (fm.start >= runStart && fm.start <= runEnd) cuts.add(fm.start);
                if (fm.end >= runStart && fm.end <= runEnd) cuts.add(fm.end);
            }
            const sorted = [...cuts].sort((a, b) => a - b);

            for (let i = 0; i < sorted.length; i++) {
                const pos = sorted[i];
                if (hasCaret && !caretInserted && pos === caretOff) {
                    appendCaret();
                    caretInserted = true;
                }
                appendRemoteCaretsAt(pos);
                if (i === sorted.length - 1) break;
                const nextPos = sorted[i + 1];
                if (nextPos <= pos) continue;

                const sliceText = run.text.slice(pos - runStart, nextPos - runStart);
                const bindingHit = bindingSpans.find(b => b.start === pos && b.end === nextPos);
                const caretInsideBinding = hasCaret && caretOff > pos && caretOff < nextPos;
                if (bindingHit && !caretInsideBinding) {
                    const chip = document.createElement("span");
                    chip.className = "doc-binding-chip";
                    chip.dataset.nodePath = encoded;
                    chip.dataset.runStart = String(pos);
                    chip.dataset.runEnd = String(nextPos);
                    chip.dataset.bindingRef = bindingHit.ref;
                    chip.title = `실시간 시트 바인딩: ${bindingHit.ref}`;
                    chip.textContent = bindingHit.display;
                    if (selStart >= 0 && pos >= selStart && nextPos <= selEnd) {
                        chip.classList.add("doc-selected");
                    }
                    el.appendChild(chip);
                    continue;
                }
                const wikiHit = wikiSpans.find(w => w.start === pos && w.end === nextPos);
                if (wikiHit && !caretInsideBinding) {
                    const wchip = document.createElement("span");
                    wchip.className = "doc-wikilink-chip";
                    wchip.dataset.nodePath = encoded;
                    wchip.dataset.runStart = String(pos);
                    wchip.dataset.runEnd = String(nextPos);
                    wchip.dataset.wikilinkTarget = wikiHit.target;
                    wchip.title = `위키 페이지 열기: ${wikiHit.target}`;
                    wchip.textContent = wikiHit.target;
                    if (selStart >= 0 && pos >= selStart && nextPos <= selEnd) {
                        wchip.classList.add("doc-selected");
                    }
                    el.appendChild(wchip);
                    continue;
                }
                const linkUrl = typeof run.marks.link === "string" && run.marks.link ? run.marks.link : null;
                const span = document.createElement(linkUrl ? "a" : "span");
                if (linkUrl && span instanceof HTMLAnchorElement) {
                    span.href = linkUrl;
                    span.target = "_blank";
                    span.rel = "noreferrer";
                    span.className = "doc-link";
                    span.title = `${linkUrl} (⌘+클릭으로 열기)`;
                }
                span.dataset.nodePath = encoded;
                span.dataset.runStart = String(pos);
                span.dataset.runEnd = String(nextPos);
                if (run.marks.bold) span.classList.add("mark-bold");
                if (run.marks.italic) span.classList.add("mark-italic");
                if (run.marks.underline) span.classList.add("mark-underline");
                if (run.marks.strike) span.classList.add("mark-strike");
                if (run.marks.code) span.classList.add("mark-code");
                if (run.marks.superscript) span.classList.add("mark-sup");
                if (run.marks.subscript) span.classList.add("mark-sub");
                if (run.marks.suggestion === "insert") {
                    span.classList.add("mark-sug-insert");
                    span.dataset.suggestion = "insert";
                    span.title = "제안된 삽입 (클릭하여 수락/거절)";
                }
                if (run.marks.suggestion === "delete") {
                    span.classList.add("mark-sug-delete");
                    span.dataset.suggestion = "delete";
                    span.title = "제안된 삭제 (클릭하여 수락/거절)";
                }
                if (typeof run.marks.color === "string" && run.marks.color) {
                    span.style.color = run.marks.color;
                }
                if (typeof run.marks.highlight === "string" && run.marks.highlight) {
                    span.style.backgroundColor = run.marks.highlight;
                    span.style.borderRadius = "3px";
                    span.style.padding = "0 2px";
                }
                if (typeof run.marks.commentId === "string" && run.marks.commentId) {
                    span.dataset.commentId = run.marks.commentId;
                    span.style.backgroundColor = "rgba(251, 191, 36, 0.22)";
                    span.style.borderBottom = "2px solid #d97706";
                    span.style.borderRadius = "2px";
                    span.title = `인라인 코멘트 스레드 (${run.marks.commentId})`;
                }
                if (typeof run.marks.fontFamily === "string" && run.marks.fontFamily) {
                    span.style.fontFamily = run.marks.fontFamily;
                }
                if (typeof run.marks.fontSize === "number" && run.marks.fontSize !== 15) {
                    span.style.fontSize = `${run.marks.fontSize}px`;
                }
                const matchHit = blockMatches.find(m => pos >= m.start && nextPos <= m.end);
                if (matchHit) {
                    span.classList.add(matchHit.isActive ? "doc-find-active" : "doc-find-match");
                }
                if (selStart >= 0 && pos >= selStart && nextPos <= selEnd) {
                    span.classList.add("doc-selected");
                }
                span.textContent = sliceText;
                el.appendChild(span);
            }
            offset = runEnd;
        }
        if (hasCaret && !caretInserted) appendCaret();
    }

    private renderBlock(
        node: NodeJSON,
        blockIndex: number,
        selRange: {start: TextCursor; end: TextCursor} | null,
        remoteCarets: Map<number, Array<{offset: number; name: string; color: string; badge?: string}>>,
    ): HTMLElement {
        // 1. Grouped List (with multi-level Tab / Shift+Tab nesting)
        if (node.type === "list") {
            const firstItem = node.children?.[0];
            const isNumbered = firstItem?.attrs?.listType === "numbered";
            const listEl = document.createElement(isNumbered ? "ol" : "ul");
            listEl.className = "doc-blk doc-list";
            listEl.dataset.blockIndex = String(blockIndex);
            const bulletStyles = ["disc", "circle", "square"];
            const numStyles = ["decimal", "lower-alpha", "lower-roman"];
            (node.children ?? []).forEach((item, idx) => {
                const li = document.createElement("li");
                const path = [blockIndex, idx];
                const level = Math.max(0, Math.min(6, Number(item.attrs?.level ?? 0) || 0));
                li.className = "doc-list-item";
                li.dataset.nodePath = encodePath(path);
                li.dataset.listLevel = String(level);
                if (level > 0) li.style.marginLeft = `${level * 24}px`;
                li.style.listStyleType = isNumbered ? numStyles[level % 3] : bulletStyles[level % 3];
                this.renderTextContent(li, item, path, -1, -1, []);
                listEl.appendChild(li);
            });
            return listEl;
        }

        // 2. Callout Card with editable inner paragraphs
        if (node.type === "callout") {
            const tone = typeof node.attrs?.tone === "string" ? node.attrs.tone : "info";
            const box = document.createElement("div");
            box.className = `doc-blk doc-callout doc-callout-${tone}`;
            box.dataset.blockIndex = String(blockIndex);
            (node.children ?? []).forEach((child, cIdx) => {
                const p = document.createElement("p");
                const path = [blockIndex, cIdx];
                p.className = "doc-callout-p";
                p.dataset.nodePath = encodePath(path);
                this.renderTextContent(p, child, path, -1, -1, []);
                box.appendChild(p);
            });
            return box;
        }

        // 3. Native Table Grid (with colspan/rowspan merge + column width drag resize)
        if (node.type === "table") {
            const wrap = document.createElement("div");
            wrap.className = "doc-blk doc-table-wrap";
            wrap.dataset.blockIndex = String(blockIndex);
            const table = document.createElement("table");
            table.className = "doc-table";
            const colCount = node.children?.[0]?.children?.length ?? 0;
            const colWidths = parseColWidths(node.attrs?.colWidths, colCount);
            if (colCount > 0) {
                const colgroup = document.createElement("colgroup");
                for (let c = 0; c < colCount; c++) {
                    const col = document.createElement("col");
                    if (colWidths) col.style.width = `${colWidths[c]}px`;
                    colgroup.appendChild(col);
                }
                table.appendChild(colgroup);
                if (colWidths) table.style.tableLayout = "fixed";
            }
            const tbody = document.createElement("tbody");
            (node.children ?? []).forEach((row, rIdx) => {
                const tr = document.createElement("tr");
                (row.children ?? []).forEach((cell, cIdx) => {
                    if (cell.attrs?.spanned) return;
                    const td = document.createElement(rIdx === 0 && node.attrs?.header ? "th" : "td");
                    const cs = Math.max(1, Number(cell.attrs?.colspan ?? 1) || 1);
                    const rs = Math.max(1, Number(cell.attrs?.rowspan ?? 1) || 1);
                    if (cs > 1) td.colSpan = cs;
                    if (rs > 1) td.rowSpan = rs;
                    const cellPara = cell.children?.[0]?.children?.[0];
                    const path = [blockIndex, rIdx, cIdx, 0, 0];
                    td.dataset.nodePath = encodePath(path);
                    if (typeof cell.attrs?.backgroundColor === "string" && cell.attrs.backgroundColor) {
                        td.style.backgroundColor = cell.attrs.backgroundColor;
                    }
                    if (samePath(this.activeNodePath, path)) td.classList.add("doc-cell-active");
                    if (cellPara) {
                        this.renderTextContent(td, cellPara, path, -1, -1, []);
                    }
                    if (rIdx === 0 && cIdx + cs - 1 < colCount - 1) {
                        const resizer = document.createElement("span");
                        resizer.className = "doc-col-resizer no-print";
                        resizer.dataset.colResize = String(cIdx + cs - 1);
                        resizer.dataset.tableIndex = String(blockIndex);
                        resizer.title = "드래그하여 열 너비 조절";
                        td.appendChild(resizer);
                    }
                    tr.appendChild(td);
                });
                tbody.appendChild(tr);
            });
            table.appendChild(tbody);
            const gridRow = document.createElement("div");
            gridRow.className = "doc-table-grid-row";
            gridRow.appendChild(table);

            const addColBtn = document.createElement("button");
            addColBtn.type = "button";
            addColBtn.className = "doc-table-edge-add-col no-print";
            addColBtn.dataset.tableAddCol = String(blockIndex);
            addColBtn.title = "오른쪽에 열 추가";
            addColBtn.textContent = "+";
            gridRow.appendChild(addColBtn);

            wrap.appendChild(gridRow);

            const addRowBtn = document.createElement("button");
            addRowBtn.type = "button";
            addRowBtn.className = "doc-table-edge-add-row no-print";
            addRowBtn.dataset.tableAddRow = String(blockIndex);
            addRowBtn.title = "아래에 행 추가";
            addRowBtn.textContent = "+ 행 추가";
            wrap.appendChild(addRowBtn);
            return wrap;
        }

        // 4. Figure (Image + Drag Resize Handle + Editable Caption)
        if (node.type === "figure") {
            const fig = document.createElement("figure");
            fig.className = `doc-blk doc-figure ${this.selectedFigureIndex === blockIndex ? "selected" : ""}`;
            fig.dataset.blockIndex = String(blockIndex);
            fig.dataset.figureBlock = String(blockIndex);

            const imgBlock = node.children?.[0];
            const imgRun = imgBlock?.runs?.find(r => "type" in r && r.type === "inline-image");
            const src = imgRun && "attrs" in imgRun && typeof imgRun.attrs?.src === "string" ? imgRun.attrs.src : "";
            const alt = imgRun && "attrs" in imgRun && typeof imgRun.attrs?.alt === "string" ? imgRun.attrs.alt : "image";
            const width = imgRun && "attrs" in imgRun && typeof imgRun.attrs?.width === "number" ? imgRun.attrs.width : 440;

            const mediaWrap = document.createElement("div");
            mediaWrap.className = "doc-figure-media";

            const img = document.createElement("img");
            img.src = src;
            img.alt = alt;
            img.className = "doc-figure-img";
            img.style.width = `${width}px`;
            img.style.maxWidth = "100%";
            mediaWrap.appendChild(img);

            const dragHandle = document.createElement("span");
            dragHandle.className = "doc-figure-drag-handle no-print";
            dragHandle.dataset.figureDrag = String(blockIndex);
            dragHandle.title = "드래그하여 이미지 크기 조절";
            mediaWrap.appendChild(dragHandle);

            if (this.selectedFigureIndex === blockIndex) {
                const sizePill = document.createElement("span");
                sizePill.className = "doc-figure-size-pill no-print";
                sizePill.textContent = `${width}px`;
                mediaWrap.appendChild(sizePill);
            }

            fig.appendChild(mediaWrap);

            if (this.selectedFigureIndex === blockIndex) {
                const bar = document.createElement("div");
                bar.className = "doc-figure-bar no-print";
                for (const [label, w] of [["S", 260], ["M", 440], ["L", 620]] as const) {
                    const btn = document.createElement("button");
                    btn.type = "button";
                    btn.className = width === w ? "active" : "";
                    btn.dataset.figureBlock = String(blockIndex);
                    btn.dataset.figureResize = String(w);
                    btn.textContent = label;
                    bar.appendChild(btn);
                }
                const delBtn = document.createElement("button");
                delBtn.type = "button";
                delBtn.dataset.figureDelete = String(blockIndex);
                delBtn.textContent = "삭제";
                bar.appendChild(delBtn);
                fig.appendChild(bar);
            }

            const capNode = node.children?.[1];
            const cap = document.createElement("figcaption");
            const capPath = [blockIndex, 1];
            cap.className = "doc-figure-caption";
            cap.dataset.nodePath = encodePath(capPath);
            if (capNode) {
                this.renderTextContent(cap, capNode, capPath, -1, -1, []);
            }
            fig.appendChild(cap);
            return fig;
        }

        // 5. Divider & Page Break
        if (node.type === "divider") {
            const el = document.createElement("div");
            el.className = "doc-blk doc-blk-divider";
            el.dataset.blockIndex = String(blockIndex);
            el.appendChild(document.createElement("hr"));
            return el;
        }
        if (node.type === "page-break") {
            const el = document.createElement("div");
            el.className = "doc-blk doc-page-break-line no-print";
            el.dataset.blockIndex = String(blockIndex);
            el.innerHTML = "<span>페이지 나누기 (Page Break)</span>";
            return el;
        }

        // 6. Auto Table of Contents (TOC) block
        if (node.type === "toc") {
            const box = document.createElement("nav");
            box.className = "doc-blk doc-toc-block";
            box.dataset.blockIndex = String(blockIndex);
            const heading = document.createElement("div");
            heading.className = "doc-toc-title";
            heading.textContent = typeof node.attrs?.title === "string" ? node.attrs.title : "목차";
            box.appendChild(heading);
            const items = extractOutline(this.unit.readModel());
            if (items.length === 0) {
                const empty = document.createElement("div");
                empty.className = "doc-toc-empty";
                empty.textContent = "문서에 H1~H3 제목을 추가하면 목차가 자동으로 생성됩니다.";
                box.appendChild(empty);
            } else {
                for (const item of items) {
                    const btn = document.createElement("button");
                    btn.type = "button";
                    btn.className = `doc-toc-link level-${item.level}`;
                    btn.dataset.tocTarget = String(item.blockIndex);
                    btn.textContent = item.text;
                    box.appendChild(btn);
                }
            }
            return box;
        }

        // 7. Equation block (visual typographic math display + click to edit LaTeX)
        if (node.type === "equation") {
            const box = document.createElement("div");
            box.className = "doc-blk doc-equation-block";
            box.dataset.blockIndex = String(blockIndex);
            box.dataset.equationBlock = String(blockIndex);
            const latex = typeof node.attrs?.latex === "string" ? node.attrs.latex : "E = mc^2";
            box.title = `LaTeX: ${latex} (클릭하여 수식 편집)`;
            const badge = document.createElement("span");
            badge.className = "doc-equation-badge";
            badge.dataset.equationBlock = String(blockIndex);
            badge.textContent = "fx";
            const rendered = document.createElement("span");
            rendered.className = "doc-equation-rendered";
            rendered.dataset.equationBlock = String(blockIndex);
            rendered.innerHTML = formatLatexDisplay(latex);
            box.appendChild(badge);
            box.appendChild(rendered);
            return box;
        }

        // 8b. Multi-column layout block (`columns` -> `column[]`, v1.4.0)
        if (node.type === "columns") {
            const count = typeof node.attrs?.count === "number" && node.attrs.count === 3 ? 3 : 2;
            const grid = document.createElement("div");
            grid.className = "doc-blk doc-columns-block";
            grid.dataset.blockIndex = String(blockIndex);
            grid.style.display = "grid";
            grid.style.gridTemplateColumns = `repeat(${count}, minmax(0, 1fr))`;
            grid.style.gap = "16px";
            grid.style.margin = "12px 0";
            (node.children ?? []).forEach((colNode, colIdx) => {
                const colEl = document.createElement("div");
                colEl.style.padding = "10px 12px";
                colEl.style.border = "1px solid #e4e4e7";
                colEl.style.borderRadius = "8px";
                colEl.style.background = "#fafafa";
                (colNode.children ?? []).forEach((child, cIdx) => {
                    const p = document.createElement("p");
                    const path = [blockIndex, colIdx, cIdx];
                    p.className = "doc-callout-p";
                    p.dataset.nodePath = encodePath(path);
                    this.renderTextContent(p, child, path, -1, -1, []);
                    colEl.appendChild(p);
                });
                grid.appendChild(colEl);
            });
            return grid;
        }

        // 8c. Live Sheet / Unit Embed block (`embed`, v1.4.0)
        if (node.type === "embed") {
            const kind = typeof node.attrs?.kind === "string" ? node.attrs.kind : "bookmark";
            const unitId = typeof node.attrs?.unitId === "string" ? node.attrs.unitId : "";
            const range = typeof node.attrs?.range === "string" && node.attrs.range ? node.attrs.range : "A1:D5";
            const title = typeof node.attrs?.title === "string" && node.attrs.title ? node.attrs.title : `${unitId}!${range}`;
            const box = document.createElement("div");
            box.className = "doc-blk doc-embed-block";
            box.dataset.blockIndex = String(blockIndex);
            box.style.border = "1px solid #e4e4e7";
            box.style.borderRadius = "8px";
            box.style.overflow = "hidden";
            box.style.margin = "12px 0";
            box.style.background = "#ffffff";

            const header = document.createElement("div");
            header.style.display = "flex";
            header.style.alignItems = "center";
            header.style.justifyContent = "space-between";
            header.style.padding = "7px 12px";
            header.style.background = "#fafafa";
            header.style.borderBottom = "1px solid #e4e4e7";
            header.style.fontSize = "12px";
            header.style.fontWeight = "600";
            header.style.color = "#18181b";
            header.textContent = kind === "sheet" ? `⚡ 라이브 시트 임베드 · ${title}` : `🔗 ${title}`;
            box.appendChild(header);

            if (kind === "sheet" && unitId && this.onReadSheetEmbed) {
                const data = this.onReadSheetEmbed(unitId, range);
                if (data && data.rows.length > 0) {
                    const tbl = document.createElement("table");
                    tbl.style.width = "100%";
                    tbl.style.borderCollapse = "collapse";
                    tbl.style.fontSize = "12.5px";
                    data.rows.forEach((r, rIdx) => {
                        const tr = document.createElement("tr");
                        tr.style.borderBottom = "1px solid #f4f4f5";
                        if (rIdx === 0) tr.style.background = "#fafafa";
                        r.forEach(cellVal => {
                            const td = document.createElement(rIdx === 0 ? "th" : "td");
                            td.style.padding = "6px 10px";
                            td.style.textAlign = "left";
                            td.style.fontWeight = rIdx === 0 ? "600" : "400";
                            td.style.color = "#18181b";
                            td.textContent = cellVal;
                            tr.appendChild(td);
                        });
                        tbl.appendChild(tr);
                    });
                    box.appendChild(tbl);
                } else {
                    const empty = document.createElement("div");
                    empty.style.padding = "10px 12px";
                    empty.style.fontSize = "12px";
                    empty.style.color = "#71717a";
                    empty.textContent = `${unitId}!${range} 범위에 표시할 셀이 없습니다.`;
                    box.appendChild(empty);
                }
            }
            return box;
        }

        // 8. Collapsible Toggle block
        if (node.type === "toggle") {
            const collapsed = node.attrs?.collapsed === true;
            const title = typeof node.attrs?.title === "string" ? node.attrs.title : "토글 섹션";
            const box = document.createElement("div");
            box.className = `doc-blk doc-toggle-block ${collapsed ? "collapsed" : ""}`;
            box.dataset.blockIndex = String(blockIndex);
            const header = document.createElement("button");
            header.type = "button";
            header.className = "doc-toggle-header";
            header.dataset.toggleCollapse = String(blockIndex);
            header.textContent = `${collapsed ? "▸" : "▾"} ${title}`;
            box.appendChild(header);
            if (!collapsed) {
                const body = document.createElement("div");
                body.className = "doc-toggle-body";
                (node.children ?? []).forEach((child, cIdx) => {
                    const p = document.createElement("p");
                    const path = [blockIndex, cIdx];
                    p.className = "doc-callout-p";
                    p.dataset.nodePath = encodePath(path);
                    this.renderTextContent(p, child, path, -1, -1, []);
                    body.appendChild(p);
                });
                box.appendChild(body);
            }
            return box;
        }

        // 8b. Code Block with Language Selector & 1-Click Copy Header
        if (node.type === "code-block") {
            const wrap = document.createElement("div");
            wrap.className = "doc-blk doc-code-wrap";
            wrap.dataset.blockIndex = String(blockIndex);

            const lang = typeof node.attrs?.language === "string" && node.attrs.language ? node.attrs.language : "text";
            const header = document.createElement("div");
            header.className = "doc-code-header no-print";

            const langSelect = document.createElement("select");
            langSelect.className = "doc-code-lang-select";
            langSelect.dataset.codeLangSelect = String(blockIndex);
            langSelect.title = "코드 언어 선택";
            for (const optLang of ["text", "typescript", "javascript", "python", "json", "sql", "bash", "html", "css"]) {
                const opt = document.createElement("option");
                opt.value = optLang;
                opt.textContent = optLang;
                if (optLang === lang) opt.selected = true;
                langSelect.appendChild(opt);
            }
            langSelect.addEventListener("change", () => {
                this.setCodeBlockLanguage(blockIndex, langSelect.value);
            });
            header.appendChild(langSelect);

            const copyBtn = document.createElement("button");
            copyBtn.type = "button";
            copyBtn.className = "doc-code-copy-btn";
            copyBtn.dataset.codeCopyBlock = String(blockIndex);
            copyBtn.textContent = "복사";
            header.appendChild(copyBtn);

            wrap.appendChild(header);

            const pre = document.createElement("pre");
            const nodePath = [blockIndex];
            pre.className = "doc-blk-code-block";
            pre.dataset.nodePath = encodePath(nodePath);

            const fullText = extractNodeText(node);
            const selStart = selRange
                ? blockIndex < selRange.start.blockIndex || blockIndex > selRange.end.blockIndex
                    ? -1
                    : blockIndex === selRange.start.blockIndex
                        ? selRange.start.offset
                        : 0
                : -1;
            const selEnd = selRange
                ? blockIndex < selRange.start.blockIndex || blockIndex > selRange.end.blockIndex
                    ? -1
                    : blockIndex === selRange.end.blockIndex
                        ? selRange.end.offset
                        : fullText.length
                : -1;
            const blockMatches = this.findMatches
                .map((m, idx) => ({m, idx}))
                .filter(({m}) => m.blockIndex === blockIndex)
                .map(({m, idx}) => ({start: m.start, end: m.end, isActive: idx === this.activeFindIndex}));

            this.renderTextContent(
                pre,
                node,
                nodePath,
                selStart,
                selEnd,
                remoteCarets.get(blockIndex) ?? [],
                blockMatches,
            );
            wrap.appendChild(pre);
            return wrap;
        }

        // 9. Standard text / heading / quote / task blocks
        const tag = BLOCK_TAGS[node.type] ?? "div";
        const el = document.createElement(tag);
        const nodePath = [blockIndex];
        el.dataset.blockIndex = String(blockIndex);
        el.dataset.nodePath = encodePath(nodePath);
        el.className = `doc-blk doc-blk-${node.type}`;

        const hasCaret = samePath(this.activeNodePath, nodePath);
        const isComposingHere = hasCaret && this.isComposing && this.composingText.length > 0;
        if (node.type === "paragraph") {
            if (!isComposingHere) el.classList.add("doc-blk-isolated");
            const style = styleOfNode(node);
            el.style.textAlign = style.align;
            el.style.lineHeight = String(1.72 * style.spacing);
            if (style.indent > 0) el.style.paddingLeft = `${style.indent * 24}px`;
        }

        if (node.type === "task") {
            const checked = node.attrs?.checked === true;
            if (checked) el.classList.add("doc-task-checked");
            const cb = document.createElement("button");
            cb.type = "button";
            cb.className = checked ? "doc-checkbox checked" : "doc-checkbox";
            cb.dataset.taskToggle = String(blockIndex);
            cb.textContent = checked ? "✓" : "";
            el.appendChild(cb);
        }

        const fullText = extractNodeText(node);
        const selStart = selRange
            ? blockIndex < selRange.start.blockIndex || blockIndex > selRange.end.blockIndex
                ? -1
                : blockIndex === selRange.start.blockIndex
                    ? selRange.start.offset
                    : 0
            : -1;
        const selEnd = selRange
            ? blockIndex < selRange.start.blockIndex || blockIndex > selRange.end.blockIndex
                ? -1
                : blockIndex === selRange.end.blockIndex
                    ? selRange.end.offset
                    : fullText.length
            : -1;

        const blockMatches = this.findMatches
            .map((m, idx) => ({m, idx}))
            .filter(({m}) => m.blockIndex === blockIndex)
            .map(({m, idx}) => ({start: m.start, end: m.end, isActive: idx === this.activeFindIndex}));

        const textHost = node.type === "task" ? document.createElement("span") : el;
        if (node.type === "task") {
            textHost.className = "doc-task-text";
            textHost.dataset.nodePath = encodePath(nodePath);
            el.appendChild(textHost);
        }

        this.renderTextContent(
            textHost,
            node,
            nodePath,
            selStart,
            selEnd,
            remoteCarets.get(blockIndex) ?? [],
            blockMatches,
        );
        return el;
    }

    private positionHiddenInput(): void {
        const caret = this.surface.querySelector<HTMLElement>("[data-active-caret='1']");
        if (!caret) return;
        const containerRect = this.container.getBoundingClientRect();
        const caretRect = caret.getBoundingClientRect();
        this.input.style.top = `${Math.max(0, caretRect.top - containerRect.top)}px`;
        this.input.style.left = `${Math.max(0, caretRect.left - containerRect.left)}px`;
    }

    render(): void {
        if (this.disposed) return;
        const model = this.unit.readModel();
        if (this.findQuery) {
            this.findMatches = findTextMatches(model, this.findQuery);
            if (this.activeFindIndex >= this.findMatches.length) {
                this.activeFindIndex = this.findMatches.length > 0 ? 0 : -1;
            }
        }
        if (!this.isNestedActive()) {
            this.cursor = clampCursor(model, this.cursor);
            this.focusCursor = clampCursor(model, this.focusCursor);
            this.activeNodePath = [this.focusCursor.blockIndex];
            this.activeOffset = this.focusCursor.offset;
        }

        const selRange = this.isNestedActive() || isCollapsed(this.currentRange())
            ? null
            : orderedRange(this.currentRange());

        const remoteCarets = new Map<number, Array<{offset: number; name: string; color: string; badge?: string}>>();
        for (const peer of this.unit.presence()) {
            if (peer.actor === this.unit.actor || !peer.anchor) continue;
            const path = this.unit.client.locateAnchor(peer.anchor);
            if (!path) continue;
            const c = pathToCursor(path, model);
            const list = remoteCarets.get(c.blockIndex) ?? [];
            const badge = peer.character === "fox" ? "🦊" : peer.character === "robot" ? "🤖" : peer.character === "owl" ? "🦉" : peer.character === "cat" ? "🐱" : undefined;
            list.push({offset: c.offset, name: peer.name, color: peer.color, badge});
            remoteCarets.set(c.blockIndex, list);
        }

        const children = model.children ?? [];
        this.surface.innerHTML = "";
        this.surface.dataset.layoutMode = this.layoutMode;
        this.surface.dataset.editMode = this.editMode;

        this.footnoteCounter = 0;
        let pageCount = 1;
        if (this.layoutMode === "paged") {
            const pages = paginateBlocks(model, this.pageConfig, this.measuredHeights);
            pageCount = pages.length;
            for (const bucket of pages) {
                this.currentPageFootnotes = [];
                const sheet = document.createElement("section");
                sheet.className = "doc-a4-page";
                sheet.style.maxWidth = `${this.pageConfig.widthPx}px`;
                sheet.style.width = "100%";
                sheet.style.minHeight = `${this.pageConfig.heightPx}px`;
                sheet.style.padding = `${this.pageConfig.marginTopPx}px clamp(28px, 6vw, ${this.pageConfig.marginRightPx}px) ${this.pageConfig.marginBottomPx}px clamp(28px, 6vw, ${this.pageConfig.marginLeftPx}px)`;

                const header = document.createElement("header");
                header.className = "doc-a4-header";
                header.textContent = this.pageConfig.headerText ?? "";
                sheet.appendChild(header);

                const body = document.createElement("div");
                const cols = this.pageConfig.columns ?? 1;
                body.className = cols > 1 ? `doc-a4-body doc-multicol doc-multicol-${cols}` : "doc-a4-body";
                for (const idx of bucket.blockIndexes) {
                    const node = children[idx];
                    if (node) body.appendChild(this.renderBlock(node, idx, selRange, remoteCarets));
                }
                sheet.appendChild(body);

                if (this.currentPageFootnotes.length > 0) {
                    const fnSection = document.createElement("aside");
                    fnSection.className = "doc-page-footnotes";
                    for (const fn of this.currentPageFootnotes) {
                        const row = document.createElement("div");
                        row.className = "doc-footnote-row";
                        row.textContent = `[${fn.number}] ${fn.content}`;
                        fnSection.appendChild(row);
                    }
                    sheet.appendChild(fnSection);
                }

                const footer = document.createElement("footer");
                footer.className = "doc-a4-footer";
                footer.innerHTML = `<span>${this.pageConfig.footerText ?? ""}</span><span>Page ${bucket.pageNumber} / ${pages.length}</span>`;
                sheet.appendChild(footer);

                this.surface.appendChild(sheet);
            }
        } else {
            this.currentPageFootnotes = [];
            const flow = document.createElement("div");
            const cols = this.pageConfig.columns ?? 1;
            flow.className = cols > 1 ? `doc-continuous-flow doc-multicol doc-multicol-${cols}` : "doc-continuous-flow";
            for (let i = 0; i < children.length; i++) {
                flow.appendChild(this.renderBlock(children[i], i, selRange, remoteCarets));
            }
            if (this.currentPageFootnotes.length > 0) {
                const fnSection = document.createElement("aside");
                fnSection.className = "doc-page-footnotes";
                for (const fn of this.currentPageFootnotes) {
                    const row = document.createElement("div");
                    row.className = "doc-footnote-row";
                    row.textContent = `[${fn.number}] ${fn.content}`;
                    fnSection.appendChild(row);
                }
                flow.appendChild(fnSection);
            }
            this.surface.appendChild(flow);
        }

        const nextHeights = new Map<number, number>();
        this.surface.querySelectorAll<HTMLElement>("[data-block-index]").forEach(nodeEl => {
            if (nodeEl.dataset.runStart !== undefined) return;
            const idx = Number(nodeEl.dataset.blockIndex);
            const h = nodeEl.offsetHeight;
            if (h > 0) nextHeights.set(idx, h + 10);
        });
        if (nextHeights.size > 0) this.measuredHeights = nextHeights;

        this.positionHiddenInput();
        this.emitStats(model, pageCount);
    }

    destroy(): void {
        if (this.disposed) return;
        this.disposed = true;
        this.unsubClient?.();
        this.surface.removeEventListener("pointerdown", this.handlePointerDown);
        window.removeEventListener("pointermove", this.handlePointerMove);
        window.removeEventListener("pointerup", this.handlePointerUp);
        this.input.removeEventListener("focus", this.handleFocus);
        this.input.removeEventListener("blur", this.handleBlur);
        this.input.removeEventListener("keydown", this.handleKeyDown);
        this.input.removeEventListener("compositionstart", this.handleCompositionStart);
        this.input.removeEventListener("compositionupdate", this.handleCompositionUpdate);
        this.input.removeEventListener("compositionend", this.handleCompositionEnd);
        this.input.removeEventListener("input", this.handleInput);
        this.input.removeEventListener("copy", this.handleCopy);
        this.input.removeEventListener("cut", this.handleCut);
        this.input.removeEventListener("paste", this.handlePaste);
        this.container.innerHTML = "";
    }
}
