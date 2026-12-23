import type {EditOp, Marks, NodeJSON, Run} from "@barocss/doc-sync";
import {extractNodeText} from "./diff.js";

function getNodeAtPath(model: NodeJSON, path: number[]): NodeJSON | null {
    let cur: NodeJSON | undefined = model;
    for (const idx of path) {
        cur = cur?.children?.[idx];
        if (!cur) return null;
    }
    return cur ?? null;
}

/**
 * Builds CRDT edits to reorder a top-level block from `fromIndex` to `toIndex`.
 * `toIndex` is the final destination index in the document's children array.
 */
export function buildMoveBlockEdits(model: NodeJSON, fromIndex: number, toIndex: number): EditOp[] {
    const children = model.children ?? [];
    if (fromIndex < 0 || fromIndex >= children.length) return [];
    const clampedTo = Math.max(0, Math.min(children.length - 1, toIndex));
    if (clampedTo === fromIndex) return [];
    const moving = structuredClone(children[fromIndex]);
    return [
        {op: "delete", at: [fromIndex], count: 1},
        {op: "insert", at: [clampedTo], content: [moving]},
    ];
}

/**
 * Builds CRDT edits to deep-duplicate a top-level block right below itself.
 */
export function buildDuplicateBlockEdits(model: NodeJSON, blockIndex: number): EditOp[] {
    const children = model.children ?? [];
    if (blockIndex < 0 || blockIndex >= children.length) return [];
    const copy = structuredClone(children[blockIndex]);
    return [{op: "insert", at: [blockIndex + 1], content: [copy]}];
}

/**
 * Builds CRDT edits to safely delete a top-level block (keeping at least one empty paragraph
 * via doc-sync's vacant-head fillHead batch semantics).
 */
export function buildDeleteBlockEdits(model: NodeJSON, blockIndex: number): EditOp[] {
    const children = model.children ?? [];
    if (blockIndex < 0 || blockIndex >= children.length) return [];
    if (children.length === 1) {
        return [
            {op: "delete", at: [0], count: 1},
            {op: "insert", at: [0], content: [{type: "paragraph", runs: []}]},
        ];
    }
    return [{op: "delete", at: [blockIndex], count: 1}];
}

const SIMPLE_TEXT_BLOCK_TYPES = new Set([
    "paragraph",
    "heading1",
    "heading2",
    "heading3",
    "quote",
    "code-block",
    "task",
]);

function collectPreservedRuns(node: NodeJSON, allowInlineChildren: boolean): Run[] {
    const out: Run[] = [];
    const visitRuns = (runs: NonNullable<NodeJSON["runs"]>, inheritedMarks: Marks = {}) => {
        for (const run of runs) {
            if ("text" in run) {
                const nextMarks: Marks = {...inheritedMarks, ...(run.marks ?? {})};
                if (!allowInlineChildren) {
                    delete nextMarks.link;
                }
                if (run.text) {
                    out.push({text: run.text, marks: nextMarks});
                }
            } else if (run.type === "link" && Array.isArray(run.runs)) {
                const url = typeof run.attrs?.url === "string" ? run.attrs.url : "";
                if (allowInlineChildren && url) {
                    visitRuns(run.runs, {...inheritedMarks, link: url});
                } else {
                    visitRuns(run.runs, inheritedMarks);
                }
            } else if (allowInlineChildren) {
                out.push(structuredClone(run));
            }
        }
    };

    const visitNode = (cur: NodeJSON) => {
        if (Array.isArray(cur.runs) && cur.runs.length > 0) {
            if (out.length > 0) out.push({text: " ", marks: {}});
            visitRuns(cur.runs);
            return;
        }
        if (Array.isArray(cur.children)) {
            for (const child of cur.children) {
                visitNode(child);
            }
        }
    };

    visitNode(node);
    if (out.length === 0) {
        const plain = extractNodeText(node);
        if (plain) out.push({text: plain, marks: {}});
    }
    return out;
}

function hasNonPlainInlineRuns(node: NodeJSON): boolean {
    if (!Array.isArray(node.runs)) return false;
    return node.runs.some(r => !("text" in r) || Boolean(r.marks?.link));
}

/**
 * Builds CRDT edits to convert a top-level block at `blockIndex` into `targetType`.
 * Preserves inline formatting marks (`bold`, `italic`, `link`, `binding`, etc.) across
 * `callout`/`toggle` wrapping and unwrapping, using `delete` -> `insert` at `blockIndex`
 * to match `@barocss/doc-sync` batch `vacant` head semantics.
 */
export function buildConvertBlockTypeEdits(model: NodeJSON, blockIndex: number, targetType: string): EditOp[] {
    const node = model.children?.[blockIndex];
    if (!node || node.type === targetType) return [];

    if (
        SIMPLE_TEXT_BLOCK_TYPES.has(node.type) &&
        SIMPLE_TEXT_BLOCK_TYPES.has(targetType) &&
        (targetType === "paragraph" || !hasNonPlainInlineRuns(node))
    ) {
        const attrs: Record<string, unknown> = {type: targetType};
        if (targetType === "code-block") attrs.language = "typescript";
        return [{op: "update", at: [blockIndex], attrs}];
    }

    const plainText = extractNodeText(node);
    if (targetType === "callout") {
        const runs = collectPreservedRuns(node, true);
        const callout: NodeJSON = {
            type: "callout",
            attrs: {tone: "info", icon: "sparkle"},
            children: [{type: "paragraph", runs}],
        };
        return [
            {op: "delete", at: [blockIndex], count: 1},
            {op: "insert", at: [blockIndex], content: [callout]},
        ];
    }

    if (targetType === "toggle") {
        const runs = collectPreservedRuns(node, true);
        const toggle: NodeJSON = {
            type: "toggle",
            attrs: {title: plainText.slice(0, 48) || "토글 섹션", collapsed: false},
            children: [{type: "paragraph", runs}],
        };
        return [
            {op: "delete", at: [blockIndex], count: 1},
            {op: "insert", at: [blockIndex], content: [toggle]},
        ];
    }

    if (SIMPLE_TEXT_BLOCK_TYPES.has(targetType)) {
        const runs = collectPreservedRuns(node, targetType === "paragraph");
        const replacement: NodeJSON = {
            type: targetType,
            ...(targetType === "code-block" ? {attrs: {language: "typescript"}} : {}),
            runs,
        };
        return [
            {op: "delete", at: [blockIndex], count: 1},
            {op: "insert", at: [blockIndex], content: [replacement]},
        ];
    }

    return [];
}

export interface SuggestionSpanInfo {
    kind: "insert" | "delete";
    start: number;
    end: number;
    text: string;
}

function flattenNodeRuns(node: NodeJSON | null): Array<{start: number; end: number; text: string; marks: Record<string, unknown>}> {
    if (!node?.runs?.length) return [];
    const out: Array<{start: number; end: number; text: string; marks: Record<string, unknown>}> = [];
    let pos = 0;
    const visit = (runs: NonNullable<NodeJSON["runs"]>, inheritedMarks: Record<string, unknown> = {}) => {
        for (const run of runs) {
            if ("text" in run) {
                const len = run.text.length;
                out.push({
                    start: pos,
                    end: pos + len,
                    text: run.text,
                    marks: {...inheritedMarks, ...(run.marks ?? {})},
                });
                pos += len;
            } else if (run.type === "link" && Array.isArray(run.runs)) {
                const url = typeof run.attrs?.url === "string" ? run.attrs.url : "";
                visit(run.runs, {...inheritedMarks, link: url});
            } else {
                out.push({start: pos, end: pos + 1, text: "", marks: {}});
                pos += 1;
            }
        }
    };
    visit(node.runs);
    return out;
}

/**
 * Finds the full contiguous Track Changes suggestion span covering `offset` in a text node.
 */
export function findContiguousSuggestionSpan(node: NodeJSON | null, offset: number): SuggestionSpanInfo | null {
    const flat = flattenNodeRuns(node);
    if (flat.length === 0) return null;
    const segments = flat.map(s => {
        const sug = s.marks.suggestion;
        const kind: "insert" | "delete" | null = sug === "insert" || sug === "delete" ? sug : null;
        return {...s, kind};
    });

    let hitIdx = segments.findIndex(s => s.kind !== null && offset >= s.start && offset < s.end);
    if (hitIdx === -1) {
        hitIdx = segments.findIndex(s => s.kind !== null && offset >= s.start && offset <= s.end);
    }
    if (hitIdx === -1) return null;

    const kind = segments[hitIdx].kind!;
    let left = hitIdx;
    while (left > 0 && segments[left - 1].kind === kind) left--;
    let right = hitIdx;
    while (right < segments.length - 1 && segments[right + 1].kind === kind) right++;

    return {
        kind,
        start: segments[left].start,
        end: segments[right].end,
        text: segments.slice(left, right + 1).map(s => s.text).join(""),
    };
}

/**
 * Builds CRDT edits to accept or reject a single contiguous Track Changes suggestion hunk.
 */
export function buildResolveSuggestionSpanEdits(
    model: NodeJSON,
    nodePath: number[],
    offset: number,
    decision: "accept" | "reject",
): {edits: EditOp[]; span: SuggestionSpanInfo} | null {
    const node = getNodeAtPath(model, nodePath);
    const span = findContiguousSuggestionSpan(node, offset);
    if (!span || span.end <= span.start) return null;

    const len = span.end - span.start;
    const shouldDelete =
        (decision === "accept" && span.kind === "delete") ||
        (decision === "reject" && span.kind === "insert");

    const edits: EditOp[] = shouldDelete
        ? [{op: "delete", at: [...nodePath, span.start], count: len}]
        : [{op: "update", at: [...nodePath, span.start], length: len, attrs: {suggestion: ""}}];

    return {edits, span};
}

export interface LinkSpanInfo {
    url: string;
    start: number;
    end: number;
    text: string;
}

/**
 * Finds the full contiguous hyperlink span covering `offset` in a text node.
 */
export function findContiguousLinkSpan(node: NodeJSON | null, offset: number): LinkSpanInfo | null {
    const flat = flattenNodeRuns(node);
    if (flat.length === 0) return null;
    const segments = flat.map(s => ({
        ...s,
        url: typeof s.marks.link === "string" ? s.marks.link : "",
    }));

    let hitIdx = segments.findIndex(s => s.url !== "" && offset >= s.start && offset < s.end);
    if (hitIdx === -1) {
        hitIdx = segments.findIndex(s => s.url !== "" && offset >= s.start && offset <= s.end);
    }
    if (hitIdx === -1) return null;

    const url = segments[hitIdx].url;
    let left = hitIdx;
    while (left > 0 && segments[left - 1].url === url) left--;
    let right = hitIdx;
    while (right < segments.length - 1 && segments[right + 1].url === url) right++;

    return {
        url,
        start: segments[left].start,
        end: segments[right].end,
        text: segments.slice(left, right + 1).map(s => s.text).join(""),
    };
}
