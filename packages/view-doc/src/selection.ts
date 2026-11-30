import type {ModelPath, NodeJSON} from "@barocss/doc-sync";
import {extractNodeText} from "./diff.js";

export interface TextCursor {
    blockIndex: number;
    offset: number;
}

export interface TextRange {
    anchor: TextCursor;
    focus: TextCursor;
}

export function blockTextLength(model: NodeJSON, blockIndex: number): number {
    const child = model.children?.[blockIndex];
    if (!child) return 0;
    return extractNodeText(child).length;
}

export function clampCursor(model: NodeJSON, cursor: TextCursor): TextCursor {
    const count = model.children?.length ?? 0;
    if (count === 0) return {blockIndex: 0, offset: 0};
    const blockIndex = Math.max(0, Math.min(cursor.blockIndex, count - 1));
    const maxOffset = blockTextLength(model, blockIndex);
    const offset = Math.max(0, Math.min(cursor.offset, maxOffset));
    return {blockIndex, offset};
}

export function cursorToPath(cursor: TextCursor): ModelPath {
    return [cursor.blockIndex, cursor.offset];
}

export function pathToCursor(path: ModelPath | null, model: NodeJSON): TextCursor {
    if (!path || path.length === 0) return clampCursor(model, {blockIndex: 0, offset: 0});
    const blockIndex = path[0] ?? 0;
    const offset = path.length >= 2 ? path[path.length - 1] : 0;
    return clampCursor(model, {blockIndex, offset});
}

export function compareCursor(a: TextCursor, b: TextCursor): number {
    if (a.blockIndex !== b.blockIndex) return a.blockIndex - b.blockIndex;
    return a.offset - b.offset;
}

export function isCollapsed(range: TextRange): boolean {
    return compareCursor(range.anchor, range.focus) === 0;
}

export function orderedRange(range: TextRange): {start: TextCursor; end: TextCursor} {
    return compareCursor(range.anchor, range.focus) <= 0
        ? {start: range.anchor, end: range.focus}
        : {start: range.focus, end: range.anchor};
}

export function moveCursorHorizontal(
    model: NodeJSON,
    cursor: TextCursor,
    delta: -1 | 1,
): TextCursor {
    const count = model.children?.length ?? 0;
    if (count === 0) return {blockIndex: 0, offset: 0};
    const cur = clampCursor(model, cursor);

    if (delta < 0) {
        if (cur.offset > 0) return {blockIndex: cur.blockIndex, offset: cur.offset - 1};
        if (cur.blockIndex > 0) {
            const prevBlock = cur.blockIndex - 1;
            return {blockIndex: prevBlock, offset: blockTextLength(model, prevBlock)};
        }
        return cur;
    }

    const len = blockTextLength(model, cur.blockIndex);
    if (cur.offset < len) return {blockIndex: cur.blockIndex, offset: cur.offset + 1};
    if (cur.blockIndex < count - 1) {
        return {blockIndex: cur.blockIndex + 1, offset: 0};
    }
    return cur;
}

export function moveCursorVertical(
    model: NodeJSON,
    cursor: TextCursor,
    delta: -1 | 1,
): TextCursor {
    const count = model.children?.length ?? 0;
    if (count === 0) return {blockIndex: 0, offset: 0};
    const nextBlock = Math.max(0, Math.min(cursor.blockIndex + delta, count - 1));
    return clampCursor(model, {blockIndex: nextBlock, offset: cursor.offset});
}

export function extractRangeText(model: NodeJSON, range: TextRange): string {
    if (isCollapsed(range)) return "";
    const {start, end} = orderedRange(range);
    const children = model.children ?? [];
    if (start.blockIndex === end.blockIndex) {
        const text = children[start.blockIndex] ? extractNodeText(children[start.blockIndex]) : "";
        return text.slice(start.offset, end.offset);
    }
    const lines: string[] = [];
    for (let i = start.blockIndex; i <= end.blockIndex; i++) {
        const text = children[i] ? extractNodeText(children[i]) : "";
        if (i === start.blockIndex) lines.push(text.slice(start.offset));
        else if (i === end.blockIndex) lines.push(text.slice(0, end.offset));
        else lines.push(text);
    }
    return lines.join("\n");
}
