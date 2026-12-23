import type {NodeJSON} from "@barocss/doc-sync";

export interface BlockSummary {
    index: number;
    type: string;
    text: string;
}

export interface TextDiffSegment {
    kind: "equal" | "delete" | "insert";
    text: string;
}

export interface BlockDiffHunk {
    index: number;
    kind: "modified" | "added" | "removed";
    beforeType?: string;
    afterType?: string;
    beforeText: string;
    afterText: string;
    segments: TextDiffSegment[];
}

function formatInlineRunAtom(run: Record<string, unknown>): string {
    if (run.type === "binding" && run.attrs && typeof run.attrs === "object") {
        const attrs = run.attrs as Record<string, unknown>;
        const cached = typeof attrs.cachedValue === "string" && attrs.cachedValue ? attrs.cachedValue : "";
        const unitId = typeof attrs.unitId === "string" ? attrs.unitId : "";
        const ref = typeof attrs.ref === "string" && attrs.ref ? attrs.ref : "A1";
        return cached || (unitId ? `{{${unitId}!${ref}}}` : `{{${ref}}}`);
    }
    if (run.type === "mention" && run.attrs && typeof run.attrs === "object") {
        const attrs = run.attrs as Record<string, unknown>;
        const label = typeof attrs.label === "string" && attrs.label ? attrs.label : "";
        return label ? `@${label}` : "";
    }
    if (run.type === "footnote" && run.attrs && typeof run.attrs === "object") {
        const attrs = run.attrs as Record<string, unknown>;
        const content = typeof attrs.content === "string" && attrs.content ? attrs.content : "";
        return content ? `[${content}]` : "";
    }
    return "";
}

export function extractNodeText(node: NodeJSON): string {
    if (node.type === "binding" || node.type === "mention" || node.type === "footnote") {
        return formatInlineRunAtom(node as unknown as Record<string, unknown>);
    }
    const parts: string[] = [];
    if (node.runs) {
        for (const run of node.runs) {
            if ("text" in run) parts.push(run.text);
            else if ("runs" in run && Array.isArray(run.runs)) {
                parts.push(extractNodeText(run as NodeJSON));
            } else {
                const atomText = formatInlineRunAtom(run as unknown as Record<string, unknown>);
                if (atomText) parts.push(atomText);
            }
        }
    }
    if (node.children) {
        for (const child of node.children) {
            const childText = extractNodeText(child);
            if (childText) parts.push(childText);
        }
    }
    return parts.join("");
}

export function extractBlockSummaries(model: NodeJSON): BlockSummary[] {
    const children = model.children ?? [];
    return children.map((node, index) => ({
        index,
        type: node.type,
        text: extractNodeText(node),
    }));
}

/**
 * Simple common-prefix / common-suffix diff for crisp inline AI proposal review.
 */
export function diffInlineText(before: string, after: string): TextDiffSegment[] {
    if (before === after) {
        return before ? [{kind: "equal", text: before}] : [];
    }
    let prefix = 0;
    const minLen = Math.min(before.length, after.length);
    while (prefix < minLen && before.charCodeAt(prefix) === after.charCodeAt(prefix)) {
        prefix++;
    }
    let suffix = 0;
    while (
        suffix < minLen - prefix &&
        before.charCodeAt(before.length - 1 - suffix) === after.charCodeAt(after.length - 1 - suffix)
    ) {
        suffix++;
    }
    const segments: TextDiffSegment[] = [];
    if (prefix > 0) segments.push({kind: "equal", text: before.slice(0, prefix)});
    const removed = before.slice(prefix, before.length - suffix);
    const added = after.slice(prefix, after.length - suffix);
    if (removed) segments.push({kind: "delete", text: removed});
    if (added) segments.push({kind: "insert", text: added});
    if (suffix > 0) segments.push({kind: "equal", text: before.slice(before.length - suffix)});
    return segments;
}

function blockKey(b: BlockSummary): string {
    return `${b.type}\u0000${b.text}`;
}

function computeLcsAnchors(prev: BlockSummary[], next: BlockSummary[]): Array<{aIdx: number; bIdx: number}> {
    let prefix = 0;
    const minLen = Math.min(prev.length, next.length);
    while (prefix < minLen && blockKey(prev[prefix]) === blockKey(next[prefix])) {
        prefix++;
    }
    let suffix = 0;
    while (
        suffix < minLen - prefix &&
        blockKey(prev[prev.length - 1 - suffix]) === blockKey(next[next.length - 1 - suffix])
    ) {
        suffix++;
    }

    const anchors: Array<{aIdx: number; bIdx: number}> = [];
    for (let i = 0; i < prefix; i++) {
        anchors.push({aIdx: i, bIdx: i});
    }

    const aMidLen = prev.length - prefix - suffix;
    const bMidLen = next.length - prefix - suffix;

    if (aMidLen > 0 && bMidLen > 0 && aMidLen * bMidLen <= 400_000) {
        const cols = bMidLen + 1;
        const dp = new Int32Array((aMidLen + 1) * cols);
        for (let i = aMidLen - 1; i >= 0; i--) {
            const ak = blockKey(prev[prefix + i]);
            for (let j = bMidLen - 1; j >= 0; j--) {
                if (ak === blockKey(next[prefix + j])) {
                    dp[i * cols + j] = dp[(i + 1) * cols + (j + 1)] + 1;
                } else {
                    const down = dp[(i + 1) * cols + j];
                    const right = dp[i * cols + (j + 1)];
                    dp[i * cols + j] = down >= right ? down : right;
                }
            }
        }
        let i = 0;
        let j = 0;
        while (i < aMidLen && j < bMidLen) {
            if (blockKey(prev[prefix + i]) === blockKey(next[prefix + j])) {
                anchors.push({aIdx: prefix + i, bIdx: prefix + j});
                i++;
                j++;
            } else if (dp[(i + 1) * cols + j] >= dp[i * cols + (j + 1)]) {
                i++;
            } else {
                j++;
            }
        }
    }

    for (let s = suffix - 1; s >= 0; s--) {
        anchors.push({aIdx: prev.length - 1 - s, bIdx: next.length - 1 - s});
    }
    return anchors;
}

/**
 * Compute block-level diff hunks between before/after document models for inline AI review UI.
 * Uses LCS block alignment so inserting/removing blocks at the top or middle does not mark
 * all shifted unchanged blocks as modified.
 */
export function computeProposalDiff(before: NodeJSON, after: NodeJSON): BlockDiffHunk[] {
    const prev = extractBlockSummaries(before);
    const next = extractBlockSummaries(after);
    const anchors = computeLcsAnchors(prev, next);
    const sentinels = [...anchors, {aIdx: prev.length, bIdx: next.length}];
    const hunks: BlockDiffHunk[] = [];

    let aCur = 0;
    let bCur = 0;
    for (const anchor of sentinels) {
        const aLen = anchor.aIdx - aCur;
        const bLen = anchor.bIdx - bCur;
        const paired = Math.min(aLen, bLen);

        for (let k = 0; k < paired; k++) {
            const a = prev[aCur + k];
            const b = next[bCur + k];
            hunks.push({
                index: bCur + k,
                kind: "modified",
                beforeType: a.type,
                afterType: b.type,
                beforeText: a.text,
                afterText: b.text,
                segments: diffInlineText(a.text, b.text),
            });
        }
        for (let k = paired; k < aLen; k++) {
            const a = prev[aCur + k];
            hunks.push({
                index: aCur + k,
                kind: "removed",
                beforeType: a.type,
                beforeText: a.text,
                afterText: "",
                segments: a.text ? [{kind: "delete", text: a.text}] : [],
            });
        }
        for (let k = paired; k < bLen; k++) {
            const b = next[bCur + k];
            hunks.push({
                index: bCur + k,
                kind: "added",
                afterType: b.type,
                beforeText: "",
                afterText: b.text,
                segments: b.text ? [{kind: "insert", text: b.text}] : [],
            });
        }

        aCur = anchor.aIdx + 1;
        bCur = anchor.bIdx + 1;
    }
    return hunks;
}
