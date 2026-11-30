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

export function extractNodeText(node: NodeJSON): string {
    const parts: string[] = [];
    if (node.runs) {
        for (const run of node.runs) {
            if ("text" in run) parts.push(run.text);
            else if ("runs" in run && Array.isArray(run.runs)) {
                parts.push(extractNodeText(run as NodeJSON));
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

/**
 * Compute block-level diff hunks between before/after document models for inline AI review UI.
 */
export function computeProposalDiff(before: NodeJSON, after: NodeJSON): BlockDiffHunk[] {
    const prev = extractBlockSummaries(before);
    const next = extractBlockSummaries(after);
    const maxLen = Math.max(prev.length, next.length);
    const hunks: BlockDiffHunk[] = [];

    for (let i = 0; i < maxLen; i++) {
        const a = prev[i];
        const b = next[i];
        if (a && !b) {
            hunks.push({
                index: i,
                kind: "removed",
                beforeType: a.type,
                beforeText: a.text,
                afterText: "",
                segments: a.text ? [{kind: "delete", text: a.text}] : [],
            });
        } else if (!a && b) {
            hunks.push({
                index: i,
                kind: "added",
                afterType: b.type,
                beforeText: "",
                afterText: b.text,
                segments: b.text ? [{kind: "insert", text: b.text}] : [],
            });
        } else if (a && b && (a.type !== b.type || a.text !== b.text)) {
            hunks.push({
                index: i,
                kind: "modified",
                beforeType: a.type,
                afterType: b.type,
                beforeText: a.text,
                afterText: b.text,
                segments: diffInlineText(a.text, b.text),
            });
        }
    }
    return hunks;
}
