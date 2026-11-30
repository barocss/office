import type {NodeJSON} from "@barocss/doc-sync";
import {extractNodeText} from "./diff.js";

export type DocLayoutMode = "continuous" | "paged";

export interface PageConfig {
    /** A4 width at 96dpi = 794px */
    widthPx: number;
    /** A4 height at 96dpi = 1123px */
    heightPx: number;
    marginTopPx: number;
    marginBottomPx: number;
    marginLeftPx: number;
    marginRightPx: number;
    headerText?: string;
    footerText?: string;
    columns?: 1 | 2 | 3;
}

export const A4_PAGE_CONFIG: PageConfig = Object.freeze({
    widthPx: 794,
    heightPx: 1123,
    marginTopPx: 72,
    marginBottomPx: 72,
    marginLeftPx: 76,
    marginRightPx: 76,
    headerText: "DocOffice Document",
    footerText: "AI-First Collaborative Workspace",
    columns: 1,
});

export type PaperSizeKey = "a4" | "letter" | "a5";
export type MarginPresetKey = "normal" | "narrow" | "wide";

export const PAPER_SIZES: Record<PaperSizeKey, {label: string; widthPx: number; heightPx: number}> = {
    a4: {label: "A4 (210 × 297mm)", widthPx: 794, heightPx: 1123},
    letter: {label: "US Letter (8.5 × 11in)", widthPx: 816, heightPx: 1056},
    a5: {label: "A5 (148 × 210mm)", widthPx: 559, heightPx: 794},
};

export const MARGIN_PRESETS: Record<MarginPresetKey, {label: string; top: number; bottom: number; left: number; right: number}> = {
    normal: {label: "보통 (20mm)", top: 72, bottom: 72, left: 76, right: 76},
    narrow: {label: "좁게 (12mm)", top: 48, bottom: 48, left: 48, right: 48},
    wide: {label: "넓게 (30mm)", top: 96, bottom: 96, left: 108, right: 108},
};

export function buildPageConfig(options: {
    size?: PaperSizeKey;
    orientation?: "portrait" | "landscape";
    margin?: MarginPresetKey;
    headerText?: string;
    footerText?: string;
    columns?: 1 | 2 | 3;
}): PageConfig {
    const base = PAPER_SIZES[options.size ?? "a4"];
    const m = MARGIN_PRESETS[options.margin ?? "normal"];
    const landscape = options.orientation === "landscape";
    return {
        widthPx: landscape ? base.heightPx : base.widthPx,
        heightPx: landscape ? base.widthPx : base.heightPx,
        marginTopPx: m.top,
        marginBottomPx: m.bottom,
        marginLeftPx: m.left,
        marginRightPx: m.right,
        headerText: options.headerText ?? A4_PAGE_CONFIG.headerText,
        footerText: options.footerText ?? A4_PAGE_CONFIG.footerText,
        columns: options.columns ?? 1,
    };
}

export interface PageBucket {
    pageNumber: number;
    blockIndexes: number[];
    usedHeightPx: number;
}

function estimateBlockHeight(node: NodeJSON, contentWidthPx: number): number {
    if (node.type === "divider") return 24;
    if (node.type === "page-break") return 0;
    const text = extractNodeText(node);
    const charsPerLine = Math.max(24, Math.floor(contentWidthPx / 9.2));
    const lines = Math.max(1, Math.ceil(Math.max(1, text.length) / charsPerLine));
    if (node.type === "heading1") return lines * 42 + 22;
    if (node.type === "heading2") return lines * 34 + 18;
    if (node.type === "heading3") return lines * 28 + 14;
    if (node.type === "code-block") return lines * 22 + 32;
    if (node.type === "quote" || node.type === "callout") return lines * 26 + 28;
    if (node.type === "table") return (node.children?.length ?? 2) * 38 + 24;
    return lines * 26 + 12;
}

/**
 * Projects a continuous CRDT document model onto A4 page buckets without mutating the model.
 * Accepts optional measured DOM heights from the previous paint pass for accurate Word-like breaks.
 */
export function paginateBlocks(
    model: NodeJSON,
    config: PageConfig = A4_PAGE_CONFIG,
    measuredHeights?: ReadonlyMap<number, number>,
): PageBucket[] {
    const children = model.children ?? [];
    if (children.length === 0) {
        return [{pageNumber: 1, blockIndexes: [], usedHeightPx: 0}];
    }

    const contentWidth = Math.max(200, config.widthPx - config.marginLeftPx - config.marginRightPx);
    const maxBodyHeight = Math.max(120, config.heightPx - config.marginTopPx - config.marginBottomPx);

    const pages: PageBucket[] = [];
    let current: PageBucket = {pageNumber: 1, blockIndexes: [], usedHeightPx: 0};

    for (let i = 0; i < children.length; i++) {
        const node = children[i];
        if (node.type === "page-break") {
            pages.push(current);
            current = {pageNumber: pages.length + 1, blockIndexes: [], usedHeightPx: 0};
            continue;
        }

        const height = measuredHeights?.get(i) ?? estimateBlockHeight(node, contentWidth);
        if (current.blockIndexes.length > 0 && current.usedHeightPx + height > maxBodyHeight) {
            pages.push(current);
            current = {pageNumber: pages.length + 1, blockIndexes: [i], usedHeightPx: height};
        } else {
            current.blockIndexes.push(i);
            current.usedHeightPx += height;
        }
    }

    pages.push(current);
    return pages;
}
