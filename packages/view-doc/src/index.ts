export {computeProposalDiff, diffInlineText, extractBlockSummaries, extractNodeText} from "./diff.js";
export type {BlockDiffHunk, BlockSummary, TextDiffSegment} from "./diff.js";
export {
    documentToHtml,
    documentToMarkdown,
    extractOutline,
    findTextMatches,
    markdownToDocumentNodes,
} from "./export.js";
export type {FindMatch, OutlineItem} from "./export.js";
export {
    A4_PAGE_CONFIG,
    MARGIN_PRESETS,
    PAPER_SIZES,
    buildPageConfig,
    paginateBlocks,
} from "./pagination.js";
export type {
    DocLayoutMode,
    MarginPresetKey,
    PageBucket,
    PageConfig,
    PaperSizeKey,
} from "./pagination.js";
export {
    blockTextLength,
    clampCursor,
    compareCursor,
    cursorToPath,
    extractRangeText,
    isCollapsed,
    moveCursorHorizontal,
    moveCursorVertical,
    orderedRange,
    pathToCursor,
} from "./selection.js";
export type {TextCursor, TextRange} from "./selection.js";
export {documentToDocxBytes, docxBytesToDocumentNodes} from "./docx.js";
export {formatLatexDisplay, htmlToDocumentNodes} from "./rich-paste.js";
export {
    buildConvertBlockTypeEdits,
    buildDeleteBlockEdits,
    buildDuplicateBlockEdits,
    buildMoveBlockEdits,
    buildResolveSuggestionSpanEdits,
    findContiguousLinkSpan,
    findContiguousSuggestionSpan,
} from "./block-ops.js";
export type {LinkSpanInfo, SuggestionSpanInfo} from "./block-ops.js";
export {NativeDocEditor, matchMarkdownInputRule} from "./editor.js";
export type {
    DocComment,
    DocEditMode,
    DocEditorStats,
    MarkdownInputRuleMatch,
    NativeDocEditorOptions,
    ParagraphAlign,
    ParagraphStyleState,
    SlashMenuState,
    TableContextState,
    WikiLinkMenuState,
} from "./editor.js";
