import {useCallback, useEffect, useMemo, useRef, useState} from "react";
import {
    Activity,
    AlignCenter,
    AlignLeft,
    AlignRight,
    ArrowDownZA,
    ArrowUpAZ,
    ArrowUpDown,
    BarChart3,
    Bold,
    CalendarRange,
    Check,
    CheckSquare,
    ChevronDown,
    ChevronUp,
    ClipboardPaste,
    Columns3,
    Combine,
    Copy,
    DollarSign,
    Download,
    Eraser,
    FileSpreadsheet,
    Filter,
    Flame,
    Grid2X2,
    Hash,
    Italic,
    Kanban,
    Link2,
    ListChecks,
    MessageSquarePlus,
    PaintBucket,
    Paintbrush,
    Palette,
    PanelLeft,
    PanelTop,
    Percent,
    PieChart,
    Plus,
    Redo2,
    Replace,
    Rows3,
    Scissors,
    Search,
    Sigma,
    SlidersHorizontal,
    Sparkles,
    Strikethrough,
    Table2,
    Trash2,
    TrendingUp,
    Underline,
    Undo2,
    Upload,
    WrapText,
    X,
} from "lucide-react";
import type {SparseCellPatch, StructuralSheetOp} from "@barocss/doc-sync";
import type {EditProposal} from "@barocss/office-ai-harness";
import {
    SafeFormulaEvaluator,
    addDaysIso,
    adjustNumberFormatDecimals,
    colIndexToLabel,
    computePivotSummary,
    diffDaysIso,
    extractBaseDataset,
    extractFormulaReferences,
    formatCellValue,
    parseCellRef,
    parseDelimitedGrid,
    parseSparklineValue,
    parseValidationRule,
    sheetToCsv,
    sheetsToXlsxBytes,
    shiftFormulaReferences,
    validateCellValue,
    xlsxBytesToCellPatches,
} from "@barocss/office-sheet";
import type {CellCoord, NumberFormatPreset, SheetBorderPreset} from "@barocss/office-sheet";
import type {RegionLease} from "@barocss/office-sdk";
import {SheetUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import {useUnitPresence} from "../lib/presence.ts";
import {Button, ToolbarDivider} from "../ui/index.tsx";

interface SheetStageProps {
    unit: SheetUnit;
    look?: "space" | "classic";
    serverConnected?: boolean;
    workspaceId?: string;
    activeLeases?: RegionLease[];
    pendingProposals: EditProposal[];
    version: number;
    workspace?: Workspace;
    onSelectSheet?: (sheetId: string) => void;
    onApproveProposal: (id: string) => void;
    onRejectProposal: (id: string) => void;
    onSheetMutated: () => void;
}

interface SelectionRange {
    anchor: CellCoord;
    focus: CellCoord;
}

const VISIBLE_ROWS = 1000;
const VISIBLE_COLS = 52;
const ROW_HEADER_W = 52;
const COL_HEADER_H = 28;
const DEFAULT_COL_W = 126;
const DEFAULT_ROW_H = 30;

const FILL_SWATCHES = ["", "#f8fafc", "#eff6ff", "#ecfdf5", "#fef3c7", "#fce7f3", "#ede9fe", "#fee2e2"];
const TEXT_SWATCHES = ["", "#0f172a", "#2563eb", "#059669", "#d97706", "#dc2626", "#7c3aed"];

const FORMULA_CATALOG: Array<{name: string; signature: string; descKo: string; descEn: string}> = [
    {name: "SUM", signature: "SUM(number1, [number2], ...)", descKo: "범위의 숫자 합계", descEn: "Sum of numeric values"},
    {name: "AVERAGE", signature: "AVERAGE(number1, [number2], ...)", descKo: "범위의 산술 평균", descEn: "Arithmetic mean of numbers"},
    {name: "COUNT", signature: "COUNT(value1, [value2], ...)", descKo: "숫자 셀 개수", descEn: "Count of numeric cells"},
    {name: "COUNTA", signature: "COUNTA(value1, [value2], ...)", descKo: "비어있지 않은 셀 개수", descEn: "Count of non-empty cells"},
    {name: "COUNTBLANK", signature: "COUNTBLANK(range)", descKo: "빈 셀 개수", descEn: "Count of empty cells"},
    {name: "MIN", signature: "MIN(number1, [number2], ...)", descKo: "범위 내 최솟값", descEn: "Minimum numeric value"},
    {name: "MAX", signature: "MAX(number1, [number2], ...)", descKo: "범위 내 최댓값", descEn: "Maximum numeric value"},
    {name: "MEDIAN", signature: "MEDIAN(number1, [number2], ...)", descKo: "범위의 중앙값", descEn: "Median of numeric values"},
    {name: "STDEV", signature: "STDEV(number1, [number2], ...)", descKo: "표본 표준편차", descEn: "Sample standard deviation"},
    {name: "VAR", signature: "VAR(number1, [number2], ...)", descKo: "표본 분산", descEn: "Sample variance"},
    {name: "IF", signature: "IF(condition, value_if_true, [value_if_false])", descKo: "조건에 따라 값 반환", descEn: "Conditional branch"},
    {name: "IFS", signature: "IFS(cond1, val1, [cond2, val2], ...)", descKo: "다중 조건 순차 분기", descEn: "Evaluate multiple conditions"},
    {name: "SWITCH", signature: "SWITCH(expr, val1, res1, ..., [default])", descKo: "값 일치 분기 반환", descEn: "Match value against cases"},
    {name: "IFERROR", signature: "IFERROR(value, value_if_error)", descKo: "수식 오류 시 대체값 반환", descEn: "Fallback on formula error"},
    {name: "AND", signature: "AND(logical1, [logical2], ...)", descKo: "모두 참일 때 TRUE", descEn: "TRUE if all arguments are true"},
    {name: "OR", signature: "OR(logical1, [logical2], ...)", descKo: "하나라도 참이면 TRUE", descEn: "TRUE if any argument is true"},
    {name: "NOT", signature: "NOT(logical)", descKo: "논리값 반전", descEn: "Negate a boolean value"},
    {name: "SUMIF", signature: "SUMIF(range, criteria, [sum_range])", descKo: "조건을 만족하는 셀 합계", descEn: "Conditional sum"},
    {name: "SUMIFS", signature: "SUMIFS(sum_range, range1, crit1, ...)", descKo: "다중 조건 합계", descEn: "Sum with multiple criteria"},
    {name: "COUNTIF", signature: "COUNTIF(range, criteria)", descKo: "조건을 만족하는 셀 개수", descEn: "Conditional count"},
    {name: "COUNTIFS", signature: "COUNTIFS(range1, crit1, [range2, crit2], ...)", descKo: "다중 조건 셀 개수", descEn: "Count with multiple criteria"},
    {name: "AVERAGEIF", signature: "AVERAGEIF(range, criteria, [avg_range])", descKo: "조건부 평균 계산", descEn: "Conditional average"},
    {name: "AVERAGEIFS", signature: "AVERAGEIFS(avg_range, range1, crit1, ...)", descKo: "다중 조건 평균", descEn: "Average with multiple criteria"},
    {name: "SUMPRODUCT", signature: "SUMPRODUCT(array1, [array2], ...)", descKo: "대응 배열 원소 곱의 합계", descEn: "Sum of element-wise products"},
    {name: "VLOOKUP", signature: "VLOOKUP(lookup_val, table_range, col_idx)", descKo: "첫 열에서 키를 찾아 값 조회", descEn: "Vertical table lookup"},
    {name: "XLOOKUP", signature: "XLOOKUP(key, lookup_range, return_range, [fallback])", descKo: "현대적 범위 조회 (기본값 지원)", descEn: "Flexible lookup with fallback"},
    {name: "INDEX", signature: "INDEX(range, row_num, [col_num])", descKo: "범위의 지정 행·열 값 반환", descEn: "Value at row and column offset"},
    {name: "MATCH", signature: "MATCH(lookup_val, lookup_range)", descKo: "범위 내 일치 위치 (1-based)", descEn: "1-based index of match"},
    {name: "ROUND", signature: "ROUND(number, [digits])", descKo: "지정 자릿수로 반올림", descEn: "Round to specified digits"},
    {name: "ROUNDUP", signature: "ROUNDUP(number, [digits])", descKo: "지정 자릿수로 올림", descEn: "Round up away from zero"},
    {name: "ROUNDDOWN", signature: "ROUNDDOWN(number, [digits])", descKo: "지정 자릿수로 버림", descEn: "Round down toward zero"},
    {name: "FLOOR", signature: "FLOOR(number)", descKo: "내림 정수 반환", descEn: "Round down to integer"},
    {name: "CEIL", signature: "CEIL(number)", descKo: "올림 정수 반환", descEn: "Round up to integer"},
    {name: "CEILING", signature: "CEILING(number)", descKo: "올림 정수 반환 (CEIL 별칭)", descEn: "Round up to integer"},
    {name: "INT", signature: "INT(number)", descKo: "소수점 버림 정수", descEn: "Truncate down to integer"},
    {name: "ABS", signature: "ABS(number)", descKo: "절댓값 반환", descEn: "Absolute value"},
    {name: "SIGN", signature: "SIGN(number)", descKo: "숫자의 부호 (-1, 0, 1)", descEn: "Sign of a number"},
    {name: "SQRT", signature: "SQRT(number)", descKo: "양의 제곱근", descEn: "Square root"},
    {name: "POWER", signature: "POWER(base, exponent)", descKo: "거듭제곱 계산", descEn: "Raise number to power"},
    {name: "MOD", signature: "MOD(dividend, divisor)", descKo: "나눗셈 나머지", descEn: "Remainder after division"},
    {name: "LN", signature: "LN(number)", descKo: "자연로그 (밑 e)", descEn: "Natural logarithm"},
    {name: "LOG", signature: "LOG(number, [base])", descKo: "로그 계산 (기본 밑 10)", descEn: "Logarithm to base"},
    {name: "PMT", signature: "PMT(rate, nper, pv)", descKo: "정기 상환액 (금융)", descEn: "Periodic loan payment"},
    {name: "NPV", signature: "NPV(rate, value1, [value2], ...)", descKo: "순현재가치 (금융)", descEn: "Net present value"},
    {name: "SPARKLINE", signature: 'SPARKLINE(range, ["line"|"bar"])', descKo: "셀 내부 미니 추세선/막대 차트", descEn: "Inline mini line or bar chart"},
    {name: "CONCAT", signature: "CONCAT(text1, [text2], ...)", descKo: "텍스트 연결", descEn: "Concatenate strings"},
    {name: "CONCATENATE", signature: "CONCATENATE(text1, [text2], ...)", descKo: "텍스트 순차 결합", descEn: "Join multiple strings"},
    {name: "TEXTJOIN", signature: "TEXTJOIN(delimiter, ignore_empty, text1, ...)", descKo: "구분자로 텍스트 결합", descEn: "Join strings with delimiter"},
    {name: "SUBSTITUTE", signature: "SUBSTITUTE(text, old_text, new_text)", descKo: "문자열 치환", descEn: "Replace occurrences of text"},
    {name: "LEFT", signature: "LEFT(text, [num_chars])", descKo: "왼쪽부터 N글자 추출", descEn: "Extract characters from start"},
    {name: "RIGHT", signature: "RIGHT(text, [num_chars])", descKo: "오른쪽부터 N글자 추출", descEn: "Extract characters from end"},
    {name: "MID", signature: "MID(text, start_num, num_chars)", descKo: "중간 부분 문자열 추출", descEn: "Extract middle substring"},
    {name: "FIND", signature: "FIND(find_text, within_text, [start_num])", descKo: "문자열 시작 위치 (1-based)", descEn: "Find 1-based substring index"},
    {name: "LEN", signature: "LEN(text)", descKo: "문자열 길이", descEn: "String length"},
    {name: "TRIM", signature: "TRIM(text)", descKo: "앞뒤·중복 공백 제거", descEn: "Remove extra whitespace"},
    {name: "UPPER", signature: "UPPER(text)", descKo: "대문자 변환", descEn: "Convert to uppercase"},
    {name: "LOWER", signature: "LOWER(text)", descKo: "소문자 변환", descEn: "Convert to lowercase"},
    {name: "PROPER", signature: "PROPER(text)", descKo: "단어 첫 글자 대문자 변환", descEn: "Capitalize each word"},
    {name: "REPT", signature: "REPT(text, number_times)", descKo: "텍스트 지정 횟수 반복", descEn: "Repeat text N times"},
    {name: "TODAY", signature: "TODAY()", descKo: "오늘 날짜 (YYYY-MM-DD)", descEn: "Current ISO date"},
    {name: "DATE", signature: "DATE(year, month, day)", descKo: "연·월·일로 날짜 생성", descEn: "Construct ISO date"},
    {name: "YEAR", signature: "YEAR(date_text)", descKo: "날짜에서 연도 추출", descEn: "Extract year from date"},
    {name: "MONTH", signature: "MONTH(date_text)", descKo: "날짜에서 월 추출", descEn: "Extract month from date"},
    {name: "DAY", signature: "DAY(date_text)", descKo: "날짜에서 일 추출", descEn: "Extract day from date"},
    {name: "ISBLANK", signature: "ISBLANK(value)", descKo: "빈 셀 여부 (TRUE/FALSE)", descEn: "Check if cell is empty"},
    {name: "ISNUMBER", signature: "ISNUMBER(value)", descKo: "숫자 여부 확인", descEn: "Check if value is numeric"},
    {name: "ISTEXT", signature: "ISTEXT(value)", descKo: "텍스트 여부 확인", descEn: "Check if value is text"},
    {name: "ISERROR", signature: "ISERROR(value)", descKo: "수식 오류 여부 확인", descEn: "Check if value is an error"},
];

function getFormulaAutocompleteToken(
    text: string,
    caret: number | null,
): {prefix: string; start: number; end: number} | null {
    if (!text.trimStart().startsWith("=")) return null;
    const end = caret !== null && caret >= 0 && caret <= text.length ? caret : text.length;
    const before = text.slice(0, end);
    if (!before.trimStart().startsWith("=")) return null;
    const quotes = before.match(/"/g);
    if (quotes && quotes.length % 2 === 1) return null;
    const m = /(?:^|[=(,+\-*/&<>^\s])([A-Za-z]+)$/.exec(before);
    if (!m) return null;
    const prefix = m[1];
    return {prefix, start: end - prefix.length, end};
}

function filterFormulaCatalog(prefix: string) {
    const upper = prefix.toUpperCase();
    const matches = FORMULA_CATALOG.filter(f => f.name.startsWith(upper));
    const exactIdx = matches.findIndex(f => f.name === upper);
    if (exactIdx > 0) {
        const [exact] = matches.splice(exactIdx, 1);
        matches.unshift(exact);
    }
    return matches;
}

const CHART_PALETTE = ["#2563eb", "#059669", "#18181b", "#d97706", "#0891b2", "#db2777"];

function normalizeRange(sel: SelectionRange): {r0: number; r1: number; c0: number; c1: number} {
    return {
        r0: Math.min(sel.anchor.row, sel.focus.row),
        r1: Math.max(sel.anchor.row, sel.focus.row),
        c0: Math.min(sel.anchor.col, sel.focus.col),
        c1: Math.max(sel.anchor.col, sel.focus.col),
    };
}

function formatRangeRef(sel: SelectionRange): string {
    const {r0, r1, c0, c1} = normalizeRange(sel);
    const start = `${colIndexToLabel(c0)}${r0 + 1}`;
    if (r0 === r1 && c0 === c1) return start;
    return `${start}:${colIndexToLabel(c1)}${r1 + 1}`;
}

function triggerBinaryDownload(filename: string, content: string | Uint8Array, mime: string): void {
    const part: BlobPart = typeof content === "string" ? content : new Uint8Array(content);
    const blob = new Blob([part], {type: mime});
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
}

function heatScaleColor(ratio: number): string {
    const t = Math.max(0, Math.min(1, ratio));
    if (t < 0.5) {
        const u = t * 2;
        const r = Math.round(254 + (254 - 254) * u);
        const g = Math.round(226 + (243 - 226) * u);
        const b = Math.round(226 + (199 - 226) * u);
        return `rgb(${r}, ${g}, ${b})`;
    }
    const u = (t - 0.5) * 2;
    const r = Math.round(254 + (209 - 254) * u);
    const g = Math.round(243 + (250 - 243) * u);
    const b = Math.round(199 + (229 - 199) * u);
    return `rgb(${r}, ${g}, ${b})`;
}

/**
 * Univer-class Full-Viewport Canvas 2D Spreadsheet Grid:
 * - Multi-cell drag range selection & Shift+Arrow selection
 * - Drag Fill Handle (AutoFill with numeric series & relative formula shifting)
 * - Column/Row header drag resize
 * - Safe AST Formula Engine (25+ Excel functions) + Number/Currency/Percent formats
 * - TSV/CSV Clipboard Copy/Paste & CSV Import/Export
 * - Live SVG Bar/Column Chart panel + Live HTTP/SSE sync with apps/server
 */
export function SheetStage({
    unit: primaryUnit,
    look = "classic",
    serverConnected = false,
    workspaceId,
    activeLeases = [],
    pendingProposals,
    version,
    workspace,
    onSelectSheet,
    onApproveProposal,
    onRejectProposal,
    onSheetMutated,
}: SheetStageProps) {
    const canvasRef = useRef<HTMLCanvasElement | null>(null);
    const viewportRef = useRef<HTMLDivElement | null>(null);
    const csvInputRef = useRef<HTMLInputElement | null>(null);
    const xlsxInputRef = useRef<HTMLInputElement | null>(null);
    const syncedRemoteRef = useRef(false);

    // Multi-sheet workbook tabs
    const [tabs, setTabs] = useState<Array<{id: string; name: string; unit: SheetUnit}>>(() => [
        {id: primaryUnit.id, name: "Q4 매출 지표", unit: primaryUnit},
    ]);
    const [activeTabIdx, setActiveTabIdx] = useState(0);
    const [wsTabVersion, setWsTabVersion] = useState(0);
    const [localWsSheetId, setLocalWsSheetId] = useState<string | null>(null);
    const [freezeTopRow, setFreezeTopRow] = useState(true);
    const [freezeFirstCol, setFreezeFirstCol] = useState(false);
    const [scrollTop, setScrollTop] = useState(0);
    const [scrollLeft, setScrollLeft] = useState(0);
    const [viewportBox, setViewportBox] = useState({w: 1200, h: 680});
    const [condThreshold, setCondThreshold] = useState("40000000");
    const [condLtThreshold, setCondLtThreshold] = useState("20000000");
    const [condContainsText, setCondContainsText] = useState("초과");
    const [sheetView, setSheetView] = useState<"grid" | "kanban" | "timeline">("grid");

    useEffect(() => {
        const el = viewportRef.current;
        if (!el) return;
        const measure = () => {
            const w = Math.max(320, el.clientWidth);
            const h = Math.max(240, el.clientHeight);
            setViewportBox(prev => (prev.w === w && prev.h === h ? prev : {w, h}));
        };
        measure();
        if (typeof ResizeObserver === "undefined") return;
        const ro = new ResizeObserver(measure);
        ro.observe(el);
        return () => ro.disconnect();
    }, [sheetView]);
    const [timelineStatusFilter, setTimelineStatusFilter] = useState<string>("");
    const [drawerRow, setDrawerRow] = useState<number | null>(null);
    const [kanbanGroupCol, setKanbanGroupCol] = useState(3);
    const [dragKanbanRow, setDragKanbanRow] = useState<number | null>(null);
    const [dropdownCell, setDropdownCell] = useState<{row: number; col: number; options: string[]} | null>(null);

    // Sync primary tab when primaryUnit changes (e.g. live server handoff or workspace tab switch)
    useEffect(() => {
        setLocalWsSheetId(null);
        setTabs(prev => {
            if (prev[0]?.unit === primaryUnit) return prev;
            const title = workspace?.getUnitMeta(primaryUnit.id)?.title ?? prev[0]?.name ?? "Q4 매출 지표";
            return [{id: primaryUnit.id, name: title, unit: primaryUnit}, ...prev.slice(1)];
        });
    }, [primaryUnit, workspace]);

    const workspaceSheetMetas = useMemo(() => {
        if (!workspace) return null;
        const sheets = workspace.listUnits().filter(m => m.kind === "sheet");
        if (!sheets.some(m => m.id === primaryUnit.id)) {
            return [
                {
                    id: primaryUnit.id,
                    kind: "sheet" as const,
                    title: "Q4 매출 지표",
                    folderId: null,
                    createdAt: "",
                    updatedAt: "",
                    schemaVersion: 1,
                },
                ...sheets,
            ];
        }
        return sheets;
    }, [workspace, primaryUnit.id, version, wsTabVersion]);

    const safeTabIdx = Math.min(activeTabIdx, Math.max(0, tabs.length - 1));
    const unit = useMemo(() => {
        if (workspace && !onSelectSheet && localWsSheetId && localWsSheetId !== primaryUnit.id) {
            try {
                const opened = workspace.openUnit(localWsSheetId);
                if (opened instanceof SheetUnit) return opened;
            } catch {
                // Fall back to primaryUnit
            }
        }
        if (workspace) return primaryUnit;
        return tabs[safeTabIdx]?.unit ?? primaryUnit;
    }, [workspace, onSelectSheet, localWsSheetId, primaryUnit, tabs, safeTabIdx]);

    const freezeMode: "none" | "row1" | "row1-colA" =
        freezeTopRow && freezeFirstCol ? "row1-colA" : freezeTopRow ? "row1" : "none";
    const freezeModeLabel =
        freezeMode === "row1-colA" ? "1행+A열 고정" : freezeMode === "row1" ? "1행 고정" : "틀 고정";
    const applyFreezeMode = useCallback((mode: "none" | "row1" | "row1-colA") => {
        if (mode === "none") {
            setFreezeTopRow(false);
            setFreezeFirstCol(false);
        } else if (mode === "row1") {
            setFreezeTopRow(true);
            setFreezeFirstCol(false);
        } else {
            setFreezeTopRow(true);
            setFreezeFirstCol(true);
        }
    }, []);

    const [colWidths, setColWidths] = useState<number[]>(() =>
        Array.from({length: VISIBLE_COLS}, (_, idx) => (idx === 0 ? 156 : idx === 2 ? 142 : DEFAULT_COL_W)),
    );
    const [rowHeights, setRowHeights] = useState<number[]>(() =>
        Array.from({length: VISIBLE_ROWS}, () => DEFAULT_ROW_H),
    );
    const [selection, setSelection] = useState<SelectionRange>({
        anchor: {row: 4, col: 1},
        focus: {row: 4, col: 1},
    });
    const [editing, setEditing] = useState(false);
    const [draft, setDraft] = useState("");
    const [formulaInput, setFormulaInput] = useState("");
    const [openPopover, setOpenPopover] = useState<"fill" | "text" | "cond" | "border" | "freeze" | null>(null);
    const [chartOpen, setChartOpen] = useState(true);
    const [chartKind, setChartKind] = useState<"bar" | "line" | "donut" | "pivot">("bar");
    const [pivotGroupCol, setPivotGroupCol] = useState(3);
    const [pivotValueCol, setPivotValueCol] = useState(1);
    const [filterOpen, setFilterOpen] = useState(false);
    const [rowFilterText, setRowFilterText] = useState("");
    const [columnFilters, setColumnFilters] = useState<Record<number, string[]>>({});
    const [openColFilter, setOpenColFilter] = useState<{col: number; left: number; top: number} | null>(null);
    const [colFilterSearch, setColFilterSearch] = useState("");
    const [searchOpen, setSearchOpen] = useState(false);
    const [replaceOpen, setReplaceOpen] = useState(false);
    const [searchQuery, setSearchQuery] = useState("");
    const [replaceQuery, setReplaceQuery] = useState("");
    const [searchMatchIdx, setSearchMatchIdx] = useState(0);
    const [sheetContextMenu, setSheetContextMenu] = useState<{
        clientX: number;
        clientY: number;
        target: "cell" | "row" | "col";
        row: number;
        col: number;
    } | null>(null);
    const [formulaFocused, setFormulaFocused] = useState(false);
    const [acIdx, setAcIdx] = useState(0);
    const [acDismissed, setAcDismissed] = useState(false);
    const [formulaCaret, setFormulaCaret] = useState<number | null>(null);
    const [inlineCaret, setInlineCaret] = useState<number | null>(null);
    const [formatPainter, setFormatPainter] = useState<{
        unitId: string;
        source: CellCoord;
        style: SparseCellPatch;
    } | null>(null);
    const searchInputRef = useRef<HTMLInputElement | null>(null);
    const formulaInputRef = useRef<HTMLInputElement | null>(null);
    const inlineEditorRef = useRef<HTMLInputElement | null>(null);
    const formulaBlurGuardRef = useRef(false);
    const inlineCommittedRef = useRef(false);
    const [hoverCursor, setHoverCursor] = useState<"cell" | "col-resize" | "row-resize" | "crosshair">("cell");
    const [fillTarget, setFillTarget] = useState<{r0: number; r1: number; c0: number; c1: number} | null>(null);

    const dragStateRef = useRef<
        | {kind: "select"}
        | {kind: "format-paint"; anchor: CellCoord; focus: CellCoord}
        | {kind: "fill"; base: {r0: number; r1: number; c0: number; c1: number}}
        | {kind: "formula-ref"; anchor: CellCoord; prefix: string; target: "inline" | "bar"}
        | {kind: "resize-col"; col: number; startX: number; startW: number}
        | {kind: "resize-row"; row: number; startY: number; startH: number}
        | null
    >(null);

    useEffect(() => {
        if (editing) {
            setAcDismissed(false);
            setAcIdx(0);
            setInlineCaret(null);
        }
    }, [editing]);

    useEffect(() => {
        if (!formatPainter) return;
        const handleEsc = (ev: KeyboardEvent) => {
            if (ev.key === "Escape") {
                ev.preventDefault();
                setFormatPainter(null);
            }
        };
        window.addEventListener("keydown", handleEsc);
        return () => window.removeEventListener("keydown", handleEsc);
    }, [formatPainter]);

    const [namedRanges, setNamedRanges] = useState<Record<string, string>>({Q4_REV: "B2:B4"});
    const [nameBoxOpen, setNameBoxOpen] = useState(false);
    const [newRangeName, setNewRangeName] = useState("");
    const [noteEditorOpen, setNoteEditorOpen] = useState(false);
    const [noteDraft, setNoteDraft] = useState("");
    const {peers: sheetPeers, broadcastCell} = useUnitPresence(unit.id);

    const selected = selection.anchor;
    useEffect(() => {
        broadcastCell(selected.row, selected.col, `${colIndexToLabel(selected.col)}${selected.row + 1}`);
    }, [selected.row, selected.col, broadcastCell]);
    const normSel = useMemo(() => normalizeRange(selection), [selection]);
    const sheetMap = useMemo(() => {
        const map: Record<string, SheetUnit> = {};
        for (const t of tabs) {
            map[t.name] = t.unit;
            map[t.id] = t.unit;
        }
        if (workspace && workspaceSheetMetas) {
            for (const m of workspaceSheetMetas) {
                try {
                    const opened = workspace.openUnit(m.id);
                    if (opened instanceof SheetUnit) {
                        map[m.title] = opened;
                        map[m.id] = opened;
                    }
                } catch {
                    // Skip unloaded or external sheets
                }
            }
        }
        return map;
    }, [tabs, workspace, workspaceSheetMetas]);
    const evaluator = useMemo(
        () => new SafeFormulaEvaluator(unit, {sheets: sheetMap, namedRanges}),
        [unit, sheetMap, namedRanges, version],
    );
    const baseDataset = useMemo(() => extractBaseDataset(unit, evaluator), [unit, evaluator, version]);
    const activeDrawerRecord = useMemo(
        () => (drawerRow === null ? null : baseDataset.records.find(r => r.rowIndex === drawerRow) ?? null),
        [baseDataset, drawerRow],
    );
    const handleShiftTimelineRecord = useCallback(
        (rowIndex: number, deltaDays: number) => {
            const rec = baseDataset.records.find(r => r.rowIndex === rowIndex);
            if (!rec) return;
            const nextStart = addDaysIso(rec.startDate, deltaDays);
            const nextEnd = addDaysIso(rec.endDate, deltaDays);
            let sCol = baseDataset.startCol;
            let eCol = baseDataset.endCol;
            if (sCol < 0 || eCol < 0) {
                const nextCol = baseDataset.columns.length;
                sCol = nextCol;
                eCol = nextCol + 1;
                unit.setCell(0, sCol, {value: "시작일", bold: true, fill: "#f4f4f5"});
                unit.setCell(0, eCol, {value: "마감일", bold: true, fill: "#f4f4f5"});
            }
            unit.setCell(rowIndex, sCol, {value: nextStart, formula: ""});
            unit.setCell(rowIndex, eCol, {value: nextEnd, formula: ""});
            onSheetMutated?.();
        },
        [baseDataset, unit, onSheetMutated],
    );
    const activeTabName = tabs[safeTabIdx]?.name ?? "";
    const activeFormulaExpr = editing ? draft : formulaFocused ? formulaInput : "";
    const formulaHighlights = useMemo(
        () =>
            activeFormulaExpr.trim().startsWith("=")
                ? extractFormulaReferences(activeFormulaExpr).filter(
                      ref => !ref.sheet || ref.sheet.toLowerCase() === activeTabName.toLowerCase() || ref.sheet.toLowerCase() === unit.id.toLowerCase(),
                  )
                : [],
        [activeFormulaExpr, activeTabName, unit.id],
    );
    const selectedCell = unit.getCell(selected.row, selected.col);
    const selectedEval = evaluator.evaluateCell(selected.row, selected.col);

    // Cumulative coordinate helpers
    const colOffsets = useMemo(() => {
        const arr = [ROW_HEADER_W];
        for (let c = 0; c < VISIBLE_COLS; c++) arr.push(arr[c] + colWidths[c]);
        return arr;
    }, [colWidths]);

    const rowOffsets = useMemo(() => {
        const arr = [COL_HEADER_H];
        for (let r = 0; r < VISIBLE_ROWS; r++) arr.push(arr[r] + rowHeights[r]);
        return arr;
    }, [rowHeights]);

    const totalWidth = colOffsets[VISIBLE_COLS];
    const totalHeight = rowOffsets[VISIBLE_ROWS];

    const findColAt = useCallback(
        (x: number): number => {
            if (x < ROW_HEADER_W) return 0;
            let lo = 0;
            let hi = VISIBLE_COLS - 1;
            while (lo <= hi) {
                const mid = (lo + hi) >>> 1;
                if (x < colOffsets[mid]) hi = mid - 1;
                else if (x >= colOffsets[mid + 1]) lo = mid + 1;
                else return mid;
            }
            return VISIBLE_COLS - 1;
        },
        [colOffsets],
    );

    const findRowAt = useCallback(
        (y: number): number => {
            if (y < COL_HEADER_H) return 0;
            let lo = 0;
            let hi = VISIBLE_ROWS - 1;
            while (lo <= hi) {
                const mid = (lo + hi) >>> 1;
                if (y < rowOffsets[mid]) hi = mid - 1;
                else if (y >= rowOffsets[mid + 1]) lo = mid + 1;
                else return mid;
            }
            return VISIBLE_ROWS - 1;
        },
        [rowOffsets],
    );

    // Smooth auto-scroll when active cell moves outside visible viewport
    useEffect(() => {
        const el = viewportRef.current;
        if (!el || sheetView !== "grid") return;
        const cellLeft = colOffsets[selected.col];
        const cellRight = colOffsets[selected.col + 1];
        const cellTop = rowOffsets[selected.row];
        const cellBottom = rowOffsets[selected.row + 1];
        const minVisX = el.scrollLeft + ROW_HEADER_W + (freezeFirstCol ? colWidths[0] : 0);
        const maxVisX = el.scrollLeft + el.clientWidth;
        const minVisY = el.scrollTop + COL_HEADER_H + (freezeTopRow ? rowHeights[0] : 0);
        const maxVisY = el.scrollTop + el.clientHeight;
        if (cellLeft < minVisX && selected.col > (freezeFirstCol ? 0 : -1)) {
            el.scrollLeft = Math.max(0, cellLeft - ROW_HEADER_W - (freezeFirstCol ? colWidths[0] : 0));
        } else if (cellRight > maxVisX) {
            el.scrollLeft = Math.max(0, cellRight - el.clientWidth + 16);
        }
        if (cellTop < minVisY && selected.row > (freezeTopRow ? 0 : -1)) {
            el.scrollTop = Math.max(0, cellTop - COL_HEADER_H - (freezeTopRow ? rowHeights[0] : 0));
        } else if (cellBottom > maxVisY) {
            el.scrollTop = Math.max(0, cellBottom - el.clientHeight + 16);
        }
    }, [selected.row, selected.col, colOffsets, rowOffsets, colWidths, rowHeights, freezeFirstCol, freezeTopRow, sheetView]);

    // ── Live Zero-Socket-Hold HTTP Sync with apps/server (/api/sheets/:id/ops or /api/w/:wsId/sheets/:id/ops) ──
    useEffect(() => {
        if (!serverConnected) return;
        syncedRemoteRef.current = false;
        let active = true;
        let knownTotal = 0;
        let initialized = false;
        const base = workspaceId
            ? `/api/w/${encodeURIComponent(workspaceId)}/sheets/${encodeURIComponent(unit.id)}`
            : `/api/sheets/${encodeURIComponent(unit.id)}`;

        let channel: BroadcastChannel | null = null;
        if (typeof BroadcastChannel !== "undefined") {
            try {
                channel = new BroadcastChannel(`barocss-office-sheet:${base}`);
            } catch {
                channel = null;
            }
        }

        const pullOps = async () => {
            if (!active) return;
            try {
                const res = await fetch(`${base}/ops?since=${knownTotal}`, {
                    credentials: "include",
                    cache: "no-store",
                });
                if (!res.ok || !active) return;
                const msg = (await res.json()) as {total?: number; ops?: StructuralSheetOp[]};
                if (!active) return;
                const ops = Array.isArray(msg.ops) ? msg.ops : [];
                if (!initialized) {
                    initialized = true;
                    if (ops.length > 0) {
                        unit.receive(ops);
                        onSheetMutated();
                    } else {
                        // Push initial seeded local state once if server sheet is empty
                        const seededEntries = unit.readRange({row: 0, column: 0, rowCount: 30, columnCount: 16, limit: 500});
                        if (seededEntries.length > 0) {
                            const initOps: StructuralSheetOp[] = [];
                            for (const e of seededEntries) {
                                initOps.push(...unit.sheet.setCell(e.row, e.column, e.cell));
                            }
                            if (initOps.length > 0) {
                                void fetch(`${base}/ops`, {
                                    method: "POST",
                                    credentials: "include",
                                    headers: {"content-type": "application/json"},
                                    body: JSON.stringify({ops: initOps}),
                                }).catch(() => {});
                            }
                        }
                    }
                    syncedRemoteRef.current = true;
                } else if (ops.length > 0) {
                    unit.receive(ops);
                    onSheetMutated();
                }
                if (typeof msg.total === "number") {
                    knownTotal = Math.max(knownTotal, msg.total);
                }
            } catch {
                // Retry on next poll cycle
            }
        };

        void pullOps();
        if (channel) {
            channel.onmessage = () => {
                if (active) void pullOps();
            };
        }
        const pollTimer = window.setInterval(() => {
            if (!active || document.visibilityState === "hidden") return;
            void pullOps();
        }, 2000);

        const unsubLocal = unit.subscribeLocalOps(ops => {
            if (!ops.length) return;
            void fetch(`${base}/ops`, {
                method: "POST",
                credentials: "include",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({ops}),
            })
                .then(r => (r.ok ? r.json() : null))
                .then((res: {totalOps?: number} | null) => {
                    if (res && typeof res.totalOps === "number") {
                        knownTotal = Math.max(knownTotal, res.totalOps);
                    }
                    try {
                        channel?.postMessage({type: "ops"});
                    } catch {
                        // Ignore
                    }
                })
                .catch(() => {});
        });

        return () => {
            active = false;
            window.clearInterval(pollTimer);
            unsubLocal();
            try {
                channel?.close();
            } catch {
                // Ignore
            }
        };
    }, [unit, serverConnected, workspaceId]);

    useEffect(() => {
        const rawFormula = typeof selectedCell.formula === "string" && selectedCell.formula ? selectedCell.formula : null;
        const val = selectedCell.value;
        setFormulaInput(rawFormula ?? (val === null || val === undefined ? "" : String(val)));
    }, [selected.row, selected.col, version]);

    // Quick selection stats (SUM / AVG / COUNT)
    const rangeSummary = useMemo(() => {
        let count = 0;
        let numCount = 0;
        let sum = 0;
        for (let r = normSel.r0; r <= normSel.r1; r++) {
            for (let c = normSel.c0; c <= normSel.c1; c++) {
                const v = evaluator.evaluateCell(r, c);
                if (v !== null && v !== undefined && v !== "") count++;
                if (typeof v === "number") {
                    numCount++;
                    sum += v;
                }
            }
        }
        return {count, numCount, sum, avg: numCount > 0 ? sum / numCount : 0};
    }, [normSel, evaluator]);

    // Live SVG Chart Data (reads selected 2-col range if multi-row, otherwise defaults to A2:B4)
    const chartData = useMemo(() => {
        const useSelection = normSel.r1 > normSel.r0 && normSel.c1 >= normSel.c0;
        const rStart = useSelection ? normSel.r0 : 1;
        const rEnd = useSelection ? Math.min(normSel.r1, rStart + 12) : 3;
        const labelCol = useSelection ? (normSel.c1 > normSel.c0 ? normSel.c0 : 0) : 0;
        const valCol = useSelection ? normSel.c1 : 1;

        const items: Array<{label: string; value: number}> = [];
        for (let r = rStart; r <= rEnd; r++) {
            const rawLabel = evaluator.evaluateCell(r, labelCol);
            const rawVal = evaluator.evaluateCell(r, valCol);
            if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
                items.push({
                    label: rawLabel !== null && rawLabel !== "" ? String(rawLabel) : `행 ${r + 1}`,
                    value: rawVal,
                });
            }
        }
        return items;
    }, [normSel, evaluator]);

    const proposedCells = useMemo(() => {
        const map = new Map<string, string>();
        for (const prop of pendingProposals) {
            if (prop.preview.kind !== "sheet") continue;
            for (const ch of prop.preview.changes) {
                const v = ch.after.formula || ch.after.value;
                map.set(`${ch.row}:${ch.column}`, v === null || v === undefined ? "" : String(v));
            }
        }
        return map;
    }, [pendingProposals]);

    // ── Canvas 2D Render Pass ────────────────────────────────────────────
    useEffect(() => {
        const canvas = canvasRef.current;
        if (!canvas) return;
        const dpr = window.devicePixelRatio || 1;
        const vpW = Math.min(totalWidth, Math.max(320, viewportBox.w));
        const vpH = Math.min(totalHeight, Math.max(240, viewportBox.h));
        canvas.width = Math.round(vpW * dpr);
        canvas.height = Math.round(vpH * dpr);
        canvas.style.width = `${vpW}px`;
        canvas.style.height = `${vpH}px`;

        const ctx = canvas.getContext("2d");
        if (!ctx) return;
        ctx.scale(dpr, dpr);
        ctx.clearRect(0, 0, vpW, vpH);

        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, vpW, vpH);

        // Compute visible row & column window for true 60fps Viewport Virtualization (1,000 × 52+)
        const visRowStart = Math.max(0, findRowAt(scrollTop + COL_HEADER_H) - 1);
        const visRowEnd = Math.min(VISIBLE_ROWS - 1, findRowAt(scrollTop + vpH) + 1);
        const visColStart = Math.max(0, findColAt(scrollLeft + ROW_HEADER_W) - 1);
        const visColEnd = Math.min(VISIBLE_COLS - 1, findColAt(scrollLeft + vpW) + 1);

        ctx.save();
        ctx.translate(-scrollLeft, -scrollTop);

        // Virtualized Grid lines (only visible rows & cols)
        ctx.strokeStyle = "#e2e8f0";
        ctx.lineWidth = 1;
        const gridTop = rowOffsets[visRowStart];
        const gridBottom = rowOffsets[visRowEnd + 1];
        const gridLeft = colOffsets[visColStart];
        const gridRight = colOffsets[visColEnd + 1];
        for (let c = visColStart; c <= visColEnd + 1; c++) {
            const x = colOffsets[c] + 0.5;
            ctx.beginPath();
            ctx.moveTo(x, gridTop);
            ctx.lineTo(x, gridBottom);
            ctx.stroke();
        }
        for (let r = visRowStart; r <= visRowEnd + 1; r++) {
            const y = rowOffsets[r] + 0.5;
            ctx.beginPath();
            ctx.moveTo(gridLeft, y);
            ctx.lineTo(gridRight, y);
            ctx.stroke();
        }

        // Stored & formula-evaluated cells (supports 1,000+ rows cleanly)
        const entries = unit.readRange({row: 0, column: 0, rowCount: VISIBLE_ROWS, columnCount: VISIBLE_COLS, limit: 15_000});

        // Compute per-column min/max for conditional formatting (databar / heat scale)
        const colStats = new Map<number, {min: number; max: number}>();
        for (const entry of entries) {
            if (typeof entry.cell.mergedBy === "string" && entry.cell.mergedBy) continue;
            const ev = evaluator.evaluateCell(entry.row, entry.column);
            if (typeof ev === "number" && Number.isFinite(ev)) {
                const cur = colStats.get(entry.column);
                if (!cur) colStats.set(entry.column, {min: ev, max: ev});
                else {
                    cur.min = Math.min(cur.min, ev);
                    cur.max = Math.max(cur.max, ev);
                }
            }
        }

        const drawCellEntry = (entry: (typeof entries)[number], yOverride?: number, xOverride?: number) => {
            if (entry.row >= VISIBLE_ROWS || entry.column >= VISIBLE_COLS) return;
            if (typeof entry.cell.mergedBy === "string" && entry.cell.mergedBy) return;

            const mr = Math.max(1, Math.min(VISIBLE_ROWS - entry.row, Number(entry.cell.mergeRows ?? 1) || 1));
            const mc = Math.max(1, Math.min(VISIBLE_COLS - entry.column, Number(entry.cell.mergeCols ?? 1) || 1));
            const x = xOverride ?? colOffsets[entry.column];
            const y = yOverride ?? rowOffsets[entry.row];
            const w = colOffsets[entry.column + mc] - colOffsets[entry.column];
            const h = rowOffsets[entry.row + mr] - rowOffsets[entry.row];

            const fill = entry.cell.fill;
            if (mr > 1 || mc > 1) {
                // Paint over internal gridlines for merged cells
                ctx.fillStyle = typeof fill === "string" && fill ? fill : "#ffffff";
                ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
                ctx.strokeStyle = "#cbd5e1";
                ctx.lineWidth = 1;
                ctx.strokeRect(x + 0.5, y + 0.5, w - 1, h - 1);
            } else if (typeof fill === "string" && fill) {
                ctx.fillStyle = fill;
                ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
            } else if (yOverride !== undefined || xOverride !== undefined) {
                ctx.fillStyle = "#ffffff";
                ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
            }

            const evaluated = evaluator.evaluateCell(entry.row, entry.column);
            const condFmt = typeof entry.cell.condFormat === "string" ? entry.cell.condFormat : "";
            if (condFmt) {
                if (condFmt.startsWith("contains:")) {
                    const needle = condFmt.slice("contains:".length).trim().toLowerCase();
                    if (needle && evaluated !== null && evaluated !== undefined && evaluated !== "") {
                        const fmtStr = typeof entry.cell.numberFormat === "string" ? entry.cell.numberFormat : "";
                        const hay = `${String(evaluated)} ${formatCellValue(evaluated, fmtStr)}`.toLowerCase();
                        if (hay.includes(needle)) {
                            ctx.fillStyle = "rgba(37, 99, 235, 0.12)";
                            ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
                            ctx.fillStyle = "#2563eb";
                            ctx.fillRect(x + 1, y + 1, 3, h - 2);
                        }
                    }
                } else if (typeof evaluated === "number" && Number.isFinite(evaluated)) {
                    const st = colStats.get(entry.column);
                    const span = st && st.max > st.min ? st.max - st.min : Math.max(1, Math.abs(evaluated));
                    const ratio = st && st.max > st.min ? (evaluated - st.min) / span : 1;
                    if (condFmt === "heat") {
                        ctx.fillStyle = heatScaleColor(ratio);
                        ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
                    } else if (condFmt === "databar") {
                        const maxAbs = st ? Math.max(1, Math.abs(st.max), Math.abs(st.min)) : 1;
                        const barRatio = Math.max(0.06, Math.min(1, Math.abs(evaluated) / maxAbs));
                        const barW = Math.round((w - 6) * barRatio);
                        ctx.fillStyle = "rgba(9, 9, 11, 0.09)";
                        ctx.fillRect(x + 3, y + 4, barW, h - 8);
                        ctx.fillStyle = "#18181b";
                        ctx.fillRect(x + 3, y + 4, 2.5, h - 8);
                        if (barW > 4) {
                            ctx.strokeStyle = "rgba(9, 9, 11, 0.14)";
                            ctx.lineWidth = 1;
                            ctx.strokeRect(x + 3.5, y + 4.5, barW - 1, h - 9);
                        }
                    } else if (condFmt.startsWith("gt:")) {
                        const thresh = Number(condFmt.slice(3));
                        if (Number.isFinite(thresh) && evaluated > thresh) {
                            ctx.fillStyle = "rgba(16, 185, 129, 0.15)";
                            ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
                            ctx.fillStyle = "#059669";
                            ctx.fillRect(x + 1, y + 1, 3, h - 2);
                        }
                    } else if (condFmt.startsWith("lt:")) {
                        const thresh = Number(condFmt.slice(3));
                        if (Number.isFinite(thresh) && evaluated < thresh) {
                            ctx.fillStyle = "rgba(244, 63, 94, 0.14)";
                            ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
                            ctx.fillStyle = "#e11d48";
                            ctx.fillRect(x + 1, y + 1, 3, h - 2);
                        }
                    }
                }
            }

            const valRule = parseValidationRule(entry.cell.validation);
            const valCheck = valRule ? validateCellValue(evaluated, valRule) : {valid: true};
            const spark = parseSparklineValue(evaluated);
            if (valRule?.type === "checkbox") {
                const checked = evaluated === true || String(evaluated ?? "").toLowerCase() === "true";
                const boxSize = 16;
                const bx = Math.round(x + (w - boxSize) / 2);
                const by = Math.round(y + (h - boxSize) / 2);
                ctx.fillStyle = checked ? "#2563eb" : "#ffffff";
                ctx.strokeStyle = checked ? "#2563eb" : "#94a3b8";
                ctx.lineWidth = 1.5;
                ctx.beginPath();
                ctx.roundRect(bx, by, boxSize, boxSize, 4);
                ctx.fill();
                ctx.stroke();
                if (checked) {
                    ctx.strokeStyle = "#ffffff";
                    ctx.lineWidth = 2;
                    ctx.beginPath();
                    ctx.moveTo(bx + 3.5, by + 8.5);
                    ctx.lineTo(bx + 6.8, by + 11.5);
                    ctx.lineTo(bx + 12.5, by + 4.8);
                    ctx.stroke();
                }
            } else if (spark && spark.values.length > 0) {
                const padX = 8;
                const padY = 5;
                const innerW = Math.max(10, w - padX * 2);
                const innerH = Math.max(8, h - padY * 2);
                const minV = Math.min(...spark.values);
                const maxV = Math.max(...spark.values);
                const rangeV = maxV - minV || 1;
                if (spark.type === "bar") {
                    const gap = 3;
                    const barW = Math.max(3, (innerW - gap * (spark.values.length - 1)) / spark.values.length);
                    const maxAbs = Math.max(1, ...spark.values.map(v => Math.abs(v)));
                    spark.values.forEach((v, idx) => {
                        const bh = Math.max(2, (Math.abs(v) / maxAbs) * innerH);
                        const bx = x + padX + idx * (barW + gap);
                        const by = y + padY + (innerH - bh);
                        ctx.fillStyle = v === maxV ? "#059669" : "#3b82f6";
                        ctx.fillRect(bx, by, barW, bh);
                    });
                } else {
                    const pts = spark.values.map((v, idx) => ({
                        px: x + padX + (spark.values.length === 1 ? innerW / 2 : (idx / (spark.values.length - 1)) * innerW),
                        py: y + padY + innerH - ((v - minV) / rangeV) * innerH,
                    }));
                    // Area fill
                    ctx.beginPath();
                    ctx.moveTo(pts[0].px, y + padY + innerH);
                    for (const pt of pts) ctx.lineTo(pt.px, pt.py);
                    ctx.lineTo(pts[pts.length - 1].px, y + padY + innerH);
                    ctx.closePath();
                    ctx.fillStyle = "rgba(37, 99, 235, 0.14)";
                    ctx.fill();
                    // Line stroke
                    ctx.beginPath();
                    pts.forEach((pt, i) => (i === 0 ? ctx.moveTo(pt.px, pt.py) : ctx.lineTo(pt.px, pt.py)));
                    ctx.strokeStyle = "#2563eb";
                    ctx.lineWidth = 1.8;
                    ctx.stroke();
                    // End dot
                    const last = pts[pts.length - 1];
                    ctx.beginPath();
                    ctx.arc(last.px, last.py, 2.5, 0, Math.PI * 2);
                    ctx.fillStyle = "#059669";
                    ctx.fill();
                }
            } else if (evaluated !== null && evaluated !== undefined && evaluated !== "") {
                const isBold = entry.cell.bold === true;
                const isItalic = entry.cell.italic === true;
                const isUnderline = entry.cell.underline === true;
                const isStrike = entry.cell.strike === true;
                const hasLink = typeof entry.cell.hyperlink === "string" && entry.cell.hyperlink.trim().length > 0;
                const valign = typeof entry.cell.valign === "string" ? entry.cell.valign : "middle";
                const fontFamily =
                    typeof entry.cell.fontFamily === "string" && entry.cell.fontFamily
                        ? `${entry.cell.fontFamily}, sans-serif`
                        : "Inter, -apple-system, sans-serif";
                const fontSize = typeof entry.cell.fontSize === "number" ? entry.cell.fontSize : 13;
                const isError = typeof evaluated === "string" && evaluated.startsWith("#");
                const customColor = typeof entry.cell.textColor === "string" && entry.cell.textColor ? entry.cell.textColor : "";
                ctx.fillStyle = isError ? "#dc2626" : hasLink ? "#2563eb" : customColor || "#0f172a";
                ctx.font = `${isItalic ? "italic " : ""}${isBold ? "700" : "400"} ${fontSize}px ${fontFamily}`;

                const explicitAlign = typeof entry.cell.align === "string" ? entry.cell.align : "";
                const align: CanvasTextAlign =
                    explicitAlign === "center"
                        ? "center"
                        : explicitAlign === "right"
                          ? "right"
                          : explicitAlign === "left"
                            ? "left"
                            : typeof evaluated === "number"
                              ? "right"
                              : "left";
                ctx.textAlign = align;
                const numFmt = typeof entry.cell.numberFormat === "string" ? entry.cell.numberFormat : "";
                const text = formatCellValue(evaluated, numFmt);
                const drawX = align === "right" ? x + w - 9 : align === "center" ? x + w / 2 : x + 8;
                const drawY =
                    valign === "top"
                        ? y + Math.min(h - 6, fontSize / 2 + 5)
                        : valign === "bottom"
                          ? y + Math.max(6, h - fontSize / 2 - 4)
                          : y + h / 2;

                ctx.save();
                ctx.beginPath();
                ctx.rect(x + 2, y + 1, w - 4, h - 2);
                ctx.clip();
                if (valRule?.type === "list") {
                    const pillTone = text.includes("초과") || text.includes("완료") || text.includes("달성")
                        ? {bg: "#ecfdf5", fg: "#047857", bd: "#a7f3d0"}
                        : text.includes("진행")
                          ? {bg: "#fef3c7", fg: "#b45309", bd: "#fde68a"}
                          : text.includes("미달") || text.includes("지연")
                            ? {bg: "#ffe4e6", fg: "#be123c", bd: "#fecdd3"}
                            : {bg: "#f4f4f5", fg: "#18181b", bd: "#e4e4e7"};
                    const pillW = Math.min(w - 22, Math.max(46, ctx.measureText(text).width + 18));
                    const pillH = Math.min(h - 6, 22);
                    const px = x + Math.max(6, (w - 14 - pillW) / 2);
                    const py = y + (h - pillH) / 2;
                    ctx.fillStyle = pillTone.bg;
                    ctx.strokeStyle = pillTone.bd;
                    ctx.lineWidth = 1;
                    ctx.beginPath();
                    ctx.roundRect(px, py, pillW, pillH, 999);
                    ctx.fill();
                    ctx.stroke();
                    ctx.fillStyle = pillTone.fg;
                    ctx.textAlign = "center";
                    ctx.fillText(text, px + pillW / 2, y + h / 2);
                    // Dropdown caret
                    ctx.fillStyle = "#64748b";
                    ctx.font = "600 10px Inter, sans-serif";
                    ctx.fillText("▾", x + w - 10, y + h / 2);
                } else if (entry.cell.wrapText === true) {
                    const maxW = Math.max(24, w - 16);
                    const lines: string[] = [];
                    for (const para of text.split("\n")) {
                        let cur = "";
                        for (const ch of para) {
                            const test = cur + ch;
                            if (cur && ctx.measureText(test).width > maxW) {
                                lines.push(cur);
                                cur = ch;
                            } else {
                                cur = test;
                            }
                        }
                        if (cur || lines.length === 0) lines.push(cur);
                    }
                    const lineH = Math.max(14, fontSize + 3);
                    const startY = y + Math.max(lineH / 2 + 3, (h - (lines.length - 1) * lineH) / 2);
                    lines.slice(0, 6).forEach((ln, idx) => {
                        ctx.fillText(ln, drawX, startY + idx * lineH);
                    });
                } else {
                    ctx.fillText(text, drawX, drawY);
                    if (isUnderline || hasLink || isStrike) {
                        const tw = Math.min(w - 16, ctx.measureText(text).width);
                        const startX = align === "right" ? drawX - tw : align === "center" ? drawX - tw / 2 : drawX;
                        ctx.strokeStyle = ctx.fillStyle as string;
                        ctx.lineWidth = 1;
                        if (isUnderline || hasLink) {
                            ctx.beginPath();
                            ctx.moveTo(startX, drawY + fontSize * 0.45);
                            ctx.lineTo(startX + tw, drawY + fontSize * 0.45);
                            ctx.stroke();
                        }
                        if (isStrike) {
                            ctx.beginPath();
                            ctx.moveTo(startX, drawY);
                            ctx.lineTo(startX + tw, drawY);
                            ctx.stroke();
                        }
                    }
                }
                ctx.restore();
            } else if (valRule?.type === "list") {
                ctx.fillStyle = "#94a3b8";
                ctx.font = "600 10px Inter, sans-serif";
                ctx.textAlign = "center";
                ctx.fillText("▾", x + w - 10, y + h / 2);
            }

            // Excel-Grade Cell Borders rendering
            const borderSpec = typeof entry.cell.border === "string" ? entry.cell.border : "";
            if (borderSpec) {
                ctx.save();
                ctx.strokeStyle = "#18181b";
                ctx.lineWidth = 1.25;
                const drawEdge = (edge: "t" | "r" | "b" | "l", thick = false) => {
                    ctx.lineWidth = thick ? 2 : 1.25;
                    ctx.beginPath();
                    if (edge === "t") {
                        ctx.moveTo(x + 0.5, y + 0.75);
                        ctx.lineTo(x + w - 0.5, y + 0.75);
                    } else if (edge === "r") {
                        ctx.moveTo(x + w - 0.75, y + 0.5);
                        ctx.lineTo(x + w - 0.75, y + h - 0.5);
                    } else if (edge === "b") {
                        ctx.moveTo(x + 0.5, y + h - 0.75);
                        ctx.lineTo(x + w - 0.5, y + h - 0.75);
                    } else {
                        ctx.moveTo(x + 0.75, y + 0.5);
                        ctx.lineTo(x + 0.75, y + h - 0.5);
                    }
                    ctx.stroke();
                };
                if (borderSpec === "all") {
                    ctx.strokeRect(x + 0.75, y + 0.75, w - 1.5, h - 1.5);
                } else if (borderSpec === "bottom") {
                    drawEdge("b", true);
                } else if (borderSpec === "bottom-double") {
                    drawEdge("b", false);
                    ctx.beginPath();
                    ctx.moveTo(x + 0.5, y + h - 3.5);
                    ctx.lineTo(x + w - 0.5, y + h - 3.5);
                    ctx.stroke();
                } else if (borderSpec === "top-bottom") {
                    drawEdge("t", false);
                    drawEdge("b", true);
                } else {
                    const edges = borderSpec.split(",");
                    if (edges.includes("t")) drawEdge("t");
                    if (edges.includes("r")) drawEdge("r");
                    if (edges.includes("b")) drawEdge("b");
                    if (edges.includes("l")) drawEdge("l");
                }
                ctx.restore();
            }

            // Excel-Style Per-Column Filter Dropdown Badge (▼) on Row 0 when filterOpen is active
            if (filterOpen && entry.row === 0) {
                const hasExcluded = (columnFilters[entry.column]?.length ?? 0) > 0;
                const bx = x + w - 18;
                const by = y + Math.max(3, (h - 14) / 2);
                ctx.save();
                ctx.fillStyle = hasExcluded ? "#2563eb" : "#f1f5f9";
                ctx.strokeStyle = hasExcluded ? "#1d4ed8" : "#cbd5e1";
                ctx.lineWidth = 1;
                ctx.beginPath();
                ctx.roundRect(bx, by, 14, 14, 3);
                ctx.fill();
                ctx.stroke();
                ctx.fillStyle = hasExcluded ? "#ffffff" : "#475569";
                ctx.font = "700 8px Inter, sans-serif";
                ctx.textAlign = "center";
                ctx.textBaseline = "middle";
                ctx.fillText("▼", bx + 7, by + 7.5);
                ctx.restore();
            }

            if (!valCheck.valid) {
                ctx.fillStyle = "#e11d48";
                ctx.beginPath();
                ctx.moveTo(x + w - 9, y + 1);
                ctx.lineTo(x + w - 1, y + 1);
                ctx.lineTo(x + w - 1, y + 9);
                ctx.closePath();
                ctx.fill();
            }

            if (typeof entry.cell.note === "string" && entry.cell.note) {
                ctx.fillStyle = "#18181b";
                ctx.beginPath();
                ctx.moveTo(x + w - 8, y + 1);
                ctx.lineTo(x + w - 1, y + 1);
                ctx.lineTo(x + w - 1, y + 8);
                ctx.closePath();
                ctx.fill();
            }

            // AI / Form Provenance corner indicator (top-left teal marker, v1.4.0)
            if (typeof entry.cell.updatedBy === "string" && entry.cell.updatedBy) {
                ctx.fillStyle = "#059669";
                ctx.beginPath();
                ctx.moveTo(x + 1, y + 1);
                ctx.lineTo(x + 7, y + 1);
                ctx.lineTo(x + 1, y + 7);
                ctx.closePath();
                ctx.fill();
            }
        };

        for (const entry of entries) {
            const mr = Math.max(1, Number(entry.cell.mergeRows ?? 1) || 1);
            const mc = Math.max(1, Number(entry.cell.mergeCols ?? 1) || 1);
            if (entry.row + mr - 1 < visRowStart || entry.row > visRowEnd) continue;
            if (entry.column + mc - 1 < visColStart || entry.column > visColEnd) continue;
            drawCellEntry(entry);
        }

        // Visual Row Filter dimming veil & green match stripe (only visible rows!)
        const filterQ = rowFilterText.trim().toLowerCase();
        const activeColFilterEntries = Object.entries(columnFilters).filter(([, excluded]) => excluded.length > 0);
        if (filterQ || activeColFilterEntries.length > 0) {
            for (let r = Math.max(1, visRowStart); r <= visRowEnd; r++) {
                let hasAny = false;
                let keywordMatched = !filterQ;
                for (let c = 0; c < VISIBLE_COLS; c++) {
                    const ev = evaluator.evaluateCell(r, c);
                    if (ev !== null && ev !== undefined && String(ev).trim() !== "") {
                        hasAny = true;
                        if (filterQ && String(ev).toLowerCase().includes(filterQ)) keywordMatched = true;
                    }
                }
                if (!hasAny) continue;
                let colMatched = true;
                for (const [colKey, excluded] of activeColFilterEntries) {
                    const colIdx = Number(colKey);
                    const cell = unit.getCell(r, colIdx);
                    const ev = evaluator.evaluateCell(r, colIdx);
                    const formatted = formatCellValue(ev, typeof cell.numberFormat === "string" ? cell.numberFormat : "") || "(빈 값)";
                    if (excluded.includes(formatted)) {
                        colMatched = false;
                        break;
                    }
                }
                const matched = keywordMatched && colMatched;
                const ry = rowOffsets[r];
                const rh = rowHeights[r];
                if (!matched) {
                    ctx.fillStyle = "rgba(248, 250, 252, 0.82)";
                    ctx.fillRect(ROW_HEADER_W, ry, totalWidth - ROW_HEADER_W, rh);
                } else {
                    ctx.fillStyle = "#059669";
                    ctx.fillRect(ROW_HEADER_W, ry + 2, 3, rh - 4);
                }
            }
        }

        // AI Proposal preview cells
        for (const [key, previewVal] of proposedCells) {
            const [rStr, cStr] = key.split(":");
            const r = Number(rStr);
            const c = Number(cStr);
            if (r >= VISIBLE_ROWS || c >= VISIBLE_COLS) continue;
            const x = colOffsets[c];
            const y = rowOffsets[r];
            const w = colWidths[c];
            const h = rowHeights[r];
            ctx.fillStyle = "rgba(24, 24, 27, 0.06)";
            ctx.fillRect(x + 1, y + 1, w - 2, h - 2);
            ctx.strokeStyle = "#18181b";
            ctx.setLineDash([4, 2]);
            ctx.strokeRect(x + 1.5, y + 1.5, w - 3, h - 3);
            ctx.setLineDash([]);
            ctx.fillStyle = "#18181b";
            ctx.font = "600 12px Inter, sans-serif";
            ctx.textAlign = "left";
            ctx.fillText(previewVal, x + 8, y + h / 2, w - 14);
        }

        // Multi-cell Selection Rectangle
        const sx = colOffsets[normSel.c0];
        const sy = rowOffsets[normSel.r0];
        const sw = colOffsets[normSel.c1 + 1] - sx;
        const sh = rowOffsets[normSel.r1 + 1] - sy;
        if (normSel.r0 !== normSel.r1 || normSel.c0 !== normSel.c1) {
            ctx.fillStyle = "rgba(37, 99, 235, 0.10)";
            ctx.fillRect(sx + 1, sy + 1, sw - 2, sh - 2);
            // Keep anchor cell visually crisp white/clear
            ctx.strokeStyle = "rgba(37, 99, 235, 0.45)";
            ctx.lineWidth = 1;
            ctx.strokeRect(
                colOffsets[selected.col] + 1.5,
                rowOffsets[selected.row] + 1.5,
                colWidths[selected.col] - 3,
                rowHeights[selected.row] - 3,
            );
        }

        // Outer Selection Border + AutoFill Handle
        ctx.strokeStyle = "#2563eb";
        ctx.lineWidth = 2;
        ctx.strokeRect(sx + 1, sy + 1, sw - 2, sh - 2);
        ctx.fillStyle = "#2563eb";
        ctx.fillRect(sx + sw - 5, sy + sh - 5, 7, 7);

        // Format Painter armed source cell outline (monochrome dashed border)
        if (formatPainter && formatPainter.unitId === unit.id) {
            const fpSrc = formatPainter.source;
            if (fpSrc.row < VISIBLE_ROWS && fpSrc.col < VISIBLE_COLS) {
                const fpx = colOffsets[fpSrc.col];
                const fpy = rowOffsets[fpSrc.row];
                const fpw = colWidths[fpSrc.col];
                const fph = rowHeights[fpSrc.row];
                ctx.save();
                ctx.strokeStyle = "#09090b";
                ctx.lineWidth = 2;
                ctx.setLineDash([4, 3]);
                ctx.strokeRect(fpx + 1.5, fpy + 1.5, fpw - 3, fph - 3);
                ctx.restore();
            }
        }

        // Live Multi-Agent Semantic Region Leases Overlay (e.g. range:B2:B5)
        for (const lease of activeLeases) {
            const m = /^range:([A-Za-z]+[0-9]+)(?::([A-Za-z]+[0-9]+))?$/i.exec(lease.scope.trim());
            if (!m) continue;
            const a = parseCellRef(m[1].toUpperCase());
            const b = m[2] ? parseCellRef(m[2].toUpperCase()) : a;
            if (!a || !b) continue;
            const r0 = Math.max(0, Math.min(VISIBLE_ROWS - 1, Math.min(a.row, b.row)));
            const r1 = Math.max(0, Math.min(VISIBLE_ROWS - 1, Math.max(a.row, b.row)));
            const c0 = Math.max(0, Math.min(VISIBLE_COLS - 1, Math.min(a.col, b.col)));
            const c1 = Math.max(0, Math.min(VISIBLE_COLS - 1, Math.max(a.col, b.col)));
            const lx = colOffsets[c0];
            const ly = rowOffsets[r0];
            const lw = colOffsets[c1 + 1] - lx;
            const lh = rowOffsets[r1 + 1] - ly;
            ctx.save();
            ctx.fillStyle = `${lease.color}16`;
            ctx.fillRect(lx + 1, ly + 1, lw - 2, lh - 2);
            ctx.strokeStyle = lease.color;
            ctx.lineWidth = 2;
            ctx.setLineDash([6, 3]);
            ctx.strokeRect(lx + 1.5, ly + 1.5, lw - 3, lh - 3);
            ctx.setLineDash([]);
            const label = `🤖 ${lease.actor} · ${lease.scope.replace(/^range:/i, "")}`;
            ctx.font = "600 10.5px Inter, sans-serif";
            const badgeW = Math.min(Math.max(lw, 120), ctx.measureText(label).width + 14);
            const badgeY = Math.max(COL_HEADER_H + 2, ly - 18);
            ctx.fillStyle = lease.color;
            ctx.beginPath();
            ctx.roundRect(lx, badgeY, badgeW, 17, 4);
            ctx.fill();
            ctx.fillStyle = "#ffffff";
            ctx.textAlign = "left";
            ctx.textBaseline = "middle";
            ctx.fillText(label, lx + 6, badgeY + 8.5, badgeW - 10);
            ctx.restore();
        }

        // Remote Collaborator Cell Selections (Multi-Tab Presence)
        for (const peer of sheetPeers) {
            if (!peer.cell) continue;
            const {row: pr, col: pc} = peer.cell;
            if (pr < 0 || pr >= VISIBLE_ROWS || pc < 0 || pc >= VISIBLE_COLS) continue;
            const px = colOffsets[pc];
            const py = rowOffsets[pr];
            const pw = colWidths[pc];
            const ph = rowHeights[pr];
            ctx.strokeStyle = peer.color;
            ctx.lineWidth = 2;
            ctx.strokeRect(px + 1, py + 1, pw - 2, ph - 2);
            ctx.fillStyle = peer.color;
            ctx.font = "600 10px Inter, sans-serif";
            const tagW = Math.min(pw, ctx.measureText(peer.name).width + 10);
            ctx.fillRect(px, Math.max(COL_HEADER_H, py - 15), tagW, 15);
            ctx.fillStyle = "#ffffff";
            ctx.textAlign = "left";
            ctx.textBaseline = "middle";
            ctx.fillText(peer.name, px + 5, Math.max(COL_HEADER_H, py - 15) + 7.5, tagW - 6);
        }
        ctx.strokeStyle = "#ffffff";
        ctx.lineWidth = 1;
        ctx.strokeRect(sx + sw - 5, sy + sh - 5, 7, 7);

        // AutoFill drag preview dashed rectangle
        if (fillTarget) {
            const fx = colOffsets[fillTarget.c0];
            const fy = rowOffsets[fillTarget.r0];
            const fw = colOffsets[fillTarget.c1 + 1] - fx;
            const fh = rowOffsets[fillTarget.r1 + 1] - fy;
            ctx.strokeStyle = "#059669";
            ctx.lineWidth = 2;
            ctx.setLineDash([5, 3]);
            ctx.strokeRect(fx + 1, fy + 1, fw - 2, fh - 2);
            ctx.setLineDash([]);
        }
        // Excel-style Colored Formula Reference Boxes when editing a formula
        for (const hr of formulaHighlights) {
            if (hr.start.row >= VISIBLE_ROWS || hr.start.col >= VISIBLE_COLS) continue;
            const r1 = Math.min(VISIBLE_ROWS - 1, hr.end.row);
            const c1 = Math.min(VISIBLE_COLS - 1, hr.end.col);
            const rx = colOffsets[hr.start.col];
            const ry = rowOffsets[hr.start.row];
            const rw = colOffsets[c1 + 1] - rx;
            const rh = rowOffsets[r1 + 1] - ry;
            ctx.save();
            ctx.fillStyle = `${hr.color}18`;
            ctx.fillRect(rx + 1, ry + 1, rw - 2, rh - 2);
            ctx.strokeStyle = hr.color;
            ctx.lineWidth = 2;
            ctx.setLineDash([5, 3]);
            ctx.strokeRect(rx + 1.5, ry + 1.5, rw - 3, rh - 3);
            ctx.restore();
        }

        // Frozen First Column overlay when horizontally scrolled + crisp 1.5px #a1a1aa divider line
        if (freezeFirstCol) {
            const freezeX = Math.max(0, scrollLeft);
            if (freezeX > 0) {
                ctx.fillStyle = "#ffffff";
                ctx.fillRect(freezeX + ROW_HEADER_W, gridTop, colWidths[0], gridBottom - gridTop);
                ctx.strokeStyle = "#e4e4e7";
                ctx.lineWidth = 1;
                for (let r = visRowStart; r <= visRowEnd + 1; r++) {
                    ctx.beginPath();
                    ctx.moveTo(freezeX + ROW_HEADER_W, rowOffsets[r] + 0.5);
                    ctx.lineTo(freezeX + ROW_HEADER_W + colWidths[0], rowOffsets[r] + 0.5);
                    ctx.stroke();
                }
                for (const entry of entries) {
                    if (entry.column === 0 && entry.row >= visRowStart && entry.row <= visRowEnd) {
                        drawCellEntry(entry, undefined, freezeX + ROW_HEADER_W);
                    }
                }
                // Keep selection highlight visible on frozen Col A
                if (normSel.c0 === 0) {
                    const fy = rowOffsets[normSel.r0];
                    const fh = rowOffsets[normSel.r1 + 1] - fy;
                    if (normSel.r0 !== normSel.r1 || normSel.c0 !== normSel.c1) {
                        ctx.fillStyle = "rgba(37, 99, 235, 0.10)";
                        ctx.fillRect(freezeX + ROW_HEADER_W + 1, fy + 1, colWidths[0] - 2, fh - 2);
                    }
                    ctx.strokeStyle = "#2563eb";
                    ctx.lineWidth = 2;
                    ctx.strokeRect(freezeX + ROW_HEADER_W + 1, fy + 1, colWidths[0] - 2, fh - 2);
                }
            }
            const dividerX = freezeX + ROW_HEADER_W + colWidths[0];
            ctx.strokeStyle = "#a1a1aa";
            ctx.lineWidth = 1.5;
            ctx.beginPath();
            ctx.moveTo(dividerX, scrollTop);
            ctx.lineTo(dividerX, scrollTop + vpH);
            ctx.stroke();
        }

        // Frozen Top Header Row overlay when scrolled + crisp 1.5px #a1a1aa divider line
        if (freezeTopRow) {
            const freezeY = Math.max(0, scrollTop);
            if (freezeY > 0) {
                ctx.fillStyle = "#ffffff";
                ctx.fillRect(gridLeft, freezeY + COL_HEADER_H, gridRight - gridLeft, rowHeights[0]);
                ctx.strokeStyle = "#e4e4e7";
                ctx.lineWidth = 1;
                for (let c = visColStart; c <= visColEnd + 1; c++) {
                    ctx.beginPath();
                    ctx.moveTo(colOffsets[c] + 0.5, freezeY + COL_HEADER_H);
                    ctx.lineTo(colOffsets[c] + 0.5, freezeY + COL_HEADER_H + rowHeights[0]);
                    ctx.stroke();
                }
                for (const entry of entries) {
                    if (entry.row === 0 && entry.column >= visColStart && entry.column <= visColEnd) {
                        drawCellEntry(entry, freezeY + COL_HEADER_H);
                    }
                }
                // Keep selection highlight visible on frozen Row 1
                if (normSel.r0 === 0) {
                    const fx = colOffsets[normSel.c0];
                    const fw = colOffsets[normSel.c1 + 1] - fx;
                    if (normSel.r0 !== normSel.r1 || normSel.c0 !== normSel.c1) {
                        ctx.fillStyle = "rgba(37, 99, 235, 0.10)";
                        ctx.fillRect(fx + 1, freezeY + COL_HEADER_H + 1, fw - 2, rowHeights[0] - 2);
                    }
                    ctx.strokeStyle = "#2563eb";
                    ctx.lineWidth = 2;
                    ctx.strokeRect(fx + 1, freezeY + COL_HEADER_H + 1, fw - 2, rowHeights[0] - 2);
                }
            }
            const dividerY = freezeY + COL_HEADER_H + rowHeights[0];
            ctx.strokeStyle = "#a1a1aa";
            ctx.lineWidth = 1.5;
            ctx.beginPath();
            ctx.moveTo(scrollLeft, dividerY);
            ctx.lineTo(scrollLeft + vpW, dividerY);
            ctx.stroke();
        }

        // Pinned Top-Left Corner Cell (A1) when both Row 1 & Col A are frozen and scrolled
        if (freezeTopRow && freezeFirstCol && (scrollTop > 0 || scrollLeft > 0)) {
            const cornerX = scrollLeft + ROW_HEADER_W;
            const cornerY = scrollTop + COL_HEADER_H;
            ctx.fillStyle = "#ffffff";
            ctx.fillRect(cornerX, cornerY, colWidths[0], rowHeights[0]);
            const a1Entry = entries.find(e => e.row === 0 && e.column === 0);
            if (a1Entry) {
                drawCellEntry(a1Entry, cornerY, cornerX);
            }
            if (normSel.r0 === 0 && normSel.c0 === 0) {
                if (normSel.r1 > 0 || normSel.c1 > 0) {
                    ctx.fillStyle = "rgba(37, 99, 235, 0.10)";
                    ctx.fillRect(cornerX + 1, cornerY + 1, colWidths[0] - 2, rowHeights[0] - 2);
                }
                ctx.strokeStyle = "#2563eb";
                ctx.lineWidth = 2;
                ctx.strokeRect(cornerX + 1, cornerY + 1, colWidths[0] - 2, rowHeights[0] - 2);
            }
            ctx.strokeStyle = "#a1a1aa";
            ctx.lineWidth = 1.5;
            ctx.beginPath();
            ctx.moveTo(cornerX + colWidths[0], cornerY);
            ctx.lineTo(cornerX + colWidths[0], cornerY + rowHeights[0]);
            ctx.moveTo(cornerX, cornerY + rowHeights[0]);
            ctx.lineTo(cornerX + colWidths[0], cornerY + rowHeights[0]);
            ctx.stroke();
        }

        // Always-Pinned Sticky Column Headers (A..AZ), Sticky Row Headers (1..1000) & Top-Left Corner
        ctx.fillStyle = "#f8fafc";
        ctx.fillRect(scrollLeft, scrollTop, vpW, COL_HEADER_H);
        ctx.fillRect(scrollLeft, scrollTop, ROW_HEADER_W, vpH);

        // Selected header range highlights (clipped to header strips)
        ctx.save();
        ctx.beginPath();
        ctx.rect(scrollLeft + ROW_HEADER_W, scrollTop, Math.max(0, vpW - ROW_HEADER_W), COL_HEADER_H);
        ctx.clip();
        ctx.fillStyle = "#dbeafe";
        ctx.fillRect(colOffsets[normSel.c0], scrollTop, colOffsets[normSel.c1 + 1] - colOffsets[normSel.c0], COL_HEADER_H);
        ctx.font = "600 12px Inter, sans-serif";
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";
        for (let c = visColStart; c <= visColEnd; c++) {
            const cx = colOffsets[c];
            ctx.strokeStyle = "#e2e8f0";
            ctx.lineWidth = 1;
            ctx.beginPath();
            ctx.moveTo(colOffsets[c + 1] + 0.5, scrollTop);
            ctx.lineTo(colOffsets[c + 1] + 0.5, scrollTop + COL_HEADER_H);
            ctx.stroke();
            const active = c >= normSel.c0 && c <= normSel.c1;
            ctx.fillStyle = active ? "#1d4ed8" : "#475569";
            ctx.fillText(colIndexToLabel(c), cx + colWidths[c] / 2, scrollTop + COL_HEADER_H / 2);
        }
        // Keep Col A header pinned when freezeFirstCol is active and horizontally scrolled
        if (freezeFirstCol && scrollLeft > 0) {
            const cx0 = scrollLeft + ROW_HEADER_W;
            ctx.fillStyle = normSel.c0 === 0 ? "#dbeafe" : "#f8fafc";
            ctx.fillRect(cx0, scrollTop, colWidths[0], COL_HEADER_H);
            ctx.strokeStyle = "#a1a1aa";
            ctx.lineWidth = 1.5;
            ctx.beginPath();
            ctx.moveTo(cx0 + colWidths[0], scrollTop);
            ctx.lineTo(cx0 + colWidths[0], scrollTop + COL_HEADER_H);
            ctx.stroke();
            ctx.fillStyle = normSel.c0 === 0 ? "#1d4ed8" : "#475569";
            ctx.fillText("A", cx0 + colWidths[0] / 2, scrollTop + COL_HEADER_H / 2);
        }
        ctx.restore();

        ctx.save();
        ctx.beginPath();
        ctx.rect(scrollLeft, scrollTop + COL_HEADER_H, ROW_HEADER_W, Math.max(0, vpH - COL_HEADER_H));
        ctx.clip();
        ctx.fillStyle = "#dbeafe";
        ctx.fillRect(scrollLeft, rowOffsets[normSel.r0], ROW_HEADER_W, rowOffsets[normSel.r1 + 1] - rowOffsets[normSel.r0]);
        ctx.font = "600 12px Inter, sans-serif";
        ctx.textAlign = "center";
        ctx.textBaseline = "middle";
        for (let r = visRowStart; r <= visRowEnd; r++) {
            const ry = rowOffsets[r];
            ctx.strokeStyle = "#e2e8f0";
            ctx.lineWidth = 1;
            ctx.beginPath();
            ctx.moveTo(scrollLeft, rowOffsets[r + 1] + 0.5);
            ctx.lineTo(scrollLeft + ROW_HEADER_W, rowOffsets[r + 1] + 0.5);
            ctx.stroke();
            const active = r >= normSel.r0 && r <= normSel.r1;
            ctx.fillStyle = active ? "#1d4ed8" : "#475569";
            ctx.fillText(String(r + 1), scrollLeft + ROW_HEADER_W / 2, ry + rowHeights[r] / 2);
        }
        // Keep Row 1 header pinned when freezeTopRow is active and scrolled
        if (freezeTopRow && scrollTop > 0) {
            const ry0 = scrollTop + COL_HEADER_H;
            ctx.fillStyle = normSel.r0 === 0 ? "#dbeafe" : "#f8fafc";
            ctx.fillRect(scrollLeft, ry0, ROW_HEADER_W, rowHeights[0]);
            ctx.strokeStyle = "#a1a1aa";
            ctx.lineWidth = 1.5;
            ctx.beginPath();
            ctx.moveTo(scrollLeft, ry0 + rowHeights[0]);
            ctx.lineTo(scrollLeft + ROW_HEADER_W, ry0 + rowHeights[0]);
            ctx.stroke();
            ctx.fillStyle = normSel.r0 === 0 ? "#1d4ed8" : "#475569";
            ctx.fillText("1", scrollLeft + ROW_HEADER_W / 2, ry0 + rowHeights[0] / 2);
        }
        ctx.restore();

        ctx.strokeStyle = "#cbd5e1";
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(scrollLeft, scrollTop + COL_HEADER_H + 0.5);
        ctx.lineTo(scrollLeft + vpW, scrollTop + COL_HEADER_H + 0.5);
        ctx.moveTo(scrollLeft + ROW_HEADER_W + 0.5, scrollTop);
        ctx.lineTo(scrollLeft + ROW_HEADER_W + 0.5, scrollTop + vpH);
        ctx.stroke();

        // Top-left corner square
        ctx.fillStyle = "#f1f5f9";
        ctx.fillRect(scrollLeft, scrollTop, ROW_HEADER_W, COL_HEADER_H);
        ctx.strokeStyle = "#cbd5e1";
        ctx.strokeRect(scrollLeft + 0.5, scrollTop + 0.5, ROW_HEADER_W, COL_HEADER_H);

        ctx.restore();
    }, [unit, selection, normSel, selected, version, proposedCells, evaluator, colWidths, rowHeights, colOffsets, rowOffsets, totalWidth, totalHeight, viewportBox, findRowAt, findColAt, fillTarget, formatPainter, freezeTopRow, freezeFirstCol, scrollTop, scrollLeft, rowFilterText, filterOpen, columnFilters, formulaHighlights, sheetView, sheetPeers, activeLeases]);

    // ── Cell Mutations & Bulk Formatting ─────────────────────────────────
    const commitCell = useCallback(
        (raw: string, target = selected) => {
            const trimmed = raw.trim();
            if (trimmed.startsWith("=")) {
                unit.setCell(target.row, target.col, {formula: trimmed, value: null});
            } else if (trimmed === "") {
                unit.setCell(target.row, target.col, {formula: "", value: null});
            } else {
                const cleanedNum = trimmed.replace(/,/g, "");
                const num = cleanedNum !== "" && !Number.isNaN(Number(cleanedNum)) ? Number(cleanedNum) : null;
                unit.setCell(target.row, target.col, {formula: "", value: num ?? raw});
            }
            setEditing(false);
            onSheetMutated();
        },
        [unit, selected, onSheetMutated],
    );

    const applyPatchToSelection = useCallback(
        (patch: SparseCellPatch) => {
            for (let r = normSel.r0; r <= normSel.r1; r++) {
                for (let c = normSel.c0; c <= normSel.c1; c++) {
                    unit.setCell(r, c, patch);
                }
            }
            onSheetMutated();
        },
        [unit, normSel, onSheetMutated],
    );

    const handleToggleFormatPainter = useCallback(() => {
        if (formatPainter) {
            setFormatPainter(null);
            return;
        }
        const src = unit.getCell(selected.row, selected.col);
        const captured: SparseCellPatch = {
            fill: typeof src.fill === "string" ? src.fill : "",
            textColor: typeof src.textColor === "string" ? src.textColor : "",
            bold: src.bold === true,
            italic: src.italic === true,
            underline: src.underline === true,
            strike: src.strike === true,
            align: typeof src.align === "string" ? src.align : "",
            valign: typeof src.valign === "string" ? src.valign : "",
            numberFormat: typeof src.numberFormat === "string" ? src.numberFormat : "",
            border: typeof src.border === "string" ? src.border : "",
            wrapText: src.wrapText === true,
            fontFamily: typeof src.fontFamily === "string" ? src.fontFamily : "",
        };
        setFormatPainter({
            unitId: unit.id,
            source: {row: selected.row, col: selected.col},
            style: captured,
        });
        setEditing(false);
        setOpenPopover(null);
        setSheetContextMenu(null);
        viewportRef.current?.focus({preventScroll: true});
    }, [formatPainter, unit, selected.row, selected.col]);

    const applyFormatPainterToRange = useCallback(
        (range: {r0: number; r1: number; c0: number; c1: number}) => {
            if (!formatPainter) return;
            for (let r = range.r0; r <= range.r1; r++) {
                for (let c = range.c0; c <= range.c1; c++) {
                    unit.setCell(r, c, formatPainter.style);
                }
            }
            if (formatPainter.style.wrapText === true) {
                setRowHeights(prev =>
                    prev.map((h, idx) => (idx >= range.r0 && idx <= range.r1 && h < 48 ? 52 : h)),
                );
            }
            onSheetMutated?.();
            setFormatPainter(null);
        },
        [formatPainter, unit, onSheetMutated],
    );

    const clearSelectionValues = useCallback(() => {
        applyPatchToSelection({value: null, formula: ""});
    }, [applyPatchToSelection]);

    const applyBorderPreset = useCallback(
        (preset: SheetBorderPreset) => {
            if (preset === "outer") {
                for (let r = normSel.r0; r <= normSel.r1; r++) {
                    for (let c = normSel.c0; c <= normSel.c1; c++) {
                        const edges: string[] = [];
                        if (r === normSel.r0) edges.push("t");
                        if (r === normSel.r1) edges.push("b");
                        if (c === normSel.c0) edges.push("l");
                        if (c === normSel.c1) edges.push("r");
                        unit.setCell(r, c, {border: edges.join(",")});
                    }
                }
                onSheetMutated();
                return;
            }
            applyPatchToSelection({border: preset});
        },
        [unit, normSel, applyPatchToSelection, onSheetMutated],
    );

    const handleAdjustDecimals = useCallback(
        (delta: 1 | -1) => {
            for (let r = normSel.r0; r <= normSel.r1; r++) {
                for (let c = normSel.c0; c <= normSel.c1; c++) {
                    const cur = unit.getCell(r, c);
                    const curFmt = typeof cur.numberFormat === "string" ? cur.numberFormat : "";
                    unit.setCell(r, c, {numberFormat: adjustNumberFormatDecimals(curFmt, delta)});
                }
            }
            onSheetMutated();
        },
        [unit, normSel, onSheetMutated],
    );

    const handleToggleWrapText = useCallback(() => {
        const nextWrap = !(selectedCell.wrapText === true);
        applyPatchToSelection({wrapText: nextWrap});
        if (nextWrap) {
            setRowHeights(prev =>
                prev.map((h, idx) => (idx >= normSel.r0 && idx <= normSel.r1 && h < 48 ? 52 : h)),
            );
        }
    }, [selectedCell.wrapText, applyPatchToSelection, normSel.r0, normSel.r1]);

    const handleAutoFitCol = useCallback(
        (col: number) => {
            let maxPx = 76;
            for (let r = 0; r < VISIBLE_ROWS; r++) {
                const cell = unit.getCell(r, col);
                const fmt = typeof cell.numberFormat === "string" ? cell.numberFormat : "";
                const text = formatCellValue(evaluator.evaluateCell(r, col), fmt);
                if (!text) continue;
                const est = text.length * 9.2 + 28;
                if (est > maxPx) maxPx = est;
            }
            setColWidths(prev => prev.map((w, idx) => (idx === col ? Math.min(340, Math.round(maxPx)) : w)));
        },
        [unit, evaluator],
    );

    const copySelectionTsv = useCallback(
        (cut = false) => {
            const rowsOut: string[] = [];
            for (let r = normSel.r0; r <= normSel.r1; r++) {
                const colsOut: string[] = [];
                for (let c = normSel.c0; c <= normSel.c1; c++) {
                    const cell = unit.getCell(r, c);
                    const raw = typeof cell.formula === "string" && cell.formula ? cell.formula : cell.value ?? "";
                    colsOut.push(String(raw));
                }
                rowsOut.push(colsOut.join("\t"));
            }
            void navigator.clipboard?.writeText(rowsOut.join("\n"));
            if (cut) clearSelectionValues();
        },
        [normSel, unit, clearSelectionValues],
    );

    const pasteTsvText = useCallback(
        (text: string) => {
            if (!text) return;
            const grid = parseDelimitedGrid(text);
            grid.forEach((rowVals, dr) => {
                rowVals.forEach((raw, dc) => {
                    const r = selected.row + dr;
                    const c = selected.col + dc;
                    if (r >= VISIBLE_ROWS || c >= VISIBLE_COLS) return;
                    const trimmed = raw.trim();
                    if (trimmed.startsWith("=")) {
                        unit.setCell(r, c, {formula: trimmed, value: null});
                    } else if (trimmed !== "" && !Number.isNaN(Number(trimmed.replace(/,/g, "")))) {
                        unit.setCell(r, c, {formula: "", value: Number(trimmed.replace(/,/g, ""))});
                    } else {
                        unit.setCell(r, c, {formula: "", value: raw});
                    }
                });
            });
            onSheetMutated();
        },
        [selected.row, selected.col, unit, onSheetMutated],
    );

    const applyAutoFill = useCallback(
        (base: {r0: number; r1: number; c0: number; c1: number}, target: {r0: number; r1: number; c0: number; c1: number}) => {
            const baseRows = base.r1 - base.r0 + 1;
            const baseCols = base.c1 - base.c0 + 1;
            for (let r = target.r0; r <= target.r1; r++) {
                for (let c = target.c0; c <= target.c1; c++) {
                    if (r >= base.r0 && r <= base.r1 && c >= base.c0 && c <= base.c1) continue;
                    const srcRow = base.r0 + (((r - base.r0) % baseRows) + baseRows) % baseRows;
                    const srcCol = base.c0 + (((c - base.c0) % baseCols) + baseCols) % baseCols;
                    const src = unit.getCell(srcRow, srcCol);
                    const dRow = r - srcRow;
                    const dCol = c - srcCol;
                    const stylePatch = {
                        bold: src.bold ?? false,
                        italic: src.italic ?? false,
                        fill: src.fill ?? "",
                        textColor: src.textColor ?? "",
                        align: src.align ?? "",
                        numberFormat: src.numberFormat ?? "",
                    };

                    if (typeof src.formula === "string" && src.formula.trim().startsWith("=")) {
                        unit.setCell(r, c, {
                            ...stylePatch,
                            formula: shiftFormulaReferences(src.formula, dRow, dCol),
                            value: null,
                        });
                    } else if (typeof src.value === "number" && baseRows >= 2 && c >= base.c0 && c <= base.c1) {
                        // Linear numeric series detection down columns
                        const v0 = unit.getCell(base.r0, c).value;
                        const v1 = unit.getCell(base.r0 + 1, c).value;
                        if (typeof v0 === "number" && typeof v1 === "number") {
                            const step = v1 - v0;
                            unit.setCell(r, c, {...stylePatch, formula: "", value: v0 + step * (r - base.r0)});
                        } else {
                            unit.setCell(r, c, {...stylePatch, formula: "", value: src.value});
                        }
                    } else {
                        unit.setCell(r, c, {...stylePatch, formula: "", value: src.value ?? null});
                    }
                }
            }
            setSelection({anchor: {row: target.r0, col: target.c0}, focus: {row: target.r1, col: target.c1}});
            onSheetMutated();
        },
        [unit, onSheetMutated],
    );

    const handleAutoSum = () => {
        if (normSel.r1 > normSel.r0) {
            const targetRow = Math.min(VISIBLE_ROWS - 1, normSel.r1 + 1);
            const colLabel = colIndexToLabel(normSel.c0);
            unit.setCell(targetRow, normSel.c0, {
                formula: `=SUM(${colLabel}${normSel.r0 + 1}:${colLabel}${normSel.r1 + 1})`,
                value: null,
                bold: true,
            });
            setSelection({anchor: {row: targetRow, col: normSel.c0}, focus: {row: targetRow, col: normSel.c0}});
            onSheetMutated();
            return;
        }
        // Scan upward from selected cell for contiguous numbers
        let startRow = selected.row - 1;
        while (startRow >= 0 && typeof evaluator.evaluateCell(startRow, selected.col) === "number") {
            startRow--;
        }
        startRow += 1;
        if (startRow < selected.row) {
            const colLabel = colIndexToLabel(selected.col);
            unit.setCell(selected.row, selected.col, {
                formula: `=SUM(${colLabel}${startRow + 1}:${colLabel}${selected.row})`,
                value: null,
                bold: true,
            });
            onSheetMutated();
        }
    };

    const handleSortColumn = (dir: "asc" | "desc") => {
        const col = selected.col;
        const entries = unit.readRange({row: 0, column: 0, rowCount: VISIBLE_ROWS, columnCount: VISIBLE_COLS, limit: 2000});
        let maxDataRow = 0;
        let maxDataCol = 0;
        for (const e of entries) {
            if (e.cell.value !== null && e.cell.value !== undefined && e.cell.value !== "" || e.cell.formula) {
                maxDataRow = Math.max(maxDataRow, e.row);
                maxDataCol = Math.max(maxDataCol, e.column);
            }
        }
        if (maxDataRow < 2) return;
        // Exclude summary rows containing =SUM/=AVERAGE formulas in sort range
        const sortableRows: number[] = [];
        for (let r = 1; r <= maxDataRow; r++) {
            let hasSummaryFormula = false;
            for (let c = 0; c <= maxDataCol; c++) {
                const f = String(unit.getCell(r, c).formula ?? "").toUpperCase();
                if (f.includes("SUM(") || f.includes("AVERAGE(")) hasSummaryFormula = true;
            }
            if (!hasSummaryFormula) sortableRows.push(r);
        }
        if (sortableRows.length < 2) return;

        const snapshots = sortableRows.map(r => ({
            origRow: r,
            key: evaluator.evaluateCell(r, col),
            cells: Array.from({length: maxDataCol + 1}, (_, c) => ({...unit.getCell(r, c)})),
        }));
        snapshots.sort((a, b) => {
            const av = a.key;
            const bv = b.key;
            let cmp = 0;
            if (typeof av === "number" && typeof bv === "number") cmp = av - bv;
            else cmp = String(av ?? "").localeCompare(String(bv ?? ""), "ko");
            return dir === "asc" ? cmp : -cmp;
        });

        sortableRows.forEach((rowIdx, i) => {
            const snap = snapshots[i];
            const dRow = rowIdx - snap.origRow;
            snap.cells.forEach((cellData, c) => {
                const shiftedFormula =
                    typeof cellData.formula === "string" && cellData.formula.trim().startsWith("=")
                        ? shiftFormulaReferences(cellData.formula, dRow, 0)
                        : cellData.formula ?? "";
                unit.setCell(rowIdx, c, {
                    value: cellData.value ?? null,
                    formula: shiftedFormula,
                    fill: cellData.fill ?? "",
                    textColor: cellData.textColor ?? "",
                    bold: cellData.bold ?? false,
                    italic: cellData.italic ?? false,
                    align: cellData.align ?? "",
                    numberFormat: cellData.numberFormat ?? "",
                    note: cellData.note ?? "",
                });
            });
        });
        onSheetMutated();
    };

    const handleCsvImportFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
            if (typeof reader.result !== "string") return;
            const grid = parseDelimitedGrid(reader.result, ",");
            grid.forEach((rowVals, r) => {
                rowVals.forEach((raw, c) => {
                    if (r >= VISIBLE_ROWS || c >= VISIBLE_COLS) return;
                    const trimmed = raw.trim();
                    if (trimmed.startsWith("=")) {
                        unit.setCell(r, c, {formula: trimmed, value: null});
                    } else if (trimmed !== "" && !Number.isNaN(Number(trimmed))) {
                        unit.setCell(r, c, {formula: "", value: Number(trimmed)});
                    } else {
                        unit.setCell(r, c, {formula: "", value: raw});
                    }
                });
            });
            onSheetMutated();
        };
        reader.readAsText(file, "utf-8");
        e.target.value = "";
    };

    const handleXlsxImportFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        void file.arrayBuffer().then(async buf => {
            const patches = await xlsxBytesToCellPatches(new Uint8Array(buf));
            for (const item of patches) {
                if (item.row < VISIBLE_ROWS && item.col < VISIBLE_COLS) {
                    unit.setCell(item.row, item.col, item.patch);
                }
            }
            onSheetMutated();
        });
        e.target.value = "";
    };

    const handleToggleMerge = () => {
        const anchorCell = unit.getCell(normSel.r0, normSel.c0);
        const curMr = Math.max(1, Number(anchorCell.mergeRows ?? 1) || 1);
        const curMc = Math.max(1, Number(anchorCell.mergeCols ?? 1) || 1);
        if (curMr > 1 || curMc > 1) {
            // Unmerge existing merged cell
            unit.setCell(normSel.r0, normSel.c0, {mergeRows: 1, mergeCols: 1, mergedBy: ""});
            for (let r = normSel.r0; r < normSel.r0 + curMr; r++) {
                for (let c = normSel.c0; c < normSel.c0 + curMc; c++) {
                    if (r === normSel.r0 && c === normSel.c0) continue;
                    unit.setCell(r, c, {mergedBy: ""});
                }
            }
            onSheetMutated();
            return;
        }
        if (normSel.r0 === normSel.r1 && normSel.c0 === normSel.c1) return;
        const mr = normSel.r1 - normSel.r0 + 1;
        const mc = normSel.c1 - normSel.c0 + 1;
        unit.setCell(normSel.r0, normSel.c0, {mergeRows: mr, mergeCols: mc, mergedBy: ""});
        for (let r = normSel.r0; r <= normSel.r1; r++) {
            for (let c = normSel.c0; c <= normSel.c1; c++) {
                if (r === normSel.r0 && c === normSel.c0) continue;
                unit.setCell(r, c, {mergedBy: `${normSel.r0}:${normSel.c0}`, value: null, formula: ""});
            }
        }
        setSelection({anchor: {row: normSel.r0, col: normSel.c0}, focus: {row: normSel.r0, col: normSel.c0}});
        onSheetMutated();
    };

    const handleAddSheetTab = () => {
        if (workspace) {
            const existingCount = workspaceSheetMetas?.length ?? 1;
            const nextNum = existingCount + 1;
            const nextId = `sheet-${Date.now().toString(36)}-${nextNum}`;
            const created = workspace.createUnit({
                id: nextId,
                kind: "sheet",
                title: `Sheet ${nextNum}`,
            });
            if (created instanceof SheetUnit) {
                created.setCell(0, 0, {value: "항목", bold: true, fill: "#fafafa"});
                created.setCell(0, 1, {value: "값", bold: true, fill: "#fafafa", align: "right"});
            }
            setWsTabVersion(v => v + 1);
            setEditing(false);
            setSelection({anchor: {row: 1, col: 0}, focus: {row: 1, col: 0}});
            onSheetMutated();
            if (onSelectSheet) {
                onSelectSheet(nextId);
            } else {
                setLocalWsSheetId(nextId);
            }
            return;
        }
        const nextNum = tabs.length + 1;
        const nextUnit = new SheetUnit({
            id: `${primaryUnit.id}-sheet-${nextNum}`,
            actor: primaryUnit.actor,
            rows: 1000,
            columns: 52,
        });
        nextUnit.setCell(0, 0, {value: "항목", bold: true, fill: "#fafafa"});
        nextUnit.setCell(0, 1, {value: "값", bold: true, fill: "#fafafa", align: "right"});
        setTabs(prev => [...prev, {id: nextUnit.id, name: `Sheet ${nextNum}`, unit: nextUnit}]);
        setActiveTabIdx(tabs.length);
        setSelection({anchor: {row: 1, col: 0}, focus: {row: 1, col: 0}});
        onSheetMutated();
    };

    // ── Canvas Pointer Interactions (Virtualized Viewport -> World Coords) ──
    const getCanvasLocal = (e: {clientX: number; clientY: number}) => {
        const rect = canvasRef.current!.getBoundingClientRect();
        const localX = e.clientX - rect.left;
        const localY = e.clientY - rect.top;
        const x =
            localX <= ROW_HEADER_W || (freezeFirstCol && localX <= ROW_HEADER_W + colWidths[0])
                ? localX
                : localX + scrollLeft;
        const y =
            localY <= COL_HEADER_H || (freezeTopRow && localY <= COL_HEADER_H + rowHeights[0])
                ? localY
                : localY + scrollTop;
        return {x, y};
    };

    const handleCanvasPointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
        if (e.button !== 0) return;
        const {x, y} = getCanvasLocal(e);

        // 0. Point-and-Click / Drag Range Formula Builder when typing a formula (=...)
        if (x > ROW_HEADER_W && y > COL_HEADER_H) {
            const targetMode: "inline" | "bar" | null =
                editing && draft.trim().startsWith("=")
                    ? "inline"
                    : formulaFocused && formulaInput.trim().startsWith("=")
                      ? "bar"
                      : null;
            if (targetMode) {
                const baseText = targetMode === "inline" ? draft : formulaInput;
                if (/[=(,+\-*/&<>^]\s*$/.test(baseText)) {
                    e.preventDefault();
                    formulaBlurGuardRef.current = true;
                    const col = findColAt(x);
                    const row = findRowAt(y);
                    const ref = `${colIndexToLabel(col)}${row + 1}`;
                    const nextVal = `${baseText}${ref}`;
                    if (targetMode === "inline") setDraft(nextVal);
                    else setFormulaInput(nextVal);
                    dragStateRef.current = {kind: "formula-ref", anchor: {row, col}, prefix: baseText, target: targetMode};
                    e.currentTarget.setPointerCapture(e.pointerId);
                    return;
                }
            }
        }

        viewportRef.current?.focus({preventScroll: true});
        setOpenPopover(null);
        setSheetContextMenu(null);

        // 1. Column header border resize?
        if (y <= COL_HEADER_H && x > ROW_HEADER_W) {
            for (let c = 0; c < VISIBLE_COLS; c++) {
                if (Math.abs(x - colOffsets[c + 1]) <= 5) {
                    dragStateRef.current = {kind: "resize-col", col: c, startX: e.clientX, startW: colWidths[c]};
                    e.currentTarget.setPointerCapture(e.pointerId);
                    return;
                }
            }
            // Select entire column
            const col = findColAt(x);
            setSelection({anchor: {row: 0, col}, focus: {row: VISIBLE_ROWS - 1, col}});
            setEditing(false);
            return;
        }

        // 2. Row header border resize?
        if (x <= ROW_HEADER_W && y > COL_HEADER_H) {
            for (let r = 0; r < VISIBLE_ROWS; r++) {
                if (Math.abs(y - rowOffsets[r + 1]) <= 5) {
                    dragStateRef.current = {kind: "resize-row", row: r, startY: e.clientY, startH: rowHeights[r]};
                    e.currentTarget.setPointerCapture(e.pointerId);
                    return;
                }
            }
            const row = findRowAt(y);
            setSelection({anchor: {row, col: 0}, focus: {row, col: VISIBLE_COLS - 1}});
            setEditing(false);
            return;
        }

        if (x <= ROW_HEADER_W || y <= COL_HEADER_H) return;

        // 2.5. Format Painter armed: click or drag target range to apply captured styles
        if (formatPainter) {
            const col = findColAt(x);
            const row = findRowAt(y);
            setEditing(false);
            setOpenColFilter(null);
            setDropdownCell(null);
            if (e.shiftKey) {
                const nextSel: SelectionRange = {anchor: selection.anchor, focus: {row, col}};
                setSelection(nextSel);
                applyFormatPainterToRange(normalizeRange(nextSel));
            } else {
                setSelection({anchor: {row, col}, focus: {row, col}});
                dragStateRef.current = {kind: "format-paint", anchor: {row, col}, focus: {row, col}};
                e.currentTarget.setPointerCapture(e.pointerId);
            }
            return;
        }

        // 3. AutoFill handle hit?
        const handleX = colOffsets[normSel.c1 + 1];
        const handleY = rowOffsets[normSel.r1 + 1];
        if (Math.abs(x - handleX) <= 8 && Math.abs(y - handleY) <= 8) {
            dragStateRef.current = {kind: "fill", base: {...normSel}};
            setFillTarget({...normSel});
            e.currentTarget.setPointerCapture(e.pointerId);
            return;
        }

        // 4. Cell selection / Row 0 Column Filter Popover / Data Validation checkbox & dropdown picker
        const col = findColAt(x);
        const row = findRowAt(y);
        setEditing(false);

        if (filterOpen && row === 0 && x >= colOffsets[col + 1] - 24) {
            setSelection({anchor: {row: 0, col}, focus: {row: 0, col}});
            setColFilterSearch("");
            setOpenColFilter(prev =>
                prev && prev.col === col
                    ? null
                    : {
                          col,
                          left: Math.max(
                              ROW_HEADER_W,
                              freezeFirstCol && col === 0 ? scrollLeft + ROW_HEADER_W : colOffsets[col],
                          ),
                          top: (freezeTopRow ? scrollTop + COL_HEADER_H + rowHeights[0] : rowOffsets[1]) + 2,
                      },
            );
            setDropdownCell(null);
            return;
        }
        setOpenColFilter(null);
        const clickedCell = unit.getCell(row, col);
        const clickedRule = parseValidationRule(clickedCell.validation);
        if (clickedRule?.type === "checkbox" && !e.shiftKey) {
            const cur = evaluator.evaluateCell(row, col);
            const nextVal = !(cur === true || String(cur ?? "").toLowerCase() === "true");
            unit.setCell(row, col, {value: nextVal, formula: ""});
            setSelection({anchor: {row, col}, focus: {row, col}});
            setDropdownCell(null);
            onSheetMutated();
            return;
        }
        if (clickedRule?.type === "list" && !e.shiftKey) {
            const onCaret = x >= colOffsets[col + 1] - 24;
            const alreadySelected = selected.row === row && selected.col === col;
            if (onCaret || alreadySelected) {
                setSelection({anchor: {row, col}, focus: {row, col}});
                setDropdownCell(prev =>
                    prev && prev.row === row && prev.col === col ? null : {row, col, options: clickedRule.options},
                );
                return;
            }
        }
        setDropdownCell(null);
        if (e.shiftKey) {
            setSelection(prev => ({anchor: prev.anchor, focus: {row, col}}));
        } else {
            setSelection({anchor: {row, col}, focus: {row, col}});
            dragStateRef.current = {kind: "select"};
            e.currentTarget.setPointerCapture(e.pointerId);
        }
    };

    const handleCanvasPointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
        const drag = dragStateRef.current;
        if (drag) {
            if (drag.kind === "resize-col") {
                const nextW = Math.max(54, Math.min(420, Math.round(drag.startW + (e.clientX - drag.startX))));
                setColWidths(prev => prev.map((w, idx) => (idx === drag.col ? nextW : w)));
                return;
            }
            if (drag.kind === "resize-row") {
                const nextH = Math.max(22, Math.min(120, Math.round(drag.startH + (e.clientY - drag.startY))));
                setRowHeights(prev => prev.map((h, idx) => (idx === drag.row ? nextH : h)));
                return;
            }
            const {x, y} = getCanvasLocal(e);
            const row = findRowAt(y);
            const col = findColAt(x);
            if (drag.kind === "formula-ref") {
                const rangeStr = formatRangeRef({anchor: drag.anchor, focus: {row, col}});
                const nextVal = `${drag.prefix}${rangeStr}`;
                if (drag.target === "inline") setDraft(nextVal);
                else setFormulaInput(nextVal);
                return;
            }
            if (drag.kind === "format-paint") {
                drag.focus = {row, col};
                setSelection(prev =>
                    prev.focus.row === row && prev.focus.col === col ? prev : {anchor: drag.anchor, focus: {row, col}},
                );
            } else if (drag.kind === "select") {
                setSelection(prev =>
                    prev.focus.row === row && prev.focus.col === col ? prev : {anchor: prev.anchor, focus: {row, col}},
                );
            } else if (drag.kind === "fill") {
                const b = drag.base;
                const dRow = row > b.r1 ? row - b.r1 : row < b.r0 ? b.r0 - row : 0;
                const dCol = col > b.c1 ? col - b.c1 : col < b.c0 ? b.c0 - col : 0;
                if (dRow >= dCol) {
                    setFillTarget({r0: Math.min(b.r0, row), r1: Math.max(b.r1, row), c0: b.c0, c1: b.c1});
                } else {
                    setFillTarget({r0: b.r0, r1: b.r1, c0: Math.min(b.c0, col), c1: Math.max(b.c1, col)});
                }
            }
            return;
        }

        // Hover cursor hints
        const {x, y} = getCanvasLocal(e);
        if (y <= COL_HEADER_H && x > ROW_HEADER_W) {
            const onEdge = colOffsets.slice(1).some(edge => Math.abs(x - edge) <= 5);
            setHoverCursor(onEdge ? "col-resize" : "cell");
            return;
        }
        if (x <= ROW_HEADER_W && y > COL_HEADER_H) {
            const onEdge = rowOffsets.slice(1).some(edge => Math.abs(y - edge) <= 5);
            setHoverCursor(onEdge ? "row-resize" : "cell");
            return;
        }
        const handleX = colOffsets[normSel.c1 + 1];
        const handleY = rowOffsets[normSel.r1 + 1];
        if (Math.abs(x - handleX) <= 8 && Math.abs(y - handleY) <= 8) {
            setHoverCursor("crosshair");
            return;
        }
        setHoverCursor("cell");
    };

    const handleCanvasPointerUp = () => {
        const drag = dragStateRef.current;
        dragStateRef.current = null;
        if (drag?.kind === "formula-ref") {
            setTimeout(() => {
                formulaBlurGuardRef.current = false;
                if (drag.target === "inline") inlineEditorRef.current?.focus();
                else formulaInputRef.current?.focus();
            }, 0);
            return;
        }
        if (drag?.kind === "format-paint") {
            applyFormatPainterToRange(normalizeRange({anchor: drag.anchor, focus: drag.focus}));
            return;
        }
        if (drag?.kind === "fill" && fillTarget) {
            applyAutoFill(drag.base, fillTarget);
            setFillTarget(null);
        }
    };

    const [mdCopied, setMdCopied] = useState(false);

    const handleCopyMarkdownTable = () => {
        const useSel = normSel.r1 > normSel.r0 || normSel.c1 > normSel.c0;
        const r0 = useSel ? normSel.r0 : 0;
        const r1 = useSel ? normSel.r1 : 5;
        const c0 = useSel ? normSel.c0 : 0;
        const c1 = useSel ? normSel.c1 : 3;
        const rowsOut: string[][] = [];
        for (let r = r0; r <= r1; r++) {
            const cols: string[] = [];
            for (let c = c0; c <= c1; c++) {
                const cell = unit.getCell(r, c);
                const fmt = (typeof cell.numberFormat === "string" ? cell.numberFormat : "general") as NumberFormatPreset;
                const val = evaluator.evaluateCell(r, c);
                cols.push(formatCellValue(val, fmt).replace(/\|/g, "\\|"));
            }
            if (cols.some(Boolean)) rowsOut.push(cols);
        }
        if (rowsOut.length === 0) return;
        const header = `| ${rowsOut[0].join(" | ")} |`;
        const sep = `| ${rowsOut[0].map(() => "---").join(" | ")} |`;
        const body = rowsOut.slice(1).map(r => `| ${r.join(" | ")} |`);
        const md = [header, sep, ...body].join("\n");
        void navigator.clipboard?.writeText(md);
        setMdCopied(true);
        setTimeout(() => setMdCopied(false), 1800);
    };

    const handleCanvasDoubleClick = (e?: React.MouseEvent<HTMLCanvasElement>) => {
        if (e) {
            const {x, y} = getCanvasLocal(e);
            // Double-click column header border -> Auto-Fit column width to content!
            if (y <= COL_HEADER_H && x > ROW_HEADER_W) {
                for (let c = 0; c < VISIBLE_COLS; c++) {
                    if (Math.abs(x - colOffsets[c + 1]) <= 6) {
                        let maxPx = 76;
                        for (let r = 0; r < VISIBLE_ROWS; r++) {
                            const cell = unit.getCell(r, c);
                            const fmt = (typeof cell.numberFormat === "string" ? cell.numberFormat : "general") as NumberFormatPreset;
                            const text = formatCellValue(evaluator.evaluateCell(r, c), fmt);
                            if (!text) continue;
                            const est = text.length * 9.2 + 28;
                            if (est > maxPx) maxPx = est;
                        }
                        setColWidths(prev => prev.map((w, idx) => (idx === c ? Math.min(340, Math.round(maxPx)) : w)));
                        return;
                    }
                }
                return;
            }
        }
        const rawFormula = typeof selectedCell.formula === "string" && selectedCell.formula ? selectedCell.formula : null;
        const val = selectedCell.value;
        setDraft(rawFormula ?? (val === null || val === undefined ? "" : String(val)));
        setEditing(true);
    };

    // ── Grid Keyboard Navigation & TSV Copy/Paste ────────────────────────
    const handleGridKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
        if (editing) return;
        const mod = e.metaKey || e.ctrlKey;

        if (mod && e.key.toLowerCase() === "f") {
            e.preventDefault();
            setSearchOpen(true);
            setTimeout(() => searchInputRef.current?.focus(), 0);
            return;
        }
        if (mod && e.key.toLowerCase() === "h") {
            e.preventDefault();
            setSearchOpen(true);
            setReplaceOpen(true);
            setTimeout(() => searchInputRef.current?.focus(), 0);
            return;
        }
        if (mod && e.key.toLowerCase() === "x") {
            e.preventDefault();
            copySelectionTsv(true);
            return;
        }
        if (mod && e.key.toLowerCase() === "z") {
            e.preventDefault();
            if (e.shiftKey) unit.redo();
            else unit.undo();
            onSheetMutated();
            return;
        }
        if (mod && e.key.toLowerCase() === "b") {
            e.preventDefault();
            applyPatchToSelection({bold: !(selectedCell.bold === true)});
            return;
        }
        if (mod && e.key.toLowerCase() === "i") {
            e.preventDefault();
            applyPatchToSelection({italic: !(selectedCell.italic === true)});
            return;
        }
        if (mod && e.key.toLowerCase() === "c") {
            e.preventDefault();
            const rowsOut: string[] = [];
            for (let r = normSel.r0; r <= normSel.r1; r++) {
                const colsOut: string[] = [];
                for (let c = normSel.c0; c <= normSel.c1; c++) {
                    const cell = unit.getCell(r, c);
                    const raw = typeof cell.formula === "string" && cell.formula ? cell.formula : cell.value ?? "";
                    colsOut.push(String(raw));
                }
                rowsOut.push(colsOut.join("\t"));
            }
            void navigator.clipboard?.writeText(rowsOut.join("\n"));
            return;
        }

        if (e.key === "Delete" || e.key === "Backspace") {
            e.preventDefault();
            clearSelectionValues();
            return;
        }

        if (e.key === "Enter") {
            e.preventDefault();
            handleCanvasDoubleClick();
            return;
        }

        const move = (dr: number, dc: number) => {
            e.preventDefault();
            if (e.shiftKey) {
                setSelection(prev => ({
                    anchor: prev.anchor,
                    focus: {
                        row: Math.max(0, Math.min(VISIBLE_ROWS - 1, prev.focus.row + dr)),
                        col: Math.max(0, Math.min(VISIBLE_COLS - 1, prev.focus.col + dc)),
                    },
                }));
            } else {
                const nr = Math.max(0, Math.min(VISIBLE_ROWS - 1, selected.row + dr));
                const nc = Math.max(0, Math.min(VISIBLE_COLS - 1, selected.col + dc));
                setSelection({anchor: {row: nr, col: nc}, focus: {row: nr, col: nc}});
            }
        };

        if (e.key === "ArrowUp") return move(-1, 0);
        if (e.key === "ArrowDown") return move(1, 0);
        if (e.key === "ArrowLeft") return move(0, -1);
        if (e.key === "ArrowRight") return move(0, 1);
        if (e.key === "Tab") return move(0, e.shiftKey ? -1 : 1);

        // Instant type-to-edit on printable key
        if (!mod && !e.altKey && e.key.length === 1) {
            e.preventDefault();
            setDraft(e.key);
            setEditing(true);
        }
    };

    const handleGridPaste = (e: React.ClipboardEvent<HTMLDivElement>) => {
        if (editing) return;
        const text = e.clipboardData?.getData("text/plain");
        if (!text) return;
        e.preventDefault();
        const grid = parseDelimitedGrid(text);
        grid.forEach((rowVals, dr) => {
            rowVals.forEach((raw, dc) => {
                const r = selected.row + dr;
                const c = selected.col + dc;
                if (r >= VISIBLE_ROWS || c >= VISIBLE_COLS) return;
                const trimmed = raw.trim();
                if (trimmed.startsWith("=")) {
                    unit.setCell(r, c, {formula: trimmed, value: null});
                } else if (trimmed !== "" && !Number.isNaN(Number(trimmed.replace(/,/g, "")))) {
                    unit.setCell(r, c, {formula: "", value: Number(trimmed.replace(/,/g, ""))});
                } else {
                    unit.setCell(r, c, {formula: "", value: raw});
                }
            });
        });
        setSelection({
            anchor: selected,
            focus: {
                row: Math.min(VISIBLE_ROWS - 1, selected.row + grid.length - 1),
                col: Math.min(VISIBLE_COLS - 1, selected.col + Math.max(0, (grid[0]?.length ?? 1) - 1)),
            },
        });
        onSheetMutated();
    };

    const activeFmt = typeof selectedCell.numberFormat === "string" ? selectedCell.numberFormat : "";
    const activeAlign = typeof selectedCell.align === "string" ? selectedCell.align : "";
    const activeCond = typeof selectedCell.condFormat === "string" ? selectedCell.condFormat : "";
    const isMergedActive = (Number(selectedCell.mergeRows ?? 1) || 1) > 1 || (Number(selectedCell.mergeCols ?? 1) || 1) > 1;
    const maxChartVal = Math.max(1, ...chartData.map(d => Math.abs(d.value)));

    const barAcToken = useMemo(
        () => (formulaFocused && !acDismissed ? getFormulaAutocompleteToken(formulaInput, formulaCaret) : null),
        [formulaFocused, acDismissed, formulaInput, formulaCaret],
    );

    const formulaAutocomplete = useMemo(
        () => (barAcToken ? filterFormulaCatalog(barAcToken.prefix) : []),
        [barAcToken],
    );

    const inlineAcToken = useMemo(
        () => (editing && !acDismissed ? getFormulaAutocompleteToken(draft, inlineCaret) : null),
        [editing, acDismissed, draft, inlineCaret],
    );

    const inlineAutocomplete = useMemo(
        () => (inlineAcToken ? filterFormulaCatalog(inlineAcToken.prefix) : []),
        [inlineAcToken],
    );

    const applyFormulaAutocomplete = useCallback(
        (fnName: string) => {
            const tok = getFormulaAutocompleteToken(formulaInput, formulaCaret);
            if (!tok) return;
            const next = `${formulaInput.slice(0, tok.start)}${fnName}(${formulaInput.slice(tok.end)}`;
            const nextCaret = tok.start + fnName.length + 1;
            formulaBlurGuardRef.current = true;
            setFormulaInput(next);
            setFormulaCaret(nextCaret);
            setAcIdx(0);
            setAcDismissed(false);
            requestAnimationFrame(() => {
                formulaBlurGuardRef.current = false;
                const el = formulaInputRef.current;
                if (el) {
                    el.focus();
                    el.setSelectionRange(nextCaret, nextCaret);
                }
            });
        },
        [formulaInput, formulaCaret],
    );

    const applyInlineAutocomplete = useCallback(
        (fnName: string) => {
            const tok = getFormulaAutocompleteToken(draft, inlineCaret);
            if (!tok) return;
            const next = `${draft.slice(0, tok.start)}${fnName}(${draft.slice(tok.end)}`;
            const nextCaret = tok.start + fnName.length + 1;
            formulaBlurGuardRef.current = true;
            setDraft(next);
            setInlineCaret(nextCaret);
            setAcIdx(0);
            setAcDismissed(false);
            requestAnimationFrame(() => {
                formulaBlurGuardRef.current = false;
                const el = inlineEditorRef.current;
                if (el) {
                    el.focus();
                    el.setSelectionRange(nextCaret, nextCaret);
                }
            });
        },
        [draft, inlineCaret],
    );

    const renderFormulaAutocompletePopup = (
        matches: typeof FORMULA_CATALOG,
        prefix: string,
        onSelect: (fnName: string) => void,
        posStyle: React.CSSProperties,
    ) => {
        if (matches.length === 0) return null;
        const activeIndex = ((acIdx % matches.length) + matches.length) % matches.length;
        const upperPrefix = prefix.toUpperCase();
        return (
            <div
                className="no-print"
                role="listbox"
                aria-label="수식 함수 자동완성"
                style={{
                    position: "absolute",
                    ...posStyle,
                    width: 424,
                    maxWidth: "min(424px, 86vw)",
                    background: "#ffffff",
                    border: "1px solid #e4e4e7",
                    borderRadius: 8,
                    boxShadow: "0 10px 28px rgba(9, 9, 11, 0.08)",
                    zIndex: 8700,
                    overflow: "hidden",
                }}
                onMouseDown={e => e.preventDefault()}
                onPointerDown={e => e.stopPropagation()}
            >
                <div
                    style={{
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        padding: "5px 10px",
                        background: "#fafafa",
                        borderBottom: "1px solid #e4e4e7",
                        fontSize: 10.5,
                        color: "#71717a",
                    }}
                >
                    <span>
                        함수 자동완성 · <strong style={{color: "#09090b"}}>{matches.length}</strong>개{" "}
                        <span style={{color: "#a1a1aa"}}>({FORMULA_CATALOG.length} 지원)</span>
                    </span>
                    <span style={{fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace", fontSize: 10, color: "#71717a"}}>
                        ↑↓ 선택 · Tab/↵ 삽입 · Esc
                    </span>
                </div>
                <div
                    style={{
                        maxHeight: 256,
                        overflowY: "auto",
                        padding: 4,
                        display: "flex",
                        flexDirection: "column",
                        gap: 2,
                    }}
                >
                    {matches.map((fn, idx) => {
                        const isActive = idx === activeIndex;
                        const matchLen = fn.name.startsWith(upperPrefix) ? upperPrefix.length : 0;
                        return (
                            <button
                                key={fn.name}
                                type="button"
                                role="option"
                                aria-selected={isActive}
                                onMouseEnter={() => setAcIdx(idx)}
                                onMouseDown={e => {
                                    e.preventDefault();
                                    e.stopPropagation();
                                    onSelect(fn.name);
                                }}
                                style={{
                                    display: "flex",
                                    flexDirection: "column",
                                    gap: 2,
                                    width: "100%",
                                    textAlign: "left",
                                    border: "none",
                                    borderRadius: 6,
                                    padding: "6px 8px",
                                    cursor: "pointer",
                                    background: isActive ? "#09090b" : "transparent",
                                    color: isActive ? "#ffffff" : "#09090b",
                                }}
                            >
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "baseline",
                                        justifyContent: "space-between",
                                        gap: 10,
                                        width: "100%",
                                    }}
                                >
                                    <span
                                        style={{
                                            fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace",
                                            fontSize: 12,
                                            fontWeight: 700,
                                            letterSpacing: "0.01em",
                                            flexShrink: 0,
                                        }}
                                    >
                                        <span style={{textDecoration: matchLen > 0 ? "underline" : "none", textUnderlineOffset: 2}}>
                                            {fn.name.slice(0, matchLen)}
                                        </span>
                                        {fn.name.slice(matchLen)}
                                    </span>
                                    <span
                                        style={{
                                            fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace",
                                            fontSize: 10.5,
                                            color: isActive ? "#d4d4d8" : "#52525b",
                                            overflow: "hidden",
                                            textOverflow: "ellipsis",
                                            whiteSpace: "nowrap",
                                        }}
                                    >
                                        {fn.signature}
                                    </span>
                                </div>
                                <div
                                    style={{
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "space-between",
                                        gap: 10,
                                        width: "100%",
                                        fontSize: 11,
                                    }}
                                >
                                    <span
                                        style={{
                                            color: isActive ? "#e4e4e7" : "#3f3f46",
                                            overflow: "hidden",
                                            textOverflow: "ellipsis",
                                            whiteSpace: "nowrap",
                                        }}
                                    >
                                        {fn.descKo}
                                    </span>
                                    <span
                                        style={{
                                            fontSize: 10,
                                            color: isActive ? "#a1a1aa" : "#71717a",
                                            overflow: "hidden",
                                            textOverflow: "ellipsis",
                                            whiteSpace: "nowrap",
                                            flexShrink: 1,
                                        }}
                                    >
                                        {fn.descEn}
                                    </span>
                                </div>
                            </button>
                        );
                    })}
                </div>
            </div>
        );
    };

    const searchMatches = useMemo(() => {
        const q = searchQuery.trim().toLowerCase();
        if (!q) return [];
        const matches: CellCoord[] = [];
        const entries = unit.readRange({row: 0, column: 0, rowCount: VISIBLE_ROWS, columnCount: VISIBLE_COLS, limit: 15_000});
        for (const e of entries) {
            const rawFormula = typeof e.cell.formula === "string" ? e.cell.formula : "";
            const ev = evaluator.evaluateCell(e.row, e.column);
            const hay = `${rawFormula} ${ev ?? ""}`.toLowerCase();
            if (hay.includes(q)) matches.push({row: e.row, col: e.column});
        }
        return matches;
    }, [searchQuery, unit, evaluator]);

    const jumpToSearchMatch = (delta: number) => {
        if (searchMatches.length === 0) return;
        const nextIdx = (searchMatchIdx + delta + searchMatches.length) % searchMatches.length;
        setSearchMatchIdx(nextIdx);
        const target = searchMatches[nextIdx];
        setSelection({anchor: target, focus: target});
    };

    const replaceInCell = (r: number, c: number, findStr: string, repStr: string): boolean => {
        if (!findStr) return false;
        const cell = unit.getCell(r, c);
        const escaped = findStr.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        const re = new RegExp(escaped, "gi");
        if (typeof cell.formula === "string" && cell.formula && re.test(cell.formula)) {
            const nextFormula = cell.formula.replace(re, repStr);
            unit.setCell(r, c, {formula: nextFormula, value: null});
            return true;
        }
        if (cell.value !== null && cell.value !== undefined) {
            const raw = String(cell.value);
            if (re.test(raw)) {
                const nextStr = raw.replace(re, repStr);
                const asNum = nextStr.trim() !== "" && !Number.isNaN(Number(nextStr)) ? Number(nextStr) : null;
                unit.setCell(r, c, {formula: "", value: asNum ?? nextStr});
                return true;
            }
        }
        return false;
    };

    const handleReplaceCurrent = () => {
        const q = searchQuery.trim();
        if (!q || searchMatches.length === 0) return;
        const target = searchMatches[searchMatchIdx % searchMatches.length];
        if (replaceInCell(target.row, target.col, q, replaceQuery)) {
            onSheetMutated();
        }
    };

    const handleReplaceAll = () => {
        const q = searchQuery.trim();
        if (!q || searchMatches.length === 0) return;
        let count = 0;
        for (const m of searchMatches) {
            if (replaceInCell(m.row, m.col, q, replaceQuery)) count++;
        }
        if (count > 0) onSheetMutated();
    };

    const handleCanvasContextMenu = (e: React.MouseEvent<HTMLCanvasElement>) => {
        e.preventDefault();
        const {x, y} = getCanvasLocal(e);
        setOpenPopover(null);
        setOpenColFilter(null);
        setDropdownCell(null);
        if (y <= COL_HEADER_H && x > ROW_HEADER_W) {
            const col = findColAt(x);
            setSelection({anchor: {row: 0, col}, focus: {row: VISIBLE_ROWS - 1, col}});
            setSheetContextMenu({clientX: e.clientX, clientY: e.clientY, target: "col", row: 0, col});
            return;
        }
        if (x <= ROW_HEADER_W && y > COL_HEADER_H) {
            const row = findRowAt(y);
            setSelection({anchor: {row, col: 0}, focus: {row, col: VISIBLE_COLS - 1}});
            setSheetContextMenu({clientX: e.clientX, clientY: e.clientY, target: "row", row, col: 0});
            return;
        }
        if (x > ROW_HEADER_W && y > COL_HEADER_H) {
            const col = findColAt(x);
            const row = findRowAt(y);
            const insideSel =
                row >= normSel.r0 && row <= normSel.r1 && col >= normSel.c0 && col <= normSel.c1;
            if (!insideSel) setSelection({anchor: {row, col}, focus: {row, col}});
            setSheetContextMenu({clientX: e.clientX, clientY: e.clientY, target: "cell", row, col});
        }
    };

    const openColFilterValues = useMemo(() => {
        if (!openColFilter) return [];
        const col = openColFilter.col;
        const counts = new Map<string, number>();
        for (let r = 1; r < VISIBLE_ROWS; r++) {
            let rowHasData = false;
            for (let c = 0; c < Math.min(10, VISIBLE_COLS); c++) {
                const v = evaluator.evaluateCell(r, c);
                if (v !== null && v !== undefined && String(v).trim() !== "") {
                    rowHasData = true;
                    break;
                }
            }
            if (!rowHasData) continue;
            const cell = unit.getCell(r, col);
            const ev = evaluator.evaluateCell(r, col);
            const label = formatCellValue(ev, typeof cell.numberFormat === "string" ? cell.numberFormat : "") || "(빈 값)";
            counts.set(label, (counts.get(label) ?? 0) + 1);
        }
        return [...counts.entries()].sort((a, b) => a[0].localeCompare(b[0], "ko"));
    }, [openColFilter, unit, evaluator, version]);

    const pivotSummary = useMemo(
        () => computePivotSummary(unit, {groupByCol: pivotGroupCol, valueCol: pivotValueCol}),
        [unit, version, pivotGroupCol, pivotValueCol],
    );

    const kanbanModel = useMemo(() => {
        const lanesOrder: string[] = [];
        const pushLane = (name: string) => {
            if (name && !lanesOrder.includes(name)) lanesOrder.push(name);
        };
        const cards: Array<{
            row: number;
            title: string;
            metric: string;
            subMetric: string;
            lane: string;
        }> = [];
        for (let r = 1; r < VISIBLE_ROWS; r++) {
            const titleRaw = evaluator.evaluateCell(r, 0);
            const title = titleRaw !== null && titleRaw !== undefined ? String(titleRaw).trim() : "";
            if (!title) continue;
            if (/^(합계|평균|총계|소계|total|average|sum)(\s|\(|$)/i.test(title)) continue;
            const grpCell = unit.getCell(r, kanbanGroupCol);
            const rule = parseValidationRule(grpCell.validation);
            if (rule?.type === "list") {
                for (const opt of rule.options) pushLane(opt);
            }
            const laneRaw = evaluator.evaluateCell(r, kanbanGroupCol);
            const lane = laneRaw !== null && laneRaw !== undefined && String(laneRaw).trim() ? String(laneRaw).trim() : "미분류";
            pushLane(lane);

            const metricCell = unit.getCell(r, 1);
            const metricVal = evaluator.evaluateCell(r, 1);
            const metricFmt = typeof metricCell.numberFormat === "string" ? metricCell.numberFormat : "";
            const subCell = unit.getCell(r, 2);
            const subVal = evaluator.evaluateCell(r, 2);
            const subFmt = typeof subCell.numberFormat === "string" ? subCell.numberFormat : "";
            cards.push({
                row: r,
                title,
                metric: formatCellValue(metricVal, metricFmt),
                subMetric: formatCellValue(subVal, subFmt),
                lane,
            });
        }
        if (lanesOrder.length === 0) lanesOrder.push("초과 달성", "진행 중", "미달");
        const groupHeaderRaw = evaluator.evaluateCell(0, kanbanGroupCol);
        const groupHeader = groupHeaderRaw ? String(groupHeaderRaw) : `${colIndexToLabel(kanbanGroupCol)}열`;
        return {lanes: lanesOrder, cards, groupHeader};
    }, [unit, version, evaluator, kanbanGroupCol]);

    const handleMoveKanbanCard = (row: number, targetLane: string) => {
        const curCell = unit.getCell(row, kanbanGroupCol);
        const toneColor = targetLane.includes("초과") || targetLane.includes("완료")
            ? "#059669"
            : targetLane.includes("진행")
              ? "#d97706"
              : "#dc2626";
        unit.setCell(row, kanbanGroupCol, {
            formula: "",
            value: targetLane,
            textColor: toneColor,
            validation: typeof curCell.validation === "string" && curCell.validation ? curCell.validation : "list:초과 달성|진행 중|미달",
        });
        onSheetMutated();
    };

    const handleAddKanbanCard = (targetLane: string) => {
        let insertRow = 1;
        for (let r = 1; r < VISIBLE_ROWS; r++) {
            const v = evaluator.evaluateCell(r, 0);
            if (v === null || v === undefined || String(v).trim() === "") {
                insertRow = r;
                break;
            }
        }
        unit.setCell(insertRow, 0, {value: `신규 항목 #${insertRow}`});
        unit.setCell(insertRow, 1, {value: 25000000, numberFormat: "currency", condFormat: "databar"});
        unit.setCell(insertRow, 3, {
            value: targetLane,
            align: "center",
            validation: "list:초과 달성|진행 중|미달",
            textColor: targetLane.includes("초과") ? "#059669" : targetLane.includes("진행") ? "#d97706" : "#dc2626",
        });
        onSheetMutated();
    };

    const handleMaterializePivotSheet = () => {
        const nextIdx = tabs.length + 1;
        const nextId = `${primaryUnit.id}-pivot-${nextIdx}`;
        const newSheet = new SheetUnit({id: nextId, actor: primaryUnit.actor});
        newSheet.setCell(0, 0, {value: pivotSummary.groupByLabel, bold: true, fill: "#f1f5f9"});
        newSheet.setCell(0, 1, {value: "항목 수", bold: true, fill: "#f1f5f9", align: "right"});
        newSheet.setCell(0, 2, {value: `${pivotSummary.valueLabel} 합계`, bold: true, fill: "#f1f5f9", align: "right"});
        newSheet.setCell(0, 3, {value: `${pivotSummary.valueLabel} 평균`, bold: true, fill: "#f1f5f9", align: "right"});
        pivotSummary.groups.forEach((g, i) => {
            const r = i + 1;
            newSheet.setCell(r, 0, {value: g.groupKey});
            newSheet.setCell(r, 1, {value: g.count});
            newSheet.setCell(r, 2, {value: g.sum, numberFormat: "currency", condFormat: "databar"});
            newSheet.setCell(r, 3, {value: Math.round(g.average), numberFormat: "currency"});
        });
        const totalRow = pivotSummary.groups.length + 1;
        newSheet.setCell(totalRow, 0, {value: "총합계", bold: true, fill: "#eff6ff"});
        newSheet.setCell(totalRow, 1, {formula: `=SUM(B2:B${totalRow})`, bold: true, fill: "#eff6ff"});
        newSheet.setCell(totalRow, 2, {formula: `=SUM(C2:C${totalRow})`, bold: true, fill: "#eff6ff", numberFormat: "currency"});
        newSheet.setCell(totalRow, 3, {formula: `=ROUND(AVERAGE(D2:D${totalRow}), 0)`, bold: true, fill: "#eff6ff", numberFormat: "currency"});
        setTabs(prev => [...prev, {id: nextId, name: `피벗 요약`, unit: newSheet}]);
        setActiveTabIdx(tabs.length);
        setSelection({anchor: {row: 0, col: 0}, focus: {row: 0, col: 0}});
        onSheetMutated();
    };

    const filterQuickChips = useMemo(() => {
        const vals = new Set<string>();
        for (let r = 1; r < 24; r++) {
            const v = evaluator.evaluateCell(r, 3);
            if (typeof v === "string" && v.trim() && !/^(목표|미달)/.test(v.trim())) vals.add(v.trim());
        }
        return [...vals].slice(0, 5);
    }, [evaluator]);

    const selectionSummary = useMemo(() => {
        let count = 0;
        let numCount = 0;
        let sum = 0;
        for (let r = normSel.r0; r <= normSel.r1; r++) {
            for (let c = normSel.c0; c <= normSel.c1; c++) {
                const v = evaluator.evaluateCell(r, c);
                if (v !== null && v !== undefined && v !== "") count++;
                if (typeof v === "number" && Number.isFinite(v)) {
                    numCount++;
                    sum += v;
                }
            }
        }
        return {count, numCount, sum, avg: numCount > 0 ? sum / numCount : 0};
    }, [normSel, evaluator]);

    const activeCondLabel = useMemo(() => {
        if (!activeCond) return "";
        if (activeCond === "databar") return "데이터 바";
        if (activeCond === "heat") return "히트맵";
        if (activeCond.startsWith("gt:")) return `값 > ${activeCond.slice(3)}`;
        if (activeCond.startsWith("lt:")) return `값 < ${activeCond.slice(3)}`;
        if (activeCond.startsWith("contains:")) return `포함 "${activeCond.slice(9)}"`;
        return activeCond;
    }, [activeCond]);

    const renderFreezePopover = () => (
        <div
            className="ribbon-popover"
            style={{
                left: 0,
                top: "calc(100% + 6px)",
                minWidth: 196,
                background: "#ffffff",
                border: "1px solid #e4e4e7",
                borderRadius: 8,
                padding: 6,
                zIndex: 8600,
            }}
        >
            <div className="popover-label" style={{color: "#71717a", fontSize: 10.5, letterSpacing: "0.02em"}}>
                틀 고정 (Freeze Panes)
            </div>
            {(
                [
                    ["none", "없음", "모든 행·열 함께 스크롤"],
                    ["row1", "1행 고정", "상단 1행 헤더 고정"],
                    ["row1-colA", "1행+A열 고정", "1행 및 A열 동시 고정"],
                ] as const
            ).map(([mode, label, hint]) => {
                const selectedMode = freezeMode === mode;
                return (
                    <button
                        key={mode}
                        type="button"
                        className={`doc-block-menu-item ${selectedMode ? "active" : ""}`}
                        style={{
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "space-between",
                            gap: 8,
                            width: "100%",
                            padding: "6px 8px",
                            borderRadius: 6,
                            background: selectedMode ? "#fafafa" : "transparent",
                            color: "#09090b",
                            border: selectedMode ? "1px solid #e4e4e7" : "1px solid transparent",
                        }}
                        onClick={() => {
                            applyFreezeMode(mode);
                            setOpenPopover(null);
                        }}
                    >
                        <span style={{display: "flex", flexDirection: "column", alignItems: "flex-start", gap: 1}}>
                            <span style={{fontSize: 12, fontWeight: selectedMode ? 600 : 500, color: "#09090b"}}>{label}</span>
                            <span style={{fontSize: 10.5, color: "#71717a"}}>{hint}</span>
                        </span>
                        {selectedMode && <Check size={13} color="#09090b" />}
                    </button>
                );
            })}
        </div>
    );

    const renderCondFormatPopover = () => (
        <div
            className="ribbon-popover sheet-cond-popover"
            style={{
                left: 0,
                top: "calc(100% + 6px)",
                minWidth: 278,
                background: "#ffffff",
                border: "1px solid #e4e4e7",
                borderRadius: 8,
                padding: 8,
                zIndex: 8600,
            }}
        >
            <div style={{display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 6}}>
                <span className="popover-label" style={{marginBottom: 0, color: "#09090b", fontWeight: 600}}>
                    조건부 서식
                </span>
                <span
                    style={{
                        fontSize: 10.5,
                        fontFamily: "ui-monospace, Menlo, monospace",
                        color: "#52525b",
                        background: "#fafafa",
                        border: "1px solid #e4e4e7",
                        borderRadius: 4,
                        padding: "1px 6px",
                    }}
                >
                    {formatRangeRef(selection)}
                </span>
            </div>
            {activeCondLabel && (
                <div
                    style={{
                        fontSize: 11,
                        color: "#09090b",
                        background: "#fafafa",
                        border: "1px solid #e4e4e7",
                        borderRadius: 6,
                        padding: "4px 8px",
                        marginBottom: 6,
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                    }}
                >
                    <span>현재 규칙: <strong>{activeCondLabel}</strong></span>
                </div>
            )}

            {/* 값 > N (Emerald tint) */}
            <div className="sheet-cond-thresh-row" style={{marginBottom: 5}}>
                <span
                    style={{
                        display: "inline-flex",
                        alignItems: "center",
                        gap: 5,
                        fontSize: 11.5,
                        color: "#09090b",
                        fontWeight: 500,
                        minWidth: 68,
                    }}
                >
                    <span
                        style={{
                            width: 10,
                            height: 10,
                            borderRadius: 2,
                            background: "rgba(16, 185, 129, 0.2)",
                            borderLeft: "2.5px solid #059669",
                            display: "inline-block",
                        }}
                    />
                    값 &gt; N
                </span>
                <input
                    className="sheet-cond-input"
                    type="number"
                    value={condThreshold}
                    onChange={e => setCondThreshold(e.target.value)}
                    placeholder="기준값"
                    style={{borderColor: "#e4e4e7", background: "#fafafa", color: "#09090b"}}
                />
                <button
                    type="button"
                    className="btn-xs"
                    style={{background: "#09090b", color: "#ffffff", borderColor: "#09090b"}}
                    onClick={() => {
                        const num = Number(condThreshold);
                        if (Number.isFinite(num)) applyPatchToSelection({condFormat: `gt:${num}`});
                        setOpenPopover(null);
                    }}
                >
                    적용
                </button>
            </div>

            {/* 값 < N (Rose tint) */}
            <div className="sheet-cond-thresh-row" style={{marginBottom: 5}}>
                <span
                    style={{
                        display: "inline-flex",
                        alignItems: "center",
                        gap: 5,
                        fontSize: 11.5,
                        color: "#09090b",
                        fontWeight: 500,
                        minWidth: 68,
                    }}
                >
                    <span
                        style={{
                            width: 10,
                            height: 10,
                            borderRadius: 2,
                            background: "rgba(244, 63, 94, 0.18)",
                            borderLeft: "2.5px solid #e11d48",
                            display: "inline-block",
                        }}
                    />
                    값 &lt; N
                </span>
                <input
                    className="sheet-cond-input"
                    type="number"
                    value={condLtThreshold}
                    onChange={e => setCondLtThreshold(e.target.value)}
                    placeholder="기준값"
                    style={{borderColor: "#e4e4e7", background: "#fafafa", color: "#09090b"}}
                />
                <button
                    type="button"
                    className="btn-xs"
                    style={{background: "#09090b", color: "#ffffff", borderColor: "#09090b"}}
                    onClick={() => {
                        const num = Number(condLtThreshold);
                        if (Number.isFinite(num)) applyPatchToSelection({condFormat: `lt:${num}`});
                        setOpenPopover(null);
                    }}
                >
                    적용
                </button>
            </div>

            {/* 텍스트 포함 (Blue tint) */}
            <div className="sheet-cond-thresh-row" style={{marginBottom: 6}}>
                <span
                    style={{
                        display: "inline-flex",
                        alignItems: "center",
                        gap: 5,
                        fontSize: 11.5,
                        color: "#09090b",
                        fontWeight: 500,
                        minWidth: 68,
                    }}
                >
                    <span
                        style={{
                            width: 10,
                            height: 10,
                            borderRadius: 2,
                            background: "rgba(37, 99, 235, 0.16)",
                            borderLeft: "2.5px solid #2563eb",
                            display: "inline-block",
                        }}
                    />
                    텍스트 포함
                </span>
                <input
                    className="sheet-cond-input"
                    type="text"
                    value={condContainsText}
                    onChange={e => setCondContainsText(e.target.value)}
                    placeholder="검색어"
                    style={{borderColor: "#e4e4e7", background: "#fafafa", color: "#09090b"}}
                />
                <button
                    type="button"
                    className="btn-xs"
                    style={{background: "#09090b", color: "#ffffff", borderColor: "#09090b"}}
                    onClick={() => {
                        const txt = condContainsText.trim();
                        if (txt) applyPatchToSelection({condFormat: `contains:${txt}`});
                        setOpenPopover(null);
                    }}
                >
                    적용
                </button>
            </div>

            <div className="doc-block-menu-sep" />

            {/* 데이터 바 (Monochrome progress bar) */}
            <button
                type="button"
                className={`doc-block-menu-item ${activeCond === "databar" ? "active" : ""}`}
                onClick={() => {
                    applyPatchToSelection({condFormat: activeCond === "databar" ? "" : "databar"});
                    setOpenPopover(null);
                }}
            >
                <span
                    style={{
                        width: 16,
                        height: 10,
                        borderRadius: 2,
                        border: "1px solid #d4d4d8",
                        background: "#fafafa",
                        display: "inline-flex",
                        alignItems: "stretch",
                        overflow: "hidden",
                        flexShrink: 0,
                    }}
                >
                    <span style={{width: "65%", background: "rgba(9, 9, 11, 0.16)", borderLeft: "2px solid #18181b"}} />
                </span>
                <span>데이터 바 (모노크롬 막대)</span>
                {activeCond === "databar" && <Check size={12} style={{marginLeft: "auto"}} />}
            </button>
            <button
                type="button"
                className={`doc-block-menu-item ${activeCond === "heat" ? "active" : ""}`}
                onClick={() => {
                    applyPatchToSelection({condFormat: activeCond === "heat" ? "" : "heat"});
                    setOpenPopover(null);
                }}
            >
                <Flame size={13} color="#71717a" />
                <span>히트맵 스케일</span>
                {activeCond === "heat" && <Check size={12} style={{marginLeft: "auto"}} />}
            </button>
            <button
                type="button"
                className="doc-block-menu-item danger"
                onClick={() => {
                    applyPatchToSelection({condFormat: ""});
                    setOpenPopover(null);
                }}
            >
                <Eraser size={13} /> 서식 지우기
            </button>

            <div className="doc-block-menu-sep" />
            <div className="popover-label" style={{color: "#71717a"}}>스파크라인 · 유효성</div>
            <button
                type="button"
                className="doc-block-menu-item"
                onClick={() => {
                    const rangeRef = normSel.r1 > normSel.r0 || normSel.c1 > normSel.c0 ? formatRangeRef(selection) : "B2:B4";
                    const targetRow = normSel.r1 > normSel.r0 ? normSel.r1 + 1 : selected.row;
                    const targetCol = normSel.r1 > normSel.r0 ? normSel.c0 : selected.col;
                    unit.setCell(targetRow, targetCol, {formula: `=SPARKLINE(${rangeRef}, "line")`, value: null});
                    setSelection({anchor: {row: targetRow, col: targetCol}, focus: {row: targetRow, col: targetCol}});
                    onSheetMutated();
                    setOpenPopover(null);
                }}
            >
                <Activity size={13} color="#52525b" /> 추세 스파크라인 삽입
            </button>
            <button
                type="button"
                className="doc-block-menu-item"
                onClick={() => {
                    applyPatchToSelection({validation: "list:초과 달성|진행 중|미달"});
                    setOpenPopover(null);
                }}
            >
                <ListChecks size={13} color="#52525b" /> 상태 드롭다운 (초과/진행/미달)
            </button>
            <button
                type="button"
                className="doc-block-menu-item"
                onClick={() => {
                    applyPatchToSelection({validation: "checkbox", value: false, formula: ""});
                    setOpenPopover(null);
                }}
            >
                <CheckSquare size={13} color="#52525b" /> 체크박스 셀로 변환
            </button>
            <button
                type="button"
                className="doc-block-menu-item"
                onClick={() => {
                    applyPatchToSelection({validation: ""});
                    setOpenPopover(null);
                }}
            >
                <X size={13} /> 유효성 규칙 제거
            </button>
        </div>
    );

    return (
        <div className={`sheet-full-stage ${look === "space" ? "look-space-stage" : "look-classic-stage"}`}>
            {/* AI Space Minimal Data Bar vs Classic Full Spreadsheet Ribbon */}
            {look === "space" ? (
                <div className="space-toolbar no-print">
                    <div className="space-toolbar-left">
                        <button type="button" className="space-icon-btn" onClick={() => { unit.undo(); onSheetMutated(); }} title="실행 취소 (⌘Z)">
                            <Undo2 size={14} />
                        </button>
                        <button type="button" className="space-icon-btn" onClick={() => { unit.redo(); onSheetMutated(); }} title="다시 실행 (⌘⇧Z)">
                            <Redo2 size={14} />
                        </button>
                        <button
                            type="button"
                            className={formatPainter ? "space-btn active" : "space-icon-btn"}
                            style={
                                formatPainter
                                    ? {
                                          background: "var(--ds-primary)",
                                          color: "var(--ds-primary-fg)",
                                          border: "1px solid var(--ds-primary)",
                                          borderRadius: "var(--ds-radius-sm)",
                                          padding: "0 10px",
                                          fontSize: 11.5,
                                          fontWeight: 600,
                                          gap: 5,
                                      }
                                    : undefined
                            }
                            onClick={handleToggleFormatPainter}
                            aria-pressed={Boolean(formatPainter)}
                            title="서식 복사 (Format Painter)"
                        >
                            <Paintbrush size={14} />
                            {formatPainter && <span>서식 복사 중...</span>}
                        </button>
                        <ToolbarDivider />
                        <button
                            type="button"
                            className={`space-icon-btn ${activeFmt === "currency" ? "active" : ""}`}
                            onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "currency" ? "" : "currency") as NumberFormatPreset})}
                            title="통화 서식"
                        >
                            <DollarSign size={14} />
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${activeFmt === "percent" ? "active" : ""}`}
                            onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "percent" ? "" : "percent") as NumberFormatPreset})}
                            title="퍼센트 서식"
                        >
                            <Percent size={14} />
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${activeFmt === "number" ? "active" : ""}`}
                            onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "number" ? "" : "number") as NumberFormatPreset})}
                            title="천단위 쉼표 서식"
                        >
                            <Hash size={14} />
                        </button>
                        <button
                            type="button"
                            className="space-btn"
                            style={{padding: "0 6px", fontSize: 11, fontFamily: "monospace"}}
                            onClick={() => handleAdjustDecimals(-1)}
                            title="소수점 자릿수 줄이기"
                        >
                            .0←
                        </button>
                        <button
                            type="button"
                            className="space-btn"
                            style={{padding: "0 6px", fontSize: 11, fontFamily: "monospace"}}
                            onClick={() => handleAdjustDecimals(1)}
                            title="소수점 자릿수 늘리기"
                        >
                            .00→
                        </button>
                        <div style={{position: "relative", display: "inline-flex"}}>
                            <button
                                type="button"
                                className={`space-icon-btn ${selectedCell.border || openPopover === "border" ? "active" : ""}`}
                                onClick={() => setOpenPopover(p => (p === "border" ? null : "border"))}
                                title="셀 테두리"
                            >
                                <Grid2X2 size={14} />
                            </button>
                            {openPopover === "border" && (
                                <div className="ribbon-popover" style={{left: 0, top: "calc(100% + 6px)", minWidth: 168}}>
                                    <div className="popover-label">셀 테두리</div>
                                    {(
                                        [
                                            ["all", "전체 테두리"],
                                            ["outer", "바깥쪽 테두리"],
                                            ["bottom", "하단 굵은선"],
                                            ["bottom-double", "하단 이중선 (합계)"],
                                            ["top-bottom", "위·아래 테두리"],
                                            ["", "테두리 없음"],
                                        ] as const
                                    ).map(([preset, label]) => (
                                        <button
                                            key={preset || "none"}
                                            type="button"
                                            className="doc-block-menu-item"
                                            onClick={() => {
                                                applyBorderPreset(preset);
                                                setOpenPopover(null);
                                            }}
                                        >
                                            <Grid2X2 size={12} /> {label}
                                        </button>
                                    ))}
                                </div>
                            )}
                        </div>
                        <button
                            type="button"
                            className={`space-icon-btn ${selectedCell.underline ? "active" : ""}`}
                            onClick={() => applyPatchToSelection({underline: !selectedCell.underline})}
                            title="밑줄 (Underline)"
                        >
                            <Underline size={14} />
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${selectedCell.strike ? "active" : ""}`}
                            onClick={() => applyPatchToSelection({strike: !selectedCell.strike})}
                            title="취소선 (Strikethrough)"
                        >
                            <Strikethrough size={14} />
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${selectedCell.valign && selectedCell.valign !== "middle" ? "active" : ""}`}
                            onClick={() => {
                                const order = ["top", "middle", "bottom"] as const;
                                const cur = typeof selectedCell.valign === "string" && selectedCell.valign ? selectedCell.valign : "middle";
                                const next = order[(order.indexOf(cur as (typeof order)[number]) + 1) % order.length];
                                applyPatchToSelection({valign: next});
                            }}
                            title={`수직 정렬 전환 (현재: ${String(selectedCell.valign || "middle")})`}
                        >
                            <ArrowUpDown size={13} />
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${selectedCell.hyperlink ? "active" : ""}`}
                            onClick={() => {
                                const cur = typeof selectedCell.hyperlink === "string" ? selectedCell.hyperlink : "";
                                const next = window.prompt("셀 하이퍼링크 URL 입력 (비우면 해제)", cur || "https://");
                                if (next !== null) applyPatchToSelection({hyperlink: next.trim()});
                            }}
                            title="하이퍼링크 설정"
                        >
                            <Link2 size={13} />
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${selectedCell.wrapText ? "active" : ""}`}
                            onClick={handleToggleWrapText}
                            title="텍스트 줄바꿈 (Wrap Text)"
                        >
                            <WrapText size={14} />
                        </button>
                        <button type="button" className="space-btn" onClick={handleAutoSum} title="선택 범위 합계 (=SUM)">
                            <Sigma size={13} /><span>합계</span>
                        </button>
                        <ToolbarDivider />
                        <button type="button" className="space-icon-btn" onClick={() => handleSortColumn("asc")} title="오름차순 정렬">
                            <ArrowUpAZ size={14} />
                        </button>
                        <button type="button" className="space-icon-btn" onClick={() => handleSortColumn("desc")} title="내림차순 정렬">
                            <ArrowDownZA size={14} />
                        </button>
                        <div style={{position: "relative", display: "inline-flex"}}>
                            <button
                                type="button"
                                className={`space-btn ${activeCond || openPopover === "cond" ? "active" : ""}`}
                                onClick={() => setOpenPopover(p => (p === "cond" ? null : "cond"))}
                                title="조건부 서식 규칙 및 스파크라인"
                            >
                                <SlidersHorizontal size={13} /><span>조건부 서식</span>
                                <ChevronDown size={11} />
                            </button>
                            {openPopover === "cond" && renderCondFormatPopover()}
                        </div>
                        <div className="sheet-view-switch" role="tablist" aria-label="시트 뷰 전환">
                            <button
                                type="button"
                                role="tab"
                                aria-selected={sheetView === "grid"}
                                className={`sheet-view-btn ${sheetView === "grid" ? "active" : ""}`}
                                onClick={() => setSheetView("grid")}
                                title="Canvas 2D 스프레드시트 그리드 뷰"
                            >
                                <Table2 size={12} /><span>그리드</span>
                            </button>
                            <button
                                type="button"
                                role="tab"
                                aria-selected={sheetView === "kanban"}
                                className={`sheet-view-btn ${sheetView === "kanban" ? "active" : ""}`}
                                onClick={() => setSheetView("kanban")}
                                title="Bases 실시간 칸반 보드 뷰"
                            >
                                <Kanban size={12} /><span>칸반</span>
                            </button>
                            <button
                                type="button"
                                role="tab"
                                aria-selected={sheetView === "timeline"}
                                className={`sheet-view-btn ${sheetView === "timeline" ? "active" : ""}`}
                                onClick={() => setSheetView("timeline")}
                                title="Bases 일정 타임라인(간트) 뷰"
                            >
                                <CalendarRange size={12} /><span>타임라인</span>
                            </button>
                        </div>
                        <div style={{position: "relative", display: "inline-flex"}}>
                            <button
                                type="button"
                                className={`space-btn ${freezeMode !== "none" || openPopover === "freeze" ? "active" : ""}`}
                                onClick={() => setOpenPopover(p => (p === "freeze" ? null : "freeze"))}
                                title="틀 고정 (없음 / 1행 고정 / 1행+A열 고정)"
                            >
                                {freezeFirstCol ? <PanelLeft size={13} /> : <PanelTop size={13} />}
                                <span>{freezeModeLabel}</span>
                                <ChevronDown size={11} />
                            </button>
                            {openPopover === "freeze" && renderFreezePopover()}
                        </div>
                        <button
                            type="button"
                            className={`space-btn ${filterOpen || rowFilterText ? "active" : ""}`}
                            onClick={() => setFilterOpen(o => !o)}
                            title="행 필터 열기"
                        >
                            <Filter size={13} /><span>필터</span>
                        </button>
                        <button
                            type="button"
                            className={`space-btn ${chartOpen ? "active" : ""}`}
                            onClick={() => setChartOpen(o => !o)}
                            title="실시간 차트 및 피벗 패널 토글"
                        >
                            <BarChart3 size={13} /><span>차트·피벗</span>
                        </button>
                        <button
                            type="button"
                            className={`space-icon-btn ${searchOpen ? "active" : ""}`}
                            onClick={() => {
                                setSearchOpen(o => !o);
                                setTimeout(() => searchInputRef.current?.focus(), 0);
                            }}
                            title="시트 내 찾기 (⌘F)"
                        >
                            <Search size={14} />
                        </button>
                    </div>

                    <div className="space-toolbar-right">
                        {selectionSummary.numCount > 0 && (
                            <span className="space-kpi-pill">
                                합계 <strong>{Math.round(selectionSummary.sum).toLocaleString()}</strong>
                                {selectionSummary.numCount > 1 && (
                                    <> · 평균 <strong>{Math.round(selectionSummary.avg).toLocaleString()}</strong></>
                                )}
                            </span>
                        )}
                        <Button
                            size="xs"
                            variant="secondary"
                            active={mdCopied}
                            icon={<Copy size={12} />}
                            onClick={handleCopyMarkdownTable}
                            title="선택 범위(또는 요약 표)를 Markdown 표로 복사"
                        >
                            {mdCopied ? "복사됨" : "MD 복사"}
                        </Button>
                        <Button
                            size="xs"
                            variant="secondary"
                            icon={<FileSpreadsheet size={12} />}
                            onClick={() =>
                                triggerBinaryDownload(
                                    `${primaryUnit.id}.xlsx`,
                                    sheetsToXlsxBytes(tabs.map(t => ({name: t.name, unit: t.unit}))),
                                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                )
                            }
                            title="Excel (.xlsx) 내보내기"
                        >
                            XLSX
                        </Button>
                        <Button
                            size="xs"
                            variant="secondary"
                            icon={<Download size={12} />}
                            onClick={() => triggerBinaryDownload(`${unit.id}.csv`, sheetToCsv(unit, VISIBLE_ROWS, VISIBLE_COLS), "text/csv;charset=utf-8")}
                            title="CSV 내보내기"
                        >
                            CSV
                        </Button>
                        <input ref={csvInputRef} type="file" accept=".csv,.tsv,.txt" style={{display: "none"}} onChange={handleCsvImportFile} />
                        <input ref={xlsxInputRef} type="file" accept=".xlsx" style={{display: "none"}} onChange={handleXlsxImportFile} />
                    </div>
                </div>
            ) : (
            <div className="ribbon no-print">
                <div className="ribbon-group">
                    <button type="button" className="tool-btn" onClick={() => { unit.undo(); onSheetMutated(); }} title="실행 취소 (⌘Z)">
                        <Undo2 size={15} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => { unit.redo(); onSheetMutated(); }} title="다시 실행 (⌘⇧Z)">
                        <Redo2 size={15} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${formatPainter ? "active" : ""}`}
                        style={
                            formatPainter
                                ? {
                                      background: "var(--ds-primary)",
                                      color: "var(--ds-primary-fg)",
                                      border: "1px solid var(--ds-primary)",
                                      borderRadius: "var(--ds-radius-sm)",
                                      padding: "0 10px",
                                      fontSize: 11.5,
                                      fontWeight: 600,
                                      gap: 5,
                                  }
                                : undefined
                        }
                        onClick={handleToggleFormatPainter}
                        aria-pressed={Boolean(formatPainter)}
                        title="서식 복사 (Format Painter)"
                    >
                        <Paintbrush size={15} />
                        {formatPainter && <span>서식 복사 중...</span>}
                    </button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <button
                        type="button"
                        className={`tool-btn ${selectedCell.bold ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({bold: !(selectedCell.bold === true)})}
                        title="굵게 (⌘B)"
                    >
                        <Bold size={15} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${selectedCell.italic ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({italic: !(selectedCell.italic === true)})}
                        title="기울임 (⌘I)"
                    >
                        <Italic size={15} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "text" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "text" ? null : "text"))}
                        title="글자 색상"
                    >
                        <Palette size={15} style={{color: typeof selectedCell.textColor === "string" && selectedCell.textColor ? selectedCell.textColor : undefined}} />
                    </button>
                    {openPopover === "text" && (
                        <div className="ribbon-popover" style={{left: 40}}>
                            <div className="popover-label">글자 색상</div>
                            <div className="swatch-row">
                                {TEXT_SWATCHES.map(c => (
                                    <button key={c || "def"} type="button" className="swatch" style={{background: c || "#ffffff"}} title={c || "기본"} onClick={() => { applyPatchToSelection({textColor: c}); setOpenPopover(null); }} />
                                ))}
                            </div>
                        </div>
                    )}
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "fill" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "fill" ? null : "fill"))}
                        title="셀 배경색"
                    >
                        <PaintBucket size={15} />
                    </button>
                    {openPopover === "fill" && (
                        <div className="ribbon-popover" style={{left: 72}}>
                            <div className="popover-label">셀 채우기 색상</div>
                            <div className="swatch-row">
                                {FILL_SWATCHES.map(c => (
                                    <button key={c || "none"} type="button" className="swatch" style={{background: c || "#ffffff"}} title={c || "없음"} onClick={() => { applyPatchToSelection({fill: c}); setOpenPopover(null); }} />
                                ))}
                            </div>
                        </div>
                    )}
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => applyPatchToSelection({bold: false, italic: false, fill: "", textColor: "", align: "", numberFormat: ""})}
                        title="선택 범위 서식 지우기"
                    >
                        <Eraser size={15} />
                    </button>
                </div>

                <div className="ribbon-group">
                    <button type="button" className={`tool-btn ${activeAlign === "left" ? "active" : ""}`} onClick={() => applyPatchToSelection({align: "left"})} title="왼쪽 정렬"><AlignLeft size={15} /></button>
                    <button type="button" className={`tool-btn ${activeAlign === "center" ? "active" : ""}`} onClick={() => applyPatchToSelection({align: "center"})} title="가운데 정렬"><AlignCenter size={15} /></button>
                    <button type="button" className={`tool-btn ${activeAlign === "right" ? "active" : ""}`} onClick={() => applyPatchToSelection({align: "right"})} title="오른쪽 정렬"><AlignRight size={15} /></button>
                    <button
                        type="button"
                        className={`tool-btn ${selectedCell.underline ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({underline: !selectedCell.underline})}
                        title="밑줄 (Underline)"
                    >
                        <Underline size={14} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${selectedCell.strike ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({strike: !selectedCell.strike})}
                        title="취소선 (Strikethrough)"
                    >
                        <Strikethrough size={14} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${selectedCell.hyperlink ? "active" : ""}`}
                        onClick={() => {
                            const cur = typeof selectedCell.hyperlink === "string" ? selectedCell.hyperlink : "";
                            const next = window.prompt("셀 하이퍼링크 URL 입력 (비우면 해제)", cur || "https://");
                            if (next !== null) applyPatchToSelection({hyperlink: next.trim()});
                        }}
                        title="하이퍼링크 설정"
                    >
                        <Link2 size={14} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${selectedCell.wrapText ? "active" : ""}`}
                        onClick={handleToggleWrapText}
                        title="텍스트 줄바꿈 (Wrap Text)"
                    >
                        <WrapText size={14} />
                    </button>
                    <div style={{position: "relative", display: "inline-flex"}}>
                        <button
                            type="button"
                            className={`tool-btn ${selectedCell.border || openPopover === "border" ? "active" : ""}`}
                            onClick={() => setOpenPopover(p => (p === "border" ? null : "border"))}
                            title="셀 테두리 (Borders)"
                        >
                            <Grid2X2 size={14} />
                        </button>
                        {openPopover === "border" && (
                            <div className="ribbon-popover" style={{left: 0, top: "calc(100% + 6px)", minWidth: 168}}>
                                <div className="popover-label">셀 테두리</div>
                                {(
                                    [
                                        ["all", "전체 테두리"],
                                        ["outer", "바깥쪽 테두리"],
                                        ["bottom", "하단 굵은선"],
                                        ["bottom-double", "하단 이중선 (합계)"],
                                        ["top-bottom", "위·아래 테두리"],
                                        ["", "테두리 없음"],
                                    ] as const
                                ).map(([preset, label]) => (
                                    <button
                                        key={preset || "none"}
                                        type="button"
                                        className="doc-block-menu-item"
                                        onClick={() => {
                                            applyBorderPreset(preset);
                                            setOpenPopover(null);
                                        }}
                                    >
                                        <Grid2X2 size={12} /> {label}
                                    </button>
                                ))}
                            </div>
                        )}
                    </div>
                </div>

                <div className="ribbon-group">
                    <button
                        type="button"
                        className={`tool-btn ${activeFmt === "currency" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "currency" ? "" : "currency") as NumberFormatPreset})}
                        title="원화 통화 서식 (₩#,##0)"
                    >
                        <span style={{fontWeight: 700, fontSize: 13}}>₩</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${activeFmt === "usd" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "usd" ? "" : "usd") as NumberFormatPreset})}
                        title="달러 통화 서식 ($#,##0.00)"
                    >
                        <DollarSign size={14} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${activeFmt === "percent" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "percent" ? "" : "percent") as NumberFormatPreset})}
                        title="퍼센트 서식 (0.0%)"
                    >
                        <Percent size={14} />
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${activeFmt === "number" ? "active" : ""}`}
                        onClick={() => applyPatchToSelection({numberFormat: (activeFmt === "number" ? "" : "number") as NumberFormatPreset})}
                        title="소수점 숫자 서식 (#,##0.00)"
                    >
                        <Hash size={14} />
                    </button>
                    <button type="button" className="tool-btn" style={{fontSize: 11, fontFamily: "monospace"}} onClick={() => handleAdjustDecimals(-1)} title="소수점 자릿수 줄이기">.0←</button>
                    <button type="button" className="tool-btn" style={{fontSize: 11, fontFamily: "monospace"}} onClick={() => handleAdjustDecimals(1)} title="소수점 자릿수 늘리기">.00→</button>
                </div>

                <div className="ribbon-group">
                    <button type="button" className="tool-btn" onClick={handleAutoSum} title="선택 범위 또는 위쪽 숫자 자동 합계 (=SUM)">
                        <Sigma size={14} />
                        <span>자동 합계</span>
                    </button>
                    <button type="button" className="tool-btn" onClick={() => handleSortColumn("asc")} title="현재 열 오름차순 정렬">
                        <ArrowUpAZ size={15} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => handleSortColumn("desc")} title="현재 열 내림차순 정렬">
                        <ArrowDownZA size={15} />
                    </button>
                </div>

                <div className="ribbon-group">
                    <button type="button" className="tool-btn" onClick={() => { unit.insertRows(selected.row, 1); onSheetMutated(); }} title="위에 행 삽입">
                        <Rows3 size={14} />
                        <span>+행</span>
                    </button>
                    <button type="button" className="tool-btn" onClick={() => { unit.deleteRows(selected.row, 1); onSheetMutated(); }} title="현재 행 삭제">
                        <Trash2 size={13} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => { unit.insertColumns(selected.col, 1); onSheetMutated(); }} title="왼쪽에 열 삽입">
                        <Columns3 size={14} />
                        <span>+열</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${isMergedActive ? "active" : ""}`}
                        onClick={handleToggleMerge}
                        title="선택 셀 병합 / 병합 해제"
                    >
                        <Combine size={14} />
                        <span>병합</span>
                    </button>
                    <div style={{position: "relative", display: "inline-flex"}}>
                        <button
                            type="button"
                            className={`tool-btn ${activeCond || openPopover === "cond" ? "active" : ""}`}
                            onClick={() => setOpenPopover(p => (p === "cond" ? null : "cond"))}
                            title="조건부 서식 규칙 (값 >, 값 <, 텍스트 포함, 데이터 바)"
                        >
                            <SlidersHorizontal size={14} />
                            <span>조건부 서식</span>
                            <ChevronDown size={11} />
                        </button>
                        {openPopover === "cond" && renderCondFormatPopover()}
                    </div>
                    <div style={{position: "relative", display: "inline-flex"}}>
                        <button
                            type="button"
                            className={`tool-btn ${freezeMode !== "none" || openPopover === "freeze" ? "active" : ""}`}
                            onClick={() => setOpenPopover(p => (p === "freeze" ? null : "freeze"))}
                            title="틀 고정 (없음 / 1행 고정 / 1행+A열 고정)"
                        >
                            {freezeFirstCol ? <PanelLeft size={14} /> : <PanelTop size={14} />}
                            <span>{freezeModeLabel}</span>
                            <ChevronDown size={11} />
                        </button>
                        {openPopover === "freeze" && renderFreezePopover()}
                    </div>
                </div>

                <div className="ribbon-group" style={{marginLeft: "auto"}}>
                    <button
                        type="button"
                        className={`tool-btn ${chartOpen ? "active" : ""}`}
                        onClick={() => setChartOpen(o => !o)}
                        title="실시간 인라인 차트 패널"
                    >
                        <BarChart3 size={15} />
                        <span>차트</span>
                    </button>
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => xlsxInputRef.current?.click()}
                        title="Excel (.xlsx) 가져오기"
                    >
                        <Upload size={14} />
                        <span>XLSX</span>
                    </button>
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() =>
                            triggerBinaryDownload(
                                `${primaryUnit.id}.xlsx`,
                                sheetsToXlsxBytes(tabs.map(t => ({name: t.name, unit: t.unit}))),
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            )
                        }
                        title="Excel (.xlsx) 멀티시트 내보내기"
                    >
                        <FileSpreadsheet size={14} />
                    </button>
                    <button type="button" className="tool-btn" onClick={() => csvInputRef.current?.click()} title="CSV 가져오기">
                        <Upload size={13} />
                        <span>CSV</span>
                    </button>
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => triggerBinaryDownload(`${unit.id}.csv`, sheetToCsv(unit, VISIBLE_ROWS, VISIBLE_COLS), "text/csv;charset=utf-8")}
                        title="CSV 내보내기"
                    >
                        <Download size={14} />
                    </button>
                    <input ref={csvInputRef} type="file" accept=".csv,.tsv,.txt" style={{display: "none"}} onChange={handleCsvImportFile} />
                    <input ref={xlsxInputRef} type="file" accept=".xlsx" style={{display: "none"}} onChange={handleXlsxImportFile} />
                </div>
            </div>
            )}

            {pendingProposals.map(proposal => {
                if (proposal.preview.kind !== "sheet") return null;
                return (
                    <div key={proposal.id} className="proposal-banner" style={{margin: "8px 16px"}}>
                        <div className="proposal-header" style={{marginBottom: 0}}>
                            <div className="proposal-title" style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                <Sparkles size={15} />
                                <span>AI Sheet Proposal ({proposal.id}) · {proposal.rationale}</span>
                            </div>
                            <div className="proposal-actions">
                                <button type="button" className="btn-reject" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={() => onRejectProposal(proposal.id)}>
                                    <X size={13} /><span>거절</span>
                                </button>
                                <button type="button" className="btn-approve" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={() => onApproveProposal(proposal.id)}>
                                    <Check size={13} /><span>승인 및 반영</span>
                                </button>
                            </div>
                        </div>
                    </div>
                );
            })}

            {filterOpen && (
                <div className="find-bar no-print">
                    <Filter size={14} style={{color: "var(--ds-primary)"}} />
                    <input
                        className="find-input"
                        value={rowFilterText}
                        onChange={e => setRowFilterText(e.target.value)}
                        placeholder="필터 키워드 (예: 초과 달성, Docs)..."
                    />
                    <button
                        type="button"
                        className={`btn-xs ${rowFilterText === "" && Object.keys(columnFilters).length === 0 ? "active" : ""}`}
                        onClick={() => {
                            setRowFilterText("");
                            setColumnFilters({});
                            setOpenColFilter(null);
                        }}
                    >
                        전체{Object.keys(columnFilters).length > 0 ? ` (열 필터 ${Object.keys(columnFilters).length} 초기화)` : ""}
                    </button>
                    {filterQuickChips.map(chip => (
                        <button
                            key={chip}
                            type="button"
                            className={`btn-xs ${rowFilterText === chip ? "active" : ""}`}
                            onClick={() => setRowFilterText(prev => (prev === chip ? "" : chip))}
                        >
                            {chip}
                        </button>
                    ))}
                    <button type="button" className="tool-btn" style={{marginLeft: "auto"}} onClick={() => setFilterOpen(false)} title="닫기">
                        <X size={14} />
                    </button>
                </div>
            )}

            {searchOpen && (
                <div className="find-bar no-print" style={{flexWrap: "wrap"}}>
                    <Search size={14} style={{color: "#64748b"}} />
                    <input
                        ref={searchInputRef}
                        className="find-input"
                        value={searchQuery}
                        onChange={e => {
                            const val = e.target.value;
                            setSearchQuery(val);
                            setSearchMatchIdx(0);
                        }}
                        onKeyDown={e => {
                            if (e.key === "Enter") jumpToSearchMatch(e.shiftKey ? -1 : 1);
                            if (e.key === "Escape") setSearchOpen(false);
                        }}
                        placeholder="시트 셀 값 또는 수식 검색..."
                    />
                    <span className="find-count">
                        {searchMatches.length > 0 ? `${(searchMatchIdx % searchMatches.length) + 1} / ${searchMatches.length}` : "0 / 0"}
                    </span>
                    <button type="button" className="tool-btn" onClick={() => jumpToSearchMatch(-1)} title="이전 셀"><ChevronUp size={14} /></button>
                    <button type="button" className="tool-btn" onClick={() => jumpToSearchMatch(1)} title="다음 셀"><ChevronDown size={14} /></button>
                    <button
                        type="button"
                        className={`btn-xs ${replaceOpen ? "active" : ""}`}
                        onClick={() => setReplaceOpen(r => !r)}
                        title="찾기 및 바꾸기 (⌘H)"
                    >
                        <Replace size={12} /> 바꾸기
                    </button>
                    {replaceOpen && (
                        <>
                            <input
                                className="find-input"
                                style={{width: 168}}
                                value={replaceQuery}
                                onChange={e => setReplaceQuery(e.target.value)}
                                onKeyDown={e => {
                                    if (e.key === "Enter") handleReplaceCurrent();
                                    if (e.key === "Escape") setSearchOpen(false);
                                }}
                                placeholder="바꿀 내용..."
                            />
                            <button type="button" className="btn-xs" onClick={handleReplaceCurrent}>
                                바꾸기
                            </button>
                            <button type="button" className="btn-xs active" onClick={handleReplaceAll}>
                                모두 바꾸기
                            </button>
                        </>
                    )}
                    <button type="button" className="tool-btn" style={{marginLeft: "auto"}} onClick={() => setSearchOpen(false)} title="닫기 (Esc)"><X size={14} /></button>
                </div>
            )}

            <div
                className="formula-bar"
                style={{
                    position: "relative",
                    background: "var(--ds-bg-subtle)",
                    borderBottom: "1px solid var(--ds-border)",
                }}
            >
                <button
                    type="button"
                    className="cell-ref"
                    style={{
                        cursor: "pointer",
                        background: "var(--ds-bg-surface)",
                        border: "1px solid var(--ds-border)",
                        color: "var(--ds-text)",
                    }}
                    title="이름 정의(Named Range) 관리 및 범위 이동"
                    onClick={() => {
                        setNameBoxOpen(o => !o);
                        setNewRangeName("");
                    }}
                >
                    {formatRangeRef(selection)}
                </button>
                {nameBoxOpen && (
                    <div
                        className="ribbon-popover no-print"
                        style={{left: 8, top: 34, width: 248, zIndex: 8600}}
                    >
                        <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6}}>
                            <span className="popover-label" style={{marginBottom: 0}}>이름 정의 (Named Ranges)</span>
                            <button type="button" className="tool-btn" style={{padding: 2}} onClick={() => setNameBoxOpen(false)}>
                                <X size={12} />
                            </button>
                        </div>
                        <div style={{display: "flex", gap: 4, marginBottom: 8}}>
                            <input
                                className="formula-input"
                                style={{height: 26, fontSize: 11.5, padding: "0 7px"}}
                                placeholder={`이름 (예: REV_TOTAL → ${formatRangeRef(selection)})`}
                                value={newRangeName}
                                onChange={e => setNewRangeName(e.target.value)}
                                onKeyDown={e => {
                                    if (e.key === "Enter" && /^[A-Za-z_][A-Za-z0-9_]*$/.test(newRangeName.trim())) {
                                        const key = newRangeName.trim().toUpperCase();
                                        setNamedRanges(prev => ({...prev, [key]: formatRangeRef(selection)}));
                                        setNewRangeName("");
                                    }
                                }}
                            />
                            <button
                                type="button"
                                className="btn-xs"
                                onClick={() => {
                                    const clean = newRangeName.trim().toUpperCase();
                                    if (!/^[A-Z_][A-Z0-9_]*$/.test(clean)) return;
                                    setNamedRanges(prev => ({...prev, [clean]: formatRangeRef(selection)}));
                                    setNewRangeName("");
                                }}
                            >
                                추가
                            </button>
                        </div>
                        <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                            {Object.entries(namedRanges).map(([name, refStr]) => (
                                <button
                                    key={name}
                                    type="button"
                                    className="btn-xs"
                                    style={{display: "flex", justifyContent: "space-between", alignItems: "center", padding: "4px 8px"}}
                                    onClick={() => {
                                        const [a, b] = refStr.split(":");
                                        const s = parseCellRef(a);
                                        const e = parseCellRef(b ?? a);
                                        if (s && e) setSelection({anchor: s, focus: e});
                                        setNameBoxOpen(false);
                                    }}
                                >
                                    <strong>{name}</strong>
                                    <span style={{color: "#64748b", fontFamily: "monospace"}}>{refStr}</span>
                                </button>
                            ))}
                        </div>
                    </div>
                )}
                <span className="fx-badge">fx</span>
                <input
                    ref={formulaInputRef}
                    className="formula-input"
                    value={formulaInput}
                    onFocus={e => {
                        setFormulaFocused(true);
                        setAcDismissed(false);
                        setFormulaCaret(e.currentTarget.selectionStart ?? e.currentTarget.value.length);
                    }}
                    onBlur={() =>
                        setTimeout(() => {
                            if (!formulaBlurGuardRef.current) setFormulaFocused(false);
                        }, 120)
                    }
                    onChange={e => {
                        setFormulaInput(e.target.value);
                        setFormulaCaret(e.target.selectionStart ?? e.target.value.length);
                        setAcDismissed(false);
                        setAcIdx(0);
                    }}
                    onClick={e => {
                        setFormulaCaret(e.currentTarget.selectionStart ?? e.currentTarget.value.length);
                        setAcDismissed(false);
                    }}
                    onKeyUp={e => {
                        if (e.key !== "ArrowDown" && e.key !== "ArrowUp" && e.key !== "Escape" && e.key !== "Enter" && e.key !== "Tab") {
                            setFormulaCaret(e.currentTarget.selectionStart ?? e.currentTarget.value.length);
                        }
                    }}
                    onKeyDown={e => {
                        if (formulaAutocomplete.length > 0) {
                            if (e.key === "ArrowDown") {
                                e.preventDefault();
                                setAcIdx(i => (i + 1) % formulaAutocomplete.length);
                                return;
                            }
                            if (e.key === "ArrowUp") {
                                e.preventDefault();
                                setAcIdx(i => (i - 1 + formulaAutocomplete.length) % formulaAutocomplete.length);
                                return;
                            }
                            if (e.key === "Tab" || e.key === "Enter") {
                                e.preventDefault();
                                applyFormulaAutocomplete(formulaAutocomplete[acIdx % formulaAutocomplete.length].name);
                                return;
                            }
                            if (e.key === "Escape") {
                                e.preventDefault();
                                setAcDismissed(true);
                                return;
                            }
                        }
                        if (e.key === "Enter") {
                            commitCell(formulaInput);
                            setFormulaFocused(false);
                            viewportRef.current?.focus();
                        } else if (e.key === "Escape") {
                            setFormulaFocused(false);
                            viewportRef.current?.focus();
                        }
                    }}
                    placeholder={'값 또는 수식 입력 (예: =SUM(B2:B4), =SUMIF(B2:B4, ">=40000"), =VLOOKUP(...))'}
                />
                <Button size="xs" variant="secondary" onClick={() => commitCell(formulaInput)}>
                    적용
                </Button>
                {typeof selectedCell.hyperlink === "string" && selectedCell.hyperlink.trim() && (
                    <a
                        href={selectedCell.hyperlink}
                        target="_blank"
                        rel="noreferrer"
                        className="btn-xs"
                        style={{
                            textDecoration: "none",
                            color: "#2563eb",
                            borderColor: "#bfdbfe",
                            background: "#eff6ff",
                            whiteSpace: "nowrap",
                            display: "inline-flex",
                            alignItems: "center",
                            gap: 4,
                        }}
                        title={selectedCell.hyperlink}
                    >
                        <Link2 size={11} /> 링크 열기
                    </a>
                )}
                {typeof selectedCell.updatedBy === "string" && selectedCell.updatedBy && (
                    <span
                        style={{
                            fontSize: 11,
                            fontFamily: "ui-monospace, Menlo, monospace",
                            padding: "2px 8px",
                            borderRadius: 999,
                            background: "#ecfdf5",
                            color: "#065f46",
                            border: "1px solid #a7f3d0",
                            whiteSpace: "nowrap",
                            maxWidth: 260,
                            overflow: "hidden",
                            textOverflow: "ellipsis",
                        }}
                        title={typeof selectedCell.provenance === "string" && selectedCell.provenance ? `${selectedCell.updatedBy}: ${selectedCell.provenance}` : selectedCell.updatedBy}
                    >
                        🤖 {selectedCell.updatedBy}
                        {typeof selectedCell.provenance === "string" && selectedCell.provenance ? ` · ${selectedCell.provenance}` : ""}
                    </span>
                )}

                {barAcToken &&
                    renderFormulaAutocompletePopup(
                        formulaAutocomplete,
                        barAcToken.prefix,
                        applyFormulaAutocomplete,
                        {left: 108, top: "calc(100% + 4px)"},
                    )}
            </div>

            <div className="sheet-workspace-row">
                {sheetView === "kanban" ? (
                    <div className="sheet-kanban-viewport" role="region" aria-label="Bases 칸반 보드 뷰">
                        <div className="sheet-kanban-header">
                            <div style={{display: "inline-flex", alignItems: "center", gap: 8}}>
                                <Kanban size={15} color="var(--ds-primary)" />
                                <strong>Bases 칸반 보드</strong>
                                <span className="sheet-kanban-sub">
                                    그룹 기준: <code>{kanbanModel.groupHeader}</code> · 카드 {kanbanModel.cards.length}건 (CRDT 시트 실시간 양방향 동기화)
                                </span>
                            </div>
                            <button type="button" className="btn-xs" onClick={() => setSheetView("grid")}>
                                그리드로 돌아가기
                            </button>
                        </div>
                        <div className="sheet-kanban-lanes">
                            {kanbanModel.lanes.map(lane => {
                                const laneCards = kanbanModel.cards.filter(c => c.lane === lane);
                                return (
                                    <div
                                        key={lane}
                                        className="sheet-kanban-lane"
                                        onDragOver={e => e.preventDefault()}
                                        onDrop={e => {
                                            e.preventDefault();
                                            if (dragKanbanRow !== null) {
                                                handleMoveKanbanCard(dragKanbanRow, lane);
                                                setDragKanbanRow(null);
                                            }
                                        }}
                                    >
                                        <div className="sheet-kanban-lane-head">
                                            <span className="sheet-kanban-lane-title">{lane}</span>
                                            <span className="sheet-kanban-lane-count">{laneCards.length}</span>
                                        </div>
                                        <div className="sheet-kanban-cards">
                                            {laneCards.map(card => (
                                                <div
                                                    key={card.row}
                                                    className={`sheet-kanban-card ${drawerRow === card.row ? "is-active" : ""}`}
                                                    draggable
                                                    onClick={() => setDrawerRow(card.row)}
                                                    onDragStart={() => setDragKanbanRow(card.row)}
                                                    onDragEnd={() => setDragKanbanRow(null)}
                                                >
                                                    <div className="sheet-kanban-card-title">{card.title}</div>
                                                    <div className="sheet-kanban-card-metrics">
                                                        {card.metric && <strong>{card.metric}</strong>}
                                                        {card.subMetric && <span>{card.subMetric}</span>}
                                                    </div>
                                                    <div className="sheet-kanban-card-moves">
                                                        {kanbanModel.lanes
                                                            .filter(other => other !== lane)
                                                            .map(other => (
                                                                <button
                                                                    key={other}
                                                                    type="button"
                                                                    className="sheet-kanban-move-pill"
                                                                    onClick={e => {
                                                                        e.stopPropagation();
                                                                        handleMoveKanbanCard(card.row, other);
                                                                    }}
                                                                    title={`${other} 단계로 이동`}
                                                                >
                                                                    → {other}
                                                                </button>
                                                            ))}
                                                    </div>
                                                </div>
                                            ))}
                                        </div>
                                        <button
                                            type="button"
                                            className="sheet-kanban-add-btn"
                                            onClick={() => handleAddKanbanCard(lane)}
                                        >
                                            <Plus size={12} /> 새 항목 추가
                                        </button>
                                    </div>
                                );
                            })}
                        </div>
                    </div>
                ) : sheetView === "timeline" ? (
                    <div className="sheet-timeline-viewport" role="region" aria-label="Bases 타임라인(간트) 뷰">
                        <div className="sheet-kanban-header">
                            <div style={{display: "inline-flex", alignItems: "center", gap: 8, flexWrap: "wrap"}}>
                                <CalendarRange size={15} color="#09090b" />
                                <strong>Bases 타임라인 (Gantt)</strong>
                                <span className="sheet-kanban-sub">
                                    {baseDataset.timelineStart} ~ {baseDataset.timelineEnd} · 항목 {baseDataset.records.length}건
                                </span>
                            </div>
                            <div style={{display: "inline-flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                                <button
                                    type="button"
                                    className={`btn-xs ${timelineStatusFilter === "" ? "active" : ""}`}
                                    onClick={() => setTimelineStatusFilter("")}
                                >
                                    전체
                                </button>
                                {baseDataset.statusOptions.map(st => (
                                    <button
                                        key={st}
                                        type="button"
                                        className={`btn-xs ${timelineStatusFilter === st ? "active" : ""}`}
                                        onClick={() => setTimelineStatusFilter(prev => (prev === st ? "" : st))}
                                    >
                                        {st}
                                    </button>
                                ))}
                                <button
                                    type="button"
                                    className="btn-xs"
                                    onClick={() => handleAddKanbanCard(baseDataset.statusOptions[0] ?? "진행 중")}
                                >
                                    + 새 작업
                                </button>
                            </div>
                        </div>

                        <div className="sheet-gantt-table">
                            <div className="sheet-gantt-head">
                                <div className="sheet-gantt-task-col">작업 / 담당</div>
                                <div className="sheet-gantt-days">
                                    {Array.from({length: Math.min(21, baseDataset.totalDays)}, (_, i) => {
                                        const d = addDaysIso(baseDataset.timelineStart, i);
                                        return (
                                            <div key={d} className="sheet-gantt-day-cell">
                                                {d.slice(5)}
                                            </div>
                                        );
                                    })}
                                </div>
                            </div>

                            {baseDataset.records
                                .filter(r => !timelineStatusFilter || r.status === timelineStatusFilter)
                                .map(rec => {
                                    const visibleDays = Math.min(21, baseDataset.totalDays);
                                    const offsetDays = Math.max(0, diffDaysIso(baseDataset.timelineStart, rec.startDate) - 1);
                                    const leftPct = Math.min(92, (offsetDays / visibleDays) * 100);
                                    const widthPct = Math.max(8, Math.min(100 - leftPct, (rec.durationDays / visibleDays) * 100));
                                    return (
                                        <div
                                            key={rec.rowIndex}
                                            className={`sheet-gantt-row ${drawerRow === rec.rowIndex ? "is-active" : ""}`}
                                            onClick={() => setDrawerRow(rec.rowIndex)}
                                        >
                                            <div className="sheet-gantt-task-col">
                                                <div className="sheet-gantt-task-title">{rec.title}</div>
                                                <div className="sheet-gantt-task-meta">
                                                    <span>{rec.status}</span>
                                                    {rec.owner && <span>· {rec.owner}</span>}
                                                    <span>· {rec.durationDays}일</span>
                                                </div>
                                            </div>
                                            <div className="sheet-gantt-track">
                                                <div
                                                    className={`sheet-gantt-bar ${rec.status.includes("완료") || rec.status.includes("초과") ? "done" : rec.status.includes("진행") ? "progress" : ""}`}
                                                    style={{left: `${leftPct}%`, width: `${widthPct}%`}}
                                                    title={`${rec.title} (${rec.startDate} ~ ${rec.endDate}) — 클릭해 상세 편집`}
                                                >
                                                    <button
                                                        type="button"
                                                        className="gantt-shift-btn"
                                                        title="1일 앞당기기"
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            handleShiftTimelineRecord(rec.rowIndex, -1);
                                                        }}
                                                    >
                                                        ‹
                                                    </button>
                                                    <span className="gantt-bar-label">{rec.title}</span>
                                                    <button
                                                        type="button"
                                                        className="gantt-shift-btn"
                                                        title="1일 미루기"
                                                        onClick={e => {
                                                            e.stopPropagation();
                                                            handleShiftTimelineRecord(rec.rowIndex, 1);
                                                        }}
                                                    >
                                                        ›
                                                    </button>
                                                </div>
                                            </div>
                                        </div>
                                    );
                                })}
                        </div>
                    </div>
                ) : (
                <div
                    ref={viewportRef}
                    className="sheet-canvas-viewport"
                    tabIndex={0}
                    onScroll={e => {
                        setScrollTop(e.currentTarget.scrollTop);
                        setScrollLeft(e.currentTarget.scrollLeft);
                    }}
                    onKeyDown={handleGridKeyDown}
                    onPaste={handleGridPaste}
                >
                    <div style={{position: "relative", width: totalWidth, height: totalHeight}}>
                    <canvas
                        ref={canvasRef}
                        style={{position: "sticky", top: 0, left: 0, display: "block", cursor: formatPainter ? "copy" : hoverCursor}}
                        onPointerDown={handleCanvasPointerDown}
                        onPointerMove={handleCanvasPointerMove}
                        onPointerUp={handleCanvasPointerUp}
                        onDoubleClick={handleCanvasDoubleClick}
                        onContextMenu={handleCanvasContextMenu}
                    />
                    {/* Excel-Style Per-Column Checkbox Filter Popover */}
                    {openColFilter && (
                        <div
                            className="sheet-col-filter-popover no-print"
                            style={{
                                left: Math.max(8, openColFilter.left),
                                top: openColFilter.top,
                            }}
                            onPointerDown={e => e.stopPropagation()}
                        >
                            <div className="sheet-col-filter-head">
                                <strong>{colIndexToLabel(openColFilter.col)}열 필터</strong>
                                <button type="button" className="tool-btn" style={{padding: 2}} onClick={() => setOpenColFilter(null)}>
                                    <X size={12} />
                                </button>
                            </div>
                            <div className="sheet-col-filter-sort">
                                <button
                                    type="button"
                                    className="btn-xs"
                                    onClick={() => {
                                        setSelection({anchor: {row: 1, col: openColFilter.col}, focus: {row: 1, col: openColFilter.col}});
                                        handleSortColumn("asc");
                                        setOpenColFilter(null);
                                    }}
                                >
                                    <ArrowUpAZ size={12} /> 오름차순
                                </button>
                                <button
                                    type="button"
                                    className="btn-xs"
                                    onClick={() => {
                                        setSelection({anchor: {row: 1, col: openColFilter.col}, focus: {row: 1, col: openColFilter.col}});
                                        handleSortColumn("desc");
                                        setOpenColFilter(null);
                                    }}
                                >
                                    <ArrowDownZA size={12} /> 내림차순
                                </button>
                            </div>
                            <input
                                className="sheet-col-filter-search"
                                placeholder="항목 검색..."
                                value={colFilterSearch}
                                onChange={e => setColFilterSearch(e.target.value)}
                            />
                            <div className="sheet-col-filter-actions">
                                <button
                                    type="button"
                                    className="btn-xs"
                                    onClick={() =>
                                        setColumnFilters(prev => {
                                            const copy = {...prev};
                                            delete copy[openColFilter.col];
                                            return copy;
                                        })
                                    }
                                >
                                    모두 선택
                                </button>
                                <button
                                    type="button"
                                    className="btn-xs"
                                    onClick={() =>
                                        setColumnFilters(prev => ({
                                            ...prev,
                                            [openColFilter.col]: openColFilterValues.map(([lbl]) => lbl),
                                        }))
                                    }
                                >
                                    모두 해제
                                </button>
                            </div>
                            <div className="sheet-col-filter-list">
                                {openColFilterValues
                                    .filter(([lbl]) => !colFilterSearch.trim() || lbl.toLowerCase().includes(colFilterSearch.trim().toLowerCase()))
                                    .map(([lbl, cnt]) => {
                                        const excluded = columnFilters[openColFilter.col] ?? [];
                                        const checked = !excluded.includes(lbl);
                                        return (
                                            <label key={lbl} className="sheet-col-filter-item">
                                                <input
                                                    type="checkbox"
                                                    checked={checked}
                                                    onChange={() => {
                                                        setColumnFilters(prev => {
                                                            const cur = prev[openColFilter.col] ?? [];
                                                            const next = checked
                                                                ? [...cur, lbl]
                                                                : cur.filter(v => v !== lbl);
                                                            if (next.length === 0) {
                                                                const copy = {...prev};
                                                                delete copy[openColFilter.col];
                                                                return copy;
                                                            }
                                                            return {...prev, [openColFilter.col]: next};
                                                        });
                                                    }}
                                                />
                                                <span className="sheet-col-filter-lbl">{lbl}</span>
                                                <span className="sheet-col-filter-cnt">{cnt}</span>
                                            </label>
                                        );
                                    })}
                            </div>
                        </div>
                    )}
                    {/* Excel-Style Right-Click Context Menu */}
                    {sheetContextMenu && (
                        <div
                            className="office-ctx-menu no-print"
                            style={{
                                left: Math.min(sheetContextMenu.clientX, window.innerWidth - 230),
                                top: Math.min(sheetContextMenu.clientY, window.innerHeight - 360),
                            }}
                            onClick={e => e.stopPropagation()}
                            onPointerDown={e => e.stopPropagation()}
                        >
                            <button
                                type="button"
                                onClick={() => {
                                    copySelectionTsv(true);
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Scissors size={13} /> 잘라내기 <span>⌘X</span>
                            </button>
                            <button
                                type="button"
                                onClick={() => {
                                    copySelectionTsv(false);
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Copy size={13} /> 복사 <span>⌘C</span>
                            </button>
                            <button
                                type="button"
                                onClick={() => {
                                    void navigator.clipboard?.readText().then(t => pasteTsvText(t)).catch(() => {});
                                    setSheetContextMenu(null);
                                }}
                            >
                                <ClipboardPaste size={13} /> 붙여넣기 <span>⌘V</span>
                            </button>
                            <div className="office-ctx-sep" />
                            <button
                                type="button"
                                onClick={() => {
                                    unit.insertRows(sheetContextMenu.row, 1);
                                    onSheetMutated();
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Rows3 size={13} /> 위에 행 삽입
                            </button>
                            <button
                                type="button"
                                onClick={() => {
                                    unit.deleteRows(sheetContextMenu.row, 1);
                                    onSheetMutated();
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Trash2 size={13} /> 현재 행 삭제
                            </button>
                            <button
                                type="button"
                                onClick={() => {
                                    unit.insertColumns(sheetContextMenu.col, 1);
                                    onSheetMutated();
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Columns3 size={13} /> 왼쪽에 열 삽입
                            </button>
                            <button
                                type="button"
                                onClick={() => {
                                    handleAutoFitCol(sheetContextMenu.col);
                                    setSheetContextMenu(null);
                                }}
                            >
                                <SlidersHorizontal size={13} /> 열 너비 자동 맞춤
                            </button>
                            <div className="office-ctx-sep" />
                            <button
                                type="button"
                                onClick={() => {
                                    handleToggleMerge();
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Combine size={13} /> 셀 병합 / 해제
                            </button>
                            <button
                                type="button"
                                onClick={() => {
                                    applyBorderPreset(selectedCell.border ? "" : "all");
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Grid2X2 size={13} /> {selectedCell.border ? "테두리 제거" : "전체 테두리"}
                            </button>
                            <button
                                type="button"
                                onClick={() => {
                                    handleToggleWrapText();
                                    setSheetContextMenu(null);
                                }}
                            >
                                <WrapText size={13} /> 텍스트 줄바꿈
                            </button>
                            <button
                                type="button"
                                onClick={() => {
                                    setNoteDraft(typeof selectedCell.note === "string" ? selectedCell.note : "");
                                    setNoteEditorOpen(true);
                                    setSheetContextMenu(null);
                                }}
                            >
                                <MessageSquarePlus size={13} /> 셀 메모 편집
                            </button>
                            <div className="office-ctx-sep" />
                            <button
                                type="button"
                                onClick={() => {
                                    applyPatchToSelection({
                                        bold: false,
                                        italic: false,
                                        fill: "",
                                        textColor: "",
                                        align: "",
                                        numberFormat: "",
                                        border: "",
                                        wrapText: false,
                                    });
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Eraser size={13} /> 서식 지우기
                            </button>
                            <button
                                type="button"
                                className="danger"
                                onClick={() => {
                                    clearSelectionValues();
                                    setSheetContextMenu(null);
                                }}
                            >
                                <Trash2 size={13} /> 값 지우기 <span>Del</span>
                            </button>
                        </div>
                    )}
                    {dropdownCell && (
                        <div
                            className="sheet-val-dropdown no-print"
                            role="listbox"
                            aria-label="셀 데이터 유효성 드롭다운"
                            style={{
                                left: colOffsets[dropdownCell.col],
                                top: rowOffsets[dropdownCell.row + 1] + 2,
                                minWidth: colWidths[dropdownCell.col],
                            }}
                        >
                            {dropdownCell.options.map(opt => (
                                <button
                                    key={opt}
                                    type="button"
                                    role="option"
                                    className="sheet-val-option"
                                    onClick={() => {
                                        const toneColor = opt.includes("초과") || opt.includes("완료")
                                            ? "#059669"
                                            : opt.includes("진행")
                                              ? "#d97706"
                                              : "#dc2626";
                                        unit.setCell(dropdownCell.row, dropdownCell.col, {
                                            formula: "",
                                            value: opt,
                                            textColor: toneColor,
                                        });
                                        setDropdownCell(null);
                                        onSheetMutated();
                                    }}
                                >
                                    {opt}
                                </button>
                            ))}
                        </div>
                    )}
                    {editing && (() => {
                        const inlineLeft = freezeFirstCol && selected.col === 0 ? scrollLeft + ROW_HEADER_W : colOffsets[selected.col];
                        const inlineTop = freezeTopRow && selected.row === 0 ? scrollTop + COL_HEADER_H : rowOffsets[selected.row];
                        const inlineH = rowHeights[selected.row];
                        return (
                            <>
                                <input
                                    ref={inlineEditorRef}
                                    autoFocus
                                    className="sheet-dom-overlay"
                                    style={{
                                        left: inlineLeft,
                                        top: inlineTop,
                                        width: colWidths[selected.col],
                                        height: inlineH,
                                    }}
                                    value={draft}
                                    onFocus={e => {
                                        inlineCommittedRef.current = false;
                                        setInlineCaret(e.currentTarget.selectionStart ?? e.currentTarget.value.length);
                                    }}
                                    onChange={e => {
                                        setDraft(e.target.value);
                                        setInlineCaret(e.target.selectionStart ?? e.target.value.length);
                                        setAcDismissed(false);
                                        setAcIdx(0);
                                    }}
                                    onClick={e => {
                                        setInlineCaret(e.currentTarget.selectionStart ?? e.currentTarget.value.length);
                                        setAcDismissed(false);
                                    }}
                                    onKeyUp={e => {
                                        if (e.key !== "ArrowDown" && e.key !== "ArrowUp" && e.key !== "Escape" && e.key !== "Enter" && e.key !== "Tab") {
                                            setInlineCaret(e.currentTarget.selectionStart ?? e.currentTarget.value.length);
                                        }
                                    }}
                                    onBlur={() => {
                                        if (!formulaBlurGuardRef.current && !inlineCommittedRef.current) {
                                            inlineCommittedRef.current = true;
                                            commitCell(draft);
                                        }
                                    }}
                                    onKeyDown={e => {
                                        if (inlineAutocomplete.length > 0) {
                                            if (e.key === "ArrowDown") {
                                                e.preventDefault();
                                                setAcIdx(i => (i + 1) % inlineAutocomplete.length);
                                                return;
                                            }
                                            if (e.key === "ArrowUp") {
                                                e.preventDefault();
                                                setAcIdx(i => (i - 1 + inlineAutocomplete.length) % inlineAutocomplete.length);
                                                return;
                                            }
                                            if (e.key === "Tab" || e.key === "Enter") {
                                                e.preventDefault();
                                                applyInlineAutocomplete(inlineAutocomplete[acIdx % inlineAutocomplete.length].name);
                                                return;
                                            }
                                            if (e.key === "Escape") {
                                                e.preventDefault();
                                                setAcDismissed(true);
                                                return;
                                            }
                                        }
                                        if (e.key === "Enter") {
                                            e.preventDefault();
                                            inlineCommittedRef.current = true;
                                            commitCell(draft);
                                            const nextRow = Math.min(VISIBLE_ROWS - 1, selected.row + 1);
                                            setSelection({anchor: {row: nextRow, col: selected.col}, focus: {row: nextRow, col: selected.col}});
                                            viewportRef.current?.focus();
                                        } else if (e.key === "Tab") {
                                            e.preventDefault();
                                            inlineCommittedRef.current = true;
                                            commitCell(draft);
                                            const nextCol = Math.min(VISIBLE_COLS - 1, selected.col + 1);
                                            setSelection({anchor: {row: selected.row, col: nextCol}, focus: {row: selected.row, col: nextCol}});
                                            viewportRef.current?.focus();
                                        } else if (e.key === "Escape") {
                                            inlineCommittedRef.current = true;
                                            setEditing(false);
                                            viewportRef.current?.focus();
                                        }
                                    }}
                                />
                                {inlineAcToken &&
                                    renderFormulaAutocompletePopup(
                                        inlineAutocomplete,
                                        inlineAcToken.prefix,
                                        applyInlineAutocomplete,
                                        {
                                            left: Math.min(inlineLeft, Math.max(ROW_HEADER_W, totalWidth - 432)),
                                            top: inlineTop + inlineH + 4,
                                        },
                                    )}
                            </>
                        );
                    })()}
                    </div>
                </div>
                )}

                {/* Live Interactive SVG Chart Panel */}
                {chartOpen && sheetView === "grid" && (
                    <aside className="sheet-chart-panel no-print">
                        <div className="sheet-chart-header">
                            <span style={{display: "inline-flex", alignItems: "center", gap: 6, fontWeight: 700, fontSize: 12, color: "#0f172a"}}>
                                <BarChart3 size={14} color="#059669" /> 실시간 데이터 차트
                            </span>
                            <button type="button" className="tool-btn" style={{padding: 2}} onClick={() => setChartOpen(false)} title="차트 닫기">
                                <X size={13} />
                            </button>
                        </div>
                        <div className="chart-type-tabs chart-type-tabs-4" role="tablist" aria-label="분석 패널 탭">
                            <button type="button" role="tab" aria-selected={chartKind === "bar"} className={`chart-type-btn ${chartKind === "bar" ? "active" : ""}`} onClick={() => setChartKind("bar")}>
                                <BarChart3 size={12} /> 막대
                            </button>
                            <button type="button" role="tab" aria-selected={chartKind === "line"} className={`chart-type-btn ${chartKind === "line" ? "active" : ""}`} onClick={() => setChartKind("line")}>
                                <TrendingUp size={12} /> 선
                            </button>
                            <button type="button" role="tab" aria-selected={chartKind === "donut"} className={`chart-type-btn ${chartKind === "donut" ? "active" : ""}`} onClick={() => setChartKind("donut")}>
                                <PieChart size={12} /> 도넛
                            </button>
                            <button type="button" role="tab" aria-selected={chartKind === "pivot"} className={`chart-type-btn ${chartKind === "pivot" ? "active" : ""}`} onClick={() => setChartKind("pivot")}>
                                <Table2 size={12} /> 피벗
                            </button>
                        </div>
                        {chartKind === "pivot" ? (
                            <div className="pivot-panel-body">
                                <div className="pivot-controls">
                                    <label>
                                        <span>그룹 열</span>
                                        <select className="ribbon-select" value={pivotGroupCol} onChange={e => setPivotGroupCol(Number(e.target.value))}>
                                            {[0, 1, 2, 3].map(c => (
                                                <option key={c} value={c}>{colIndexToLabel(c)}열 ({String(evaluator.evaluateCell(0, c) ?? c)})</option>
                                            ))}
                                        </select>
                                    </label>
                                    <label>
                                        <span>집계 열</span>
                                        <select className="ribbon-select" value={pivotValueCol} onChange={e => setPivotValueCol(Number(e.target.value))}>
                                            {[1, 2].map(c => (
                                                <option key={c} value={c}>{colIndexToLabel(c)}열 ({String(evaluator.evaluateCell(0, c) ?? c)})</option>
                                            ))}
                                        </select>
                                    </label>
                                </div>
                                {pivotSummary.groups.length === 0 ? (
                                    <div className="sheet-chart-empty">선택한 열 조합으로 집계할 숫자 데이터가 없습니다.</div>
                                ) : (
                                    <table className="pivot-mini-table">
                                        <thead>
                                            <tr>
                                                <th>{pivotSummary.groupByLabel}</th>
                                                <th style={{textAlign: "right"}}>건수</th>
                                                <th style={{textAlign: "right"}}>합계</th>
                                            </tr>
                                        </thead>
                                        <tbody>
                                            {pivotSummary.groups.map(g => (
                                                <tr key={g.groupKey}>
                                                    <td>{g.groupKey}</td>
                                                    <td style={{textAlign: "right"}}>{g.count}</td>
                                                    <td style={{textAlign: "right", fontWeight: 700}}>{Math.round(g.sum).toLocaleString("ko-KR")}</td>
                                                </tr>
                                            ))}
                                        </tbody>
                                        <tfoot>
                                            <tr>
                                                <td>총합계</td>
                                                <td style={{textAlign: "right"}}>{pivotSummary.totalCount}</td>
                                                <td style={{textAlign: "right"}}>{Math.round(pivotSummary.grandTotal).toLocaleString("ko-KR")}</td>
                                            </tr>
                                        </tfoot>
                                    </table>
                                )}
                                <button
                                    type="button"
                                    className="btn-xs btn-accept"
                                    style={{width: "100%", marginTop: 8, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}}
                                    onClick={handleMaterializePivotSheet}
                                    disabled={pivotSummary.groups.length === 0}
                                >
                                    <Plus size={12} /> 피벗 시트 탭 생성
                                </button>
                            </div>
                        ) : (
                        <>
                        <div className="sheet-chart-sub">
                            {normSel.r1 > normSel.r0 ? `선택 범위 ${formatRangeRef(selection)} 연동` : "기본 매출 범위 A2:B4 실시간 연동"}
                        </div>
                        {chartData.length === 0 ? (
                            <div className="sheet-chart-empty">
                                숫자가 포함된 2개 열(예: A2:B4)을 드래그하면 실시간 차트가 그려집니다.
                            </div>
                        ) : chartKind === "bar" ? (
                            <div className="sheet-chart-bars">
                                {chartData.map((item, idx) => {
                                    const pct = Math.max(4, Math.round((Math.abs(item.value) / maxChartVal) * 100));
                                    return (
                                        <div key={`${item.label}-${idx}`} className="chart-bar-row">
                                            <div className="chart-bar-meta">
                                                <span className="chart-bar-label">{item.label}</span>
                                                <span className="chart-bar-val">{item.value.toLocaleString("ko-KR")}</span>
                                            </div>
                                            <div className="chart-bar-track">
                                                <div
                                                    className="chart-bar-fill"
                                                    style={{width: `${pct}%`, background: CHART_PALETTE[idx % CHART_PALETTE.length]}}
                                                />
                                            </div>
                                        </div>
                                    );
                                })}
                            </div>
                        ) : chartKind === "line" ? (
                            (() => {
                                const w = 246;
                                const h = 156;
                                const padX = 24;
                                const padY = 22;
                                const pts = chartData.map((d, i) => {
                                    const x =
                                        chartData.length === 1
                                            ? w / 2
                                            : padX + (i / (chartData.length - 1)) * (w - padX * 2);
                                    const y = h - padY - (Math.abs(d.value) / maxChartVal) * (h - padY * 2);
                                    return {x, y, ...d};
                                });
                                const linePts = pts.map(p => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
                                const areaPts = `${pts[0].x.toFixed(1)},${h - padY} ${linePts} ${pts[pts.length - 1].x.toFixed(1)},${h - padY}`;
                                return (
                                    <div className="chart-svg-wrap">
                                        <svg width="100%" viewBox={`0 0 ${w} ${h + 22}`} role="img" aria-label="꺾은선 차트">
                                            <defs>
                                                <linearGradient id="sheetLineFill" x1="0" y1="0" x2="0" y2="1">
                                                    <stop offset="0%" stopColor="#2563eb" stopOpacity="0.28" />
                                                    <stop offset="100%" stopColor="#2563eb" stopOpacity="0.02" />
                                                </linearGradient>
                                            </defs>
                                            <line x1={padX} y1={h - padY} x2={w - padX} y2={h - padY} stroke="#e2e8f0" strokeWidth="1" />
                                            <polygon points={areaPts} fill="url(#sheetLineFill)" />
                                            <polyline points={linePts} fill="none" stroke="#2563eb" strokeWidth="2.5" strokeLinejoin="round" strokeLinecap="round" />
                                            {pts.map((p, i) => (
                                                <g key={i}>
                                                    <circle cx={p.x} cy={p.y} r="4.5" fill="#ffffff" stroke="#2563eb" strokeWidth="2.2" />
                                                    <text x={p.x} y={p.y - 9} textAnchor="middle" fontSize="9.5" fontWeight="700" fill="#1e293b">
                                                        {Math.round(p.value / 1_000_000) >= 1
                                                            ? `${(p.value / 1_000_000).toFixed(0)}M`
                                                            : p.value.toLocaleString("ko-KR")}
                                                    </text>
                                                    <text x={p.x} y={h - 4} textAnchor="middle" fontSize="9.5" fill="#64748b">
                                                        {p.label.slice(0, 7)}
                                                    </text>
                                                </g>
                                            ))}
                                        </svg>
                                    </div>
                                );
                            })()
                        ) : (
                            (() => {
                                const total = Math.max(1, chartData.reduce((s, d) => s + Math.abs(d.value), 0));
                                const r = 52;
                                const circ = 2 * Math.PI * r;
                                let offset = 0;
                                return (
                                    <div className="chart-donut-wrap">
                                        <svg width="144" height="144" viewBox="0 0 144 144" role="img" aria-label="도넛 차트">
                                            <circle cx="72" cy="72" r={r} fill="none" stroke="#f1f5f9" strokeWidth="18" />
                                            {chartData.map((item, idx) => {
                                                const frac = Math.abs(item.value) / total;
                                                const segLen = frac * circ;
                                                const dashOffset = -offset;
                                                offset += segLen;
                                                return (
                                                    <circle
                                                        key={idx}
                                                        cx="72"
                                                        cy="72"
                                                        r={r}
                                                        fill="none"
                                                        stroke={CHART_PALETTE[idx % CHART_PALETTE.length]}
                                                        strokeWidth="18"
                                                        strokeDasharray={`${segLen} ${circ - segLen}`}
                                                        strokeDashoffset={dashOffset}
                                                        transform="rotate(-90 72 72)"
                                                    />
                                                );
                                            })}
                                            <text x="72" y="68" textAnchor="middle" fontSize="10" fill="#64748b">합계</text>
                                            <text x="72" y="84" textAnchor="middle" fontSize="12" fontWeight="800" fill="#0f172a">
                                                {total >= 1_000_000 ? `${(total / 1_000_000).toFixed(1)}M` : total.toLocaleString("ko-KR")}
                                            </text>
                                        </svg>
                                        <div className="chart-donut-legend">
                                            {chartData.map((item, idx) => (
                                                <div key={idx} className="chart-legend-row">
                                                    <span className="chart-legend-dot" style={{background: CHART_PALETTE[idx % CHART_PALETTE.length]}} />
                                                    <span className="chart-legend-label">{item.label}</span>
                                                    <span className="chart-legend-pct">{Math.round((Math.abs(item.value) / total) * 100)}%</span>
                                                </div>
                                            ))}
                                        </div>
                                    </div>
                                );
                            })()
                        )}
                        </>
                        )}
                        <div className="sheet-chart-hint">
                            셀 값을 수정하거나 우하단 파란 핸들을 드래그해 자동 채우기(AutoFill)하면 차트가 즉시 갱신됩니다.
                        </div>
                    </aside>
                )}

                {activeDrawerRecord && sheetView !== "grid" && (
                    <aside className="bases-record-drawer no-print" aria-label="항목 상세 편집">
                        <div className="bases-drawer-head">
                            <div>
                                <span className="site-mono-tag">ROW {activeDrawerRecord.rowIndex + 1}</span>
                                <strong>{activeDrawerRecord.title}</strong>
                            </div>
                            <button
                                type="button"
                                className="tool-btn"
                                onClick={() => setDrawerRow(null)}
                                title="상세 닫기"
                            >
                                <X size={14} />
                            </button>
                        </div>
                        <div className="bases-drawer-body">
                            {activeDrawerRecord.fields.map(field => {
                                const isFormula = Boolean(field.formula);
                                return (
                                    <label key={field.col} className="bases-field-row">
                                        <span className="bases-field-label">
                                            {field.header}
                                            <code>{colIndexToLabel(field.col)}{activeDrawerRecord.rowIndex + 1}</code>
                                        </span>
                                        {field.validation?.type === "list" ? (
                                            <select
                                                className="bases-field-input"
                                                value={field.formatted}
                                                onChange={e => {
                                                    unit.setCell(activeDrawerRecord.rowIndex, field.col, {
                                                        value: e.target.value,
                                                        formula: "",
                                                    });
                                                    onSheetMutated?.();
                                                }}
                                            >
                                                {field.validation.options.map(opt => (
                                                    <option key={opt} value={opt}>{opt}</option>
                                                ))}
                                            </select>
                                        ) : (
                                            <input
                                                className="bases-field-input"
                                                type={/^\d{4}-\d{2}-\d{2}$/.test(field.formatted) ? "date" : "text"}
                                                value={isFormula ? field.formula : field.rawValue === null || field.rawValue === undefined ? "" : String(field.rawValue)}
                                                onChange={e => {
                                                    const raw = e.target.value;
                                                    if (raw.trim().startsWith("=")) {
                                                        unit.setCell(activeDrawerRecord.rowIndex, field.col, {formula: raw.trim(), value: null});
                                                    } else {
                                                        const num = Number(raw);
                                                        const val = raw.trim() !== "" && !Number.isNaN(num) && !/^\d{4}-\d{2}-\d{2}$/.test(raw) ? num : raw;
                                                        unit.setCell(activeDrawerRecord.rowIndex, field.col, {value: val, formula: ""});
                                                    }
                                                    onSheetMutated?.();
                                                }}
                                            />
                                        )}
                                    </label>
                                );
                            })}
                            <label className="bases-field-row">
                                <span className="bases-field-label">상세 메모</span>
                                <textarea
                                    rows={3}
                                    className="bases-field-input"
                                    value={activeDrawerRecord.note}
                                    placeholder="이 항목에 대한 컨텍스트나 검토 메모를 입력하세요..."
                                    onChange={e => {
                                        unit.setCell(activeDrawerRecord.rowIndex, 0, {note: e.target.value});
                                        onSheetMutated?.();
                                    }}
                                />
                            </label>
                        </div>
                        <div className="bases-drawer-foot">
                            <button
                                type="button"
                                className="btn-xs"
                                onClick={() => {
                                    setSelection({
                                        anchor: {row: activeDrawerRecord.rowIndex, col: 0},
                                        focus: {row: activeDrawerRecord.rowIndex, col: 0},
                                    });
                                    setSheetView("grid");
                                    setDrawerRow(null);
                                }}
                            >
                                시트 셀에서 보기
                            </button>
                            <button
                                type="button"
                                className="btn-xs btn-reject"
                                onClick={() => {
                                    for (const f of activeDrawerRecord.fields) {
                                        unit.setCell(activeDrawerRecord.rowIndex, f.col, {value: null, formula: "", note: ""});
                                    }
                                    setDrawerRow(null);
                                    onSheetMutated?.();
                                }}
                            >
                                항목 삭제
                            </button>
                        </div>
                    </aside>
                )}
            </div>

            <div
                className="sheet-tabs-bar"
                style={{
                    height: 32,
                    minHeight: 32,
                    background: "var(--ds-bg-subtle)",
                    borderTop: "1px solid var(--ds-border)",
                }}
            >
                <div className="sheet-tabs-list" role="tablist" aria-label="시트 탭">
                    {workspace && workspaceSheetMetas
                        ? workspaceSheetMetas.map(meta => {
                              const isActive = meta.id === unit.id;
                              return (
                                  <button
                                      key={meta.id}
                                      type="button"
                                      role="tab"
                                      aria-selected={isActive}
                                      className={`sheet-tab-pill ${isActive ? "active" : "inactive"}`}
                                      style={{
                                          height: 24,
                                          padding: "0 10px",
                                          fontSize: 11.5,
                                          fontWeight: isActive ? 600 : 500,
                                          background: isActive ? "var(--ds-bg-surface)" : "transparent",
                                          color: isActive ? "var(--ds-text)" : "var(--ds-text-muted)",
                                          border: isActive ? "1px solid var(--ds-border)" : "1px solid transparent",
                                          borderBottom: isActive ? "2px solid var(--ds-primary)" : "1px solid transparent",
                                          borderRadius: 5,
                                      }}
                                      onClick={() => {
                                          setEditing(false);
                                          setSelection({anchor: {row: 1, col: 0}, focus: {row: 1, col: 0}});
                                          if (onSelectSheet) {
                                              onSelectSheet(meta.id);
                                          } else {
                                              setLocalWsSheetId(meta.id);
                                          }
                                      }}
                                      onDoubleClick={() => {
                                          const nextName = window.prompt("시트 이름 변경", meta.title);
                                          if (nextName && nextName.trim()) {
                                              try {
                                                  workspace.renameUnit(meta.id, nextName.trim());
                                                  setWsTabVersion(v => v + 1);
                                                  onSheetMutated();
                                              } catch {
                                                  // Ignore if external unit
                                              }
                                          }
                                      }}
                                      title="클릭하여 시트 전환 · 더블클릭하여 이름 변경"
                                  >
                                      {meta.title}
                                  </button>
                              );
                          })
                        : tabs.map((tab, idx) => {
                              const isActive = idx === safeTabIdx;
                              return (
                                  <button
                                      key={tab.id}
                                      type="button"
                                      role="tab"
                                      aria-selected={isActive}
                                      className={`sheet-tab-pill ${isActive ? "active" : "inactive"}`}
                                      style={{
                                          height: 24,
                                          padding: "0 10px",
                                          fontSize: 11.5,
                                          fontWeight: isActive ? 600 : 500,
                                          background: isActive ? "var(--ds-bg-surface)" : "transparent",
                                          color: isActive ? "var(--ds-text)" : "var(--ds-text-muted)",
                                          border: isActive ? "1px solid var(--ds-border)" : "1px solid transparent",
                                          borderBottom: isActive ? "2px solid var(--ds-primary)" : "1px solid transparent",
                                          borderRadius: 5,
                                      }}
                                      onClick={() => {
                                          setActiveTabIdx(idx);
                                          setEditing(false);
                                          setSelection({anchor: {row: 1, col: 0}, focus: {row: 1, col: 0}});
                                      }}
                                      onDoubleClick={() => {
                                          const nextName = window.prompt("시트 이름 변경", tab.name);
                                          if (nextName && nextName.trim()) {
                                              setTabs(prev => prev.map((t, i) => (i === idx ? {...t, name: nextName.trim()} : t)));
                                          }
                                      }}
                                      title="클릭하여 시트 전환 · 더블클릭하여 이름 변경"
                                  >
                                      {tab.name}
                                  </button>
                              );
                          })}
                    <button
                        type="button"
                        className="sheet-tab-add"
                        style={{
                            width: 24,
                            height: 24,
                            background: "var(--ds-bg-surface)",
                            border: "1px solid var(--ds-border)",
                            color: "var(--ds-text)",
                            borderRadius: 5,
                        }}
                        onClick={handleAddSheetTab}
                        title={workspace ? "워크스페이스에 새 시트 탭 추가" : "새 시트 탭 추가"}
                    >
                        <Plus size={13} />
                    </button>
                </div>
                <span style={{color: "var(--ds-text-muted)", fontSize: 11, display: "inline-flex", alignItems: "center", gap: 8, position: "relative"}}>
                    <span>
                        {colIndexToLabel(selected.col)}{selected.row + 1} 계산값:{" "}
                        <strong style={{color: "var(--ds-text)"}}>
                            {selectedEval === null || selectedEval === undefined
                                ? "-"
                                : formatCellValue(selectedEval, activeFmt)}
                        </strong>
                    </span>
                    <Button
                        size="xs"
                        variant="secondary"
                        style={{height: 20, padding: "0 7px", fontSize: 10.5}}
                        onClick={() => {
                            setNoteDraft(typeof selectedCell.note === "string" ? selectedCell.note : "");
                            setNoteEditorOpen(o => !o);
                        }}
                        title="현재 셀에 메모 추가 또는 수정"
                    >
                        {selectedCell.note ? `메모: ${String(selectedCell.note).slice(0, 18)}` : "+ 메모"}
                    </Button>
                    {noteEditorOpen && (
                        <div
                            className="ribbon-popover no-print"
                            style={{left: 0, bottom: 28, top: "auto", width: 256, zIndex: 8600}}
                        >
                            <div style={{display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6}}>
                                <span className="popover-label" style={{marginBottom: 0}}>
                                    {colIndexToLabel(selected.col)}{selected.row + 1} 셀 메모
                                </span>
                                <button type="button" className="tool-btn" style={{padding: 2}} onClick={() => setNoteEditorOpen(false)}>
                                    <X size={12} />
                                </button>
                            </div>
                            <textarea
                                rows={3}
                                style={{width: "100%", boxSizing: "border-box", fontSize: 12, padding: 6, borderRadius: 6, border: "1px solid #cbd5e1", resize: "vertical"}}
                                value={noteDraft}
                                onChange={e => setNoteDraft(e.target.value)}
                                placeholder="셀에 대한 설명이나 수식 메모를 입력하세요..."
                            />
                            <div style={{display: "flex", justifyContent: "flex-end", gap: 6, marginTop: 6}}>
                                {selectedCell.note && (
                                    <button
                                        type="button"
                                        className="btn-xs"
                                        onClick={() => {
                                            unit.setCell(selected.row, selected.col, {note: ""});
                                            setNoteEditorOpen(false);
                                            onSheetMutated?.();
                                        }}
                                    >
                                        삭제
                                    </button>
                                )}
                                <button
                                    type="button"
                                    className="btn-xs btn-accept"
                                    onClick={() => {
                                        unit.setCell(selected.row, selected.col, {note: noteDraft.trim()});
                                        setNoteEditorOpen(false);
                                        onSheetMutated?.();
                                    }}
                                >
                                    저장
                                </button>
                            </div>
                        </div>
                    )}
                </span>

                <div className="sheet-agg-bar">
                    <span>개수: <strong>{rangeSummary.count}</strong></span>
                    {rangeSummary.numCount > 0 && (
                        <>
                            <span>합계: <strong>{rangeSummary.sum.toLocaleString("ko-KR")}</strong></span>
                            <span>평균: <strong>{Number(rangeSummary.avg.toFixed(1)).toLocaleString("ko-KR")}</strong></span>
                        </>
                    )}
                </div>
            </div>
        </div>
    );
}

export default SheetStage;
