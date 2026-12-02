import {useEffect, useMemo, useRef, useState} from "react";
import {
    AlignCenter,
    AlignCenterHorizontal,
    AlignCenterVertical,
    AlignEndHorizontal,
    AlignEndVertical,
    AlignHorizontalDistributeCenter,
    AlignLeft,
    AlignRight,
    AlignStartHorizontal,
    AlignStartVertical,
    AlignVerticalDistributeCenter,
    ArrowDown,
    ArrowRight,
    ArrowUp,
    BarChart3,
    BringToFront,
    ChevronDown,
    ChevronLeft,
    ChevronRight,
    Circle,
    Columns2,
    Copy,
    Database,
    Diamond,
    Download,
    Eye,
    EyeOff,
    FileText,
    Group,
    Image as ImageIcon,
    ImagePlus,
    Layers,
    LayoutGrid,
    LayoutTemplate,
    Link2,
    Lock,
    Minus,
    Palette,
    PanelBottom,
    PanelLeft,
    Pause,
    PieChart,
    Play,
    Plus,
    Printer,
    Redo2,
    RotateCcw,
    RotateCw,
    SendToBack,
    SlidersHorizontal,
    Sparkles,
    Square,
    SquarePlus,
    Table2,
    Timer,
    Trash2,
    TrendingUp,
    Triangle,
    Type,
    Undo2,
    Ungroup,
    Unlock,
    Upload,
    X,
    ZoomIn,
    ZoomOut,
} from "lucide-react";
import type {NodeJSON} from "@barocss/doc-sync";
import {renderSlideUnitSvg} from "@barocss/office-sdk";
import {
    SLIDE_LAYOUT_TEMPLATES,
    addChart,
    addImage,
    addShape,
    addTable,
    addTextBox,
    alignObjects,
    appendSlide,
    appendSlideFromTemplate,
    bringToFront,
    cloneSlideObjectNodes,
    computeConnectorFrame,
    connectSlideObjects,
    createShapeNode,
    deleteSlide,
    deleteSlideObjects,
    duplicateSlide,
    duplicateSlideObjects,
    extractSlideDeck,
    groupSlideObjects,
    pasteSlideObjectNodes,
    pptxBytesToSlideNodes,
    reorderSlide,
    sendToBack,
    slidesToPptxBytes,
    snapFrameToGuides,
    syncSlideConnectors,
    ungroupSlideObjects,
    updateObjectFrame,
    updateObjectMeta,
    updateShapeStyle,
    updateSlideBackground,
    updateSlideChart,
    updateSlideNotes,
    updateSlideTable,
    updateSlideTransition,
    updateTextBoxContent,
    updateTextBoxStyle,
} from "@barocss/office-slide";
import type {
    SlideAlignMode,
    SlideChartKind,
    SlideFrame,
    SlideObjectView,
    SlideShapeKind,
    SlideTemplateId,
    SlideTransitionKind,
    SlideView,
    SpacingGuide,
} from "@barocss/office-slide";
import type {DocUnit, Workspace} from "@barocss/office-core";
import {resolveSheetChartData} from "@barocss/office-sdk";
import {formatBindingDisplay} from "@barocss/office-sdk";
import {Button, DropdownMenu, IconButton, ToolbarDivider} from "../ui/index.tsx";

interface SlideStageProps {
    unit: DocUnit;
    workspace?: Workspace;
    look?: "space" | "classic";
    onSyncBindings?: () => void;
    onGenerateFromDoc?: () => void;
}

type ResizeHandle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";

type DragState =
    | {
          mode: "move";
          items: Array<{id: string; path: number[]; startFrame: SlideFrame}>;
          primaryId: string;
          startClientX: number;
          startClientY: number;
      }
    | {
          mode: "resize";
          handle: ResizeHandle;
          objectPath: number[];
          objectId: string;
          startClientX: number;
          startClientY: number;
          startFrame: SlideFrame;
      }
    | {
          mode: "rotate";
          objectPath: number[];
          objectId: string;
          startClientX: number;
          startClientY: number;
          startFrame: SlideFrame;
          centerClientX: number;
          centerClientY: number;
      }
    | {
          mode: "marquee";
          startX: number;
          startY: number;
      };

const SWATCHES = ["#ffffff", "#fafafa", "#f4f4f5", "#eff6ff", "#ecfdf5", "#e4e4e7", "#27272a", "#18181b"];
const STROKE_SWATCHES = ["#18181b", "#2563eb", "#16a34a", "#52525b", "#71717a", "#e4e4e7", "#dc2626"];
const TEXT_SWATCHES = ["", "#18181b", "#52525b", "#71717a", "#ffffff", "#2563eb", "#16a34a", "#dc2626"];

interface SlideThemeSpec {
    id: string;
    name: string;
    desc: string;
    background: string;
    textColor: string;
    cards: Array<{fill: string; stroke: string}>;
}

const SLIDE_THEMES: SlideThemeSpec[] = [
    {
        id: "swiss-minimal",
        name: "Swiss Minimal",
        desc: "정갈한 모노크롬 Zinc · 화이트",
        background: "#ffffff",
        textColor: "#18181b",
        cards: [
            {fill: "#fafafa", stroke: "#e4e4e7"},
            {fill: "#ffffff", stroke: "#18181b"},
            {fill: "#f4f4f5", stroke: "#d4d4d8"},
        ],
    },
    {
        id: "clean-paper",
        name: "Clean Paper",
        desc: "화이트 & 포인트 블루 덱",
        background: "#ffffff",
        textColor: "#18181b",
        cards: [
            {fill: "#fafafa", stroke: "#e4e4e7"},
            {fill: "#eff6ff", stroke: "#2563eb"},
            {fill: "#ecfdf5", stroke: "#16a34a"},
        ],
    },
    {
        id: "executive-navy",
        name: "Executive Dark",
        desc: "임원 보고용 다크 차콜",
        background: "#18181b",
        textColor: "#fafafa",
        cards: [
            {fill: "#27272a", stroke: "#3f3f46"},
            {fill: "#27272a", stroke: "#2563eb"},
            {fill: "#27272a", stroke: "#71717a"},
        ],
    },
    {
        id: "soft-zinc",
        name: "Soft Zinc",
        desc: "차분한 라이트 그레이 캔버스",
        background: "#fafafa",
        textColor: "#18181b",
        cards: [
            {fill: "#ffffff", stroke: "#e4e4e7"},
            {fill: "#ffffff", stroke: "#18181b"},
            {fill: "#f4f4f5", stroke: "#d4d4d8"},
        ],
    },
];

function isDarkHex(hex: string): boolean {
    const clean = hex.replace("#", "");
    if (clean.length !== 6) return false;
    const r = Number.parseInt(clean.slice(0, 2), 16);
    const g = Number.parseInt(clean.slice(2, 4), 16);
    const b = Number.parseInt(clean.slice(4, 6), 16);
    return (r * 299 + g * 587 + b * 114) / 1000 < 128;
}

type SwissLayoutPresetId = "title-cover" | "two-column" | "kpi-3up" | "chart-summary";

interface SwissLayoutPresetSpec {
    id: SwissLayoutPresetId;
    label: string;
    enLabel: string;
    desc: string;
    slideTitle: string;
    notes: string;
}

const SWISS_LAYOUT_PRESETS: ReadonlyArray<SwissLayoutPresetSpec> = [
    {
        id: "title-cover",
        label: "표지 (Title Cover)",
        enLabel: "Title Cover",
        desc: "중앙 대제목 · 서브타이틀 · 강조 바",
        slideTitle: "표지",
        notes: "Swiss-minimal 표지 슬라이드",
    },
    {
        id: "two-column",
        label: "2단 비교 (Two Column)",
        enLabel: "Two Column",
        desc: "헤더 + 좌우 2단 모노크롬 카드",
        slideTitle: "2단 비교",
        notes: "좌우 2단 핵심 비교 슬라이드",
    },
    {
        id: "kpi-3up",
        label: "KPI 3카드 (3-Up Metrics)",
        enLabel: "3-Up Metrics",
        desc: "헤더 + 3열 정렬 핵심 지표 카드",
        slideTitle: "핵심 KPI 요약",
        notes: "분기 핵심 성과 지표 3카드 요약",
    },
    {
        id: "chart-summary",
        label: "차트 + 인사이트 (Chart & Summary)",
        enLabel: "Chart & Summary",
        desc: "좌측 실시간 차트 + 우측 핵심 요약",
        slideTitle: "차트 및 인사이트",
        notes: "데이터 차트와 핵심 인사이트 요약",
    },
];

function makeStyledTextBoxNode(options: {
    text: string;
    frame: Partial<SlideFrame>;
    fontSize: number;
    textAlign?: "left" | "center" | "right";
    textColor?: string;
    bold?: boolean;
}): NodeJSON {
    const frame: SlideFrame = {
        x: options.frame.x ?? 80,
        y: options.frame.y ?? 80,
        width: options.frame.width ?? 480,
        height: options.frame.height ?? 100,
        rotation: options.frame.rotation ?? 0,
        z: options.frame.z ?? 10,
    };
    const lines = options.text.split("\n");
    return {
        type: "text-box",
        attrs: {
            frame,
            fontSize: options.fontSize,
            textAlign: options.textAlign ?? "left",
            textColor: options.textColor ?? "#09090b",
        },
        children: lines.map(line => ({
            type: "paragraph",
            runs: line ? [{text: line, marks: options.bold ? {bold: true} : {}}] : [],
        })),
    };
}

function buildSwissLayoutNodes(presetId: SwissLayoutPresetId, workspace?: Workspace): NodeJSON[] {
    if (presetId === "title-cover") {
        return [
            createShapeNode({
                kind: "rectangle",
                frame: {x: 580, y: 214, width: 120, height: 6, z: 2},
                fill: "#09090b",
                stroke: "#09090b",
                strokeWidth: 0,
                radius: 3,
            }),
            makeStyledTextBoxNode({
                text: "2026 Q4 제품 전략 보고서",
                frame: {x: 140, y: 252, width: 1000, height: 104, z: 10},
                fontSize: 52,
                textAlign: "center",
                textColor: "#09090b",
                bold: true,
            }),
            makeStyledTextBoxNode({
                text: "단일 CRDT 워크스페이스 · 핵심 성과 및 차분기 실행 로드맵",
                frame: {x: 220, y: 372, width: 840, height: 60, z: 11},
                fontSize: 22,
                textAlign: "center",
                textColor: "#52525b",
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 480, y: 458, width: 320, height: 12, z: 3},
                fill: "#e4e4e7",
                stroke: "#e4e4e7",
                strokeWidth: 1,
            }),
            makeStyledTextBoxNode({
                text: "DocOffice Suite · Executive Review",
                frame: {x: 340, y: 486, width: 600, height: 42, z: 12},
                fontSize: 15,
                textAlign: "center",
                textColor: "#71717a",
            }),
        ];
    }

    if (presetId === "two-column") {
        return [
            makeStyledTextBoxNode({
                text: "핵심 전략 2단 비교",
                frame: {x: 72, y: 56, width: 1136, height: 68, z: 10},
                fontSize: 36,
                textAlign: "left",
                textColor: "#09090b",
                bold: true,
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 72, y: 132, width: 1136, height: 10, z: 2},
                fill: "#e4e4e7",
                stroke: "#e4e4e7",
                strokeWidth: 1,
            }),
            createShapeNode({
                kind: "rectangle",
                frame: {x: 72, y: 168, width: 552, height: 472, z: 3},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
            }),
            makeStyledTextBoxNode({
                text: "01 · 현재 과제 (As-Is)\n\n• 문서·시트·슬라이드 간 수동 복사로 오류 발생\n• 지표 변경 시 보고서 재작성 리드타임 증가\n• 분산된 피드백 및 버전 관리 병목",
                frame: {x: 104, y: 204, width: 488, height: 400, z: 11},
                fontSize: 20,
                textAlign: "left",
                textColor: "#09090b",
            }),
            createShapeNode({
                kind: "rectangle",
                frame: {x: 656, y: 168, width: 552, height: 472, z: 4},
                fill: "#ffffff",
                stroke: "#09090b",
                strokeWidth: 1,
                radius: 10,
            }),
            makeStyledTextBoxNode({
                text: "02 · 실행 방안 (To-Be)\n\n• 실시간 크로스 유닛 바인딩으로 단일 진실원 유지\n• CRDT 기반 동시 편집 및 AI Worktree 검토\n• 1클릭 PPTX · PNG · PDF 내보내기 자동화",
                frame: {x: 688, y: 204, width: 488, height: 400, z: 12},
                fontSize: 20,
                textAlign: "left",
                textColor: "#09090b",
            }),
        ];
    }

    if (presetId === "kpi-3up") {
        return [
            makeStyledTextBoxNode({
                text: "분기 핵심 지표 요약 (KPI)",
                frame: {x: 72, y: 56, width: 1136, height: 68, z: 10},
                fontSize: 36,
                textAlign: "left",
                textColor: "#09090b",
                bold: true,
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 72, y: 132, width: 1136, height: 10, z: 2},
                fill: "#e4e4e7",
                stroke: "#e4e4e7",
                strokeWidth: 1,
            }),
            createShapeNode({
                kind: "rectangle",
                frame: {x: 72, y: 192, width: 356, height: 396, z: 3},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
            }),
            makeStyledTextBoxNode({
                text: "Q4 총 매출",
                frame: {x: 104, y: 232, width: 292, height: 40, z: 11},
                fontSize: 16,
                textAlign: "left",
                textColor: "#71717a",
            }),
            makeStyledTextBoxNode({
                text: "{{sheet-q4-rev!B5:currency}}",
                frame: {x: 104, y: 292, width: 292, height: 84, z: 12},
                fontSize: 36,
                textAlign: "left",
                textColor: "#09090b",
                bold: true,
            }),
            makeStyledTextBoxNode({
                text: "목표 대비 +21% 초과 달성\n실시간 시트 바인딩 연동",
                frame: {x: 104, y: 420, width: 292, height: 96, z: 13},
                fontSize: 17,
                textAlign: "left",
                textColor: "#52525b",
            }),
            createShapeNode({
                kind: "rectangle",
                frame: {x: 462, y: 192, width: 356, height: 396, z: 4},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
            }),
            makeStyledTextBoxNode({
                text: "동기화 신뢰도",
                frame: {x: 494, y: 232, width: 292, height: 40, z: 14},
                fontSize: 16,
                textAlign: "left",
                textColor: "#71717a",
            }),
            makeStyledTextBoxNode({
                text: "99.98%",
                frame: {x: 494, y: 292, width: 292, height: 84, z: 15},
                fontSize: 44,
                textAlign: "left",
                textColor: "#09090b",
                bold: true,
            }),
            makeStyledTextBoxNode({
                text: "충돌 없는 CRDT 병합\n평균 지연 18ms 이내 유지",
                frame: {x: 494, y: 420, width: 292, height: 96, z: 16},
                fontSize: 17,
                textAlign: "left",
                textColor: "#52525b",
            }),
            createShapeNode({
                kind: "rectangle",
                frame: {x: 852, y: 192, width: 356, height: 396, z: 5},
                fill: "#09090b",
                stroke: "#09090b",
                strokeWidth: 1,
                radius: 10,
            }),
            makeStyledTextBoxNode({
                text: "팀 작성 생산성",
                frame: {x: 884, y: 232, width: 292, height: 40, z: 17},
                fontSize: 16,
                textAlign: "left",
                textColor: "#a1a1aa",
            }),
            makeStyledTextBoxNode({
                text: "3.4×",
                frame: {x: 884, y: 292, width: 292, height: 84, z: 18},
                fontSize: 44,
                textAlign: "left",
                textColor: "#ffffff",
                bold: true,
            }),
            makeStyledTextBoxNode({
                text: "AI 공동 저작 및 자동 검증\n주간 보고서 소요 시간 단축",
                frame: {x: 884, y: 420, width: 292, height: 96, z: 19},
                fontSize: 17,
                textAlign: "left",
                textColor: "#d4d4d8",
            }),
        ];
    }

    // chart-summary
    const hasQ4Sheet = Boolean(workspace?.getUnitMeta("sheet-q4-rev"));
    const liveChart = hasQ4Sheet && workspace ? resolveSheetChartData(workspace, "sheet-q4-rev", "A2:B4") : null;
    const chartData =
        liveChart && !liveChart.error && liveChart.data.length > 0
            ? liveChart.data
            : [
                  {label: "Docs", value: 48},
                  {label: "Sheets", value: 35},
                  {label: "Enterprise", value: 62},
              ];
    return [
        makeStyledTextBoxNode({
            text: "제품군별 매출 차트 및 핵심 인사이트",
            frame: {x: 72, y: 56, width: 1136, height: 68, z: 10},
            fontSize: 36,
            textAlign: "left",
            textColor: "#09090b",
            bold: true,
        }),
        createShapeNode({
            kind: "line",
            frame: {x: 72, y: 132, width: 1136, height: 10, z: 2},
            fill: "#e4e4e7",
            stroke: "#e4e4e7",
            strokeWidth: 1,
        }),
        {
            type: "chart",
            attrs: {
                kind: "bar",
                title: "제품군별 Q4 매출 실적",
                dataJson: JSON.stringify(chartData),
                accentColor: "#09090b",
                sourceUnitId: hasQ4Sheet ? "sheet-q4-rev" : "",
                sourceRange: hasQ4Sheet ? "A2:B4" : "",
                lastSyncedAt: hasQ4Sheet ? new Date().toISOString() : "",
                frame: {x: 72, y: 172, width: 656, height: 468, rotation: 0, z: 5},
                shadow: false,
            },
        },
        createShapeNode({
            kind: "rectangle",
            frame: {x: 760, y: 172, width: 448, height: 468, z: 4},
            fill: "#fafafa",
            stroke: "#e4e4e7",
            strokeWidth: 1,
            radius: 10,
        }),
        makeStyledTextBoxNode({
            text: "핵심 인사이트 (Takeaways)\n\n• Enterprise Sync가 전체 매출의 42.8%를 견인하며 성장 주도\n\n• Docs 워드 엔진은 목표 대비 120% 달성으로 안정적 확대\n\n• Q1에는 Sheets·Notebook 실시간 바인딩 확대로 전환 가속화",
            frame: {x: 792, y: 206, width: 384, height: 400, z: 11},
            fontSize: 19,
            textAlign: "left",
            textColor: "#09090b",
        }),
    ];
}

function renderSwissPresetThumb(id: SwissLayoutPresetId) {
    if (id === "title-cover") {
        return (
            <svg width="44" height="28" viewBox="0 0 44 28" aria-hidden="true" style={{flexShrink: 0, borderRadius: 4, border: "1px solid #e4e4e7", background: "#ffffff"}}>
                <rect x="17" y="7" width="10" height="2" rx="1" fill="#09090b" />
                <rect x="8" y="12" width="28" height="3.5" rx="1" fill="#09090b" />
                <rect x="12" y="18" width="20" height="2" rx="1" fill="#a1a1aa" />
            </svg>
        );
    }
    if (id === "two-column") {
        return (
            <svg width="44" height="28" viewBox="0 0 44 28" aria-hidden="true" style={{flexShrink: 0, borderRadius: 4, border: "1px solid #e4e4e7", background: "#ffffff"}}>
                <rect x="4" y="4" width="22" height="2.5" rx="1" fill="#09090b" />
                <rect x="4" y="9" width="17" height="15" rx="2" fill="#fafafa" stroke="#d4d4d8" strokeWidth="1" />
                <rect x="23" y="9" width="17" height="15" rx="2" fill="#ffffff" stroke="#09090b" strokeWidth="1" />
            </svg>
        );
    }
    if (id === "kpi-3up") {
        return (
            <svg width="44" height="28" viewBox="0 0 44 28" aria-hidden="true" style={{flexShrink: 0, borderRadius: 4, border: "1px solid #e4e4e7", background: "#ffffff"}}>
                <rect x="4" y="4" width="20" height="2.5" rx="1" fill="#09090b" />
                <rect x="4" y="10" width="10.5" height="14" rx="1.5" fill="#fafafa" stroke="#d4d4d8" strokeWidth="1" />
                <rect x="16.75" y="10" width="10.5" height="14" rx="1.5" fill="#fafafa" stroke="#d4d4d8" strokeWidth="1" />
                <rect x="29.5" y="10" width="10.5" height="14" rx="1.5" fill="#09090b" />
            </svg>
        );
    }
    return (
        <svg width="44" height="28" viewBox="0 0 44 28" aria-hidden="true" style={{flexShrink: 0, borderRadius: 4, border: "1px solid #e4e4e7", background: "#ffffff"}}>
            <rect x="4" y="4" width="22" height="2.5" rx="1" fill="#09090b" />
            <rect x="4" y="10" width="21" height="14" rx="1.5" fill="#fafafa" stroke="#d4d4d8" strokeWidth="1" />
            <rect x="7" y="17" width="3.5" height="5" fill="#09090b" />
            <rect x="12.5" y="14" width="3.5" height="8" fill="#52525b" />
            <rect x="18" y="12" width="3.5" height="10" fill="#09090b" />
            <rect x="27" y="10" width="13" height="14" rx="1.5" fill="#fafafa" stroke="#d4d4d8" strokeWidth="1" />
            <rect x="29.5" y="13" width="8" height="1.5" fill="#09090b" />
            <rect x="29.5" y="16.5" width="7" height="1.5" fill="#71717a" />
            <rect x="29.5" y="20" width="8" height="1.5" fill="#71717a" />
        </svg>
    );
}

const SAMPLE_SLIDE_IMG = `data:image/svg+xml;utf8,${encodeURIComponent(
    `<svg xmlns="http://www.w3.org/2000/svg" width="520" height="280" viewBox="0 0 520 280">
      <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#2563eb"/><stop offset="100%" stop-color="#7c3aed"/></linearGradient></defs>
      <rect width="520" height="280" rx="18" fill="url(#g)"/>
      <circle cx="430" cy="70" r="90" fill="rgba(255,255,255,0.12)"/>
      <circle cx="95" cy="235" r="70" fill="rgba(255,255,255,0.10)"/>
      <text x="42" y="128" font-family="sans-serif" font-size="28" font-weight="800" fill="#ffffff">DocOffice Suite</text>
      <text x="42" y="164" font-family="sans-serif" font-size="15" fill="rgba(255,255,255,0.88)">Unified CRDT Core · Real-Time Collaborative Canvas</text>
    </svg>`,
)}`;

function downloadPptx(filename: string, bytes: Uint8Array): void {
    const blob = new Blob([new Uint8Array(bytes)], {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
}

function renderShapeSvg(obj: SlideObjectView) {
    const fill = obj.fill ?? "#eff6ff";
    const stroke = obj.stroke ?? "#2563eb";
    const strokeW = obj.strokeWidth ?? 2;
    const dash = obj.dashed ? "8 6" : undefined;
    const opacity = (obj.opacity ?? 100) / 100;
    const radius = obj.radius ?? 12;
    const w = Math.max(1, obj.frame.width);
    const h = Math.max(1, obj.frame.height);
    const filter = obj.shadow ? "drop-shadow(0 8px 18px rgba(15,23,42,0.16))" : undefined;

    if (obj.shapeKind === "ellipse") {
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{opacity, filter}}>
                <ellipse cx={w / 2} cy={h / 2} rx={Math.max(1, w / 2 - strokeW)} ry={Math.max(1, h / 2 - strokeW)} fill={fill} stroke={stroke} strokeWidth={strokeW} strokeDasharray={dash} />
            </svg>
        );
    }
    if (obj.shapeKind === "diamond") {
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{opacity, filter}}>
                <polygon points={`${w / 2},2 ${w - 2},${h / 2} ${w / 2},${h - 2} 2,${h / 2}`} fill={fill} stroke={stroke} strokeWidth={strokeW} strokeDasharray={dash} strokeLinejoin="round" />
            </svg>
        );
    }
    if (obj.shapeKind === "triangle") {
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{opacity, filter}}>
                <polygon points={`${w / 2},3 ${w - 3},${h - 3} 3,${h - 3}`} fill={fill} stroke={stroke} strokeWidth={strokeW} strokeDasharray={dash} strokeLinejoin="round" />
            </svg>
        );
    }
    if (obj.shapeKind === "line") {
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} style={{opacity}}>
                <line x1={4} y1={h / 2} x2={Math.max(4, w - 4)} y2={h / 2} stroke={stroke} strokeWidth={Math.max(2, strokeW)} strokeDasharray={dash} strokeLinecap="round" />
            </svg>
        );
    }
    if (obj.shapeKind === "arrow") {
        const y = h / 2;
        const x2 = Math.max(16, w - 6);
        return (
            <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} style={{opacity}}>
                <line x1={4} y1={y} x2={x2 - 8} y2={y} stroke={stroke} strokeWidth={Math.max(2, strokeW)} strokeDasharray={dash} strokeLinecap="round" />
                <polygon points={`${x2},${y} ${x2 - 14},${y - 8} ${x2 - 14},${y + 8}`} fill={stroke} />
            </svg>
        );
    }
    return (
        <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{opacity, filter}}>
            <rect x={strokeW / 2 + 0.5} y={strokeW / 2 + 0.5} width={Math.max(1, w - strokeW - 1)} height={Math.max(1, h - strokeW - 1)} rx={radius} fill={fill} stroke={stroke} strokeWidth={strokeW} strokeDasharray={dash} />
        </svg>
    );
}

const SLIDE_CHART_PALETTE = ["#18181b", "#2563eb", "#059669", "#d97706", "#0891b2", "#52525b"];

function renderSlideChartBody(obj: SlideObjectView) {
    const data = obj.chartData && obj.chartData.length > 0 ? obj.chartData : [{label: "A", value: 40}, {label: "B", value: 65}];
    const kind = obj.chartKind ?? "bar";
    const accent = obj.accentColor || "#2563eb";
    const maxVal = Math.max(1, ...data.map(d => Math.abs(d.value)));
    const total = data.reduce((s, d) => s + Math.max(0, d.value), 0) || 1;

    return (
        <div
            className="slide-chart-card"
            style={{boxShadow: obj.shadow ? "0 10px 26px rgba(15,23,42,0.12)" : undefined}}
        >
            <div className="slide-chart-card-title" style={{display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6}}>
                <span>{obj.chartTitle || "차트"}</span>
                {obj.chartSourceUnitId && obj.chartSourceRange && (
                    <span
                        style={{
                            fontSize: 10,
                            fontWeight: 500,
                            fontFamily: "ui-monospace, Menlo, monospace",
                            padding: "1px 6px",
                            borderRadius: 999,
                            background: "#f4f4f5",
                            color: "#3f3f46",
                            border: "1px solid #e4e4e7",
                            whiteSpace: "nowrap",
                        }}
                    >
                        ⚡ {obj.chartSourceUnitId}!{obj.chartSourceRange}
                    </span>
                )}
            </div>
            {kind === "bar" && (
                <svg className="slide-chart-svg" viewBox="0 0 360 180" preserveAspectRatio="xMidYMid meet">
                    {data.map((d, idx) => {
                        const slotW = 320 / data.length;
                        const barW = Math.min(54, Math.max(18, slotW * 0.56));
                        const bh = Math.max(8, (Math.abs(d.value) / maxVal) * 118);
                        const bx = 20 + idx * slotW + (slotW - barW) / 2;
                        const by = 144 - bh;
                        const fill = idx === 0 ? accent : SLIDE_CHART_PALETTE[idx % SLIDE_CHART_PALETTE.length];
                        return (
                            <g key={`${d.label}-${idx}`}>
                                <rect x={bx} y={by} width={barW} height={bh} rx={6} fill={fill} opacity={0.92} />
                                <text x={bx + barW / 2} y={by - 6} textAnchor="middle" fontSize="11" fontWeight="700" fill="#1e293b">
                                    {d.value}
                                </text>
                                <text x={bx + barW / 2} y={164} textAnchor="middle" fontSize="11" fontWeight="600" fill="#475569">
                                    {d.label.slice(0, 10)}
                                </text>
                            </g>
                        );
                    })}
                    <line x1={16} y1={145} x2={344} y2={145} stroke="#cbd5e1" strokeWidth="1.5" />
                </svg>
            )}
            {kind === "line" && (
                <svg className="slide-chart-svg" viewBox="0 0 360 180" preserveAspectRatio="xMidYMid meet">
                    {(() => {
                        const pts = data.map((d, idx) => ({
                            x: data.length === 1 ? 180 : 34 + (idx / (data.length - 1)) * 292,
                            y: 140 - (Math.abs(d.value) / maxVal) * 108,
                            ...d,
                        }));
                        const poly = pts.map(p => `${p.x},${p.y}`).join(" ");
                        const area = `M ${pts[0].x} 144 ` + pts.map(p => `L ${p.x} ${p.y}`).join(" ") + ` L ${pts[pts.length - 1].x} 144 Z`;
                        return (
                            <>
                                <path d={area} fill={accent} opacity={0.14} />
                                <polyline points={poly} fill="none" stroke={accent} strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" />
                                {pts.map((p, idx) => (
                                    <g key={`${p.label}-${idx}`}>
                                        <circle cx={p.x} cy={p.y} r="5" fill="#ffffff" stroke={accent} strokeWidth="2.5" />
                                        <text x={p.x} y={p.y - 10} textAnchor="middle" fontSize="11" fontWeight="700" fill="#1e293b">{p.value}</text>
                                        <text x={p.x} y={164} textAnchor="middle" fontSize="11" fontWeight="600" fill="#475569">{p.label.slice(0, 10)}</text>
                                    </g>
                                ))}
                                <line x1={16} y1={145} x2={344} y2={145} stroke="#cbd5e1" strokeWidth="1.5" />
                            </>
                        );
                    })()}
                </svg>
            )}
            {kind === "pie" && (
                <div className="slide-chart-donut-wrap">
                    <svg viewBox="0 0 140 140" width="136" height="136">
                        {(() => {
                            const r = 48;
                            const circ = 2 * Math.PI * r;
                            let acc = 0;
                            return data.map((d, idx) => {
                                const frac = Math.max(0, d.value) / total;
                                const dash = frac * circ;
                                const offset = -acc * circ;
                                acc += frac;
                                return (
                                    <circle
                                        key={`${d.label}-${idx}`}
                                        cx={70}
                                        cy={70}
                                        r={r}
                                        fill="none"
                                        stroke={idx === 0 ? accent : SLIDE_CHART_PALETTE[idx % SLIDE_CHART_PALETTE.length]}
                                        strokeWidth={22}
                                        strokeDasharray={`${dash} ${circ - dash}`}
                                        strokeDashoffset={offset}
                                        transform="rotate(-90 70 70)"
                                    />
                                );
                            });
                        })()}
                        <text x={70} y={74} textAnchor="middle" fontSize="14" fontWeight="800" fill="#0f172a">{total}</text>
                    </svg>
                    <div className="slide-chart-legend">
                        {data.map((d, idx) => (
                            <div key={`${d.label}-${idx}`} className="slide-chart-legend-row">
                                <span
                                    className="slide-chart-dot"
                                    style={{background: idx === 0 ? accent : SLIDE_CHART_PALETTE[idx % SLIDE_CHART_PALETTE.length]}}
                                />
                                <span>{d.label}</span>
                                <strong>{d.value}</strong>
                            </div>
                        ))}
                    </div>
                </div>
            )}
        </div>
    );
}

function isTextBoxBold(unit: DocUnit | undefined, path: number[]): boolean | undefined {
    if (!unit || path.length < 2) return undefined;
    const slideNode = unit.readModel().children?.[path[0]];
    const objNode = slideNode?.children?.[path[1]];
    if (!objNode || objNode.type !== "text-box") return undefined;
    const firstPara = objNode.children?.find(c => c.type === "paragraph" && Array.isArray(c.runs) && c.runs.length > 0);
    const firstRun = firstPara?.runs?.[0] as {marks?: {bold?: boolean}} | undefined;
    if (firstRun && firstRun.marks && typeof firstRun.marks.bold === "boolean") {
        return firstRun.marks.bold;
    }
    return undefined;
}

function renderObjectBody(
    obj: SlideObjectView,
    slideBg: string,
    opts?: {interactive?: boolean; isBold?: boolean; onEditTableCell?: (r: number, c: number, val: string) => void},
) {
    if (obj.type === "shape") {
        const darkFill = isDarkHex(obj.fill ?? "#fafafa");
        const displayLabel = obj.label ? formatBindingDisplay(obj.label) : "";
        return (
            <div style={{position: "relative", width: "100%", height: "100%"}}>
                {renderShapeSvg(obj)}
                {displayLabel && obj.shapeKind !== "line" && obj.shapeKind !== "arrow" && (
                    <div
                        className="slide-shape-label"
                        style={{
                            color: darkFill ? "#fafafa" : "#18181b",
                            wordBreak: "keep-all",
                            overflowWrap: "break-word",
                        }}
                    >
                        {displayLabel}
                    </div>
                )}
            </div>
        );
    }
    if (obj.type === "chart") {
        return renderSlideChartBody(obj);
    }
    if (obj.type === "table") {
        const rows = obj.tableRows && obj.tableRows.length > 0 ? obj.tableRows : [["항목", "값"]];
        const headerFill = obj.headerFill || "#fafafa";
        return (
            <div
                className="slide-table-card"
                style={{boxShadow: obj.shadow ? "0 10px 26px rgba(24,24,27,0.12)" : undefined}}
            >
                <table className="slide-data-table">
                    <tbody>
                        {rows.map((row, rIdx) => (
                            <tr key={rIdx}>
                                {row.map((cell, cIdx) => {
                                    const Tag = rIdx === 0 ? "th" : "td";
                                    return (
                                        <Tag
                                            key={cIdx}
                                            style={rIdx === 0 ? {background: headerFill, color: obj.accentColor || "#18181b"} : undefined}
                                        >
                                            {opts?.interactive && opts.onEditTableCell ? (
                                                <input
                                                    className="slide-table-cell-input"
                                                    value={cell}
                                                    onPointerDown={e => e.stopPropagation()}
                                                    onChange={e => opts.onEditTableCell?.(rIdx, cIdx, e.target.value)}
                                                />
                                            ) : (
                                                <span>{formatBindingDisplay(cell)}</span>
                                            )}
                                        </Tag>
                                    );
                                })}
                            </tr>
                        ))}
                    </tbody>
                </table>
            </div>
        );
    }
    if (obj.type === "image") {
        return (
            <img
                src={obj.src || SAMPLE_SLIDE_IMG}
                alt={obj.alt || "Slide Image"}
                draggable={false}
                style={{
                    width: "100%",
                    height: "100%",
                    objectFit: "cover",
                    borderRadius: 10,
                    display: "block",
                    pointerEvents: "none",
                    boxShadow: obj.shadow ? "0 12px 28px rgba(24,24,27,0.22)" : undefined,
                }}
            />
        );
    }
    const isHeadingSize = obj.frame.y < 180 && obj.frame.width > 500;
    const fontSize = obj.fontSize ?? (isHeadingSize ? 40 : 22);
    const fontWeight =
        opts?.isBold !== undefined
            ? opts.isBold
                ? fontSize >= 32
                    ? 800
                    : 700
                : 400
            : obj.fontSize !== undefined
              ? obj.fontSize >= 32
                  ? 800
                  : 500
              : isHeadingSize
                ? 800
                : 500;
    const color = obj.textColor || (isDarkHex(slideBg) ? "#fafafa" : "#18181b");
    const displayText = obj.text ? formatBindingDisplay(obj.text) : "";
    return (
        <div
            className="slide-textbox-render"
            style={{
                display: "flex",
                flexDirection: "column",
                justifyContent: "flex-start",
                padding: "8px 10px",
                boxSizing: "border-box",
                fontSize,
                fontWeight,
                lineHeight: 1.5,
                textAlign: obj.textAlign ?? "left",
                whiteSpace: "pre-wrap",
                wordBreak: "keep-all",
                overflowWrap: "break-word",
                color,
            }}
        >
            {displayText || "더블클릭하여 텍스트 입력"}
        </div>
    );
}

function objectKindMeta(obj: SlideObjectView): {kindLabel: string; preview: string} {
    if (obj.type === "text-box") {
        const preview = (obj.text || "텍스트 상자").split("\n")[0].trim().slice(0, 22);
        return {kindLabel: "텍스트", preview: preview || "텍스트 상자"};
    }
    if (obj.type === "chart") {
        const preview = (obj.chartTitle || `차트 (${obj.chartKind ?? "bar"})`).slice(0, 22);
        return {kindLabel: "차트", preview};
    }
    if (obj.type === "table") {
        const rows = obj.tableRows?.length ?? 0;
        const cols = obj.tableRows?.[0]?.length ?? 0;
        return {kindLabel: "표", preview: `표 (${rows}×${cols})`};
    }
    if (obj.type === "image") {
        return {kindLabel: "이미지", preview: (obj.alt || "이미지").slice(0, 22)};
    }
    const shapeNames: Record<string, string> = {
        rectangle: "사각형",
        ellipse: "원형",
        diamond: "마름모",
        triangle: "삼각형",
        arrow: "화살표",
        line: "선",
        frame: "프레임",
        freehand: "자유곡선",
        text: "텍스트 도형",
    };
    const labelText = obj.label ? obj.label.split("\n")[0].trim().slice(0, 22) : "";
    return {
        kindLabel: "도형",
        preview: labelText || shapeNames[obj.shapeKind ?? "rectangle"] || "도형",
    };
}

function renderObjectKindIcon(obj: SlideObjectView) {
    if (obj.type === "text-box") return <Type size={12} />;
    if (obj.type === "chart") {
        if (obj.chartKind === "line") return <TrendingUp size={12} />;
        if (obj.chartKind === "pie") return <PieChart size={12} />;
        return <BarChart3 size={12} />;
    }
    if (obj.type === "table") return <Table2 size={12} />;
    if (obj.type === "image") return <ImageIcon size={12} />;
    if (obj.shapeKind === "ellipse") return <Circle size={12} />;
    if (obj.shapeKind === "diamond") return <Diamond size={12} />;
    if (obj.shapeKind === "triangle") return <Triangle size={12} />;
    if (obj.shapeKind === "arrow") return <ArrowRight size={12} />;
    if (obj.shapeKind === "line") return <Minus size={12} />;
    return <Square size={12} />;
}

interface SlideMasterSettings {
    showSlideNumbers: boolean;
    footerText: string;
}

const SLIDE_MASTER_STORAGE_PREFIX = "doc-office:slide-master:";

function loadSlideMasterSettings(unitId: string): SlideMasterSettings {
    try {
        if (typeof window === "undefined") return {showSlideNumbers: true, footerText: ""};
        const raw = window.localStorage.getItem(`${SLIDE_MASTER_STORAGE_PREFIX}${unitId}`);
        if (!raw) return {showSlideNumbers: true, footerText: ""};
        const parsed = JSON.parse(raw) as Partial<SlideMasterSettings>;
        return {
            showSlideNumbers: typeof parsed.showSlideNumbers === "boolean" ? parsed.showSlideNumbers : true,
            footerText: typeof parsed.footerText === "string" ? parsed.footerText : "",
        };
    } catch {
        return {showSlideNumbers: true, footerText: ""};
    }
}

function saveSlideMasterSettings(unitId: string, settings: SlideMasterSettings): void {
    try {
        if (typeof window === "undefined") return;
        window.localStorage.setItem(`${SLIDE_MASTER_STORAGE_PREFIX}${unitId}`, JSON.stringify(settings));
    } catch {
        // Ignore storage quota or private mode errors
    }
}

/**
 * Keynote / Figma Slides-grade Absolute-Coordinate Design Studio (v3):
 * - Direct text editing inside shapes (double-click any shape!)
 * - CRDT Group / Ungroup (⌘G / ⌘⇧G), Lock, Hide, and Right-side Layers Panel
 * - Filmstrip drag-and-drop slide reordering + 5 Layout Templates
 * - Right-click Context Menu on canvas
 * - Stroke width, dashed borders, drop shadow, slide transitions, and native .pptx export
 */
export function SlideStage({unit, workspace, look = "classic", onSyncBindings, onGenerateFromDoc}: SlideStageProps) {
    const [tick, setTick] = useState(0);
    const [activeSlideIdx, setActiveSlideIdx] = useState(0);
    const [selectedIds, setSelectedIds] = useState<string[]>([]);
    const [editingObjId, setEditingObjId] = useState<string | null>(null);
    const [editDraft, setEditDraft] = useState("");
    const [zoom, setZoom] = useState(0.66);
    const [liveFrames, setLiveFrames] = useState<Record<string, SlideFrame>>({});
    const [marquee, setMarquee] = useState<{x: number; y: number; w: number; h: number} | null>(null);
    const [guides, setGuides] = useState<{x: number[]; y: number[]; spacings: SpacingGuide[]}>({x: [], y: [], spacings: []});
    const [dragHud, setDragHud] = useState<{x: number; y: number; text: string} | null>(null);
    const [openPopover, setOpenPopover] = useState<
        "image" | "insert" | "design" | "export" | "template" | "theme" | "layout" | "footer" | null
    >(null);
    const [dockPopoverLeft, setDockPopoverLeft] = useState<number | null>(null);
    const [filmstripOpen, setFilmstripOpen] = useState<boolean>(() =>
        typeof window !== "undefined" ? window.innerWidth >= 860 : true,
    );
    const [inspectorTab, setInspectorTab] = useState<"props" | "layers">("props");
    const [spaceInspectorPinned, setSpaceInspectorPinned] = useState(false);
    const [layersPanelOpen, setLayersPanelOpen] = useState(false);
    const [contextMenu, setContextMenu] = useState<{x: number; y: number} | null>(null);
    const [dragSlideIdx, setDragSlideIdx] = useState<number | null>(null);
    const [dropInsertIdx, setDropInsertIdx] = useState<number | null>(null);
    const [showSlideNumbers, setShowSlideNumbers] = useState<boolean>(() => loadSlideMasterSettings(unit.id).showSlideNumbers);
    const [masterFooterText, setMasterFooterText] = useState<string>(() => loadSlideMasterSettings(unit.id).footerText);
    const [imageUrl, setImageUrl] = useState("");
    const [presenting, setPresenting] = useState(false);
    const [presentConsoleMode, setPresentConsoleMode] = useState(false);
    const [presentNotesFontSize, setPresentNotesFontSize] = useState(16);
    const [presentNotesOpen, setPresentNotesOpen] = useState(false);
    const [presentGridOpen, setPresentGridOpen] = useState(false);
    const [presentSeconds, setPresentSeconds] = useState(0);
    const [presentTimerRunning, setPresentTimerRunning] = useState(true);
    const [viewportSize, setViewportSize] = useState(() => ({
        w: typeof window !== "undefined" ? window.innerWidth : 1280,
        h: typeof window !== "undefined" ? window.innerHeight : 720,
    }));

    const clipboardRef = useRef<NodeJSON[]>([]);
    const dragRef = useRef<DragState | null>(null);
    const canvasAreaRef = useRef<HTMLDivElement | null>(null);
    const dockRef = useRef<HTMLDivElement | null>(null);
    const dockPopoverRef = useRef<HTMLDivElement | null>(null);
    const canvasElRef = useRef<HTMLDivElement | null>(null);
    const imageInputRef = useRef<HTMLInputElement | null>(null);
    const pptxInputRef = useRef<HTMLInputElement | null>(null);

    const toggleDockPopover = (kind: "insert" | "design" | "export", triggerEl: HTMLElement | null) => {
        const isDesignGroup =
            kind === "design" &&
            (openPopover === "design" ||
                openPopover === "layout" ||
                openPopover === "template" ||
                openPopover === "theme" ||
                openPopover === "footer");
        if (openPopover === kind || isDesignGroup) {
            setOpenPopover(null);
            return;
        }
        if (triggerEl && canvasAreaRef.current) {
            const trigRect = triggerEl.getBoundingClientRect();
            const areaRect = canvasAreaRef.current.getBoundingClientRect();
            setDockPopoverLeft(trigRect.left - areaRect.left);
        } else {
            setDockPopoverLeft(null);
        }
        setOpenPopover(kind);
    };

    const getDockPopoverHorizontalStyle = (width: number): React.CSSProperties => {
        const areaWidth = canvasAreaRef.current?.clientWidth ?? 0;
        if (dockPopoverLeft !== null && areaWidth > 0) {
            const clampedLeft = Math.max(12, Math.min(dockPopoverLeft, areaWidth - width - 12));
            return {left: clampedLeft, right: "auto", transform: "none"};
        }
        return {left: "50%", right: "auto", transform: "translateX(-50%)"};
    };

    useEffect(() => {
        if (look !== "space" || !openPopover) return;
        const onDown = (e: MouseEvent) => {
            const target = e.target as Node;
            if (dockRef.current?.contains(target) || dockPopoverRef.current?.contains(target)) return;
            setOpenPopover(null);
        };
        const onKey = (e: KeyboardEvent) => {
            if (e.key === "Escape") setOpenPopover(null);
        };
        document.addEventListener("mousedown", onDown);
        window.addEventListener("keydown", onKey);
        return () => {
            document.removeEventListener("mousedown", onDown);
            window.removeEventListener("keydown", onKey);
        };
    }, [look, openPopover]);

    const handlePptxImportFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        void file.arrayBuffer().then(async buf => {
            const imported = await pptxBytesToSlideNodes(new Uint8Array(buf));
            if (imported.length === 0) return;
            const rootLen = unit.readModel().children?.length ?? 0;
            unit.edit([{op: "insert", at: [rootLen], content: imported}]);
            setActiveSlideIdx(deck.length);
            setSelectedIds([]);
            bump();
        });
        e.target.value = "";
    };

    const bump = () => setTick(t => t + 1);

    useEffect(() => {
        const unsub = unit.client.subscribe({update: () => bump()});
        return () => unsub();
    }, [unit]);

    useEffect(() => {
        const saved = loadSlideMasterSettings(unit.id);
        setShowSlideNumbers(saved.showSlideNumbers);
        setMasterFooterText(saved.footerText);
    }, [unit.id]);

    useEffect(() => {
        if (!presenting) {
            setPresentGridOpen(false);
            setPresentSeconds(0);
            setPresentTimerRunning(true);
            return;
        }
        const onResize = () => setViewportSize({w: window.innerWidth, h: window.innerHeight});
        window.addEventListener("resize", onResize);
        return () => window.removeEventListener("resize", onResize);
    }, [presenting]);

    useEffect(() => {
        if (!presenting || !presentTimerRunning) return;
        const id = window.setInterval(() => setPresentSeconds(s => s + 1), 1000);
        return () => window.clearInterval(id);
    }, [presenting, presentTimerRunning]);

    const deck: SlideView[] = useMemo(() => extractSlideDeck(unit), [unit, tick]);
    const safeSlideIdx = Math.min(activeSlideIdx, Math.max(0, deck.length - 1));
    const currentSlide = deck[safeSlideIdx];

    const selectedObjects = useMemo(() => {
        if (!currentSlide || selectedIds.length === 0) return [];
        const set = new Set(selectedIds);
        return currentSlide.objects.filter(o => set.has(o.id));
    }, [currentSlide, selectedIds]);

    const primaryObj = selectedObjects[0] ?? null;
    const hasGroupedSelection = selectedObjects.some(o => Boolean(o.groupId));
    const effectiveFrame = (obj: SlideObjectView): SlideFrame => {
        if (obj.type === "shape" && obj.fromId && obj.toId && currentSlide) {
            const fromObj = currentSlide.objects.find(o => o.id === obj.fromId);
            const toObj = currentSlide.objects.find(o => o.id === obj.toId);
            if (fromObj && toObj) {
                const a = liveFrames[fromObj.id] ?? fromObj.frame;
                const b = liveFrames[toObj.id] ?? toObj.frame;
                return computeConnectorFrame(a, b, obj.frame.z);
            }
        }
        return liveFrames[obj.id] ?? obj.frame;
    };

    const expandWithGroup = (obj: SlideObjectView, slide: SlideView): string[] => {
        if (!obj.groupId) return [obj.id];
        return slide.objects.filter(o => o.groupId === obj.groupId).map(o => o.id);
    };

    // Keyboard shortcuts: Present mode, Undo/Redo, Group/Ungroup, Copy/Paste/Duplicate, Nudge, Delete
    useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
            if (presenting) {
                const tag = (e.target as HTMLElement | null)?.tagName;
                if (tag === "TEXTAREA" || tag === "INPUT") {
                    if (e.key === "Escape") (e.target as HTMLElement).blur();
                    return;
                }
                if (e.key === "Escape") { e.preventDefault(); setPresenting(false); }
                else if (e.key === "ArrowRight" || e.key === " " || e.key === "PageDown") { e.preventDefault(); setActiveSlideIdx(i => Math.min(deck.length - 1, i + 1)); }
                else if (e.key === "ArrowLeft" || e.key === "PageUp") { e.preventDefault(); setActiveSlideIdx(i => Math.max(0, i - 1)); }
                else if (e.key.toLowerCase() === "n") { e.preventDefault(); setPresentNotesOpen(o => !o); }
                else if (e.key.toLowerCase() === "p") { e.preventDefault(); setPresentConsoleMode(o => !o); }
                return;
            }

            if (editingObjId) return;
            const tag = (e.target as HTMLElement | null)?.tagName;
            if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
            const mod = e.metaKey || e.ctrlKey;

            if (mod && e.key.toLowerCase() === "z") {
                e.preventDefault();
                if (e.shiftKey) unit.redo();
                else unit.undo();
                bump();
                return;
            }
            if (mod && e.key.toLowerCase() === "a" && currentSlide) {
                e.preventDefault();
                setSelectedIds(currentSlide.objects.filter(o => !o.hidden).map(o => o.id));
                return;
            }
            if (mod && e.key.toLowerCase() === "g" && selectedObjects.length > 0) {
                e.preventDefault();
                if (e.shiftKey) ungroupSlideObjects(unit, selectedObjects);
                else if (selectedObjects.length >= 2) groupSlideObjects(unit, selectedObjects);
                bump();
                return;
            }
            if (mod && e.key.toLowerCase() === "c" && selectedObjects.length > 0) {
                e.preventDefault();
                clipboardRef.current = cloneSlideObjectNodes(unit, selectedObjects.map(o => o.path), 28);
                return;
            }
            if (mod && e.key.toLowerCase() === "v" && currentSlide && clipboardRef.current.length > 0) {
                e.preventDefault();
                const pasted = pasteSlideObjectNodes(unit, currentSlide.rootIndex, clipboardRef.current);
                setSelectedIds(pasted.map(p => p.join(".")));
                bump();
                return;
            }
            if (mod && e.key.toLowerCase() === "d" && currentSlide && selectedObjects.length > 0) {
                e.preventDefault();
                const dupPaths = duplicateSlideObjects(unit, currentSlide.rootIndex, selectedObjects.map(o => o.path));
                setSelectedIds(dupPaths.map(p => p.join(".")));
                bump();
                return;
            }

            const unlocked = selectedObjects.filter(o => !o.locked);
            if (unlocked.length === 0) return;

            if (e.key === "Delete" || e.key === "Backspace") {
                e.preventDefault();
                deleteSlideObjects(unit, unlocked.map(o => o.path));
                setSelectedIds([]);
                bump();
                return;
            }
            const step = e.shiftKey ? 16 : 4;
            if (["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"].includes(e.key)) {
                e.preventDefault();
                const dx = e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0;
                const dy = e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0;
                for (const obj of unlocked) {
                    updateObjectFrame(unit, obj.path, {x: obj.frame.x + dx, y: obj.frame.y + dy});
                }
                bump();
            }
        };
        window.addEventListener("keydown", onKeyDown);
        return () => window.removeEventListener("keydown", onKeyDown);
    }, [presenting, editingObjId, selectedObjects, currentSlide, deck.length, unit]);

    // Global pointer move/up for 60fps multi-drag, resize, rotate, marquee
    useEffect(() => {
        const onMove = (e: PointerEvent) => {
            const drag = dragRef.current;
            if (!drag || !currentSlide) return;

            if (drag.mode === "marquee") {
                const rect = canvasElRef.current?.getBoundingClientRect();
                if (!rect) return;
                const cx = (e.clientX - rect.left) / zoom;
                const cy = (e.clientY - rect.top) / zoom;
                const x = Math.min(drag.startX, cx);
                const y = Math.min(drag.startY, cy);
                const w = Math.abs(cx - drag.startX);
                const h = Math.abs(cy - drag.startY);
                setMarquee({x, y, w, h});
                if (w > 4 || h > 4) {
                    const hits = currentSlide.objects
                        .filter(o => !o.hidden && o.frame.x < x + w && o.frame.x + o.frame.width > x && o.frame.y < y + h && o.frame.y + o.frame.height > y)
                        .map(o => o.id);
                    setSelectedIds(hits);
                }
                return;
            }

            const dx = (e.clientX - drag.startClientX) / zoom;
            const dy = (e.clientY - drag.startClientY) / zoom;

            if (drag.mode === "move") {
                const primary = drag.items.find(it => it.id === drag.primaryId) ?? drag.items[0];
                const raw = {
                    x: primary.startFrame.x + dx,
                    y: primary.startFrame.y + dy,
                    width: primary.startFrame.width,
                    height: primary.startFrame.height,
                };
                const movingIds = new Set(drag.items.map(it => it.id));
                const siblings = currentSlide.objects.filter(o => !movingIds.has(o.id) && !o.hidden);
                const snapped = snapFrameToGuides(raw, siblings, currentSlide.canvas.width, currentSlide.canvas.height, 8);
                const snapDx = snapped.x - primary.startFrame.x;
                const snapDy = snapped.y - primary.startFrame.y;
                setGuides({x: snapped.guidesX, y: snapped.guidesY, spacings: snapped.spacings});
                setDragHud({
                    x: Math.round(snapped.x + primary.startFrame.width / 2),
                    y: Math.max(12, Math.round(snapped.y - 30)),
                    text: `X: ${Math.round(snapped.x)}, Y: ${Math.round(snapped.y)}`,
                });

                const nextMap: Record<string, SlideFrame> = {};
                for (const it of drag.items) {
                    nextMap[it.id] = {
                        ...it.startFrame,
                        x: Math.round(it.startFrame.x + snapDx),
                        y: Math.round(it.startFrame.y + snapDy),
                    };
                }
                setLiveFrames(nextMap);
                return;
            }

            const s = drag.startFrame;
            if (drag.mode === "rotate") {
                const angle = Math.atan2(e.clientY - drag.centerClientY, e.clientX - drag.centerClientX) * (180 / Math.PI) + 90;
                const snapped = e.shiftKey ? Math.round(angle / 15) * 15 : Math.round(angle);
                setDragHud({
                    x: Math.round(s.x + s.width / 2),
                    y: Math.max(12, Math.round(s.y - 44)),
                    text: `${snapped}°`,
                });
                setLiveFrames({[drag.objectId]: {...s, rotation: snapped}});
                return;
            }

            if (drag.mode === "resize") {
                let {x, y, width, height} = s;
                const h = drag.handle;
                if (h.includes("e")) width = Math.max(40, s.width + dx);
                if (h.includes("s")) height = Math.max(32, s.height + dy);
                if (h.includes("w")) {
                    const nextW = Math.max(40, s.width - dx);
                    x = s.x + (s.width - nextW);
                    width = nextW;
                }
                if (h.includes("n")) {
                    const nextH = Math.max(32, s.height - dy);
                    y = s.y + (s.height - nextH);
                    height = nextH;
                }
                setDragHud({
                    x: Math.round(x + width / 2),
                    y: Math.max(12, Math.round(y - 30)),
                    text: `${Math.round(width)} × ${Math.round(height)}`,
                });
                setLiveFrames({
                    [drag.objectId]: {...s, x: Math.round(x), y: Math.round(y), width: Math.round(width), height: Math.round(height)},
                });
            }
        };

        const onUp = () => {
            const drag = dragRef.current;
            if (!drag) return;
            dragRef.current = null;
            setGuides({x: [], y: [], spacings: []});
            setDragHud(null);
            setMarquee(null);
            if (drag.mode === "marquee") return;

            setLiveFrames(prev => {
                if (drag.mode === "move") {
                    let changed = false;
                    for (const it of drag.items) {
                        const f = prev[it.id];
                        if (f) { updateObjectFrame(unit, it.path, f); changed = true; }
                    }
                    if (changed) {
                        const refreshed = extractSlideDeck(unit)[safeSlideIdx];
                        if (refreshed) syncSlideConnectors(unit, refreshed);
                        bump();
                    }
                } else {
                    const f = prev[drag.objectId];
                    if (f) {
                        updateObjectFrame(unit, drag.objectPath, f);
                        const refreshed = extractSlideDeck(unit)[safeSlideIdx];
                        if (refreshed) syncSlideConnectors(unit, refreshed);
                        bump();
                    }
                }
                return {};
            });
        };

        window.addEventListener("pointermove", onMove);
        window.addEventListener("pointerup", onUp);
        return () => {
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
        };
    }, [currentSlide, zoom, unit]);

    const startMove = (e: React.PointerEvent, obj: SlideObjectView) => {
        if (e.button !== 0 || editingObjId === obj.id || !currentSlide) return;
        e.stopPropagation();
        setOpenPopover(null);
        setContextMenu(null);

        const groupIds = expandWithGroup(obj, currentSlide);
        let nextIds = selectedIds;
        if (e.shiftKey) {
            const already = groupIds.every(id => selectedIds.includes(id));
            nextIds = already
                ? selectedIds.filter(id => !groupIds.includes(id))
                : [...new Set([...selectedIds, ...groupIds])];
            setSelectedIds(nextIds);
            return;
        }
        if (!selectedIds.includes(obj.id)) {
            nextIds = groupIds;
            setSelectedIds(nextIds);
        }

        const movingSet = new Set(nextIds);
        const items = currentSlide.objects
            .filter(o => movingSet.has(o.id) && !o.locked)
            .map(o => ({id: o.id, path: o.path, startFrame: {...o.frame}}));
        if (items.length === 0) return;

        dragRef.current = {
            mode: "move",
            items,
            primaryId: obj.id,
            startClientX: e.clientX,
            startClientY: e.clientY,
        };
    };

    const startResize = (e: React.PointerEvent, obj: SlideObjectView, handle: ResizeHandle) => {
        e.stopPropagation();
        if (obj.locked) return;
        dragRef.current = {
            mode: "resize",
            handle,
            objectPath: obj.path,
            objectId: obj.id,
            startClientX: e.clientX,
            startClientY: e.clientY,
            startFrame: {...obj.frame},
        };
    };

    const startRotate = (e: React.PointerEvent, obj: SlideObjectView) => {
        e.stopPropagation();
        if (obj.locked) return;
        const canvasRect = canvasElRef.current?.getBoundingClientRect();
        if (!canvasRect) return;
        const cx = canvasRect.left + (obj.frame.x + obj.frame.width / 2) * zoom;
        const cy = canvasRect.top + (obj.frame.y + obj.frame.height / 2) * zoom;
        dragRef.current = {
            mode: "rotate",
            objectPath: obj.path,
            objectId: obj.id,
            startClientX: e.clientX,
            startClientY: e.clientY,
            startFrame: {...obj.frame},
            centerClientX: cx,
            centerClientY: cy,
        };
    };

    const handleArtboardPointerDown = (e: React.PointerEvent) => {
        if (e.button !== 0) return;
        if (editingObjId) commitInlineEdit();
        setOpenPopover(null);
        setContextMenu(null);
        setSelectedIds([]);
        const rect = canvasElRef.current?.getBoundingClientRect();
        if (!rect) return;
        dragRef.current = {mode: "marquee", startX: (e.clientX - rect.left) / zoom, startY: (e.clientY - rect.top) / zoom};
    };

    const handleInsertLiveKpiCard = () => {
        if (!currentSlide) return;
        const offset = (currentSlide.objects.length % 4) * 28;
        const path = addShape(unit, currentSlide.rootIndex, {
            kind: "rectangle",
            frame: {x: 160 + offset, y: 220 + offset, width: 320, height: 190, z: currentSlide.objects.length + 6},
            fill: "#fafafa",
            stroke: "#18181b",
            strokeWidth: 1,
            radius: 10,
        });
        updateShapeStyle(unit, path, {label: "{{sheet-q4-rev!B5:currency}}\nQ4 실시간 총 매출"});
        setSelectedIds([path.join(".")]);
        onSyncBindings?.();
        bump();
    };

    const handleInsertTable = () => {
        if (!currentSlide) return;
        const offset = (currentSlide.objects.length % 4) * 24;
        const path = addTable(unit, currentSlide.rootIndex, {
            frame: {x: 140 + offset, y: 220 + offset, width: 580, height: 230, z: currentSlide.objects.length + 8},
        });
        setSelectedIds([path.join(".")]);
        bump();
    };

    const handleInsertChart = (kind: SlideChartKind = "bar") => {
        if (!currentSlide) return;
        const offset = (currentSlide.objects.length % 4) * 24;
        const path = addChart(unit, currentSlide.rootIndex, {
            kind,
            title: "Q4 제품별 매출 (백만원)",
            frame: {x: 680 + offset, y: 210 + offset, width: 460, height: 270, z: currentSlide.objects.length + 8},
        });
        setSelectedIds([path.join(".")]);
        bump();
    };

    const handleInsertTextBox = () => {
        if (!currentSlide) return;
        const offset = (currentSlide.objects.length % 5) * 28;
        const path = addTextBox(unit, currentSlide.rootIndex, {
            text: "새 텍스트 상자",
            frame: {x: 180 + offset, y: 180 + offset, width: 380, height: 84, z: currentSlide.objects.length + 10},
        });
        setSelectedIds([path.join(".")]);
        bump();
    };

    const handleInsertShape = (kind: SlideShapeKind) => {
        if (!currentSlide) return;
        const offset = (currentSlide.objects.length % 5) * 28;
        const palette: Record<SlideShapeKind, {fill: string; stroke: string}> = {
            rectangle: {fill: "#fafafa", stroke: "#18181b"},
            ellipse: {fill: "#fafafa", stroke: "#2563eb"},
            diamond: {fill: "#f4f4f5", stroke: "#18181b"},
            triangle: {fill: "#fafafa", stroke: "#3f3f46"},
            arrow: {fill: "#18181b", stroke: "#18181b"},
            line: {fill: "#18181b", stroke: "#18181b"},
            frame: {fill: "#f4f4f5", stroke: "#a1a1aa"},
            freehand: {fill: "#ffffff", stroke: "#18181b"},
            text: {fill: "#ffffff", stroke: "#18181b"},
        };
        const path = addShape(unit, currentSlide.rootIndex, {
            kind,
            frame: {
                x: 240 + offset,
                y: 220 + offset,
                width: 220,
                height: kind === "arrow" || kind === "line" ? 44 : 150,
                z: currentSlide.objects.length + 5,
            },
            fill: palette[kind].fill,
            stroke: palette[kind].stroke,
        });
        setSelectedIds([path.join(".")]);
        bump();
    };

    const handleInsertImage = (src: string, alt = "Slide Image") => {
        if (!currentSlide || !src.trim()) return;
        const offset = (currentSlide.objects.length % 4) * 24;
        const path = addImage(unit, currentSlide.rootIndex, {
            src: src.trim(),
            alt,
            frame: {x: 200 + offset, y: 160 + offset, width: 480, height: 260, z: currentSlide.objects.length + 8},
        });
        setSelectedIds([path.join(".")]);
        setOpenPopover(null);
        setImageUrl("");
        bump();
    };

    const handleImageFile = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = () => {
            if (typeof reader.result === "string") handleInsertImage(reader.result, file.name);
        };
        reader.readAsDataURL(file);
        e.target.value = "";
    };

    const handleAddTemplateSlide = (template: SlideTemplateId) => {
        appendSlideFromTemplate(unit, template, deck.length + 1);
        setActiveSlideIdx(deck.length);
        setSelectedIds([]);
        setOpenPopover(null);
        bump();
    };

    const handleApplyLayoutPreset = (presetId: SwissLayoutPresetId, mode: "append" | "replace" = "append") => {
        const spec = SWISS_LAYOUT_PRESETS.find(p => p.id === presetId);
        if (!spec) return;
        const nodes = buildSwissLayoutNodes(presetId, workspace);
        if (mode === "replace" && currentSlide) {
            updateSlideBackground(unit, currentSlide.rootIndex, "#ffffff");
            if (currentSlide.objects.length > 0) {
                deleteSlideObjects(unit, currentSlide.objects.map(o => o.path));
            }
            pasteSlideObjectNodes(unit, currentSlide.rootIndex, nodes);
        } else {
            appendSlide(unit, {
                title: `${spec.slideTitle} ${deck.length + 1}`,
                background: "#ffffff",
                notes: spec.notes,
                objects: nodes,
            });
            setActiveSlideIdx(deck.length);
        }
        setSelectedIds([]);
        setEditingObjId(null);
        setOpenPopover(null);
        onSyncBindings?.();
        bump();
    };

    const handleApplyTheme = (theme: SlideThemeSpec, applyAll = false) => {
        const targets = applyAll ? deck : currentSlide ? [currentSlide] : [];
        for (const slide of targets) {
            updateSlideBackground(unit, slide.rootIndex, theme.background);
            let cardIdx = 0;
            for (const obj of slide.objects) {
                if (obj.type === "text-box") {
                    updateTextBoxStyle(unit, obj.path, {textColor: theme.textColor});
                } else if (obj.type === "shape" && obj.shapeKind !== "line" && obj.shapeKind !== "arrow") {
                    const card = theme.cards[cardIdx % theme.cards.length];
                    updateShapeStyle(unit, obj.path, {fill: card.fill, stroke: card.stroke});
                    cardIdx++;
                }
            }
        }
        setOpenPopover(null);
        bump();
    };

    const handleAlign = (mode: SlideAlignMode) => {
        if (!currentSlide || selectedObjects.length === 0) return;
        const unlocked = selectedObjects.filter(o => !o.locked);
        if (unlocked.length === 0) return;
        alignObjects(unit, unlocked, mode, currentSlide.canvas.width, currentSlide.canvas.height);
        const refreshed = extractSlideDeck(unit)[safeSlideIdx];
        if (refreshed) syncSlideConnectors(unit, refreshed);
        bump();
    };

    const commitInlineEdit = () => {
        if (!editingObjId || !currentSlide) return;
        const obj = currentSlide.objects.find(o => o.id === editingObjId);
        if (obj) {
            if (obj.type === "text-box") updateTextBoxContent(unit, obj.path, editDraft);
            else if (obj.type === "shape") updateShapeStyle(unit, obj.path, {label: editDraft});
        }
        setEditingObjId(null);
        bump();
    };

    if (!currentSlide) {
        return (
            <div className="stage-column" style={{display: "grid", placeItems: "center"}}>
                <button type="button" className="tool-btn active" onClick={() => handleAddTemplateSlide("blank")}>
                    <Plus size={15} /> 새 슬라이드 만들기
                </button>
            </div>
        );
    }

    const handleExportSlidePng = () => {
        const preview = renderSlideUnitSvg(unit, {slideIndex: safeSlideIdx, showLintOverlay: false});
        const blob = new Blob([preview.svg], {type: "image/svg+xml;charset=utf-8"});
        const url = URL.createObjectURL(blob);
        const img = new window.Image();
        img.onload = () => {
            const scale = 2;
            const canvas = document.createElement("canvas");
            canvas.width = Math.max(1280, preview.width * scale);
            canvas.height = Math.max(720, preview.height * scale);
            const ctx = canvas.getContext("2d");
            if (ctx) {
                ctx.scale(scale, scale);
                ctx.drawImage(img, 0, 0);
                canvas.toBlob(pngBlob => {
                    if (!pngBlob) return;
                    const pngUrl = URL.createObjectURL(pngBlob);
                    const a = document.createElement("a");
                    a.href = pngUrl;
                    a.download = `${unit.id}-slide-${safeSlideIdx + 1}.png`;
                    document.body.appendChild(a);
                    a.click();
                    a.remove();
                    URL.revokeObjectURL(pngUrl);
                }, "image/png");
            }
            URL.revokeObjectURL(url);
        };
        img.onerror = () => URL.revokeObjectURL(url);
        img.src = url;
    };

    const activeFrame = primaryObj ? effectiveFrame(primaryObj) : null;
    const presentScale = Math.min(
        (viewportSize.w - (presentConsoleMode ? Math.max(360, viewportSize.w * 0.34) + 72 : 64)) / currentSlide.canvas.width,
        (viewportSize.h - (presentConsoleMode ? 120 : presentNotesOpen ? 190 : 96)) / currentSlide.canvas.height,
    );
    const nextSlide = deck[safeSlideIdx + 1] ?? null;
    const nextPreviewScale = nextSlide ? Math.min(310 / nextSlide.canvas.width, 174 / nextSlide.canvas.height) : 0.24;
    const layersOrdered = [...currentSlide.objects]
        .map((obj, idx) => ({obj, idx}))
        .sort((a, b) => b.obj.frame.z - a.obj.frame.z || b.idx - a.idx)
        .map(item => item.obj);
    const showInspector = look === "classic" || (!layersPanelOpen && (spaceInspectorPinned || selectedObjects.length > 0));

    const commitSlideReorder = (fromIdx: number, insertIdx: number) => {
        if (fromIdx < 0 || fromIdx >= deck.length) return;
        if (insertIdx === fromIdx || insertIdx === fromIdx + 1) return;
        const targetIdx = Math.max(0, Math.min(deck.length - 1, insertIdx > fromIdx ? insertIdx - 1 : insertIdx));
        if (targetIdx === fromIdx) return;
        const fromRoot = deck[fromIdx].rootIndex;
        const toRoot = deck[targetIdx].rootIndex;
        reorderSlide(unit, fromRoot, toRoot);
        setActiveSlideIdx(targetIdx);
        setSelectedIds([]);
        setEditingObjId(null);
        bump();
    };

    const handleStepLayerZ = (obj: SlideObjectView, direction: "forward" | "backward") => {
        const idx = layersOrdered.findIndex(item => item.id === obj.id);
        if (idx === -1) return;
        const swapIdx = direction === "forward" ? idx - 1 : idx + 1;
        if (swapIdx < 0 || swapIdx >= layersOrdered.length) return;
        const reordered = [...layersOrdered];
        [reordered[idx], reordered[swapIdx]] = [reordered[swapIdx], reordered[idx]];
        const total = reordered.length;
        const edits = reordered
            .map((item, pos) => ({item, nextZ: total - pos}))
            .filter(({item, nextZ}) => item.frame.z !== nextZ)
            .map(({item, nextZ}) => ({op: "update" as const, at: item.path, attrs: {frame: {z: nextZ}}}));
        if (edits.length > 0) {
            unit.edit(edits);
            bump();
        }
    };

    const handleToggleSlideNumbers = (next: boolean) => {
        setShowSlideNumbers(next);
        saveSlideMasterSettings(unit.id, {showSlideNumbers: next, footerText: masterFooterText});
        if (deck.length > 0) {
            unit.edit(deck.map(s => ({op: "update" as const, at: [s.rootIndex], attrs: {showSlideNumber: next}})));
            bump();
        }
    };

    const handleChangeMasterFooter = (nextText: string) => {
        setMasterFooterText(nextText);
        saveSlideMasterSettings(unit.id, {showSlideNumbers, footerText: nextText});
    };

    const renderMasterSlideFooter = (slide: SlideView, totalSlides: number) => {
        const trimmedFooter = masterFooterText.trim();
        if (!showSlideNumbers && !trimmedFooter) return null;
        const darkBg = isDarkHex(slide.canvas.background);
        const textColor = darkBg ? "rgba(244, 244, 245, 0.62)" : "rgba(9, 9, 11, 0.46)";
        const numColor = darkBg ? "rgba(244, 244, 245, 0.72)" : "rgba(9, 9, 11, 0.56)";
        return (
            <div
                aria-hidden="true"
                style={{
                    position: "absolute",
                    left: 36,
                    right: 36,
                    bottom: 18,
                    zIndex: 9990,
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    gap: 16,
                    pointerEvents: "none",
                    userSelect: "none",
                    fontSize: 13,
                    lineHeight: 1.2,
                }}
            >
                <span
                    style={{
                        color: textColor,
                        fontWeight: 500,
                        letterSpacing: "0.01em",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                        maxWidth: "74%",
                    }}
                >
                    {trimmedFooter}
                </span>
                {showSlideNumbers && (
                    <span
                        style={{
                            color: numColor,
                            fontWeight: 600,
                            fontVariantNumeric: "tabular-nums",
                            marginLeft: "auto",
                            flexShrink: 0,
                        }}
                    >
                        {slide.slideNumber} / {totalSlides}
                    </span>
                )}
            </div>
        );
    };

    const renderFooterPopover = (extraClass = "", posStyle: React.CSSProperties = {left: 0}) => (
        <div
            className={`ribbon-popover ${extraClass}`}
            style={{
                width: 284,
                background: "#ffffff",
                border: "1px solid #e4e4e7",
                borderRadius: 10,
                boxShadow: "0 12px 32px rgba(9, 9, 11, 0.12)",
                padding: 10,
                ...posStyle,
            }}
            onClick={e => e.stopPropagation()}
        >
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    paddingBottom: 7,
                    marginBottom: 8,
                    borderBottom: "1px solid #e4e4e7",
                    fontSize: 11.5,
                    fontWeight: 700,
                    color: "#09090b",
                }}
            >
                <span>바닥글 / 번호 (Master Footer)</span>
                <span style={{fontSize: 10, fontWeight: 500, color: "#71717a"}}>전체 슬라이드</span>
            </div>

            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    padding: "7px 8px",
                    borderRadius: 7,
                    border: "1px solid #e4e4e7",
                    background: "#fafafa",
                    marginBottom: 9,
                }}
            >
                <div style={{display: "flex", flexDirection: "column", gap: 1}}>
                    <span style={{fontSize: 12, fontWeight: 600, color: "#09090b"}}>슬라이드 번호 표시</span>
                    <span style={{fontSize: 10.5, color: "#71717a", fontVariantNumeric: "tabular-nums"}}>
                        우측 하단 · {currentSlide.slideNumber} / {deck.length}
                    </span>
                </div>
                <button
                    type="button"
                    role="switch"
                    aria-checked={showSlideNumbers}
                    aria-label="슬라이드 번호 표시"
                    onClick={() => handleToggleSlideNumbers(!showSlideNumbers)}
                    style={{
                        width: 34,
                        height: 20,
                        borderRadius: 999,
                        border: "1px solid #e4e4e7",
                        background: showSlideNumbers ? "#09090b" : "#e4e4e7",
                        padding: 2,
                        display: "inline-flex",
                        alignItems: "center",
                        justifyContent: showSlideNumbers ? "flex-end" : "flex-start",
                        cursor: "pointer",
                        flexShrink: 0,
                    }}
                >
                    <span
                        style={{
                            width: 14,
                            height: 14,
                            borderRadius: "50%",
                            background: "#ffffff",
                            display: "block",
                        }}
                    />
                </button>
            </div>

            <div style={{display: "flex", flexDirection: "column", gap: 5}}>
                <label style={{fontSize: 11, fontWeight: 600, color: "#52525b"}}>마스터 바닥글 텍스트 (좌측 하단)</label>
                <div style={{display: "flex", gap: 5}}>
                    <input
                        className="popover-input"
                        style={{
                            flex: 1,
                            minWidth: 0,
                            background: "#ffffff",
                            border: "1px solid #e4e4e7",
                            color: "#09090b",
                            fontSize: 12,
                        }}
                        value={masterFooterText}
                        onChange={e => handleChangeMasterFooter(e.target.value)}
                        placeholder="BaroCSS Office · Confidential"
                    />
                    {masterFooterText && (
                        <button
                            type="button"
                            onClick={() => handleChangeMasterFooter("")}
                            title="바닥글 지우기"
                            style={{
                                border: "1px solid #e4e4e7",
                                background: "#fafafa",
                                color: "#52525b",
                                borderRadius: 6,
                                padding: "0 7px",
                                cursor: "pointer",
                                display: "inline-flex",
                                alignItems: "center",
                            }}
                        >
                            <X size={12} />
                        </button>
                    )}
                </div>
                <div style={{display: "flex", flexWrap: "wrap", gap: 4, marginTop: 2}}>
                    {["BaroCSS Office · Confidential", "DocOffice Suite · 2026"].map(preset => (
                        <button
                            key={preset}
                            type="button"
                            onClick={() => handleChangeMasterFooter(preset)}
                            style={{
                                fontSize: 10.5,
                                fontWeight: 500,
                                color: "#3f3f46",
                                background: "#fafafa",
                                border: "1px solid #e4e4e7",
                                borderRadius: 5,
                                padding: "2px 6px",
                                cursor: "pointer",
                            }}
                        >
                            {preset}
                        </button>
                    ))}
                </div>
            </div>

            <div
                style={{
                    marginTop: 10,
                    padding: "6px 8px",
                    borderRadius: 6,
                    border: "1px solid #e4e4e7",
                    background: "#fafafa",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    fontSize: 10.5,
                    color: "#71717a",
                }}
            >
                <span style={{overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: "70%"}}>
                    {masterFooterText.trim() || "바닥글 없음"}
                </span>
                <span style={{fontWeight: 600, color: "#09090b", fontVariantNumeric: "tabular-nums"}}>
                    {showSlideNumbers ? `${currentSlide.slideNumber} / ${deck.length}` : "번호 숨김"}
                </span>
            </div>
        </div>
    );

    const renderLayersList = () => (
        <div className="layers-list" style={{display: "flex", flexDirection: "column", gap: 4}}>
            {layersOrdered.length === 0 ? (
                <div
                    style={{
                        padding: "18px 10px",
                        textAlign: "center",
                        fontSize: 11.5,
                        color: "#71717a",
                        background: "#fafafa",
                        border: "1px solid #e4e4e7",
                        borderRadius: 8,
                    }}
                >
                    이 슬라이드에 오브젝트가 없습니다.
                </div>
            ) : (
                layersOrdered.map((obj, layerIdx) => {
                    const isSel = selectedIds.includes(obj.id);
                    const {kindLabel, preview} = objectKindMeta(obj);
                    const isTop = layerIdx === 0;
                    const isBottom = layerIdx === layersOrdered.length - 1;
                    return (
                        <div
                            key={obj.id}
                            className={`layer-row ${isSel ? "active" : ""} ${obj.hidden ? "is-hidden" : ""}`}
                            onClick={() => setSelectedIds(expandWithGroup(obj, currentSlide))}
                            style={{
                                display: "flex",
                                alignItems: "center",
                                gap: 6,
                                padding: "6px 7px",
                                borderRadius: 7,
                                border: isSel ? "1px solid #09090b" : "1px solid #e4e4e7",
                                background: isSel ? "#f4f4f5" : "#ffffff",
                                color: "#09090b",
                                opacity: obj.hidden ? 0.48 : 1,
                                cursor: "pointer",
                            }}
                        >
                            <span
                                style={{
                                    width: 22,
                                    height: 22,
                                    borderRadius: 5,
                                    border: "1px solid #e4e4e7",
                                    background: isSel ? "#09090b" : "#fafafa",
                                    color: isSel ? "#ffffff" : "#09090b",
                                    display: "inline-flex",
                                    alignItems: "center",
                                    justifyContent: "center",
                                    flexShrink: 0,
                                }}
                                title={kindLabel}
                            >
                                {renderObjectKindIcon(obj)}
                            </span>
                            <div style={{flex: 1, minWidth: 0, display: "flex", flexDirection: "column", gap: 1}}>
                                <span
                                    style={{
                                        fontSize: 11.5,
                                        fontWeight: isSel ? 700 : 500,
                                        color: "#09090b",
                                        overflow: "hidden",
                                        textOverflow: "ellipsis",
                                        whiteSpace: "nowrap",
                                    }}
                                    title={preview}
                                >
                                    {obj.groupId ? "▣ " : ""}
                                    {preview}
                                </span>
                                <span
                                    style={{
                                        fontSize: 10,
                                        color: "#71717a",
                                        display: "flex",
                                        alignItems: "center",
                                        gap: 4,
                                        fontVariantNumeric: "tabular-nums",
                                    }}
                                >
                                    <span>{kindLabel}</span>
                                    <span>·</span>
                                    <span>z{obj.frame.z}</span>
                                </span>
                            </div>
                            <div className="layer-actions" style={{display: "inline-flex", alignItems: "center", gap: 1, flexShrink: 0}}>
                                <button
                                    type="button"
                                    className="layer-icon-btn"
                                    disabled={isTop}
                                    title="앞으로 가져오기 (z+)"
                                    aria-label="앞으로 가져오기"
                                    style={{
                                        color: isTop ? "#d4d4d8" : "#09090b",
                                        cursor: isTop ? "default" : "pointer",
                                        padding: 3,
                                    }}
                                    onClick={e => {
                                        e.stopPropagation();
                                        handleStepLayerZ(obj, "forward");
                                    }}
                                >
                                    <ArrowUp size={11} />
                                </button>
                                <button
                                    type="button"
                                    className="layer-icon-btn"
                                    disabled={isBottom}
                                    title="뒤로 보내기 (z-)"
                                    aria-label="뒤로 보내기"
                                    style={{
                                        color: isBottom ? "#d4d4d8" : "#09090b",
                                        cursor: isBottom ? "default" : "pointer",
                                        padding: 3,
                                    }}
                                    onClick={e => {
                                        e.stopPropagation();
                                        handleStepLayerZ(obj, "backward");
                                    }}
                                >
                                    <ArrowDown size={11} />
                                </button>
                                <button
                                    type="button"
                                    className="layer-icon-btn"
                                    title={obj.locked ? "잠금 해제" : "잠금"}
                                    aria-label={obj.locked ? "잠금 해제" : "잠금"}
                                    style={{
                                        color: obj.locked ? "#09090b" : "#71717a",
                                        background: obj.locked ? "#e4e4e7" : "transparent",
                                        padding: 3,
                                    }}
                                    onClick={e => {
                                        e.stopPropagation();
                                        updateObjectMeta(unit, obj.path, {locked: !obj.locked});
                                        bump();
                                    }}
                                >
                                    {obj.locked ? <Lock size={11} /> : <Unlock size={11} />}
                                </button>
                                <button
                                    type="button"
                                    className="layer-icon-btn"
                                    title={obj.hidden ? "표시" : "숨기기"}
                                    aria-label={obj.hidden ? "표시" : "숨기기"}
                                    style={{
                                        color: obj.hidden ? "#09090b" : "#71717a",
                                        background: obj.hidden ? "#e4e4e7" : "transparent",
                                        padding: 3,
                                    }}
                                    onClick={e => {
                                        e.stopPropagation();
                                        updateObjectMeta(unit, obj.path, {hidden: !obj.hidden});
                                        bump();
                                    }}
                                >
                                    {obj.hidden ? <EyeOff size={11} /> : <Eye size={11} />}
                                </button>
                            </div>
                        </div>
                    );
                })
            )}
        </div>
    );

    const renderLayoutPresetPopover = (extraClass = "", posStyle: React.CSSProperties = {left: 0}) => (
        <div
            className={`ribbon-popover ${extraClass}`}
            style={{
                width: 312,
                background: "#ffffff",
                border: "1px solid #e4e4e7",
                borderRadius: 10,
                boxShadow: "0 12px 32px rgba(9, 9, 11, 0.12)",
                padding: 8,
                ...posStyle,
            }}
            onClick={e => e.stopPropagation()}
        >
            <div
                style={{
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                    padding: "2px 4px 6px",
                    marginBottom: 4,
                    borderBottom: "1px solid #e4e4e7",
                    fontSize: 11,
                    fontWeight: 700,
                    color: "#09090b",
                }}
            >
                <span>레이아웃 프리셋 (Layouts)</span>
                <span style={{fontSize: 10, fontWeight: 500, color: "#71717a"}}>클릭: 새 슬라이드</span>
            </div>
            <div style={{display: "flex", flexDirection: "column", gap: 4}}>
                {SWISS_LAYOUT_PRESETS.map(preset => (
                    <div
                        key={preset.id}
                        style={{
                            display: "flex",
                            alignItems: "center",
                            gap: 8,
                            padding: "6px 7px",
                            borderRadius: 8,
                            border: "1px solid #e4e4e7",
                            background: "#fafafa",
                        }}
                    >
                        <button
                            type="button"
                            onClick={() => handleApplyLayoutPreset(preset.id, "append")}
                            style={{
                                display: "flex",
                                alignItems: "center",
                                gap: 8,
                                flex: 1,
                                minWidth: 0,
                                border: "none",
                                background: "transparent",
                                padding: 0,
                                cursor: "pointer",
                                textAlign: "left",
                                color: "#09090b",
                            }}
                            title={`${preset.label} 레이아웃으로 새 슬라이드 추가`}
                        >
                            {renderSwissPresetThumb(preset.id)}
                            <div style={{minWidth: 0, flex: 1}}>
                                <div style={{fontSize: 12, fontWeight: 700, color: "#09090b", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis"}}>
                                    {preset.label}
                                </div>
                                <div style={{fontSize: 10.5, color: "#71717a", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis"}}>
                                    {preset.desc}
                                </div>
                            </div>
                        </button>
                        <button
                            type="button"
                            className="btn-xs"
                            style={{
                                flexShrink: 0,
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                color: "#09090b",
                                fontSize: 10.5,
                                fontWeight: 600,
                                padding: "3px 7px",
                                borderRadius: 6,
                                cursor: "pointer",
                            }}
                            title="현재 슬라이드에 이 레이아웃 바로 적용"
                            onClick={() => handleApplyLayoutPreset(preset.id, "replace")}
                        >
                            적용
                        </button>
                    </div>
                ))}
            </div>
        </div>
    );

    return (
        <div
            className={`stage-column ${look === "space" ? "look-space-stage" : "look-classic-stage"}`}
            onClick={() => contextMenu && setContextMenu(null)}
        >
            {/* Classic Office Top Toolbar (Hidden in AI Space look — replaced by Floating Capsule Dock) */}
            {look === "classic" && (
            <div className="ribbon no-print">
                <div className="ribbon-group">
                    <button type="button" className="tool-btn" onClick={() => { unit.undo(); bump(); }} title="실행 취소 (⌘Z)"><Undo2 size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => { unit.redo(); bump(); }} title="다시 실행 (⌘⇧Z)"><Redo2 size={15} /></button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <button type="button" className="tool-btn" onClick={() => handleAddTemplateSlide("blank")} title="새 빈 슬라이드 추가">
                        <Plus size={15} /><span>슬라이드</span>
                    </button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "layout" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "layout" ? null : "layout"))}
                        title="원클릭 슬라이드 레이아웃 프리셋 (표지 · 2단 비교 · KPI 3카드 · 차트+인사이트)"
                    >
                        <LayoutGrid size={14} /><span>레이아웃</span>
                    </button>
                    {openPopover === "layout" && renderLayoutPresetPopover("", {left: 0})}
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "template" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "template" ? null : "template"))}
                        title="레이아웃 템플릿으로 슬라이드 추가"
                    >
                        <LayoutTemplate size={14} /><span>템플릿</span>
                    </button>
                    {openPopover === "template" && (
                        <div className="ribbon-popover" style={{left: 0, width: 236}}>
                            <div className="popover-label">레이아웃 템플릿 추가</div>
                            {SLIDE_LAYOUT_TEMPLATES.map(tpl => (
                                <button
                                    key={tpl.id}
                                    type="button"
                                    className="popover-menu-btn"
                                    style={{display: "flex", flexDirection: "column", alignItems: "flex-start", gap: 2}}
                                    onClick={() => handleAddTemplateSlide(tpl.id)}
                                >
                                    <span style={{fontWeight: 700, fontSize: 12}}>{tpl.label}</span>
                                    <span style={{fontSize: 11, color: "#71717a"}}>{tpl.desc}</span>
                                </button>
                            ))}
                        </div>
                    )}
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "theme" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "theme" ? null : "theme"))}
                        title="1클릭 디자인 테마 적용"
                    >
                        <Palette size={14} /><span>테마</span>
                    </button>
                    {openPopover === "theme" && (
                        <div className="ribbon-popover" style={{left: 88, width: 264}}>
                            <div className="popover-label">슬라이드 디자인 테마</div>
                            {SLIDE_THEMES.map(theme => (
                                <div key={theme.id} className="theme-option-row">
                                    <button
                                        type="button"
                                        className="theme-option-main"
                                        onClick={() => handleApplyTheme(theme, false)}
                                    >
                                        <span
                                            className="theme-swatch-preview"
                                            style={{background: theme.background, borderColor: theme.cards[0].stroke}}
                                        >
                                            <span style={{background: theme.cards[0].stroke}} />
                                        </span>
                                        <div style={{textAlign: "left"}}>
                                            <div style={{fontWeight: 700, fontSize: 12}}>{theme.name}</div>
                                            <div style={{fontSize: 10.5, color: "#71717a"}}>{theme.desc}</div>
                                        </div>
                                    </button>
                                    <button
                                        type="button"
                                        className="btn-xs"
                                        title="모든 슬라이드에 일괄 적용"
                                        onClick={() => handleApplyTheme(theme, true)}
                                    >
                                        전체
                                    </button>
                                </div>
                            ))}
                        </div>
                    )}
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "footer" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "footer" ? null : "footer"))}
                        title="마스터 바닥글 및 슬라이드 번호 설정"
                    >
                        <PanelBottom size={14} /><span>바닥글</span>
                    </button>
                    {openPopover === "footer" && renderFooterPopover("", {left: 148})}
                    <button
                        type="button"
                        className="tool-btn"
                        onClick={() => {
                            duplicateSlide(unit, currentSlide.rootIndex);
                            setActiveSlideIdx(safeSlideIdx + 1);
                            setSelectedIds([]);
                            bump();
                        }}
                        title="현재 슬라이드 복제"
                    >
                        <Copy size={14} />
                    </button>
                </div>

                <div className="ribbon-group" style={{position: "relative"}}>
                    <button type="button" className="tool-btn" onClick={handleInsertTextBox} title="텍스트 상자 추가"><Type size={15} /><span>텍스트</span></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("rectangle")} title="사각형 추가"><Square size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("ellipse")} title="원형 추가"><Circle size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("diamond")} title="마름모 추가"><Diamond size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("triangle")} title="삼각형 추가"><Triangle size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("arrow")} title="화살표 추가"><ArrowRight size={15} /></button>
                    <button type="button" className="tool-btn" onClick={() => handleInsertShape("line")} title="선 추가"><Minus size={15} /></button>
                    <button
                        type="button"
                        className={`tool-btn ${openPopover === "image" ? "active" : ""}`}
                        onClick={() => setOpenPopover(p => (p === "image" ? null : "image"))}
                        title="이미지 삽입"
                    >
                        <ImagePlus size={15} /><span>이미지</span>
                    </button>
                    {openPopover === "image" && (
                        <div className="ribbon-popover" style={{right: 0, width: 264}}>
                            <div className="popover-label">슬라이드 이미지 배치</div>
                            <div style={{display: "flex", flexDirection: "column", gap: 6}}>
                                <input className="popover-input" value={imageUrl} onChange={e => setImageUrl(e.target.value)} placeholder="이미지 URL (https://...)" />
                                <div style={{display: "flex", gap: 6}}>
                                    <button type="button" className="btn-xs" onClick={() => handleInsertImage(imageUrl)}>URL 배치</button>
                                    <button type="button" className="btn-xs" style={{display: "inline-flex", alignItems: "center", gap: 4}} onClick={() => imageInputRef.current?.click()}><Upload size={11} /> 파일</button>
                                    <button type="button" className="btn-xs" onClick={() => handleInsertImage(SAMPLE_SLIDE_IMG, "DocOffice Banner")}>샘플 배너</button>
                                </div>
                            </div>
                        </div>
                    )}
                </div>

                {selectedObjects.length > 0 && (
                    <div className="ribbon-group">
                        <button type="button" className="tool-btn" onClick={() => handleAlign("left")} title="좌측 정렬"><AlignStartVertical size={14} /></button>
                        <button type="button" className="tool-btn" onClick={() => handleAlign("center")} title="가로 중앙"><AlignCenterVertical size={14} /></button>
                        <button type="button" className="tool-btn" onClick={() => handleAlign("right")} title="우측 정렬"><AlignEndVertical size={14} /></button>
                        <button type="button" className="tool-btn" onClick={() => handleAlign("top")} title="상단 정렬"><AlignStartHorizontal size={14} /></button>
                        <button type="button" className="tool-btn" onClick={() => handleAlign("middle")} title="세로 중앙"><AlignCenterHorizontal size={14} /></button>
                        <button type="button" className="tool-btn" onClick={() => handleAlign("bottom")} title="하단 정렬"><AlignEndHorizontal size={14} /></button>
                        {selectedObjects.length >= 3 && (
                            <button type="button" className="tool-btn" onClick={() => handleAlign("distribute-h")} title="가로 균등 분배">
                                <AlignHorizontalDistributeCenter size={14} />
                            </button>
                        )}
                        <span style={{width: 1, height: 16, background: "#e4e4e7", margin: "0 2px"}} />
                        {selectedObjects.length >= 2 && (
                            <button
                                type="button"
                                className="tool-btn"
                                onClick={() => { groupSlideObjects(unit, selectedObjects); bump(); }}
                                title="선택 오브젝트 그룹화 (⌘G)"
                            >
                                <Group size={14} /><span>그룹</span>
                            </button>
                        )}
                        {hasGroupedSelection && (
                            <button
                                type="button"
                                className="tool-btn"
                                onClick={() => { ungroupSlideObjects(unit, selectedObjects); bump(); }}
                                title="그룹 해제 (⌘⇧G)"
                            >
                                <Ungroup size={14} />
                            </button>
                        )}
                        <button
                            type="button"
                            className="tool-btn"
                            onClick={() => {
                                const dupPaths = duplicateSlideObjects(unit, currentSlide.rootIndex, selectedObjects.map(o => o.path));
                                setSelectedIds(dupPaths.map(p => p.join(".")));
                                bump();
                            }}
                            title="선택 오브젝트 복제 (⌘D)"
                        >
                            <Copy size={14} />
                        </button>
                        {primaryObj && (
                            <>
                                <button type="button" className="tool-btn" onClick={() => { bringToFront(unit, primaryObj, currentSlide.objects); bump(); }} title="맨 앞으로 가져오기"><BringToFront size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => { sendToBack(unit, primaryObj, currentSlide.objects); bump(); }} title="맨 뒤로 보내기"><SendToBack size={15} /></button>
                            </>
                        )}
                        <button
                            type="button"
                            className="tool-btn"
                            style={{color: "#dc2626"}}
                            onClick={() => {
                                deleteSlideObjects(unit, selectedObjects.filter(o => !o.locked).map(o => o.path));
                                setSelectedIds([]);
                                bump();
                            }}
                            title="선택 오브젝트 삭제 (Delete)"
                        >
                            <Trash2 size={15} />
                        </button>
                    </div>
                )}

                <div className="ribbon-group" style={{marginLeft: "auto"}}>
                    <button
                        type="button"
                        className={`tool-btn ${layersPanelOpen ? "active" : ""}`}
                        onClick={() => setLayersPanelOpen(o => !o)}
                        title="레이어 패널 토글 (z-index · 잠금 · 숨기기)"
                    >
                        <Layers size={14} /><span>레이어</span>
                    </button>
                    <DropdownMenu
                        align="right"
                        width={200}
                        trigger={({open, toggle}) => (
                            <Button
                                variant="ghost"
                                size="sm"
                                active={open}
                                icon={<Download size={13} />}
                                rightIcon={<ChevronDown size={11} />}
                                onClick={toggle}
                                title="가져오기 / 내보내기"
                            >
                                내보내기
                            </Button>
                        )}
                        items={[
                            {
                                id: "import-pptx",
                                label: "PPTX 가져오기",
                                icon: <Upload size={13} />,
                                onSelect: () => pptxInputRef.current?.click(),
                            },
                            {type: "separator"},
                            {
                                id: "export-pptx",
                                label: "PPTX 내보내기",
                                icon: <Download size={13} />,
                                onSelect: () => downloadPptx("doc-office-deck.pptx", slidesToPptxBytes(deck)),
                            },
                            {
                                id: "export-png",
                                label: "2× PNG 저장",
                                icon: <ImageIcon size={13} />,
                                onSelect: handleExportSlidePng,
                            },
                            {
                                id: "export-pdf",
                                label: "PDF 인쇄",
                                icon: <Printer size={13} />,
                                onSelect: () => window.print(),
                            },
                        ]}
                    />
                    <button type="button" className="tool-btn" onClick={() => setZoom(z => Math.max(0.35, +(z - 0.1).toFixed(2)))} title="축소"><ZoomOut size={14} /></button>
                    <span style={{fontSize: 12, fontWeight: 600, minWidth: 40, textAlign: "center"}}>{Math.round(zoom * 100)}%</span>
                    <button type="button" className="tool-btn" onClick={() => setZoom(z => Math.min(1.25, +(z + 0.1).toFixed(2)))} title="확대"><ZoomIn size={14} /></button>
                    <button
                        type="button"
                        className="tool-btn present-btn"
                        onClick={() => { if (editingObjId) commitInlineEdit(); setPresenting(true); }}
                        title="전체화면 프레젠테이션 시작"
                    >
                        <Play size={13} fill="currentColor" /><span>발표</span>
                    </button>
                </div>
            </div>
            )}

            {/* 3-Zone Presentation Studio */}
            <div className="slide-studio">
                {/* Left Filmstrip with Drag-and-Drop Reordering (auto-collapses below 860px) */}
                {filmstripOpen && (
                <div
                    className="slide-filmstrip"
                    style={{background: "var(--ds-bg-canvas)", borderRight: "1px solid var(--ds-border)"}}
                    onDragOver={e => {
                        if (dragSlideIdx === null) return;
                        e.preventDefault();
                        e.dataTransfer.dropEffect = "move";
                    }}
                    onDragLeave={e => {
                        if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
                            setDropInsertIdx(null);
                        }
                    }}
                    onDrop={e => {
                        if (dragSlideIdx === null) return;
                        e.preventDefault();
                        if (dropInsertIdx !== null) {
                            commitSlideReorder(dragSlideIdx, dropInsertIdx);
                        }
                        setDragSlideIdx(null);
                        setDropInsertIdx(null);
                    }}
                >
                    {deck.map((slide, idx) => {
                        const showDropBefore =
                            dragSlideIdx !== null &&
                            dropInsertIdx === idx &&
                            idx !== dragSlideIdx &&
                            idx !== dragSlideIdx + 1;
                        const showDropAfterLast =
                            idx === deck.length - 1 &&
                            dragSlideIdx !== null &&
                            dropInsertIdx === deck.length &&
                            deck.length !== dragSlideIdx + 1;
                        return (
                            <div key={slide.rootIndex} style={{display: "flex", flexDirection: "column"}}>
                                {showDropBefore && (
                                    <div
                                        aria-hidden="true"
                                        data-slide-drop-indicator={idx}
                                        style={{
                                            height: 0,
                                            borderTop: "2px solid #09090b",
                                            marginLeft: 22,
                                            marginBottom: 8,
                                            borderRadius: 1,
                                            pointerEvents: "none",
                                        }}
                                    />
                                )}
                                <div
                                    draggable
                                    onDragStart={e => {
                                        e.dataTransfer.effectAllowed = "move";
                                        e.dataTransfer.setData("text/plain", String(idx));
                                        setDragSlideIdx(idx);
                                        setDropInsertIdx(null);
                                    }}
                                    onDragOver={e => {
                                        e.preventDefault();
                                        e.dataTransfer.dropEffect = "move";
                                        if (dragSlideIdx === null) return;
                                        const rect = e.currentTarget.getBoundingClientRect();
                                        const nextInsert = e.clientY > rect.top + rect.height / 2 ? idx + 1 : idx;
                                        setDropInsertIdx(prev => (prev === nextInsert ? prev : nextInsert));
                                    }}
                                    onDrop={e => {
                                        e.preventDefault();
                                        e.stopPropagation();
                                        const parsed = Number.parseInt(e.dataTransfer.getData("text/plain"), 10);
                                        const fromIdx = dragSlideIdx ?? (Number.isNaN(parsed) ? -1 : parsed);
                                        const rect = e.currentTarget.getBoundingClientRect();
                                        const fallbackInsert = e.clientY > rect.top + rect.height / 2 ? idx + 1 : idx;
                                        const insertIdx = dropInsertIdx ?? fallbackInsert;
                                        if (fromIdx >= 0) {
                                            commitSlideReorder(fromIdx, insertIdx);
                                        }
                                        setDragSlideIdx(null);
                                        setDropInsertIdx(null);
                                    }}
                                    onDragEnd={() => {
                                        setDragSlideIdx(null);
                                        setDropInsertIdx(null);
                                    }}
                                    className={`slide-thumb-item ${idx === safeSlideIdx ? "active" : ""}`}
                                    style={{
                                        opacity: dragSlideIdx === idx ? 0.45 : 1,
                                        cursor: dragSlideIdx === idx ? "grabbing" : "grab",
                                    }}
                                    onClick={() => { setActiveSlideIdx(idx); setSelectedIds([]); setEditingObjId(null); }}
                                    title="드래그하여 슬라이드 순서 변경"
                                >
                                    <div
                                        className="slide-thumb-num"
                                        style={{color: idx === safeSlideIdx ? "#18181b" : "#71717a"}}
                                    >
                                        {slide.slideNumber}
                                    </div>
                                    <div
                                        className="slide-thumb-frame"
                                        style={{
                                            background: slide.canvas.background,
                                            borderColor: idx === safeSlideIdx ? "#18181b" : "#e4e4e7",
                                            boxShadow:
                                                idx === safeSlideIdx
                                                    ? "0 0 0 2px rgba(24, 24, 27, 0.14)"
                                                    : undefined,
                                        }}
                                    >
                                        <div className="slide-thumb-scaled">
                                            {slide.objects.filter(o => !o.hidden).map(obj => (
                                                <div
                                                    key={obj.id}
                                                    style={{
                                                        position: "absolute",
                                                        left: obj.frame.x,
                                                        top: obj.frame.y,
                                                        width: obj.frame.width,
                                                        height: obj.frame.height,
                                                        transform: `rotate(${obj.frame.rotation}deg)`,
                                                        zIndex: obj.frame.z,
                                                        overflow: "hidden",
                                                    }}
                                                >
                                                    {renderObjectBody(obj, slide.canvas.background, {
                                                        isBold: isTextBoxBold(unit, obj.path),
                                                    })}
                                                </div>
                                            ))}
                                            {renderMasterSlideFooter(slide, deck.length)}
                                        </div>
                                    </div>
                                    {deck.length > 1 && idx === safeSlideIdx && (
                                        <button
                                            type="button"
                                            className="slide-thumb-del"
                                            title="슬라이드 삭제"
                                            onClick={e => {
                                                e.stopPropagation();
                                                deleteSlide(unit, slide.rootIndex);
                                                setActiveSlideIdx(Math.max(0, idx - 1));
                                                setSelectedIds([]);
                                                bump();
                                            }}
                                        >
                                            <Trash2 size={11} />
                                        </button>
                                    )}
                                </div>
                                {showDropAfterLast && (
                                    <div
                                        aria-hidden="true"
                                        data-slide-drop-indicator={deck.length}
                                        style={{
                                            height: 0,
                                            borderTop: "2px solid #09090b",
                                            marginLeft: 22,
                                            marginTop: 8,
                                            borderRadius: 1,
                                            pointerEvents: "none",
                                        }}
                                    />
                                )}
                            </div>
                        );
                    })}
                    <button
                        type="button"
                        className="slide-add-thumb-btn"
                        style={{borderColor: "#d4d4d8", color: "#52525b"}}
                        onClick={() => handleAddTemplateSlide("blank")}
                    >
                        <Plus size={14} /> 새 슬라이드
                    </button>
                </div>
                )}

                {/* Center Dot-Grid Design Artboard */}
                <div ref={canvasAreaRef} className="slide-canvas-area" style={{position: "relative"}}>
                    {!filmstripOpen && (
                        <div
                            className="no-print"
                            style={{position: "absolute", top: 12, left: 12, zIndex: 610}}
                        >
                            <IconButton
                                size="sm"
                                bordered
                                onClick={() => setFilmstripOpen(true)}
                                title="슬라이드 목록 열기"
                                aria-label="슬라이드 목록 열기"
                            >
                                <PanelLeft size={14} />
                            </IconButton>
                        </div>
                    )}
                    {/* Contextual Object Align & Distribute Toolbar */}
                    {selectedObjects.length > 0 && !editingObjId && (
                        <div
                            className="no-print"
                            role="toolbar"
                            aria-label="오브젝트 정렬 및 분배"
                            onPointerDown={e => e.stopPropagation()}
                            style={{
                                position: "absolute",
                                top: 12,
                                left: "50%",
                                transform: "translateX(-50%)",
                                zIndex: 620,
                                display: "inline-flex",
                                alignItems: "center",
                                gap: 2,
                                padding: "4px 8px",
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                borderRadius: 9,
                                boxShadow: "0 8px 24px rgba(9, 9, 11, 0.08)",
                                whiteSpace: "nowrap",
                            }}
                        >
                            <span
                                style={{
                                    fontSize: 11,
                                    fontWeight: 600,
                                    color: "#71717a",
                                    padding: "2px 7px",
                                    background: "#fafafa",
                                    border: "1px solid #e4e4e7",
                                    borderRadius: 6,
                                    marginRight: 4,
                                }}
                            >
                                {selectedObjects.length === 1
                                    ? "캔버스 정렬 (1280×720)"
                                    : `선택 정렬 (${selectedObjects.length})`}
                            </span>
                            {(
                                [
                                    {mode: "left", label: "좌측 정렬", icon: AlignStartVertical},
                                    {mode: "center", label: "가로 중앙", icon: AlignCenterVertical},
                                    {mode: "right", label: "우측 정렬", icon: AlignEndVertical},
                                ] as const
                            ).map(btn => {
                                const Icon = btn.icon;
                                return (
                                    <button
                                        key={btn.mode}
                                        type="button"
                                        className="space-icon-btn"
                                        onClick={() => handleAlign(btn.mode)}
                                        title={btn.label}
                                        aria-label={btn.label}
                                        style={{color: "#09090b"}}
                                    >
                                        <Icon size={14} />
                                    </button>
                                );
                            })}
                            <span style={{width: 1, height: 16, background: "#e4e4e7", margin: "0 3px"}} />
                            {(
                                [
                                    {mode: "top", label: "상단 정렬", icon: AlignStartHorizontal},
                                    {mode: "middle", label: "세로 중앙", icon: AlignCenterHorizontal},
                                    {mode: "bottom", label: "하단 정렬", icon: AlignEndHorizontal},
                                ] as const
                            ).map(btn => {
                                const Icon = btn.icon;
                                return (
                                    <button
                                        key={btn.mode}
                                        type="button"
                                        className="space-icon-btn"
                                        onClick={() => handleAlign(btn.mode)}
                                        title={btn.label}
                                        aria-label={btn.label}
                                        style={{color: "#09090b"}}
                                    >
                                        <Icon size={14} />
                                    </button>
                                );
                            })}
                            {selectedObjects.length >= 3 && (
                                <>
                                    <span style={{width: 1, height: 16, background: "#e4e4e7", margin: "0 3px"}} />
                                    <button
                                        type="button"
                                        className="space-btn"
                                        onClick={() => handleAlign("distribute-h")}
                                        title="가로 균등 분배"
                                        aria-label="가로 균등 분배"
                                        style={{
                                            height: 26,
                                            padding: "0 8px",
                                            fontSize: 11.5,
                                            fontWeight: 600,
                                            color: "#09090b",
                                            background: "#fafafa",
                                            border: "1px solid #e4e4e7",
                                            borderRadius: 6,
                                        }}
                                    >
                                        <AlignHorizontalDistributeCenter size={13} />
                                        <span>가로 균등 분배</span>
                                    </button>
                                    <button
                                        type="button"
                                        className="space-icon-btn"
                                        onClick={() => handleAlign("distribute-v")}
                                        title="세로 균등 분배"
                                        aria-label="세로 균등 분배"
                                        style={{color: "#09090b"}}
                                    >
                                        <AlignVerticalDistributeCenter size={14} />
                                    </button>
                                </>
                            )}
                        </div>
                    )}
                    <div
                        className="slide-artboard-scroll"
                        style={{
                            backgroundColor: "#f4f4f5",
                            backgroundImage: "radial-gradient(#d4d4d8 1px, transparent 1px)",
                        }}
                        onPointerDown={handleArtboardPointerDown}
                        onContextMenu={e => {
                            e.preventDefault();
                            setContextMenu({x: e.clientX, y: e.clientY});
                        }}
                    >
                        <div style={{width: currentSlide.canvas.width * zoom, height: currentSlide.canvas.height * zoom, position: "relative", margin: "auto"}}>
                            <div
                                ref={canvasElRef}
                                className="slide-artboard"
                                style={{
                                    width: currentSlide.canvas.width,
                                    height: currentSlide.canvas.height,
                                    background: currentSlide.canvas.background,
                                    transform: `scale(${zoom})`,
                                    transformOrigin: "top left",
                                }}
                            >
                                {currentSlide.objects.filter(o => !o.hidden).map(obj => {
                                    const f = effectiveFrame(obj);
                                    const isSelected = selectedIds.includes(obj.id);
                                    const isSingleSelected = isSelected && selectedIds.length === 1;
                                    const isEditing = editingObjId === obj.id;
                                    const isHeadingSize = f.y < 180 && f.width > 500;
                                    const objBold = isTextBoxBold(unit, obj.path);
                                    const editFontSize = obj.fontSize ?? (isHeadingSize ? 40 : 22);
                                    const editFontWeight =
                                        objBold !== undefined
                                            ? objBold
                                                ? editFontSize >= 32
                                                    ? 800
                                                    : 700
                                                : 400
                                            : obj.fontSize !== undefined
                                              ? obj.fontSize >= 32
                                                  ? 800
                                                  : 500
                                              : isHeadingSize
                                                ? 800
                                                : 500;

                                    return (
                                        <div
                                            key={obj.id}
                                            data-slide-object={obj.id}
                                            className={`slide-object ${isSelected ? "selected" : ""} ${obj.locked ? "locked" : ""}`}
                                            style={{
                                                left: f.x,
                                                top: f.y,
                                                width: f.width,
                                                height: f.height,
                                                zIndex: f.z,
                                                transform: `rotate(${f.rotation}deg)`,
                                            }}
                                            onPointerDown={e => startMove(e, obj)}
                                            onContextMenu={e => {
                                                e.preventDefault();
                                                e.stopPropagation();
                                                if (!selectedIds.includes(obj.id)) {
                                                    setSelectedIds(expandWithGroup(obj, currentSlide));
                                                }
                                                setContextMenu({x: e.clientX, y: e.clientY});
                                            }}
                                            onDoubleClick={e => {
                                                e.stopPropagation();
                                                if (obj.locked) return;
                                                if (obj.type === "text-box") {
                                                    setSelectedIds([obj.id]);
                                                    setEditingObjId(obj.id);
                                                    setEditDraft(obj.text ?? "");
                                                } else if (obj.type === "shape" && obj.shapeKind !== "line" && obj.shapeKind !== "arrow") {
                                                    setSelectedIds([obj.id]);
                                                    setEditingObjId(obj.id);
                                                    setEditDraft(obj.label ?? "");
                                                }
                                            }}
                                        >
                                            {isEditing && obj.type === "shape" ? (
                                                <div style={{position: "relative", width: "100%", height: "100%"}}>
                                                    {renderShapeSvg(obj)}
                                                    <textarea
                                                        autoFocus
                                                        className="slide-shape-editor"
                                                        style={{wordBreak: "keep-all", overflowWrap: "break-word"}}
                                                        value={editDraft}
                                                        onChange={e => setEditDraft(e.target.value)}
                                                        onBlur={commitInlineEdit}
                                                        onKeyDown={e => { if (e.key === "Escape") commitInlineEdit(); }}
                                                        onPointerDown={e => e.stopPropagation()}
                                                        placeholder="도형 텍스트 입력..."
                                                    />
                                                </div>
                                            ) : isEditing ? (
                                                <textarea
                                                    autoFocus
                                                    className="slide-textbox-editor"
                                                    style={{
                                                        fontSize: editFontSize,
                                                        fontWeight: editFontWeight,
                                                        lineHeight: 1.5,
                                                        padding: "8px 10px",
                                                        textAlign: obj.textAlign ?? "left",
                                                        wordBreak: "keep-all",
                                                        overflowWrap: "break-word",
                                                        color:
                                                            obj.textColor ||
                                                            (isDarkHex(currentSlide.canvas.background) ? "#fafafa" : "#18181b"),
                                                        borderColor: "#18181b",
                                                    }}
                                                    value={editDraft}
                                                    onChange={e => setEditDraft(e.target.value)}
                                                    onBlur={commitInlineEdit}
                                                    onKeyDown={e => { if (e.key === "Escape") commitInlineEdit(); }}
                                                    onPointerDown={e => e.stopPropagation()}
                                                />
                                            ) : (
                                                renderObjectBody(obj, currentSlide.canvas.background, {
                                                    interactive: isSingleSelected && !obj.locked,
                                                    isBold: objBold,
                                                    onEditTableCell: (r, c, val) => {
                                                        const nextRows = (obj.tableRows ?? []).map((row, rIdx) =>
                                                            rIdx === r ? row.map((cell, cIdx) => (cIdx === c ? val : cell)) : row,
                                                        );
                                                        updateSlideTable(unit, obj.path, {rows: nextRows});
                                                        bump();
                                                    },
                                                })
                                            )}

                                            {isSingleSelected && !isEditing && !obj.locked && (
                                                <>
                                                    <div className="slide-rotate-handle" title="드래그하여 회전 (Shift: 15° 스냅)" onPointerDown={e => startRotate(e, obj)}>
                                                        <RotateCw size={12} />
                                                    </div>
                                                    {(["nw", "n", "ne", "e", "se", "s", "sw", "w"] as ResizeHandle[]).map(h => (
                                                        <div key={h} className={`slide-resize-handle handle-${h}`} onPointerDown={e => startResize(e, obj, h)} />
                                                    ))}
                                                </>
                                            )}
                                        </div>
                                    );
                                })}

                                {marquee && <div className="slide-marquee-box" style={{left: marquee.x, top: marquee.y, width: marquee.w, height: marquee.h}} />}
                                {guides.x.map((gx, i) => <div key={`gx-${i}`} className="slide-guide-v" style={{left: gx}} />)}
                                {guides.y.map((gy, i) => <div key={`gy-${i}`} className="slide-guide-h" style={{top: gy}} />)}
                                {guides.spacings.map((sp, i) =>
                                    sp.axis === "x" ? (
                                        <div
                                            key={`sp-x-${i}`}
                                            className="slide-spacing-guide horiz"
                                            style={{left: sp.from, top: sp.cross, width: Math.max(1, sp.to - sp.from)}}
                                        >
                                            <span className="slide-spacing-pill">{sp.dist}px</span>
                                        </div>
                                    ) : (
                                        <div
                                            key={`sp-y-${i}`}
                                            className="slide-spacing-guide vert"
                                            style={{left: sp.cross, top: sp.from, height: Math.max(1, sp.to - sp.from)}}
                                        >
                                            <span className="slide-spacing-pill">{sp.dist}px</span>
                                        </div>
                                    ),
                                )}
                                {dragHud && (
                                    <div className="slide-drag-hud" style={{left: dragHud.x, top: dragHud.y}}>
                                        {dragHud.text}
                                    </div>
                                )}
                                {renderMasterSlideFooter(currentSlide, deck.length)}
                            </div>
                        </div>
                    </div>

                    {/* Sleek 248px Monochrome Floating Layers Panel */}
                    {layersPanelOpen && (
                        <aside
                            className="no-print"
                            aria-label="레이어 패널"
                            onPointerDown={e => e.stopPropagation()}
                            onClick={e => e.stopPropagation()}
                            style={{
                                position: "absolute",
                                top: 12,
                                right: 12,
                                bottom: look === "space" ? 102 : 52,
                                width: 248,
                                background: "#ffffff",
                                border: "1px solid #e4e4e7",
                                borderRadius: 10,
                                boxShadow: "0 12px 32px rgba(9, 9, 11, 0.10)",
                                zIndex: 660,
                                display: "flex",
                                flexDirection: "column",
                                overflow: "hidden",
                            }}
                        >
                            <div
                                style={{
                                    display: "flex",
                                    alignItems: "center",
                                    justifyContent: "space-between",
                                    padding: "9px 10px",
                                    background: "#fafafa",
                                    borderBottom: "1px solid #e4e4e7",
                                    flexShrink: 0,
                                }}
                            >
                                <div style={{display: "flex", alignItems: "center", gap: 6, minWidth: 0}}>
                                    <Layers size={13} color="#09090b" />
                                    <span style={{fontSize: 12, fontWeight: 700, color: "#09090b"}}>레이어</span>
                                    <span
                                        style={{
                                            fontSize: 10.5,
                                            fontWeight: 600,
                                            color: "#71717a",
                                            padding: "1px 6px",
                                            borderRadius: 999,
                                            background: "#ffffff",
                                            border: "1px solid #e4e4e7",
                                            fontVariantNumeric: "tabular-nums",
                                        }}
                                    >
                                        {layersOrdered.length}
                                    </span>
                                </div>
                                <button
                                    type="button"
                                    className="layer-icon-btn"
                                    onClick={() => setLayersPanelOpen(false)}
                                    title="레이어 패널 닫기"
                                    aria-label="레이어 패널 닫기"
                                    style={{color: "#52525b"}}
                                >
                                    <X size={13} />
                                </button>
                            </div>
                            <div style={{flex: 1, overflowY: "auto", padding: 8}}>
                                {renderLayersList()}
                            </div>
                        </aside>
                    )}

                    {/* Floating AI Space Dock Upward Popovers (rendered as sibling of dock to avoid overflow clipping) */}
                    {look === "space" && openPopover && (
                        <div ref={dockPopoverRef} className="no-print">
                            {openPopover === "insert" && (
                                <div
                                    className="ds-popover"
                                    role="menu"
                                    aria-label="슬라이드 오브젝트 삽입"
                                    style={{
                                        position: "absolute",
                                        top: "auto",
                                        bottom: 94,
                                        width: 204,
                                        zIndex: 9500,
                                        ...getDockPopoverHorizontalStyle(204),
                                    }}
                                    onClick={e => e.stopPropagation()}
                                >
                                    <div className="ds-menu-label">기본 요소</div>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            handleInsertTextBox();
                                            setOpenPopover(null);
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><Type size={13} /><span>텍스트 상자</span></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            handleInsertShape("rectangle");
                                            setOpenPopover(null);
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><Square size={13} /><span>사각형</span></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            handleInsertShape("ellipse");
                                            setOpenPopover(null);
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><Circle size={13} /><span>원 / 타원</span></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            handleInsertShape("arrow");
                                            setOpenPopover(null);
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><ArrowRight size={13} /><span>화살표</span></span>
                                    </button>
                                    {selectedObjects.length === 2 && (
                                        <button
                                            type="button"
                                            role="menuitem"
                                            className="ds-menu-item is-active"
                                            onClick={() => {
                                                const path = connectSlideObjects(unit, currentSlide.rootIndex, selectedObjects[0], selectedObjects[1]);
                                                setSelectedIds([path.join(".")]);
                                                bump();
                                                setOpenPopover(null);
                                            }}
                                        >
                                            <span className="ds-menu-item-left"><Link2 size={13} /><span>스마트 연결선</span></span>
                                        </button>
                                    )}
                                    <div className="ds-menu-sep" role="separator" />
                                    <div className="ds-menu-label">데이터 &amp; 미디어</div>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            handleInsertTable();
                                            setOpenPopover(null);
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><Table2 size={13} /><span>표 (Table)</span></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            handleInsertChart("bar");
                                            setOpenPopover(null);
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><BarChart3 size={13} /><span>차트 (Chart)</span></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            handleInsertLiveKpiCard();
                                            setOpenPopover(null);
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><Database size={13} /><span>시트 KPI 카드</span></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            setOpenPopover(null);
                                            imageInputRef.current?.click();
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><ImagePlus size={13} /><span>이미지 업로드</span></span>
                                    </button>
                                </div>
                            )}

                            {openPopover === "design" && (
                                <div
                                    className="ds-popover"
                                    role="menu"
                                    aria-label="슬라이드 디자인"
                                    style={{
                                        position: "absolute",
                                        top: "auto",
                                        bottom: 94,
                                        width: 212,
                                        zIndex: 9500,
                                        ...getDockPopoverHorizontalStyle(212),
                                    }}
                                    onClick={e => e.stopPropagation()}
                                >
                                    <div className="ds-menu-label">슬라이드 디자인</div>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => setOpenPopover("layout")}
                                    >
                                        <span className="ds-menu-item-left"><LayoutGrid size={13} /><span>레이아웃 프리셋</span></span>
                                        <span className="ds-menu-item-hint"><ChevronRight size={12} /></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => setOpenPopover("template")}
                                    >
                                        <span className="ds-menu-item-left"><LayoutTemplate size={13} /><span>슬라이드 템플릿</span></span>
                                        <span className="ds-menu-item-hint"><ChevronRight size={12} /></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => setOpenPopover("theme")}
                                    >
                                        <span className="ds-menu-item-left"><Palette size={13} /><span>디자인 테마</span></span>
                                        <span className="ds-menu-item-hint"><ChevronRight size={12} /></span>
                                    </button>
                                    <div className="ds-menu-sep" role="separator" />
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => setOpenPopover("footer")}
                                    >
                                        <span className="ds-menu-item-left"><PanelBottom size={13} /><span>마스터 바닥글·번호</span></span>
                                        <span className="ds-menu-item-hint"><ChevronRight size={12} /></span>
                                    </button>
                                </div>
                            )}

                            {openPopover === "layout" &&
                                renderLayoutPresetPopover("", {
                                    position: "absolute",
                                    top: "auto",
                                    bottom: 94,
                                    zIndex: 9500,
                                    ...getDockPopoverHorizontalStyle(312),
                                })}

                            {openPopover === "template" && (
                                <div
                                    className="ds-popover"
                                    style={{
                                        position: "absolute",
                                        top: "auto",
                                        bottom: 94,
                                        width: 248,
                                        padding: 8,
                                        zIndex: 9500,
                                        ...getDockPopoverHorizontalStyle(248),
                                    }}
                                    onClick={e => e.stopPropagation()}
                                >
                                    <div className="ds-menu-label">레이아웃 템플릿 추가</div>
                                    {SLIDE_LAYOUT_TEMPLATES.map(tpl => (
                                        <button
                                            key={tpl.id}
                                            type="button"
                                            className="ds-menu-item"
                                            style={{flexDirection: "column", alignItems: "flex-start", gap: 2, whiteSpace: "normal"}}
                                            onClick={() => handleAddTemplateSlide(tpl.id)}
                                        >
                                            <span style={{fontWeight: 600, fontSize: 12, color: "var(--ds-text)"}}>{tpl.label}</span>
                                            <span style={{fontSize: 11, color: "var(--ds-text-muted)"}}>{tpl.desc}</span>
                                        </button>
                                    ))}
                                    {onGenerateFromDoc && (
                                        <>
                                            <div className="ds-menu-sep" role="separator" />
                                            <button
                                                type="button"
                                                className="ds-menu-item"
                                                style={{fontWeight: 600}}
                                                onClick={() => {
                                                    setOpenPopover(null);
                                                    onGenerateFromDoc();
                                                }}
                                            >
                                                <span className="ds-menu-item-left">
                                                    <Sparkles size={13} />
                                                    <span>문서(Docs)에서 슬라이드 자동 생성</span>
                                                </span>
                                            </button>
                                        </>
                                    )}
                                </div>
                            )}

                            {openPopover === "theme" && (
                                <div
                                    className="ds-popover"
                                    style={{
                                        position: "absolute",
                                        top: "auto",
                                        bottom: 94,
                                        width: 268,
                                        padding: 8,
                                        zIndex: 9500,
                                        ...getDockPopoverHorizontalStyle(268),
                                    }}
                                    onClick={e => e.stopPropagation()}
                                >
                                    <div className="ds-menu-label">슬라이드 디자인 테마</div>
                                    {SLIDE_THEMES.map(theme => (
                                        <div key={theme.id} className="theme-option-row">
                                            <button
                                                type="button"
                                                className="theme-option-main"
                                                onClick={() => handleApplyTheme(theme, false)}
                                            >
                                                <span
                                                    className="theme-swatch-preview"
                                                    style={{background: theme.background, borderColor: theme.cards[0].stroke}}
                                                >
                                                    <span style={{background: theme.cards[0].stroke}} />
                                                </span>
                                                <div style={{textAlign: "left"}}>
                                                    <div style={{fontWeight: 600, fontSize: 12, color: "var(--ds-text)"}}>{theme.name}</div>
                                                    <div style={{fontSize: 10.5, color: "var(--ds-text-muted)"}}>{theme.desc}</div>
                                                </div>
                                            </button>
                                            <Button
                                                variant="subtle"
                                                size="xs"
                                                title="모든 슬라이드에 일괄 적용"
                                                onClick={() => handleApplyTheme(theme, true)}
                                            >
                                                전체
                                            </Button>
                                        </div>
                                    ))}
                                </div>
                            )}

                            {openPopover === "footer" &&
                                renderFooterPopover("", {
                                    position: "absolute",
                                    top: "auto",
                                    bottom: 94,
                                    zIndex: 9500,
                                    ...getDockPopoverHorizontalStyle(284),
                                })}

                            {openPopover === "export" && (
                                <div
                                    className="ds-popover"
                                    role="menu"
                                    aria-label="가져오기 및 내보내기"
                                    style={{
                                        position: "absolute",
                                        top: "auto",
                                        bottom: 94,
                                        width: 196,
                                        zIndex: 9500,
                                        ...getDockPopoverHorizontalStyle(196),
                                    }}
                                    onClick={e => e.stopPropagation()}
                                >
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            setOpenPopover(null);
                                            pptxInputRef.current?.click();
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><Upload size={13} /><span>PPTX 가져오기</span></span>
                                    </button>
                                    <div className="ds-menu-sep" role="separator" />
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            setOpenPopover(null);
                                            downloadPptx("doc-office-deck.pptx", slidesToPptxBytes(deck));
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><Download size={13} /><span>PPTX 내보내기</span></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            setOpenPopover(null);
                                            handleExportSlidePng();
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><ImageIcon size={13} /><span>2× PNG 저장</span></span>
                                    </button>
                                    <button
                                        type="button"
                                        role="menuitem"
                                        className="ds-menu-item"
                                        onClick={() => {
                                            setOpenPopover(null);
                                            window.print();
                                        }}
                                    >
                                        <span className="ds-menu-item-left"><Printer size={13} /><span>PDF 인쇄</span></span>
                                    </button>
                                </div>
                            )}
                        </div>
                    )}

                    {/* Floating AI Space Dock (8 calm controls) */}
                    {look === "space" && (
                        <div ref={dockRef} className="space-slide-dock no-print" role="toolbar" aria-label="슬라이드 도구">
                            <IconButton
                                size="sm"
                                onClick={() => {
                                    unit.undo();
                                    bump();
                                }}
                                title="실행 취소 (⌘Z)"
                                aria-label="실행 취소"
                            >
                                <Undo2 size={14} />
                            </IconButton>
                            <IconButton
                                size="sm"
                                onClick={() => {
                                    unit.redo();
                                    bump();
                                }}
                                title="다시 실행 (⌘⇧Z)"
                                aria-label="다시 실행"
                            >
                                <Redo2 size={14} />
                            </IconButton>
                            <ToolbarDivider />
                            <Button
                                variant="ghost"
                                size="sm"
                                icon={<Plus size={13} />}
                                onClick={() => handleAddTemplateSlide("blank")}
                                title="새 슬라이드"
                            >
                                슬라이드
                            </Button>
                            <Button
                                variant="ghost"
                                size="sm"
                                active={openPopover === "insert"}
                                icon={<SquarePlus size={13} />}
                                rightIcon={<ChevronDown size={11} />}
                                onClick={e => toggleDockPopover("insert", e.currentTarget)}
                                title="텍스트 · 도형 · 표 · 차트 · KPI · 이미지 삽입"
                            >
                                삽입
                            </Button>
                            <Button
                                variant="ghost"
                                size="sm"
                                active={
                                    openPopover === "design" ||
                                    openPopover === "layout" ||
                                    openPopover === "template" ||
                                    openPopover === "theme" ||
                                    openPopover === "footer"
                                }
                                icon={<Palette size={13} />}
                                rightIcon={<ChevronDown size={11} />}
                                onClick={e => toggleDockPopover("design", e.currentTarget)}
                                title="레이아웃 · 템플릿 · 테마 · 바닥글"
                            >
                                디자인
                            </Button>
                            <Button
                                variant="ghost"
                                size="sm"
                                active={layersPanelOpen}
                                icon={<Layers size={13} />}
                                onClick={() => {
                                    setOpenPopover(null);
                                    setLayersPanelOpen(o => !o);
                                }}
                                title="레이어 패널 토글 (z-index · 잠금 · 숨기기)"
                            >
                                레이어
                            </Button>
                            <Button
                                variant="ghost"
                                size="sm"
                                active={showInspector}
                                icon={<SlidersHorizontal size={13} />}
                                onClick={() => {
                                    setOpenPopover(null);
                                    setLayersPanelOpen(false);
                                    setSpaceInspectorPinned(p => !p);
                                }}
                                title="속성 패널 토글"
                            >
                                속성
                            </Button>
                            <Button
                                variant="ghost"
                                size="sm"
                                active={openPopover === "export"}
                                icon={<Download size={13} />}
                                rightIcon={<ChevronDown size={11} />}
                                onClick={e => toggleDockPopover("export", e.currentTarget)}
                                title="PPTX · PNG · PDF 가져오기 및 내보내기"
                            >
                                내보내기
                            </Button>
                            <ToolbarDivider />
                            <Button
                                variant="primary"
                                size="sm"
                                icon={<Play size={12} fill="currentColor" />}
                                onClick={() => {
                                    setOpenPopover(null);
                                    if (editingObjId) commitInlineEdit();
                                    setPresenting(true);
                                }}
                                title="전체화면 발표 시작"
                            >
                                발표
                            </Button>
                        </div>
                    )}

                    <input ref={imageInputRef} type="file" accept="image/*" style={{display: "none"}} onChange={handleImageFile} />
                    <input ref={pptxInputRef} type="file" accept=".pptx" style={{display: "none"}} onChange={handlePptxImportFile} />
                    {/* Speaker Notes Strip */}
                    <div className="slide-notes-bar" style={{background: "#ffffff", borderTop: "1px solid #e4e4e7"}}>
                        <span className="slide-notes-label">발표자 노트</span>
                        <input
                            className="slide-notes-input"
                            value={currentSlide.notes}
                            onChange={e => { updateSlideNotes(unit, currentSlide.rootIndex, e.target.value); bump(); }}
                            placeholder="이 슬라이드의 발표자 노트를 입력하세요..."
                        />
                    </div>
                </div>

                {/* Right Inspector with Props | Layers Tabs (Auto-hides in AI Space when nothing is selected) */}
                {showInspector && (
                <aside className={`slide-inspector ${look === "space" ? "floating-space-inspector" : ""}`}>
                    <div className="insp-tabs">
                        <button type="button" className={`insp-tab-btn ${inspectorTab === "props" ? "active" : ""}`} onClick={() => setInspectorTab("props")}>
                            <SlidersHorizontal size={12} /> 속성
                        </button>
                        <button type="button" className={`insp-tab-btn ${inspectorTab === "layers" ? "active" : ""}`} onClick={() => setInspectorTab("layers")}>
                            <Layers size={12} /> 레이어 ({currentSlide.objects.length})
                        </button>
                        {look === "space" && (
                            <button
                                type="button"
                                className="layer-icon-btn"
                                style={{marginLeft: "auto"}}
                                title="속성 패널 닫기"
                                onClick={() => {
                                    setSpaceInspectorPinned(false);
                                    setSelectedIds([]);
                                }}
                            >
                                <X size={13} />
                            </button>
                        )}
                    </div>

                    {inspectorTab === "layers" ? (
                        renderLayersList()
                    ) : selectedObjects.length > 1 ? (
                        <>
                            <div className="insp-title">
                                다중 선택 ({selectedObjects.length}개){hasGroupedSelection ? " · 그룹" : ""}
                            </div>
                            <div style={{display: "flex", gap: 6, marginBottom: 10}}>
                                <button type="button" className="btn-xs" style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}} onClick={() => { groupSlideObjects(unit, selectedObjects); bump(); }}>
                                    <Group size={12} /> 그룹화 (⌘G)
                                </button>
                                {selectedObjects.length === 2 && (
                                    <button
                                        type="button"
                                        className="btn-xs btn-accept"
                                        style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}}
                                        onClick={() => {
                                            const path = connectSlideObjects(unit, currentSlide.rootIndex, selectedObjects[0], selectedObjects[1]);
                                            setSelectedIds([path.join(".")]);
                                            bump();
                                        }}
                                    >
                                        <Link2 size={12} /> 연결선
                                    </button>
                                )}
                                {hasGroupedSelection && (
                                    <button type="button" className="btn-xs" style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}} onClick={() => { ungroupSlideObjects(unit, selectedObjects); bump(); }}>
                                        <Ungroup size={12} /> 해제
                                    </button>
                                )}
                            </div>
                            <div className="insp-subtitle">정렬 (Align)</div>
                            <div className="align-btn-grid">
                                <button type="button" className="tool-btn" onClick={() => handleAlign("left")} title="왼쪽 맞춤"><AlignStartVertical size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("center")} title="가로 가운데 맞춤"><AlignCenterVertical size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("right")} title="오른쪽 맞춤"><AlignEndVertical size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("top")} title="위쪽 맞춤"><AlignStartHorizontal size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("middle")} title="세로 가운데 맞춤"><AlignCenterHorizontal size={15} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("bottom")} title="아래쪽 맞춤"><AlignEndHorizontal size={15} /></button>
                            </div>
                            {selectedObjects.length >= 3 && (
                                <>
                                    <div className="insp-subtitle">균등 분배 (Distribute)</div>
                                    <div style={{display: "flex", gap: 6}}>
                                        <button type="button" className="btn-xs" style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}} onClick={() => handleAlign("distribute-h")}><AlignHorizontalDistributeCenter size={13} /> 가로</button>
                                        <button type="button" className="btn-xs" style={{flex: 1, display: "inline-flex", alignItems: "center", justifyContent: "center", gap: 4}} onClick={() => handleAlign("distribute-v")}><AlignVerticalDistributeCenter size={13} /> 세로</button>
                                    </div>
                                </>
                            )}
                        </>
                    ) : primaryObj && activeFrame ? (
                        <>
                            <div className="insp-title">
                                {primaryObj.type === "shape"
                                    ? `도형 (${primaryObj.shapeKind})`
                                    : primaryObj.type === "image"
                                      ? "이미지"
                                      : primaryObj.type === "chart"
                                        ? "차트"
                                        : primaryObj.type === "table"
                                          ? "데이터 표"
                                          : "텍스트 상자"}{" "}
                                속성
                            </div>

                            <div className="insp-subtitle" style={{marginTop: 0}}>캔버스 정렬</div>
                            <div className="align-btn-grid" style={{marginBottom: 10}}>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("left")} title="캔버스 왼쪽"><AlignStartVertical size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("center")} title="캔버스 가로 중앙"><AlignCenterVertical size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("right")} title="캔버스 오른쪽"><AlignEndVertical size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("top")} title="캔버스 상단"><AlignStartHorizontal size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("middle")} title="캔버스 세로 중앙"><AlignCenterHorizontal size={14} /></button>
                                <button type="button" className="tool-btn" onClick={() => handleAlign("bottom")} title="캔버스 하단"><AlignEndHorizontal size={14} /></button>
                            </div>

                            <div className="insp-grid">
                                <label className="insp-field"><span>X</span><input type="number" value={activeFrame.x} onChange={e => { updateObjectFrame(unit, primaryObj.path, {x: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>Y</span><input type="number" value={activeFrame.y} onChange={e => { updateObjectFrame(unit, primaryObj.path, {y: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>W</span><input type="number" value={activeFrame.width} onChange={e => { updateObjectFrame(unit, primaryObj.path, {width: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>H</span><input type="number" value={activeFrame.height} onChange={e => { updateObjectFrame(unit, primaryObj.path, {height: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>회전°</span><input type="number" value={activeFrame.rotation} onChange={e => { updateObjectFrame(unit, primaryObj.path, {rotation: Number(e.target.value)}); bump(); }} /></label>
                                <label className="insp-field"><span>레이어 Z</span><input type="number" value={activeFrame.z} onChange={e => { updateObjectFrame(unit, primaryObj.path, {z: Number(e.target.value)}); bump(); }} /></label>
                            </div>

                            {primaryObj.type === "shape" && (
                                <>
                                    <div className="insp-subtitle">채우기 색상</div>
                                    <div className="swatch-row">
                                        {SWATCHES.map(c => (
                                            <button key={c} type="button" className={`swatch ${primaryObj.fill === c ? "active" : ""}`} style={{background: c}} onClick={() => { updateShapeStyle(unit, primaryObj.path, {fill: c}); bump(); }} />
                                        ))}
                                    </div>
                                    <div className="insp-subtitle">테두리 색상</div>
                                    <div className="swatch-row">
                                        {STROKE_SWATCHES.map(c => (
                                            <button key={c} type="button" className={`swatch ${primaryObj.stroke === c ? "active" : ""}`} style={{background: c}} onClick={() => { updateShapeStyle(unit, primaryObj.path, {stroke: c}); bump(); }} />
                                        ))}
                                    </div>
                                    <div className="insp-subtitle">테두리 굵기 ({primaryObj.strokeWidth ?? 2}px)</div>
                                    <input type="range" min={0} max={10} value={primaryObj.strokeWidth ?? 2} style={{width: "100%"}} onChange={e => { updateShapeStyle(unit, primaryObj.path, {strokeWidth: Number(e.target.value)}); bump(); }} />
                                    <div style={{display: "flex", gap: 6, marginTop: 6}}>
                                        <button type="button" className={`btn-xs ${primaryObj.dashed ? "active" : ""}`} style={{flex: 1}} onClick={() => { updateShapeStyle(unit, primaryObj.path, {dashed: !primaryObj.dashed}); bump(); }}>점선 테두리</button>
                                        <button type="button" className={`btn-xs ${primaryObj.shadow ? "active" : ""}`} style={{flex: 1}} onClick={() => { updateShapeStyle(unit, primaryObj.path, {shadow: !primaryObj.shadow}); bump(); }}>그림자</button>
                                    </div>
                                    <div className="insp-subtitle">투명도 ({primaryObj.opacity ?? 100}%)</div>
                                    <input type="range" min={10} max={100} value={primaryObj.opacity ?? 100} style={{width: "100%"}} onChange={e => { updateShapeStyle(unit, primaryObj.path, {opacity: Number(e.target.value)}); bump(); }} />
                                    {primaryObj.shapeKind === "rectangle" && (
                                        <>
                                            <div className="insp-subtitle">모서리 둥글기 ({primaryObj.radius ?? 12}px)</div>
                                            <input type="range" min={0} max={64} value={primaryObj.radius ?? 12} style={{width: "100%"}} onChange={e => { updateShapeStyle(unit, primaryObj.path, {radius: Number(e.target.value)}); bump(); }} />
                                        </>
                                    )}
                                    <div style={{fontSize: 11, color: "#71717a", marginTop: 8}}>
                                        팁: 도형을 <strong>더블클릭</strong>하면 도형 안에 직접 텍스트를 입력할 수 있습니다.
                                    </div>
                                </>
                            )}

                            {primaryObj.type === "text-box" && (
                                <>
                                    <div className="insp-subtitle">글자 크기 & 정렬</div>
                                    <div style={{display: "flex", gap: 6, alignItems: "center"}}>
                                        <input type="number" min={10} max={120} className="popover-input" style={{width: 66}} value={primaryObj.fontSize ?? (activeFrame.y < 180 && activeFrame.width > 500 ? 40 : 22)} onChange={e => { updateTextBoxStyle(unit, primaryObj.path, {fontSize: Number(e.target.value)}); bump(); }} />
                                        <button type="button" className={`tool-btn ${primaryObj.textAlign === "left" ? "active" : ""}`} onClick={() => { updateTextBoxStyle(unit, primaryObj.path, {textAlign: "left"}); bump(); }}><AlignLeft size={14} /></button>
                                        <button type="button" className={`tool-btn ${primaryObj.textAlign === "center" ? "active" : ""}`} onClick={() => { updateTextBoxStyle(unit, primaryObj.path, {textAlign: "center"}); bump(); }}><AlignCenter size={14} /></button>
                                        <button type="button" className={`tool-btn ${primaryObj.textAlign === "right" ? "active" : ""}`} onClick={() => { updateTextBoxStyle(unit, primaryObj.path, {textAlign: "right"}); bump(); }}><AlignRight size={14} /></button>
                                    </div>
                                    <div className="insp-subtitle">글자 색상</div>
                                    <div className="swatch-row">
                                        {TEXT_SWATCHES.map(c => (
                                            <button key={c || "auto"} type="button" className={`swatch ${primaryObj.textColor === c ? "active" : ""}`} style={{background: c || "#ffffff"}} title={c || "자동"} onClick={() => { updateTextBoxStyle(unit, primaryObj.path, {textColor: c}); bump(); }} />
                                        ))}
                                    </div>
                                </>
                            )}

                            {primaryObj.type === "table" && (
                                <>
                                    <div className="insp-subtitle">표 구조 편집 ({primaryObj.tableRows?.length ?? 0}행 × {primaryObj.tableRows?.[0]?.length ?? 0}열)</div>
                                    <div style={{display: "flex", gap: 6}}>
                                        <button
                                            type="button"
                                            className="btn-xs"
                                            style={{flex: 1}}
                                            onClick={() => {
                                                const rows = primaryObj.tableRows ?? [["항목", "값"]];
                                                const cols = rows[0]?.length ?? 2;
                                                updateSlideTable(unit, primaryObj.path, {rows: [...rows, Array.from({length: cols}, () => "")]});
                                                bump();
                                            }}
                                        >
                                            + 행 추가
                                        </button>
                                        <button
                                            type="button"
                                            className="btn-xs"
                                            style={{flex: 1}}
                                            onClick={() => {
                                                const rows = primaryObj.tableRows ?? [["항목", "값"]];
                                                updateSlideTable(unit, primaryObj.path, {
                                                    rows: rows.map((r, i) => [...r, i === 0 ? `열 ${r.length + 1}` : ""]),
                                                });
                                                bump();
                                            }}
                                        >
                                            + 열 추가
                                        </button>
                                    </div>
                                    <div className="insp-subtitle">헤더 배경 색상</div>
                                    <div className="swatch-row">
                                        {SWATCHES.map(c => (
                                            <button key={c} type="button" className={`swatch ${primaryObj.headerFill === c ? "active" : ""}`} style={{background: c}} onClick={() => { updateSlideTable(unit, primaryObj.path, {headerFill: c}); bump(); }} />
                                        ))}
                                    </div>
                                    <div style={{fontSize: 11, color: "#71717a", marginTop: 6}}>
                                        팁: 표가 선택된 상태에서 셀을 클릭해 바로 내용을 편집할 수 있습니다.
                                    </div>
                                </>
                            )}

                            {primaryObj.type === "chart" && (
                                <>
                                    <div className="insp-subtitle">차트 유형</div>
                                    <div className="chart-type-tabs">
                                        {(
                                            [
                                                {kind: "bar", label: "막대", icon: BarChart3},
                                                {kind: "line", label: "선", icon: TrendingUp},
                                                {kind: "pie", label: "도넛", icon: PieChart},
                                            ] as const
                                        ).map(item => {
                                            const Icon = item.icon;
                                            return (
                                                <button
                                                    key={item.kind}
                                                    type="button"
                                                    className={`chart-type-btn ${primaryObj.chartKind === item.kind ? "active" : ""}`}
                                                    onClick={() => {
                                                        updateSlideChart(unit, primaryObj.path, {kind: item.kind});
                                                        bump();
                                                    }}
                                                >
                                                    <Icon size={12} /> {item.label}
                                                </button>
                                            );
                                        })}
                                    </div>
                                    <div className="insp-subtitle">차트 제목</div>
                                    <input
                                        className="popover-input"
                                        style={{width: "100%"}}
                                        value={primaryObj.chartTitle ?? ""}
                                        onChange={e => {
                                            updateSlideChart(unit, primaryObj.path, {title: e.target.value});
                                            bump();
                                        }}
                                    />
                                    <div className="insp-subtitle">강조 색상</div>
                                    <div className="swatch-row">
                                        {STROKE_SWATCHES.map(c => (
                                            <button key={c} type="button" className={`swatch ${primaryObj.accentColor === c ? "active" : ""}`} style={{background: c}} onClick={() => { updateSlideChart(unit, primaryObj.path, {accentColor: c}); bump(); }} />
                                        ))}
                                    </div>
                                    {workspace && (
                                        <div
                                            style={{
                                                marginTop: 8,
                                                padding: 8,
                                                borderRadius: 6,
                                                border: "1px solid #e4e4e7",
                                                background: "#fafafa",
                                                display: "flex",
                                                flexDirection: "column",
                                                gap: 6,
                                            }}
                                        >
                                            <div className="insp-subtitle" style={{margin: 0, display: "flex", justifyContent: "space-between", alignItems: "center"}}>
                                                <span>⚡ 시트 라이브 차트 연동</span>
                                                {primaryObj.chartSourceUnitId && (
                                                    <button
                                                        type="button"
                                                        className="btn-xs"
                                                        onClick={() => {
                                                            const res = resolveSheetChartData(
                                                                workspace,
                                                                primaryObj.chartSourceUnitId!,
                                                                primaryObj.chartSourceRange || "A2:B4",
                                                            );
                                                            if (!res.error && res.data.length > 0) {
                                                                updateSlideChart(unit, primaryObj.path, {
                                                                    data: res.data,
                                                                    lastSyncedAt: new Date().toISOString(),
                                                                });
                                                                bump();
                                                            }
                                                        }}
                                                    >
                                                        동기화
                                                    </button>
                                                )}
                                            </div>
                                            <select
                                                className="popover-input"
                                                style={{width: "100%", fontSize: 11.5}}
                                                value={primaryObj.chartSourceUnitId ?? ""}
                                                onChange={e => {
                                                    const nextSheet = e.target.value;
                                                    const nextRange = primaryObj.chartSourceRange || "A2:B4";
                                                    if (!nextSheet) {
                                                        updateSlideChart(unit, primaryObj.path, {sourceUnitId: "", sourceRange: ""});
                                                        bump();
                                                        return;
                                                    }
                                                    const res = resolveSheetChartData(workspace, nextSheet, nextRange);
                                                    updateSlideChart(unit, primaryObj.path, {
                                                        sourceUnitId: nextSheet,
                                                        sourceRange: nextRange,
                                                        ...(res.data.length > 0 ? {data: res.data} : {}),
                                                        lastSyncedAt: new Date().toISOString(),
                                                    });
                                                    bump();
                                                }}
                                            >
                                                <option value="">수동 입력 (시트 미연동)</option>
                                                {workspace
                                                    .listUnits()
                                                    .filter(u => u.kind === "sheet")
                                                    .map(s => (
                                                        <option key={s.id} value={s.id}>
                                                            {s.title} ({s.id})
                                                        </option>
                                                    ))}
                                            </select>
                                            {primaryObj.chartSourceUnitId && (
                                                <input
                                                    className="popover-input"
                                                    style={{width: "100%", fontSize: 11.5, fontFamily: "ui-monospace, Menlo, monospace"}}
                                                    value={primaryObj.chartSourceRange ?? "A2:B4"}
                                                    placeholder="예: A2:B4"
                                                    onChange={e => {
                                                        const nextRange = e.target.value.toUpperCase();
                                                        const res = resolveSheetChartData(workspace, primaryObj.chartSourceUnitId!, nextRange);
                                                        updateSlideChart(unit, primaryObj.path, {
                                                            sourceRange: nextRange,
                                                            ...(!res.error && res.data.length > 0 ? {data: res.data} : {}),
                                                            lastSyncedAt: new Date().toISOString(),
                                                        });
                                                        bump();
                                                    }}
                                                />
                                            )}
                                        </div>
                                    )}
                                    <div className="insp-subtitle" style={{display: "flex", justifyContent: "space-between", alignItems: "center"}}>
                                        <span>데이터 항목</span>
                                        <button
                                            type="button"
                                            className="btn-xs"
                                            onClick={() => {
                                                const cur = primaryObj.chartData ?? [];
                                                updateSlideChart(unit, primaryObj.path, {
                                                    data: [...cur, {label: `항목 ${cur.length + 1}`, value: 30}],
                                                });
                                                bump();
                                            }}
                                        >
                                            + 항목
                                        </button>
                                    </div>
                                    <div className="slide-chart-data-rows">
                                        {(primaryObj.chartData ?? []).map((d, idx) => (
                                            <div key={idx} className="slide-chart-data-row">
                                                <input
                                                    className="popover-input"
                                                    style={{flex: 1, minWidth: 0}}
                                                    value={d.label}
                                                    onChange={e => {
                                                        const next = (primaryObj.chartData ?? []).map((it, i) =>
                                                            i === idx ? {...it, label: e.target.value} : it,
                                                        );
                                                        updateSlideChart(unit, primaryObj.path, {data: next});
                                                        bump();
                                                    }}
                                                />
                                                <input
                                                    type="number"
                                                    className="popover-input"
                                                    style={{width: 64}}
                                                    value={d.value}
                                                    onChange={e => {
                                                        const next = (primaryObj.chartData ?? []).map((it, i) =>
                                                            i === idx ? {...it, value: Number(e.target.value) || 0} : it,
                                                        );
                                                        updateSlideChart(unit, primaryObj.path, {data: next});
                                                        bump();
                                                    }}
                                                />
                                            </div>
                                        ))}
                                    </div>
                                </>
                            )}
                        </>
                    ) : (
                        <>
                            <div className="insp-title">슬라이드 캔버스</div>
                            <div style={{fontSize: 12, color: "#52525b", marginBottom: 10}}>
                                크기: <strong>{currentSlide.canvas.width} × {currentSlide.canvas.height}</strong> (16:9)
                            </div>
                            <div className="insp-subtitle">배경 테마</div>
                            <div className="swatch-row">
                                {SWATCHES.map(c => (
                                    <button key={c} type="button" className={`swatch ${currentSlide.canvas.background === c ? "active" : ""}`} style={{background: c}} onClick={() => { updateSlideBackground(unit, currentSlide.rootIndex, c); bump(); }} />
                                ))}
                            </div>
                            <div className="insp-subtitle">발표 전환 효과 (Transition)</div>
                            <select
                                className="ribbon-select"
                                style={{width: "100%", height: 30}}
                                value={currentSlide.transition}
                                onChange={e => { updateSlideTransition(unit, currentSlide.rootIndex, e.target.value as SlideTransitionKind); bump(); }}
                            >
                                <option value="none">없음 (None)</option>
                                <option value="fade">페이드 (Fade)</option>
                                <option value="slide">슬라이드 밀기 (Slide)</option>
                                <option value="zoom">확대 전환 (Zoom)</option>
                            </select>
                            <div style={{fontSize: 11, color: "#71717a", marginTop: 14, lineHeight: 1.6}}>
                                • 도형 더블클릭으로 내부 텍스트 직접 입력<br />
                                • 캔버스 우클릭으로 빠른 컨텍스트 메뉴 열기<br />
                                • 좌측 필름스트립을 드래그해 슬라이드 순서 변경
                            </div>
                        </>
                    )}
                </aside>
                )}
            </div>

            {/* Canvas Right-Click Context Menu */}
            {contextMenu && (
                <div
                    className="ctx-menu"
                    style={{left: Math.min(contextMenu.x, window.innerWidth - 200), top: Math.min(contextMenu.y, window.innerHeight - 260)}}
                    onClick={e => e.stopPropagation()}
                >
                    {selectedObjects.length > 0 && (
                        <>
                            <button type="button" className="ctx-menu-item" onClick={() => { clipboardRef.current = cloneSlideObjectNodes(unit, selectedObjects.map(o => o.path), 28); setContextMenu(null); }}>복사 (⌘C)</button>
                            <button type="button" className="ctx-menu-item" onClick={() => { const d = duplicateSlideObjects(unit, currentSlide.rootIndex, selectedObjects.map(o => o.path)); setSelectedIds(d.map(p => p.join("."))); setContextMenu(null); bump(); }}>복제 (⌘D)</button>
                            {selectedObjects.length >= 2 && (
                                <button type="button" className="ctx-menu-item" onClick={() => { groupSlideObjects(unit, selectedObjects); setContextMenu(null); bump(); }}>그룹화 (⌘G)</button>
                            )}
                            {hasGroupedSelection && (
                                <button type="button" className="ctx-menu-item" onClick={() => { ungroupSlideObjects(unit, selectedObjects); setContextMenu(null); bump(); }}>그룹 해제 (⌘⇧G)</button>
                            )}
                            {primaryObj && (
                                <>
                                    <div className="ctx-menu-sep" />
                                    <button type="button" className="ctx-menu-item" onClick={() => { bringToFront(unit, primaryObj, currentSlide.objects); setContextMenu(null); bump(); }}>맨 앞으로 가져오기</button>
                                    <button type="button" className="ctx-menu-item" onClick={() => { sendToBack(unit, primaryObj, currentSlide.objects); setContextMenu(null); bump(); }}>맨 뒤로 보내기</button>
                                    <button type="button" className="ctx-menu-item" onClick={() => { updateObjectMeta(unit, primaryObj.path, {locked: !primaryObj.locked}); setContextMenu(null); bump(); }}>{primaryObj.locked ? "잠금 해제" : "위치 잠금"}</button>
                                </>
                            )}
                            <div className="ctx-menu-sep" />
                            <button type="button" className="ctx-menu-item danger" onClick={() => { deleteSlideObjects(unit, selectedObjects.filter(o => !o.locked).map(o => o.path)); setSelectedIds([]); setContextMenu(null); bump(); }}>삭제 (Delete)</button>
                        </>
                    )}
                    {clipboardRef.current.length > 0 && (
                        <button type="button" className="ctx-menu-item" onClick={() => { const p = pasteSlideObjectNodes(unit, currentSlide.rootIndex, clipboardRef.current); setSelectedIds(p.map(x => x.join("."))); setContextMenu(null); bump(); }}>붙여넣기 (⌘V)</button>
                    )}
                    {selectedObjects.length === 0 && clipboardRef.current.length === 0 && (
                        <>
                            <button type="button" className="ctx-menu-item" onClick={() => { handleInsertTextBox(); setContextMenu(null); }}>텍스트 상자 추가</button>
                            <button type="button" className="ctx-menu-item" onClick={() => { handleInsertShape("rectangle"); setContextMenu(null); }}>사각형 추가</button>
                        </>
                    )}
                </div>
            )}

            <div className="status-footer">
                <span>
                    DocOffice Slides · 절대좌표 디자인 캔버스 (1280×720 · CRDT) · 슬라이드 {currentSlide.slideNumber} / {deck.length}
                </span>
                <span>
                    {selectedObjects.length > 1
                        ? `다중 선택: ${selectedObjects.length}개 오브젝트`
                        : primaryObj && activeFrame
                          ? `선택: ${primaryObj.type} (X:${activeFrame.x}, Y:${activeFrame.y}, W:${activeFrame.width}, H:${activeFrame.height}, ${activeFrame.rotation}°)`
                          : `오브젝트 ${currentSlide.objects.length}개 · 전환: ${currentSlide.transition}`}
                </span>
            </div>

            {/* Full-Screen Presentation Mode Overlay with Slide Transitions */}
            {presenting && (
                <div className="present-overlay" role="dialog" aria-label="프레젠테이션 모드">
                    <div className="present-progress-track" aria-hidden="true">
                        <div
                            className="present-progress-fill"
                            style={{width: `${Math.round((currentSlide.slideNumber / Math.max(1, deck.length)) * 100)}%`}}
                        />
                    </div>
                    <div className={`present-stage ${presentConsoleMode ? "is-console" : ""}`}>
                        <div className="present-main-col">
                            <div
                                key={`${currentSlide.rootIndex}-${currentSlide.transition}`}
                                className={`present-slide-box present-tr-${currentSlide.transition}`}
                                style={{width: currentSlide.canvas.width * presentScale, height: currentSlide.canvas.height * presentScale}}
                            >
                                <div
                                    style={{
                                        width: currentSlide.canvas.width,
                                        height: currentSlide.canvas.height,
                                        background: currentSlide.canvas.background,
                                        transform: `scale(${presentScale})`,
                                        transformOrigin: "top left",
                                        position: "relative",
                                        overflow: "hidden",
                                        borderRadius: 8,
                                        boxShadow: "0 24px 64px rgba(0, 0, 0, 0.55)",
                                    }}
                                >
                                    {currentSlide.objects.filter(o => !o.hidden).map(obj => (
                                        <div
                                            key={obj.id}
                                            style={{
                                                position: "absolute",
                                                left: obj.frame.x,
                                                top: obj.frame.y,
                                                width: obj.frame.width,
                                                height: obj.frame.height,
                                                zIndex: obj.frame.z,
                                                transform: `rotate(${obj.frame.rotation}deg)`,
                                            }}
                                        >
                                            {renderObjectBody(obj, currentSlide.canvas.background, {
                                                isBold: isTextBoxBold(unit, obj.path),
                                            })}
                                        </div>
                                    ))}
                                    {renderMasterSlideFooter(currentSlide, deck.length)}
                                </div>
                            </div>
                        </div>

                        {presentConsoleMode && (
                            <aside className="present-console-side" aria-label="발표자 콘솔">
                                <div className="present-clock-card">
                                    <div>
                                        <div className="present-card-eyebrow">경과 시간</div>
                                        <div className="present-clock-big">
                                            {String(Math.floor(presentSeconds / 60)).padStart(2, "0")}:
                                            {String(presentSeconds % 60).padStart(2, "0")}
                                        </div>
                                    </div>
                                    <div style={{textAlign: "right"}}>
                                        <div className="present-card-eyebrow">현재 시각</div>
                                        <div className="present-clock-sub">
                                            {new Date().toLocaleTimeString("ko-KR", {hour: "2-digit", minute: "2-digit"})}
                                        </div>
                                    </div>
                                </div>

                                <div className="present-next-card">
                                    <div className="present-card-eyebrow">
                                        다음 슬라이드 {nextSlide ? `(#${nextSlide.slideNumber} · ${nextSlide.title || "제목 없음"})` : "(마지막)"}
                                    </div>
                                    {nextSlide ? (
                                        <div
                                            className="present-next-thumb"
                                            style={{
                                                width: Math.round(nextSlide.canvas.width * nextPreviewScale),
                                                height: Math.round(nextSlide.canvas.height * nextPreviewScale),
                                            }}
                                            onClick={() => setActiveSlideIdx(i => Math.min(deck.length - 1, i + 1))}
                                            title="클릭하여 다음 슬라이드로 이동"
                                        >
                                            <div
                                                style={{
                                                    width: nextSlide.canvas.width,
                                                    height: nextSlide.canvas.height,
                                                    background: nextSlide.canvas.background,
                                                    transform: `scale(${nextPreviewScale})`,
                                                    transformOrigin: "top left",
                                                    position: "relative",
                                                    overflow: "hidden",
                                                }}
                                            >
                                                {nextSlide.objects.filter(o => !o.hidden).map(obj => (
                                                    <div
                                                        key={obj.id}
                                                        style={{
                                                            position: "absolute",
                                                            left: obj.frame.x,
                                                            top: obj.frame.y,
                                                            width: obj.frame.width,
                                                            height: obj.frame.height,
                                                            zIndex: obj.frame.z,
                                                            transform: `rotate(${obj.frame.rotation}deg)`,
                                                        }}
                                                    >
                                                        {renderObjectBody(obj, nextSlide.canvas.background, {
                                                            isBold: isTextBoxBold(unit, obj.path),
                                                        })}
                                                    </div>
                                                ))}
                                                {renderMasterSlideFooter(nextSlide, deck.length)}
                                            </div>
                                        </div>
                                    ) : (
                                        <div className="present-next-end">발표의 마지막 슬라이드입니다.</div>
                                    )}
                                </div>

                                <div className="present-notes-card">
                                    <div className="present-notes-card-head">
                                        <span className="present-card-eyebrow">발표자 노트 ({currentSlide.slideNumber}/{deck.length})</span>
                                        <div style={{display: "inline-flex", gap: 4}}>
                                            <button
                                                type="button"
                                                className="present-hud-btn"
                                                style={{padding: "2px 6px", fontSize: 11}}
                                                onClick={() => setPresentNotesFontSize(s => Math.max(13, s - 2))}
                                                title="노트 글자 작게"
                                            >
                                                A-
                                            </button>
                                            <button
                                                type="button"
                                                className="present-hud-btn"
                                                style={{padding: "2px 6px", fontSize: 11}}
                                                onClick={() => setPresentNotesFontSize(s => Math.min(26, s + 2))}
                                                title="노트 글자 크게"
                                            >
                                                A+
                                            </button>
                                        </div>
                                    </div>
                                    <textarea
                                        className="present-notes-textarea"
                                        style={{fontSize: presentNotesFontSize}}
                                        value={currentSlide.notes}
                                        onChange={e => {
                                            updateSlideNotes(unit, currentSlide.rootIndex, e.target.value);
                                            bump();
                                        }}
                                        placeholder="이 슬라이드의 발표자 노트를 입력하거나 읽으세요..."
                                    />
                                </div>
                            </aside>
                        )}
                    </div>

                    {presentNotesOpen && !presentConsoleMode && (
                        <div className="present-notes-drawer">
                            <div style={{flex: 1}}>
                                <strong>발표자 노트 ({currentSlide.slideNumber}/{deck.length}):</strong>{" "}
                                {currentSlide.notes || "등록된 발표자 노트가 없습니다."}
                            </div>
                            {deck[safeSlideIdx + 1] && (
                                <span className="present-next-pill">
                                    다음 #{deck[safeSlideIdx + 1].slideNumber}: {deck[safeSlideIdx + 1].title || "슬라이드"}
                                </span>
                            )}
                        </div>
                    )}

                    {presentGridOpen && (
                        <div className="present-grid-overlay" onClick={() => setPresentGridOpen(false)}>
                            <div className="present-grid-modal" onClick={e => e.stopPropagation()}>
                                <div className="present-grid-title">슬라이드 빠른 이동 ({deck.length}장)</div>
                                <div className="present-grid-cards">
                                    {deck.map((s, idx) => (
                                        <button
                                            key={s.rootIndex}
                                            type="button"
                                            className={`present-grid-card ${idx === safeSlideIdx ? "active" : ""}`}
                                            onClick={() => {
                                                setActiveSlideIdx(idx);
                                                setPresentGridOpen(false);
                                            }}
                                        >
                                            <div className="present-grid-preview" style={{background: s.canvas.background}}>
                                                <span style={{color: isDarkHex(s.canvas.background) ? "#f8fafc" : "#0f172a", fontWeight: 700, fontSize: 12}}>
                                                    {s.title || `슬라이드 ${s.slideNumber}`}
                                                </span>
                                            </div>
                                            <span className="present-grid-num">#{s.slideNumber} · 오브젝트 {s.objects.length}개</span>
                                        </button>
                                    ))}
                                </div>
                            </div>
                        </div>
                    )}

                    <div className="present-hud">
                        <button type="button" className="present-hud-btn" disabled={safeSlideIdx === 0} onClick={() => setActiveSlideIdx(i => Math.max(0, i - 1))} title="이전 슬라이드 (←)"><ChevronLeft size={16} /></button>
                        <span className="present-counter">{currentSlide.slideNumber} / {deck.length}</span>
                        <button type="button" className="present-hud-btn" disabled={safeSlideIdx >= deck.length - 1} onClick={() => setActiveSlideIdx(i => Math.min(deck.length - 1, i + 1))} title="다음 슬라이드 (→ / Space)"><ChevronRight size={16} /></button>
                        <span className="present-hud-sep" />
                        <span className="present-timer" title="발표 경과 시간">
                            <Timer size={13} />
                            <span>
                                {String(Math.floor(presentSeconds / 60)).padStart(2, "0")}:
                                {String(presentSeconds % 60).padStart(2, "0")}
                            </span>
                        </span>
                        <button type="button" className="present-hud-btn" onClick={() => setPresentTimerRunning(r => !r)} title={presentTimerRunning ? "타이머 일시정지" : "타이머 재개"}>
                            {presentTimerRunning ? <Pause size={13} /> : <Play size={13} />}
                        </button>
                        <button type="button" className="present-hud-btn" onClick={() => setPresentSeconds(0)} title="타이머 초기화">
                            <RotateCcw size={13} />
                        </button>
                        <span className="present-hud-sep" />
                        <button
                            type="button"
                            className={`present-hud-btn ${presentConsoleMode ? "active" : ""}`}
                            onClick={() => setPresentConsoleMode(o => !o)}
                            title="발표자 콘솔 (현재 + 다음 슬라이드 + 타이머 + 노트, 단축키 P)"
                        >
                            <Columns2 size={14} /> 발표자 보기
                        </button>
                        <button type="button" className={`present-hud-btn ${presentGridOpen ? "active" : ""}`} onClick={() => setPresentGridOpen(o => !o)} title="전체 슬라이드 그리드 점프"><LayoutGrid size={14} /> 목차</button>
                        <button type="button" className={`present-hud-btn ${presentNotesOpen ? "active" : ""}`} onClick={() => setPresentNotesOpen(o => !o)} title="발표자 노트 보기 (N)"><FileText size={14} /> 노트</button>
                        <button type="button" className="present-hud-btn exit" onClick={() => setPresenting(false)} title="프레젠테이션 종료 (ESC)"><X size={14} /> 종료</button>
                    </div>
                </div>
            )}
        </div>
    );
}

export default SlideStage;
