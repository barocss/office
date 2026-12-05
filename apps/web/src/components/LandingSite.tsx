import {useState} from "react";
import {
    ArrowRight,
    ArrowUpRight,
    Check,
    ClipboardList,
    Copy,
    FileSpreadsheet,
    FileText,
    Globe,
    Presentation,
    Terminal,
    Workflow,
} from "lucide-react";
import {useLocale} from "../lib/i18n.ts";

type EditorKind =
    | "doc"
    | "sheet"
    | "slide"
    | "board"
    | "form"
    | "database"
    | "notebook"
    | "spec"
    | "workflow"
    | "flags"
    | "api"
    | "timeline"
    | "diagram"
    | "dashboard"
    | "design"
    | "issue"
    | "schedule";
type PreviewTab = "sync" | "doc" | "sheet" | "slide" | "board" | "form";

interface LandingSiteProps {
    onLaunchEditor: (kind: EditorKind) => void;
    onOpenDocs: (slug?: string) => void;
    onOpenShowcase: () => void;
    onOpenPlayground: () => void;
    onOpenChangelog: () => void;
}

const CODE_TABS: Array<{id: string; labelKo: string; labelEn: string; code: string}> = [
    {
        id: "mcp",
        labelKo: "Claude / Codex",
        labelEn: "Claude / Codex",
        code: `# 1. Claude Code / Codex / Cursor one-line setup
npx @barocss/office-sdk setup --client claude --write
npx @barocss/office-sdk setup --client codex --write

# 2. Or connect directly (43 Tools + Resources + 5 Prompts)
claude mcp add barocss-office -- npx -y @barocss/office-sdk mcp --file ./workspace.json`,
    },
    {
        id: "sdk",
        labelKo: "Node.js SDK",
        labelEn: "Node.js SDK",
        code: `import { Workspace } from "@barocss/office-core";
import { createOffice } from "@barocss/office-sdk";

const ws = new Workspace({ actor: "ai_agent" });
const office = createOffice(ws);

const sheet = office.sheet("sheet-q4-rev");
sheet.defineNamedRange("Q4_REV", "B2:B4");
sheet.range("D2:D4").setValidation({
  type: "list",
  options: ["Exceeded", "On Track", "At Risk"],
});
sheet.setCell("B2", 58_000_000);

const total = sheet.evaluateCell("B5"); // 155_000_000
office.syncBindings();`,
    },
    {
        id: "worktree",
        labelKo: "AI 초안 검토",
        labelEn: "AI Draft Review",
        code: `import { createOfficeWorktree } from "@barocss/office-sdk";

// Edit inside an isolated draft without touching the live file
const draft = createOfficeWorktree(ws, { title: "Update Q4 Actuals" });
draft.sdk.sheet("sheet-q4-rev").setCell("B2", 58_000_000);
draft.sdk.syncBindings();
draft.sdk.slide("slide-exec").autoFixLayout();

// Merge into the live workspace only after lint & review pass
const diff = draft.diff();
draft.merge();`,
    },
    {
        id: "plugin",
        labelKo: "플러그인 확장",
        labelEn: "Plugin Extensions",
        code: `import { createOffice } from "@barocss/office-sdk";

const office = createOffice(ws).use({
  name: "finance-compliance-pack",
  formulas: {
    MARGIN: ([rev, cost]) =>
      Math.round(((Number(rev) - Number(cost)) / Number(rev)) * 1000) / 10,
  },
  lintRules: [
    ({ kind, unitId, office }) =>
      kind === "doc" && office.doc(unitId).readText().includes("SECRET-KEY")
        ? [{ unitId, kind, severity: "error", code: "SECRET_LEAK", message: "Secret detected", location: "doc" }]
        : [],
  ],
});`,
    },
    {
        id: "binding",
        labelKo: "자동 수치 연동",
        labelEn: "Live Data Sync",
        code: `# Sheets (source of truth)
sheet-q4-rev!B5  =SUM(B2:B4)  ->  ₩145,000,000

# Docs (auto-updates whenever Sheets changes)
Live Q4 Total Revenue: {{sheet-q4-rev!B5:currency => ₩145,000,000}}

# Slides (executive KPI card stays in sync)
{{sheet-q4-rev!B5:currency}} / Q4 Target Exceeded`,
    },
];

const PACKAGES = [
    {
        name: "@barocss/office-sdk",
        descKo: "5개 앱 통합 SDK, 멀티 에이전트 협업, 초안 병합, 플러그인 확장, 43-Tool MCP CLI",
        descEn: "5-App Unified SDK, Multi-Agent Collab, Worktrees, Plugins, and 43-Tool MCP CLI",
    },
    {
        name: "@barocss/office-core",
        descKo: "실시간 동기화 워크스페이스 및 로컬/서버 저장소 어댑터",
        descEn: "Real-time collaborative workspace engine and storage adapters",
    },
    {
        name: "@barocss/office-schemas",
        descKo: "문서·시트·슬라이드 공통 데이터 스키마",
        descEn: "Shared document, spreadsheet, and presentation data schemas",
    },
    {
        name: "@barocss/office-doc",
        descKo: "문서 편집기, A4 페이지 분할, 위키 백링크, 변경 추적, DOCX 입출력",
        descEn: "Document editor, A4 print layout, wiki backlinks, track changes, DOCX I/O",
    },
    {
        name: "@barocss/office-sheet",
        descKo: "수식 계산(64 함수), 가상 스크롤 시트, 칸반/간트, 피벗 요약, XLSX 입출력",
        descEn: "Formula engine (64 funcs), virtual grid, Kanban/Gantt views, pivot, XLSX I/O",
    },
    {
        name: "@barocss/office-slide",
        descKo: "슬라이드 편집, 표·차트·연결선, 발표자 노트, PPTX 열기 및 저장",
        descEn: "Slide editor, tables/charts/connectors, presenter console, PPTX import & export",
    },
    {
        name: "@barocss/office-ai-harness",
        descKo: "AI 수정 제안 미리보기, 승인 워크플로, LLM 도구 실행",
        descEn: "AI edit proposals, review approval workflow, and LLM tool runner",
    },
];

const EDITOR_SPECS: Array<{
    id: EditorKind;
    index: string;
    name: string;
    roleKo: string;
    roleEn: string;
    summaryKo: string;
    summaryEn: string;
    pointsKo: string[];
    pointsEn: string[];
}> = [
    {
        id: "doc",
        index: "01",
        name: "Docs & Wiki",
        roleKo: "문서 작성 · 위키",
        roleEn: "Docs & Wiki",
        summaryKo: "보고서·기획서·팀 위키를 워드처럼 작성하고 변경 이력과 백링크를 함께 관리할 수 있습니다.",
        summaryEn: "Write specs, reports, and team wikis with instant Markdown shortcuts, backlinks, and track changes.",
        pointsKo: [
            "마크다운 단축 입력(#, [], >) · [[위키 링크]] 자동완성 및 백링크",
            "변경 추적(Track Changes) 항목별 수락 및 거절",
            "A4 페이지 인쇄 · DOCX / Markdown / HTML 내보내기",
        ],
        pointsEn: [
            "Instant Markdown rules (#, [], >) · [[wikilink]] autocomplete & backlinks",
            "Track Changes with per-change accept and reject",
            "A4 print layout · DOCX / Markdown / HTML import & export",
        ],
    },
    {
        id: "sheet",
        index: "02",
        name: "Sheets & Bases",
        roleKo: "스프레드시트 · 칸반 · 간트",
        roleEn: "Sheets, Kanban & Gantt",
        summaryKo: "1,000행 가상 스크롤 시트로 수식을 계산하고, 같은 데이터를 칸반·타임라인 뷰로 전환해 관리합니다.",
        summaryEn: "Run formulas across a 1,000-row virtual canvas grid and flip the same data into Kanban or Gantt Timeline.",
        pointsKo: [
            "1,000×52 가상 스크롤 캔버스 · 수식 계산 · 테두리 · 줄바꿈 · 찾기/바꾸기",
            "그리드 ↔ 칸반 ↔ 타임라인(간트) 실시간 전환 · 레코드 상세 드로어",
            "스파크라인 · 피벗 요약 · CSV / XLSX 가져오기 및 내보내기",
        ],
        pointsEn: [
            "1,000×52 virtualized canvas · formulas, borders, wrap text, Find & Replace",
            "Switch Grid ↔ Kanban ↔ Timeline (Gantt) live with a record detail drawer",
            "Sparklines · Pivot summary · CSV / XLSX import & export",
        ],
    },
    {
        id: "slide",
        index: "03",
        name: "Slides",
        roleKo: "프레젠테이션",
        roleEn: "Presentations",
        summaryKo: "표, 차트, 도형을 정렬 가이드에 맞춰 배치하고 분할 발표자 화면으로 바로 발표할 수 있습니다.",
        summaryEn: "Design decks with tables, charts, smart alignment guides, and a split-screen Presenter Console.",
        pointsKo: [
            "슬라이드 내 표 직접 편집 · 막대/선/도넛 차트 · 4종 디자인 테마",
            "분할 발표자 콘솔(다음 슬라이드 · 타이머 · 발표자 노트 크기 조절)",
            "문서에서 슬라이드 자동 생성 · PPTX 가져오기 및 내보내기",
        ],
        pointsEn: [
            "Editable tables · bar/line/donut charts · 4 one-click design themes",
            "Split-screen Presenter Console (next slide, timer, scalable speaker notes)",
            "Generate decks from Docs · Native PPTX import & export",
        ],
    },
    {
        id: "board",
        index: "04",
        name: "Boards",
        roleKo: "화이트보드 · 마인드맵",
        roleEn: "Whiteboard & Mindmap",
        summaryKo: "섹션 프레임, 자유 드로잉 펜, 마인드맵으로 아이디어를 무한 캔버스에 정리할 수 있습니다.",
        summaryEn: "Brainstorm freely on an infinite canvas with section frames, freehand pen, sticky notes, and mindmaps.",
        pointsKo: [
            "선택·팬·자유 펜·연결선 도구 · 드래그 다중 선택 및 섹션 프레임",
            "빈 공간 더블클릭 메모 생성 · 클릭 한 번으로 마인드맵 자동 정렬",
            "2배 해상도 PNG 내보내기 · 실시간 공동 편집 및 실행 취소",
        ],
        pointsEn: [
            "Select, Pan, Freehand Pen & Connector tools · marquee selection & frames",
            "Double-click to create stickies · one-click mindmap Auto-Layout",
            "2× crisp PNG export · real-time collaboration & undo/redo",
        ],
    },
    {
        id: "form",
        index: "05",
        name: "Forms",
        roleKo: "설문 · 리드 접수 폼",
        roleEn: "Forms & Intake",
        summaryKo: "입력 폼을 만들어 응답을 받으면 연결된 Sheets에 자동 적재되고 보고서·슬라이드까지 함께 갱신됩니다.",
        summaryEn: "Collect structured responses that append straight into linked Sheets and refresh Docs & Slides.",
        pointsKo: [
            "7종 입력 필드(단답·장문·숫자·선택·체크박스·날짜·별점) & 필수 검증",
            "응답 제출 즉시 연결된 SheetUnit에 행 추가 + 평균/분포 자동 요약",
            "Claude/Codex MCP 전용 도구 3종(form_get · form_configure · form_submit_response)",
        ],
        pointsEn: [
            "7 field types (text, textarea, number, select, checkbox, date, rating) + validation",
            "Appends each response to its linked SheetUnit with live summary analytics",
            "3 dedicated MCP tools (form_get, form_configure, form_submit_response)",
        ],
    },
];

function BrandMark() {
    return (
        <svg width="22" height="22" viewBox="0 0 22 22" fill="none" aria-hidden="true">
            <rect x="1" y="1" width="20" height="20" rx="4.5" stroke="#09090b" strokeWidth="1.6" />
            <rect x="4.5" y="4.5" width="5.5" height="5.5" rx="1" fill="#09090b" />
            <rect x="12" y="4.5" width="5.5" height="5.5" rx="1" fill="#09090b" fillOpacity="0.28" />
            <rect x="4.5" y="12" width="5.5" height="5.5" rx="1" fill="#09090b" fillOpacity="0.28" />
            <rect x="12" y="12" width="5.5" height="5.5" rx="1" fill="#09090b" />
        </svg>
    );
}

export default function LandingSite({onLaunchEditor, onOpenDocs, onOpenShowcase, onOpenPlayground, onOpenChangelog}: LandingSiteProps) {
    const {locale, toggleLocale, t} = useLocale();
    const [previewTab, setPreviewTab] = useState<PreviewTab>("sync");
    const [activeCodeTab, setActiveCodeTab] = useState("mcp");
    const [copiedId, setCopiedId] = useState<string | null>(null);
    const [demoDocsRev, setDemoDocsRev] = useState(48_000_000);

    const demoSheetsRev = 35_000_000;
    const demoSyncRev = 62_000_000;
    const demoTotal = demoDocsRev + demoSheetsRev + demoSyncRev;
    const demoAvg = Math.round(demoTotal / 3);
    const demoDeltaPct = Math.round(((demoDocsRev - 48_000_000) / 48_000_000) * 100);

    const handleCopy = (id: string, text: string) => {
        if (typeof navigator !== "undefined" && navigator.clipboard?.writeText) {
            void navigator.clipboard.writeText(text);
        }
        setCopiedId(id);
        window.setTimeout(() => setCopiedId(prev => (prev === id ? null : prev)), 1600);
    };

    const currentTab = CODE_TABS.find(tab => tab.id === activeCodeTab) ?? CODE_TABS[0];
    const activeEditorSpec = previewTab === "sync" ? null : EDITOR_SPECS.find(e => e.id === previewTab) ?? null;

    return (
        <div className="site-shell">
            {/* Top Navigation */}
            <header className="site-nav">
                <div className="site-nav-inner">
                    <a href="#top" className="site-brand">
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">2.2.0</span>
                    </a>
                    <nav className="site-nav-links" aria-label={t("사이트 탐색", "Site navigation")}>
                        <button type="button" className="docs-nav-btn" onClick={() => onOpenDocs("getting-started")}>
                            {t("문서", "Docs")}
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenShowcase}>
                            {t("템플릿", "Templates")}
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>
                            {t("플레이그라운드", "Playground")}
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenChangelog}>
                            {t("변경 이력", "Changelog")}
                        </button>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">
                            GitHub <ArrowUpRight size={12} />
                        </a>
                    </nav>
                    <div className="site-nav-actions">
                        <button
                            type="button"
                            className="site-btn-ghost"
                            onClick={toggleLocale}
                            aria-label={t("영어로 전환", "Switch to Korean")}
                            title={t("언어 전환 (한국어 / English)", "Switch language (Korean / English)")}
                            style={{display: "inline-flex", alignItems: "center", gap: 5}}
                        >
                            <Globe size={13} />
                            <span>{locale === "ko" ? "EN" : "한국어"}</span>
                        </button>
                        <button type="button" className="site-btn-ghost" onClick={() => onOpenDocs("getting-started")}>
                            {t("가이드 보기", "Read Docs")}
                        </button>
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor("doc")}>
                            {t("바로 시작하기", "Launch App")}
                        </button>
                    </div>
                </div>
            </header>

            <main id="top" className="site-main">
                {/* Centered Hero */}
                <section className="site-hero">
                    <div className="site-eyebrow">BaroCSS Office · Open Source (MIT)</div>
                    <h1 className="site-hero-title">
                        {locale === "en" ? (
                            <>
                                Docs, Sheets, Slides &amp; Boards
                                <br />
                                built for teams and AI agents
                            </>
                        ) : (
                            <>
                                문서, 시트, 슬라이드, 보드를
                                <br />
                                AI 에이전트와 함께 편집하세요
                            </>
                        )}
                    </h1>
                    <p className="site-hero-sub">
                        {t(
                            "브라우저에서 바로 작업하고, Claude Code·Codex·Cursor를 MCP로 연결해 시트 집계·보고서 작성·슬라이드 정리를 한곳에서 처리할 수 있습니다.",
                            "Edit in the browser with zero setup, or connect Claude Code, Codex, and Cursor over MCP to update spreadsheets, reports, and decks from one workspace.",
                        )}
                    </p>

                    <div className="site-hero-ctas">
                        <button type="button" className="site-cta-main" onClick={() => onLaunchEditor("doc")}>
                            {t("문서 바로 쓰기", "Open Docs")} <ArrowRight size={15} />
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("sheet")}>
                            {t("시트 열기", "Sheets")}
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("slide")}>
                            {t("슬라이드 열기", "Slides")}
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("board")}>
                            {t("보드 열기", "Boards")}
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("form")}>
                            {t("폼 열기", "Forms")}
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("database")}>
                            {t("데이터베이스", "Database")}
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("notebook")}>
                            {t("노트북", "Notebook")}
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("spec")}>
                            {t("기획서 (Specs)", "Specs")}
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("workflow")}>
                            Workflow
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("dashboard")}>
                            Dashboard
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onLaunchEditor("issue")}>
                            Issues
                        </button>
                    </div>

                    <div className="site-cli-pill">
                        <Terminal size={13} />
                        <code>npx @barocss/office-sdk mcp --file workspace.json</code>
                        <button
                            type="button"
                            className="site-copy-mini"
                            onClick={() => handleCopy("hero-cli", "npx @barocss/office-sdk mcp --file workspace.json")}
                        >
                            {copiedId === "hero-cli" ? (
                                <><Check size={12} /> {t("복사됨", "Copied")}</>
                            ) : (
                                <><Copy size={12} /> {t("복사", "Copy")}</>
                            )}
                        </button>
                    </div>
                </section>

                {/* Interactive Live Sync Workbench */}
                <section className="site-workbench" aria-label={t("실시간 문서 연동 체험", "Live cross-document sync preview")}>
                    <div className="site-wb-bar" role="tablist">
                        <div className="site-wb-tabs">
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "sync"}
                                className={`site-wb-tab ${previewTab === "sync" ? "active" : ""}`}
                                onClick={() => setPreviewTab("sync")}
                            >
                                {t("자동 수치 연동", "Live Data Sync")}
                            </button>
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "doc"}
                                className={`site-wb-tab ${previewTab === "doc" ? "active" : ""}`}
                                onClick={() => setPreviewTab("doc")}
                            >
                                Docs &amp; Wiki
                            </button>
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "sheet"}
                                className={`site-wb-tab ${previewTab === "sheet" ? "active" : ""}`}
                                onClick={() => setPreviewTab("sheet")}
                            >
                                Sheets &amp; Bases
                            </button>
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "slide"}
                                className={`site-wb-tab ${previewTab === "slide" ? "active" : ""}`}
                                onClick={() => setPreviewTab("slide")}
                            >
                                Slides
                            </button>
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "board"}
                                className={`site-wb-tab ${previewTab === "board" ? "active" : ""}`}
                                onClick={() => setPreviewTab("board")}
                            >
                                Boards
                            </button>
                            <button
                                type="button"
                                role="tab"
                                aria-selected={previewTab === "form"}
                                className={`site-wb-tab ${previewTab === "form" ? "active" : ""}`}
                                onClick={() => setPreviewTab("form")}
                            >
                                Forms
                            </button>
                        </div>
                        <button
                            type="button"
                            className="site-wb-launch"
                            onClick={() => onLaunchEditor(previewTab === "sync" ? "sheet" : previewTab)}
                        >
                            {previewTab === "sync"
                                ? t("시트에서 직접 열기", "Open in Sheets")
                                : t(`${activeEditorSpec?.name ?? ""} 열기`, `Open ${activeEditorSpec?.name ?? ""}`)}
                            <ArrowUpRight size={13} />
                        </button>
                    </div>

                    {previewTab === "sync" ? (
                        <div className="site-wb-sync">
                            <div className="site-sync-slider-row">
                                <div className="site-sync-slider-meta">
                                    <span className="site-mono-tag">{t("시트 값 변경", "Edit Sheet Cell")}</span>
                                    <strong>sheet-q4-rev!B2</strong>
                                    <span className="site-muted">{t("슬라이더를 움직여 연동 확인", "Drag slider to see live updates")}</span>
                                </div>
                                <div className="site-sync-slider-right">
                                    <span className="site-sync-val">
                                        ₩{demoDocsRev.toLocaleString("ko-KR")}
                                    </span>
                                    {demoDeltaPct !== 0 && (
                                        <span className={`site-sync-delta ${demoDeltaPct > 0 ? "pos" : "neg"}`}>
                                            {demoDeltaPct > 0 ? `+${demoDeltaPct}%` : `${demoDeltaPct}%`}
                                        </span>
                                    )}
                                </div>
                                <input
                                    type="range"
                                    aria-label={t("Q4 매출 시뮬레이션 슬라이더", "Q4 revenue simulation slider")}
                                    min={30_000_000}
                                    max={80_000_000}
                                    step={2_000_000}
                                    value={demoDocsRev}
                                    onChange={e => setDemoDocsRev(Number(e.target.value))}
                                    className="site-demo-slider"
                                />
                            </div>

                            <div className="site-wb-panes">
                                <div className="site-wb-pane">
                                    <div className="site-pane-head">
                                        <span>Sheets</span>
                                        <code>=SUM(B2:B4)</code>
                                    </div>
                                    <div className="site-sheet-mini">
                                        <div className="site-sheet-row head">
                                            <span>{t("제품군", "Product")}</span>
                                            <span>{t("Q4 매출", "Q4 Rev")}</span>
                                            <span>{t("상태", "Status")}</span>
                                        </div>
                                        <div className="site-sheet-row active">
                                            <span>Docs Word</span>
                                            <span>₩{(demoDocsRev / 1_000_000).toFixed(0)}M</span>
                                            <span>{demoDocsRev >= 40_000_000 ? t("초과 달성", "Exceeded") : t("진행 중", "On Track")}</span>
                                        </div>
                                        <div className="site-sheet-row">
                                            <span>Sheets Canvas</span>
                                            <span>₩35M</span>
                                            <span>{t("진행 중", "On Track")}</span>
                                        </div>
                                        <div className="site-sheet-row">
                                            <span>Enterprise Sync</span>
                                            <span>₩62M</span>
                                            <span>{t("초과 달성", "Exceeded")}</span>
                                        </div>
                                        <div className="site-sheet-row total">
                                            <span>{t("합계", "Total")}</span>
                                            <span>₩{demoTotal.toLocaleString("ko-KR")}</span>
                                            <span>{demoTotal >= 120_000_000 ? t("목표 달성", "Goal Met") : t("미달", "Below")}</span>
                                        </div>
                                    </div>
                                </div>

                                <div className="site-wb-pane">
                                    <div className="site-pane-head">
                                        <span>Docs</span>
                                        <code>{"{{sheet-q4-rev!B5}}"}</code>
                                    </div>
                                    <div className="site-doc-mini">
                                        <div className="site-doc-mini-h1">{t("Q4 제품 전략 보고서", "Q4 Product Strategy Report")}</div>
                                        <p>
                                            {locale === "en" ? (
                                                <>
                                                    Total Q4 revenue across 3 lines is{" "}
                                                    <span className="site-binding-token">₩{demoTotal.toLocaleString("ko-KR")}</span>,
                                                    averaging{" "}
                                                    <span className="site-binding-token">₩{demoAvg.toLocaleString("ko-KR")}</span>{" "}
                                                    per line.
                                                </>
                                            ) : (
                                                <>
                                                    3개 제품군 기준 Q4 총 매출은{" "}
                                                    <span className="site-binding-token">₩{demoTotal.toLocaleString("ko-KR")}</span>
                                                    이며, 제품군 평균은{" "}
                                                    <span className="site-binding-token">₩{demoAvg.toLocaleString("ko-KR")}</span>
                                                    입니다.
                                                </>
                                            )}
                                        </p>
                                        <div className="site-doc-mini-note">
                                            {t(
                                                "시트 숫자를 바꾸면 보고서와 슬라이드 수치가 자동으로 함께 바뀝니다.",
                                                "Update a cell in Sheets and linked figures in Docs and Slides refresh automatically.",
                                            )}
                                        </div>
                                    </div>
                                </div>

                                <div className="site-wb-pane">
                                    <div className="site-pane-head">
                                        <span>Slides</span>
                                        <code>{t("KPI 카드", "KPI Card")}</code>
                                    </div>
                                    <div className="site-slide-mini">
                                        <div className="site-slide-mini-kicker">Q4 EXECUTIVE SUMMARY</div>
                                        <div className="site-slide-mini-num">₩{demoTotal.toLocaleString("ko-KR")}</div>
                                        <div className="site-slide-mini-sub">
                                            {t(
                                                `목표 대비 ${Math.round((demoTotal / 120_000_000) * 100)}% · 자동 갱신됨`,
                                                `${Math.round((demoTotal / 120_000_000) * 100)}% of target · Auto-synced`,
                                            )}
                                        </div>
                                    </div>
                                </div>
                            </div>
                        </div>
                    ) : activeEditorSpec ? (
                        <div className="site-wb-editor-detail">
                            <div className="site-wb-editor-left">
                                <span className="site-mono-tag">
                                    {activeEditorSpec.index} · {locale === "en" ? activeEditorSpec.roleEn : activeEditorSpec.roleKo}
                                </span>
                                <h3>{activeEditorSpec.name}</h3>
                                <p>{locale === "en" ? activeEditorSpec.summaryEn : activeEditorSpec.summaryKo}</p>
                                <button
                                    type="button"
                                    className="site-cta-main"
                                    onClick={() => onLaunchEditor(activeEditorSpec.id)}
                                >
                                    {t(`${activeEditorSpec.name} 바로 열기`, `Launch ${activeEditorSpec.name}`)} <ArrowRight size={14} />
                                </button>
                            </div>
                            <ul className="site-wb-editor-list">
                                {(locale === "en" ? activeEditorSpec.pointsEn : activeEditorSpec.pointsKo).map(pt => (
                                    <li key={pt}>
                                        <Check size={14} />
                                        <span>{pt}</span>
                                    </li>
                                ))}
                            </ul>
                        </div>
                    ) : null}
                </section>

                {/* Metrics Strip */}
                <section className="site-metrics" aria-label={t("핵심 요약", "Key highlights")}>
                    <div className="site-metric">
                        <strong>17 Apps</strong>
                        <span>{t("오피스 8종 + 개발·운영·분석·디자인 9종", "8 Office + 9 Dev, Ops, Analytics & Design Apps")}</span>
                    </div>
                    <div className="site-metric">
                        <strong>70+ MCP Tools</strong>
                        <span>Claude · Codex · Progressive Disclosure</span>
                    </div>
                    <div className="site-metric">
                        <strong>DOCX · XLSX · PPTX</strong>
                        <span>{t("기존 오피스 파일 가져오기 및 저장", "Native Office file import & export")}</span>
                    </div>
                    <div className="site-metric">
                        <strong>1,000 × 52 Grid</strong>
                        <span>{t("60fps 가상 스크롤 · 설치 없이 바로 실행", "60fps virtualized grid · MIT Open Source")}</span>
                    </div>
                </section>

                {/* 4 Editors Grid */}
                <section id="editors" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">EDITORS</span>
                        <h2>{t("하나의 워크스페이스에서 5가지 작업을 끝내세요", "Five collaborative apps, one shared workspace")}</h2>
                        <p>
                            {t(
                                "폼 수집, 데이터 집계, 보고서 작성, 발표 자료, 화이트보드까지 별도 툴을 오갈 필요 없이 데이터가 그대로 이어집니다.",
                                "Collect responses, analyze tables, draft specs, build decks, and brainstorm without copying data between disconnected tools.",
                            )}
                        </p>
                    </div>

                    <div className="site-editor-grid">
                        {EDITOR_SPECS.map(ed => {
                            const Icon =
                                ed.id === "doc"
                                    ? FileText
                                    : ed.id === "sheet"
                                      ? FileSpreadsheet
                                      : ed.id === "slide"
                                        ? Presentation
                                        : ed.id === "form"
                                          ? ClipboardList
                                          : Workflow;
                            const role = locale === "en" ? ed.roleEn : ed.roleKo;
                            const summary = locale === "en" ? ed.summaryEn : ed.summaryKo;
                            const points = locale === "en" ? ed.pointsEn : ed.pointsKo;
                            return (
                                <article key={ed.id} className="site-editor-cell">
                                    <div className="site-editor-cell-top">
                                        <span className="site-editor-num">
                                            {ed.index} · {role}
                                        </span>
                                        <Icon size={17} strokeWidth={1.6} color="#52525b" />
                                    </div>
                                    <h3>{ed.name}</h3>
                                    <p>{summary}</p>
                                    <ul>
                                        {points.map(pt => (
                                            <li key={pt}>
                                                <span className="site-bullet-dash" aria-hidden="true">—</span>
                                                <span>{pt}</span>
                                            </li>
                                        ))}
                                    </ul>
                                    <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                        <button
                                            type="button"
                                            className="site-cell-link"
                                            onClick={() => onLaunchEditor(ed.id)}
                                        >
                                            {t(`${ed.name} 열기`, `Open ${ed.name}`)} <ArrowRight size={13} />
                                        </button>
                                        <button
                                            type="button"
                                            className="docs-inline-link"
                                            onClick={() =>
                                                onOpenDocs(
                                                    ed.id === "doc"
                                                        ? "editors/docs"
                                                        : ed.id === "sheet"
                                                          ? "editors/sheets"
                                                          : ed.id === "slide"
                                                            ? "editors/slides"
                                                            : ed.id === "form"
                                                              ? "editors/forms"
                                                              : "editors/boards",
                                                )
                                            }
                                        >
                                            {t("사용 가이드", "User Guide")}
                                        </button>
                                    </div>
                                </article>
                            );
                        })}
                    </div>
                </section>

                {/* AI Workflow & SDK */}
                <section id="harness" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">FOR AI AGENTS</span>
                        <h2>{t("AI가 문서를 망치지 않도록 안전하게 협업합니다", "Collaborate with AI agents safely — never blindly overwrite")}</h2>
                        <p>
                            {t(
                                "AI 에이전트가 바로 원본을 덮어쓰지 않습니다. 초안을 따로 만들어 검사한 뒤, 내가 승인할 때만 반영됩니다.",
                                "Agents stage changes in isolated draft worktrees, run formula and layout checks, and merge only when you approve.",
                            )}
                        </p>
                    </div>

                    <div className="site-harness-grid">
                        <div className="site-harness-list">
                            <div className="site-harness-item">
                                <span className="site-item-idx">01</span>
                                <div>
                                    <h4>{t("원본과 분리된 AI 초안 작업", "Isolated AI Draft Worktrees")}</h4>
                                    <p>
                                        {t(
                                            "AI가 문서·시트·슬라이드를 수정할 때 별도 작업 공간에서 먼저 변경해 원본이 깨지지 않습니다.",
                                            "AI edits happen in a branched workspace first so your live document stays intact until review.",
                                        )}
                                    </p>
                                </div>
                            </div>
                            <div className="site-harness-item">
                                <span className="site-item-idx">02</span>
                                <div>
                                    <h4>{t("수식 오류·겹침 자동 검사", "Automatic Formula & Layout Checks")}</h4>
                                    <p>
                                        {locale === "en" ? (
                                            <>
                                                Catch broken formulas (<code>#REF!</code>), validation errors, and overlapping slide elements before merging.
                                            </>
                                        ) : (
                                            <>
                                                잘못된 수식(<code>#REF!</code>), 입력 규칙 위반, 슬라이드 개체 겹침을 반영 전에 자동으로 찾아 고칩니다.
                                            </>
                                        )}
                                    </p>
                                </div>
                            </div>
                            <div className="site-harness-item">
                                <span className="site-item-idx">03</span>
                                <div>
                                    <h4>{t("내 실행 취소(⌘Z)와 완벽 분리", "Isolated Undo Stack & Custom Plugins")}</h4>
                                    <p>
                                        {locale === "en" ? (
                                            <>
                                                Accepting or rejecting AI drafts never breaks your own <code>⌘Z</code> history, and <code>office.use()</code> lets you add custom formulas and lint rules.
                                            </>
                                        ) : (
                                            <>
                                                AI 수정 내역을 수락·거절해도 내가 작업하던 <code>⌘Z</code> 기록은 그대로 유지되며, <code>office.use()</code>로 사내 수식과 규칙을 추가할 수 있습니다.
                                            </>
                                        )}
                                    </p>
                                </div>
                            </div>
                        </div>

                        <div className="site-code-panel">
                            <div className="site-code-tabs" role="tablist">
                                {CODE_TABS.map(tab => (
                                    <button
                                        key={tab.id}
                                        type="button"
                                        role="tab"
                                        aria-selected={activeCodeTab === tab.id}
                                        className={`site-code-tab ${activeCodeTab === tab.id ? "active" : ""}`}
                                        onClick={() => setActiveCodeTab(tab.id)}
                                    >
                                        {locale === "en" ? tab.labelEn : tab.labelKo}
                                    </button>
                                ))}
                                <button
                                    type="button"
                                    className="site-code-copy"
                                    onClick={() => handleCopy(currentTab.id, currentTab.code)}
                                >
                                    {copiedId === currentTab.id ? (
                                        <><Check size={12} /> {t("복사됨", "Copied")}</>
                                    ) : (
                                        <><Copy size={12} /> {t("복사", "Copy")}</>
                                    )}
                                </button>
                            </div>
                            <div className="site-code-body">
                                <pre><code>{currentTab.code}</code></pre>
                            </div>
                        </div>
                    </div>
                </section>

                {/* Comparison Table */}
                <section id="compare" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">COMPARISON</span>
                        <h2>{t("기존 문서 도구와 무엇이 다른가요", "How BaroCSS Office compares")}</h2>
                    </div>

                    <div className="site-compare-wrap">
                        <table className="site-compare-table">
                            <thead>
                                <tr>
                                    <th>{t("항목", "Capability")}</th>
                                    <th className="primary-col">BaroCSS Office</th>
                                    <th>{t("기존 웹 오피스 SDK", "Legacy Web Office SDKs")}</th>
                                    <th>{t("데스크톱 오피스", "Desktop Suites")}</th>
                                </tr>
                            </thead>
                            <tbody>
                                <tr>
                                    <td>{t("시트 숫자가 바뀔 때", "Cross-Doc Numbers")}</td>
                                    <td className="primary-col">{t("보고서·슬라이드 수치 자동 갱신", "Auto-synced into Docs & Slides")}</td>
                                    <td>{t("직접 복사해서 붙여넣기", "Manual copy & paste")}</td>
                                    <td>{t("파일마다 따로 수정", "Update each file manually")}</td>
                                </tr>
                                <tr>
                                    <td>{t("AI 에이전트 연동", "AI Agent Integration")}</td>
                                    <td className="primary-col">{t("MCP 43 도구 + 멀티 에이전트 협업 + Resources/Prompts", "43 MCP tools + Multi-Agent Collab + Resources/Prompts")}</td>
                                    <td>{t("별도 API 연동 개발 필요", "Custom glue code required")}</td>
                                    <td>{t("원본 파일 직접 덮어쓰기 위험", "Risk of overwriting files")}</td>
                                </tr>
                                <tr>
                                    <td>{t("실시간 공동 편집", "Real-Time Sync")}</td>
                                    <td className="primary-col">{t("무료 오픈소스 기본 내장", "Built-in & MIT Open Source")}</td>
                                    <td>{t("유료 엔터프라이즈 플랜 필요", "Paid enterprise tier only")}</td>
                                    <td>{t("파일 잠금 또는 사본 충돌", "File locks & conflicted copies")}</td>
                                </tr>
                                <tr>
                                    <td>{t("시트 데이터 관리", "Multi-View Sheets")}</td>
                                    <td className="primary-col">{t("1,000행 가상 시트 ↔ 칸반 ↔ 타임라인(간트) + 상세 드로어", "1,000-row virtual grid ↔ Kanban ↔ Gantt + Record Drawer")}</td>
                                    <td>{t("표 화면만 제공", "Grid view only")}</td>
                                    <td>{t("별도 프로젝트 관리 툴 필요", "Requires separate PM tool")}</td>
                                </tr>
                                <tr>
                                    <td>{t("사내 앱 임베드", "Embed & Self-Host")}</td>
                                    <td className="primary-col">{t("필요한 npm 패키지 설치 또는 Docker 1컨테이너 자가 호스팅", "Modular npm packages + single-container Docker self-hosting")}</td>
                                    <td>{t("무거운 전체 번들 및 라이선스 필요", "Heavy bundle & commercial license")}</td>
                                    <td>{t("웹 서비스 임베드 불가", "Cannot embed in web apps")}</td>
                                </tr>
                            </tbody>
                        </table>
                    </div>
                </section>

                {/* Packages Directory */}
                <section id="packages" className="site-section">
                    <div className="site-section-head">
                        <span className="site-section-tag">FOR DEVELOPERS</span>
                        <h2>{t("사내 서비스나 AI 에이전트에 바로 붙일 수 있습니다", "Install only the packages you need")}</h2>
                        <p>
                            {t(
                                "전체 오피스 대신 필요한 기능만 npm 패키지로 설치해 브라우저나 Node.js에서 바로 사용할 수 있습니다.",
                                "Drop individual TypeScript packages into your Node.js server, AI agent workflow, or browser app.",
                            )}
                        </p>
                    </div>

                    <div className="site-pkg-list">
                        {PACKAGES.map(pkg => (
                            <a
                                key={pkg.name}
                                className="site-pkg-row"
                                href={`https://www.npmjs.com/package/${pkg.name}`}
                                target="_blank"
                                rel="noreferrer"
                            >
                                <div className="site-pkg-row-head">
                                    <code>{pkg.name}</code>
                                    <span className="site-pkg-ver">2.2.0</span>
                                    <ArrowUpRight size={13} className="site-pkg-arrow" />
                                </div>
                                <p>{locale === "en" ? pkg.descEn : pkg.descKo}</p>
                            </a>
                        ))}
                    </div>
                </section>

                {/* Closing Band */}
                <section className="site-closing">
                    <div>
                        <h2>{t("지금 브라우저에서 바로 써보세요.", "Try it right in your browser.")}</h2>
                        <p>{t("회원가입이나 설치 없이 문서·시트·슬라이드·보드를 바로 열 수 있습니다.", "Open Docs, Sheets, Slides, and Boards instantly — no signup or install required.")}</p>
                    </div>
                    <div className="site-closing-actions">
                        <button type="button" className="site-cta-main" onClick={() => onLaunchEditor("doc")}>
                            {t("문서 바로 쓰기", "Open Docs")} <ArrowRight size={15} />
                        </button>
                        <button type="button" className="site-cta-sec" onClick={() => onOpenDocs("getting-started")}>
                            {t("문서 가이드 보기", "Read Docs")}
                        </button>
                        <a
                            href="https://github.com/barocss/office"
                            target="_blank"
                            rel="noreferrer"
                            className="site-cta-sec"
                        >
                            GitHub <ArrowUpRight size={14} />
                        </a>
                    </div>
                </section>
            </main>

            <footer className="site-footer">
                <div className="site-footer-inner">
                    <span>© 2026 BaroCSS Office · MIT License</span>
                    <div className="site-footer-links">
                        <button type="button" onClick={() => onOpenDocs("getting-started")}>{t("문서", "Docs")}</button>
                        <button type="button" onClick={onOpenShowcase}>{t("템플릿", "Templates")}</button>
                        <button type="button" onClick={onOpenChangelog}>{t("변경 이력", "Changelog")}</button>
                        <button type="button" onClick={() => onLaunchEditor("doc")}>Docs</button>
                        <button type="button" onClick={() => onLaunchEditor("sheet")}>Sheets</button>
                        <button type="button" onClick={() => onLaunchEditor("slide")}>Slides</button>
                        <button type="button" onClick={() => onLaunchEditor("board")}>Boards</button>
                        <button type="button" onClick={() => onLaunchEditor("form")}>Forms</button>
                        <button type="button" onClick={() => onLaunchEditor("database")}>Database</button>
                        <button type="button" onClick={() => onLaunchEditor("notebook")}>Notebook</button>
                        <button type="button" onClick={() => onLaunchEditor("spec")}>Specs</button>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">GitHub</a>
                    </div>
                </div>
            </footer>
        </div>
    );
}
